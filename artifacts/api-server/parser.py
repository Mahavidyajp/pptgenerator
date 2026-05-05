"""PPT parser — extracts text and images from dealer pre-escalation PPT files."""
import io
import re
import base64
from typing import Optional
from pptx import Presentation
from PIL import Image


def extract_ppt(file_bytes: bytes) -> dict:
    try:
        prs = Presentation(io.BytesIO(file_bytes))
    except Exception as e:
        raise ValueError(f"Failed to parse PPT file: {str(e)}")

    slide_texts  = []
    images       = []
    image_labels = []
    all_text     = ""

    for slide in prs.slides:
        parts = []
        # Grab full text from all text frames (paragraphs + runs)
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = " ".join(run.text for run in para.runs).strip()
                    if text:
                        parts.append(text)
            # Also grab text from tables
            if shape.has_table:
                for row in shape.table.rows:
                    row_cells = [c.text.strip() for c in row.cells if c.text.strip()]
                    if row_cells:
                        parts.append(" | ".join(row_cells))

        slide_text = "\n".join(parts)
        slide_texts.append(slide_text)
        all_text += "\n" + slide_text

        # Derive a slide label for photo attribution
        slide_label = _slide_title(parts)

        for shape in slide.shapes:
            if shape.shape_type == 13:
                try:
                    img_bytes = shape.image.blob
                    img = Image.open(io.BytesIO(img_bytes))
                    if img.mode not in ("RGB", "RGBA"):
                        img = img.convert("RGB")
                    out = io.BytesIO()
                    img.save(out, format="PNG")
                    images.append(base64.b64encode(out.getvalue()).decode("utf-8"))
                    image_labels.append(slide_label or f"Photo {len(images)}")
                except Exception:
                    pass

    # Strategy 1 & 2 — regex across all text + table cells
    slide0       = slide_texts[0] if slide_texts else ""
    vin          = _find_vin(all_text)
    registration = _find_indian_reg(all_text) or _extract_field(
                       slide0, all_text,
                       ["registration", "reg no", "reg #", "reg.", "plate"])
    dealer       = _extract_field(slide0, all_text,
                       ["dealer", "dealership", "workshop",
                        "service centre", "service center"])
    date         = _find_date(all_text) or _extract_field(
                       slide0, all_text,
                       ["date", "report date", "inspection date"])
    km           = _find_km(all_text) or _extract_field(
                       slide0, all_text,
                       ["km", "mileage", "odometer", "kilometers"])
    verbatim     = _extract_field(slide0, all_text,
                       ["customer verbatim", "customer complaint",
                        "complaint", "verbatim", "concern"])
    dtc_codes    = _extract_dtc_codes(all_text)   # BUG 3 — clean DTC only
    batch_code   = _extract_batch_code(all_text)

    # Strategy 3 — Claude Vision fallback when key fields are missing
    needs_vision = not vin or not registration or not dealer or not km
    if needs_vision and images:
        try:
            vision = claude_vision_extract(images[:6], slide_texts)
            if vision.get("vin") and not vin:
                vin = vision["vin"]
            if vision.get("registration") and not registration:
                registration = vision["registration"]
            if vision.get("dealer_name") and not dealer:
                dealer = vision["dealer_name"]
            if vision.get("km") and not km:
                km = vision["km"]
            if vision.get("report_date") and not date:
                date = vision["report_date"]
        except Exception:
            pass

    return {
        "vin":          vin,
        "dealer":       dealer,
        "date":         date,
        "km":           km,
        "registration": registration,
        "dtc_codes":    dtc_codes,
        "verbatim":     verbatim,
        "images":       images,
        "image_labels": image_labels,
        "slide_texts":  slide_texts,
        "batch_code":   batch_code,
        "slides_count": len(prs.slides),
        "images_count": len(images),
    }


# ── Field extractors ──────────────────────────────────────────────────────────

def _slide_title(parts: list) -> Optional[str]:
    """Return the first short, meaningful line from a slide as its title."""
    SKIP_WORDS = {"BACKUP", "PHOTOS", "PHOTO", "CONCERN", "VIDEO"}
    for part in parts[:5]:
        line = part.strip()
        if 4 <= len(line) <= 50:
            words = line.split()
            if len(words) <= 6 and not any(w.upper() in SKIP_WORDS for w in words):
                clean = re.sub(r'\s+', ' ', line).strip()
                if clean:
                    return clean[:35]
    return None


def _find_indian_reg(text: str) -> Optional[str]:
    """Indian vehicle registration: DL9CBK4431, MH12AB1234, etc."""
    m = re.search(r'\b([A-Z]{2}[0-9]{1,2}[A-Z]{1,3}[0-9]{3,4})\b',
                  text, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    return None


def _find_vin(text: str) -> Optional[str]:
    """VINs are exactly 17 chars: letters (no I,O,Q) and digits.
    BUG 1 fix: also checks Chassis / Frame No prefixes."""
    # Strict 17-char VIN
    m = re.search(r'\b([A-HJ-NPR-Z0-9]{17})\b', text, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    # Keyword-prefixed shorter codes (VIN, Chassis, Frame No)
    m2 = re.search(
        r'(?i)(?:vin|chassis(?:\s*no)?|frame\s*no|vehicle\s*id)\s*[:\-#]?\s*'
        r'([A-HJ-NPR-Z0-9\-]{8,17})',
        text)
    if m2:
        return m2.group(1).strip().upper()
    return None


def _find_date(text: str) -> Optional[str]:
    patterns = [
        r'\b(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{4})\b',
        r'\b(\d{4}[\/\-\.]\d{1,2}[\/\-\.]\d{1,2})\b',
        r'\b(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4})\b',
        r'\b((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4})\b',
    ]
    for p in patterns:
        m = re.search(p, text, re.IGNORECASE)
        if m:
            return m.group(1)
    return None


def _find_km(text: str) -> Optional[str]:
    m = re.search(
        r'\b([\d,\.]+)\s*(?:km|kms|kilometers|miles)\b', text, re.IGNORECASE)
    if m:
        unit_m = re.search(r'(?:km|kms|kilometers|miles)',
                            text[m.start():m.end()], re.IGNORECASE)
        unit = unit_m.group(0) if unit_m else "km"
        return f"{m.group(1)} {unit}"
    return None


def _extract_field(slide0: str, all_text: str, keywords: list) -> Optional[str]:
    for text in [slide0, all_text]:
        for kw in keywords:
            pattern = rf"(?i){re.escape(kw)}\s*[:\-]?\s*([A-Z0-9][^\n\r,;]{{1,80}})"
            m = re.search(pattern, text)
            if m:
                val = m.group(1).strip()
                val = re.split(r'\s{3,}|\t', val)[0].strip()
                if val and 3 < len(val) < 80:
                    return val
    return None


def _extract_dtc_codes(text: str) -> Optional[str]:
    """
    BUG 3 fix — only extract real automotive DTC code patterns.
    Standard format: P/B/C/U followed by exactly 4 hex digits.
    Slide titles like 'DRIVE PULLEY' are now excluded.
    """
    # Strict DTC pattern only: [PBCU][0-9A-F]{4}
    dtc_pattern = r'\b([PBCU][0-9A-F]{4})\b'
    codes = set(re.findall(dtc_pattern, text, re.IGNORECASE))

    # Also look for DTC-prefixed lines and extract codes from them
    for line in text.split('\n'):
        if re.search(r'(?i)\b(DTC|fault\s*code|error\s*code|diagnostic\s*trouble)\b',
                     line):
            codes.update(re.findall(dtc_pattern, line, re.IGNORECASE))

    cleaned = sorted({c.upper() for c in codes if c.strip()})
    return ", ".join(cleaned) if cleaned else None


def _extract_batch_code(text: str) -> Optional[str]:
    patterns = [
        r"(?i)batch\s*(?:code|no|#)?\s*[:\-]?\s*([A-Z0-9][\w\-\s]{2,20})",
        r"(?i)lot\s*(?:no|#)?\s*[:\-]?\s*([A-Z0-9][\w\-]{2,15})",
    ]
    for p in patterns:
        m = re.search(p, text, re.IGNORECASE)
        if m:
            val = m.group(1).strip().split('\n')[0].strip()
            if val:
                return val
    return None


# ── Claude Vision fallback ────────────────────────────────────────────────────

def claude_vision_extract(images_b64: list, slide_texts: list) -> dict:
    """Ask Claude to extract VIN, registration, dealer, km, date from images."""
    try:
        import os
        import anthropic
        import json
        base_url = os.environ.get("AI_INTEGRATIONS_ANTHROPIC_BASE_URL")
        api_key  = os.environ.get("AI_INTEGRATIONS_ANTHROPIC_API_KEY", "dummy")
        client   = anthropic.Anthropic(base_url=base_url, api_key=api_key)

        content = []
        text_ctx = "\n".join(slide_texts[:6])
        content.append({"type": "text",
                         "text": f"Slide text content:\n{text_ctx}\n\n"
                                 "Now examine the following images from the dealer PPT and extract:"})
        for b64 in images_b64[:6]:
            content.append({
                "type": "image",
                "source": {"type": "base64", "media_type": "image/png", "data": b64}
            })
        content.append({
            "type": "text",
            "text": ("Return ONLY a JSON object with these keys (null if not found):\n"
                     "- vin: 17-character VIN number\n"
                     "- registration: vehicle registration plate (e.g. DL9CBK4431)\n"
                     "- dealer_name: dealer or workshop name/code\n"
                     "- km: odometer reading with unit\n"
                     "- report_date: date in YYYY-MM-DD format\n"
                     "Look carefully at any documents, dashboards, or labels in images.\n"
                     "Return ONLY valid JSON, no explanation.")
        })

        msg = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=512,
            messages=[{"role": "user", "content": content}]
        )
        raw = msg.content[0].text.strip()
        if raw.startswith("```"):
            raw = "\n".join(raw.split("\n")[1:]).rstrip("`").strip()
        return json.loads(raw)
    except Exception:
        return {}


# ── Thumbnail helper ──────────────────────────────────────────────────────────

def make_thumbnail(b64: str, max_size: int = 480) -> str:
    """Resize image to thumbnail and return as base64 JPEG."""
    img_bytes = base64.b64decode(b64)
    img = Image.open(io.BytesIO(img_bytes))
    if img.mode not in ("RGB",):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size), Image.LANCZOS)
    out = io.BytesIO()
    img.save(out, format="JPEG", quality=72)
    return base64.b64encode(out.getvalue()).decode("utf-8")
