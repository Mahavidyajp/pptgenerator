"""PPT parser - extracts text and images from dealer pre-escalation PPT files."""
import io
import re
import base64
from typing import Optional
from pptx import Presentation
from pptx.util import Inches
from PIL import Image


def extract_ppt(file_bytes: bytes) -> dict:
    """
    Extract structured data from a dealer PPT file.
    Returns: {vin, dealer, date, km, registration, dtc_codes, verbatim, images, slide_texts, batch_code}
    """
    try:
        prs = Presentation(io.BytesIO(file_bytes))
    except Exception as e:
        raise ValueError(f"Failed to parse PPT file: {str(e)}")

    slide_texts = []
    images = []
    all_text = ""

    for slide_idx, slide in enumerate(prs.slides):
        slide_text_parts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = " ".join(run.text for run in para.runs).strip()
                    if text:
                        slide_text_parts.append(text)

        slide_text = "\n".join(slide_text_parts)
        slide_texts.append(slide_text)
        all_text += "\n" + slide_text

        for shape in slide.shapes:
            if shape.shape_type == 13:
                try:
                    img_bytes = shape.image.blob
                    img = Image.open(io.BytesIO(img_bytes))
                    if img.mode not in ("RGB", "RGBA"):
                        img = img.convert("RGB")
                    out = io.BytesIO()
                    img.save(out, format="PNG")
                    b64 = base64.b64encode(out.getvalue()).decode("utf-8")
                    images.append(b64)
                except Exception:
                    pass

    slide0 = slide_texts[0] if slide_texts else ""
    vin = _extract_field(slide0, all_text, ["vin", "vehicle identification"])
    dealer = _extract_field(slide0, all_text, ["dealer", "dealership"])
    date = _extract_field(slide0, all_text, ["date", "report date"])
    km = _extract_field(slide0, all_text, ["km", "mileage", "odometer", "kilometers"])
    registration = _extract_field(slide0, all_text, ["registration", "reg no", "reg #"])
    verbatim = _extract_field(slide0, all_text, ["customer verbatim", "customer complaint", "verbatim"])

    dtc_codes = _extract_dtc_codes(all_text)
    batch_code = _extract_batch_code(all_text)

    return {
        "vin": vin,
        "dealer": dealer,
        "date": date,
        "km": km,
        "registration": registration,
        "dtc_codes": dtc_codes,
        "verbatim": verbatim,
        "images": images,
        "slide_texts": slide_texts,
        "batch_code": batch_code,
        "slides_count": len(prs.slides),
        "images_count": len(images),
    }


def _extract_field(slide0: str, all_text: str, keywords: list[str]) -> Optional[str]:
    for text in [slide0, all_text]:
        for kw in keywords:
            pattern = rf"(?i){re.escape(kw)}\s*[:\-]?\s*([A-Z0-9][^\n\r,;]*)"
            m = re.search(pattern, text)
            if m:
                val = m.group(1).strip()
                if val and len(val) < 100:
                    return val
    return None


def _extract_dtc_codes(text: str) -> Optional[str]:
    patterns = [
        r"\b[BCPU][0-9A-F]{4}\b",
        r"\bDTC\s*[:\-]?\s*([A-Z0-9\s,]+)",
        r"\bP[0-9]{4}\b",
    ]
    codes = []
    for p in patterns:
        codes.extend(re.findall(p, text, re.IGNORECASE))
    cleaned = list({c.strip().upper() for c in codes if c.strip()})
    return ", ".join(cleaned) if cleaned else None


def _extract_batch_code(text: str) -> Optional[str]:
    patterns = [
        r"\bBATCH\s*[:\-]?\s*([A-Z0-9\-]+)",
        r"\bLOT\s*[:\-]?\s*([A-Z0-9\-]+)",
        r"\b([A-Z]{2,4}\d{4,8})\b",
    ]
    for p in patterns:
        m = re.search(p, text, re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return None
