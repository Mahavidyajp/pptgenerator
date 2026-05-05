"""Output PPT generator - builds 12-slide pre-analysis PPT using python-pptx."""
import io
import base64
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from diagrams import (
    generate_fta_image,
    generate_fishbone_image,
    generate_5whys_image,
    generate_fmea_image,
)

# ── Palette ───────────────────────────────────────────────────────────────────
DARK_NAVY  = RGBColor(0x1E, 0x27, 0x61)
STEEL_BLUE = RGBColor(0x1A, 0x5F, 0x9C)
LIGHT_BLUE = RGBColor(0xD6, 0xE8, 0xF7)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
NEAR_WHITE = RGBColor(0xF4, 0xF7, 0xFB)
DARK_GRAY  = RGBColor(0x2C, 0x2C, 0x2C)
MID_GRAY   = RGBColor(0x6E, 0x6E, 0x6E)
LIGHT_GRAY = RGBColor(0xE8, 0xEC, 0xF0)
GREEN      = RGBColor(0x1E, 0x8C, 0x45)
GREEN_BG   = RGBColor(0xD4, 0xED, 0xDA)
AMBER      = RGBColor(0xB8, 0x76, 0x00)
AMBER_BG   = RGBColor(0xFF, 0xF3, 0xCD)
RED        = RGBColor(0xC0, 0x39, 0x2B)
RED_BG     = RGBColor(0xF8, 0xD7, 0xDA)

W  = 13.33   # slide width inches
H  = 7.5     # slide height inches
ML = 0.3     # left margin
MR = W - ML  # right edge


# ── Helpers ───────────────────────────────────────────────────────────────────

def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _bg(slide, color: RGBColor):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = color


def _rect(slide, l, t, w, h, fill=None, line=None, line_w=0.75):
    s = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = line; s.line.width = Pt(line_w)
    else:
        s.line.fill.background()
    return s


def _tb(slide, l, t, w, h, text, size=10, bold=False, color=DARK_GRAY,
        align=PP_ALIGN.LEFT, italic=False):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return box


def _header(slide, title: str, subtitle: str = "", case_id: str = ""):
    _rect(slide, 0, 0, W, 1.1, fill=DARK_NAVY)
    _tb(slide, ML, 0.08, W - 0.6, 0.55, title,
        size=18, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    sub_parts = []
    if case_id:
        sub_parts.append(f"Case: {case_id}")
    if subtitle:
        sub_parts.append(subtitle)
    if sub_parts:
        _tb(slide, ML, 0.62, W - 0.6, 0.30, "  |  ".join(sub_parts),
            size=8, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    _rect(slide, 0, 1.1, W, 0.04, fill=STEEL_BLUE)


def _label(slide, l, t, text):
    _tb(slide, l, t, 12, 0.22, text.upper(),
        size=7, bold=True, color=STEEL_BLUE)


def _body(slide, l, t, w, h, text, size=9):
    _rect(slide, l, t, w, h, fill=NEAR_WHITE, line=LIGHT_GRAY)
    _tb(slide, l + 0.12, t + 0.1, w - 0.24, h - 0.18,
        str(text)[:2000], size=size, color=DARK_GRAY)


def _badge(slide, decision: str, l: float, t: float):
    bg = GREEN_BG if decision == "Valid" else (RED_BG if decision == "Not Valid" else AMBER_BG)
    fg = GREEN    if decision == "Valid" else (RED    if decision == "Not Valid" else AMBER)
    _rect(slide, l, t, 3.5, 0.65, fill=bg)
    _tb(slide, l, t + 0.1, 3.5, 0.5, decision,
        size=18, bold=True, color=fg, align=PP_ALIGN.CENTER)


def _embed_png(slide, png_bytes: bytes, l: float, t: float, w: float, h: float):
    stream = io.BytesIO(png_bytes)
    slide.shapes.add_picture(stream, Inches(l), Inches(t), Inches(w), Inches(h))


def _embed_b64_image(slide, b64: str, l: float, t: float, w: float, h: float):
    raw = base64.b64decode(b64)
    _embed_png(slide, raw, l, t, w, h)


# ── Slide builders ────────────────────────────────────────────────────────────

def _slide_cover(prs, case_data, analysis, has_escalation, generated_date):
    slide = _blank(prs)
    _bg(slide, DARK_NAVY)

    # Left accent stripe
    _rect(slide, 0, 0, 0.14, H, fill=STEEL_BLUE)

    _tb(slide, 0.45, 0.4, 12.5, 0.75,
        "AUTOMOTIVE WARRANTY PRE-ANALYSIS REPORT",
        size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _tb(slide, 0.45, 1.18, 12.5, 0.3,
        "Confidential — Authorized Personnel Only",
        size=10, italic=True, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    _rect(slide, 0.45, 1.55, 12.5, 0.03, fill=STEEL_BLUE)

    # Data panel (white-on-dark)
    fields = [
        ("VIN",          case_data.get("vin") or "N/A"),
        ("REGISTRATION", case_data.get("registration") or "N/A"),
        ("CASE ID",      case_data.get("case_id") or "N/A"),
        ("DEALER",       case_data.get("dealer_name") or "N/A"),
        ("DATE",         case_data.get("report_date") or "N/A"),
        ("MILEAGE",      case_data.get("km") or "N/A"),
        ("GENERATED",    generated_date),
    ]
    y = 1.72
    for label, value in fields:
        _tb(slide, 0.45, y, 2.2, 0.28, label, size=8, bold=True, color=LIGHT_BLUE)
        _tb(slide, 2.6,  y, 4.8, 0.28, str(value), size=9, color=WHITE)
        y += 0.3

    # Decision panel
    vin = case_data.get("vin")
    decision = analysis.get("warranty_decision") or "N/A"
    confidence = int(analysis.get("confidence_level") or 0)
    score = float(analysis.get("warranty_score") or 0)

    _rect(slide, 7.6, 1.55, 5.4, 2.9,
          fill=RGBColor(0x14, 0x2A, 0x5E))
    _badge(slide, decision, 8.55, 1.75)
    _tb(slide, 7.8, 2.55, 5.0, 0.30,
        f"Confidence Level:    {confidence}%", size=11, color=WHITE)
    _tb(slide, 7.8, 2.88, 5.0, 0.30,
        f"Warranty Score:     {score:.1f} / 100",  size=11, color=WHITE)

    if not vin or vin == "N/A":
        _rect(slide, 7.6, 3.6, 5.4, 0.45, fill=AMBER_BG)
        _tb(slide, 7.75, 3.68, 5.15, 0.32,
            "⚠ VIN not found — manual entry required",
            size=9, bold=True, color=AMBER)

    if has_escalation:
        _rect(slide, ML, 5.85, W - ML, 0.55, fill=RED_BG)
        _tb(slide, 0.5, 5.96, W - 0.8, 0.38,
            "ESCALATION ALERT: High RPN (>200) or Low Confidence (<60%) — Engineering Review Mandatory",
            size=10, bold=True, color=RED)

    _tb(slide, ML, 7.12, W - 0.4, 0.28,
        f"Generated by AutoQA Warranty Pre-Analysis System  |  {generated_date}",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)


def _slide_case_info(prs, case_id, vin, extraction, analysis):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "CASE INFORMATION", case_id=case_id,
            subtitle=f"VIN: {vin}")

    _label(slide, ML, 1.22, "Customer Verbatim / Complaint")
    _body(slide, ML, 1.46, W - ML, 1.35,
          extraction.get("verbatim") or "Not provided", size=9)

    _label(slide, ML, 2.94, "DTC Fault Codes")
    _body(slide, ML, 3.18, 6.0, 0.52,
          extraction.get("dtc_codes") or "None detected", size=9)

    _label(slide, 6.65, 2.94, "Batch / Part Code")
    _body(slide, 6.65, 3.18, 6.35, 0.52,
          extraction.get("batch_code") or "Not identified", size=9)

    _label(slide, ML, 3.83, "Slide Content Summary")
    slide_texts = extraction.get("slide_texts") or []
    obs = "\n".join(t for t in slide_texts[:4] if t.strip()) or "See uploaded slides"
    _body(slide, ML, 4.07, W - ML, 2.2, obs[:900], size=8)

    _label(slide, ML, 6.38, "Risk Assessment")
    _body(slide, ML, 6.60, W - ML, 0.72,
          analysis.get("risk_assessment") or "N/A", size=8)


def _slide_photos(prs, images_b64):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FAILURE PART PHOTOS",
            subtitle="Extracted from uploaded dealer presentation")

    positions = [
        (0.3,  1.22), (4.7,  1.22), (9.1,  1.22),
        (0.3,  4.35), (4.7,  4.35), (9.1,  4.35),
    ]
    IMG_W, IMG_H = 4.05, 2.85

    placed = 0
    for i, pos in enumerate(positions):
        l, t = pos
        if i < len(images_b64):
            try:
                raw = base64.b64decode(images_b64[i])
                slide.shapes.add_picture(
                    io.BytesIO(raw), Inches(l), Inches(t),
                    Inches(IMG_W), Inches(IMG_H))
                placed += 1
            except Exception:
                pass
        # Empty cell placeholder
        if i >= len(images_b64) or placed <= i:
            _rect(slide, l, t, IMG_W, IMG_H, fill=NEAR_WHITE, line=LIGHT_GRAY)
            _tb(slide, l, t + IMG_H / 2 - 0.15, IMG_W, 0.3,
                "No Photo", size=10, color=MID_GRAY, align=PP_ALIGN.CENTER)

    if not images_b64:
        _tb(slide, ML, 3.8, W - ML, 0.5,
            "No images found in the uploaded PPT.",
            size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)


def _slide_issue(prs, case_id, analysis):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "ISSUE DESCRIPTION & FAILURE PHENOMENA", case_id=case_id)

    _label(slide, ML, 1.22, "AI-Generated Issue Description")
    _body(slide, ML, 1.46, W - ML, 1.65,
          analysis.get("issue_description") or "N/A")

    _label(slide, ML, 3.25, "Observed Failure Phenomena")
    _body(slide, ML, 3.49, W - ML, 1.65,
          analysis.get("failure_phenomena") or "N/A")

    _label(slide, ML, 5.28, "Suspected Components")
    comps = ", ".join(analysis.get("suspected_components") or []) or "None identified"
    _body(slide, ML, 5.52, W - ML, 0.68, comps, size=9)


def _slide_fta(prs, case_id, fta_data):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FAULT TREE ANALYSIS (FTA)",
            subtitle="Top-event decomposition of failure causation paths",
            case_id=case_id)

    try:
        png = generate_fta_image(fta_data)
        _embed_png(slide, png, ML, 1.22, W - ML, H - 1.5)
    except Exception as e:
        _body(slide, ML, 1.4, W - ML, 5.5, f"FTA diagram error: {e}", size=9)


def _slide_fishbone(prs, case_id, fishbone_data, issue_label="Failure Event"):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FISHBONE DIAGRAM — CAUSE & EFFECT ANALYSIS",
            subtitle="6M root cause classification",
            case_id=case_id)

    try:
        png = generate_fishbone_image(fishbone_data, effect_label=issue_label)
        _embed_png(slide, png, ML, 1.22, W - ML, H - 1.5)
    except Exception as e:
        _body(slide, ML, 1.4, W - ML, 5.5, f"Fishbone diagram error: {e}", size=9)


def _slide_5whys(prs, case_id, five_whys_data):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "5 WHY ROOT CAUSE ANALYSIS",
            subtitle="Iterative interrogation to trace root cause chains",
            case_id=case_id)

    try:
        png = generate_5whys_image(five_whys_data)
        _embed_png(slide, png, ML, 1.22, W - ML, H - 1.5)
    except Exception as e:
        _body(slide, ML, 1.4, W - ML, 5.5, f"5 Whys diagram error: {e}", size=9)


def _slide_components(prs, case_id, analysis):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "SUSPECTED COMPONENTS & RISK PROPAGATION", case_id=case_id)

    components = analysis.get("suspected_components") or []
    _label(slide, ML, 1.22, "Suspected Components")
    y = 1.46
    for comp in components[:14]:
        _rect(slide, ML, y, 0.22, 0.22, fill=STEEL_BLUE)
        _tb(slide, 0.62, y, 5.7, 0.24, comp, size=9, color=DARK_GRAY)
        y += 0.30
        if y > 5.8:
            break

    _label(slide, 6.6, 1.22, "Risk Assessment Narrative")
    _body(slide, 6.6, 1.46, 6.4, 5.3,
          analysis.get("risk_assessment") or "N/A", size=9)


def _slide_fmea(prs, case_id, fmea_data, has_escalation):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FMEA RISK SCORING",
            subtitle="Failure Mode & Effects Analysis — S × O × D = RPN",
            case_id=case_id)

    try:
        png = generate_fmea_image(fmea_data)
        _embed_png(slide, png, ML, 1.22, W - ML, H - 1.65)
    except Exception as e:
        _body(slide, ML, 1.4, W - ML, 5.5, f"FMEA table error: {e}", size=9)

    note = ("⚠  ESCALATION REQUIRED — RPN > 200 detected"
            if has_escalation else
            "RPN Color Code: Green <100 = Low | Amber 100–200 = Moderate | Red >200 = Critical")
    note_color = RED if has_escalation else MID_GRAY
    _tb(slide, ML, H - 0.38, W - ML, 0.28, note,
        size=7.5, bold=has_escalation, color=note_color)


def _slide_solutions(prs, case_id, solutions):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "SOLUTIONS & CORRECTIVE ACTIONS", case_id=case_id)

    sol = solutions or {}
    items = [
        ("Immediate Fix",     sol.get("immediate_fix") or "N/A"),
        ("Root Cause Fix",    sol.get("root_cause_fix") or "N/A"),
        ("Preventive Action", sol.get("preventive_action") or "N/A"),
        ("Responsibility",    sol.get("responsibility") or "N/A"),
    ]
    y = 1.22
    for label_text, content in items:
        _rect(slide, ML, y, W - ML, 0.28, fill=DARK_NAVY)
        _tb(slide, ML + 0.1, y + 0.04, 12.5, 0.22, label_text.upper(),
            size=8, bold=True, color=WHITE)
        _body(slide, ML, y + 0.28, W - ML, 0.85, content, size=9)
        y += 1.22


def _slide_decision(prs, case_id, analysis, has_escalation):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "WARRANTY DECISION & JUSTIFICATION", case_id=case_id)

    decision   = analysis.get("warranty_decision") or "N/A"
    confidence = int(analysis.get("confidence_level") or 0)
    score      = float(analysis.get("warranty_score") or 0)

    _badge(slide, decision, ML, 1.22)
    _tb(slide, 4.2, 1.27, 4.5, 0.28,
        f"Confidence Level: {confidence}%", size=12, color=DARK_GRAY)
    _tb(slide, 4.2, 1.60, 4.5, 0.28,
        f"Warranty Score: {score:.1f} / 100", size=12, color=DARK_GRAY)

    status_color = RED if has_escalation else GREEN
    status_bg    = RED_BG if has_escalation else GREEN_BG
    status_text  = "ESCALATION REQUIRED" if has_escalation else "STANDARD PROCESSING"
    _rect(slide, 8.8, 1.22, 4.2, 0.65, fill=status_bg)
    _tb(slide, 8.8, 1.30, 4.2, 0.5, status_text,
        size=11, bold=True, color=status_color, align=PP_ALIGN.CENTER)

    _rect(slide, ML, 2.05, W - ML, 0.04, fill=LIGHT_GRAY)
    _label(slide, ML, 2.18, "Warranty Decision Justification")
    _body(slide, ML, 2.42, W - ML, 2.1,
          analysis.get("conclusion") or "N/A", size=10)

    _label(slide, ML, 4.65, "Executive Summary")
    _body(slide, ML, 4.89, W - ML, 1.9,
          analysis.get("report_summary") or "N/A", size=9)


def _slide_summary(prs, case_data, analysis, extraction, has_escalation, generated_date):
    slide = _blank(prs)
    _bg(slide, DARK_NAVY)
    _rect(slide, 0, 0, 0.14, H, fill=STEEL_BLUE)

    _tb(slide, 0.45, 0.25, 12.5, 0.65,
        "FINAL SUMMARY — SUBMISSION READY",
        size=22, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _rect(slide, 0.45, 0.9, 12.5, 0.03, fill=STEEL_BLUE)

    vin      = case_data.get("vin") or "N/A"
    case_id  = case_data.get("case_id") or "N/A"
    dealer   = case_data.get("dealer_name") or "N/A"
    date     = case_data.get("report_date") or "N/A"
    decision = analysis.get("warranty_decision") or "N/A"
    conf     = int(analysis.get("confidence_level") or 0)
    score    = float(analysis.get("warranty_score") or 0)
    comps    = ", ".join(analysis.get("suspected_components") or []) or "N/A"

    rows = [
        ("Case ID",              case_id),
        ("VIN",                  vin),
        ("Dealer",               dealer),
        ("Report Date",          date),
        ("Mileage",              case_data.get("km") or "N/A"),
        ("Registration",         case_data.get("registration") or "N/A"),
        ("DTC Codes",            extraction.get("dtc_codes") or "None"),
        ("Warranty Decision",    decision),
        ("Confidence Level",     f"{conf}%"),
        ("Warranty Score",       f"{score:.1f} / 100"),
        ("Suspected Components", comps[:60]),
        ("Critical FMEA Flags",  "Yes — Escalation Required" if has_escalation else "None"),
    ]

    y = 1.05
    for label_text, value in rows:
        _tb(slide, 0.45, y, 2.8, 0.27, label_text,
            size=8.5, bold=True, color=LIGHT_BLUE)
        _tb(slide, 3.35, y, 4.6, 0.27, value,
            size=8.5, color=WHITE)
        _rect(slide, 0.45, y + 0.27, 7.45, 0.01, fill=RGBColor(0x2A, 0x3E, 0x7A))
        y += 0.29

    # Right panel
    rec_bg   = RED_BG if has_escalation else GREEN_BG
    rec_fg   = RED    if has_escalation else GREEN
    rec_text = ("ESCALATE — Engineering review mandatory before claim adjudication."
                if has_escalation else
                "PROCEED — Claim may be adjudicated under standard warranty policy.")
    _tb(slide, 8.3, 1.05, 4.8, 0.28, "RECOMMENDATION",
        size=8, bold=True, color=LIGHT_BLUE)
    _rect(slide, 8.3, 1.33, 4.8, 0.82, fill=rec_bg)
    _tb(slide, 8.45, 1.42, 4.55, 0.65, rec_text,
        size=9, bold=True, color=rec_fg)

    _tb(slide, 8.3, 2.28, 4.8, 0.28, "EXECUTIVE SUMMARY",
        size=8, bold=True, color=LIGHT_BLUE)
    _body(slide, 8.3, 2.56, 4.8, 3.9,
          analysis.get("report_summary") or "N/A", size=8)

    _tb(slide, ML, 7.12, W - 0.4, 0.28,
        f"CONFIDENTIAL — AutoQA Warranty Pre-Analysis  |  Generated: {generated_date}  |  Case: {case_id}",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Main entry point ──────────────────────────────────────────────────────────

def generate_ppt(case_data: dict, extraction: dict, analysis: dict,
                 images_b64: list) -> bytes:
    prs = Presentation()
    prs.slide_width  = Inches(W)
    prs.slide_height = Inches(H)

    case_id    = case_data.get("case_id") or "N/A"
    vin        = case_data.get("vin") or "N/A"
    confidence = int(analysis.get("confidence_level") or 0)
    fmea       = analysis.get("fmea_scores") or []
    has_esc    = any(f.get("rpn", 0) > 200 for f in fmea) or confidence < 60
    gen_date   = datetime.utcnow().strftime("%B %d, %Y")

    fta_data      = analysis.get("fta_tree") or {}
    fishbone_data = analysis.get("fishbone") or {}
    five_whys     = analysis.get("five_whys") or []
    issue_label   = (analysis.get("issue_description") or "Failure Event")[:50]

    # Slide 1 — Cover
    _slide_cover(prs, case_data, analysis, has_esc, gen_date)
    # Slide 2 — Case Information
    _slide_case_info(prs, case_id, vin, extraction, analysis)
    # Slide 3 — Photos (3×2 grid)
    _slide_photos(prs, images_b64[:6])
    # Slide 4 — Issue & Phenomena
    _slide_issue(prs, case_id, analysis)
    # Slide 5 — FTA (matplotlib image)
    _slide_fta(prs, case_id, fta_data)
    # Slide 6 — Fishbone (matplotlib image)
    _slide_fishbone(prs, case_id, fishbone_data, issue_label)
    # Slide 7 — 5 Whys (matplotlib image)
    _slide_5whys(prs, case_id, five_whys)
    # Slide 8 — Suspected Components
    _slide_components(prs, case_id, analysis)
    # Slide 9 — FMEA (matplotlib table image)
    _slide_fmea(prs, case_id, fmea, has_esc)
    # Slide 10 — Solutions
    _slide_solutions(prs, case_id, analysis.get("solutions") or {})
    # Slide 11 — Warranty Decision
    _slide_decision(prs, case_id, analysis, has_esc)
    # Slide 12 — Final Summary
    _slide_summary(prs, case_data, analysis, extraction, has_esc, gen_date)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()
