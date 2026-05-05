"""generator.py — 12-slide Automotive Warranty Pre-Analysis PPT (native shapes only)."""
import io
import re
import base64
from datetime import datetime, timedelta
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_CONNECTOR_TYPE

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
CAT_COLORS = [
    RGBColor(0x1A, 0x5F, 0x9C),  # Material   — steel blue
    RGBColor(0x1A, 0x7A, 0x5A),  # Method     — teal
    RGBColor(0x7A, 0x3A, 0x1A),  # Machine    — brown
    RGBColor(0x5A, 0x1A, 0x7A),  # Man        — purple
    RGBColor(0x1A, 0x5A, 0x7A),  # Environment— slate
    RGBColor(0x7A, 0x5A, 0x1A),  # Measurement— olive
]

W  = 13.33
H  = 7.5
ML = 0.3
FOOTER_Y = 7.10   # nothing below this line


# ── Low-level helpers ──────────────────────────────────────────────────────────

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
    parts = []
    if case_id:
        parts.append(f"Case: {case_id}")
    if subtitle:
        parts.append(subtitle)
    if parts:
        _tb(slide, ML, 0.62, W - 0.6, 0.30, "  |  ".join(parts),
            size=8, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    _rect(slide, 0, 1.1, W, 0.04, fill=STEEL_BLUE)


def _label(slide, l, t, text):
    _tb(slide, l, t, 12, 0.22, text.upper(), size=7, bold=True, color=STEEL_BLUE)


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


def _connector(slide, x1, y1, x2, y2, color=None, width_pt=1.5):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR_TYPE.STRAIGHT,
        Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = color or DARK_GRAY
    conn.line.width = Pt(width_pt)
    return conn


def _progress_bar(slide, l, t, w, h, value, max_val=100,
                  bar_color=STEEL_BLUE, bg_color=LIGHT_GRAY):
    """Draw a horizontal progress bar."""
    _rect(slide, l, t, w, h, fill=bg_color)
    fill_w = max(0.05, w * min(value, max_val) / max_val)
    _rect(slide, l, t, fill_w, h, fill=bar_color)


def _cell_fill(cell, rgb: RGBColor):
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb


def _cell_write(cell, text, size=9, bold=False, color=DARK_GRAY,
                align=PP_ALIGN.LEFT):
    cell.text = str(text) if text else " "
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    if p.runs:
        r = p.runs[0]
    else:
        r = p.add_run()
        r.text = str(text) if text else " "
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color


# ── Utility ────────────────────────────────────────────────────────────────────

def _extract_concern_code(slide_texts: list) -> str | None:
    """Extract a concern/case code from slide 1 — e.g. BSALT, WRN-01."""
    if not slide_texts:
        return None
    text = slide_texts[0] if slide_texts else ""
    SKIP = {"VIN", "KM", "REG", "DATE", "DEALER", "CASE", "THE", "FOR", "AND",
             "NOT", "DTC", "PPT", "NO", "PDF", "NEW", "OLD", "YES", "BMU",
             "ABS", "EPS", "SRS", "ESC"}
    m = re.search(r'\b([A-Z]{3,8}(?:[\-_][A-Z0-9]{1,6})?)\b', text)
    if m and m.group(1) not in SKIP:
        return m.group(1)
    return None


def _next_review_date(report_date_str: str | None) -> str | None:
    if not report_date_str:
        return None
    fmts = ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y",
            "%B %d, %Y", "%d %B %Y", "%d %b %Y"]
    for fmt in fmts:
        try:
            dt = datetime.strptime(report_date_str.strip(), fmt)
            return (dt + timedelta(days=7)).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return None


def _photo_labels(slide_texts: list, n: int) -> list:
    """Derive photo labels from slide titles in extraction."""
    labels = []
    for text in slide_texts:
        lines = [ln.strip() for ln in text.split('\n') if ln.strip()]
        title = None
        for line in lines[:4]:
            # Short, not a sentence, not a number
            if 4 <= len(line) <= 45 and not line.endswith('.'):
                clean = re.sub(r'(?i)\b(BACKUP\s*PHOTOS?|CONCERN\s*PHOTO|PHOTO)\b', '', line).strip()
                if len(clean) > 3:
                    title = clean[:35]
                    break
        if title:
            labels.append(title)
    while len(labels) < n:
        labels.append(f"Photo {len(labels) + 1}")
    return labels[:n]


# ── Slide 1 — Cover ────────────────────────────────────────────────────────────

def _slide_cover(prs, case_data, analysis, has_esc, max_rpn, ai_incomplete,
                 concern_code, next_review, gen_date):
    slide = _blank(prs)
    _bg(slide, DARK_NAVY)
    _rect(slide, 0, 0, 0.14, H, fill=STEEL_BLUE)

    _tb(slide, 0.45, 0.35, 12.5, 0.75,
        "AUTOMOTIVE WARRANTY PRE-ANALYSIS REPORT",
        size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _tb(slide, 0.45, 1.14, 12.5, 0.3,
        "Confidential — Authorized Personnel Only",
        size=10, italic=True, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    _rect(slide, 0.45, 1.50, 12.5, 0.03, fill=STEEL_BLUE)

    # Left data panel — BUG 1/2/10 fix: specific missing labels, extra fields
    vin = case_data.get("vin")
    vin_display = vin if vin else "MISSING — Enter Manually"
    vin_color   = AMBER if not vin else WHITE

    report_date = case_data.get("report_date") or "Not found"
    review_date = next_review or "—"

    fields = [
        ("VIN",             vin_display,                          vin_color),
        ("REGISTRATION",    case_data.get("registration") or "—", WHITE),
        ("CASE ID",         case_data.get("case_id") or "—",      WHITE),
        ("CONCERN CODE",    concern_code or "—",                  WHITE),
        ("DEALER",          case_data.get("dealer_name") or "—",  WHITE),
        ("DATE",            report_date,                           WHITE),
        ("NEXT REVIEW",     review_date,                           WHITE),
        ("MILEAGE",         case_data.get("km") or "—",           WHITE),
        ("GENERATED",       gen_date,                              LIGHT_BLUE),
    ]
    y = 1.67
    for label, value, val_color in fields:
        _tb(slide, 0.45, y, 2.1, 0.26, label,
            size=7.5, bold=True, color=LIGHT_BLUE)
        _tb(slide, 2.55, y, 4.6, 0.26, str(value),
            size=8.5, color=val_color)
        y += 0.285

    # Right panel — decision + scores
    decision   = analysis.get("warranty_decision") or "—"
    confidence = int(analysis.get("confidence_level") or 0)
    score      = float(analysis.get("warranty_score") or 0)

    _rect(slide, 7.5, 1.5, 5.5, 3.55, fill=RGBColor(0x14, 0x2A, 0x5E))
    _badge(slide, decision, 8.4, 1.7)

    _tb(slide, 7.7, 2.55, 5.1, 0.28,
        f"Confidence Level:  {confidence}%", size=11, color=WHITE)
    # BUG 10 — warranty score progress bar
    _tb(slide, 7.7, 2.88, 5.1, 0.28,
        f"Warranty Score:    {score:.1f} / 100", size=11, color=WHITE)
    score_color = (GREEN if score >= 60 else (AMBER if score >= 40 else RED))
    _progress_bar(slide, 7.7, 3.22, 5.0, 0.18, score, 100, score_color, LIGHT_GRAY)
    _tb(slide, 12.72, 3.20, 0.5, 0.22,
        f"{score:.0f}", size=7, color=LIGHT_BLUE)

    # BUG 7 — AI incomplete warning
    if ai_incomplete:
        _rect(slide, 7.5, 3.8, 5.5, 0.52, fill=AMBER_BG)
        _tb(slide, 7.65, 3.88, 5.2, 0.36,
            "⚠ AI RESPONSE INCOMPLETE — Rerun Analysis",
            size=9, bold=True, color=AMBER)
    elif not vin:
        _rect(slide, 7.5, 3.8, 5.5, 0.42, fill=AMBER_BG)
        _tb(slide, 7.65, 3.87, 5.2, 0.30,
            "⚠ VIN not found — manual entry required",
            size=9, bold=True, color=AMBER)

    # BUG 8 — escalation banner only when threshold breached; green bar otherwise
    esc_reasons = []
    if max_rpn > 200:
        esc_reasons.append(f"Max RPN = {max_rpn} (>200)")
    if confidence < 60:
        esc_reasons.append(f"Confidence = {confidence}% (<60%)")

    if esc_reasons:
        _rect(slide, ML, 5.70, W - ML, 0.60, fill=RED_BG)
        _tb(slide, 0.5, 5.80, W - 0.8, 0.42,
            f"ESCALATION ALERT: {' & '.join(esc_reasons)} — Engineering Review Mandatory",
            size=10, bold=True, color=RED)
    else:
        _rect(slide, ML, 5.70, W - ML, 0.45, fill=GREEN_BG)
        _tb(slide, 0.5, 5.77, W - 0.8, 0.32,
            "✓ WITHIN WARRANTY THRESHOLD — Standard claim processing approved",
            size=10, bold=True, color=GREEN)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Generated by AutoQA Warranty Pre-Analysis System  |  {gen_date}",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Slide 2 — Case Information (BUG 5 fixed) ──────────────────────────────────

def _slide_case_info(prs, case_id, vin, extraction, analysis):
    slide = _blank(prs)
    _bg(slide, WHITE)
    vin_sub = f"VIN: {vin}" if vin else "VIN: MISSING"
    _header(slide, "CASE INFORMATION", case_id=case_id, subtitle=vin_sub)

    # Customer Verbatim — min 1.5" height
    _label(slide, ML, 1.22, "Customer Verbatim / Complaint")
    _body(slide, ML, 1.44, W - ML, 1.5,
          extraction.get("verbatim") or "Not provided", size=9)

    # DTC — min 1.0" height; BUG 3 applied — clean codes only
    dtc_raw = extraction.get("dtc_codes")
    dtc_text = dtc_raw if dtc_raw else "No DTC codes detected"
    _label(slide, ML, 3.05, "DTC Fault Codes")
    _body(slide, ML, 3.27, 6.2, 1.0, dtc_text, size=9)

    # Batch / Part Code
    _label(slide, 6.7, 3.05, "Batch / Part Code")
    _body(slide, 6.7, 3.27, 6.3, 1.0,
          extraction.get("batch_code") or "Not identified", size=9)

    # Brief analysis ref (no slide dump, no risk assessment — BUG 5)
    _label(slide, ML, 4.38, "AI Decision Summary")
    summary = (analysis.get("conclusion") or analysis.get("report_summary") or "Pending analysis")
    _body(slide, ML, 4.60, W - ML, 1.65, summary[:600], size=9)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Case {case_id} — Confidential Warranty Pre-Analysis",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Slide 3 — Photos (BUG 6 fixed) ───────────────────────────────────────────

def _slide_photos(prs, images_b64, slide_texts=None):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FAILURE PART PHOTOS",
            subtitle="Extracted from uploaded dealer presentation")

    IMG_W = 4.05
    IMG_H = 2.55          # was 2.85 — BUG 6 fix
    ROW2_Y = 4.10         # was 4.35 — BUG 6 fix
    LABEL_H = 0.25

    positions = [
        (0.30, 1.22), (4.70, 1.22), (9.10, 1.22),
        (0.30, ROW2_Y), (4.70, ROW2_Y), (9.10, ROW2_Y),
    ]
    n = len(images_b64)
    labels = _photo_labels(slide_texts or [], 6)

    for i, (l, t) in enumerate(positions):
        if i < n:
            try:
                raw = base64.b64decode(images_b64[i])
                slide.shapes.add_picture(
                    io.BytesIO(raw), Inches(l), Inches(t),
                    Inches(IMG_W), Inches(IMG_H))
            except Exception:
                _rect(slide, l, t, IMG_W, IMG_H, fill=NEAR_WHITE, line=LIGHT_GRAY)
                _tb(slide, l, t + IMG_H / 2 - 0.15, IMG_W, 0.3,
                    "Photo unavailable", size=10, color=MID_GRAY,
                    align=PP_ALIGN.CENTER)
        else:
            _rect(slide, l, t, IMG_W, IMG_H, fill=NEAR_WHITE, line=LIGHT_GRAY)
            _tb(slide, l, t + IMG_H / 2 - 0.15, IMG_W, 0.3,
                "No Photo", size=10, color=MID_GRAY, align=PP_ALIGN.CENTER)

        # Label below each photo — BUG 6
        label_y = t + IMG_H + 0.03
        if label_y + LABEL_H <= FOOTER_Y:
            _rect(slide, l, label_y, IMG_W, LABEL_H, fill=DARK_NAVY)
            _tb(slide, l + 0.05, label_y + 0.03, IMG_W - 0.1, LABEL_H - 0.05,
                labels[i] if i < len(labels) else f"Photo {i+1}",
                size=7, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        "All photos extracted from the dealer-submitted escalation presentation.",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Slide 4 — Issue & Phenomena ───────────────────────────────────────────────

def _slide_issue(prs, case_id, analysis):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "ISSUE DESCRIPTION & FAILURE PHENOMENA", case_id=case_id)

    _label(slide, ML, 1.22, "AI-Generated Issue Description")
    _body(slide, ML, 1.44, W - ML, 1.65, analysis.get("issue_description") or "N/A")

    _label(slide, ML, 3.22, "Observed Failure Phenomena")
    _body(slide, ML, 3.44, W - ML, 1.65, analysis.get("failure_phenomena") or "N/A")

    _label(slide, ML, 5.22, "Suspected Components")
    comps = ", ".join(analysis.get("suspected_components") or []) or "None identified"
    _body(slide, ML, 5.44, W - ML, 0.75, comps, size=9)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Case {case_id}", size=7, italic=True, color=MID_GRAY,
        align=PP_ALIGN.CENTER)


# ── Slide 5 — FTA native (BUG 4 fixed) ───────────────────────────────────────

def _draw_fta_native(slide, fta_data):
    if not fta_data or not fta_data.get("node"):
        _body(slide, ML, 1.3, W - ML, 5.5, "No FTA data available", size=11)
        return

    top_label = fta_data.get("node", "Top Event")[:60]
    children  = fta_data.get("children") or []

    BOX_H = 0.60
    GAP_V = 1.10

    # Level 1 — top event (centered, red)
    top_w = 5.0
    top_x = (W - top_w) / 2
    top_y = 1.35
    _rect(slide, top_x, top_y, top_w, BOX_H, fill=RED_BG, line=RED, line_w=2.0)
    _tb(slide, top_x + 0.1, top_y + 0.08, top_w - 0.2, BOX_H - 0.15,
        top_label, size=9, bold=True, color=RED, align=PP_ALIGN.CENTER)

    mid_nodes = children[:3]
    if not mid_nodes:
        return

    # Level 2 — intermediate (amber)
    n_mid  = len(mid_nodes)
    mid_w  = min(3.8, (W - 1.0) / n_mid - 0.3)
    total  = n_mid * mid_w + (n_mid - 1) * 0.35
    mid_x0 = (W - total) / 2
    mid_y  = top_y + BOX_H + GAP_V

    for i, node in enumerate(mid_nodes):
        mx = mid_x0 + i * (mid_w + 0.35)
        my = mid_y
        mid_label = (node.get("node") or "")[:45]

        _rect(slide, mx, my, mid_w, BOX_H, fill=AMBER_BG, line=AMBER, line_w=1.5)
        _tb(slide, mx + 0.08, my + 0.08, mid_w - 0.16, BOX_H - 0.15,
            mid_label, size=8, bold=True, color=AMBER, align=PP_ALIGN.CENTER)

        # Connector: top bottom-center → this top-center
        _connector(slide,
                   top_x + top_w / 2, top_y + BOX_H,
                   mx + mid_w / 2,    my,
                   color=DARK_GRAY, width_pt=1.2)

        # Level 3 — leaves (light gray)
        leaves = (node.get("children") or [])[:2]
        if not leaves:
            continue

        n_leaf    = len(leaves)
        leaf_w    = min(mid_w, 2.6)
        total_l   = n_leaf * leaf_w + (n_leaf - 1) * 0.15
        leaf_x0   = mx + (mid_w - total_l) / 2
        leaf_y    = my + BOX_H + GAP_V - 0.2

        if leaf_y + BOX_H > FOOTER_Y - 0.4:
            leaf_y = FOOTER_Y - BOX_H - 0.5

        for j, leaf in enumerate(leaves):
            lx = leaf_x0 + j * (leaf_w + 0.15)
            ly = leaf_y
            leaf_label = (leaf.get("node") or "")[:40]

            _rect(slide, lx, ly, leaf_w, BOX_H - 0.05,
                  fill=LIGHT_GRAY, line=MID_GRAY)
            _tb(slide, lx + 0.08, ly + 0.07, leaf_w - 0.16, BOX_H - 0.18,
                leaf_label, size=7.5, color=DARK_GRAY, align=PP_ALIGN.CENTER)

            _connector(slide,
                       mx + mid_w / 2, my + BOX_H,
                       lx + leaf_w / 2, ly,
                       color=MID_GRAY, width_pt=1.0)

    # Legend
    legend_y = FOOTER_Y - 0.3
    for i, (fc, bc, label) in enumerate([
        (RED,      RED_BG,    "Critical Path"),
        (AMBER,    AMBER_BG,  "Contributing Factor"),
        (MID_GRAY, LIGHT_GRAY,"Root / Eliminated"),
    ]):
        lx = ML + i * 3.5
        _rect(slide, lx, legend_y, 0.18, 0.18, fill=bc, line=fc)
        _tb(slide, lx + 0.22, legend_y, 2.8, 0.20, label, size=7, color=DARK_GRAY)


def _slide_fta(prs, case_id, fta_data):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FAULT TREE ANALYSIS (FTA)",
            subtitle="Top-event decomposition of failure causation paths",
            case_id=case_id)
    _draw_fta_native(slide, fta_data)


# ── Slide 6 — Fishbone native table (BUG 4 fixed) ────────────────────────────

def _slide_fishbone(prs, case_id, fishbone_data, issue_label="Failure Event"):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FISHBONE DIAGRAM — CAUSE & EFFECT ANALYSIS",
            subtitle="6M root cause classification",
            case_id=case_id)

    categories = ["Material", "Method", "Machine", "Man", "Environment", "Measurement"]
    n_rows = len(categories) + 1
    n_cols = 2
    tbl_l  = ML
    tbl_t  = 1.22
    tbl_w  = W - 0.6
    tbl_h  = FOOTER_Y - 1.35

    tshape = slide.shapes.add_table(
        n_rows, n_cols,
        Inches(tbl_l), Inches(tbl_t),
        Inches(tbl_w), Inches(tbl_h))
    tbl = tshape.table
    tbl.columns[0].width = Inches(2.2)
    tbl.columns[1].width = Inches(tbl_w - 2.2)

    # Header
    _cell_fill(tbl.cell(0, 0), DARK_NAVY)
    _cell_write(tbl.cell(0, 0), "CAUSE CATEGORY",
                size=9, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    _cell_fill(tbl.cell(0, 1), DARK_NAVY)
    _cell_write(tbl.cell(0, 1),
                f"ROOT CAUSE / CONTRIBUTING FACTORS  —  Effect: {issue_label[:50]}",
                size=9, bold=True, color=WHITE)

    alt = [NEAR_WHITE, WHITE]
    for i, cat in enumerate(categories):
        ri = i + 1
        cause = (fishbone_data.get(cat)
                 or fishbone_data.get(cat.lower())
                 or "No data provided.")
        cat_cell = tbl.cell(ri, 0)
        _cell_fill(cat_cell, CAT_COLORS[i])
        _cell_write(cat_cell, cat.upper(),
                    size=9, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        cause_cell = tbl.cell(ri, 1)
        _cell_fill(cause_cell, alt[i % 2])
        _cell_write(cause_cell, str(cause)[:220], size=8.5, color=DARK_GRAY)


# ── Slide 7 — 5 Whys native (BUG 4 fixed) ────────────────────────────────────

def _slide_5whys(prs, case_id, five_whys_data):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "5 WHY ROOT CAUSE ANALYSIS",
            subtitle="Iterative interrogation to trace root cause chains",
            case_id=case_id)

    chains = (five_whys_data or [])[:3]
    if not chains:
        _body(slide, ML, 1.3, W - ML, 5.5, "No 5-Why data available", size=11)
        return

    n      = len(chains)
    col_w  = (W - 0.6) / n - 0.2
    BOX_H  = 0.68
    ARROW_H = 0.18
    total_col_h = 5 * BOX_H + 4 * ARROW_H  # for 5 boxes

    for ci, chain in enumerate(chains):
        cx = ML + ci * (col_w + 0.2)
        root = (chain.get("root_cause") or f"Chain {ci + 1}")[:35]
        whys = chain.get("chain") or []

        # Chain header
        _rect(slide, cx, 1.22, col_w, 0.30, fill=DARK_NAVY)
        _tb(slide, cx + 0.08, 1.25, col_w - 0.16, 0.24,
            f"CHAIN {ci+1}: {root}", size=7.5, bold=True, color=WHITE)

        box_y = 1.60
        for wi in range(5):
            text = whys[wi] if wi < len(whys) else "—"
            is_last = (wi == 4)

            fill  = RED_BG    if is_last else LIGHT_BLUE
            txt_c = RED       if is_last else DARK_NAVY
            bdr   = RED       if is_last else STEEL_BLUE

            _rect(slide, cx, box_y, col_w, BOX_H, fill=fill, line=bdr, line_w=1.0)
            _tb(slide, cx + 0.08, box_y + 0.05, col_w - 0.16, BOX_H - 0.1,
                f"Why {wi+1}: {str(text)[:90]}", size=7.5, color=txt_c)

            if not is_last:
                # Downward arrow stub
                arr_x = cx + col_w / 2 - 0.06
                arr_y = box_y + BOX_H
                _rect(slide, arr_x, arr_y, 0.12, ARROW_H, fill=STEEL_BLUE)

            box_y += BOX_H + ARROW_H

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Case {case_id}", size=7, italic=True, color=MID_GRAY,
        align=PP_ALIGN.CENTER)


# ── Slide 8 — Components & Risk ───────────────────────────────────────────────

def _slide_components(prs, case_id, analysis):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "SUSPECTED COMPONENTS & RISK PROPAGATION", case_id=case_id)

    components = analysis.get("suspected_components") or []
    _label(slide, ML, 1.22, "Suspected Components")
    y = 1.46
    for comp in components[:14]:
        _rect(slide, ML, y, 0.22, 0.22, fill=STEEL_BLUE)
        _tb(slide, 0.62, y, 5.6, 0.24, comp, size=9, color=DARK_GRAY)
        y += 0.30
        if y > 6.0:
            break

    _label(slide, 6.6, 1.22, "Risk Assessment Narrative")
    _body(slide, 6.6, 1.46, 6.4, FOOTER_Y - 1.6,
          analysis.get("risk_assessment") or "N/A", size=9)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Case {case_id}", size=7, italic=True, color=MID_GRAY,
        align=PP_ALIGN.CENTER)


# ── Slide 9 — FMEA native table (BUG 4 & 8 fixed) ────────────────────────────

def _slide_fmea(prs, case_id, fmea_data, has_esc, max_rpn):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "FMEA RISK SCORING",
            subtitle="Failure Mode & Effects Analysis — S × O × D = RPN",
            case_id=case_id)

    rows = (fmea_data or [])[:10]
    if not rows:
        _body(slide, ML, 1.25, W - ML, 5.5, "No FMEA data available", size=11)
    else:
        n_data = len(rows)
        n_rows = n_data + 1
        n_cols = 7

        col_widths = [2.3, 3.5, 0.60, 0.60, 0.60, 0.73, 2.0]  # ≈ 10.33"
        tbl_w = sum(col_widths)
        tbl_l = (W - tbl_w) / 2
        tbl_t = 1.22
        tbl_h = FOOTER_Y - 1.55

        tshape = slide.shapes.add_table(
            n_rows, n_cols,
            Inches(tbl_l), Inches(tbl_t),
            Inches(tbl_w), Inches(tbl_h))
        tbl = tshape.table
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = Inches(cw)

        # Header row
        hdrs = ["COMPONENT", "FAILURE MODE", "S", "O", "D", "RPN", "CATEGORY"]
        for ci, hdr in enumerate(hdrs):
            cell = tbl.cell(0, ci)
            _cell_fill(cell, DARK_NAVY)
            _cell_write(cell, hdr, size=8.5, bold=True, color=WHITE,
                        align=PP_ALIGN.CENTER)

        alt_bgs = [NEAR_WHITE, WHITE]
        for ri, row_data in enumerate(rows):
            rpn = int(row_data.get("rpn", 0))
            if rpn > 200:
                rpn_bg, rpn_fg = RED_BG,   RED
            elif rpn > 100:
                rpn_bg, rpn_fg = AMBER_BG, AMBER
            else:
                rpn_bg, rpn_fg = GREEN_BG, GREEN

            row_bg = alt_bgs[ri % 2]
            values = [
                (row_data.get("component",    "")[:35], PP_ALIGN.LEFT,   False, row_bg,  DARK_GRAY),
                (row_data.get("failure_mode", "")[:50], PP_ALIGN.LEFT,   False, row_bg,  DARK_GRAY),
                (str(row_data.get("severity",    "")),  PP_ALIGN.CENTER, False, row_bg,  DARK_GRAY),
                (str(row_data.get("occurrence",  "")),  PP_ALIGN.CENTER, False, row_bg,  DARK_GRAY),
                (str(row_data.get("detection",   "")),  PP_ALIGN.CENTER, False, row_bg,  DARK_GRAY),
                (str(rpn),                               PP_ALIGN.CENTER, True,  rpn_bg,  rpn_fg),
                (row_data.get("category",  "")[:25],    PP_ALIGN.LEFT,   False, row_bg,  DARK_GRAY),
            ]
            for ci, (val, align, bold, bg, fg) in enumerate(values):
                cell = tbl.cell(ri + 1, ci)
                _cell_fill(cell, bg)
                _cell_write(cell, val, size=8, bold=bold, color=fg, align=align)

    # BUG 8 — footer: specific reason
    if has_esc:
        reasons = []
        if max_rpn > 200:
            reasons.append(f"RPN={max_rpn}>200")
        note = ("⚠  ESCALATION REQUIRED — " + ", ".join(reasons)
                if reasons else "⚠  ESCALATION REQUIRED — Low Confidence Detected")
        _tb(slide, ML, FOOTER_Y - 0.02, W - ML, 0.28,
            note, size=7.5, bold=True, color=RED)
    else:
        _tb(slide, ML, FOOTER_Y - 0.02, W - ML, 0.28,
            "RPN Color Code:  Green = Low (<100)  |  Amber = Moderate (100–200)  |  Red = Critical (>200)",
            size=7.5, color=MID_GRAY)


# ── Slide 10 — Solutions ──────────────────────────────────────────────────────

def _slide_solutions(prs, case_id, solutions):
    slide = _blank(prs)
    _bg(slide, WHITE)
    _header(slide, "SOLUTIONS & CORRECTIVE ACTIONS", case_id=case_id)

    sol = solutions or {}
    items = [
        ("Immediate Fix",     sol.get("immediate_fix")      or "N/A"),
        ("Root Cause Fix",    sol.get("root_cause_fix")     or "N/A"),
        ("Preventive Action", sol.get("preventive_action")  or "N/A"),
        ("Responsibility",    sol.get("responsibility")     or "N/A"),
    ]
    y = 1.22
    for label_text, content in items:
        _rect(slide, ML, y, W - ML, 0.28, fill=DARK_NAVY)
        _tb(slide, ML + 0.1, y + 0.04, 12.5, 0.22, label_text.upper(),
            size=8, bold=True, color=WHITE)
        _body(slide, ML, y + 0.28, W - ML, 0.82, content, size=9)
        y += 1.18

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Case {case_id}", size=7, italic=True, color=MID_GRAY,
        align=PP_ALIGN.CENTER)


# ── Slide 11 — Warranty Decision ──────────────────────────────────────────────

def _slide_decision(prs, case_id, analysis, has_esc):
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
        f"Warranty Score:   {score:.1f} / 100", size=12, color=DARK_GRAY)

    status_color = RED if has_esc else GREEN
    status_bg    = RED_BG if has_esc else GREEN_BG
    status_text  = "ESCALATION REQUIRED" if has_esc else "STANDARD PROCESSING"
    _rect(slide, 8.8, 1.22, 4.2, 0.65, fill=status_bg)
    _tb(slide, 8.8, 1.30, 4.2, 0.5, status_text,
        size=11, bold=True, color=status_color, align=PP_ALIGN.CENTER)

    _rect(slide, ML, 2.05, W - ML, 0.04, fill=LIGHT_GRAY)
    _label(slide, ML, 2.18, "Warranty Decision Justification")
    _body(slide, ML, 2.42, W - ML, 2.1,
          analysis.get("conclusion") or "N/A", size=10)

    _label(slide, ML, 4.65, "Executive Summary")
    _body(slide, ML, 4.89, W - ML, FOOTER_Y - 5.05,
          analysis.get("report_summary") or "N/A", size=9)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"Case {case_id}", size=7, italic=True, color=MID_GRAY,
        align=PP_ALIGN.CENTER)


# ── Slide 12 — Final Summary (BUG 9 fixed) ────────────────────────────────────

def _slide_summary(prs, case_data, analysis, extraction, has_esc, gen_date):
    slide = _blank(prs)
    _bg(slide, DARK_NAVY)
    _rect(slide, 0, 0, 0.14, H, fill=STEEL_BLUE)

    _tb(slide, 0.45, 0.25, 12.5, 0.65,
        "FINAL SUMMARY — SUBMISSION READY",
        size=22, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _rect(slide, 0.45, 0.9, 12.5, 0.03, fill=STEEL_BLUE)

    case_id  = case_data.get("case_id") or "—"
    vin      = case_data.get("vin") or "MISSING"
    decision = analysis.get("warranty_decision") or "—"
    conf     = int(analysis.get("confidence_level") or 0)
    score    = float(analysis.get("warranty_score") or 0)

    # BUG 9 — no truncation on components; use clean DTC
    comps  = ", ".join(analysis.get("suspected_components") or []) or "—"
    dtc    = extraction.get("dtc_codes") or "No DTC codes detected"

    rows = [
        ("Case ID",              case_id),
        ("VIN",                  vin),
        ("Registration",         case_data.get("registration") or "—"),
        ("Dealer",               case_data.get("dealer_name") or "—"),
        ("Report Date",          case_data.get("report_date") or "—"),
        ("Mileage",              case_data.get("km") or "—"),
        ("DTC Codes",            dtc),           # BUG 9: clean codes only
        ("Warranty Decision",    decision),
        ("Confidence Level",     f"{conf}%"),
        ("Warranty Score",       f"{score:.1f} / 100"),
        ("Suspected Components", comps),         # BUG 9: no [:60] limit
        ("Critical FMEA Flags",  "Yes — Escalation Required" if has_esc else "None"),
    ]

    y = 1.05
    for label_text, value in rows:
        _tb(slide, 0.45, y, 2.8, 0.28, label_text,
            size=8.5, bold=True, color=LIGHT_BLUE)
        box = slide.shapes.add_textbox(
            Inches(3.35), Inches(y), Inches(4.6), Inches(0.50))
        tf = box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = str(value)
        run.font.size = Pt(8.5)
        run.font.color.rgb = WHITE
        _rect(slide, 0.45, y + 0.28, 7.45, 0.01,
              fill=RGBColor(0x2A, 0x3E, 0x7A))
        y += 0.30

    # Right panel
    rec_bg   = RED_BG if has_esc else GREEN_BG
    rec_fg   = RED    if has_esc else GREEN
    rec_text = ("ESCALATE — Engineering review mandatory before claim adjudication."
                if has_esc else
                "PROCEED — Claim may be adjudicated under standard warranty policy.")
    _tb(slide, 8.3, 1.05, 4.8, 0.28, "RECOMMENDATION",
        size=8, bold=True, color=LIGHT_BLUE)
    _rect(slide, 8.3, 1.33, 4.8, 0.82, fill=rec_bg)
    _tb(slide, 8.45, 1.42, 4.55, 0.65, rec_text,
        size=9, bold=True, color=rec_fg)

    _tb(slide, 8.3, 2.28, 4.8, 0.28, "EXECUTIVE SUMMARY",
        size=8, bold=True, color=LIGHT_BLUE)
    _body(slide, 8.3, 2.56, 4.8, FOOTER_Y - 2.72,
          analysis.get("report_summary") or "N/A", size=8)

    _tb(slide, ML, FOOTER_Y, W - 0.4, 0.28,
        f"CONFIDENTIAL — AutoQA Warranty Pre-Analysis  |  Generated: {gen_date}  |  Case: {case_id}",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Main entry point ───────────────────────────────────────────────────────────

def generate_ppt(case_data: dict, extraction: dict, analysis: dict,
                 images_b64: list) -> bytes:
    prs = Presentation()
    prs.slide_width  = Inches(W)
    prs.slide_height = Inches(H)

    case_id    = case_data.get("case_id") or "N/A"
    confidence = int(analysis.get("confidence_level") or 0)
    score      = float(analysis.get("warranty_score") or 0)
    fmea       = analysis.get("fmea_scores") or []

    # BUG 7 — AI incomplete flag
    ai_incomplete = (analysis.get("confidence_level") is None
                     and analysis.get("warranty_score") is None)

    # BUG 8 — compute max_rpn separately for specific messaging
    max_rpn  = max((f.get("rpn", 0) for f in fmea), default=0)
    has_esc  = max_rpn > 200 or confidence < 60
    gen_date = datetime.utcnow().strftime("%B %d, %Y")

    # BUG 10 — concern code and next review date
    slide_texts  = extraction.get("slide_texts") or []
    concern_code = _extract_concern_code(slide_texts)
    next_review  = _next_review_date(case_data.get("report_date"))

    fta_data      = analysis.get("fta_tree")      or {}
    fishbone_data = analysis.get("fishbone")       or {}
    five_whys     = analysis.get("five_whys")      or []
    issue_label   = (analysis.get("issue_description") or "Failure Event")[:60]
    solutions     = analysis.get("solutions")      or {}

    # Slide 1 — Cover
    _slide_cover(prs, case_data, analysis, has_esc, max_rpn,
                 ai_incomplete, concern_code, next_review, gen_date)
    # Slide 2 — Case Information
    _slide_case_info(prs, case_id,
                     case_data.get("vin"), extraction, analysis)
    # Slide 3 — Photos
    _slide_photos(prs, images_b64[:6], slide_texts)
    # Slide 4 — Issue & Phenomena
    _slide_issue(prs, case_id, analysis)
    # Slide 5 — FTA (native pptx shapes)
    _slide_fta(prs, case_id, fta_data)
    # Slide 6 — Fishbone (native table)
    _slide_fishbone(prs, case_id, fishbone_data, issue_label)
    # Slide 7 — 5 Whys (native text boxes)
    _slide_5whys(prs, case_id, five_whys)
    # Slide 8 — Suspected Components
    _slide_components(prs, case_id, analysis)
    # Slide 9 — FMEA (native table)
    _slide_fmea(prs, case_id, fmea, has_esc, max_rpn)
    # Slide 10 — Solutions
    _slide_solutions(prs, case_id, solutions)
    # Slide 11 — Warranty Decision
    _slide_decision(prs, case_id, analysis, has_esc)
    # Slide 12 — Final Summary
    _slide_summary(prs, case_data, analysis, extraction, has_esc, gen_date)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()
