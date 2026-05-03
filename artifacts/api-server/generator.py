"""Output PPT generator - builds 12-slide pre-analysis PPT using python-pptx."""
import io
import base64
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree


DARK_NAVY   = RGBColor(0x0D, 0x1B, 0x3E)
STEEL_BLUE  = RGBColor(0x1A, 0x5F, 0x9C)
LIGHT_BLUE  = RGBColor(0xD6, 0xE8, 0xF7)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
NEAR_WHITE  = RGBColor(0xF4, 0xF7, 0xFB)
DARK_GRAY   = RGBColor(0x2C, 0x2C, 0x2C)
MID_GRAY    = RGBColor(0x6E, 0x6E, 0x6E)
LIGHT_GRAY  = RGBColor(0xE8, 0xEC, 0xF0)
GREEN       = RGBColor(0x1E, 0x8C, 0x45)
GREEN_BG    = RGBColor(0xD4, 0xED, 0xDA)
AMBER       = RGBColor(0xB8, 0x76, 0x00)
AMBER_BG    = RGBColor(0xFF, 0xF3, 0xCD)
RED         = RGBColor(0xC0, 0x39, 0x2B)
RED_BG      = RGBColor(0xF8, 0xD7, 0xDA)


def rpn_color(rpn: int):
    if rpn < 100:
        return GREEN, GREEN_BG
    elif rpn <= 200:
        return AMBER, AMBER_BG
    return RED, RED_BG


def _blank_slide(prs):
    blank_layout = prs.slide_layouts[6]
    return prs.slides.add_slide(blank_layout)


def _set_solid_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def _rect(slide, left, top, width, height, fill_color: RGBColor = None, line_color: RGBColor = None):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(0.75)
    else:
        shape.line.fill.background()
    return shape


def _tb(slide, left, top, width, height, text, size=11, bold=False,
        color=DARK_GRAY, align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def _slide_header(slide, title: str, subtitle: str = ""):
    _rect(slide, 0, 0, 13.33, 0.75, fill_color=DARK_NAVY)
    _tb(slide, 0.3, 0.12, 12.5, 0.55, title,
        size=16, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        _tb(slide, 0.3, 0.5, 12.5, 0.25, subtitle,
            size=8, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    _rect(slide, 0, 0.75, 13.33, 0.04, fill_color=STEEL_BLUE)


def _section_label(slide, left, top, text):
    _tb(slide, left, top, 12, 0.22, text.upper(),
        size=7, bold=True, color=STEEL_BLUE)


def _body_text(slide, left, top, width, height, text, size=10):
    _rect(slide, left, top, width, height, fill_color=NEAR_WHITE, line_color=LIGHT_GRAY)
    _tb(slide, left + 0.1, top + 0.08, width - 0.2, height - 0.15, text,
        size=size, color=DARK_GRAY)


def _kv_pair(slide, left, top, label, value, label_w=2.0, val_w=4.0):
    _tb(slide, left, top, label_w, 0.28, label, size=8, bold=True, color=MID_GRAY)
    _tb(slide, left + label_w, top, val_w, 0.28, str(value) if value else "—",
        size=9, bold=False, color=DARK_GRAY)


def _add_table(slide, left, top, width, rows_data, col_widths=None,
               header_fill=DARK_NAVY, header_text=WHITE,
               alt_fill=NEAR_WHITE, rpn_col=None):
    if not rows_data or len(rows_data) < 2:
        return None
    n_rows = len(rows_data)
    n_cols = len(rows_data[0])
    row_h = 0.32
    table_shape = slide.shapes.add_table(
        n_rows, n_cols,
        Inches(left), Inches(top),
        Inches(width), Inches(row_h * n_rows)
    ).table

    if col_widths:
        total = sum(col_widths)
        for ci, cw in enumerate(col_widths):
            table_shape.columns[ci].width = Inches(width * cw / total)

    for ci in range(n_cols):
        cell = table_shape.cell(0, ci)
        cell.text = str(rows_data[0][ci])
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_fill
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.runs[0] if p.runs else p.add_run()
        run.font.bold = True
        run.font.color.rgb = header_text
        run.font.size = Pt(8)

    for ri in range(1, n_rows):
        use_alt = ri % 2 == 0
        for ci in range(n_cols):
            cell = table_shape.cell(ri, ci)
            val = rows_data[ri][ci] if ci < len(rows_data[ri]) else ""
            cell.text = str(val)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
            run = p.runs[0] if p.runs else p.add_run()
            run.font.size = Pt(8)
            run.font.color.rgb = DARK_GRAY

            if rpn_col is not None and ci == rpn_col:
                try:
                    fg, bg = rpn_color(int(val))
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = bg
                    run.font.color.rgb = fg
                    run.font.bold = True
                except Exception:
                    pass
            elif use_alt:
                cell.fill.solid()
                cell.fill.fore_color.rgb = NEAR_WHITE
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE

    return table_shape


def _decision_badge(slide, decision: str, left: float, top: float):
    if decision == "Valid":
        bg, fg = GREEN_BG, GREEN
    elif decision == "Not Valid":
        bg, fg = RED_BG, RED
    else:
        bg, fg = AMBER_BG, AMBER
    _rect(slide, left, top, 3.2, 0.55, fill_color=bg)
    _tb(slide, left, top + 0.06, 3.2, 0.45, decision,
        size=16, bold=True, color=fg, align=PP_ALIGN.CENTER)


def _render_fta(node: dict, indent: int = 0) -> str:
    if not node:
        return "No FTA data available"
    lines = []
    prefix = "    " * indent
    connector = "└── " if indent > 0 else ""
    label = node.get("node", node.get("name", node.get("label", str(node))))
    lines.append(f"{prefix}{connector}{label}")
    for child in node.get("children", []):
        if isinstance(child, dict):
            lines.append(_render_fta(child, indent + 1))
        else:
            lines.append(f"{'    ' * (indent + 1)}└── {child}")
    return "\n".join(lines)


def generate_ppt(case_data: dict, extraction: dict, analysis: dict, images_b64: list) -> bytes:
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    vin              = case_data.get("vin") or "N/A"
    case_id          = case_data.get("case_id") or "N/A"
    dealer           = case_data.get("dealer_name") or "N/A"
    date             = case_data.get("report_date") or datetime.utcnow().strftime("%Y-%m-%d")
    confidence       = analysis.get("confidence_level") or 0
    warranty_decision = analysis.get("warranty_decision") or "N/A"
    warranty_score   = float(analysis.get("warranty_score") or 0)
    has_escalation   = any(f.get("rpn", 0) > 200 for f in analysis.get("fmea_scores", [])) or confidence < 60
    generated_date   = datetime.utcnow().strftime("%B %d, %Y")

    # ─── SLIDE 1: COVER ─────────────────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, DARK_NAVY)

    _rect(slide, 0, 0, 0.12, 7.5, fill_color=STEEL_BLUE)
    _tb(slide, 0.4, 0.5, 12.5, 0.7,
        "AUTOMOTIVE WARRANTY PRE-ANALYSIS REPORT",
        size=26, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _tb(slide, 0.4, 1.25, 12.5, 0.35,
        "Confidential — Authorized Personnel Only",
        size=10, italic=True, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)
    _rect(slide, 0.4, 1.7, 12.5, 0.03, fill_color=STEEL_BLUE)

    _tb(slide, 0.4, 1.9, 3.0, 0.28, "VIN",       size=8, bold=True, color=LIGHT_BLUE)
    _tb(slide, 0.4, 2.2, 3.0, 0.28, "CASE ID",   size=8, bold=True, color=LIGHT_BLUE)
    _tb(slide, 0.4, 2.5, 3.0, 0.28, "DEALER",    size=8, bold=True, color=LIGHT_BLUE)
    _tb(slide, 0.4, 2.8, 3.0, 0.28, "DATE",      size=8, bold=True, color=LIGHT_BLUE)
    _tb(slide, 0.4, 3.1, 3.0, 0.28, "GENERATED", size=8, bold=True, color=LIGHT_BLUE)

    _tb(slide, 2.1, 1.9, 9, 0.28, vin,            size=11, color=WHITE)
    _tb(slide, 2.1, 2.2, 9, 0.28, case_id,        size=11, color=WHITE)
    _tb(slide, 2.1, 2.5, 9, 0.28, dealer,         size=11, color=WHITE)
    _tb(slide, 2.1, 2.8, 9, 0.28, date,           size=11, color=WHITE)
    _tb(slide, 2.1, 3.1, 9, 0.28, generated_date, size=11, color=WHITE)

    _rect(slide, 7.5, 1.9, 5.4, 2.1, fill_color=RGBColor(0x14, 0x2A, 0x5E))
    _decision_badge(slide, warranty_decision, 8.45, 2.1)
    _tb(slide, 7.7, 2.8, 5.0, 0.3, f"Confidence: {confidence}%",
        size=11, color=WHITE)
    _tb(slide, 7.7, 3.1, 5.0, 0.3, f"Warranty Score: {warranty_score:.1f} / 100",
        size=11, color=WHITE)

    if has_escalation:
        _rect(slide, 0.4, 4.1, 12.5, 0.45, fill_color=RED_BG)
        _tb(slide, 0.55, 4.18, 12.2, 0.32,
            "ESCALATION ALERT: High RPN (>200) or Low Confidence (<60%) — Engineering Review Mandatory",
            size=10, bold=True, color=RED)

    _tb(slide, 0.4, 6.9, 12.5, 0.3,
        f"Generated by AutoQA Warranty Pre-Analysis System  |  {generated_date}",
        size=7, color=MID_GRAY, italic=True, align=PP_ALIGN.CENTER)

    # ─── SLIDE 2: CASE INFORMATION ──────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "CASE INFORMATION", f"Case ID: {case_id}  |  VIN: {vin}")

    _section_label(slide, 0.3, 0.95, "Customer Verbatim / Complaint")
    verbatim = extraction.get("verbatim") or "Not provided"
    _body_text(slide, 0.3, 1.18, 12.7, 1.3, verbatim, size=10)

    _section_label(slide, 0.3, 2.6, "DTC Fault Codes")
    dtc = extraction.get("dtc_codes") or "None detected"
    _body_text(slide, 0.3, 2.83, 6.0, 0.5, dtc, size=10)

    _section_label(slide, 6.5, 2.6, "Batch / Part Code")
    batch = extraction.get("batch_code") or "Not identified"
    _body_text(slide, 6.5, 2.83, 6.5, 0.5, batch, size=10)

    _section_label(slide, 0.3, 3.5, "Dealer Observation (from slide content)")
    slide_texts = extraction.get("slide_texts") or []
    obs_text = "\n".join(t for t in slide_texts[1:4] if t.strip()) or "See uploaded slides"
    _body_text(slide, 0.3, 3.73, 12.7, 2.0, obs_text[:800], size=9)

    # ─── SLIDE 3: FAILURE PART PHOTOS ───────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "FAILURE PART PHOTOS", "Extracted from uploaded dealer presentation")

    positions = [(0.3, 0.95), (4.65, 0.95), (9.0, 0.95),
                 (0.3, 4.15), (4.65, 4.15), (9.0, 4.15)]
    img_w, img_h = 4.0, 2.9
    if images_b64:
        placed = 0
        for i, b64 in enumerate(images_b64[:6]):
            try:
                img_bytes = base64.b64decode(b64)
                img_stream = io.BytesIO(img_bytes)
                l, t = positions[placed]
                slide.shapes.add_picture(img_stream, Inches(l), Inches(t),
                                         Inches(img_w), Inches(img_h))
                placed += 1
            except Exception:
                pass
        if placed == 0:
            _tb(slide, 0.3, 3.3, 12.7, 0.5, "Images could not be rendered.",
                size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)
    else:
        _tb(slide, 0.3, 3.3, 12.7, 0.5, "No images found in the uploaded PPT.",
            size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)

    # ─── SLIDE 4: ISSUE DESCRIPTION & FAILURE PHENOMENA ─────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "ISSUE DESCRIPTION & FAILURE PHENOMENA")

    _section_label(slide, 0.3, 0.92, "AI-Generated Issue Description")
    _body_text(slide, 0.3, 1.15, 12.7, 1.6, analysis.get("issue_description") or "N/A")

    _section_label(slide, 0.3, 2.9, "Observed Failure Phenomena")
    _body_text(slide, 0.3, 3.13, 12.7, 1.6, analysis.get("failure_phenomena") or "N/A")

    _section_label(slide, 0.3, 4.88, "Overall Risk Narrative")
    _body_text(slide, 0.3, 5.11, 12.7, 1.1, analysis.get("risk_assessment") or "N/A", size=9)

    # ─── SLIDE 5: FAULT TREE ANALYSIS ───────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "FAULT TREE ANALYSIS (FTA)",
                  "Top-event decomposition of failure causation paths")

    fta = analysis.get("fta_tree") or {}
    fta_text = _render_fta(fta) if isinstance(fta, dict) else str(fta)
    _body_text(slide, 0.3, 0.92, 12.7, 5.9, fta_text, size=9)

    # ─── SLIDE 6: FISHBONE DIAGRAM ───────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "FISHBONE DIAGRAM — CAUSE & EFFECT ANALYSIS",
                  "6M root cause classification")

    fishbone = analysis.get("fishbone") or {}
    categories = ["Material", "Method", "Machine", "Man", "Environment", "Measurement"]
    positions_fb = [
        (0.3, 0.92), (6.8, 0.92),
        (0.3, 2.65), (6.8, 2.65),
        (0.3, 4.38), (6.8, 4.38),
    ]
    for i, cat in enumerate(categories):
        if i >= len(positions_fb):
            break
        l, t = positions_fb[i]
        _rect(slide, l, t, 6.2, 0.28, fill_color=STEEL_BLUE)
        _tb(slide, l + 0.08, t + 0.04, 6.0, 0.22, cat.upper(),
            size=8, bold=True, color=WHITE)
        content = fishbone.get(cat) or "No factors identified"
        _body_text(slide, l, t + 0.28, 6.2, 1.4, content, size=9)

    # ─── SLIDE 7: 5 WHYS ANALYSIS ───────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "5 WHY ROOT CAUSE ANALYSIS",
                  "Iterative interrogation to trace root cause chains")

    five_whys = analysis.get("five_whys") or []
    y = 0.92
    for chain_obj in five_whys[:2]:
        if isinstance(chain_obj, str):
            _body_text(slide, 0.3, y, 12.7, 0.4, chain_obj, size=9)
            y += 0.5
            continue
        rc = chain_obj.get("root_cause") or "Root cause"
        _rect(slide, 0.3, y, 12.7, 0.3, fill_color=LIGHT_BLUE)
        _tb(slide, 0.4, y + 0.04, 12.5, 0.24,
            f"Root Cause: {rc}", size=9, bold=True, color=DARK_NAVY)
        y += 0.32
        chain = chain_obj.get("chain") or []
        for j, step in enumerate(chain[:5], 1):
            step_text = f"Why {j}: {step}"
            _body_text(slide, 0.5, y, 12.5, 0.42, step_text, size=8)
            y += 0.44
        y += 0.15

    if not five_whys:
        _tb(slide, 0.3, 2.5, 12.7, 0.4, "No 5 Whys data available.",
            size=11, color=MID_GRAY, align=PP_ALIGN.CENTER)

    # ─── SLIDE 8: SUSPECTED COMPONENTS ──────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "SUSPECTED COMPONENTS & RISK PROPAGATION")

    components = analysis.get("suspected_components") or []
    _section_label(slide, 0.3, 0.92, "Suspected Components")
    y = 1.15
    for comp in components[:12]:
        _rect(slide, 0.3, y, 0.22, 0.22, fill_color=STEEL_BLUE)
        _tb(slide, 0.6, y, 5.5, 0.24, comp, size=9, color=DARK_GRAY)
        y += 0.28

    _section_label(slide, 6.5, 0.92, "Risk Narrative")
    _body_text(slide, 6.5, 1.15, 6.5, 5.0, analysis.get("risk_assessment") or "N/A", size=9)

    # ─── SLIDE 9: FMEA RISK SCORING ─────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "FMEA RISK SCORING",
                  "Failure Mode & Effects Analysis — S×O×D = RPN")

    fmea_scores = analysis.get("fmea_scores") or []
    headers = [["Component", "Failure Mode", "S", "O", "D", "RPN", "Category"]]
    rows = headers + [
        [
            f.get("component", ""),
            f.get("failure_mode", ""),
            str(f.get("severity", "")),
            str(f.get("occurrence", "")),
            str(f.get("detection", "")),
            str(f.get("rpn", "")),
            f.get("category", ""),
        ]
        for f in fmea_scores
    ]
    if len(rows) > 1:
        _add_table(slide, 0.3, 0.92, 12.7, rows,
                   col_widths=[2.5, 3.5, 0.6, 0.6, 0.6, 0.8, 2.0],
                   rpn_col=5)
    else:
        _tb(slide, 0.3, 2.5, 12.7, 0.5, "No FMEA data generated.",
            size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)

    _rect(slide, 0.3, 7.05, 12.7, 0.3, fill_color=NEAR_WHITE)
    _tb(slide, 0.5, 7.1, 12.3, 0.22,
        "RPN Color Code:  Green (< 100) = Low Risk    Amber (100–200) = Moderate    Red (> 200) = Critical — Escalate",
        size=7, color=MID_GRAY)

    # ─── SLIDE 10: SOLUTIONS & CORRECTIVE ACTIONS ────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "SOLUTIONS & CORRECTIVE ACTIONS")

    solutions = analysis.get("solutions") or {}
    sol_rows = [
        ["Action Type", "Description", "Responsibility"],
        ["Immediate Fix",     solutions.get("immediate_fix") or "N/A",     solutions.get("responsibility") or "N/A"],
        ["Root Cause Fix",    solutions.get("root_cause_fix") or "N/A",    solutions.get("responsibility") or "N/A"],
        ["Preventive Action", solutions.get("preventive_action") or "N/A", solutions.get("responsibility") or "N/A"],
    ]
    _add_table(slide, 0.3, 0.92, 12.7, sol_rows,
               col_widths=[2.0, 8.0, 2.7])

    # ─── SLIDE 11: WARRANTY DECISION ────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, WHITE)
    _slide_header(slide, "WARRANTY DECISION & JUSTIFICATION")

    _decision_badge(slide, warranty_decision, 0.3, 0.92)

    _tb(slide, 3.8, 0.97, 4.5, 0.28, f"Confidence Level:    {confidence}%",
        size=11, color=DARK_GRAY)
    _tb(slide, 3.8, 1.28, 4.5, 0.28, f"Warranty Score:      {warranty_score:.1f} / 100",
        size=11, color=DARK_GRAY)

    _rect(slide, 8.5, 0.92, 4.5, 0.6,
          fill_color=RED_BG if has_escalation else GREEN_BG)
    _tb(slide, 8.6, 1.0, 4.3, 0.45,
        "ESCALATION REQUIRED" if has_escalation else "STANDARD PROCESSING",
        size=10, bold=True,
        color=RED if has_escalation else GREEN,
        align=PP_ALIGN.CENTER)

    _rect(slide, 0.3, 1.72, 12.7, 0.03, fill_color=LIGHT_GRAY)
    _section_label(slide, 0.3, 1.82, "Warranty Decision Justification")
    _body_text(slide, 0.3, 2.05, 12.7, 2.0, analysis.get("conclusion") or "N/A", size=10)

    _section_label(slide, 0.3, 4.2, "Executive Summary")
    _body_text(slide, 0.3, 4.43, 12.7, 1.8, analysis.get("report_summary") or "N/A", size=9)

    # ─── SLIDE 12: FINAL SUMMARY ─────────────────────────────────────────────────
    slide = _blank_slide(prs)
    _set_solid_bg(slide, DARK_NAVY)
    _rect(slide, 0, 0, 0.12, 7.5, fill_color=STEEL_BLUE)

    _tb(slide, 0.4, 0.35, 12.5, 0.6, "FINAL SUMMARY — SUBMISSION READY",
        size=20, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    _rect(slide, 0.4, 0.95, 12.5, 0.03, fill_color=STEEL_BLUE)

    summary_rows = [
        ["Field", "Value"],
        ["Case ID",              case_id],
        ["VIN",                  vin],
        ["Dealer",               dealer],
        ["Report Date",          date],
        ["DTC Codes",            extraction.get("dtc_codes") or "None"],
        ["Warranty Decision",    warranty_decision],
        ["Confidence Level",     f"{confidence}%"],
        ["Warranty Score",       f"{warranty_score:.1f} / 100"],
        ["Suspected Components", ", ".join(analysis.get("suspected_components") or []) or "N/A"],
        ["Critical FMEA Flags",  "Yes — Escalation Required" if has_escalation else "None"],
    ]
    _add_table(slide, 0.4, 1.08, 7.5, summary_rows,
               col_widths=[3.0, 4.5],
               header_fill=STEEL_BLUE)

    _tb(slide, 8.3, 1.08, 4.8, 0.28, "RECOMMENDATION",
        size=8, bold=True, color=LIGHT_BLUE)
    rec_color = RED_BG if has_escalation else GREEN_BG
    rec_fg    = RED     if has_escalation else GREEN
    rec_text  = ("ESCALATE — Engineering review mandatory before claim adjudication."
                 if has_escalation else
                 "PROCEED — Claim may be adjudicated under standard warranty policy.")
    _rect(slide, 8.3, 1.36, 4.8, 0.7, fill_color=rec_color)
    _tb(slide, 8.4, 1.45, 4.6, 0.55, rec_text,
        size=9, bold=True, color=rec_fg)

    _section_label(slide, 8.3, 2.2, "Executive Summary")
    _body_text(slide, 8.3, 2.43, 4.8, 3.5,
               analysis.get("report_summary") or "N/A", size=8)

    _tb(slide, 0.4, 7.1, 12.5, 0.28,
        f"CONFIDENTIAL — AutoQA Warranty Pre-Analysis System  |  Generated: {generated_date}  |  Case: {case_id}",
        size=7, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()
