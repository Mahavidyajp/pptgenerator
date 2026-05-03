"""Output PPT generator - builds 12-slide pre-analysis PPT using python-pptx."""
import io
import base64
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


GREEN = RGBColor(0x00, 0xB0, 0x50)
AMBER = RGBColor(0xFF, 0xC0, 0x00)
RED = RGBColor(0xFF, 0x00, 0x00)
DARK_BLUE = RGBColor(0x1F, 0x37, 0x64)
LIGHT_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK_GRAY = RGBColor(0x40, 0x40, 0x40)


def rpn_color(rpn: int) -> RGBColor:
    if rpn < 100:
        return GREEN
    elif rpn <= 200:
        return AMBER
    return RED


def add_slide(prs, layout_idx=6):
    layout = prs.slide_layouts[layout_idx] if layout_idx < len(prs.slide_layouts) else prs.slide_layouts[-1]
    return prs.slides.add_slide(layout)


def set_bg(slide, color: RGBColor):
    from pptx.oxml.ns import qn
    from lxml import etree
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(slide, left, top, width, height, text, font_size=14, bold=False,
                color=DARK_GRAY, bg=None, align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    if bg:
        from pptx.oxml.ns import qn
        from lxml import etree
        spPr = txBox._element.spPr
        solidFill = etree.SubElement(spPr, qn('a:solidFill'))
        srgbClr = etree.SubElement(solidFill, qn('a:srgbClr'))
        srgbClr.set('val', f'{bg.red:02X}{bg.green:02X}{bg.blue:02X}')
    return txBox


def add_table(slide, left, top, width, rows, cols, data, header_bg=DARK_BLUE,
              rpn_col=None):
    table = slide.shapes.add_table(rows, cols, Inches(left), Inches(top),
                                   Inches(width), Inches(0.35 * rows)).table

    for c in range(cols):
        cell = table.cell(0, c)
        cell.text = data[0][c] if data else ""
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_bg
        p = cell.text_frame.paragraphs[0]
        p.runs[0].font.bold = True if p.runs else False
        p.runs[0].font.color.rgb = WHITE if p.runs else WHITE
        p.runs[0].font.size = Pt(9) if p.runs else None

    for r in range(1, rows):
        for c in range(cols):
            cell = table.cell(r, c)
            val = data[r][c] if r < len(data) and c < len(data[r]) else ""
            cell.text = str(val)
            para = cell.text_frame.paragraphs[0]
            if para.runs:
                para.runs[0].font.size = Pt(9)
            if rpn_col is not None and c == rpn_col:
                try:
                    rpn_val = int(val)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rpn_color(rpn_val)
                except Exception:
                    pass
    return table


def generate_ppt(case_data: dict, extraction: dict, analysis: dict, images_b64: list) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    vin = case_data.get("vin", "N/A")
    case_id = case_data.get("case_id", "N/A")
    dealer = case_data.get("dealer_name", "N/A")
    date = case_data.get("report_date", datetime.utcnow().strftime("%Y-%m-%d"))
    confidence = analysis.get("confidence_level", 0)
    warranty_decision = analysis.get("warranty_decision", "N/A")
    warranty_score = analysis.get("warranty_score", 0)
    has_escalation = any(
        (f.get("rpn", 0) > 200)
        for f in analysis.get("fmea_scores", [])
    ) or confidence < 60

    # Slide 1 - Cover
    slide = add_slide(prs)
    set_bg(slide, DARK_BLUE)
    add_textbox(slide, 0.5, 0.3, 12, 0.8, "AUTOMOTIVE WARRANTY PRE-ANALYSIS REPORT",
                font_size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    if has_escalation:
        add_textbox(slide, 0.5, 0.9, 12, 0.4,
                    "⚠ ESCALATION ALERT: High RPN or Low Confidence Detected",
                    font_size=12, bold=True, color=RED, align=PP_ALIGN.CENTER)
    add_textbox(slide, 0.5, 1.4, 6, 0.4, f"VIN: {vin}", font_size=13, color=LIGHT_BLUE)
    add_textbox(slide, 0.5, 1.9, 6, 0.4, f"Case ID: {case_id}", font_size=13, color=LIGHT_BLUE)
    add_textbox(slide, 0.5, 2.4, 6, 0.4, f"Dealer: {dealer}", font_size=13, color=LIGHT_BLUE)
    add_textbox(slide, 0.5, 2.9, 6, 0.4, f"Date: {date}", font_size=13, color=LIGHT_BLUE)
    decision_color = GREEN if warranty_decision == "Valid" else (RED if warranty_decision == "Not Valid" else AMBER)
    add_textbox(slide, 7, 1.4, 5.5, 0.5, f"Decision: {warranty_decision}",
                font_size=16, bold=True, color=decision_color)
    add_textbox(slide, 7, 2.0, 5.5, 0.5, f"Confidence: {confidence}%",
                font_size=14, color=WHITE)
    add_textbox(slide, 7, 2.5, 5.5, 0.5, f"Warranty Score: {warranty_score:.1f}/100",
                font_size=14, color=WHITE)

    # Slide 2 - Customer complaint + DTC
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "CUSTOMER COMPLAINT & DTC CODES",
                font_size=18, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 0.8, 12.7, 0.3, "Customer Verbatim:", font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 1.1, 12.7, 1.2, extraction.get("verbatim") or "Not provided",
                font_size=11, color=DARK_GRAY)
    add_textbox(slide, 0.3, 2.5, 12.7, 0.3, "DTC Codes:", font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 2.9, 12.7, 0.5, extraction.get("dtc_codes") or "None detected",
                font_size=11, color=DARK_GRAY)
    add_textbox(slide, 0.3, 3.6, 12.7, 0.3, "Dealer Observation (from slide text):",
                font_size=12, bold=True, color=DARK_BLUE)
    slide_texts = extraction.get("slide_texts", [])
    obs_text = "\n".join(slide_texts[1:3]) if len(slide_texts) > 1 else "See uploaded PPT slides"
    add_textbox(slide, 0.3, 4.0, 12.7, 1.5, obs_text[:600], font_size=10, color=DARK_GRAY)

    # Slide 3 - Failure part photos
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "FAILURE PART PHOTOS",
                font_size=18, bold=True, color=DARK_BLUE)
    if images_b64:
        positions = [(0.3, 1.0), (4.5, 1.0), (8.7, 1.0), (0.3, 4.0), (4.5, 4.0), (8.7, 4.0)]
        for i, b64 in enumerate(images_b64[:6]):
            if i >= len(positions):
                break
            try:
                import io as _io
                img_bytes = base64.b64decode(b64)
                img_stream = _io.BytesIO(img_bytes)
                left, top = positions[i]
                slide.shapes.add_picture(img_stream, Inches(left), Inches(top),
                                         Inches(3.8), Inches(2.8))
            except Exception:
                pass
    else:
        add_textbox(slide, 0.3, 2.5, 12.7, 0.5, "No images found in uploaded PPT",
                    font_size=13, color=DARK_GRAY, align=PP_ALIGN.CENTER)

    # Slide 4 - Issue description & failure phenomena
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "ISSUE DESCRIPTION & FAILURE PHENOMENA",
                font_size=18, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 0.9, 12.7, 0.3, "Issue Description:", font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 1.2, 12.7, 1.3, analysis.get("issue_description", "N/A"),
                font_size=11, color=DARK_GRAY)
    add_textbox(slide, 0.3, 2.7, 12.7, 0.3, "Failure Phenomena:", font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 3.0, 12.7, 1.3, analysis.get("failure_phenomena", "N/A"),
                font_size=11, color=DARK_GRAY)
    add_textbox(slide, 0.3, 4.5, 12.7, 0.3, "Risk Assessment:", font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 4.8, 12.7, 1.2, analysis.get("risk_assessment", "N/A"),
                font_size=11, color=DARK_GRAY)

    # Slide 5 - FTA Tree
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "FAULT TREE ANALYSIS (FTA)",
                font_size=18, bold=True, color=DARK_BLUE)
    fta = analysis.get("fta_tree", {})
    fta_text = _render_fta(fta)
    add_textbox(slide, 0.3, 0.9, 12.7, 5.5, fta_text, font_size=10, color=DARK_GRAY)

    # Slide 6 - Fishbone
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "FISHBONE DIAGRAM (CAUSE & EFFECT)",
                font_size=18, bold=True, color=DARK_BLUE)
    fishbone = analysis.get("fishbone", {})
    headers = ["Material", "Method", "Machine", "Man", "Environment", "Measurement"]
    fb_data = [["Category", "Root Cause Factors"]]
    for h in headers:
        fb_data.append([h, fishbone.get(h, "N/A")])
    add_table(slide, 0.3, 0.9, 12.7, len(fb_data), 2, fb_data)

    # Slide 7 - 5 Whys
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "5 WHY ANALYSIS",
                font_size=18, bold=True, color=DARK_BLUE)
    five_whys = analysis.get("five_whys", [])
    y_pos = 0.9
    for chain_obj in five_whys[:3]:
        rc = chain_obj.get("root_cause", "")
        add_textbox(slide, 0.3, y_pos, 12.7, 0.35,
                    f"Root Cause: {rc}", font_size=11, bold=True, color=DARK_BLUE)
        y_pos += 0.35
        for i, why in enumerate(chain_obj.get("chain", []), 1):
            add_textbox(slide, 0.5, y_pos, 12.5, 0.3,
                        f"Why {i}: {why}", font_size=10, color=DARK_GRAY)
            y_pos += 0.3
        y_pos += 0.2

    # Slide 8 - Suspected components
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "SUSPECTED COMPONENTS & RISK PROPAGATION",
                font_size=18, bold=True, color=DARK_BLUE)
    components = analysis.get("suspected_components", [])
    comp_text = "\n".join(f"• {c}" for c in components) if components else "N/A"
    add_textbox(slide, 0.3, 0.9, 5.5, 4.0, comp_text, font_size=11, color=DARK_GRAY)
    add_textbox(slide, 6.0, 0.9, 6.5, 0.35, "Cross-System Risk Propagation:",
                font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 6.0, 1.25, 6.5, 3.0, analysis.get("risk_assessment", "N/A"),
                font_size=10, color=DARK_GRAY)

    # Slide 9 - FMEA
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "FMEA RISK SCORING",
                font_size=18, bold=True, color=DARK_BLUE)
    fmea_scores = analysis.get("fmea_scores", [])
    fmea_header = ["Component", "Failure Mode", "S", "O", "D", "RPN", "Category"]
    fmea_rows = [fmea_header]
    for f in fmea_scores:
        fmea_rows.append([
            f.get("component", ""),
            f.get("failure_mode", ""),
            str(f.get("severity", "")),
            str(f.get("occurrence", "")),
            str(f.get("detection", "")),
            str(f.get("rpn", "")),
            f.get("category", ""),
        ])
    if len(fmea_rows) > 1:
        add_table(slide, 0.3, 0.9, 12.7, len(fmea_rows), 7, fmea_rows, rpn_col=5)
    else:
        add_textbox(slide, 0.3, 1.5, 12.7, 0.5, "No FMEA data available",
                    font_size=12, color=DARK_GRAY)
    add_textbox(slide, 0.3, 6.5, 12.7, 0.4,
                "RPN Color Code: Green < 100 | Amber 100-200 | Red > 200",
                font_size=9, color=DARK_GRAY)

    # Slide 10 - Solutions
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "SOLUTIONS & CORRECTIVE ACTIONS",
                font_size=18, bold=True, color=DARK_BLUE)
    solutions = analysis.get("solutions", {})
    sol_data = [
        ["Action Type", "Description", "Responsibility"],
        ["Immediate Fix", solutions.get("immediate_fix", "N/A"), solutions.get("responsibility", "N/A")],
        ["Root Cause Fix", solutions.get("root_cause_fix", "N/A"), solutions.get("responsibility", "N/A")],
        ["Preventive Action", solutions.get("preventive_action", "N/A"), solutions.get("responsibility", "N/A")],
    ]
    add_table(slide, 0.3, 0.9, 12.7, 4, 3, sol_data)

    # Slide 11 - Warranty Decision
    slide = add_slide(prs)
    set_bg(slide, WHITE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "WARRANTY DECISION",
                font_size=18, bold=True, color=DARK_BLUE)
    d_color = GREEN if warranty_decision == "Valid" else (RED if warranty_decision == "Not Valid" else AMBER)
    add_textbox(slide, 0.3, 0.9, 8, 0.7, f"Verdict: {warranty_decision}",
                font_size=22, bold=True, color=d_color)
    add_textbox(slide, 0.3, 1.7, 5, 0.5, f"Confidence Level: {confidence}%",
                font_size=14, color=DARK_GRAY)
    add_textbox(slide, 0.3, 2.3, 5, 0.5, f"Warranty Likelihood Score: {warranty_score:.1f}/100",
                font_size=14, color=DARK_GRAY)
    add_textbox(slide, 0.3, 3.1, 12.7, 0.35, "Justification:", font_size=12, bold=True, color=DARK_BLUE)
    add_textbox(slide, 0.3, 3.5, 12.7, 2.5, analysis.get("conclusion", "N/A"),
                font_size=11, color=DARK_GRAY)

    # Slide 12 - Final Summary
    slide = add_slide(prs)
    set_bg(slide, LIGHT_BLUE)
    add_textbox(slide, 0.3, 0.2, 12.7, 0.5, "FINAL SUMMARY — SUBMISSION READY",
                font_size=18, bold=True, color=DARK_BLUE)
    summary_data = [
        ["Field", "Value"],
        ["Case ID", case_id],
        ["VIN", vin],
        ["Dealer", dealer],
        ["Report Date", date],
        ["DTC Codes", extraction.get("dtc_codes") or "None"],
        ["Warranty Decision", warranty_decision],
        ["Confidence Level", f"{confidence}%"],
        ["Warranty Score", f"{warranty_score:.1f}/100"],
        ["Suspected Components", ", ".join(analysis.get("suspected_components", [])) or "N/A"],
    ]
    add_table(slide, 0.3, 0.9, 12.7, len(summary_data), 2, summary_data)
    add_textbox(slide, 0.3, 6.0, 12.7, 0.7, analysis.get("report_summary", ""),
                font_size=9, color=DARK_GRAY)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()


def _render_fta(node: dict, indent: int = 0) -> str:
    if not node:
        return "No FTA data available"
    lines = []
    prefix = "  " * indent
    label = node.get("node", node.get("name", str(node)))
    lines.append(f"{prefix}{'└─ ' if indent > 0 else ''}{label}")
    for child in node.get("children", []):
        if isinstance(child, dict):
            lines.append(_render_fta(child, indent + 1))
        else:
            lines.append(f"{'  ' * (indent + 1)}└─ {child}")
    return "\n".join(lines)
