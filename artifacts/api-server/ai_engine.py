"""AI engine - calls Claude API to analyze warranty escalation data."""
import os
import json
import anthropic

BASE_URL = os.environ.get("AI_INTEGRATIONS_ANTHROPIC_BASE_URL")
API_KEY = os.environ.get("AI_INTEGRATIONS_ANTHROPIC_API_KEY", "dummy")

client = anthropic.Anthropic(
    base_url=BASE_URL,
    api_key=API_KEY,
)

SYSTEM_PROMPT = """You are an automotive warranty QA engineer with deep expertise in failure analysis and warranty adjudication.

Analyze the provided dealer escalation data and return a JSON object with EXACTLY these keys:
- issue_description: string — concise description of the reported issue
- failure_phenomena: string — observed failure symptoms and patterns
- fta_tree: object — fault tree analysis as nested dict {node: string, children: [...]}
- fishbone: object — 6-branch fishbone {Material: string, Method: string, Machine: string, Man: string, Environment: string, Measurement: string}
- five_whys: array of objects [{root_cause: string, chain: [string, string, string, string, string]}]
- suspected_components: array of strings
- risk_assessment: string — overall risk narrative
- fmea_scores: array of objects, each with: {component: string, failure_mode: string, severity: integer 1-10, occurrence: integer 1-10, detection: integer 1-10, rpn: integer (S×O×D), category: string}
- solutions: object with keys: {immediate_fix: string, root_cause_fix: string, preventive_action: string, responsibility: string}
- warranty_decision: one of exactly: "Valid", "Not Valid", "Requires Inspection"
- confidence_level: integer 0-100
- warranty_score: float 0-100
- conclusion: string — final conclusion paragraph
- report_summary: string — one-paragraph executive summary

Rules:
1. Base analysis STRICTLY on provided inputs only. Never assume missing data.
2. If data is insufficient, return {"insufficient_data": true, "missing_fields": ["field1", "field2", ...]} and no other keys.
3. If confidence_level < 60, override warranty_decision to "Requires Inspection".
4. For fmea_scores, RPN = severity × occurrence × detection.
5. Return ONLY valid JSON — no markdown, no explanation text outside JSON.
6. warranty_score reflects likelihood of valid warranty claim (0=definitely not valid, 100=definitely valid).
"""


def build_message_content(extracted: dict) -> list:
    """Build the Anthropic message content with text + images."""
    text_content = f"""
DEALER ESCALATION DATA:

VIN: {extracted.get('vin', 'Not provided')}
Dealer: {extracted.get('dealer', 'Not provided')}
Report Date: {extracted.get('date', 'Not provided')}
KM/Mileage: {extracted.get('km', 'Not provided')}
Registration: {extracted.get('registration', 'Not provided')}
DTC Codes: {extracted.get('dtc_codes', 'None detected')}
Batch Code: {extracted.get('batch_code', 'None detected')}

CUSTOMER VERBATIM:
{extracted.get('verbatim', 'Not provided')}

SLIDE TEXT CONTENT (slide by slide):
"""
    slide_texts = extracted.get("slide_texts", [])
    for i, text in enumerate(slide_texts, 1):
        if text.strip():
            text_content += f"\n--- Slide {i} ---\n{text}\n"

    content = [{"type": "text", "text": text_content}]

    images = extracted.get("images", [])
    for i, b64 in enumerate(images[:10]):
        content.append({
            "type": "image",
            "source": {
                "type": "base64",
                "media_type": "image/png",
                "data": b64,
            }
        })

    content.append({
        "type": "text",
        "text": "Based on all the above data including images, provide your warranty analysis as a JSON object following the system instructions exactly."
    })

    return content


def analyze(extracted: dict) -> dict:
    """Run Claude analysis on extracted PPT data. Returns parsed JSON dict."""
    content = build_message_content(extracted)

    message = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=8192,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": content}],
    )

    raw_text = message.content[0].text if message.content else ""

    raw_text = raw_text.strip()
    if raw_text.startswith("```"):
        lines = raw_text.split("\n")
        raw_text = "\n".join(lines[1:])
        if raw_text.endswith("```"):
            raw_text = raw_text[:-3].strip()

    result = json.loads(raw_text)

    if not result.get("insufficient_data"):
        if result.get("confidence_level", 100) < 60:
            result["warranty_decision"] = "Requires Inspection"

    return result
