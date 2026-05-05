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

SYSTEM_PROMPT = """You are an automotive warranty QA engineer with deep expertise in failure analysis and warranty adjudication. You have access to slide text AND slide images from a dealer escalation report.

Analyze everything provided and return a JSON object with EXACTLY these keys:

METADATA (extract from any text or image in the slides):
- vin: string or null — 17-character vehicle VIN. Look carefully in all images for this.
- registration: string or null — Vehicle registration/license plate (e.g. DL9CBK4431). Look at vehicle photos carefully.
- dealer_name: string or null — Dealer name or code extracted from any slide text or image.
- report_date: string or null — Date in YYYY-MM-DD format extracted from slides/images.
- km: string or null — Odometer/mileage reading with units (e.g. "45000 km") from slides/images.

ANALYSIS (generate based on all available evidence):
- issue_description: string — concise description of the reported issue
- failure_phenomena: string — observed failure symptoms and patterns
- fta_tree: object — fault tree analysis as nested dict {node: string, children: [{node: string, children: [...]}]}. Must have at least 2 levels.
- fishbone: object — 6-branch Ishikawa {Material: string, Method: string, Machine: string, Man: string, Environment: string, Measurement: string}. Each value must be a meaningful cause factor (2-4 sentences).
- five_whys: array — [{root_cause: string, chain: [string, string, string, string, string]}]. Include 2-3 root cause chains.
- suspected_components: array of strings — component names
- risk_assessment: string — overall risk narrative paragraph
- fmea_scores: array — [{component: string, failure_mode: string, severity: integer 1-10, occurrence: integer 1-10, detection: integer 1-10, rpn: integer (S×O×D), category: string}]
- solutions: object — {immediate_fix: string, root_cause_fix: string, preventive_action: string, responsibility: string}
- warranty_decision: one of exactly: "Valid", "Not Valid", "Requires Inspection"
- confidence_level: integer 0-100
- warranty_score: float 0-100
- conclusion: string — final conclusion paragraph
- report_summary: string — one-paragraph executive summary

Rules:
1. Base analysis STRICTLY on provided inputs only. Never assume missing data.
2. If data is insufficient, return {"insufficient_data": true, "missing_fields": ["field1", ...]} and no other keys.
3. If confidence_level < 60, override warranty_decision to "Requires Inspection".
4. For fmea_scores, RPN = severity × occurrence × detection.
5. Return ONLY valid JSON — no markdown, no explanation text outside JSON.
6. warranty_score reflects likelihood of valid warranty claim (0=definitely not valid, 100=definitely valid).
7. For metadata fields (vin, dealer_name, report_date, km): examine ALL images carefully — these are often visible in photos of documents or dashboards. Return null only if truly not found anywhere.
"""


def build_message_content(extracted: dict) -> list:
    text_content = f"""
DEALER ESCALATION DATA:

VIN (from text extraction): {extracted.get('vin', 'Not found in text — check images')}
Dealer (from text): {extracted.get('dealer', 'Not found in text — check images')}
Report Date (from text): {extracted.get('date', 'Not found in text — check images')}
KM/Mileage (from text): {extracted.get('km', 'Not found in text — check images')}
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
    for b64 in images[:12]:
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
        "text": "Based on ALL the above data including images, provide your complete warranty analysis as a JSON object. Pay special attention to images for VIN, dealer, date, and mileage fields — these are often only visible in the slide photos."
    })

    return content


def analyze(extracted: dict) -> dict:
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
