"""FastAPI main application — Automotive Warranty Pre-Analysis."""
import os
import uuid
import io
from typing import Optional
from fastapi import FastAPI, UploadFile, File, HTTPException, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
from sqlalchemy.orm import Session

from database import get_db, init_db
from models import Case, Extraction, Analysis
from parser import extract_ppt
from ai_engine import analyze
from generator import generate_ppt

app = FastAPI(title="Warranty Pre-Analysis API", root_path="/api")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.on_event("startup")
def startup():
    init_db()


@app.get("/healthz")
def health_check():
    return {"status": "ok"}


@app.post("/upload")
async def upload_ppt(file: UploadFile = File(...), db: Session = Depends(get_db)):
    if not file.filename or not file.filename.lower().endswith((".ppt", ".pptx")):
        raise HTTPException(status_code=400, detail="Please upload a .ppt or .pptx file")

    file_bytes = await file.read()
    if len(file_bytes) == 0:
        raise HTTPException(status_code=400, detail="Uploaded file is empty")

    try:
        extracted = extract_ppt(file_bytes)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))

    case_id = str(uuid.uuid4())[:8].upper()

    case = Case(
        id=case_id,
        vin=extracted.get("vin"),
        dealer_name=extracted.get("dealer"),
        location=None,
        report_date=extracted.get("date"),
        km=extracted.get("km"),
        registration=extracted.get("registration"),
        status="uploaded",
    )
    db.add(case)

    extraction = Extraction(
        case_id=case_id,
        raw_slide_text=extracted.get("slide_texts", []),
        images_count=extracted.get("images_count", 0),
        dtc_codes=extracted.get("dtc_codes"),
        verbatim=extracted.get("verbatim"),
        batch_code=extracted.get("batch_code"),
        images_b64=extracted.get("images", []),
    )
    db.add(extraction)
    db.commit()

    return {
        "case_id": case_id,
        "vin": extracted.get("vin"),
        "dealer_name": extracted.get("dealer"),
        "message": f"PPT uploaded and parsed successfully. {extracted.get('slides_count', 0)} slides, {extracted.get('images_count', 0)} images extracted.",
    }


@app.post("/analyze/{case_id}")
def analyze_case(case_id: str, db: Session = Depends(get_db)):
    case = db.query(Case).filter(Case.id == case_id).first()
    if not case:
        raise HTTPException(status_code=404, detail=f"Case {case_id} not found")

    extraction = db.query(Extraction).filter(Extraction.case_id == case_id).first()
    if not extraction:
        raise HTTPException(status_code=404, detail="Extraction data not found for this case")

    extracted = {
        "vin": case.vin,
        "dealer": case.dealer_name,
        "date": case.report_date,
        "km": case.km,
        "registration": case.registration,
        "slide_texts": extraction.raw_slide_text or [],
        "images": extraction.images_b64 or [],
        "dtc_codes": extraction.dtc_codes,
        "verbatim": extraction.verbatim,
        "batch_code": extraction.batch_code,
    }

    try:
        ai_result = analyze(extracted)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"AI analysis failed: {str(e)}")

    existing = db.query(Analysis).filter(Analysis.case_id == case_id).first()
    if existing:
        db.delete(existing)
        db.flush()

    analysis_row = Analysis(
        case_id=case_id,
        ai_response=ai_result,
        warranty_decision=ai_result.get("warranty_decision"),
        confidence_level=ai_result.get("confidence_level"),
        warranty_score=ai_result.get("warranty_score"),
    )
    db.add(analysis_row)

    # Update case metadata with AI-extracted fields if parser missed them
    if not case.vin and ai_result.get("vin"):
        case.vin = ai_result["vin"]
    if not case.dealer_name and ai_result.get("dealer_name"):
        case.dealer_name = ai_result["dealer_name"]
    if not case.report_date and ai_result.get("report_date"):
        case.report_date = ai_result["report_date"]
    if not case.km and ai_result.get("km"):
        case.km = ai_result["km"]
    if not case.registration and ai_result.get("registration"):
        case.registration = ai_result["registration"]

    case.status = "analyzed"
    db.commit()

    result = {
        "case_id": case_id,
        "warranty_decision": ai_result.get("warranty_decision"),
        "confidence_level": ai_result.get("confidence_level"),
        "warranty_score": ai_result.get("warranty_score"),
        "issue_description": ai_result.get("issue_description"),
        "failure_phenomena": ai_result.get("failure_phenomena"),
        "fta_tree": ai_result.get("fta_tree"),
        "fishbone": ai_result.get("fishbone"),
        "five_whys": ai_result.get("five_whys", []),
        "suspected_components": ai_result.get("suspected_components", []),
        "risk_assessment": ai_result.get("risk_assessment"),
        "fmea_scores": ai_result.get("fmea_scores", []),
        "solutions": ai_result.get("solutions", {}),
        "conclusion": ai_result.get("conclusion"),
        "report_summary": ai_result.get("report_summary"),
        "insufficient_data": ai_result.get("insufficient_data", False),
        "missing_fields": ai_result.get("missing_fields", []),
    }
    return result


@app.get("/cases")
def list_cases(db: Session = Depends(get_db)):
    cases = db.query(Case).order_by(Case.created_at.desc()).all()
    result = []
    for c in cases:
        analysis = db.query(Analysis).filter(Analysis.case_id == c.id).first()
        result.append({
            "case_id": c.id,
            "vin": c.vin,
            "dealer_name": c.dealer_name,
            "location": c.location,
            "report_date": c.report_date,
            "km": c.km,
            "status": c.status,
            "warranty_decision": analysis.warranty_decision if analysis else None,
            "confidence_level": analysis.confidence_level if analysis else None,
            "warranty_score": analysis.warranty_score if analysis else None,
            "created_at": c.created_at.isoformat() if c.created_at else None,
        })
    return result


@app.get("/case/{case_id}")
def get_case(case_id: str, db: Session = Depends(get_db)):
    case = db.query(Case).filter(Case.id == case_id).first()
    if not case:
        raise HTTPException(status_code=404, detail=f"Case {case_id} not found")

    extraction = db.query(Extraction).filter(Extraction.case_id == case_id).first()
    analysis = db.query(Analysis).filter(Analysis.case_id == case_id).first()

    ai = analysis.ai_response if analysis else {}
    result = {
        "case_id": case.id,
        "vin": case.vin,
        "dealer_name": case.dealer_name,
        "location": case.location,
        "report_date": case.report_date,
        "km": case.km,
        "registration": case.registration,
        "status": case.status,
        "created_at": case.created_at.isoformat() if case.created_at else None,
        "dtc_codes": extraction.dtc_codes if extraction else None,
        "verbatim": extraction.verbatim if extraction else None,
        "images_count": extraction.images_count if extraction else 0,
        "batch_code": extraction.batch_code if extraction else None,
        "analysis": {
            "case_id": case.id,
            "warranty_decision": analysis.warranty_decision if analysis else None,
            "confidence_level": analysis.confidence_level if analysis else None,
            "warranty_score": analysis.warranty_score if analysis else None,
            "issue_description": ai.get("issue_description") if ai else None,
            "failure_phenomena": ai.get("failure_phenomena") if ai else None,
            "fta_tree": ai.get("fta_tree") if ai else None,
            "fishbone": ai.get("fishbone") if ai else None,
            "five_whys": ai.get("five_whys", []) if ai else [],
            "suspected_components": ai.get("suspected_components", []) if ai else [],
            "risk_assessment": ai.get("risk_assessment") if ai else None,
            "fmea_scores": ai.get("fmea_scores", []) if ai else [],
            "solutions": ai.get("solutions", {}) if ai else {},
            "conclusion": ai.get("conclusion") if ai else None,
            "report_summary": ai.get("report_summary") if ai else None,
            "insufficient_data": ai.get("insufficient_data", False) if ai else False,
            "missing_fields": ai.get("missing_fields", []) if ai else [],
        } if analysis else None,
    }
    return result


@app.get("/images/{case_id}")
def get_images(case_id: str, db: Session = Depends(get_db)):
    """Return resized thumbnail images for a case (max 8, JPEG base64)."""
    from parser import make_thumbnail
    case = db.query(Case).filter(Case.id == case_id).first()
    if not case:
        raise HTTPException(status_code=404, detail=f"Case {case_id} not found")
    extraction = db.query(Extraction).filter(Extraction.case_id == case_id).first()
    if not extraction or not extraction.images_b64:
        return {"images": []}
    thumbs = []
    for b64 in (extraction.images_b64 or [])[:8]:
        try:
            thumbs.append(make_thumbnail(b64, max_size=480))
        except Exception:
            pass
    return {"images": thumbs, "count": len(thumbs)}


@app.get("/download/{case_id}")
def download_ppt(case_id: str, db: Session = Depends(get_db)):
    case = db.query(Case).filter(Case.id == case_id).first()
    if not case:
        raise HTTPException(status_code=404, detail=f"Case {case_id} not found")

    analysis = db.query(Analysis).filter(Analysis.case_id == case_id).first()
    if not analysis:
        raise HTTPException(status_code=404, detail="Case has not been analyzed yet. Run analysis first.")

    extraction = db.query(Extraction).filter(Extraction.case_id == case_id).first()

    case_data = {
        "case_id": case.id,
        "vin": case.vin,
        "dealer_name": case.dealer_name,
        "report_date": case.report_date,
        "km": case.km,
        "registration": case.registration,
    }
    extraction_data = {
        "verbatim": extraction.verbatim if extraction else None,
        "dtc_codes": extraction.dtc_codes if extraction else None,
        "batch_code": extraction.batch_code if extraction else None,
        "slide_texts": extraction.raw_slide_text if extraction else [],
    }
    images = extraction.images_b64 if extraction else []

    try:
        ppt_bytes = generate_ppt(case_data, extraction_data, analysis.ai_response or {}, images)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to generate PPT: {str(e)}")

    filename = f"warranty_analysis_{case_id}.pptx"
    return StreamingResponse(
        io.BytesIO(ppt_bytes),
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
