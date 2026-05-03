from datetime import datetime
from sqlalchemy import Column, String, Integer, Float, Text, DateTime, JSON
from database import Base


class Case(Base):
    __tablename__ = "cases"

    id = Column(String, primary_key=True, index=True)
    vin = Column(String, nullable=True)
    dealer_name = Column(String, nullable=True)
    location = Column(String, nullable=True)
    report_date = Column(String, nullable=True)
    km = Column(String, nullable=True)
    registration = Column(String, nullable=True)
    status = Column(String, default="uploaded")
    created_at = Column(DateTime, default=datetime.utcnow)


class Extraction(Base):
    __tablename__ = "extractions"

    id = Column(Integer, primary_key=True, autoincrement=True)
    case_id = Column(String, index=True, nullable=False)
    raw_slide_text = Column(JSON, nullable=True)
    images_count = Column(Integer, default=0)
    dtc_codes = Column(Text, nullable=True)
    verbatim = Column(Text, nullable=True)
    batch_code = Column(String, nullable=True)
    images_b64 = Column(JSON, nullable=True)


class Analysis(Base):
    __tablename__ = "analyses"

    id = Column(Integer, primary_key=True, autoincrement=True)
    case_id = Column(String, index=True, nullable=False)
    ai_response = Column(JSON, nullable=True)
    warranty_decision = Column(String, nullable=True)
    confidence_level = Column(Integer, nullable=True)
    warranty_score = Column(Float, nullable=True)
    generated_at = Column(DateTime, default=datetime.utcnow)
