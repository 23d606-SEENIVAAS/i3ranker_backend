# models.py
from sqlalchemy import Column, String, Integer, Float, LargeBinary, Text, JSON, DateTime, ForeignKey
from config import Base   
# ✅ Removed: TIMESTAMP (MSSQL TIMESTAMP = row version, not datetime!)
# ✅ Removed: from sqlalchemy.dialects.mysql import LONGBLOB

class JobDescriptions(Base):
    __tablename__ = "JobDescriptions"

    jd_id = Column(String(50), primary_key=True)
    title = Column(String(255), nullable=False)
    role = Column(String(100), nullable=False)
    priority = Column(String(50))
    location = Column(String(50))
    jd_text = Column(Text)                   
    min_experience = Column(Integer)
    max_experience = Column(Integer)
    must_have_skills = Column(JSON, nullable=False)
    nice_to_have_skills = Column(JSON)
    domain = Column(String(255))
    recruiter_notes = Column(Text)
    is_active = Column(Integer, default=1)  # 1=active, 0=archived
    created_at = Column(DateTime)

    # ── Outreach Configuration (set at JD creation) ──
    outreach_enabled = Column(Integer, default=0)      # 1=auto-outreach after ranking
    outreach_cutoff_score = Column(Float)               # Minimum score to shortlist
    outreach_email_subject = Column(Text)               # Custom email subject (optional)
    outreach_email_body = Column(Text)                  # Custom email body (optional)


class ResumeBatches(Base):
    __tablename__ = "ResumeBatches"
    
    batch_id = Column(String(50), primary_key=True)
    jd_id = Column(String(50), ForeignKey("JobDescriptions.jd_id"))
    batch_name = Column(String(255))
    upload_count = Column(Integer)
    created_at = Column(DateTime)
 

class Resumes(Base):
    __tablename__ = "Resumes"
 
    resume_id = Column(String(50), primary_key=True)
    jd_id = Column(String(50), ForeignKey("JobDescriptions.jd_id"))
    batch_id = Column(String(50), ForeignKey("ResumeBatches.batch_id"))
    file_name = Column(String(255))
    file_data = Column(LargeBinary)          # ✅ Fixed: LONGBLOB → LargeBinary
    file_type = Column(String(50))
    uploaded_at = Column(DateTime)
    status = Column(String(50))
 
 
class ResumeParsedData(Base):
    __tablename__ = "ResumeParsedData"
 
    resume_id = Column(String(50), ForeignKey("Resumes.resume_id"), primary_key=True)
    candidate_name = Column(String(255))
    email = Column(String(255))
    phone = Column(String(30))
    total_experience = Column(Float)
    skills_extracted = Column(JSON)
    experience_section = Column(JSON)
    education_section = Column(JSON)
    domain_keywords = Column(JSON)
    raw_text = Column(Text)
    parsed_at = Column(DateTime)

    city = Column(String(100))
    state = Column(String(100))
    country = Column(String(100))
    location_normalized = Column(String(255))
 
 
class ResumeScores(Base):
    __tablename__ = "ResumeScores"
 
    score_id = Column(String(50), primary_key=True)
    resume_id = Column(String(50), ForeignKey("Resumes.resume_id"))
    jd_id = Column(String(50), ForeignKey("JobDescriptions.jd_id"))
    batch_id = Column(String(50), ForeignKey("ResumeBatches.batch_id"))
 
    must_have_score = Column(Float)
    nice_to_have_score = Column(Float)
    experience_score = Column(Float)
    location_score = Column(Float)
    role_relevance_score = Column(Float)
    project_relevance_score = Column(Float)
    domain_score = Column(Float)
    seniority_score = Column(Float)
    overall_score = Column(Float)
    is_publish = Column(Integer, default=0)
    is_matched = Column(Integer, default=1)
    mismatch_reasons = Column(JSON)
    reasoning = Column(Text)
    scored_at = Column(DateTime)
 
 
class SelectedResumes(Base):
    __tablename__ = "SelectedResumes"
 
    selected_id = Column(String(50), primary_key=True)
    resume_id = Column(String(50), ForeignKey("Resumes.resume_id"))
    jd_id = Column(String(50), ForeignKey("JobDescriptions.jd_id"))
    batch_id = Column(String(50), ForeignKey("ResumeBatches.batch_id"))
    overall_score = Column(Float)
    rank_position = Column(Integer)
    explanation_text = Column(Text)
    created_at = Column(DateTime)

class CandidateOutreach(Base):
    __tablename__ = "CandidateOutreach"

    outreach_id = Column(String(50), primary_key=True)
    resume_id = Column(String(50), ForeignKey("Resumes.resume_id"), nullable=False)
    jd_id = Column(String(50), ForeignKey("JobDescriptions.jd_id"), nullable=False)
    batch_id = Column(String(50), ForeignKey("ResumeBatches.batch_id"), nullable=False)
    candidate_name = Column(String(255))
    candidate_email = Column(String(255))
    candidate_phone = Column(String(30))
    call_sid = Column(String(64))

    status = Column(String(30), nullable=False)

    email_sent_at = Column(DateTime)
    reminder_sent_at = Column(DateTime)
    call_attempted_at = Column(DateTime)
    responded_at = Column(DateTime)

    escalation_level = Column(Integer, default=1)

    availability_text = Column(Text)
    response_channel = Column(String(20))

    retry_count = Column(Integer, default=0)
    last_error = Column(Text)

    created_at = Column(DateTime, nullable=False)
    updated_at = Column(DateTime)