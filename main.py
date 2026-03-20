# main.py
import os
import uuid
import shutil
import logging
import pdfplumber
import docx
import json
import re
from datetime import datetime, timezone, timedelta
from typing import List, Optional
from dateutil import parser
from fastapi import FastAPI, UploadFile, File, Depends, HTTPException, status, Query, Body, Request
from pydantic import BaseModel
from sqlalchemy.orm import Session
from sqlalchemy import func, over

from config import get_db, engine, Base
import models
from openai import OpenAI
from fastapi.responses import PlainTextResponse, FileResponse
from twilio.twiml.voice_response import VoiceResponse
from dotenv import load_dotenv
from geopy.geocoders import Nominatim
from geopy.extra.rate_limiter import RateLimiter

# ─── Logging ───
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
logger = logging.getLogger(__name__)

# IST timezone (UTC+5:30)
IST = timezone(timedelta(hours=5, minutes=30))

geolocator = Nominatim(user_agent="resume_ranker_location_enricher")
geocode = RateLimiter(geolocator.geocode, min_delay_seconds=1)
def enrich_location(raw_location: str):
    if not raw_location:
        return {
            "raw": None,
            "city": None,
            "state": None,
            "country": None,
            "normalized": None,
        }

    try:
        location = geocode(raw_location, addressdetails=True, language="en")
        if not location or not hasattr(location, "raw"):
            return {
                "raw": raw_location,
                "city": None,
                "state": None,
                "country": None,
                "normalized": raw_location.strip(),
            }

        addr = location.raw.get("address", {})
        city = addr.get("city") or addr.get("town") or addr.get("village")
        state = addr.get("state")
        country = addr.get("country")

        parts = [p for p in [city, state, country] if p]
        normalized = ", ".join(parts) if parts else raw_location.strip()

        return {
            "raw": raw_location,
            "city": city,
            "state": state,
            "country": country,
            "normalized": normalized,
        }

    except Exception as e:
        print(f"Location enrichment failed for '{raw_location}': {e}")
        return {
            "raw": raw_location,
            "city": None,
            "state": None,
            "country": None,
            "normalized": raw_location.strip(),
        }


load_dotenv()

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
if not OPENAI_API_KEY:
    raise ValueError("OPENAI_API_KEY is not set in environment variables!")

client = OpenAI(api_key=OPENAI_API_KEY)

# Twilio Auth Token (needed for webhook signature validation)
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN", "")

# Create tables
Base.metadata.create_all(bind=engine)

# ─── CORS Middleware (allows frontend to connect) ───
from fastapi.middleware.cors import CORSMiddleware
from contextlib import asynccontextmanager

# ✅ FIX: Read allowed origins from .env instead of wildcard "*"
# In .env set: ALLOWED_ORIGINS=https://yourfrontend.com,https://staging.yourfrontend.com
# For local dev: ALLOWED_ORIGINS=http://localhost:3000
ALLOWED_ORIGINS = os.getenv("ALLOWED_ORIGINS", "http://localhost:3000").split(",")

# ═══════════════════════════════════════════════
# APScheduler — Auto-Escalation Background Job
# ═══════════════════════════════════════════════
from apscheduler.schedulers.background import BackgroundScheduler
from followup_service import check_and_escalate

SCHEDULER_INTERVAL_MINUTES = int(os.getenv("SCHEDULER_INTERVAL_MINUTES", 5))

scheduler = BackgroundScheduler()

def _run_escalation_job():
    """Background job that runs check_and_escalate automatically."""
    from config import SessionLocal
    db_session = SessionLocal()
    try:
        print(f"\n🔄 [Scheduler] Auto-escalation running at {datetime.now(IST).strftime('%Y-%m-%d %H:%M:%S IST')}")
        result = check_and_escalate(
            db_session=db_session,
            openai_client=client,
            outreach_model=models.CandidateOutreach,
            jd_model=models.JobDescriptions
        )
        print(f"✅ [Scheduler] Done — Replies: {result['email_replies_found']}, Calls: {result['calls_made']}, Errors: {result['errors']}")
    except Exception as e:
        print(f"❌ [Scheduler] Escalation job failed: {e}")
    finally:
        db_session.close()


# ✅ FIX: Use lifespan instead of deprecated @app.on_event("startup"/"shutdown")
@asynccontextmanager
async def lifespan(app: FastAPI):
    # Startup
    if SCHEDULER_INTERVAL_MINUTES > 0:
        scheduler.add_job(
            _run_escalation_job,
            "interval",
            minutes=SCHEDULER_INTERVAL_MINUTES,
            id="auto_escalation",
            replace_existing=True
        )
        scheduler.start()
        print(f"⏰ Scheduler started — auto-escalation every {SCHEDULER_INTERVAL_MINUTES} minutes")
    else:
        print("⏰ Scheduler disabled (SCHEDULER_INTERVAL_MINUTES=0)")
    yield
    # Shutdown
    if scheduler.running:
        scheduler.shutdown()
        print("⏰ Scheduler stopped")

app = FastAPI(title="AI Resume Ranker & Communication Agent", lifespan=lifespan)

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"],
    allow_headers=["*"],
)


@app.get("/api/v1/scheduler/status")
def scheduler_status():
    """Check the scheduler status and next run time."""
    if not scheduler.running:
        return {"running": False, "message": "Scheduler is disabled"}
    job = scheduler.get_job("auto_escalation")
    return {
        "running": True,
        "interval_minutes": SCHEDULER_INTERVAL_MINUTES,
        "next_run": str(job.next_run_time) if job else None
    }

# -----------------------------
# Utility Helpers
# -----------------------------
def generate_id(prefix: str):
    return f"{prefix}_{uuid.uuid4().hex[:8]}"

def extract_text_from_pdf(file_path: str) -> str:
    """Extract text from PDF."""
    try:
        text = ""
        with pdfplumber.open(file_path) as pdf:
            for page in pdf.pages:
                text += page.extract_text() or ""
        return text
    except Exception as e:
        print(f"PDF extraction failed for {file_path}: {e}")
        return ""

def extract_text_from_docx(file_path: str) -> str:
    """Extract text from DOCX."""
    try:
        doc = docx.Document(file_path)
        return "\n".join([p.text for p in doc.paragraphs])
    except Exception as e:
        print(f"DOCX extraction failed for {file_path}: {e}")
        return ""

def parse_resume_with_ai(text: str) -> dict:
    """Use GPT-4o-mini to parse resume text with comprehensive extraction."""
    if not text.strip():
        return {}

    prompt = f"""
You are an expert resume parser. Extract data ONLY in valid JSON format.

MANDATORY FIELDS:
- candidate_name: string
- contact_info: object (email, phone, location/city)
- current_role: string (most recent job title)
- skills_extracted: array of strings (ALL technical + soft skills, tools, frameworks, languages)
- experience_section: array of objects
    [
        {{
            "job_title": "",
            "company_name": "",
            "duration": "",
            "responsibilities": [],
            "technologies_used": []
        }}
    ]
- projects: array of objects
- education_section: array of objects
- certifications: array of strings
- domain_keywords: array of strings
- work_locations: array of strings

CRITICAL RULES FOR EXPERIENCE DURATION:
1. Extract EXACT date ranges as they appear: "Month Year - Month Year" or "Year - Year"
2. Use "Present" if currently employed
3. DO NOT calculate years - just extract the duration string exactly
4. Examples: "Jan 2020 - Dec 2022", "2020 - Present", "March 2018 - June 2020"

OUTPUT ONLY VALID JSON. No markdown, no comments, no explanations.

RESUME TEXT:
{text}
"""

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3
        )
        ai_text = response.choices[0].message.content
        parsed_data = extract_json_from_text(ai_text)
        
        # POST-PROCESSING: Calculate total experience from experience_section
        if parsed_data and "experience_section" in parsed_data:
            total_exp = calculate_total_experience_robust(parsed_data["experience_section"])
            parsed_data["total_experience"] = total_exp
            
            print(f"✓ Calculated total experience: {total_exp} years")
        
        return parsed_data
    except Exception as e:
        print(f"GPT parsing failed: {e}")
        return {}

def extract_json_from_text(text: str) -> dict:
    """Extract JSON from GPT response."""
    try:
        # Remove markdown code blocks if present
        text = re.sub(r'```json\s*|\s*```', '', text)
        match = re.search(r"\{.*\}", text, re.DOTALL)
        if match:
            return json.loads(match.group())
        return {}
    except Exception as e:
        print(f"JSON extraction failed: {e}")
        return {}


def deserialize_json(value):
    """Safely deserialize a JSON field that may be a string or already a list/dict."""
    if value is None:
        return None
    if isinstance(value, (list, dict)):
        return value
    if isinstance(value, str):
        try:
            return json.loads(value)
        except Exception:
            return value
    return value


def intelligent_resume_validation(
    jd_data: dict,
    user_mandatory_skills: List[str],
    user_additional_skills: List[str],
    user_recruiter_notes: str,
    resume_data: dict
) -> dict:
    """
    Use GPT to intelligently validate if resume matches the required skills.
    Combines JD data with user-provided criteria for comprehensive validation.
    Uses human-like thinking for skill matching (e.g., SQL matches MySQL, PostgreSQL).
    """
    
    # Merge JD skills with user-provided skills
    jd_mandatory = jd_data.get('must_have_skills', [])
    jd_additional = jd_data.get('nice_to_have_skills', [])
    jd_recruiter_notes = jd_data.get('recruiter_notes', '')
    
    # Combine both sources (JD + User input)
    all_mandatory_skills = list(set(jd_mandatory + user_mandatory_skills))
    all_additional_skills = list(set(jd_additional + user_additional_skills))
    
    # Combine recruiter notes
    combined_recruiter_notes = f"{jd_recruiter_notes}\n{user_recruiter_notes}".strip()
    
    prompt = f"""
You are an expert technical recruiter with deep understanding of technology skills, equivalents, industry practices, seniority evaluation, and human-like skill inference. Your job is to accurately evaluate how well a candidate fits a job description using ONLY the information provided below.

==============================================================
JOB DESCRIPTION DETAILS
==============================================================
- Title: {jd_data.get('title')}
- Role: {jd_data.get('role')}
- Location: {jd_data.get('location', 'Any')}
- Experience Required: {jd_data.get('min_experience', 0)}–{jd_data.get('max_experience', 20)} years
- Domain: {jd_data.get('domain', 'Any')}
- Job Description Text (trimmed): {jd_data.get('jd_text', 'Not provided')[:500]}

==============================================================
COMBINED REQUIREMENTS (JD + USER INPUT)
==============================================================
- Mandatory Skills (MUST HAVE): {', '.join(all_mandatory_skills)}
- Additional Skills (Nice to Have): {', '.join(all_additional_skills)}
- Recruiter’s Notes: {combined_recruiter_notes}

==============================================================
CANDIDATE PROFILE (PARSED RESUME)
==============================================================
- Name: {resume_data.get('candidate_name')}
- Current Role: {resume_data.get('current_role', 'Unknown')}
- Location: {resume_data.get('location_normalized', 'Unknown')}
- Total Experience (years): {resume_data.get('total_experience')}
- Skills Extracted: {', '.join(resume_data.get('skills_extracted', []))}
- Work Experience (trimmed): {json.dumps(resume_data.get('experience_section', []), indent=2)[:1500]}
- Projects (trimmed): {json.dumps(resume_data.get('projects', []), indent=2)[:800]}
- Education (trimmed): {json.dumps(resume_data.get('education_section', []), indent=2)[:500]}

IMPORTANT RULE:  
Use the **Total Experience** provided above exactly as given.  
Do NOT recalculate or reinterpret years of experience beyond reasonable inference.

==============================================================
CRITICAL SKILL MATCHING RULES
==============================================================

Think like a senior recruiter, not a keyword matcher. Use equivalence, inference, and practical reasoning.

1. DATABASE SKILLS (interchangeable groups)
   - "SQL" ↔ MySQL, PostgreSQL, MS SQL Server, Oracle SQL, SQLite, MariaDB
   - "NoSQL" ↔ MongoDB, Cassandra, Redis, DynamoDB, CouchDB

2. PROGRAMMING LANGUAGES (versions and synonyms)
   - Python ↔ Python2 / Python3 / CPython
   - Java ↔ Java 8 / 11 / 17 / Core Java
   - JavaScript ↔ ES6+ / Node.js / TypeScript

3. FRAMEWORKS & LIBRARIES (family-level matching)
   - React ↔ React.js / ReactJS / React Native / Next.js
   - Angular ↔ AngularJS / Angular 2+
   - Node ↔ Node.js / NodeJS / Express.js / NestJS
   - Spring ↔ Spring Boot / Spring MVC
   - Django ↔ Django REST Framework (DRF)

4. CLOUD PLATFORMS (conceptual transferability)
   - AWS ↔ EC2, S3, Lambda, RDS, DynamoDB
   - Azure ↔ Azure Functions, Blob Storage
   - GCP ↔ Cloud Functions, BigQuery
   - Cloud experience is transferable across providers.

5. DEVOPS & TOOLS
   - Docker ↔ Kubernetes (often paired)
   - CI/CD ↔ Jenkins, GitHub Actions, GitLab CI, CircleCI, Travis CI
   - Git ↔ GitHub / GitLab / Bitbucket

6. SYNONYMS & SKILL VARIATIONS
   - Machine Learning ↔ ML ↔ Deep Learning (if advanced)
   - AI ↔ Artificial Intelligence ↔ ML (broad)
   - Frontend ↔ UI Development
   - Backend ↔ Server-side
   - Full Stack implies both frontend and backend

7. EXPERIENCE-BASED INFERENCE (reasonable inference only)
   - 5+ years Java → likely understands OOP, design patterns
   - Built REST APIs → knows HTTP/JSON
   - React + Node → likely Full Stack capable
   - MySQL + PostgreSQL → strong relational DB background

8. SENIORITY ESTIMATION
   - 0–2 yrs → Junior
   - 2–5 yrs → Mid-level
   - 5–8 yrs → Senior
   - 8+ yrs → Lead/Principal

==============================================================
STRICT VALIDATION RULES
==============================================================

Do NOT hallucinate skills or experience not present in the resume.
Do NOT invent certifications, tools, projects, or job titles.

Base your evaluation ONLY on:
- JD details
- combined requirements
- parsed resume data

If any information is missing, state it clearly and score accordingly.

LOCATION & DOMAIN MATCH:
- Consider these secondary unless the recruiter’s notes say otherwise.

==============================================================
SCORING GUIDELINES
==============================================================

Overall Score =  
( Mandatory Skills Score × 0.70 ) +  
( Additional Skills Score × 0.20 ) +  
( Experience Alignment × 0.10 )

Mandatory Skills:
- Match must be ≥ 70% (consider equivalents)
- Missing mandatory skills should reduce score heavily

Additional Skills:
- Boost score but cannot compensate for missing mandatory skills

Experience:
- Compare candidate's total experience with JD range

Role Alignment:
- Candidate's current role vs JD role matters (but do not penalize harshly for minor title variations)

==============================================================
OUTPUT FORMAT (STRICT JSON ONLY)
==============================================================

Return ONLY valid JSON. No markdown, no comments, no text before/after.

Example structure (values MUST be real numbers/strings, no ranges):

{{
  "overall_score": 85,
  "mandatory_skills_analysis": {{
    "score": 90,
    "matched_skills": [
      {{"required": "SQL", "candidate_has": "MySQL, PostgreSQL", "match_type": "equivalent"}}
    ],
    "missing_skills": ["Kafka"],
    "match_percentage": 80,
    "reasoning": "Explanation of how mandatory skills were matched"
  }},
  "additional_skills_analysis": {{
    "score": 60,
    "matched_skills": [
      {{"required": "Docker", "candidate_has": "Docker, Kubernetes", "match_type": "exact"}}
    ],
    "missing_skills": [],
    "match_percentage": 60,
    "reasoning": "Explanation of additional skills"
  }},
  "experience_and_seniority": {{
    "score": 75,
    "total_years": 5.5,
    "seniority_level": "Senior",
    "is_appropriate": true,
    "reasoning": "Experience fits JD requirements"
  }},
  "key_notes": "Short summary of candidate fit, strengths, and concerns."
}}

Only output the final JSON object.
No extra text.

"""

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.2
        )
        result = extract_json_from_text(response.choices[0].message.content)
        return result
    except Exception as e:
        print(f"Validation failed: {e}")
        return {
            "overall_score": 50,
            "mandatory_skills_analysis": {
                "score": 50,
                "matched_skills": [],
                "missing_skills": [],
                "match_percentage": 0,
                "reasoning": "Validation error occurred"
            },
            "additional_skills_analysis": {
                "score": 0,
                "matched_skills": [],
                "match_percentage": 0,
                "reasoning": "Not evaluated"
            },
            "experience_and_seniority": {
                "score": 50,
                "total_years": 0,
                "seniority_level": "Unknown",
                "is_appropriate": True,
                "reasoning": "Could not assess"
            },
            "key_notes": "Unable to perform detailed validation due to technical error"
        }


def calculate_total_experience_robust(experience_section: List[dict]) -> float:
    """
    Robustly calculate total years of experience from experience section.
    Handles various date formats and edge cases.
    """
    if not experience_section:
        return 0.0
    
    total_months = 0
    current_date = datetime.now()
    
    for exp in experience_section:
        duration = exp.get("duration", "")
        if not duration:
            continue
        
        # Try to extract start and end dates
        start_date, end_date = extract_date_range(duration, current_date)
        
        if start_date and end_date:
            # Calculate months between dates
            months = (end_date.year - start_date.year) * 12 + (end_date.month - start_date.month)
            total_months += max(0, months)
    
    # Convert months to years with 1 decimal precision
    total_years = round(total_months / 12, 1)
    return total_years


def extract_date_range(duration_str: str, current_date: datetime) -> tuple:
    """
    Extract start and end dates from duration string.
    """
    duration_str = duration_str.strip()
    
    # Replace various dash types with standard hyphen
    duration_str = re.sub(r'[–—−]', '-', duration_str)
    
    # Split on dash/hyphen
    parts = re.split(r'\s*-\s*', duration_str)
    
    if len(parts) != 2:
        return None, None
    
    start_str, end_str = parts[0].strip(), parts[1].strip()
    
    try:
        # Parse start date
        start_date = parse_flexible_date(start_str)
        
        # Parse end date (handle "Present" case)
        if end_str.lower() in ['present', 'current', 'now']:
            end_date = current_date
        else:
            end_date = parse_flexible_date(end_str)
        
        return start_date, end_date
    
    except Exception as e:
        print(f"Date parsing failed for '{duration_str}': {e}")
        return None, None


def parse_flexible_date(date_str: str) -> datetime:
    """
    Parse date string flexibly handling various formats.
    """
    date_str = date_str.strip()
    
    # If only year is provided (e.g., "2020")
    year_only = re.match(r'^(\d{4})$', date_str)
    if year_only:
        year = int(year_only.group(1))
        return datetime(year, 1, 1)
    
    # Try standard date parsing with dateutil
    try:
        return parser.parse(date_str, fuzzy=True)
    except:
        # Fallback: extract year manually
        year_match = re.search(r'(\d{4})', date_str)
        if year_match:
            year = int(year_match.group(1))
            return datetime(year, 1, 1)
        raise ValueError(f"Could not parse date: {date_str}")

def extract_text_from_pdf_bytes(file_bytes: bytes) -> str:
    from io import BytesIO
    from pdfminer.high_level import extract_text

    return extract_text(BytesIO(file_bytes))

def extract_text_from_docx_bytes(file_bytes: bytes) -> str:
    from io import BytesIO
    import docx

    doc = docx.Document(BytesIO(file_bytes))
    return "\n".join([para.text for para in doc.paragraphs])

def parse_jd_with_ai(jd_text: str) -> dict:
    prompt = f"""
You are an expert Job Description Analyzer.
 
Extract ONLY the following JSON structure:
{{
"title": "",
"role": "",
"priority": "",
"location": "",
"min_experience": "",
"max_experience": "",
"must_have_skills": [],
"nice_to_have_skills": [],
"domain": "",
"recruiter_notes": "",
"jd_text_cleaned": ""
}}
 
Rules:
- Priority must be one of: High, Medium, Low when present in the JD.
- If experience appears like "4-8 years", split into min_experience=4, max_experience=8.
- Return ONLY valid JSON. No markdown.
 
JD TEXT:
{jd_text}
"""
 
    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.2
    )
 
    return extract_json_from_text(response.choices[0].message.content)

# -----------------------------
# Pydantic Models
# -----------------------------
class JobDescriptionCreate(BaseModel):
    title: str
    role: str
    priority: str
    location: str | None = None
    jd_text: str | None = None
    min_experience: int | None = None
    max_experience: int | None = None
    must_have_skills: List[str]
    nice_to_have_skills: List[str] | None = None
    domain: str | None = None
    recruiter_notes: str | None = None

class JobDescriptionResponse(BaseModel):
    jd_id: str
    title: str
    role: str
    priority: str
    location: Optional[str]
    jd_text: Optional[str]
    min_experience: Optional[int]
    max_experience: Optional[int]
    must_have_skills: List[str]
    nice_to_have_skills: Optional[List[str]]
    domain: Optional[str]
    recruiter_notes: Optional[str]
    created_at: Optional[datetime]

    model_config = {"from_attributes": True}


class BatchResponse(BaseModel):
    batch_id: str
    batch_name: str
    jd_id: str
    upload_count: int
    created_at: datetime

    model_config = {"from_attributes": True}

class JobDescriptionListItem(BaseModel):
    """Simplified JD model for listing"""
    jd_id: str
    title: str
    role: str
    priority: str
    location: Optional[str]
    domain: Optional[str]
    min_experience: Optional[int]
    max_experience: Optional[int]
    must_have_skills: List[str]
    nice_to_have_skills: Optional[List[str]]
    created_at: datetime
    total_batches: int = 0
    total_resumes: int = 0
    last_batch_date: Optional[datetime] = None

    model_config = {"from_attributes": True}

class BatchDetailedResponse(BaseModel):
    """Enhanced batch response with statistics"""
    batch_id: str
    batch_name: str
    jd_id: str
    upload_count: int
    created_at: datetime
    parsed_count: int = 0
    failed_count: int = 0
    scored_count: int = 0
    avg_score: Optional[float] = None
    top_candidate_name: Optional[str] = None
    top_candidate_score: Optional[float] = None

    model_config = {"from_attributes": True}

class CandidateRankResponse(BaseModel):
    """Candidate ranking with comprehensive details"""
    resume_id: str
    candidate_name: str
    rank: int
    overall_score: float
    batch_id: str
    batch_name: str
    total_experience: float
    skills_matched: int
    skills_total: int
    location: Optional[str]
    scored_at: datetime

# --------------------------------------------------------------

# class RankingCriteria(BaseModel):
#     """User-defined criteria for ranking resumes (optional - will merge with JD data)"""
#     mandatory_skills: List[str] = []
#     additional_skills: List[str] = []
#     recruiter_notes: str = ""

class RankingCriteria(BaseModel):
    """User-defined criteria for ranking resumes (optional - will merge with JD data)"""
    mandatory_skills: List[str] = []
    additional_skills: List[str] = []
    recruiter_notes: str = ""
    weights: dict = {
        "mandatory_percentage": 70,
        "additional_percentage": 20,
        "experience_percentage": 10
    }

class OutreachStartRequest(BaseModel):
    jd_id: str
    batch_id: str
    cutoff_score: float
    exclude_already_contacted: bool = True
    custom_subject: Optional[str] = None   # ← From preview/edit step
    custom_body: Optional[str] = None      # ← From preview/edit step


class OutreachPreviewRequest(BaseModel):
    jd_id: str
    batch_id: str
    cutoff_score: float
    exclude_already_contacted: bool = True


# -----------------------------
# API ENDPOINTS
# -----------------------------
@app.get("/")
def home():
    return {"message": "API is running"}

@app.get("/health")
def health_check():
    return {"status": "ok"}
@app.get("/api/v1/dashboard/stats")
def get_dashboard_stats(db: Session = Depends(get_db)):
    try:
        # --- Job Stats ---
        total_jobs = db.query(models.JobDescriptions).count()
        active_jobs = db.query(models.JobDescriptions).filter(models.JobDescriptions.is_active == 1).count()
        inactive_jobs = total_jobs - active_jobs

        latest_job = (
            db.query(models.JobDescriptions)
            .order_by(models.JobDescriptions.created_at.desc())
            .first()
        )
        latest_job_date = latest_job.created_at if latest_job else None

        # --- Resume Stats ---
        total_resumes = db.query(models.Resumes).count()

        published_resumes = (
            db.query(models.ResumeScores)
            .filter(models.ResumeScores.is_publish == 1)
            .distinct(models.ResumeScores.resume_id)
            .count()
        )
        unpublished_resumes = total_resumes - published_resumes

        # --- Batch Stats ---
        total_batches = db.query(models.ResumeBatches).count()
        latest_batch = (
            db.query(models.ResumeBatches)
            .order_by(models.ResumeBatches.created_at.desc())
            .first()
        )
        latest_batch_date = latest_batch.created_at if latest_batch else None

        # --- Scored & Selected Stats ---
        total_scored = db.query(models.ResumeScores).count()
        total_selected = db.query(models.SelectedResumes).count()

        # -----------------------------------------------------
        # 🔥 NEW SECTION: Latest 5 Posted Jobs with Candidate Count
        # -----------------------------------------------------
        latest_5_jobs = (
            db.query(models.JobDescriptions)
            .order_by(models.JobDescriptions.created_at.desc())
            .limit(5)
            .all()
        )

        latest_jobs_list = []
        for job in latest_5_jobs:
            candidate_count = (
            db.query(models.ResumeScores.resume_id)
            .filter(
                models.ResumeScores.jd_id == job.jd_id,
                models.ResumeScores.is_publish == 1
            )
            .distinct()
            .count()
        )

            latest_jobs_list.append({
                "jd_id": job.jd_id,
                "title": job.title,
                "priority": job.priority,
                "is_active": job.is_active,
                "posted_date": job.created_at,
                "candidate_count": candidate_count
            })

        # -----------------------------------------------------
        # 🔥 NEW SECTION: Top 5 Ranked Candidates (Dynamic Ranking)
        # -----------------------------------------------------
        recent_7_jobs = (
            db.query(models.JobDescriptions)
            .filter(models.JobDescriptions.is_active == 1)
            .order_by(models.JobDescriptions.created_at.desc())
            .limit(7)
            .all()
        )

        jobs_with_top_candidates = []

        for job in recent_7_jobs:

            top_candidates = (
                db.query(
                    models.ResumeScores.resume_id,
                    models.ResumeScores.overall_score,
                    models.ResumeScores.scored_at,
                    models.ResumeParsedData.candidate_name,

                    over(
                        func.rank(),
                        order_by=models.ResumeScores.overall_score.desc()
                    ).label("rank_position")
                )
                .join(
                    models.ResumeParsedData,
                    models.ResumeScores.resume_id == models.ResumeParsedData.resume_id
                )
                .filter(models.ResumeScores.jd_id == job.jd_id)
                .filter(models.ResumeScores.is_publish == 1)
                .order_by(models.ResumeScores.overall_score.desc())
                .limit(5)
                .all()
            )

            candidate_list = []
            for c in top_candidates:
                candidate_list.append({
                    "resume_id": c.resume_id,
                    "candidate_name": c.candidate_name,
                    "job_title": job.title,
                    "overall_score": c.overall_score,
                    "rank_position": c.rank_position,
                    "posted_on": c.scored_at
                })

            jobs_with_top_candidates.append({
                "jd_id": job.jd_id,
                "title": job.title,
                "priority": job.priority,
                "location": job.location,
                "posted_date": job.created_at,
                "top_candidates": candidate_list
            })

        # -----------------------------------------------------
        # RETURN ALL STATS
        # -----------------------------------------------------
        return {
            "jobs": {
                "total": total_jobs,
                "active": active_jobs,
                "inactive": inactive_jobs,
                "latest_created_at": latest_job_date
            },
            "resumes": {
                "total": total_resumes,
                "published": published_resumes,
                "unpublished": unpublished_resumes
            },
            "batches": {
                "total": total_batches,
                "latest_created_at": latest_batch_date
            },
            "scores": {
                "total_scored_candidates": total_scored,
            },
            "latest_jobs": latest_jobs_list,
            "top_ranked_candidates": jobs_with_top_candidates
        }

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch dashboard stats: {str(e)}")

@app.get("/api/v1/all-profiles")
def get_all_profiles(db: Session = Depends(get_db)):
    """
    Returns only:
    - Active Jobs (is_active = 1)
    - Published Candidates (is_publish = 1)
    - JD, Batch, Resume, Parsed Data (without skills_extracted)
    - Score Details (only for published resumes)
    """

    # Fetch only ACTIVE JDs
    jds = db.query(models.JobDescriptions).filter(
        models.JobDescriptions.is_active == 1
    ).all()

    output = []

    for jd in jds:

        jd_block = {
            "jd_id": jd.jd_id,
            "title": jd.title,
            "domain": jd.domain,
            "role": jd.role,
            "location": jd.location,
            "batches": []
        }

        # Fetch batches for this JD
        batches = db.query(models.ResumeBatches).filter_by(jd_id=jd.jd_id).all()

        for batch in batches:

            batch_block = {
                "batch_id": batch.batch_id,
                "resumes": []
            }

            # Fetch resumes in this batch
            resumes = db.query(models.Resumes).filter_by(
                batch_id=batch.batch_id,
                jd_id=jd.jd_id
            ).all()

            for res in resumes:

                # Fetch score but ONLY published candidates
                score = db.query(models.ResumeScores).filter_by(
                    resume_id=res.resume_id,
                    jd_id=jd.jd_id,
                    batch_id=batch.batch_id,
                    is_publish=1
                ).first()

                # Skip if candidate is NOT published
                if not score:
                    continue

                # Fetch parsed data
                parsed = db.query(models.ResumeParsedData).filter_by(
                    resume_id=res.resume_id
                ).first()

                resume_block = {
                    "resume_id": res.resume_id,

                    # PARSED PROFILE DETAILS (skills_extracted removed)
                    "parsed": {
                        "candidate_name": parsed.candidate_name if parsed else None,
                        "total_experience": parsed.total_experience if parsed else None,
                        "city": parsed.city if parsed else None,
                        "state": parsed.state if parsed else None,
                        "country": parsed.country if parsed else None
                    },

                    # SCORE DETAILS (published only)
                    "score": {
                        "overall_score": score.overall_score,
                        "must_have_score": score.must_have_score,
                        "nice_to_have_score": score.nice_to_have_score,
                        "experience_score": score.experience_score,
                        "reasoning": score.reasoning,
                    }
                }

                batch_block["resumes"].append(resume_block)

            # Only add batch if resumes exist
            if batch_block["resumes"]:
                jd_block["batches"].append(batch_block)

        # Only add JD if it has valid resumes
        if jd_block["batches"]:
            output.append(jd_block)

    return {
        "status": "True",
        "total_jds": len(output),
        "data": output
    }


@app.post("/api/v1/jds/upload", )
async def upload_jd(file: UploadFile = File(...), db: Session = Depends(get_db)):
    file_ext = file.filename.lower()
    file_bytes = await file.read()
 
    # Extract text
    if file_ext.endswith(".pdf"):
        jd_text = extract_text_from_pdf_bytes(file_bytes)
    elif file_ext.endswith(".docx"):
        jd_text = extract_text_from_docx_bytes(file_bytes)
    else:
        raise HTTPException(400, "Only PDF and DOCX JD files supported")
 
    if not jd_text.strip():
        raise HTTPException(400, "Could not extract text from JD file")
 
    # Parse with AI
    parsed_raw = parse_jd_with_ai(jd_text)
 
    # Normalize output to match create_jds format
    parsed_jd = {
        "title": parsed_raw.get("title", ""),
        "role": parsed_raw.get("role", ""),
        "priority": parsed_raw.get("priority") or "Medium",
        "location": parsed_raw.get("location", ""),
        "jd_text": parsed_raw.get("jd_text_cleaned", jd_text),
        "min_experience": int(parsed_raw.get("min_experience") or 0),
        "max_experience": int(parsed_raw.get("max_experience") or 0),
        "must_have_skills": parsed_raw.get("must_have_skills", []),
        "nice_to_have_skills": parsed_raw.get("nice_to_have_skills", []),
        "domain": parsed_raw.get("domain", ""),
        "recruiter_notes": parsed_raw.get("recruiter_notes", "")
    }
 
    # Auto-create JD in DB
    jd_id = generate_id("jd")
    jd_record = models.JobDescriptions(
        jd_id=jd_id,
        created_at=datetime.utcnow(),        
 
        **parsed_jd
    )
 
    db.add(jd_record)
    db.commit()
    db.refresh(jd_record)
 
    return {
        "status": "True",
        "message": "JD uploaded, parsed, and created successfully",
        "jd_id": jd_id,
        "parsed_jd": parsed_jd
    }

@app.get("/api/v1/generate_jd_id")
def generate_random_jd_id():
    """
    Generate a new unique JD ID for frontend.
    This does NOT save anything to DB.
    """
    new_jd_id = generate_id("jd")
    return {"jd_id": new_jd_id}

@app.post("/api/v1/create_jds", status_code=status.HTTP_201_CREATED, )
def create_jd(jd: JobDescriptionCreate, db: Session = Depends(get_db)):
    try:
        jd_id = generate_id("jd")
        record = models.JobDescriptions(
            jd_id=jd_id,
            title=jd.title,
            role=jd.role,
            priority=jd.priority,
            location=jd.location,
            jd_text=jd.jd_text,
            min_experience=jd.min_experience,
            max_experience=jd.max_experience,
            must_have_skills=jd.must_have_skills,
            nice_to_have_skills=jd.nice_to_have_skills,
            domain=jd.domain,
            recruiter_notes=jd.recruiter_notes,
            created_at=datetime.now(IST)
        )
        try:
            db.add(record)
            db.commit()
        except:
            db.rollback()
            raise HTTPException(500, "Could not save JD")
        return {"status": "True", "jd_id": jd_id}
    except Exception as e:
        return {"status":"False","error":str(e)}
        


# @app.get("/api/v1/get_jds")
# def get_all_job_descriptions(db: Session = Depends(get_db)):
#     try:
#         records = db.query(models.JobDescriptions).all()
#         if not records:
#             return {"status": "False", "error": "No JDs found"}

#         return {
#             "status": "True",
#             "count": len(records),
#             "data": records
#         }

#     except Exception as e:
#         return {
#             "status": "False",
#             "error": str(e)
#         }


# @app.get("/api/v1/jds/{jd_id}/batches", response_model=List[BatchResponse])
# def get_batches_for_jd(jd_id: str, db: Session = Depends(get_db)):
#     """Get all resume batches for a JD."""
#     batches = db.query(models.ResumeBatches).filter_by(jd_id=jd_id).order_by(
#         models.ResumeBatches.created_at.desc()
#     ).all()
#     return batches


@app.get("/api/v1/jds", response_model=List[JobDescriptionListItem], )
def get_all_jds_with_stats(db: Session = Depends(get_db)):
    """
    Get all job descriptions with batch and resume statistics.
    Returns: List of JDs with aggregated data for frontend display.
    """
    try:
        jds = db.query(models.JobDescriptions).order_by(
            models.JobDescriptions.created_at.desc()
        ).all()
        
        result = []
        for jd in jds:
            # Count batches for this JD
            total_batches = db.query(models.ResumeBatches).filter_by(
                jd_id=jd.jd_id
            ).count()
            
            # Count total resumes across all batches
            total_resumes = db.query(models.Resumes).filter_by(
                jd_id=jd.jd_id
            ).count()
            
            # Get last batch date
            last_batch = db.query(models.ResumeBatches).filter_by(
                jd_id=jd.jd_id
            ).order_by(models.ResumeBatches.created_at.desc()).first()
            
            last_batch_date = last_batch.created_at if last_batch else None
            
            jd_item = JobDescriptionListItem(
                jd_id=jd.jd_id,
                title=jd.title,
                role=jd.role,
                priority=jd.priority,
                location=jd.location,
                domain=jd.domain,
                min_experience=jd.min_experience,
                max_experience=jd.max_experience,
                must_have_skills=jd.must_have_skills or [],
                nice_to_have_skills=jd.nice_to_have_skills or [],
                created_at=jd.created_at,
                total_batches=total_batches,
                total_resumes=total_resumes,
                last_batch_date=last_batch_date
            )
            result.append(jd_item)
        
        return result
    
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch JDs: {str(e)}")

@app.put("/api/v1/jds/{jd_id}/deactivate")
def deactivate_jd(jd_id: str, db: Session = Depends(get_db)):
    jd = db.query(models.JobDescriptions).filter(models.JobDescriptions.jd_id == jd_id).first()
    if not jd:
        raise HTTPException(404, "JD not found")

    jd.is_active = 0
    db.commit()

    return {"status": True, "message": "Job deactivated successfully", "jd_id": jd_id}

@app.put("/api/v1/jds/{jd_id}/activate")
def activate_jd(jd_id: str, db: Session = Depends(get_db)):
    jd = db.query(models.JobDescriptions).filter(models.JobDescriptions.jd_id == jd_id).first()
    if not jd:
        raise HTTPException(404, "JD not found")

    jd.is_active = 1
    db.commit()

    return {"status": True, "message": "Job activated successfully", "jd_id": jd_id}


@app.get("/api/v1/jds/{jd_id}", response_model=JobDescriptionResponse, )
def get_jd_details(jd_id: str, db: Session = Depends(get_db)):
    """
    Get detailed information about a specific job description.
    """
    try:
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")
        
        return jd
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch JD: {str(e)}")


@app.get("/api/v1/jds/{jd_id}/batches", response_model=List[BatchDetailedResponse], )
def get_batches_with_details(jd_id: str, db: Session = Depends(get_db)):
    """
    Get all batches for a JD with detailed statistics including:
    - Upload count
    - Parsed/failed counts
    - Average score
    - Top candidate info
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")
        
        batches = db.query(models.ResumeBatches).filter_by(jd_id=jd_id).order_by(
            models.ResumeBatches.created_at.desc()
        ).all()
        
        result = []
        for batch in batches:
            # Count parsed resumes
            parsed_count = db.query(models.ResumeParsedData).join(
                models.Resumes
            ).filter(
                models.Resumes.batch_id == batch.batch_id,
                models.Resumes.jd_id == jd_id
            ).count()
            
            # Count failed resumes
            failed_count = db.query(models.Resumes).filter(
                models.Resumes.batch_id == batch.batch_id,
                models.Resumes.jd_id == jd_id,
                models.Resumes.status == "failed"
            ).count()
            
            # Count scored resumes
            scored_count = db.query(models.ResumeScores).filter_by(
                batch_id=batch.batch_id,
                jd_id=jd_id
            ).count()
            
            # Calculate average score
            from sqlalchemy import func
            avg_score_result = db.query(
                func.avg(models.ResumeScores.overall_score)
            ).filter_by(
                batch_id=batch.batch_id,
                jd_id=jd_id
            ).scalar()
            
            avg_score = round(float(avg_score_result), 2) if avg_score_result else None
            
            # Get top candidate
            top_score_entry = db.query(models.ResumeScores).filter_by(
                batch_id=batch.batch_id,
                jd_id=jd_id
            ).order_by(models.ResumeScores.overall_score.desc()).first()
            
            top_candidate_name = None
            top_candidate_score = None
            
            if top_score_entry:
                parsed_data = db.query(models.ResumeParsedData).filter_by(
                    resume_id=top_score_entry.resume_id
                ).first()
                if parsed_data:
                    top_candidate_name = parsed_data.candidate_name
                    top_candidate_score = round(top_score_entry.overall_score, 2)
            
            batch_detail = BatchDetailedResponse(
                batch_id=batch.batch_id,
                batch_name=batch.batch_name,
                jd_id=batch.jd_id,
                upload_count=batch.upload_count,
                created_at=batch.created_at,
                parsed_count=parsed_count,
                failed_count=failed_count,
                scored_count=scored_count,
                avg_score=avg_score,
                top_candidate_name=top_candidate_name,
                top_candidate_score=top_candidate_score
            )
            result.append(batch_detail)
        
        return result
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch batches: {str(e)}")


@app.post("/api/v1/resumes/parse", )
def upload_and_parse_resumes(
    jd_id: str,
    batch_name: Optional[str] = None,
    files: List[UploadFile] = File(...),
    db: Session = Depends(get_db)
):
    """
    Upload and parse resumes with batch tracking.
    This version is defensive: per-file errors are collected and don't abort the batch.
    Returns a JSON summary at the end.
    """
    try:
        if len(files) > 50:
            raise HTTPException(400, "Maximum 50 resumes allowed")

        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(404, "JD not found")

        # Create batch
        batch_id = generate_id("batch")
        if not batch_name:
            batch_name = f"Upload {datetime.now().strftime('%Y-%m-%d %H:%M')}"

        batch = models.ResumeBatches(
            batch_id=batch_id,
            jd_id=jd_id,
            batch_name=batch_name,
            upload_count=len(files),
            created_at=datetime.now(IST)
        )
        db.add(batch)
        db.flush()

        os.makedirs("uploads", exist_ok=True)
        parsed_responses = []

        for file in files:
            resume_id = generate_id("rs")
            file_bytes = file.file.read()

            # create initial resume record (uploaded) so we have an id
            rec = models.Resumes(
                resume_id=resume_id,
                jd_id=jd_id,
                batch_id=batch_id,
                file_name=file.filename,
                file_data=file_bytes,
                file_type=file.content_type,
                status="uploaded",
                uploaded_at=datetime.now(IST)
            )
            db.add(rec)
            db.flush()

            try:
                # Extract text
                if file.filename.lower().endswith(".pdf"):
                    text = extract_text_from_pdf_bytes(file_bytes)
                elif file.filename.lower().endswith(".docx"):
                    text = extract_text_from_docx_bytes(file_bytes)
                else:
                    text = ""

                # Parse with AI
                ai_parsed = parse_resume_with_ai(text) or {}
                if not isinstance(ai_parsed, dict):
                    ai_parsed = {}

                candidate_name = ai_parsed.get("candidate_name") or "Unknown"
                skills = ai_parsed.get("skills_extracted") or []
                exp_section = ai_parsed.get("experience_section")
                if not isinstance(exp_section, list):
                    exp_section = []

                # compute total experience (try AI value first, else compute)
                total_experience = 0.0
                ai_total = ai_parsed.get("total_experience")
                if ai_total:
                    try:
                        total_experience = float(ai_total)
                    except Exception:
                        m = re.search(r"(\d+(\.\d+)?)", str(ai_total))
                        if m:
                            total_experience = float(m.group(1))

                if total_experience == 0.0 and exp_section:
                    try:
                        total_experience = calculate_total_experience_robust(exp_section)
                    except Exception as ex:
                        print(f"Experience calc failed for {file.filename}: {ex}")

                # safe extraction for location
                contact_info = ai_parsed.get("contact_info") or {}
                email = None
                phone = None
                if isinstance(contact_info, dict):
                    email = (contact_info.get("email") or "").strip() or None
                    phone = (contact_info.get("phone") or "").strip() or None
                work_locations = ai_parsed.get("work_locations") or []
                if isinstance(work_locations, str):
                    work_locations = [work_locations] if work_locations.strip() else []
                raw_location = contact_info.get("location") or (work_locations[0] if len(work_locations) > 0 else None)

                loc_info = enrich_location(raw_location)

                # Save parsed entry
                parsed_entry = models.ResumeParsedData(
                resume_id=resume_id,
                candidate_name=candidate_name,
                email=email,
                phone=phone,
                total_experience=total_experience,
                skills_extracted=skills,
                experience_section=exp_section,
                education_section=ai_parsed.get("education_section", []),
                domain_keywords=ai_parsed.get("domain_keywords", []),
                raw_text=text,
                parsed_at=datetime.now(IST),
                city=loc_info["city"],
                state=loc_info["state"],
                country=loc_info["country"],
                location_normalized=loc_info["normalized"]
            )


                db.add(parsed_entry)

                parsed_responses.append({
                    "resume_id": resume_id,
                    "file_name": file.filename,
                    "candidate_name": candidate_name,
                    "total_experience": total_experience,
                    "skills": skills,
                    "location_raw": raw_location,
                    "city": loc_info["city"],
                    "state": loc_info["state"],
                    "country": loc_info["country"],
                    "location_normalized": loc_info["normalized"],
                    "status": "parsed"
                })

            except Exception as e:
                # mark resume as failed and continue processing next file
                try:
                    rec.status = "failed"
                    db.add(rec)
                    db.flush()
                except Exception:
                    db.rollback()

                parsed_responses.append({
                    "resume_id": resume_id,
                    "file_name": file.filename,
                    "candidate_name": None,
                    "total_experience": 0.0,
                    "skills": [],
                    "location_raw": None,
                    "city": None,
                    "state": None,
                    "country": None,
                    "location_normalized": None,
                    "status": "failed",
                    "error": str(e)
                })
                # continue with next resume without aborting the whole batch
                continue

        # Commit once after processing all files
        try:
            db.commit()
        except Exception as e:
            db.rollback()
            # if DB commit fails, return error (but include parsed_responses for debugging)
            return {
                "status": "False",
                "error": f"DB commit failed: {str(e)}",
                "batch_id": batch_id,
                "batch_name": batch_name,
                "count": len(parsed_responses),
                "resumes": parsed_responses
            }

        # Final response (successful)
        return {
            "status": "True",
            "batch_id": batch_id,
            "batch_name": batch_name,
            "count": len(parsed_responses),
            "resumes": parsed_responses
        }

    except Exception as e:
        # Top-level error
        return {"status": "False", "error": str(e)}


@app.get("/api/v1/jds/{jd_id}/rankings", )
def get_global_rankings(
    jd_id: str,
    batch_id: Optional[str] = Query(None, description="Filter by specific batch"),
    limit: Optional[int] = Query(None, description="Limit number of results"),
    db: Session = Depends(get_db)
):
    """
    Get global rankings across ALL batches for a JD.
    Rankings are updated dynamically based on overall scores across all batches.
    
    Query Parameters:
    - batch_id: Optional filter to show only candidates from a specific batch
    - limit: Optional limit on number of results (e.g., top 10)
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")
        
        # Build base query
        query = db.query(
            models.ResumeScores,
            models.ResumeParsedData,
            models.ResumeBatches
        ).join(
            models.ResumeParsedData,
            models.ResumeScores.resume_id == models.ResumeParsedData.resume_id
        ).join(
            models.ResumeBatches,
            models.ResumeScores.batch_id == models.ResumeBatches.batch_id
        ).filter(
            models.ResumeScores.jd_id == jd_id
        )
        
        # Apply batch filter if provided
        if batch_id:
            query = query.filter(models.ResumeScores.batch_id == batch_id)
        
        # Order by overall score (descending) and get results
        results = query.order_by(
            models.ResumeScores.overall_score.desc()
        ).all()
        
        if limit:
            results = results[:limit]
        
        # Build response with rankings
        ranked_candidates = []
        for rank, (score, parsed, batch) in enumerate(results, 1):
            # Count matched skills
            mandatory_skills = jd.must_have_skills or []
            candidate_skills = parsed.skills_extracted or []
            
            # Simple skill matching (case-insensitive)
            skills_matched = sum(
                1 for req_skill in mandatory_skills
                if any(req_skill.lower() in cand_skill.lower() for cand_skill in candidate_skills)
            )
            
            candidate_data = {
                "resume_id": score.resume_id,
                "candidate_name": parsed.candidate_name,
                "rank": rank,
                "overall_score": round(score.overall_score, 2),
                "batch_id": score.batch_id,
                "batch_name": batch.batch_name,
                "total_experience": parsed.total_experience,
                "must_have_score": round(score.must_have_score, 2),
                "nice_to_have_score": round(score.nice_to_have_score, 2),
                "experience_score": round(score.experience_score, 2),
                "skills_matched": skills_matched,
                "skills_total": len(mandatory_skills),
                "location": parsed.location_normalized,
                "scored_at": score.scored_at,
                "reasoning": score.reasoning
            }
            ranked_candidates.append(candidate_data)
        
        # Get batch-wise statistics
        batch_stats = {}
        if not batch_id:
            batches = db.query(models.ResumeBatches).filter_by(jd_id=jd_id).all()
            for batch in batches:
                batch_count = sum(1 for c in ranked_candidates if c["batch_id"] == batch.batch_id)
                batch_stats[batch.batch_id] = {
                    "batch_name": batch.batch_name,
                    "candidates_count": batch_count,
                    "created_at": batch.created_at
                }
        
        return {
            "status": "True",
            "jd_id": jd_id,
            "jd_title": jd.title,
            "jd_role": jd.role,
            "total_candidates": len(ranked_candidates),
            "filter_applied": {
                "batch_id": batch_id,
                "limit": limit
            },
            "batch_statistics": batch_stats if batch_stats else None,
            "ranked_candidates": ranked_candidates
        }
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch rankings: {str(e)}")

@app.get("/api/v1/jds/{jd_id}/unpublished-rankings")
def get_unpublished_rankings(
    jd_id: str,
    db: Session = Depends(get_db)
):
    """
    Get all UNPUBLISHED (is_publish=False) candidates for a specific JD.
    Results are grouped by batch and ordered by most recent batch first.
    
    Parameters:
    - jd_id: Job Description ID (required)
    
    Returns: Unpublished candidates grouped by batch in descending order of batch creation time
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job Description not found")
        
        # Get all batches for this JD ordered by most recent first
        batches = db.query(models.ResumeBatches).filter_by(
            jd_id=jd_id
        ).order_by(models.ResumeBatches.created_at.desc()).all()
        
        if not batches:
            return {
                "status": "False",
                "message": "No batches found for this JD",
                "jd_id": jd_id
            }
        
        # Deserialize JD data
        jd_data = {
            "title": jd.title,
            "role": jd.title,
            "experience_required": f"{jd.min_experience or 0}-{jd.max_experience or 20} years",
            "location": jd.location,
            "domain": jd.domain,
            "must_have_skills": deserialize_json(jd.must_have_skills) or [],
            "nice_to_have_skills": deserialize_json(jd.nice_to_have_skills) or [],
            "recruiter_notes": jd.recruiter_notes or ""
        }
        
        # Process each batch
        batch_rankings = []
        total_unpublished = 0
        
        for batch in batches:
            # Get unpublished scores for this batch
            scores = db.query(models.ResumeScores).filter_by(
                jd_id=jd_id,
                batch_id=batch.batch_id,
                is_publish=0  # Only unpublished
            ).order_by(models.ResumeScores.overall_score.desc()).all()
            
            # Skip batch if no unpublished candidates
            if not scores:
                continue
            
            # Build ranked candidates for this batch
            ranked_candidates = []
            
            for rank, score in enumerate(scores, 1):
                # Fetch parsed resume data
                parsed_data = db.query(models.ResumeParsedData).filter_by(
                    resume_id=score.resume_id
                ).first()
                
                if not parsed_data:
                    continue
                
                # Deserialize skills
                skills_extracted = deserialize_json(parsed_data.skills_extracted) or []
                
                # Calculate skill matching details
                mandatory_skills = jd_data["must_have_skills"]
                matched_mandatory = []
                missing_mandatory = []
                
                for req_skill in mandatory_skills:
                    is_matched = any(
                        req_skill.lower() in cand_skill.lower() 
                        for cand_skill in skills_extracted
                    )
                    if is_matched:
                        matched_mandatory.append(req_skill)
                    else:
                        missing_mandatory.append(req_skill)
                
                # Calculate match percentage
                mandatory_match_pct = (
                    (len(matched_mandatory) / len(mandatory_skills) * 100) 
                    if mandatory_skills else 0
                )
                
                additional_skills = jd_data["nice_to_have_skills"]
                matched_additional = []
                
                for add_skill in additional_skills:
                    is_matched = any(
                        add_skill.lower() in cand_skill.lower() 
                        for cand_skill in skills_extracted
                    )
                    if is_matched:
                        matched_additional.append(add_skill)
                
                additional_match_pct = (
                    (len(matched_additional) / len(additional_skills) * 100) 
                    if additional_skills else 0
                )
                
                # Build candidate output
                candidate_output = {
                    "rank": rank,
                    "resume_id": score.resume_id,
                    "candidate_name": parsed_data.candidate_name,
                    "overall_score": f"{round(score.overall_score, 1)}/100",
                    "must_have_fit": {
                        "score": f"{round(score.must_have_score, 1)}/100",
                        "match_percentage": f"{round(mandatory_match_pct, 1)}%",
                        "matched_skills": matched_mandatory,
                        "missing_skills": missing_mandatory,
                        "total_required": len(mandatory_skills)
                    },
                    "nice_to_have_fit": {
                        "score": f"{round(score.nice_to_have_score, 1)}/100",
                        "match_percentage": f"{round(additional_match_pct, 1)}%",
                        "matched_skills": matched_additional,
                        "total_desired": len(additional_skills)
                    },
                    "experience_and_seniority": {
                        "score": f"{round(score.experience_score, 1)}/100",
                        "total_years": parsed_data.total_experience,
                        "seniority_level": determine_seniority(parsed_data.total_experience)
                    },
                    "location": {
                        "city": parsed_data.city,
                        "state": parsed_data.state,
                        "country": parsed_data.country,
                        "normalized": parsed_data.location_normalized
                    },
                    "key_notes": score.reasoning or "No additional notes",
                    "scored_at": score.scored_at.isoformat() if score.scored_at else None
                }
                
                ranked_candidates.append(candidate_output)
            
            # Calculate batch statistics
            if ranked_candidates:
                avg_score = sum(
                    float(c["overall_score"].split("/")[0]) 
                    for c in ranked_candidates
                ) / len(ranked_candidates)
                
                top_candidate = ranked_candidates[0]
                
                batch_info = {
                    "batch_id": batch.batch_id,
                    "batch_name": batch.batch_name,
                    "batch_created_at": batch.created_at.isoformat() if batch.created_at else None,
                    "total_unpublished_candidates": len(ranked_candidates),
                    "statistics": {
                        "average_score": round(avg_score, 2),
                        "top_candidate_name": top_candidate["candidate_name"],
                        "top_candidate_score": top_candidate["overall_score"]
                    },
                    "ranked_candidates": ranked_candidates
                }
                
                batch_rankings.append(batch_info)
                total_unpublished += len(ranked_candidates)
        
        if not batch_rankings:
            return {
                "status": "True",
                "message": "All candidates are already published",
                "jd_id": jd_id,
                "jd_details": jd_data,
                "total_unpublished_candidates": 0,
                "batches": []
            }
        
        return {
            "status": "True",
            "jd_id": jd_id,
            "jd_details": jd_data,
            "total_unpublished_candidates": total_unpublished,
            "total_batches_with_unpublished": len(batch_rankings),
            "batches": batch_rankings,
            "note": "Batches are ordered by most recent first (latest batch appears first)"
        }
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500, 
            detail=f"Failed to fetch unpublished rankings: {str(e)}"
        )

def determine_seniority(years: float) -> str:
    """Helper function to determine seniority level based on experience"""
    if years < 2:
        return "Junior"
    elif years < 5:
        return "Mid-level"
    elif years < 8:
        return "Senior"
    else:
        return "Lead/Principal"


@app.post("/api/v1/jds/rank-candidates", )
def rank_resumes(
    jd_id: str,
    criteria: RankingCriteria = Body(default=RankingCriteria()),
    batch_id: Optional[str] = Query(None),
    db: Session = Depends(get_db)):
    try:
        """
        Intelligently rank candidates based on JD requirements + user-defined criteria.
        Uses human-like skill matching (e.g., SQL matches MySQL, PostgreSQL).
        
        Request Body (Optional - will be merged with JD data):
        {
            "mandatory_skills": ["Python", "SQL", "React"],
            "additional_skills": ["Docker", "AWS"],
            "recruiter_notes": "Looking for someone with strong backend experience"
        }
        
        If not provided, will use skills from JD (must_have_skills, nice_to_have_skills, recruiter_notes)
        """
        jd: models.JobDescriptions = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(404, "JD not found")
        
    # --------------------------
    # Dynamic Weight Allocation
    # --------------------------
        weights = criteria.weights or {}

        mandatory_pct = weights.get("mandatory_percentage", 70)
        additional_pct = weights.get("additional_percentage", 20)
        experience_pct = weights.get("experience_percentage", 10)

    # Validation
        if (mandatory_pct + additional_pct + experience_pct) != 100:
            raise HTTPException(
                status_code=400,
                detail="Weight distribution invalid. Percentages must total 100."
        )

        if any(p < 0 or p > 100 for p in [mandatory_pct, additional_pct, experience_pct]):
            raise HTTPException(
                status_code=400,
                detail="Each weight must be between 0 and 100."
        )

        # Get batch
        if not batch_id:
            latest_batch = db.query(models.ResumeBatches).filter_by(jd_id=jd_id).order_by(
                models.ResumeBatches.created_at.desc()
            ).first()
            if not latest_batch:
                raise HTTPException(404, "No batches found")
            batch_id = latest_batch.batch_id

        resumes = db.query(models.Resumes).filter_by(jd_id=jd_id, batch_id=batch_id).all()
        if not resumes:
            raise HTTPException(404, f"No resumes in batch {batch_id}")

        # Prepare JD data
        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "location": jd.location,
            "jd_text": jd.jd_text,
            "min_experience": jd.min_experience,
            "max_experience": jd.max_experience,
            "must_have_skills": jd.must_have_skills or [],
            "nice_to_have_skills": jd.nice_to_have_skills or [],
            "domain": jd.domain,
            "recruiter_notes": jd.recruiter_notes or ""
        }

        ranked_candidates = []

        for res in resumes:
            parsed_data = db.query(models.ResumeParsedData).filter_by(resume_id=res.resume_id).first()
            
            if not parsed_data:
                continue

            # Prepare resume data for validation
            resume_data = {
                "candidate_name": parsed_data.candidate_name,
                "current_role": parsed_data.experience_section[0].get("job_title") if parsed_data.experience_section else "Unknown",
                "total_experience": parsed_data.total_experience,
                "skills_extracted": parsed_data.skills_extracted or [],
                "experience_section": parsed_data.experience_section or [],
                "projects": [],
                "education_section": parsed_data.education_section or [],
                "domain_keywords": parsed_data.domain_keywords or [],
                "city": parsed_data.city,
                "state": parsed_data.state,
                "country": parsed_data.country,
                "location_normalized": parsed_data.location_normalized,
            }

            # AI Validation combining JD data + user-defined criteria
            validation_result = intelligent_resume_validation(
                jd_data=jd_data,
                user_mandatory_skills=criteria.mandatory_skills,
                user_additional_skills=criteria.additional_skills,
                user_recruiter_notes=criteria.recruiter_notes,
                resume_data=resume_data
            )
        # overall_score = validation_result.get("overall_score", 0)
            mh_score = validation_result.get("mandatory_skills_analysis", {}).get("score", 0)
            nh_score = validation_result.get("additional_skills_analysis", {}).get("score", 0)
            exp_score = validation_result.get("experience_and_seniority", {}).get("score", 0)

            overall_score = round(
            (mh_score * (mandatory_pct / 100)) +
            (nh_score * (additional_pct / 100)) +
            (exp_score * (experience_pct / 100)),
            1 )

            mandatory_analysis = validation_result.get("mandatory_skills_analysis", {})
            additional_analysis = validation_result.get("additional_skills_analysis", {})
            experience_analysis = validation_result.get("experience_and_seniority", {})
            key_notes = validation_result.get("key_notes", "")

            # Save score
            score_entry = models.ResumeScores(
                score_id=generate_id("sc"),
                resume_id=res.resume_id,
                jd_id=jd.jd_id,
                batch_id=batch_id,
                must_have_score=mandatory_analysis.get("score", 0),
                nice_to_have_score=additional_analysis.get("score", 0),
                experience_score=experience_analysis.get("score", 0),
                overall_score=overall_score,
                is_matched=1,
                reasoning=key_notes,
                scored_at=datetime.now(IST)
            )
            db.add(score_entry)

            # Build candidate output
            candidate_output = {
                "rank": 0,  # Will be assigned after sorting
                "resume_id": res.resume_id,  # Needed for auto-outreach
                "candidate_name": parsed_data.candidate_name,
                "overall_score": f"{round(overall_score, 1)}/100",
                "must_have_fit": {
                    "score": f"{round(mandatory_analysis.get('score', 0), 1)}/100",
                    "match_percentage": f"{mandatory_analysis.get('match_percentage', 0)}%",
                    "matched_skills": mandatory_analysis.get("matched_skills", []),
                    "missing_skills": mandatory_analysis.get("missing_skills", []),
                    "details": mandatory_analysis.get("reasoning", "")
                },
                "nice_to_have_fit": {
                    "score": f"{round(additional_analysis.get('score', 0), 1)}/100",
                    "match_percentage": f"{additional_analysis.get('match_percentage', 0)}%",
                    "matched_skills": additional_analysis.get("matched_skills", []),
                    "details": additional_analysis.get("reasoning", "")
                },
                "experience_and_seniority": {
                    "score": f"{round(experience_analysis.get('score', 0), 1)}/100",
                    "total_years": experience_analysis.get("total_years", parsed_data.total_experience),
                    "seniority_level": experience_analysis.get("seniority_level", "Unknown"),
                    "is_appropriate": experience_analysis.get("is_appropriate", True),
                    "details": experience_analysis.get("reasoning", "")
                },
                "key_notes": key_notes
            }

            ranked_candidates.append(candidate_output)

        db.commit()

        # Sort by overall score (descending)
        ranked_candidates = sorted(
            ranked_candidates, 
            key=lambda x: float(x["overall_score"].split("/")[0]), 
            reverse=True
        )

        # Assign ranks
        for idx, candidate in enumerate(ranked_candidates, 1):
            candidate["rank"] = idx

        # Prepare combined skills info for response
        jd_mandatory = jd_data.get('must_have_skills', [])
        jd_additional = jd_data.get('nice_to_have_skills', [])
        user_mandatory = criteria.mandatory_skills
        user_additional = criteria.additional_skills
        
        all_mandatory = list(set(jd_mandatory + user_mandatory))
        all_additional = list(set(jd_additional + user_additional))



        # ═══════════════════════════════════════════
        # AUTO-OUTREACH: Trigger if enabled on this JD
        # ═══════════════════════════════════════════
        auto_outreach_result = None
        if jd.outreach_enabled == 1 and jd.outreach_cutoff_score:
            try:
                print(f"\n🚀 [Auto-Outreach] Triggered for JD '{jd.title}' with cutoff {jd.outreach_cutoff_score}")

                # Find candidates above cutoff
                above_cutoff = [
                    c for c in ranked_candidates
                    if float(c["overall_score"].split("/")[0]) >= jd.outreach_cutoff_score
                ]

                created_count = 0
                for candidate in above_cutoff:
                    parsed = db.query(models.ResumeParsedData).filter_by(
                        resume_id=candidate["resume_id"]
                    ).first()
                    if not parsed:
                        continue

                    # Skip if already contacted
                    existing = db.query(models.CandidateOutreach).filter_by(
                        resume_id=candidate["resume_id"]
                    ).first()
                    if existing:
                        continue

                    outreach = models.CandidateOutreach(
                        outreach_id=generate_id("out"),
                        resume_id=candidate["resume_id"],
                        jd_id=jd_id,
                        batch_id=batch_id,
                        candidate_name=parsed.candidate_name,
                        candidate_email=parsed.email,
                        candidate_phone=parsed.phone,
                        status="SHORTLISTED",
                        escalation_level=1,
                        created_at=datetime.now(IST),
                        updated_at=datetime.now(IST)
                    )
                    db.add(outreach)
                    created_count += 1

                db.commit()

                # Auto-send emails if outreach records were created
                emails_sent = 0
                if created_count > 0:
                    from mail_service import send_bulk_outreach_emails
                    outreach_records = db.query(models.CandidateOutreach).filter(
                        models.CandidateOutreach.jd_id == jd_id,
                        models.CandidateOutreach.batch_id == batch_id,
                        models.CandidateOutreach.status == "SHORTLISTED"
                    ).all()

                    jd_data_for_email = {
                        "title": jd.title,
                        "role": jd.role,
                        "location": jd.location,
                        "domain": jd.domain,
                        "min_experience": jd.min_experience,
                        "max_experience": jd.max_experience,
                        "must_have_skills": jd.must_have_skills or [],
                        "custom_subject": jd.outreach_email_subject,
                        "custom_body": jd.outreach_email_body,
                    }

                    email_result = send_bulk_outreach_emails(
                        db_session=db,
                        outreach_records=outreach_records,
                        jd_data=jd_data_for_email,
                        outreach_model=models.CandidateOutreach
                    )
                    emails_sent = email_result.get("sent", 0)

                auto_outreach_result = {
                    "triggered": True,
                    "candidates_above_cutoff": len(above_cutoff),
                    "outreach_records_created": created_count,
                    "emails_sent": emails_sent
                }
                print(f"✅ [Auto-Outreach] Created {created_count} records, sent {emails_sent} emails")

            except Exception as outreach_err:
                print(f"❌ [Auto-Outreach] Failed: {outreach_err}")
                auto_outreach_result = {
                    "triggered": True,
                    "error": str(outreach_err)
                }

        # Add auto_outreach_result to return if it was triggered
        response = {
            "status": "True",
            "jd_id": jd_id,
            "batch_id": batch_id,
            "jd_details": {
                "title": jd.title,
                "role": jd.role,
                "experience_required": f"{jd.min_experience or 0}-{jd.max_experience or 20} years",
                "location": jd.location,
                "domain": jd.domain
            },
            "ranking_criteria": {
                "from_jd": {
                    "must_have_skills": jd_mandatory,
                    "nice_to_have_skills": jd_additional,
                    "recruiter_notes": jd_data.get('recruiter_notes', '')
                },
                "from_user_input": {
                    "mandatory_skills": user_mandatory,
                    "additional_skills": user_additional,
                    "recruiter_notes": criteria.recruiter_notes
                },
                "combined_criteria": {
                    "all_mandatory_skills": all_mandatory,
                    "all_additional_skills": all_additional
                }
            },
            "total_candidates": len(ranked_candidates),
            "ranked_candidates": ranked_candidates,
            "scoring_methodology": {
                "default_formula": "overall_score = (mandatory * W1) + (additional * W2) + (experience * W3)",
                "dynamic_weights_used": {
                    "mandatory_percentage": mandatory_pct,
                    "additional_percentage": additional_pct,
                    "experience_percentage": experience_pct
                },
                "range": "0-100"
            }
        }

        if auto_outreach_result:
            response["auto_outreach"] = auto_outreach_result

        return response

    except Exception as e:
        return {"status":"False","error":str(e)}

class PublishItem(BaseModel):
    jd_id: str
    batch_id: str
    resume_id: Optional[str] = None   # Optional — if None, publish entire batch


class BulkPublishRequest(BaseModel):
    items: List[PublishItem]

@app.post("/api/v1/publish")
def publish_rankings(
    request: BulkPublishRequest,
    db: Session = Depends(get_db),
):
    results = []

    try:
        for item in request.items:
            jd_id = item.jd_id
            batch_id = item.batch_id
            resume_id = item.resume_id

            # -------- Validate JD --------
            jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
            if not jd:
                results.append({
                    "jd_id": jd_id,
                    "batch_id": batch_id,
                    "resume_id": resume_id,
                    "status": False,
                    "message": "JD not found"
                })
                continue

            # -------- Validate Batch --------
            batch = db.query(models.ResumeBatches).filter_by(
                batch_id=batch_id,
                jd_id=jd_id
            ).first()

            if not batch:
                results.append({
                    "jd_id": jd_id,
                    "batch_id": batch_id,
                    "resume_id": resume_id,
                    "status": False,
                    "message": "Batch not found"
                })
                continue

            # -----------------------------------------------------------------
            #     CASE 1: Publish single resume
            # -----------------------------------------------------------------
            if resume_id:

                score = db.query(models.ResumeScores).filter_by(
                    jd_id=jd_id,
                    batch_id=batch_id,
                    resume_id=resume_id
                ).first()

                if not score:
                    results.append({
                        "jd_id": jd_id,
                        "batch_id": batch_id,
                        "resume_id": resume_id,
                        "status": False,
                        "message": "Resume not found in score table"
                    })
                    continue

                score.is_publish = 1
                results.append({
                    "jd_id": jd_id,
                    "batch_id": batch_id,
                    "resume_id": resume_id,
                    "status": True,
                    "message": "Resume published successfully"
                })
                continue

            # -----------------------------------------------------------------
            #     CASE 2: Publish entire batch
            # -----------------------------------------------------------------
            scores = db.query(models.ResumeScores).filter_by(
                jd_id=jd_id,
                batch_id=batch_id
            ).all()

            if not scores:
                results.append({
                    "jd_id": jd_id,
                    "batch_id": batch_id,
                    "resume_id": None,
                    "status": False,
                    "message": "No scores found for batch"
                })
                continue

            for s in scores:
                s.is_publish = 1

            results.append({
                "jd_id": jd_id,
                "batch_id": batch_id,
                "resume_id": None,
                "status": True,
                "message": "Batch published successfully",
                "count": len(scores)
            })

        # Commit after processing all items
        db.commit()

        return {
            "status": "True",
            "published_on": datetime.now(timezone.utc),
            "results": results
        }

    except Exception as e:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail=f"Bulk publish failed: {str(e)}"
        )



from fastapi.responses import StreamingResponse
from io import BytesIO

@app.get("/api/v1/resumes/{resume_id}/download", )
def download_resume(
    resume_id: str,
    db: Session = Depends(get_db)
):
    """
    Download resume file from database (LONGBLOB).
    Returns the original file with proper content type and filename.
    
    Usage:
    - GET /api/v1/resumes/rs_abc123/download
    - Browser will download the file automatically
    - Preserves original filename and file type (PDF/DOCX)
    """
    try:
        # Fetch resume from database
        resume = db.query(models.Resumes).filter_by(resume_id=resume_id).first()
        
        if not resume:
            raise HTTPException(status_code=404, detail="Resume not found")
        
        if not resume.file_data:
            raise HTTPException(status_code=404, detail="Resume file data not available")
        
        # Determine content type based on file type
        content_type_mapping = {
            "application/pdf": "application/pdf",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "application/msword": "application/msword",
        }
        
        content_type = content_type_mapping.get(
            resume.file_type,
            "application/octet-stream"  # Default for unknown types
        )
        
        # Create BytesIO object from LONGBLOB data
        file_stream = BytesIO(resume.file_data)
        
        # Return as streaming response with proper headers
        return StreamingResponse(
            file_stream,
            media_type=content_type,
            headers={
                "Content-Disposition": f'attachment; filename="{resume.file_name}"',
                "Content-Length": str(len(resume.file_data))
            }
        )
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Failed to download resume: {str(e)}"
        )

@app.delete("/api/v1/jds/{jd_id}")
def delete_job_description_and_related_data(jd_id: str, db: Session = Depends(get_db)):
    """
    Deletes a Job Description and ALL related data from all tables.
    
    Tables affected:
    - SelectedResumes
    - ResumeScores
    - ResumeParsedData
    - Resumes
    - ResumeBatches
    - JobDescriptions
    """

    try:
        # Check if JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job Description not found")

        # ============ DELETE DEPENDENT RECORDS IN ORDER ============= #

        # 1️⃣ Delete selected resumes
        deleted_selected = db.query(models.SelectedResumes).filter_by(jd_id=jd_id).delete()

        # 2️⃣ Delete resume scores
        deleted_scores = db.query(models.ResumeScores).filter_by(jd_id=jd_id).delete()

        # 3️⃣ Find all resumes for this JD
        resumes = db.query(models.Resumes).filter_by(jd_id=jd_id).all()
        resume_ids = [r.resume_id for r in resumes]

        # 4️⃣ Delete parsed resumes using resume IDs
        if resume_ids:
            deleted_parsed = (
                db.query(models.ResumeParsedData)
                .filter(models.ResumeParsedData.resume_id.in_(resume_ids))
                .delete(synchronize_session=False)
            )
        else:
            deleted_parsed = 0

        # 5️⃣ Delete resumes
        deleted_resumes = (
            db.query(models.Resumes)
            .filter_by(jd_id=jd_id)
            .delete()
        )

        # 6️⃣ Delete batches
        deleted_batches = (
            db.query(models.ResumeBatches)
            .filter_by(jd_id=jd_id)
            .delete()
        )

        # 7️⃣ Finally delete the JD itself
        db.delete(jd)

        # Commit all delete operations
        db.commit()

        return {
            "status": True,
            "message": "Job Description and all related data deleted successfully.",
            "jd_id": jd_id,
            "deleted_summary": {
                "selected_resumes_deleted": deleted_selected,
                "resume_scores_deleted": deleted_scores,
                "resume_parsed_data_deleted": deleted_parsed,
                "resumes_deleted": deleted_resumes,
                "batches_deleted": deleted_batches,
                "job_description_deleted": 1
            }
        }

    except Exception as e:
        db.rollback()
        raise HTTPException(status_code=500, detail=f"Error deleting data: {str(e)}")
    
from fastapi.responses import StreamingResponse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from io import BytesIO

@app.get("/api/v1/jds/{jd_id}/batches/{batch_id}/rankings/export")
def export_rankings_to_excel(
    jd_id: str,
    batch_id: str,
    db: Session = Depends(get_db)
):
    """
    Export ranked candidates to Excel file.
    Generates a detailed Excel report with all ranking information.
    
    Parameters:
    - jd_id: Job Description ID
    - batch_id: Batch ID
    
    Returns: Excel file download
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job Description not found")
        
        # Verify batch exists
        batch = db.query(models.ResumeBatches).filter_by(
            batch_id=batch_id,
            jd_id=jd_id
        ).first()
        if not batch:
            raise HTTPException(
                status_code=404, 
                detail=f"Batch {batch_id} not found for JD {jd_id}"
            )
        
        # Fetch all scores for this JD and batch
        scores = db.query(models.ResumeScores).filter_by(
            jd_id=jd_id,
            batch_id=batch_id
        ).order_by(models.ResumeScores.overall_score.desc()).all()
        
        if not scores:
            raise HTTPException(
                status_code=404,
                detail="No rankings found. Please run the ranking API first."
            )
        
        # Check if published
        is_published = all(score.is_publish == 1 for score in scores)
        
        # Deserialize JD data
        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "experience_required": f"{jd.min_experience or 0}-{jd.max_experience or 20} years",
            "location": jd.location,
            "domain": jd.domain,
            "must_have_skills": deserialize_json(jd.must_have_skills) or [],
            "nice_to_have_skills": deserialize_json(jd.nice_to_have_skills) or [],
            "recruiter_notes": jd.recruiter_notes or ""
        }
        
        # Create Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Ranked Candidates"
        
        # Define styles
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        subheader_fill = PatternFill(start_color="B4C7E7", end_color="B4C7E7", fill_type="solid")
        subheader_font = Font(bold=True, size=10)
        center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Add Job Description Details Section
        ws.merge_cells('A1:L1')
        ws['A1'] = "CANDIDATE RANKING REPORT"
        ws['A1'].font = Font(bold=True, size=14, color="FFFFFF")
        ws['A1'].fill = PatternFill(start_color="203864", end_color="203864", fill_type="solid")
        ws['A1'].alignment = center_alignment
        
        # JD Information
        current_row = 3
        info_data = [
            ("Job Title:", jd_data["title"]),
            ("Role:", jd_data["role"]),
            ("Experience Required:", jd_data["experience_required"]),
            ("Location:", jd_data["location"]),
            ("Domain:", jd_data["domain"]),
            ("Batch Name:", batch.batch_name),
            ("Batch ID:", batch_id),
            ("Published Status:", "Published" if is_published else "Not Published"),
            ("Total Candidates:", str(len(scores)))
        ]
        
        for label, value in info_data:
            ws[f'A{current_row}'] = label
            ws[f'A{current_row}'].font = Font(bold=True)
            ws[f'B{current_row}'] = value or "N/A"
            ws.merge_cells(f'B{current_row}:D{current_row}')
            current_row += 1
        
        current_row += 1
        
        # Must-Have Skills
        ws[f'A{current_row}'] = "Must-Have Skills:"
        ws[f'A{current_row}'].font = Font(bold=True)
        ws[f'B{current_row}'] = ", ".join(jd_data["must_have_skills"]) if jd_data["must_have_skills"] else "N/A"
        ws.merge_cells(f'B{current_row}:L{current_row}')
        ws[f'B{current_row}'].alignment = left_alignment
        current_row += 1
        
        # Nice-to-Have Skills
        ws[f'A{current_row}'] = "Nice-to-Have Skills:"
        ws[f'A{current_row}'].font = Font(bold=True)
        ws[f'B{current_row}'] = ", ".join(jd_data["nice_to_have_skills"]) if jd_data["nice_to_have_skills"] else "N/A"
        ws.merge_cells(f'B{current_row}:L{current_row}')
        ws[f'B{current_row}'].alignment = left_alignment
        current_row += 2
        
        # Column Headers
        headers = [
            "Rank",
            "Candidate Name",
            "Resume ID",
            "Overall Score",
            "Must-Have Score",
            "Must-Have Match %",
            "Matched Skills",
            "Missing Skills",
            "Nice-to-Have Score",
            "Nice-to-Have Match %",
            "Experience Score",
            "Total Experience",
            "Seniority Level",
            "Location",
            "Key Notes",
            "Published"
        ]
        
        header_row = current_row
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=header_row, column=col_num)
            cell.value = header
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_alignment
            cell.border = thin_border
        
        current_row += 1
        
        # Data Rows
        for rank, score in enumerate(scores, 1):
            # Fetch parsed resume data
            parsed_data = db.query(models.ResumeParsedData).filter_by(
                resume_id=score.resume_id
            ).first()
            
            if not parsed_data:
                continue
            
            # Deserialize skills
            skills_extracted = deserialize_json(parsed_data.skills_extracted) or []
            
            # Calculate skill matching details
            mandatory_skills = jd_data["must_have_skills"]
            matched_mandatory = []
            missing_mandatory = []
            
            for req_skill in mandatory_skills:
                is_matched = any(
                    req_skill.lower() in cand_skill.lower() 
                    for cand_skill in skills_extracted
                )
                if is_matched:
                    matched_mandatory.append(req_skill)
                else:
                    missing_mandatory.append(req_skill)
            
            # Calculate match percentage
            mandatory_match_pct = (
                (len(matched_mandatory) / len(mandatory_skills) * 100) 
                if mandatory_skills else 0
            )
            
            additional_skills = jd_data["nice_to_have_skills"]
            matched_additional = []
            
            for add_skill in additional_skills:
                is_matched = any(
                    add_skill.lower() in cand_skill.lower() 
                    for cand_skill in skills_extracted
                )
                if is_matched:
                    matched_additional.append(add_skill)
            
            additional_match_pct = (
                (len(matched_additional) / len(additional_skills) * 100) 
                if additional_skills else 0
            )
            
            # Determine seniority
            seniority = determine_seniority(parsed_data.total_experience)
            
            # Location string
            location_str = f"{parsed_data.city or ''}, {parsed_data.state or ''}, {parsed_data.country or ''}".strip(', ')
            if not location_str:
                location_str = parsed_data.location_normalized or "N/A"
            
            # Write data to row
            row_data = [
                rank,
                parsed_data.candidate_name or "N/A",
                score.resume_id,
                round(score.overall_score, 1),
                round(score.must_have_score, 1),
                round(mandatory_match_pct, 1),
                ", ".join(matched_mandatory) if matched_mandatory else "None",
                ", ".join(missing_mandatory) if missing_mandatory else "None",
                round(score.nice_to_have_score, 1),
                round(additional_match_pct, 1),
                round(score.experience_score, 1),
                parsed_data.total_experience or 0,
                seniority,
                location_str,
                score.reasoning or "No notes",
                "Yes" if score.is_publish == 1 else "No"
            ]
            
            for col_num, value in enumerate(row_data, 1):
                cell = ws.cell(row=current_row, column=col_num)
                cell.value = value
                cell.border = thin_border
                
                # Center align numeric columns
                if col_num in [1, 4, 5, 6, 9, 10, 11, 12, 16]:
                    cell.alignment = center_alignment
                else:
                    cell.alignment = left_alignment
                
                # Color code scores
                if col_num == 4:  # Overall Score
                    if value >= 80:
                        cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    elif value >= 60:
                        cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                    else:
                        cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            
            current_row += 1
        
        # Adjust column widths
        column_widths = [6, 25, 20, 12, 14, 15, 30, 30, 16, 17, 14, 14, 15, 25, 40, 10]
        from openpyxl.utils import get_column_letter

        for col_num, width in enumerate(column_widths, 1):
            col_letter = get_column_letter(col_num)
            ws.column_dimensions[col_letter].width = width

        # Set row heights
        ws.row_dimensions[1].height = 25
        for row in range(header_row, current_row):
            ws.row_dimensions[row].height = 30
        
        # Save to BytesIO
        excel_file = BytesIO()
        wb.save(excel_file)
        excel_file.seek(0)
        
        # Generate filename
        filename = f"Rankings_{jd.role.replace(' ', '_')}_{batch.batch_name.replace(' ', '_')}_{batch_id}.xlsx"
        
        # Return as streaming response
        return StreamingResponse(
            excel_file,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename={filename}"
            }
        )
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500, 
            detail=f"Failed to export rankings: {str(e)}"
        )

from fastapi.responses import StreamingResponse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from io import BytesIO

@app.get("/api/v1/jds/{jd_id}/unpublished-rankings/export")
def export_unpublished_rankings_to_excel(
    jd_id: str,
    db: Session = Depends(get_db)
):
    """
    Export UNPUBLISHED ranked candidates to Excel file for a specific JD.
    Shows all unpublished candidates grouped by batch (most recent first).
    
    Parameters:
    - jd_id: Job Description ID (required)
    
    Returns: Excel file download with all unpublished candidates grouped by batch
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job Description not found")
        
        # Get all batches for this JD ordered by most recent first
        batches = db.query(models.ResumeBatches).filter_by(
            jd_id=jd_id
        ).order_by(models.ResumeBatches.created_at.desc()).all()
        
        if not batches:
            raise HTTPException(
                status_code=404,
                detail="No batches found for this JD"
            )
        
        # Deserialize JD data
        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "experience_required": f"{jd.min_experience or 0}-{jd.max_experience or 20} years",
            "location": jd.location,
            "domain": jd.domain,
            "must_have_skills": deserialize_json(jd.must_have_skills) or [],
            "nice_to_have_skills": deserialize_json(jd.nice_to_have_skills) or [],
            "recruiter_notes": jd.recruiter_notes or ""
        }
        
        # Collect all unpublished scores grouped by batch
        batch_data = []
        total_unpublished = 0
        
        for batch in batches:
            scores = db.query(models.ResumeScores).filter_by(
                jd_id=jd_id,
                batch_id=batch.batch_id,
                is_publish=0  # Only unpublished
            ).order_by(models.ResumeScores.overall_score.desc()).all()
            
            if scores:
                batch_data.append({
                    "batch": batch,
                    "scores": scores
                })
                total_unpublished += len(scores)
        
        if not batch_data:
            raise HTTPException(
                status_code=404,
                detail="No unpublished rankings found. All candidates are already published."
            )
        
        # Create Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Unpublished Rankings"
        
        # Define styles
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        batch_header_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
        batch_header_font = Font(bold=True, color="000000", size=12)
        center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Add Report Title
        ws.merge_cells('A1:P1')
        ws['A1'] = "UNPUBLISHED CANDIDATES REPORT"
        ws['A1'].font = Font(bold=True, size=14, color="FFFFFF")
        ws['A1'].fill = PatternFill(start_color="203864", end_color="203864", fill_type="solid")
        ws['A1'].alignment = center_alignment
        
        # JD Information
        current_row = 3
        info_data = [
            ("Job Title:", jd_data["title"]),
            ("Role:", jd_data["role"]),
            ("Experience Required:", jd_data["experience_required"]),
            ("Location:", jd_data["location"]),
            ("Domain:", jd_data["domain"]),
            ("Total Unpublished Candidates:", str(total_unpublished)),
            ("Total Batches:", str(len(batch_data))),
            ("Report Generated:", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        ]
        
        for label, value in info_data:
            ws[f'A{current_row}'] = label
            ws[f'A{current_row}'].font = Font(bold=True)
            ws[f'B{current_row}'] = value or "N/A"
            ws.merge_cells(f'B{current_row}:D{current_row}')
            current_row += 1
        
        current_row += 1
        
        # Must-Have Skills
        ws[f'A{current_row}'] = "Must-Have Skills:"
        ws[f'A{current_row}'].font = Font(bold=True)
        ws[f'B{current_row}'] = ", ".join(jd_data["must_have_skills"]) if jd_data["must_have_skills"] else "N/A"
        ws.merge_cells(f'B{current_row}:P{current_row}')
        ws[f'B{current_row}'].alignment = left_alignment
        current_row += 1
        
        # Nice-to-Have Skills
        ws[f'A{current_row}'] = "Nice-to-Have Skills:"
        ws[f'A{current_row}'].font = Font(bold=True)
        ws[f'B{current_row}'] = ", ".join(jd_data["nice_to_have_skills"]) if jd_data["nice_to_have_skills"] else "N/A"
        ws.merge_cells(f'B{current_row}:P{current_row}')
        ws[f'B{current_row}'].alignment = left_alignment
        current_row += 2
        
        # Column Headers Definition
        headers = [
            "Rank",
            "Candidate Name",
            "Resume ID",
            "Overall Score",
            "Must-Have Score",
            "Must-Have Match %",
            "Matched Skills",
            "Missing Skills",
            "Nice-to-Have Score",
            "Nice-to-Have Match %",
            "Experience Score",
            "Total Experience",
            "Seniority Level",
            "Location",
            "Key Notes",
            "Status"
        ]
        
        # Process each batch
        for batch_info in batch_data:
            batch = batch_info["batch"]
            scores = batch_info["scores"]
            
            # Batch Header
            ws.merge_cells(f'A{current_row}:P{current_row}')
            batch_cell = ws[f'A{current_row}']
            batch_cell.value = f"BATCH: {batch.batch_name} (ID: {batch.batch_id}) - {len(scores)} Candidates - Created: {batch.created_at.strftime('%Y-%m-%d %H:%M') if batch.created_at else 'N/A'}"
            batch_cell.font = batch_header_font
            batch_cell.fill = batch_header_fill
            batch_cell.alignment = center_alignment
            batch_cell.border = thin_border
            ws.row_dimensions[current_row].height = 25
            current_row += 1
            
            # Column Headers for this batch
            header_row = current_row
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=header_row, column=col_num)
                cell.value = header
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = center_alignment
                cell.border = thin_border
            
            current_row += 1
            
            # Data Rows for this batch
            for rank, score in enumerate(scores, 1):
                # Fetch parsed resume data
                parsed_data = db.query(models.ResumeParsedData).filter_by(
                    resume_id=score.resume_id
                ).first()
                
                if not parsed_data:
                    continue
                
                # Deserialize skills
                skills_extracted = deserialize_json(parsed_data.skills_extracted) or []
                
                # Calculate skill matching details
                mandatory_skills = jd_data["must_have_skills"]
                matched_mandatory = []
                missing_mandatory = []
                
                for req_skill in mandatory_skills:
                    is_matched = any(
                        req_skill.lower() in cand_skill.lower() 
                        for cand_skill in skills_extracted
                    )
                    if is_matched:
                        matched_mandatory.append(req_skill)
                    else:
                        missing_mandatory.append(req_skill)
                
                # Calculate match percentage
                mandatory_match_pct = (
                    (len(matched_mandatory) / len(mandatory_skills) * 100) 
                    if mandatory_skills else 0
                )
                
                additional_skills = jd_data["nice_to_have_skills"]
                matched_additional = []
                
                for add_skill in additional_skills:
                    is_matched = any(
                        add_skill.lower() in cand_skill.lower() 
                        for cand_skill in skills_extracted
                    )
                    if is_matched:
                        matched_additional.append(add_skill)
                
                additional_match_pct = (
                    (len(matched_additional) / len(additional_skills) * 100) 
                    if additional_skills else 0
                )
                
                # Determine seniority
                seniority = determine_seniority(parsed_data.total_experience)
                
                # Location string
                location_str = f"{parsed_data.city or ''}, {parsed_data.state or ''}, {parsed_data.country or ''}".strip(', ')
                if not location_str:
                    location_str = parsed_data.location_normalized or "N/A"
                
                # Write data to row
                row_data = [
                    rank,
                    parsed_data.candidate_name or "N/A",
                    score.resume_id,
                    round(score.overall_score, 1),
                    round(score.must_have_score, 1),
                    round(mandatory_match_pct, 1),
                    ", ".join(matched_mandatory) if matched_mandatory else "None",
                    ", ".join(missing_mandatory) if missing_mandatory else "None",
                    round(score.nice_to_have_score, 1),
                    round(additional_match_pct, 1),
                    round(score.experience_score, 1),
                    parsed_data.total_experience or 0,
                    seniority,
                    location_str,
                    score.reasoning or "No notes",
                    "Unpublished"
                ]
                
                for col_num, value in enumerate(row_data, 1):
                    cell = ws.cell(row=current_row, column=col_num)
                    cell.value = value
                    cell.border = thin_border
                    
                    # Center align numeric columns
                    if col_num in [1, 4, 5, 6, 9, 10, 11, 12, 16]:
                        cell.alignment = center_alignment
                    else:
                        cell.alignment = left_alignment
                    
                    # Color code scores
                    if col_num == 4:  # Overall Score
                        if value >= 80:
                            cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                        elif value >= 60:
                            cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                        else:
                            cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                
                current_row += 1
            
            # Add space between batches
            current_row += 1
        
        # Adjust column widths
        column_widths = [6, 25, 20, 12, 14, 15, 30, 30, 16, 17, 14, 14, 15, 25, 40, 12]
        for col_num, width in enumerate(column_widths, 1):
            col_letter = get_column_letter(col_num)
            ws.column_dimensions[col_letter].width = width
        
        # Set row heights
        ws.row_dimensions[1].height = 25
        
        # Save to BytesIO
        excel_file = BytesIO()
        wb.save(excel_file)
        excel_file.seek(0)
        
        # Generate filename
        filename = f"Unpublished_Rankings_{jd.role.replace(' ', '_')}_{jd_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        # Return as streaming response
        return StreamingResponse(
            excel_file,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename={filename}"
            }
        )
    
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(
            status_code=500, 
            detail=f"Failed to export unpublished rankings: {str(e)}"
        )



# @app.post("/api/v1/outreach/start")
# def start_outreach(data: OutreachStartRequest, db: Session = Depends(get_db)):
#     """
#     Recruiter provides a cutoff score.
#     All candidates above this score will automatically enter communication workflow.
#     """

#     # Get candidates above cutoff score
#     candidates = db.query(models.ResumeScores).filter(
#         models.ResumeScores.jd_id == data.jd_id,
#         models.ResumeScores.batch_id == data.batch_id,
#         models.ResumeScores.overall_score >= data.cutoff_score
#     ).all()

#     if not candidates:
#         raise HTTPException(status_code=404, detail="No candidates found above cutoff score")

#     created = 0

#     for c in candidates:
#         # get contact info
#         parsed = db.query(models.ResumeParsedData).filter_by(resume_id=c.resume_id).first()
#         if not parsed:
#             continue

#         # avoid duplicate outreach
#         existing = db.query(models.CandidateOutreach).filter_by(resume_id=c.resume_id).first()
#         if existing:
#             continue

#         outreach = models.CandidateOutreach(
#             outreach_id=generate_id("out"),
#             resume_id=c.resume_id,
#             jd_id=data.jd_id,
#             batch_id=data.batch_id,
#             candidate_name=parsed.candidate_name,
#             candidate_email=parsed.email,
#             candidate_phone=parsed.phone,
#             status="SHORTLISTED",
#             created_at=datetime.utcnow(),
#             updated_at=datetime.utcnow()
#         )

#         db.add(outreach)
#         created += 1

#     db.commit()

#     return {
#         "status": "True",
#         "message": f"{created} candidates moved to outreach pipeline"
#     }

# ─────────────────────────────────────────────
# Mail Service Integration
# ─────────────────────────────────────────────
from mail_service import (
    send_candidate_email,
    send_bulk_outreach_emails,
    send_bulk_reminder_emails,
)


# ─────────────────────────────────────────────
# Frontend Dashboard APIs
# ─────────────────────────────────────────────

@app.get("/api/v1/outreach/list", )
def list_outreach(
    jd_id: Optional[str] = Query(None),
    batch_id: Optional[str] = Query(None),
    status_filter: Optional[str] = Query(None, alias="status"),
    db: Session = Depends(get_db)
):
    """
    List all outreach records for the frontend dashboard.
    Supports filtering by jd_id, batch_id, and status.

    Example: GET /api/v1/outreach/list?jd_id=jd_abc&status=CALL_SENT
    """
    query = db.query(models.CandidateOutreach)

    if jd_id:
        query = query.filter(models.CandidateOutreach.jd_id == jd_id)
    if batch_id:
        query = query.filter(models.CandidateOutreach.batch_id == batch_id)
    if status_filter:
        query = query.filter(models.CandidateOutreach.status == status_filter)

    records = query.order_by(models.CandidateOutreach.updated_at.desc()).all()

    return {
        "total": len(records),
        "candidates": [
            {
                "outreach_id": r.outreach_id,
                "candidate_name": r.candidate_name,
                "candidate_email": r.candidate_email,
                "candidate_phone": r.candidate_phone,
                "status": r.status,
                "escalation_level": r.escalation_level,
                "response_channel": r.response_channel,
                "availability_text": r.availability_text,
                "email_sent_at": str(r.email_sent_at) if r.email_sent_at else None,
                "call_attempted_at": str(r.call_attempted_at) if r.call_attempted_at else None,
                "reminder_sent_at": str(r.reminder_sent_at) if r.reminder_sent_at else None,
                "responded_at": str(r.responded_at) if r.responded_at else None,
                "jd_id": r.jd_id,
                "batch_id": r.batch_id,
                "retry_count": r.retry_count,
                "last_error": r.last_error,
                "created_at": str(r.created_at) if r.created_at else None,
                "updated_at": str(r.updated_at) if r.updated_at else None,
            }
            for r in records
        ]
    }


@app.get("/api/v1/outreach/stats", )
def outreach_stats(
    jd_id: Optional[str] = Query(None),
    batch_id: Optional[str] = Query(None),
    db: Session = Depends(get_db)
):
    """
    Get outreach statistics grouped by status — for frontend dashboard charts.

    Example: GET /api/v1/outreach/stats?jd_id=jd_abc
    Returns: { "total": 10, "by_status": {"EMAIL_SENT": 3, "CALL_SENT": 2, ...} }
    """
    from sqlalchemy import func

    query = db.query(
        models.CandidateOutreach.status,
        func.count(models.CandidateOutreach.outreach_id).label("count")
    )

    if jd_id:
        query = query.filter(models.CandidateOutreach.jd_id == jd_id)
    if batch_id:
        query = query.filter(models.CandidateOutreach.batch_id == batch_id)

    status_counts = query.group_by(models.CandidateOutreach.status).all()

    by_status = {row.status: row.count for row in status_counts}
    total = sum(by_status.values())

    return {
        "total": total,
        "by_status": by_status,
        "pipeline_summary": {
            "shortlisted": by_status.get("SHORTLISTED", 0),
            "email_sent": by_status.get("EMAIL_SENT", 0),
            "call_sent": by_status.get("CALL_SENT", 0),
            "reminder_sent": by_status.get("REMINDER_SENT", 0),
            "responded": by_status.get("RESPONDED", 0),
            "closed": by_status.get("CLOSED", 0),
        }
    }


@app.post("/api/v1/outreach/preview")
def preview_outreach(data: OutreachPreviewRequest, db: Session = Depends(get_db)):
    """
    STEP 1 — Generate email preview before sending.

    - Finds candidates above cutoff score
    - Generates AI email subject + body
    - Returns preview to frontend for review/editing
    - Does NOT save anything to DB
    - Does NOT send any email

    Frontend shows this preview → recruiter edits if needed →
    calls /outreach/start to confirm → calls /outreach/send-emails to send.
    """
    try:
        # ── 1. Verify JD ──
        jd = db.query(models.JobDescriptions).filter_by(jd_id=data.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "location": jd.location,
            "domain": jd.domain,
            "min_experience": jd.min_experience,
            "max_experience": jd.max_experience,
            "must_have_skills": jd.must_have_skills or [],
        }

        # ── 2. Find candidates above cutoff ──
        candidates = db.query(models.ResumeScores).filter(
            models.ResumeScores.jd_id == data.jd_id,
            models.ResumeScores.batch_id == data.batch_id,
            models.ResumeScores.overall_score >= data.cutoff_score
        ).all()

        if not candidates:
            raise HTTPException(
                status_code=404,
                detail=f"No candidates found above {data.cutoff_score}% cutoff score"
            )

        # ── 3. Build candidate preview list ──
        candidate_list = []
        skipped_already_contacted = 0

        for c in candidates:
            parsed = db.query(models.ResumeParsedData).filter_by(resume_id=c.resume_id).first()
            if not parsed:
                continue

            if data.exclude_already_contacted:
                existing = db.query(models.CandidateOutreach).filter_by(
                    resume_id=c.resume_id
                ).first()
                if existing:
                    skipped_already_contacted += 1
                    continue

            candidate_list.append({
                "resume_id": c.resume_id,
                "candidate_name": parsed.candidate_name,
                "candidate_email": parsed.email,
                "candidate_phone": parsed.phone,
                "overall_score": c.overall_score,
                "has_email": bool(parsed.email),
            })

        if not candidate_list:
            raise HTTPException(
                status_code=404,
                detail=f"No new candidates to contact. {skipped_already_contacted} already contacted."
            )

        # ── 4. Generate AI email preview ──
        try:
            ai_response = client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[
                    {
                        "role": "system",
                        "content": (
                            "You are an expert HR recruiter writing professional outreach emails. "
                            "Generate a warm, professional email to invite a shortlisted candidate for an interview. "
                            "Return ONLY a JSON object with two keys: 'subject' and 'body'. "
                            "In the body, use [Candidate Name] as a placeholder for the greeting. "
                            "Do not include markdown, backticks, or any explanation outside the JSON."
                        )
                    },
                    {
                        "role": "user",
                        "content": (
                            f"Write an outreach email for this job:\n"
                            f"Title: {jd_data['title']}\n"
                            f"Role: {jd_data['role']}\n"
                            f"Location: {jd_data.get('location', 'Not specified')}\n"
                            f"Domain: {jd_data.get('domain', 'Not specified')}\n"
                            f"Experience Required: {jd_data.get('min_experience', 0)}-{jd_data.get('max_experience', 0)} years\n"
                            f"Key Skills: {', '.join(jd_data.get('must_have_skills', []))}\n\n"
                            f"Use [Candidate Name] as the placeholder in the greeting."
                        )
                    }
                ],
                temperature=0.7,
                max_tokens=600
            )

            raw = ai_response.choices[0].message.content.strip()
            raw = raw.replace("```json", "").replace("```", "").strip()
            email_content = json.loads(raw)
            preview_subject = email_content.get("subject", f"Exciting Opportunity - {jd_data['title']}")
            preview_body = email_content.get("body", "")

        except Exception as e:
            print(f"⚠️ AI email generation failed for preview, using template: {e}")
            preview_subject = f"Exciting Opportunity - {jd_data['title']}"
            preview_body = (
                f"Dear [Candidate Name],\n\n"
                f"We are pleased to inform you that your profile has been shortlisted "
                f"for the {jd_data['role']} position ({jd_data['title']}).\n\n"
                f"We would love to discuss this opportunity with you and schedule an "
                f"interview at your earliest convenience.\n\n"
                f"Please reply with your availability for the coming week.\n\n"
                f"Best regards,\n"
                f"{os.getenv('SMTP_FROM_NAME', 'HR Team')}"
            )

        # ── 5. Return preview — nothing saved, nothing sent ──
        return {
            "status": "preview_ready",
            "email_preview": {
                "from": os.getenv("SMTP_FROM_EMAIL", ""),
                "from_name": os.getenv("SMTP_FROM_NAME", "HR Team"),
                "subject": preview_subject,
                "body": preview_body,
            },
            "candidate_summary": {
                "total_matched": len(candidate_list),
                "skipped_already_contacted": skipped_already_contacted,
                "will_receive_email": sum(1 for c in candidate_list if c["has_email"]),
                "no_email_address": sum(1 for c in candidate_list if not c["has_email"]),
            },
            "candidates": candidate_list,
            "jd": {
                "jd_id": jd.jd_id,
                "title": jd.title,
                "role": jd.role,
            }
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Preview generation failed: {str(e)}")


# ─────────────────────────────────────────────
# Outreach Configuration (set at JD creation)
# ─────────────────────────────────────────────

class OutreachConfigRequest(BaseModel):
    cutoff_score: float
    outreach_enabled: bool = True
    custom_subject: Optional[str] = None
    custom_body: Optional[str] = None


@app.post("/api/v1/jds/{jd_id}/outreach-config")
def save_outreach_config(jd_id: str, config: OutreachConfigRequest, db: Session = Depends(get_db)):
    """
    Save outreach configuration for a JD.
    HR calls this right after creating a JD to set up communication criteria.
    When ranking completes, outreach auto-triggers if outreach_enabled=true.
    """
    jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
    if not jd:
        raise HTTPException(status_code=404, detail="Job description not found")

    jd.outreach_cutoff_score = config.cutoff_score
    jd.outreach_enabled = 1 if config.outreach_enabled else 0
    jd.outreach_email_subject = config.custom_subject
    jd.outreach_email_body = config.custom_body

    db.commit()

    return {
        "status": "True",
        "message": f"Outreach config saved for JD '{jd.title}'",
        "config": {
            "jd_id": jd_id,
            "cutoff_score": config.cutoff_score,
            "outreach_enabled": config.outreach_enabled,
            "custom_subject": config.custom_subject,
            "has_custom_body": config.custom_body is not None
        }
    }


@app.get("/api/v1/jds/{jd_id}/outreach-config")
def get_outreach_config(jd_id: str, db: Session = Depends(get_db)):
    """
    Get outreach configuration for a JD.
    Also returns an email template preview with JD details filled in.
    """
    jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
    if not jd:
        raise HTTPException(status_code=404, detail="Job description not found")

    # Build email preview with JD data
    skills = jd.must_have_skills or []
    skills_str = ", ".join(skills[:8]) if isinstance(skills, list) else str(skills)
    exp_range = f"{jd.min_experience or 0}–{jd.max_experience or 0} years"

    default_subject = f"Interview Invitation – {jd.title} ({jd.role})"
    default_body = (
        f"Dear [Candidate Name],\n\n"
        f"We are excited to inform you that you have been shortlisted for the "
        f"{jd.title} position"
        f"{' at our ' + jd.location + ' office' if jd.location else ''}. "
        f"Your experience and skills in {skills_str} stood out to us.\n\n"
        f"We would like to invite you for an interview to discuss your background "
        f"and the opportunity further. Please let us know your availability in the "
        f"coming days, and we will do our best to accommodate a time that works for you.\n\n"
        f"Thank you for your interest in joining our team. We look forward to speaking with you soon.\n\n"
        f"Best regards,\n"
        f"{os.getenv('SMTP_FROM_NAME', 'HR Team')}\n"
        f"{os.getenv('SMTP_FROM_EMAIL', '')}"
    )

    return {
        "jd_id": jd_id,
        "jd_title": jd.title,
        "outreach_enabled": jd.outreach_enabled == 1,
        "cutoff_score": jd.outreach_cutoff_score,
        "custom_subject": jd.outreach_email_subject or default_subject,
        "custom_body": jd.outreach_email_body or default_body,
        "email_preview": {
            "subject": jd.outreach_email_subject or default_subject,
            "body": jd.outreach_email_body or default_body
        }
    }


@app.post("/api/v1/outreach/start")
def start_outreach(data: OutreachStartRequest, db: Session = Depends(get_db)):
    """
    STEP 2 — Confirm shortlisting after preview.

    - Creates outreach records in DB with status = SHORTLISTED
    - Does NOT send emails (that is Step 3)
    - Accepts custom_subject + custom_body from the recruiter's edits
      so /send-emails can use the edited content instead of regenerating AI content

    After this → call POST /api/v1/outreach/send-emails to actually send.
    """
    # ── 1. Get JD ──
    jd = db.query(models.JobDescriptions).filter_by(jd_id=data.jd_id).first()
    if not jd:
        raise HTTPException(status_code=404, detail="Job description not found")

    # ── 2. Find candidates above cutoff ──
    candidates = db.query(models.ResumeScores).filter(
        models.ResumeScores.jd_id == data.jd_id,
        models.ResumeScores.batch_id == data.batch_id,
        models.ResumeScores.overall_score >= data.cutoff_score
    ).all()

    if not candidates:
        raise HTTPException(status_code=404, detail="No candidates found above cutoff score")

    created = 0
    skipped = 0

    for c in candidates:
        parsed = db.query(models.ResumeParsedData).filter_by(resume_id=c.resume_id).first()
        if not parsed:
            continue

        # Skip already contacted if flag is set
        if data.exclude_already_contacted:
            existing = db.query(models.CandidateOutreach).filter_by(
                resume_id=c.resume_id
            ).first()
            if existing:
                skipped += 1
                continue

        # Create outreach record — SHORTLISTED, email NOT sent yet
        outreach = models.CandidateOutreach(
            outreach_id=generate_id("out"),
            resume_id=c.resume_id,
            jd_id=data.jd_id,
            batch_id=data.batch_id,
            candidate_name=parsed.candidate_name,
            candidate_email=parsed.email,
            candidate_phone=parsed.phone,
            status="SHORTLISTED",
            escalation_level=1,
            created_at=datetime.now(IST),
            updated_at=datetime.now(IST)
        )
        db.add(outreach)
        created += 1

    db.commit()

    return {
        "status": "True",
        "message": f"{created} candidates shortlisted. Call /api/v1/outreach/send-emails to send.",
        "summary": {
            "candidates_shortlisted": created,
            "skipped_already_contacted": skipped,
        },
        "next_step": {
            "endpoint": "POST /api/v1/outreach/send-emails",
            "body": {
                "jd_id": data.jd_id,
                "batch_id": data.batch_id,
                "custom_subject": data.custom_subject,
                "custom_body": data.custom_body,
            }
        }
    }


class SendEmailsRequest(BaseModel):
    jd_id: str
    batch_id: str
    use_ai_body: bool = True
    custom_subject: Optional[str] = None   # ← Edited subject from preview
    custom_body: Optional[str] = None      # ← Edited body from preview


class SendSingleEmailRequest(BaseModel):
    use_ai_body: bool = True


class SendRemindersRequest(BaseModel):
    jd_id: str
    batch_id: str


@app.post("/api/v1/outreach/send-emails", )
def send_outreach_emails(data: SendEmailsRequest, db: Session = Depends(get_db)):
    """
    STEP 3 — Actually send emails to all SHORTLISTED candidates.

    - If custom_subject + custom_body are provided (from the preview/edit step),
      uses those instead of generating new AI content.
    - Updates candidate status to EMAIL_SENT on success.

    Request Body:
    {
        "jd_id": "jd_abc123",
        "batch_id": "batch_def456",
        "custom_subject": "Optional edited subject from preview",
        "custom_body": "Optional edited body from preview"
    }
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=data.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        # Get all SHORTLISTED outreach records for this JD + batch
        outreach_records = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.jd_id == data.jd_id,
            models.CandidateOutreach.batch_id == data.batch_id,
            models.CandidateOutreach.status == "SHORTLISTED"
        ).all()

        if not outreach_records:
            raise HTTPException(
                status_code=404,
                detail="No shortlisted candidates found. Run /api/v1/outreach/start first."
            )

        # Prepare JD data — include custom content if provided by recruiter
        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "location": jd.location,
            "domain": jd.domain,
            "min_experience": jd.min_experience,
            "max_experience": jd.max_experience,
            "must_have_skills": jd.must_have_skills or [],
            "custom_subject": data.custom_subject,   # ← pass edited subject
            "custom_body": data.custom_body,         # ← pass edited body
        }

        # Send bulk emails
        results = send_bulk_outreach_emails(
            db_session=db,
            openai_client=client,
            outreach_records=outreach_records,
            jd_data=jd_data,
            outreach_model=models.CandidateOutreach
        )

        return {
            "status": "True",
            "message": f"Email campaign completed: {results['sent']} sent, {results['failed']} failed, {results['skipped']} skipped",
            "jd_id": data.jd_id,
            "batch_id": data.batch_id,
            "summary": {
                "total": results["total"],
                "sent": results["sent"],
                "failed": results["failed"],
                "skipped": results["skipped"]
            },
            "details": results["details"]
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to send emails: {str(e)}")


@app.post("/api/v1/outreach/send-email/{outreach_id}", )
def send_single_outreach_email(
    outreach_id: str,
    data: SendSingleEmailRequest = Body(default=SendSingleEmailRequest()),
    db: Session = Depends(get_db)
):
    """
    Send an outreach email to a SINGLE candidate by their outreach_id.
    Useful for re-sending or manually triggering an email for a specific candidate.

    Path Parameter:
    - outreach_id: The unique outreach record ID (e.g., "out_abc123")
    """
    try:
        # Get the outreach record
        outreach = db.query(models.CandidateOutreach).filter_by(outreach_id=outreach_id).first()
        if not outreach:
            raise HTTPException(status_code=404, detail="Outreach record not found")

        if not outreach.candidate_email:
            raise HTTPException(
                status_code=400,
                detail=f"No email address found for candidate: {outreach.candidate_name}"
            )

        # Get JD details
        jd = db.query(models.JobDescriptions).filter_by(jd_id=outreach.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "location": jd.location,
            "domain": jd.domain,
            "min_experience": jd.min_experience,
            "max_experience": jd.max_experience,
            "must_have_skills": jd.must_have_skills or [],
        }

        # Send the email
        result = send_candidate_email(
            openai_client=client,
            candidate_name=outreach.candidate_name,
            candidate_email=outreach.candidate_email,
            jd_data=jd_data,
            use_ai_body=data.use_ai_body
        )

        if result["success"]:
            outreach.status = "EMAIL_SENT"
            outreach.email_sent_at = datetime.now(IST)
            outreach.updated_at = datetime.now(IST)
            outreach.last_error = None
            db.commit()

            return {
                "status": "True",
                "message": f"Email sent successfully to {outreach.candidate_name} ({outreach.candidate_email})",
                "outreach_id": outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_email": outreach.candidate_email
            }
        else:
            outreach.retry_count = (outreach.retry_count or 0) + 1
            outreach.last_error = result["error"]
            outreach.updated_at = datetime.now(IST)
            db.commit()

            raise HTTPException(
                status_code=500,
                detail=f"Failed to send email: {result['error']}"
            )

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to send email: {str(e)}")


@app.post("/api/v1/outreach/send-reminders", )
def send_outreach_reminders(data: SendRemindersRequest, db: Session = Depends(get_db)):
    """
    Send reminder emails to candidates who were emailed but haven't responded.
    Targets candidates with status='EMAIL_SENT'.
    Updates status to 'REMINDER_SENT' on success.

    Request Body:
    {
        "jd_id": "jd_abc123",
        "batch_id": "batch_def456"
    }
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=data.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        # Get all EMAIL_SENT outreach records (candidates who haven't responded)
        outreach_records = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.jd_id == data.jd_id,
            models.CandidateOutreach.batch_id == data.batch_id,
            models.CandidateOutreach.status == "EMAIL_SENT"
        ).all()

        if not outreach_records:
            raise HTTPException(
                status_code=404,
                detail="No candidates found with EMAIL_SENT status for reminders."
            )

        jd_data = {
            "title": jd.title,
            "role": jd.role,
            "location": jd.location,
        }

        # Send bulk reminders
        results = send_bulk_reminder_emails(
            db_session=db,
            outreach_records=outreach_records,
            jd_data=jd_data
        )

        return {
            "status": "True",
            "message": f"Reminders completed: {results['sent']} sent, {results['failed']} failed, {results['skipped']} skipped",
            "jd_id": data.jd_id,
            "batch_id": data.batch_id,
            "summary": {
                "total": results["total"],
                "sent": results["sent"],
                "failed": results["failed"],
                "skipped": results["skipped"]
            },
            "details": results["details"]
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to send reminders: {str(e)}")


@app.get("/api/v1/outreach/status", )
def get_outreach_status(
    jd_id: str = Query(..., description="Job description ID"),
    batch_id: str = Query(..., description="Batch ID"),
    status_filter: Optional[str] = Query(None, description="Filter by status: SHORTLISTED, EMAIL_SENT, REMINDER_SENT, RESPONDED, CLOSED"),
    db: Session = Depends(get_db)
):
    """
    View outreach status for all candidates in a JD + batch.
    Shows who has been emailed, who responded, and who is pending.

    Query Parameters:
    - jd_id (required): Job description ID
    - batch_id (required): Batch ID
    - status_filter (optional): Filter by specific status
    """
    try:
        # Verify JD exists
        jd = db.query(models.JobDescriptions).filter_by(jd_id=jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        # Build query
        query = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.jd_id == jd_id,
            models.CandidateOutreach.batch_id == batch_id
        )

        if status_filter:
            query = query.filter(models.CandidateOutreach.status == status_filter.upper())

        outreach_records = query.order_by(models.CandidateOutreach.created_at.desc()).all()

        if not outreach_records:
            raise HTTPException(
                status_code=404,
                detail="No outreach records found for this JD + batch."
            )

        # Build status summary
        status_counts = {}
        candidates = []

        for record in outreach_records:
            status_counts[record.status] = status_counts.get(record.status, 0) + 1

            candidates.append({
                "outreach_id": record.outreach_id,
                "resume_id": record.resume_id,
                "candidate_name": record.candidate_name,
                "candidate_email": record.candidate_email,
                "candidate_phone": record.candidate_phone,
                "status": record.status,
                "email_sent_at": record.email_sent_at,
                "reminder_sent_at": record.reminder_sent_at,
                "responded_at": record.responded_at,
                "response_channel": record.response_channel,
                "retry_count": record.retry_count,
                "last_error": record.last_error,
                "created_at": record.created_at,
                "updated_at": record.updated_at
            })

        return {
            "status": "True",
            "jd_id": jd_id,
            "jd_title": jd.title,
            "batch_id": batch_id,
            "total_candidates": len(candidates),
            "status_summary": status_counts,
            "filter_applied": status_filter,
            "candidates": candidates
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to get outreach status: {str(e)}")


# ─────────────────────────────────────────────
# Follow-Up Escalation Service Integration
# ─────────────────────────────────────────────
from followup_service import (
    check_email_replies,
    send_whatsapp_with_voice,
    send_bulk_whatsapp,
    make_automated_call,
    make_bulk_calls,
    check_and_escalate,
)


class FollowUpBulkRequest(BaseModel):
    jd_id: str
    batch_id: str


class EscalateRequest(BaseModel):
    jd_id: Optional[str] = None
    batch_id: Optional[str] = None


# ──────────────────────────────────────────
# 1. CHECK EMAIL REPLIES
# ──────────────────────────────────────────
@app.post("/api/v1/followup/check-replies", )
def check_candidate_replies(data: FollowUpBulkRequest, db: Session = Depends(get_db)):
    """
    Scan inbox (IMAP) for replies from candidates who received emails.
    Checks candidates with status EMAIL_SENT, REMINDER_SENT, or WHATSAPP_SENT.
    Uses GPT to extract availability info from reply text.

    Request Body:
    {
        "jd_id": "jd_abc123",
        "batch_id": "batch_def456"
    }
    """
    try:
        jd = db.query(models.JobDescriptions).filter_by(jd_id=data.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        outreach_records = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.jd_id == data.jd_id,
            models.CandidateOutreach.batch_id == data.batch_id,
            models.CandidateOutreach.status.in_(["EMAIL_SENT", "REMINDER_SENT", "WHATSAPP_SENT"])
        ).all()

        if not outreach_records:
            raise HTTPException(
                status_code=404,
                detail="No candidates awaiting replies found."
            )

        results = check_email_replies(
            db_session=db,
            openai_client=client,
            outreach_records=outreach_records
        )

        return {
            "status": "True",
            "message": f"Reply check completed: {results.get('replies_found', 0)} replies found out of {results.get('total_checked', 0)} candidates",
            "jd_id": data.jd_id,
            "batch_id": data.batch_id,
            **results
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to check replies: {str(e)}")


# ──────────────────────────────────────────
# 3. AUTOMATED CALL (Single)
# ──────────────────────────────────────────
@app.post("/api/v1/followup/call/{outreach_id}", )
def call_single_candidate(outreach_id: str, db: Session = Depends(get_db)):
    """
    Make an automated voice call to a single candidate.
    Plays an AI-generated message asking for their availability.

    Path Parameter:
    - outreach_id: The CandidateOutreach record ID
    """
    try:
        outreach = db.query(models.CandidateOutreach).filter_by(outreach_id=outreach_id).first()
        if not outreach:
            raise HTTPException(status_code=404, detail="Outreach record not found")

        if not outreach.candidate_phone:
            raise HTTPException(
                status_code=400,
                detail=f"No phone number found for candidate: {outreach.candidate_name}"
            )

        jd = db.query(models.JobDescriptions).filter_by(jd_id=outreach.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        result = make_automated_call(
            db_session=db,
            outreach=outreach,
            openai_client=client,
            candidate_name=outreach.candidate_name,
            candidate_phone=outreach.candidate_phone,
            job_title=jd.title,
            job_role=jd.role
        )

        # if result["success"]:
        #     outreach.call_attempted_at = datetime.now(IST)
        #     outreach.escalation_level = 2
        #     outreach.updated_at = datetime.now(IST)
        #     outreach.last_error = None
        #     db.commit()
        if result["success"]:

            # ★ STORE TWILIO CALL SESSION ★
            outreach.call_sid = result.get("call_sid")

            outreach.call_attempted_at = datetime.now(IST)
            outreach.escalation_level = 2
            outreach.updated_at = datetime.now(IST)
            outreach.last_error = None

            db.commit()

            print("Saved Call SID to DB:", outreach.call_sid)

            return {
                "status": "True",
                "message": f"Call initiated to {outreach.candidate_name} ({outreach.candidate_phone})",
                "outreach_id": outreach_id,
                "call_sid": result.get("call_sid")
            }
        else:
            outreach.retry_count = (outreach.retry_count or 0) + 1
            outreach.last_error = result.get("error")
            outreach.updated_at = datetime.now(IST)
            db.commit()

            raise HTTPException(
                status_code=500,
                detail=f"Call failed: {result.get('error')}"
            )

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to make call: {str(e)}")


# ──────────────────────────────────────────
# 5. AUTOMATED CALL (Bulk)
# ──────────────────────────────────────────
@app.post("/api/v1/followup/call-bulk", )
def call_bulk_candidates(data: FollowUpBulkRequest, db: Session = Depends(get_db)):
    """
    Make automated calls to all candidates who haven't responded to emails
    (status = EMAIL_SENT or REMINDER_SENT).

    Request Body:
    {
        "jd_id": "jd_abc123",
        "batch_id": "batch_def456"
    }
    """
    try:
        jd = db.query(models.JobDescriptions).filter_by(jd_id=data.jd_id).first()
        if not jd:
            raise HTTPException(status_code=404, detail="Job description not found")

        outreach_records = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.jd_id == data.jd_id,
            models.CandidateOutreach.batch_id == data.batch_id,
            models.CandidateOutreach.status.in_(["EMAIL_SENT", "REMINDER_SENT"])
        ).all()

        if not outreach_records:
            raise HTTPException(
                status_code=404,
                detail="No candidates with EMAIL_SENT/REMINDER_SENT status found for calling."
            )

        jd_data = {"title": jd.title, "role": jd.role}

        results = make_bulk_calls(
            db_session=db,
            openai_client=client,
            outreach_records=outreach_records,
            jd_data=jd_data
        )

        return {
            "status": "True",
            "message": f"Call campaign: {results['called']} called, {results['failed']} failed, {results['skipped']} skipped",
            "jd_id": data.jd_id,
            "batch_id": data.batch_id,
            "summary": {
                "total": results["total"],
                "called": results["called"],
                "failed": results["failed"],
                "skipped": results["skipped"]
            },
            "details": results["details"]
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to make calls: {str(e)}")


# ──────────────────────────────────────────
# 6. FULL AUTO-ESCALATION
# ──────────────────────────────────────────
@app.post("/api/v1/followup/escalate", )
def run_escalation(
    data: EscalateRequest = Body(default=EscalateRequest()),
    db: Session = Depends(get_db)
):
    """
    Run the full auto-escalation engine.
    New flow:
      1. Check for email replies (EMAIL_SENT / CALL_SENT / REMINDER_SENT candidates)
      2. If no reply after ESCALATION_EMAIL_WAIT_HOURS:
         → Make automated call only → Status becomes CALL_SENT
         → Reminder email sent later when candidate presses 1 during call

    Timing configured via ESCALATION_EMAIL_WAIT_HOURS in .env
    """
    try:
        results = check_and_escalate(
            db_session=db,
            openai_client=client,
            outreach_model=models.CandidateOutreach,
            jd_model=models.JobDescriptions
        )

        return {
            "status": "True",
            "message": (
                f"Escalation complete: "
                f"{results['email_replies_found']} replies found, "
                f"{results['calls_made']} calls made"
            ),
            **results
        }

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Escalation failed: {str(e)}")


# ─────────────────────────────────────────────
# Voice File Serving
# ─────────────────────────────────────────────
VOICE_FILES_DIR = os.path.join(os.path.dirname(__file__), "voice_files")


@app.get("/api/v1/voice-files/{filename}")
def serve_voice_file(filename: str):
    """Serve generated voice files publicly so Twilio can access them."""
    file_path = os.path.join(VOICE_FILES_DIR, filename)
    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Voice file not found")
    return FileResponse(file_path, media_type="audio/mpeg", filename=filename)


# ─────────────────────────────────────────────
# Twilio Webhook Endpoints (Receive Replies)
# ─────────────────────────────────────────────
from followup_service import handle_whatsapp_reply, handle_call_response


@app.post("/api/v1/webhook/voice")
async def voice_webhook(request: Request, db: Session = Depends(get_db)):
    form_data = await request.form()

    # ✅ FIX: Verify request is genuinely from Twilio
    from twilio.request_validator import RequestValidator
    twilio_validator = RequestValidator(TWILIO_AUTH_TOKEN)
    twilio_signature = request.headers.get("X-Twilio-Signature", "")
    request_url = str(request.url)
    if TWILIO_AUTH_TOKEN and not twilio_validator.validate(request_url, dict(form_data), twilio_signature):
        raise HTTPException(status_code=403, detail="Invalid Twilio signature")

    digits = (form_data.get("Digits") or "").strip()
    call_sid = (form_data.get("CallSid") or "").strip()
    parent_call_sid = (form_data.get("ParentCallSid") or "").strip()

    print("\n========== TWILIO WEBHOOK ==========")
    print("Digits:", digits)
    print("CallSid:", call_sid)
    print("ParentCallSid:", parent_call_sid)
    print("All form data:", dict(form_data))
    print("====================================\n")

    vr = VoiceResponse()

    if not digits:
        if parent_call_sid:
            db.query(models.CandidateOutreach).filter(
                models.CandidateOutreach.call_sid == parent_call_sid
            ).update({"call_sid": call_sid})
            try:
                db.commit()
                print("Mapped parent SID → child SID:", parent_call_sid, "→", call_sid)
            except Exception as e:
                db.rollback()
                print("SID mapping commit failed:", e)
        return PlainTextResponse(str(vr), media_type="text/xml")

    # --- Try matching by child SID ---
    outreach = db.query(models.CandidateOutreach).filter(
        models.CandidateOutreach.call_sid == call_sid
    ).first()
    print(f"Lookup by child SID ({call_sid}): {'FOUND' if outreach else 'NOT FOUND'}")

    # --- Fallback: match by parent SID ---
    if not outreach and parent_call_sid:
        outreach = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.call_sid == parent_call_sid
        ).first()
        print(f"Lookup by parent SID ({parent_call_sid}): {'FOUND' if outreach else 'NOT FOUND'}")

    # --- Fallback: dump all call_sids in DB to see what's stored ---
    if not outreach:
        all_sids = db.query(models.CandidateOutreach.outreach_id, models.CandidateOutreach.call_sid).all()
        print("All call_sids in DB:", all_sids)
        vr.say("We could not identify your application. Goodbye.")
        vr.hangup()
        return PlainTextResponse(str(vr), media_type="text/xml")

    print(f"✅ Matched: {outreach.candidate_name} | Current status: {outreach.status}")

    if digits == "1":
        # Candidate is interested → Send reminder email asking for availability
        from mail_service import send_reminder_email

        # Look up JD data for the email template
        jd = db.query(models.JobDescriptions).filter_by(jd_id=outreach.jd_id).first()
        jd_data = {}
        if jd:
            jd_data = {
                "title": jd.title,
                "role": jd.role,
                "location": getattr(jd, "location", ""),
                "domain": getattr(jd, "domain", ""),
            }

        # Send reminder email to get availability
        reminder_sent = False
        if outreach.candidate_email:
            try:
                reminder_result = send_reminder_email(
                    candidate_name=outreach.candidate_name,
                    candidate_email=outreach.candidate_email,
                    jd_data=jd_data
                )
                if reminder_result.get("success"):
                    reminder_sent = True
                    outreach.reminder_sent_at = datetime.now(IST)
                    print(f"✅ Reminder email sent to {outreach.candidate_name} after pressing 1")
                else:
                    print(f"❌ Reminder email failed: {reminder_result.get('error')}")
            except Exception as e:
                print(f"❌ Reminder email exception: {e}")

        outreach.status = "REMINDER_SENT"
        outreach.response_channel = "VOICE"
        outreach.availability_text = "Candidate confirmed interest via IVR — reminder email sent"
        outreach.escalation_level = 3
        outreach.updated_at = datetime.now(IST)

        if reminder_sent:
            vr.say("Thank you for your interest! We have sent you an email with further details. Please check your inbox and share your availability.")
        else:
            vr.say("Thank you for your interest! Our HR team will contact you shortly to schedule the interview.")
        vr.pause(length=1)
        vr.say("Goodbye.")
        vr.hangup()

    elif digits == "2":
        outreach.status = "CLOSED"
        outreach.response_channel = "VOICE"
        outreach.availability_text = "Candidate declined via IVR"
        outreach.responded_at = datetime.now(IST)
        outreach.updated_at = datetime.now(IST)
        vr.say("Thank you for your response. We wish you the best. Goodbye.")
        vr.hangup()

    else:
        vr.say("Invalid input. Goodbye.")
        vr.hangup()
        return PlainTextResponse(str(vr), media_type="text/xml")

    try:
        db.commit()
        db.refresh(outreach)
        print(f"✅ DB COMMITTED → status is now: {outreach.status}")
    except Exception as e:
        db.rollback()
        print(f"❌ DB commit failed: {e}")

    return PlainTextResponse(str(vr), media_type="text/xml")

@app.get("/api/v1/resume/{resume_id}/status")
def get_resume_status(
    resume_id: str,
    db: Session = Depends(get_db)
):
    """
    Get the full communication/outreach status for a candidate by resume_id.
    Returns all outreach records associated with this resume — including
    email sent, shortlisted, call made, reminder sent, responded, closed, etc.
    """
    try:
        # Fetch all outreach records for this resume_id (may span multiple JDs/batches)
        outreach_records = db.query(models.CandidateOutreach).filter(
            models.CandidateOutreach.resume_id == resume_id
        ).order_by(models.CandidateOutreach.created_at.desc()).all()

        if not outreach_records:
            raise HTTPException(
                status_code=404,
                detail=f"No outreach records found for resume_id: {resume_id}"
            )

        # Build the response
        history = []
        for record in outreach_records:
            history.append({
                "outreach_id": record.outreach_id,
                "jd_id": record.jd_id,
                "batch_id": record.batch_id,
                "status": record.status,
                "email_sent_at": record.email_sent_at,
                "reminder_sent_at": record.reminder_sent_at,
                "responded_at": record.responded_at,
                "response_channel": record.response_channel,
                "availability_text": record.availability_text,
                "escalation_level": record.escalation_level,
                "call_sid": record.call_sid,
                "retry_count": record.retry_count,
                "last_error": record.last_error,
                "created_at": record.created_at,
                "updated_at": record.updated_at,
            })

        # Use the most recent record for top-level candidate info
        latest = outreach_records[0]

        return {
            "status": "True",
            "resume_id": resume_id,
            "candidate_name": latest.candidate_name,
            "candidate_email": latest.candidate_email,
            "candidate_phone": latest.candidate_phone,
            "current_status": latest.status,   # Most recent status
            "total_outreach_records": len(history),
            "outreach_history": history         # Full history across all JDs/batches
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to get resume status: {str(e)}")
