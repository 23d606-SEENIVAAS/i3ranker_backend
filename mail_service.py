# mail_service.py
"""
Email Service Module for AI Resume Ranker
Handles all email operations: outreach emails and reminders.
Uses dynamic Jinja2 templates — no AI/GPT used here.
"""

import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, timezone
from typing import List, Optional, Dict
from dotenv import load_dotenv
from jinja2 import Template

load_dotenv()

# ─────────────────────────────────────────────
# SMTP Configuration
# ─────────────────────────────────────────────
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", 587))
SMTP_USER = os.getenv("SMTP_USER", "")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "")
SMTP_FROM_EMAIL = os.getenv("SMTP_FROM_EMAIL", SMTP_USER)
SMTP_FROM_NAME = os.getenv("SMTP_FROM_NAME", "HR Team")


# ─────────────────────────────────────────────
# Outreach Email HTML Template (Dynamic)
# ─────────────────────────────────────────────
OUTREACH_EMAIL_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <style>
    body { margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f6f9; }
    .container { max-width: 620px; margin: 30px auto; background: #ffffff; border-radius: 12px; box-shadow: 0 4px 20px rgba(0,0,0,0.08); overflow: hidden; }
    .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); padding: 32px 40px; text-align: center; }
    .header h1 { color: #ffffff; margin: 0; font-size: 22px; font-weight: 600; letter-spacing: 0.5px; }
    .header p { color: rgba(255,255,255,0.85); margin: 8px 0 0; font-size: 14px; }
    .body-content { padding: 36px 40px; color: #333333; line-height: 1.7; }
    .body-content h2 { color: #667eea; font-size: 18px; margin-top: 0; }
    .job-details { background: #f8f9fd; border-left: 4px solid #667eea; padding: 16px 20px; border-radius: 0 8px 8px 0; margin: 20px 0; }
    .job-details p { margin: 6px 0; font-size: 14px; color: #555; }
    .job-details strong { color: #333; }
    .footer { background: #f8f9fd; padding: 24px 40px; text-align: center; border-top: 1px solid #eee; }
    .footer p { color: #999; font-size: 12px; margin: 4px 0; }
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>🚀 Exciting Job Opportunity</h1>
      <p>You've been shortlisted!</p>
    </div>
    <div class="body-content">
      <h2>Hello {{ candidate_name }},</h2>

      <p>
        We are pleased to inform you that your profile has been shortlisted for the
        <strong>{{ job_title }}</strong> position at our organization.
      </p>

      <p>
        After reviewing your background and experience, we believe you could be an excellent
        fit for this role. We would love to connect with you and discuss this opportunity further.
      </p>

      <div class="job-details">
        <p><strong>📌 Position:</strong> {{ job_title }}</p>
        <p><strong>👤 Role:</strong> {{ job_role }}</p>
        {% if job_location %}
        <p><strong>📍 Location:</strong> {{ job_location }}</p>
        {% endif %}
        {% if experience_range %}
        <p><strong>📊 Experience Required:</strong> {{ experience_range }}</p>
        {% endif %}
        {% if domain %}
        <p><strong>🏢 Domain:</strong> {{ domain }}</p>
        {% endif %}
        {% if skills %}
        <p><strong>🛠 Key Skills:</strong> {{ skills }}</p>
        {% endif %}
      </div>

      <p>
        If you are interested in this opportunity, please reply to this email with your
        availability for a brief conversation and we will schedule a call at your convenience.
      </p>

      <p>We look forward to hearing from you!</p>

      <p style="margin-top: 28px;">
        Best regards,<br>
        <strong>{{ sender_name }}</strong><br>
        <span style="color:#999; font-size:13px;">{{ sender_email }}</span>
      </p>
    </div>
    <div class="footer">
      <p>This email was sent by {{ sender_name }} via AIVORY HR Platform</p>
      <p>If you received this in error, please ignore this email.</p>
    </div>
  </div>
</body>
</html>
"""


# ─────────────────────────────────────────────
# Reminder Email HTML Template (Dynamic)
# ─────────────────────────────────────────────
REMINDER_EMAIL_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <style>
    body { margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f6f9; }
    .container { max-width: 620px; margin: 30px auto; background: #ffffff; border-radius: 12px; box-shadow: 0 4px 20px rgba(0,0,0,0.08); overflow: hidden; }
    .header { background: linear-gradient(135deg, #f5af19 0%, #f12711 100%); padding: 32px 40px; text-align: center; }
    .header h1 { color: #ffffff; margin: 0; font-size: 22px; font-weight: 600; }
    .header p { color: rgba(255,255,255,0.85); margin: 8px 0 0; font-size: 14px; }
    .body-content { padding: 36px 40px; color: #333333; line-height: 1.7; }
    .body-content h2 { color: #f5af19; font-size: 18px; margin-top: 0; }
    .job-details { background: #fff9f0; border-left: 4px solid #f5af19; padding: 16px 20px; border-radius: 0 8px 8px 0; margin: 20px 0; }
    .job-details p { margin: 6px 0; font-size: 14px; color: #555; }
    .job-details strong { color: #333; }
    .footer { background: #f8f9fd; padding: 24px 40px; text-align: center; border-top: 1px solid #eee; }
    .footer p { color: #999; font-size: 12px; margin: 4px 0; }
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>⏰ Friendly Reminder</h1>
      <p>We'd love to hear from you!</p>
    </div>
    <div class="body-content">
      <h2>Hi {{ candidate_name }},</h2>

      <p>
        We recently reached out to you regarding an exciting opportunity for the
        <strong>{{ job_title }}</strong> role and wanted to follow up.
      </p>

      <p>
        We are still very interested in your profile and would love to connect with you.
        Please let us know if you are available for a quick conversation — it will only
        take 10–15 minutes.
      </p>

      <div class="job-details">
        <p><strong>📌 Position:</strong> {{ job_title }}</p>
        <p><strong>👤 Role:</strong> {{ job_role }}</p>
        {% if job_location %}
        <p><strong>📍 Location:</strong> {{ job_location }}</p>
        {% endif %}
        {% if experience_range %}
        <p><strong>📊 Experience Required:</strong> {{ experience_range }}</p>
        {% endif %}
      </div>

      <p>
        Simply reply to this email with your preferred time slot and we will get back
        to you to confirm.
      </p>

      <p>We hope to hear from you soon!</p>

      <p style="margin-top: 28px;">
        Warm regards,<br>
        <strong>{{ sender_name }}</strong><br>
        <span style="color:#999; font-size:13px;">{{ sender_email }}</span>
      </p>
    </div>
    <div class="footer">
      <p>This is a follow-up email from {{ sender_name }} via AIVORY HR Platform</p>
      <p>If you are no longer interested, no action is needed.</p>
    </div>
  </div>
</body>
</html>
"""


# ─────────────────────────────────────────────
# Core Email Sending Function
# ─────────────────────────────────────────────
def _send_email(
    to_email: str,
    subject: str,
    html_body: str
) -> Dict:
    """
    Low-level function to send an HTML email via SMTP.
    Returns dict with 'success' (bool) and 'error' (str or None).
    """
    if not SMTP_USER or not SMTP_PASSWORD:
        return {
            "success": False,
            "error": "SMTP credentials not configured. Set SMTP_USER and SMTP_PASSWORD in .env"
        }

    if not to_email or not to_email.strip():
        return {
            "success": False,
            "error": "Recipient email address is empty"
        }

    try:
        msg = MIMEMultipart("alternative")
        msg["Subject"] = subject
        msg["From"] = f"{SMTP_FROM_NAME} <{SMTP_FROM_EMAIL}>"
        msg["To"] = to_email

        msg.attach(MIMEText(html_body, "html"))

        with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(SMTP_USER, SMTP_PASSWORD)
            server.sendmail(SMTP_FROM_EMAIL, to_email, msg.as_string())

        print(f"✅ Email sent to {to_email}")
        return {"success": True, "error": None}

    except smtplib.SMTPAuthenticationError as e:
        error_msg = f"SMTP authentication failed: {e}"
        print(f"❌ {error_msg}")
        return {"success": False, "error": error_msg}
    except smtplib.SMTPRecipientsRefused as e:
        error_msg = f"Recipient refused: {e}"
        print(f"❌ {error_msg}")
        return {"success": False, "error": error_msg}
    except Exception as e:
        error_msg = f"Email send failed: {str(e)}"
        print(f"❌ {error_msg}")
        return {"success": False, "error": error_msg}


# ─────────────────────────────────────────────
# Public API: Send Outreach Email
# ─────────────────────────────────────────────
def send_candidate_email(
    candidate_name: str,
    candidate_email: str,
    jd_data: Dict,
    openai_client=None,       # kept for backward compatibility, not used
    use_ai_body: bool = False  # ignored — always uses template now
) -> Dict:
    """
    Send a single outreach email to a candidate using a dynamic HTML template.
    No AI/GPT used — all content is driven by jd_data fields.

    If jd_data contains 'custom_subject' and 'custom_body' (from recruiter's
    preview edit), those are used directly instead of the template body.

    Args:
        candidate_name: Name of the candidate
        candidate_email: Email address of the candidate
        jd_data: Dict with job description details
        openai_client: Ignored (kept for backward compatibility)
        use_ai_body: Ignored (kept for backward compatibility)

    Returns:
        Dict with 'success' (bool), 'error' (str or None)
    """
    job_title = jd_data.get("title", "Open Position")
    job_role = jd_data.get("role", "")
    job_location = jd_data.get("location", "")
    domain = jd_data.get("domain", "")
    min_exp = jd_data.get("min_experience", 0)
    max_exp = jd_data.get("max_experience", 0)
    experience_range = f"{min_exp}–{max_exp} years" if (min_exp or max_exp) else ""
    skills = jd_data.get("must_have_skills", [])
    skills_str = ", ".join(skills[:8]) if skills else ""

    # ── Use recruiter-edited content from preview if available ──
    custom_subject = jd_data.get("custom_subject")
    custom_body = jd_data.get("custom_body")

    if custom_subject and custom_body:
        # Replace placeholders with actual data
        personalized_body = custom_body.replace("[Candidate Name]", candidate_name or "Candidate")
        personalized_body = personalized_body.replace("[Your Name]", SMTP_FROM_NAME)
        personalized_body = personalized_body.replace("[Your Job Title]", "Talent Acquisition Team")
        personalized_body = personalized_body.replace("[Company Name]", domain or "Our Company")
        personalized_body = personalized_body.replace("[Your Company]", domain or "Our Company")
        personalized_body = personalized_body.replace("[Contact Information]", SMTP_FROM_EMAIL)
        personalized_body = personalized_body.replace("[Your Contact Information]", SMTP_FROM_EMAIL)

        # Wrap plain text body in minimal HTML
        html_content = f"""
        <!DOCTYPE html>
        <html>
        <head>
          <meta charset="utf-8">
          <style>
            body {{ font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f4f6f9; margin: 0; padding: 0; }}
            .container {{ max-width: 620px; margin: 30px auto; background: #ffffff; border-radius: 12px;
                          box-shadow: 0 4px 20px rgba(0,0,0,0.08); padding: 40px; color: #333; line-height: 1.7; }}
            .footer {{ margin-top: 30px; padding-top: 20px; border-top: 1px solid #eee;
                       font-size: 12px; color: #999; text-align: center; }}
          </style>
        </head>
        <body>
          <div class="container">
            <pre style="white-space: pre-wrap; font-family: inherit; font-size: 15px;">{personalized_body}</pre>
            <div class="footer">
              <p>This email was sent by {SMTP_FROM_NAME} via AIVORY HR Platform</p>
            </div>
          </div>
        </body>
        </html>
        """
        subject = custom_subject

    else:
        # ── Use the standard dynamic template ──
        template = Template(OUTREACH_EMAIL_TEMPLATE)
        html_content = template.render(
            candidate_name=candidate_name or "Candidate",
            job_title=job_title,
            job_role=job_role,
            job_location=job_location,
            experience_range=experience_range,
            domain=domain,
            skills=skills_str,
            sender_name=SMTP_FROM_NAME,
            sender_email=SMTP_FROM_EMAIL
        )
        subject = f"Interview Invitation – {job_title} ({job_role})"

    return _send_email(to_email=candidate_email, subject=subject, html_body=html_content)


# ─────────────────────────────────────────────
# Public API: Send Reminder Email
# ─────────────────────────────────────────────
def send_reminder_email(
    candidate_name: str,
    candidate_email: str,
    jd_data: Dict
) -> Dict:
    """
    Send a follow-up reminder email to a candidate using a dynamic HTML template.
    No AI/GPT used.

    Returns:
        Dict with 'success' (bool), 'error' (str or None)
    """
    job_title = jd_data.get("title", "Open Position")
    job_role = jd_data.get("role", "")
    job_location = jd_data.get("location", "")
    min_exp = jd_data.get("min_experience", 0)
    max_exp = jd_data.get("max_experience", 0)
    experience_range = f"{min_exp}–{max_exp} years" if (min_exp or max_exp) else ""

    template = Template(REMINDER_EMAIL_TEMPLATE)
    html_content = template.render(
        candidate_name=candidate_name or "Candidate",
        job_title=job_title,
        job_role=job_role,
        job_location=job_location,
        experience_range=experience_range,
        sender_name=SMTP_FROM_NAME,
        sender_email=SMTP_FROM_EMAIL
    )

    subject = f"Following Up – {job_title} Opportunity"
    return _send_email(to_email=candidate_email, subject=subject, html_body=html_content)


# ─────────────────────────────────────────────
# Public API: Bulk Outreach Emails
# ─────────────────────────────────────────────
def send_bulk_outreach_emails(
    db_session,
    outreach_records: list,
    jd_data: Dict,
    outreach_model,
    openai_client=None   # kept for backward compatibility, not used
) -> Dict:
    """
    Send outreach emails to all SHORTLISTED candidates.
    Uses dynamic template — no AI.
    Updates CandidateOutreach status to EMAIL_SENT on success.

    Returns:
        Dict with summary of results
    """
    results = {
        "total": len(outreach_records),
        "sent": 0,
        "failed": 0,
        "skipped": 0,
        "details": []
    }

    for outreach in outreach_records:
        if not outreach.candidate_email:
            outreach.last_error = "No email address available"
            outreach.updated_at = datetime.now(timezone.utc)
            results["skipped"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "status": "SKIPPED",
                "reason": "No email address"
            })
            continue

        send_result = send_candidate_email(
            candidate_name=outreach.candidate_name,
            candidate_email=outreach.candidate_email,
            jd_data=jd_data
        )

        if send_result["success"]:
            outreach.status = "EMAIL_SENT"
            outreach.email_sent_at = datetime.now(timezone.utc)
            outreach.updated_at = datetime.now(timezone.utc)
            outreach.last_error = None
            results["sent"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_email": outreach.candidate_email,
                "status": "EMAIL_SENT"
            })
        else:
            outreach.retry_count = (outreach.retry_count or 0) + 1
            outreach.last_error = send_result["error"]
            outreach.updated_at = datetime.now(timezone.utc)
            results["failed"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_email": outreach.candidate_email,
                "status": "FAILED",
                "error": send_result["error"]
            })

    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed after email send: {e}")

    return results


# ─────────────────────────────────────────────
# Public API: Bulk Reminder Emails
# ─────────────────────────────────────────────
def send_bulk_reminder_emails(
    db_session,
    outreach_records: list,
    jd_data: Dict
) -> Dict:
    """
    Send reminder emails to candidates with status EMAIL_SENT (no response yet).
    Uses dynamic template — no AI.
    Updates status to REMINDER_SENT on success.

    Returns:
        Dict with summary of results
    """
    results = {
        "total": len(outreach_records),
        "sent": 0,
        "failed": 0,
        "skipped": 0,
        "details": []
    }

    for outreach in outreach_records:
        if not outreach.candidate_email:
            results["skipped"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "status": "SKIPPED",
                "reason": "No email address"
            })
            continue

        send_result = send_reminder_email(
            candidate_name=outreach.candidate_name,
            candidate_email=outreach.candidate_email,
            jd_data=jd_data
        )

        if send_result["success"]:
            outreach.status = "REMINDER_SENT"
            outreach.reminder_sent_at = datetime.now(timezone.utc)
            outreach.updated_at = datetime.now(timezone.utc)
            outreach.last_error = None
            results["sent"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_email": outreach.candidate_email,
                "status": "REMINDER_SENT"
            })
        else:
            outreach.retry_count = (outreach.retry_count or 0) + 1
            outreach.last_error = send_result["error"]
            outreach.updated_at = datetime.now(timezone.utc)
            results["failed"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_email": outreach.candidate_email,
                "status": "FAILED",
                "error": send_result["error"]
            })

    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed after reminder send: {e}")

    return results