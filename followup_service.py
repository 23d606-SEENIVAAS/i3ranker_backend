# followup_service.py
"""
Follow-Up Escalation Service for AI Resume Ranker
Handles the automated escalation pipeline:
  1. Check email replies (IMAP)
  2. Make automated voice calls (Twilio Voice)
  3. Send reminder emails after candidate confirms interest
  4. Auto-escalate based on time thresholds
"""

import os
import imaplib
import email as email_lib
from datetime import datetime, timezone, timedelta
from typing import Dict, List, Optional
from pathlib import Path
from dotenv import load_dotenv
from twilio.twiml.voice_response import VoiceResponse, Gather

load_dotenv()

# ─────────────────────────────────────────────
# Configuration
# ─────────────────────────────────────────────
IMAP_HOST = os.getenv("IMAP_HOST", "imap.gmail.com")
IMAP_PORT = int(os.getenv("IMAP_PORT", 993))
IMAP_USER = os.getenv("IMAP_USER", "")
IMAP_PASSWORD = os.getenv("IMAP_PASSWORD", "")

TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID", "")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN", "")
TWILIO_PHONE_NUMBER = os.getenv("TWILIO_PHONE_NUMBER", "")
TWILIO_WHATSAPP_NUMBER = os.getenv("TWILIO_WHATSAPP_NUMBER", "whatsapp:+14155238886")

ESCALATION_EMAIL_WAIT_HOURS = int(os.getenv("ESCALATION_EMAIL_WAIT_HOURS", 24))
ESCALATION_EMAIL_WAIT_MINUTES = int(os.getenv("ESCALATION_EMAIL_WAIT_MINUTES", 0))
CALL_RETRY_WAIT_MINUTES = int(os.getenv("CALL_RETRY_WAIT_MINUTES", 30))
REMINDER_CLOSE_HOURS = int(os.getenv("REMINDER_CLOSE_HOURS", 24))

WEBHOOK_BASE_URL = os.getenv("WEBHOOK_BASE_URL", "")  # ngrok URL for Twilio callbacks

# IST timezone (UTC+5:30)
IST = timezone(timedelta(hours=5, minutes=30))

# Directory for storing generated voice files
VOICE_FILES_DIR = os.path.join(os.path.dirname(__file__), "voice_files")
os.makedirs(VOICE_FILES_DIR, exist_ok=True)


# ═══════════════════════════════════════════════
# 1. EMAIL REPLY CHECKER (IMAP)
# ═══════════════════════════════════════════════

def check_email_replies(
    db_session,
    openai_client,
    outreach_records: list
) -> Dict:
    """
    Check inbox via IMAP for replies from candidates.
    For each reply found, extract availability text using GPT and update the outreach record.

    Args:
        db_session: SQLAlchemy session
        openai_client: OpenAI client for extracting availability from reply text
        outreach_records: List of CandidateOutreach records with status in (EMAIL_SENT, REMINDER_SENT, WHATSAPP_SENT)

    Returns:
        Dict with summary of results
    """
    results = {
        "total_checked": len(outreach_records),
        "replies_found": 0,
        "no_reply": 0,
        "errors": 0,
        "details": []
    }

    if not IMAP_USER or not IMAP_PASSWORD:
        return {
            **results,
            "error": "IMAP credentials not configured. Set IMAP_USER and IMAP_PASSWORD in .env"
        }

    # Build lookup: candidate_email -> outreach record
    email_lookup = {}
    for record in outreach_records:
        if record.candidate_email:
            email_lookup[record.candidate_email.lower().strip()] = record

    if not email_lookup:
        return {**results, "error": "No candidates with email addresses to check"}

    try:
        # Connect to IMAP
        mail = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
        mail.login(IMAP_USER, IMAP_PASSWORD)
        mail.select("INBOX")

        try:
            for candidate_email, outreach in email_lookup.items():
                try:
                    # Search for emails from this candidate
                    search_query = f'(FROM "{candidate_email}")'
                    status, message_ids = mail.search(None, search_query)

                    if status != "OK" or not message_ids[0]:
                        results["no_reply"] += 1
                        results["details"].append({
                            "outreach_id": outreach.outreach_id,
                            "candidate_name": outreach.candidate_name,
                            "candidate_email": candidate_email,
                            "status": "NO_REPLY"
                        })
                        continue

                    # Get the latest email from this candidate
                    latest_id = message_ids[0].split()[-1]
                    status, msg_data = mail.fetch(latest_id, "(RFC822)")

                    if status != "OK":
                        results["no_reply"] += 1
                        continue

                    # Parse the email
                    msg = email_lib.message_from_bytes(msg_data[0][1])
                    email_date = email_lib.utils.parsedate_to_datetime(msg["Date"])

                    # Only consider replies that came AFTER we sent our email
                    sent_time = outreach.email_sent_at or outreach.created_at
                    if sent_time and email_date.replace(tzinfo=None) < sent_time.replace(tzinfo=None):
                        results["no_reply"] += 1
                        results["details"].append({
                            "outreach_id": outreach.outreach_id,
                            "candidate_name": outreach.candidate_name,
                            "candidate_email": candidate_email,
                            "status": "NO_REPLY",
                            "reason": "Email found but dated before our outreach"
                        })
                        continue

                    # Extract email body text
                    reply_text = _extract_email_body(msg)

                    if reply_text:
                        # Use GPT to extract availability from the reply
                        availability = _extract_availability_with_ai(openai_client, reply_text)

                        outreach.status = "RESPONDED"
                        outreach.responded_at = datetime.now(IST)
                        outreach.response_channel = "EMAIL"
                        outreach.availability_text = availability or reply_text[:500]
                        outreach.updated_at = datetime.now(IST)

                        results["replies_found"] += 1
                        results["details"].append({
                            "outreach_id": outreach.outreach_id,
                            "candidate_name": outreach.candidate_name,
                            "candidate_email": candidate_email,
                            "status": "RESPONDED",
                            "availability": availability,
                            "reply_received_at": email_date.isoformat()
                        })
                    else:
                        results["no_reply"] += 1

                except Exception as e:
                    results["errors"] += 1
                    results["details"].append({
                        "outreach_id": outreach.outreach_id,
                        "candidate_name": outreach.candidate_name,
                        "error": str(e)
                    })
        finally:
            # ✅ FIX: Always logout even if an error occurs mid-loop
            try:
                mail.logout()
            except Exception as logout_err:
                print(f"IMAP logout failed (non-critical): {logout_err}")

        # Commit all status updates
        try:
            db_session.commit()
        except Exception as e:
            db_session.rollback()
            print(f"DB commit failed after reply check: {e}")

    except imaplib.IMAP4.error as e:
        results["error"] = f"IMAP connection failed: {str(e)}"
    except Exception as e:
        results["error"] = f"Reply check failed: {str(e)}"

    return results


def _extract_email_body(msg) -> str:
    """Extract plain text body from an email message."""
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            if content_type == "text/plain":
                try:
                    body = part.get_payload(decode=True).decode("utf-8", errors="replace")
                    break
                except Exception:
                    pass
    else:
        try:
            body = msg.get_payload(decode=True).decode("utf-8", errors="replace")
        except Exception:
            pass
    return body.strip()


def _extract_availability_with_ai(openai_client, reply_text: str) -> Optional[str]:
    """Use GPT to extract candidate availability from their email reply."""
    prompt = f"""
You are an HR assistant. A candidate replied to a job outreach email.
Extract their availability or preferred time for scheduling an interview.

If they mention specific dates, times, or time slots, extract and summarize them clearly.
If they express general interest without specific times, note that.
If they decline, note that clearly.

Keep your response under 100 words. Be precise and structured.

CANDIDATE'S REPLY:
{reply_text[:2000]}
"""

    try:
        response = openai_client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        print(f"Availability extraction failed: {e}")
        return None


# ═══════════════════════════════════════════════
# 2. AI VOICE GENERATION (OpenAI TTS)
# ═══════════════════════════════════════════════

def generate_voice_message(
    openai_client,
    candidate_name: str,
    job_title: str,
    job_role: str
) -> Dict:
    """
    Generate an AI voice message using OpenAI TTS.
    The voice asks the candidate about their availability for an interview.

    Returns:
        Dict with 'success', 'file_path', and 'error'
    """
    # Create the script for the voice message
    script = (
        f"Hello {candidate_name}. This is a message from the HR team regarding "
        f"the {job_role} position for {job_title}. "
        f"We reached out to you earlier via email about this exciting opportunity "
        f"and we're very interested in speaking with you. "
        f"Could you please let us know your available time slots for a brief interview? "
        f"You can reply to our email or WhatsApp message with your preferred dates and times. "
        f"We look forward to hearing from you. Thank you!"
    )

    # Generate unique filename
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = "".join(c if c.isalnum() else "_" for c in candidate_name)
    filename = f"voice_{safe_name}_{timestamp}.mp3"
    file_path = os.path.join(VOICE_FILES_DIR, filename)

    try:
        response = openai_client.audio.speech.create(
            model="tts-1",
            voice="nova",  # Professional, warm voice
            input=script
        )

        # Save the audio file
        response.stream_to_file(file_path)

        print(f"✅ Voice message generated: {file_path}")
        return {
            "success": True,
            "file_path": file_path,
            "script": script,
            "error": None
        }

    except Exception as e:
        error_msg = f"Voice generation failed: {str(e)}"
        print(f"❌ {error_msg}")
        return {
            "success": False,
            "file_path": None,
            "script": script,
            "error": error_msg
        }


# ═══════════════════════════════════════════════
# 3. WHATSAPP SENDER (Twilio)
# ═══════════════════════════════════════════════

def _get_twilio_client():
    """Get Twilio client instance."""
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN:
        return None
    try:
        from twilio.rest import Client
        return Client(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN)
    except ImportError:
        print("❌ Twilio package not installed. Run: pip install twilio")
        return None
    except Exception as e:
        print(f"❌ Twilio client init failed: {e}")
        return None


def send_whatsapp_message(
    candidate_name: str,
    candidate_phone: str,
    job_title: str,
    job_role: str,
    voice_file_url: Optional[str] = None
) -> Dict:
    """
    Send a WhatsApp message to a candidate with optional voice note attachment.

    Args:
        candidate_name: Candidate's name
        candidate_phone: Candidate's phone number (with country code, e.g., +91XXXXXXXXXX)
        job_title: Job title
        job_role: Job role
        voice_file_url: Optional public URL to the voice file for media attachment

    Returns:
        Dict with 'success', 'message_sid', and 'error'
    """
    twilio_client = _get_twilio_client()
    if not twilio_client:
        return {
            "success": False,
            "message_sid": None,
            "error": "Twilio not configured. Set TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN in .env"
        }

    if not candidate_phone:
        return {
            "success": False,
            "message_sid": None,
            "error": "No phone number provided"
        }

    # Format phone number for WhatsApp
    phone = candidate_phone.strip()
    if not phone.startswith("+"):
        # Assume Indian number if no country code
        phone = f"+91{phone.lstrip('0')}"

    whatsapp_to = f"whatsapp:{phone}"

    # Compose message
    message_body = (
        f"👋 Hello *{candidate_name}*!\n\n"
        f"We recently reached out to you via email regarding an exciting "
        f"*{job_role}* opportunity for *{job_title}*.\n\n"
        f"We're very interested in speaking with you! Could you please share "
        f"your available time slots for a brief interview?\n\n"
        f"Simply reply to this message with your preferred dates and times. 📅\n\n"
        f"Best regards,\n"
        f"_HR Team - AIVORY_"
    )

    try:
        # Send text message first
        text_message = twilio_client.messages.create(
            body=message_body,
            from_=TWILIO_WHATSAPP_NUMBER,
            to=whatsapp_to
        )
        print(f"✅ WhatsApp text sent to {phone} (SID: {text_message.sid})")

        voice_sid = None
        # Send voice note as a separate message (so both text + audio are visible)
        if voice_file_url:
            import time
            time.sleep(1)  # Small delay to ensure correct message order
            voice_message = twilio_client.messages.create(
                body="🎙️ Listen to our voice message:",
                media_url=[voice_file_url],
                from_=TWILIO_WHATSAPP_NUMBER,
                to=whatsapp_to
            )
            voice_sid = voice_message.sid
            print(f"✅ WhatsApp voice note sent to {phone} (SID: {voice_sid})")

        return {
            "success": True,
            "message_sid": text_message.sid,
            "voice_message_sid": voice_sid,
            "error": None
        }

    except Exception as e:
        error_msg = f"WhatsApp send failed: {str(e)}"
        print(f"❌ {error_msg}")
        return {
            "success": False,
            "message_sid": None,
            "error": error_msg
        }


def send_whatsapp_with_voice(
    openai_client,
    candidate_name: str,
    candidate_phone: str,
    job_title: str,
    job_role: str,
    voice_file_url: Optional[str] = None
) -> Dict:
    """
    High-level function: Generate AI voice message, then send WhatsApp with the voice attached.

    Returns:
        Dict with combined results of voice generation and WhatsApp send
    """
    # Step 1: Generate AI voice message
    voice_result = generate_voice_message(
        openai_client=openai_client,
        candidate_name=candidate_name,
        job_title=job_title,
        job_role=job_role
    )

    # Step 2: Build public URL for the voice file
    # If no explicit URL provided, auto-construct from WEBHOOK_BASE_URL + filename
    if not voice_file_url and voice_result.get("success") and voice_result.get("file_path") and WEBHOOK_BASE_URL:
        filename = os.path.basename(voice_result["file_path"])
        voice_file_url = f"{WEBHOOK_BASE_URL}/api/v1/voice-files/{filename}"
        print(f"🔗 Voice file URL: {voice_file_url}")

    # Step 3: Send WhatsApp message with voice attachment
    whatsapp_result = send_whatsapp_message(
        candidate_name=candidate_name,
        candidate_phone=candidate_phone,
        job_title=job_title,
        job_role=job_role,
        voice_file_url=voice_file_url
    )

    return {
        "voice_generation": voice_result,
        "whatsapp_send": whatsapp_result,
        "overall_success": whatsapp_result["success"],
        "voice_file_path": voice_result.get("file_path"),
        "voice_file_url": voice_file_url
    }


# ═══════════════════════════════════════════════
# 4. AUTOMATED VOICE CALL (Twilio Voice)
# ═══════════════════════════════════════════════

def make_automated_call(
    db_session,
    outreach,
    openai_client,
    candidate_name: str,
    candidate_phone: str,
    job_title: str,
    job_role: str,
    base_url: str = ""
) -> Dict:
    """
    Make an automated phone call to a candidate using Twilio Voice.
    Plays an AI-generated message and optionally collects keypad input.

    Args:
        openai_client: OpenAI client for voice generation
        candidate_name: Candidate's name
        candidate_phone: Phone number with country code
        job_title: Job title
        job_role: Job role
        base_url: Base URL of your FastAPI server (for TwiML callback)

    Returns:
        Dict with 'success', 'call_sid', and 'error'
    """
    twilio_client = _get_twilio_client()
    if not twilio_client:
        return {
            "success": False,
            "call_sid": None,
            "error": "Twilio not configured. Set TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN in .env"
        }

    if not candidate_phone:
        return {
            "success": False,
            "call_sid": None,
            "error": "No phone number provided"
        }

    # Format phone number
    phone = candidate_phone.strip()
    if not phone.startswith("+"):
        phone = f"+91{phone.lstrip('0')}"

    # Step 1: Generate voice file
    voice_result = generate_voice_message(
        openai_client=openai_client,
        candidate_name=candidate_name,
        job_title=job_title,
        job_role=job_role
    )

    try:
        # Step 2: Build TwiML for the call
        # Option A: Use inline TwiML with <Say> (Twilio's own TTS)
        # Option B: Use <Play> with a URL to our generated voice file
        # We use Option A (Twilio TTS) as it doesn't need a public file server

        twiml_script = (
            f"Hello {candidate_name}. This is a call from the HR team regarding "
            f"the {job_role} position for {job_title}. "
            f"We reached out to you earlier via email and WhatsApp about this opportunity "
            f"and we would love to speak with you. "
            f"Please press 1 if you are interested, or press 2 to decline. "
            f"You can also call us back or reply to our email with your available time slots. "
            f"Thank you for your time!"
        )


        response = VoiceResponse()
        # action URL tells Twilio where to send the DTMF digits
        voice_webhook_url = f"{WEBHOOK_BASE_URL}/api/v1/webhook/voice" if WEBHOOK_BASE_URL else ""
        gather = Gather(num_digits=1, timeout=10, action=voice_webhook_url, method="POST") if voice_webhook_url else Gather(num_digits=1, timeout=10)
        gather.say(twiml_script, voice="Polly.Joanna", language="en-US")
        response.append(gather)
        # If no input, repeat the message once
        response.say(
            "We did not receive any input. We will try reaching you again. Goodbye!",
            voice="Polly.Joanna",
            language="en-US"
        )

                # Step 3: Make the call
        call = twilio_client.calls.create(
            twiml=str(response),
            to=phone,
            from_=TWILIO_PHONE_NUMBER
        )

        # -------- STORE TWILIO CALL SID (CRITICAL) --------
        # This links the phone call to the CandidateOutreach row
        outreach.call_sid = call.sid
        outreach.call_attempted_at = datetime.now(IST)

        try:
            db_session.commit()
            print("Stored Call SID in DB:", call.sid)
        except Exception as e:
            db_session.rollback()
            print("Failed storing Call SID:", e)
        # --------------------------------------------------

        print(f"✅ Call initiated to {phone} (SID: {call.sid})")

        return {
            "success": True,
            "call_sid": call.sid,
            "voice_file_path": voice_result.get("file_path"),
            "error": None
        }

    except Exception as e:
        error_msg = f"Call failed: {str(e)}"
        print(f"❌ {error_msg}")

        return {
            "success": False,
            "call_sid": None,
            "error": error_msg
        }
# ═══════════════════════════════════════════════
# 5. BULK OPERATIONS
# ═══════════════════════════════════════════════

def send_bulk_whatsapp(
    db_session,
    openai_client,
    outreach_records: list,
    jd_data: Dict
) -> Dict:
    """
    Send WhatsApp messages + AI voice notes to all candidates in the list.
    Updates CandidateOutreach status to WHATSAPP_SENT on success.
    """
    results = {
        "total": len(outreach_records),
        "sent": 0,
        "failed": 0,
        "skipped": 0,
        "details": []
    }

    for outreach in outreach_records:
        if not outreach.candidate_phone:
            outreach.last_error = "No phone number available"
            outreach.updated_at = datetime.now(IST)
            results["skipped"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "status": "SKIPPED",
                "reason": "No phone number"
            })
            continue

        wa_result = send_whatsapp_with_voice(
            openai_client=openai_client,
            candidate_name=outreach.candidate_name,
            candidate_phone=outreach.candidate_phone,
            job_title=jd_data.get("title", ""),
            job_role=jd_data.get("role", "")
        )

        if wa_result["overall_success"]:
            outreach.status = "WHATSAPP_SENT"
            outreach.whatsapp_sent_at = datetime.now(IST)
            outreach.escalation_level = 2
            outreach.voice_file_url = wa_result.get("voice_file_path")
            outreach.updated_at = datetime.now(IST)
            outreach.last_error = None
            results["sent"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_phone": outreach.candidate_phone,
                "status": "WHATSAPP_SENT",
                "message_sid": wa_result["whatsapp_send"].get("message_sid")
            })
        else:
            outreach.retry_count = (outreach.retry_count or 0) + 1
            outreach.last_error = wa_result["whatsapp_send"].get("error")
            outreach.updated_at = datetime.now(IST)
            results["failed"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_phone": outreach.candidate_phone,
                "status": "FAILED",
                "error": wa_result["whatsapp_send"].get("error")
            })

    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed after WhatsApp send: {e}")

    return results


def make_bulk_calls(
    db_session,
    openai_client,
    outreach_records: list,
    jd_data: Dict
) -> Dict:
    """
    Make automated calls to all candidates in the list.
    Updates CandidateOutreach status to VOICE_SENT on success.
    """
    results = {
        "total": len(outreach_records),
        "called": 0,
        "failed": 0,
        "skipped": 0,
        "details": []
    }

    for outreach in outreach_records:
        if not outreach.candidate_phone:
            results["skipped"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "status": "SKIPPED",
                "reason": "No phone number"
            })
            continue

        call_result = make_automated_call(
            db_session=db_session,
            outreach=outreach,
            openai_client=openai_client,
            candidate_name=outreach.candidate_name,
            candidate_phone=outreach.candidate_phone,
            job_title=jd_data.get("title", ""),
            job_role=jd_data.get("role", "")
        )

        if call_result["success"]:
            outreach.status = "VOICE_SENT"
            outreach.voice_sent_at = datetime.now(IST)
            outreach.call_attempted_at = datetime.now(IST)
            outreach.escalation_level = 3
            outreach.voice_file_url = call_result.get("voice_file_path")
            outreach.updated_at = datetime.now(IST)
            outreach.last_error = None
            results["called"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_phone": outreach.candidate_phone,
                "status": "VOICE_SENT",
                "call_sid": call_result.get("call_sid")
            })
        else:
            outreach.retry_count = (outreach.retry_count or 0) + 1
            outreach.last_error = call_result.get("error")
            outreach.updated_at = datetime.now(IST)
            results["failed"] += 1
            results["details"].append({
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "candidate_phone": outreach.candidate_phone,
                "status": "FAILED",
                "error": call_result.get("error")
            })

    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed after calls: {e}")

    return results


# ═══════════════════════════════════════════════
# 6. AUTO-ESCALATION ENGINE (Email → Reminder Email + Call)
# ═══════════════════════════════════════════════

def check_and_escalate(
    db_session,
    openai_client,
    outreach_model,
    jd_model
) -> Dict:
    """
    Main escalation engine. New flow:
      1. Check for email replies from EMAIL_SENT / CALL_SENT / REMINDER_SENT candidates
      2. If no reply after ESCALATION_EMAIL_WAIT_HOURS:
         → Make automated call only → Status becomes CALL_SENT
         → Reminder email is sent later via webhook when candidate presses 1

    Args:
        db_session: SQLAlchemy session
        openai_client: OpenAI client
        outreach_model: CandidateOutreach model class
        jd_model: JobDescriptions model class

    Returns:
        Dict with escalation summary
    """
    from mail_service import send_reminder_email

    now = datetime.now(IST)
    results = {
        "timestamp": now.isoformat(),
        "email_replies_found": 0,
        "reminders_sent": 0,
        "calls_made": 0,
        "errors": 0,
        "details": []
    }

    # ─── Phase 1: Check email replies for all active candidates ───
    active_candidates = db_session.query(outreach_model).filter(
        outreach_model.status.in_(["EMAIL_SENT", "CALL_SENT", "REMINDER_SENT"])
    ).all()

    if active_candidates:
        reply_results = check_email_replies(
            db_session=db_session,
            openai_client=openai_client,
            outreach_records=active_candidates
        )
        results["email_replies_found"] = reply_results.get("replies_found", 0)

    # ─── Phase 2: Send reminder email + call if wait period expired ───
    # Only target EMAIL_SENT (not yet reminded), wait threshold elapsed
    email_wait_threshold = now - timedelta(hours=ESCALATION_EMAIL_WAIT_HOURS, minutes=ESCALATION_EMAIL_WAIT_MINUTES)
    print(f"\n⏱️ Email wait: {ESCALATION_EMAIL_WAIT_HOURS}h {ESCALATION_EMAIL_WAIT_MINUTES}m | Threshold: {email_wait_threshold.strftime('%Y-%m-%d %H:%M:%S IST')}")

    stale_candidates = db_session.query(outreach_model).filter(
        outreach_model.status == "EMAIL_SENT",
        outreach_model.email_sent_at < email_wait_threshold,
        outreach_model.candidate_phone != None  # must have phone to call
    ).all()

    if stale_candidates:
        # Build JD cache
        jd_cache = {}
        for outreach in stale_candidates:
            if outreach.jd_id not in jd_cache:
                jd = db_session.query(jd_model).filter_by(jd_id=outreach.jd_id).first()
                if jd:
                    jd_cache[outreach.jd_id] = {
                        "title": jd.title,
                        "role": jd.role,
                        "location": getattr(jd, "location", ""),
                        "domain": getattr(jd, "domain", ""),
                    }

        for outreach in stale_candidates:
            jd_data = jd_cache.get(outreach.jd_id, {})
            candidate_detail = {
                "outreach_id": outreach.outreach_id,
                "candidate_name": outreach.candidate_name,
                "call_made": False,
                "errors": []
            }

            # ── Make Automated Call (reminder email sent later via webhook) ──
            if outreach.candidate_phone:
                try:
                    call_result = make_automated_call(
                        db_session=db_session,
                        outreach=outreach,
                        openai_client=openai_client,
                        candidate_name=outreach.candidate_name,
                        candidate_phone=outreach.candidate_phone,
                        job_title=jd_data.get("title", ""),
                        job_role=jd_data.get("role", "")
                    )
                    if call_result.get("success"):
                        outreach.status = "CALL_SENT"
                        outreach.call_attempted_at = now
                        outreach.escalation_level = 2
                        outreach.updated_at = now
                        results["calls_made"] += 1
                        candidate_detail["call_made"] = True
                        candidate_detail["call_sid"] = call_result.get("call_sid")
                        print(f"✅ Automated call made to {outreach.candidate_name}")
                    else:
                        candidate_detail["errors"].append(f"Call failed: {call_result.get('error')}")
                except Exception as e:
                    candidate_detail["errors"].append(f"Call exception: {str(e)}")
            else:
                candidate_detail["errors"].append("No phone number for call — skipped")

            if candidate_detail["errors"]:
                results["errors"] += 1

            results["details"].append(candidate_detail)
            
    # ── Handle CALL_SENT candidates who didn't answer/respond ──
    call_cutoff = now - timedelta(minutes=CALL_RETRY_WAIT_MINUTES)
    print(f"📞 Call retry cutoff: {CALL_RETRY_WAIT_MINUTES}m | Threshold: {call_cutoff.strftime('%Y-%m-%d %H:%M:%S IST')}")

    stale_calls = db_session.query(outreach_model).filter(
        outreach_model.status == "CALL_SENT",
        outreach_model.call_attempted_at != None,
        outreach_model.call_attempted_at <= call_cutoff
    ).all()

    for outreach in stale_calls:
        if (outreach.retry_count or 0) < 1:
            # Retry the call once before closing
            jd = db_session.query(jd_model).filter_by(jd_id=outreach.jd_id).first()
            jd_data = {"title": jd.title if jd else "", "role": jd.role if jd else ""}
            call_result = make_automated_call(
                db_session=db_session,
                outreach=outreach,
                openai_client=openai_client,
                candidate_name=outreach.candidate_name,
                candidate_phone=outreach.candidate_phone,
                job_title=jd_data["title"],
                job_role=jd_data["role"]
            )
            if call_result.get("success"):
                outreach.retry_count = (outreach.retry_count or 0) + 1
                outreach.call_attempted_at = now  # reset timer for next check
                outreach.updated_at = now
                results["calls_made"] += 1
                print(f"🔁 Retry call made to {outreach.candidate_name}")
            else:
                outreach.status = "CLOSED"
                outreach.updated_at = now
                results["auto_closed"] = results.get("auto_closed", 0) + 1
                print(f"🔒 Auto-closed {outreach.candidate_name} — retry call also failed")
        else:
            # Already retried once — close it
            outreach.status = "CLOSED"
            outreach.updated_at = now
            results["auto_closed"] = results.get("auto_closed", 0) + 1
            print(f"🔒 Auto-closed {outreach.candidate_name} — no response after retry call")

    # ── Auto-close candidates who got reminder email but never responded ──
    reminder_cutoff = now - timedelta(hours=REMINDER_CLOSE_HOURS)
    print(f"📩 Reminder close cutoff: {REMINDER_CLOSE_HOURS}h | Threshold: {reminder_cutoff.strftime('%Y-%m-%d %H:%M:%S IST')}")

    stale_reminders = db_session.query(outreach_model).filter(
        outreach_model.status == "REMINDER_SENT",
        outreach_model.reminder_sent_at != None,
        outreach_model.reminder_sent_at <= reminder_cutoff
    ).all()

    for outreach in stale_reminders:
        outreach.status = "CLOSED"
        outreach.updated_at = now
        results["auto_closed"] = results.get("auto_closed", 0) + 1
        print(f"🔒 Auto-closed {outreach.candidate_name} — no response 24hrs after reminder")

    # Commit all changes
    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed during escalation: {e}")
        results["errors"] += 1

    return results



# ═══════════════════════════════════════════════
# 7. WEBHOOK HANDLERS (Receive WhatsApp & Call Responses)
# ═══════════════════════════════════════════════

def handle_whatsapp_reply(
    db_session,
    openai_client,
    outreach_model,
    from_number: str,
    message_body: str
) -> Dict:
    """
    Process an incoming WhatsApp reply from a candidate.
    Matches the sender's phone to a CandidateOutreach record,
    extracts availability using GPT, and updates the record.

    Args:
        db_session: SQLAlchemy session
        openai_client: OpenAI client for availability extraction
        outreach_model: CandidateOutreach model class
        from_number: Sender's phone number (e.g., 'whatsapp:+919876543210')
        message_body: Text content of the WhatsApp reply

    Returns:
        Dict with processing result
    """
    # Clean the phone number — strip 'whatsapp:' prefix
    clean_phone = from_number.replace("whatsapp:", "").strip()

    # Also try without country code prefix for matching
    phone_variants = [clean_phone]
    if clean_phone.startswith("+91"):
        phone_variants.append(clean_phone[3:])  # without +91
        phone_variants.append("0" + clean_phone[3:])  # with leading 0
    elif clean_phone.startswith("+"):
        phone_variants.append(clean_phone[1:])  # without +

    # Find matching outreach record by phone number
    outreach = None
    for phone_var in phone_variants:
        outreach = db_session.query(outreach_model).filter(
            outreach_model.candidate_phone.like(f"%{phone_var[-10:]}%"),
            outreach_model.status.in_(["WHATSAPP_SENT", "EMAIL_SENT", "REMINDER_SENT", "VOICE_SENT"])
        ).first()
        if outreach:
            break

    if not outreach:
        print(f"⚠️ No matching outreach record for phone: {clean_phone}")
        return {
            "matched": False,
            "error": f"No active outreach record found for phone: {clean_phone}",
            "reply_text": message_body
        }

    # Extract availability using GPT
    availability = _extract_availability_with_ai(openai_client, message_body)

    # Update the outreach record
    outreach.status = "RESPONDED"
    outreach.responded_at = datetime.now(IST)
    outreach.response_channel = "WHATSAPP"
    outreach.availability_text = availability or message_body[:500]
    outreach.updated_at = datetime.now(IST)

    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed for WhatsApp reply: {e}")
        return {
            "matched": True,
            "saved": False,
            "error": str(e)
        }

    print(f"✅ WhatsApp reply processed from {outreach.candidate_name}: {message_body[:100]}")
    return {
        "matched": True,
        "saved": True,
        "outreach_id": outreach.outreach_id,
        "candidate_name": outreach.candidate_name,
        "candidate_phone": clean_phone,
        "reply_text": message_body,
        "extracted_availability": availability,
        "new_status": "RESPONDED"
    }


def handle_call_response(
    db_session,
    outreach_model,
    from_number: str,
    digits: str
) -> Dict:
    """
    Process DTMF input from an automated call.
    Digit 1 = Interested, Digit 2 = Not interested.

    Args:
        db_session: SQLAlchemy session
        outreach_model: CandidateOutreach model class
        from_number: Caller's phone number
        digits: DTMF digits pressed by the candidate

    Returns:
        Dict with TwiML response text and processing result
    """
    clean_phone = from_number.strip()
    if clean_phone.startswith("+"):
        pass
    else:
        clean_phone = f"+{clean_phone}"

    # Find matching outreach record by candidate phone number
    # In the new flow, candidates are called while in EMAIL_SENT or REMINDER_SENT status
    outreach = db_session.query(outreach_model).filter(
        outreach_model.candidate_phone.like(f"%{clean_phone[-10:]}%"),
        outreach_model.status.in_(["EMAIL_SENT", "REMINDER_SENT"])
    ).first()

    if not outreach:
        return {
            "matched": False,
            "twiml_message": "Thank you for your response. Goodbye!",
            "error": f"No outreach record found for: {clean_phone}"
        }

    if digits == "1":
        # Candidate is interested
        outreach.status = "RESPONDED"
        outreach.responded_at = datetime.now(IST)
        outreach.response_channel = "VOICE"
        outreach.availability_text = "Candidate pressed 1 (INTERESTED) during automated call"
        outreach.updated_at = datetime.now(IST)
        twiml_msg = (
            "Thank you for your interest! Our HR team will reach out to you shortly "
            "to schedule the interview. Have a great day! Goodbye."
        )
    elif digits == "2":
        # Candidate is not interested
        outreach.status = "CLOSED"
        outreach.responded_at = datetime.now(IST)
        outreach.response_channel = "VOICE"
        outreach.availability_text = "Candidate pressed 2 (DECLINED) during automated call"
        outreach.updated_at = datetime.now(IST)
        twiml_msg = (
            "We understand. Thank you for letting us know. "
            "We wish you all the best. Goodbye!"
        )
    else:
        twiml_msg = "Sorry, we did not understand your input. Please try again later. Goodbye!"
        return {
            "matched": True,
            "twiml_message": twiml_msg,
            "digits": digits,
            "action": "UNKNOWN_INPUT"
        }

    try:
        db_session.commit()
    except Exception as e:
        db_session.rollback()
        print(f"DB commit failed for call response: {e}")

    print(f"✅ Call response from {outreach.candidate_name}: pressed {digits}")
    return {
        "matched": True,
        "twiml_message": twiml_msg,
        "outreach_id": outreach.outreach_id,
        "candidate_name": outreach.candidate_name,
        "digits": digits,
        "new_status": outreach.status
    }