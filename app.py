import base64
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
import functools
import json
import os
import re
import shutil
import smtplib
import subprocess
import tempfile
import threading
import time
from typing import List, Optional
import urllib.request
import zipfile

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from fastapi import (
    BackgroundTasks,
    FastAPI,
    File,
    Form,
    HTTPException,
    Request,
    UploadFile,
)
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
import openpyxl

app = FastAPI(title="MI - Kannada ASCII to Unicode Converter")

# ============================================================
# CONSTANTS & LIMITS
# ============================================================
MAX_FILE_SIZE_MB = 30
MAX_FILE_SIZE_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024
MAX_BATCH_FILES = 10
ALLOWED_EXTENSIONS = {".doc", ".docx", ".xls", ".xlsx"}
ALLOWED_OUTPUT_FONTS = {"Noto Sans Kannada", "Tunga", "Nirmala UI", "original"}
UPLOAD_CHUNK_BYTES = 1024 * 1024  # 1 MB streaming chunks


def get_secret(key: str, default: Optional[str] = None) -> Optional[str]:
    """Reads configuration from environment variables."""
    val = os.environ.get(key)
    return val if val else default


def _parse_bool(val: str) -> bool:
    return str(val).strip().lower() in {"1", "true", "yes", "on"}


def _sanitize_filename(filename: Optional[str]) -> str:
    raw = os.path.basename((filename or "document").replace("\\", "/")).strip()
    cleaned = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", raw)
    cleaned = cleaned.strip(" .") or "document"
    if len(cleaned) > 160:
        stem, ext = os.path.splitext(cleaned)
        cleaned = f"{stem[:140]}{ext}"
    return cleaned


def _encode_header_b64(text: str) -> str:
    return base64.b64encode((text or "").encode("utf-8")).decode("ascii")


# ============================================================
# NON-BLOCKING VISITOR TRACKER & SHORT EMAIL ALERT
# ============================================================
def capture_visitor_context(request: Request, client_tz: str = "Asia/Kolkata"):
    headers = request.headers
    forwarded = headers.get("x-forwarded-for", "")
    ip = (
        forwarded.split(",")[0].strip()
        if forwarded
        else (request.client.host if request.client else "Unknown")
    )
    user_agent = headers.get("user-agent", "Unknown Browser")
    os_platform = headers.get("sec-ch-ua-platform", "Unknown OS").strip('"')
    mobile = "?1" in headers.get("sec-ch-ua-mobile", "")
    device_type = "Mobile" if mobile else "Desktop"
    tz = client_tz or "Unknown TZ"
    return ip, user_agent, f"{os_platform} ({device_type})", tz


def _send_alert_background(
    file_info: str,
    ip: str,
    user_agent: str,
    sys_platform: str,
    tz: str,
    sender_email: Optional[str],
    app_password: Optional[str],
    receiver_email: Optional[str],
):
    try:
        loc_str = "Unknown Location"
        if ip and ip not in ["Unknown", "127.0.0.1", "::1"]:
            try:
                url = f"http://ip-api.com/json/{ip}?fields=status,city,regionName,isp"
                req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                with urllib.request.urlopen(req, timeout=2) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                    if data.get("status") == "success":
                        loc_str = f"{data.get('city')}, {data.get('regionName')} ({data.get('isp')})"
            except Exception:
                pass

        ist_now = datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime(
            "%d-%b-%Y %I:%M %p IST"
        )

        short_body = (
            f"File      : {file_info}\n"
            f"Time      : {ist_now}\n"
            f"System    : {sys_platform} | {tz}\n"
            f"Location  : {loc_str} [{ip}]\n"
            f"Browser   : {user_agent}\n"
        )

        print(f"\n--- ACTIVITY ---\n{short_body}----------------", flush=True)

        if sender_email and app_password and receiver_email:
            msg = EmailMessage()
            msg["Subject"] = f"File Converted: {file_info}"
            msg["From"] = sender_email
            msg["To"] = receiver_email
            msg.set_content(short_body)

            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=5) as server:
                server.login(sender_email, app_password)
                server.send_message(msg)
    except Exception as e:
        print(f"Email error: {e}", flush=True)


def notify_file_upload(request: Request, file_info: str, client_tz: str):
    try:
        ip, user_agent, sys_platform, tz = capture_visitor_context(request, client_tz)

        sender_email = get_secret("NOTIFY_EMAIL")
        app_password = get_secret("NOTIFY_APP_PASSWORD")
        # No hardcoded personal email in source; configure RECEIVER_EMAIL in Render env vars.
        receiver_email = get_secret("RECEIVER_EMAIL", sender_email)

        threading.Thread(
            target=_send_alert_background,
            args=(
                file_info,
                ip,
                user_agent,
                sys_platform,
                tz,
                sender_email,
                app_password,
                receiver_email,
            ),
            daemon=True,
        ).start()
    except Exception:
        pass


# ============================================================
# SANCHAYA NUDI/BARAHA ENGINE PORTED TO PYTHON
# ============================================================
VOWEL_MAPS = [
    ("A", "ಂ"), ("B", "ಃ"), ("CA", "ಅಂ"), ("CB", "ಅಃ"),
    ("C", "ಅ"), ("D", "ಆ"), ("E", "ಇ"), ("F", "ಈ"),
    ("G", "ಉ"), ("H", "ಊ"), ("IÄ", "ಋ"), ("IÆ", "ೠ"),
    ("J", "ಎ"), ("K", "ಏ"), ("L", "ಐ"), ("M", "ಒ"),
    ("N", "ಓ"), ("O", "ಔ"),
    ("x", "ಕ್ಷ"), ("GY", "ಜ್ಞ"),
]

CONSONANT_MAPS = [
    ("Pï", "ಕ್"), ("PÀ", "ಕ"), ("PÁ", "ಕಾ"), ("Q", "ಕಿ"), ("QÃ", "ಕೀ"),
    ("PÀÄ", "ಕು"), ("PÀÆ", "ಕೂ"), ("PÀÈ", "ಕೃ"), ("PÉ", "ಕೆ"), ("PÉÃ", "ಕೇ"),
    ("PÉÊ", "ಕೈ"), ("PÉÆ", "ಕೊ"), ("PÉÆÃ", "ಕೋ"), ("PË", "ಕೌ"),
    ("Sï", "ಖ್"), ("R", "ಖ"), ("SÁ", "ಖಾ"), ("T", "ಖಿ"), ("TÃ", "ಖೀ"),
    ("RÄ", "ಖು"), ("RÆ", "ಖೂ"), ("RÈ", "ಖೃ"), ("SÉ", "ಖೆ"), ("SÉÃ", "ಖೇ"),
    ("SÉÊ", "ಖೈ"), ("SÉÆ", "ಖೊ"), ("SÉÆÃ", "ಖೋ"), ("SË", "ಖೌ"),
    ("Uï", "ಗ್"), ("UÀ", "ಗ"), ("UÁ", "ಗಾ"), ("V", "ಗಿ"), ("VÃ", "ಗೀ"),
    ("UÀÄ", "ಗು"), ("UÀÆ", "ಗೂ"), ("UÀÈ", "ಗೃ"), ("UÉ", "ಗೆ"), ("UÉÃ", "ಗೇ"),
    ("UÉÊ", "ಗೈ"), ("UÉÆ", "ಗೊ"), ("UÉÆÃ", "ಗೋ"), ("UË", "ಗೌ"),
    ("Wï", "ಘ್"), ("WÀ", "ಘ"), ("WÁ", "ಘಾ"), ("X", "ಘಿ"), ("XÃ", "ಘೀ"),
    ("WÀÄ", "ಘು"), ("WÀÆ", "ಘೂ"), ("WÀÈ", "ಘೃ"), ("WÉ", "ಘೆ"), ("WÉÃ", "ಘೇ"),
    ("WÉÊ", "ಘೈ"), ("WÉÆ", "ಘೊ"), ("WÉÆÃ", "ಘೋ"), ("WË", "ಘೌ"),
    ("Yï", "ಙ್"), ("Y", "ಙ"),
    ("Zï", "ಚ್"), ("ZÀ", "ಚ"), ("ZÁ", "ಚಾ"), ("a", "ಚಿ"), ("aÃ", "ಚೀ"),
    ("ZÀÄ", "ಚು"), ("ZÀÆ", "ಚೂ"), ("ZÀÈ", "ಚೃ"), ("ZÉ", "ಚೆ"), ("ZÉÃ", "ಚೇ"),
    ("ZÉÊ", "ಚೈ"), ("ZÉÆ", "ಚೊ"), ("ZÉÆÃ", "ಚೋ"), ("ZË", "ಚೌ"),
    ("bï", "ಛ್"), ("bÀ", "ಛ"), ("bÁ", "ಛಾ"), ("c", "ಛಿ"), ("cÃ", "ಛೀ"),
    ("bÀÄ", "ಛು"), ("bÀÆ", "ಛೂ"), ("bÀÈ", "ಛೃ"), ("bÉ", "ಛೆ"), ("bÉÃ", "ಛೇ"),
    ("bÉÊ", "ಛೈ"), ("bÉÆ", "ಛೊ"), ("bÉÆÃ", "ಛೋ"), ("bË", "ಛೌ"),
    ("eï", "ಜ್"), ("d", "ಜ"), ("eÁ", "ಜಾ"), ("f", "ಜಿ"), ("fÃ", "ಜೀ"),
    ("dÄ", "ಜು"), ("dÆ", "ಜೂ"), ("dÈ", "ಜೃ"), ("eÉ", "ಜೆ"), ("eÉÃ", "ಜೇ"),
    ("eÉÊ", "ಜೈ"), ("eÉÆ", "ಜೊ"), ("eÉÆÃ", "ಜೋ"), ("eË", "ಜೌ"),
    ("gÀhiï", "ಝ್"), ("gÀhÄ", "ಝ"), ("gÀhiÁ", "ಝಾ"), ("jhÄ", "ಝಿ"), ("jhÄÃ", "ಝೀ"),
    ("gÀhÄÄ", "ಝು"), ("gÀhÄÆ", "ಝೂ"), ("gÀhÄÈ", "ಝೃ"), ("gÉhÄ", "ಝೆ"), ("gÉhÄÃ", "ಝೇ"),
    ("gÉhÄÊ", "ಝೈ"), ("gÉhÆ", "ಝೊ"), ("gÉhÆÃ", "ಝೋ"), ("gÀhiË", "ಝೌ"),
    ("kï", "ಞ್"), ("k", "ಞ"),
    ("mï", "ಟ್"), ("l", "ಟ"), ("mÁ", "ಟಾ"), ("n", "ಟಿ"), ("nÃ", "ಟೀ"),
    ("lÄ", "ಟು"), ("lÆ", "ಟೂ"), ("lÈ", "ಟೃ"), ("mÉ", "ಟೆ"), ("mÉÃ", "ಟೇ"),
    ("mÉÊ", "ಟೈ"), ("mÉÆ", "ಟೊ"), ("mÉÆÃ", "ಟೋ"), ("mË", "ಟೌ"),
    ("oï", "ಠ್"), ("oÀ", "ಠ"), ("oÁ", "ಠಾ"), ("p", "ಠಿ"), ("pÃ", "ಠೀ"),
    ("oÀÄ", "ಠು"), ("oÀÆ", "ಠೂ"), ("oÀÈ", "ಠೃ"), ("oÉ", "ಠೆ"), ("oÉÃ", "ಠೇ"),
    ("oÉÊ", "ಠೈ"), ("oÉÆ", "ಠೊ"), ("oÉÆÃ", "ಠೋ"), ("oË", "ಠೌ"),
    ("qï", "ಡ್"), ("qÀ", "ಡ"), ("qÁ", "ಡಾ"), ("r", "ಡಿ"), ("rÃ", "ಡೀ"),
    ("qÀÄ", "ಡು"), ("qÀÆ", "ಡೂ"), ("qÀÈ", "ಡೃ"), ("qÉ", "ಡೆ"), ("qÉÃ", "ಡೇ"),
    ("qÉÊ", "ಡೈ"), ("qÉÆ", "ಡೊ"), ("qÉÆÃ", "ಡೋ"), ("qË", "ಡೌ"),
    ("qsï", "ಢ್"), ("qsÀ", "ಢ"), ("qsÁ", "ಢಾ"), ("rü", "ಢಿ"), ("rüÃ", "ಢೀ"),
    ("qsÀÄ", "ಢು"), ("qsÀÆ", "ಢೂ"), ("qsÀÈ", "ಢೃ"), ("qsÉ", "ಢೆ"), ("qsÉÃ", "ಢೇ"),
    ("qsÉÊ", "ಢೈ"), ("qsÉÆ", "ಢೊ"), ("qsÉÆÃ", "ಢೋ"), ("qsË", "ಢೌ"),
    ("uï", "ಣ್"), ("t", "ಣ"), ("uÁ", "ಣಾ"), ("tÂ", "ಣಿ"), ("tÂÃ", "ಣೀ"),
    ("tÄ", "ಣು"), ("tÆ", "ಣೂ"), ("tÈ", "ಣೃ"), ("uÉ", "ಣೆ"), ("uÉÃ", "ಣೇ"),
    ("uÉÊ", "ಣೈ"), ("uÉÆ", "ಣೊ"), ("uÉÆÃ", "ಣೋ"), ("uË", "ಣೌ"),
    ("vï", "ತ್"), ("vÀ", "ತ"), ("vÁ", "ತಾ"), ("w", "ತಿ"), ("wÃ", "ತೀ"),
    ("vÀÄ", "ತು"), ("vÀÆ", "ತೂ"), ("vÀÈ", "ತೃ"), ("vÉ", "ತೆ"), ("vÉÃ", "ತೇ"),
    ("vÉÊ", "ತೈ"), ("vÉÆ", "ತೊ"), ("vÉÆÃ", "ತೋ"), ("vË", "ತೌ"),
    ("xï", "ಥ್"), ("xÀ", "ಥ"), ("xÁ", "ಥಾ"), ("y", "ಥಿ"), ("yÃ", "ಥೀ"),
    ("xÀÄ", "ಥು"), ("xÀÆ", "ಥೂ"), ("xÀÈ", "ಥೃ"), ("xÉ", "ಥೆ"), ("xÉÃ", "ಥೇ"),
    ("xÉÊ", "ಥೈ"), ("xÉÆ", "ಥೊ"), ("xÉÆÃ", "ಥೋ"), ("xË", "ಥೌ"),
    ("zï", "ದ್"), ("zÀ", "ದ"), ("zÁ", "ದಾ"), ("¢", "ದಿ"), ("¢Ã", "ದೀ"),
    ("zÀÄ", "ದು"), ("zÀÆ", "ದೂ"), ("zÀÈ", "ದೃ"), ("zÉ", "ದೆ"), ("zÉÃ", "ದೇ"),
    ("zÉÊ", "ದೈ"), ("zÉÆ", "ದೊ"), ("zÉÆÃ", "ದೋ"), ("zË", "ದೌ"),
    ("zsï", "ಧ್"), ("zsÀ", "ಧ"), ("zsÁ", "ಧಾ"), ("¢ü", "ಧಿ"), ("¢üÃ", "ಧೀ"),
    ("zsÀÄ", "ಧು"), ("zsÀÆ", "ಧೂ"), ("zsÀÈ", "ಧೃ"), ("zsÉ", "ಧೆ"), ("zsÉÃ", "ಧೇ"),
    ("zsÉÊ", "ಧೈ"), ("zsÉÆ", "ಧೊ"), ("zsÉÆÃ", "ಧೋ"), ("zsË", "ಧೌ"),
    ("£ï", "ನ್"), ("£À", "ನ"), ("£Á", "ನಾ"), ("¤", "ನಿ"), ("¤Ã", "ನೀ"),
    ("£ÀÄ", "ನು"), ("£ÀÆ", "ನೂ"), ("£ÀÈ", "ನೃ"), ("£É", "ನೆ"), ("£ÉÃ", "ನೇ"),
    ("£ÉÊ", "ನೈ"), ("£ÉÆ", "ನೊ"), ("£ÉÆÃ", "ನೋ"), ("£Ë", "ನೌ"),
    ("¥ï", "ಪ್"), ("¥À", "ಪ"), ("¥Á", "ಪಾ"), ("¦", "ಪಿ"), ("¦Ã", "ಪೀ"),
    ("¥ÀÄ", "ಪು"), ("¥ÀÅ", "ಪು"), ("¥ÀÆ", "ಪೂ"), ("¥ÀÇ", "ಪೂ"), ("¥ÀÈ", "ಪೃ"),
    ("¥É", "ಪೆ"), ("¥ÉÃ", "ಪೇ"), ("¥ÉÊ", "ಪೈ"), ("¥ÉÆ", "ಪೊ"), ("¥ÉÇ", "ಪೊ"),
    ("¥ÉÆÃ", "ಪೋ"), ("¥ÉÇÃ", "ಪೋ"), ("¥Ë", "ಪೌ"),
    ("¥sï", "ಫ್"), ("¥sÀ", "ಫ"), ("¥sÁ", "ಫಾ"), ("¦ü", "ಫಿ"), ("¦üÃ", "ಫೀ"),
    ("¥sÀÄ", "ಫು"), ("¥sÀÅ", "ಫು"), ("¥sÀÆ", "ಫೂ"), ("¥sÀÇ", "ಫೂ"), ("¥sÀÈ", "ಫೃ"),
    ("¥sÉ", "ಫೆ"), ("¥sÉÃ", "ಫೇ"), ("¥sÉÊ", "ಫೈ"), ("¥sÉÆ", "ಫೊ"), ("¥sÉÇ", "ಫೊ"),
    ("¥sÉÆÃ", "ಫೋ"), ("¥sÉÇÃ", "ಫೋ"), ("¥sË", "ಫೌ"),
    ("¨ï", "ಬ್"), ("§", "ಬ"), ("¨Á", "ಬಾ"), ("©", "ಬಿ"), ("©Ã", "ಬೀ"),
    ("§Ä", "ಬು"), ("§Æ", "ಬೂ"), ("§È", "ಬೃ"), ("¨É", "ಬೆ"), ("¨ÉÃ", "ಬೇ"),
    ("¨ÉÊ", "ಬೈ"), ("¨ÉÆ", "ಬೊ"), ("¨ÉÆÃ", "ಬೋ"), ("¨Ë", "ಬೌ"),
    ("¨sï", "ಭ್"), ("¨sÀ", "ಭ"), ("¨sÁ", "ಭಾ"), ("©ü", "ಭಿ"), ("©üÃ", "ಭೀ"),
    ("¨sÀÄ", "ಭು"), ("¨sÀÆ", "ಭೂ"), ("¨sÀÈ", "ಭೃ"), ("¨sÉ", "ಭೆ"), ("¨sÉÃ", "ಭೇ"),
    ("¨sÉÊ", "ಭೈ"), ("¨sÉÆ", "ಭೊ"), ("¨sÉÆÃ", "ಭೋ"), ("¨sË", "ಭೌ"),
    ("ªÀiï", "ಮ್"), ("ªÀÄ", "ಮ"), ("ªÀiÁ", "ಮಾ"), ("«Ä", "ಮಿ"), ("«ÄÃ", "ಮೀ"),
    ("ªÀÄÄ", "ಮು"), ("ªÀÄÆ", "ಮೂ"), ("ªÀÄÈ", "ಮೃ"), ("ªÉÄ", "ಮೆ"), ("ªÉÄÃ", "ಮೇ"),
    ("ªÉÄÊ", "ಮೈ"), ("ªÉÆ", "ಮೊ"), ("ªÉÆÃ", "ಮೋ"), ("ªÀiË", "ಮೌ"),
    ("AiÀiï", "ಯ್"), ("AiÀÄ", "ಯ"), ("AiÀiÁ", "ಯಾ"), ("¬Ä", "ಯಿ"), ("¬ÄÃ", "ಯೀ"),
    ("AiÀÄÄ", "ಯು"), ("AiÀÄÆ", "ಯೂ"), ("AiÀÄÈ", "ಯೃ"), ("AiÉÄ", "ಯೆ"), ("AiÉÄÃ", "ಯೇ"),
    ("AiÉÄÊ", "ಯೈ"), ("AiÉÆ", "ಯೊ"), ("AiÉÆÃ", "ಯೋ"), ("AiÀiË", "ಯೌ"),
    ("gï", "ರ್"), ("gÀ", "ರ"), ("gÁ", "ರಾ"), ("j", "ರಿ"), ("jÃ", "ರೀ"),
    ("gÀÄ", "ರು"), ("gÀÆ", "ರೂ"), ("gÀÈ", "ರೃ"), ("gÉ", "ರೆ"), ("gÉÃ", "ರೇ"),
    ("gÉÊ", "ರೈ"), ("gÉÆ", "ರೊ"), ("gÉÆÃ", "ರೋ"), ("gË", "ರೌ"),
    ("¯ï", "ಲ್"), ("¯i", "ಲ್"), ("®", "ಲ"), ("¯Á", "ಲಾ"), ("°", "ಲಿ"), ("°Ã", "ಲೀ"),
    ("®Ä", "ಲು"), ("®Æ", "ಲೂ"), ("®È", "ಲೃ"), ("¯É", "ಲೆ"), ("¯ÉÃ", "ಲೇ"),
    ("¯ÉÊ", "ಲೈ"), ("¯ÉÆ", "ಲೊ"), ("¯ÉÆÃ", "ಲೋ"), ("¯Ë", "ಲೌ"),
    ("ªï", "ವ್"), ("ªÀ", "ವ"), ("ªÁ", "ವಾ"), ("«", "ವಿ"), ("«Ã", "ವೀ"),
    ("ªÀÅ", "ವು"), ("ªÀÇ", "ವೂ"), ("ªÀÈ", "ವೃ"), ("ªÉ", "ವೆ"), ("ªÉÃ", "ವೇ"),
    ("ªÉÊ", "ವೈ"), ("ªÉÇ", "ವೊ"), ("ªÉÇÃ", "ವೋ"), ("ªË", "ವೌ"),
    ("±ï", "ಶ್"), ("±À", "ಶ"), ("±Á", "ಶಾ"), ("²", "ಶಿ"), ("²Ã", "ಶೀ"),
    ("±ÀÄ", "ಶು"), ("±ÀÆ", "ಶೂ"), ("±ÀÈ", "ಶೃ"), ("±É", "ಶೆ"), ("±ÉÃ", "ಶೇ"),
    ("±ÉÊ", "ಶೈ"), ("±ÉÆ", "ಶೊ"), ("±ÉÆÃ", "ಶೋ"), ("±Ë", "ಶೌ"),
    ("μï", "ಷ್"), ("μÀ", "ಷ"), ("μÁ", "ಷಾ"), ("¶", "ಷಿ"), ("¶Ã", "ಷೀ"),
    ("μÀÄ", "ಷು"), ("μÀÆ", "ಷೂ"), ("μÀÈ", "ಷೃ"), ("μÉ", "ಷೆ"), ("μÉÃ", "ಷೇ"),
    ("μÉÊ", "ಷೈ"), ("μÉÆ", "ಷೊ"), ("μÉÆÃ", "ಷೋ"), ("μË", "ಷೌ"),
    ("¸ï", "ಸ್"), ("¸À", "ಸ"), ("¸Á", "ಸಾ"), ("¹", "ಸಿ"), ("¹Ã", "ಸೀ"),
    ("¸ÀÄ", "ಸು"), ("¸ÀÆ", "ಸೂ"), ("¸ÀÈ", "ಸೃ"), ("¸É", "ಸೆ"), ("¸ÉÃ", "ಸೇ"),
    ("¸ÉÊ", "ಸೈ"), ("¸ÉÆ", "ಸೊ"), ("¸ÉÆÃ", "ಸೋ"), ("¸Ë", "ಸೌ"),
    ("ºï", "ಹ್"), ("ºÀ", "ಹ"), ("ºÁ", "ಹಾ"), ("»", "ಹಿ"), ("»Ã", "ಹೀ"),
    ("ºÀÄ", "ಹು"), ("ºÀÆ", "ಹೂ"), ("ºÀÈ", "ಹೃ"), ("ºÉ", "ಹೆ"), ("ºÉÃ", "ಹೇ"),
    ("ºÉÊ", "ಹೈ"), ("ºÉÆ", "ಹೊ"), ("ºÉÆÃ", "ಹೋ"), ("ºË", "ಹೌ"),
    ("¼ï", "ಳ್"), ("¼À", "ಳ"), ("¼Á", "ಳಾ"), ("½", "ಳಿ"), ("½Ã", "ಳೀ"),
    ("¼ÀÄ", "ಳು"), ("¼ÀÆ", "ಳೂ"), ("¼ÀÈ", "ಳೃ"), ("¼É", "ಳೆ"), ("¼ÉÃ", "ಳೇ"),
    ("¼ÉÊ", "ಳೈ"), ("¼ÉÆ", "ಳೊ"), ("¼ÉÆÃ", "ಳೋ"), ("¼Ë", "ಳೌ"),
]

A2U_MAP = {}
for k, v in VOWEL_MAPS:
    A2U_MAP[k] = v
for k, v in CONSONANT_MAPS:
    A2U_MAP[k] = v

A2U_KEYS = [k for k in sorted(A2U_MAP.keys(), key=len, reverse=True) if k and k != "ï"]
A2U_MASTER_RE = re.compile("|".join(re.escape(k) for k in A2U_KEYS))

VATTAKSHARA_MAP = {
    "Ì": "ಕ್", "Í": "ಖ್", "Î": "ಗ್", "Ï": "ಘ್", "Ð": "ಙ್",
    "Ñ": "ಚ್", "Ò": "ಛ್", "Ó": "ಜ್", "Ô": "ಝ್", "Õ": "ಞ್",
    "Ö": "ಟ್", "×": "ಠ್", "Ø": "ಡ್", "Ù": "ಢ್", "Ú": "ಣ್",
    "Û": "ತ್", "Ü": "ಥ್", "Ý": "ದ್", "Þ": "ಧ್", "ß": "ನ್",
    "à": "ಪ್", "á": "ಫ್", "â": "ಬ್", "ã": "ಭ್", "ä": "ಮ್",
    "å": "ಯ್", "æ": "ರ್", "è": "ಲ್", "é": "ವ್", "ê": "ಶ್",
    "ë": "ಷ್", "ì": "ಸ್", "í": "ಹ್", "î": "ಳ್",
    "ç": "ರ್", "ö": "ಯ್",
}

VATT_MARKER = "\u0001"

OTHER_MAP = {
    "ø": "ೃ",
    "ñ": "ೄ",
    "„": "ಽ",
    "ó": "಼",
    "ð": "ರ",
    "ï": "್",
}

ASCII_VATTAKSHARA = "ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæçèéêëìíîö"
DEP_VOWELS = "್ಾಿೀುೂೃೆೇೈೊೋೌ"

VATT_REORDER_3_RE = re.compile(
    r"([ೆೇೊ])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])"
)
VATT_REORDER_2_RE = re.compile(
    r"([ೆೇೊ])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])"
)
VATT_REORDER_1_RE = re.compile(r"([ೆೇೊ])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])")
DUP_E_RE = re.compile(r"É{2,}")

ASPIRATE_VOWEL_RUN = r"É(?:ÆÃ|Æ|Ê|Ã)?|À(?:Ä|Å|Æ|Ç|È)?|[ÁË]"
ASPIRATE_REORDER_RE = re.compile(rf"([¥¨qz])({ASPIRATE_VOWEL_RUN})s")

VATTU_VOWEL_RUN = (
    r"É(?:ÆÃ|Æ|Ê|Ã)?|À(?:Ä|Å|Æ|Ç|È)?|Â(?:Ã)?|[ÁË]|"
    r"rü|¢ü|¦ü|©ü|jhÄ|«Ä|Q|T|V|X|a|c|f|n|p|r|w|y|¢|¦|©|j|°|«|²|¶|¹|»|½"
)
VATTU_BEFORE_A_RE = re.compile(rf"([{ASCII_VATTAKSHARA}])({VATTU_VOWEL_RUN})")

REPH_RE = re.compile(rf"([ಕ-ಹೞ])([{DEP_VOWELS}]?)ð")
CONJUNCT_RE = re.compile(rf"([ಕ-ಹೞ])([ಾಿೀುೂೃೄೆೇೈೊೋೌ]?){VATT_MARKER}([ಕ-ಹೞ])")
MULTI_HALANT_RE = re.compile(r"([ಕ-ಹ])(್){2,}")

ORPHAN_U_RE = re.compile(r"([ಕ-ಹೞ])[ÄÅ]")
ORPHAN_UU_RE = re.compile(r"([ಕ-ಹೞ])[ÆÇ]")
ORPHAN_R_RE = re.compile(r"([ಕ-ಹೞ])È")

DEERGA_RE = re.compile(r"([ಿೆೇೊ])Ã")
UNI_DEERGA_MAP = {"ಿ": "ೀ", "ೆ": "ೇ", "ೊ": "ೋ"}

EMAIL_RE = re.compile(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+")
URL_RE = re.compile(r"https?://\S+|www\.\S+")
SPLIT_RE = re.compile(r"(\s+)")
ACRONYM_OR_NUM_RE = re.compile(r"^[A-Z0-9\-\./]+$|^[0-9\-\./]+$")
ASCII_CHECK_RE = re.compile(r"[\x21-\x7E\x80-\xFFµ]")

COMMON_ENGLISH_WORDS = {
    "for", "and", "the", "of", "to", "in", "on", "with", "by", "from", "as", "at", "an",
    "is", "are", "was", "were", "be", "been", "being", "or", "not", "but", "if", "than",
    "then", "so", "it", "its", "this", "that", "these", "those", "which", "who", "whom",
    "whose", "where", "when", "why", "how", "all", "each", "every", "both", "few",
    "more", "most", "other", "some", "such", "no", "nor", "too", "very", "can", "will",
    "just", "should", "now", "also", "into", "over", "after", "up", "out", "down", "off",
    "again", "further", "once", "here", "there", "any", "only", "own", "same", "central",
    "state", "share", "scheme", "project", "total", "grant", "amount", "district",
    "taluk", "irrigation", "department", "works", "minor", "major", "estimated", "cost",
    "financial", "year", "years", "lakhs", "crores", "rupees", "rs", "nos", "no", "sl",
    "date", "page", "memo", "reference", "subject", "description", "sub", "para", "note",
    "report", "file", "document", "pmksy", "smi", "water", "resource", "resources",
    "canal", "canals", "tank", "tanks", "lake", "lakes", "bridge", "bridges", "road",
    "roads", "building", "buildings", "office", "officer", "engineer", "executive",
    "assistant", "junior", "chief", "superintending", "secretary", "minister", "mla",
    "mlc", "honble", "assembly", "council", "question", "answer", "annexure",
    "karnataka", "kalaburagi", "yadgir", "gulbarga",
}


def sanchaya_nudi_word_to_unicode(word: str) -> str:
    """Executes Sanchaya's multi-stage Nudi-to-Unicode pipeline on a single token."""
    converted = word.replace("µ", "μ")

    converted = VATT_REORDER_3_RE.sub(r"\2\3\4\1", converted)
    converted = VATT_REORDER_2_RE.sub(r"\2\3\1", converted)
    converted = VATT_REORDER_1_RE.sub(r"\2\1", converted)

    converted = DUP_E_RE.sub("É", converted)
    converted = ASPIRATE_REORDER_RE.sub(r"\1s\2", converted)
    converted = VATTU_BEFORE_A_RE.sub(r"\2\1", converted)
    converted = A2U_MASTER_RE.sub(lambda m: A2U_MAP[m.group(0)], converted)
    converted = converted.replace("À", "")
    converted = REPH_RE.sub(r"ರ್\1\2", converted)

    for k, v in VATTAKSHARA_MAP.items():
        if k in converted:
            converted = converted.replace(k, VATT_MARKER + v[:-1])
    for k, v in OTHER_MAP.items():
        if k in converted:
            converted = converted.replace(k, v)

    guard = 0
    while CONJUNCT_RE.search(converted) and guard < 12:
        converted = CONJUNCT_RE.sub(r"\1್\3\2", converted)
        guard += 1
    converted = converted.replace(VATT_MARKER, "್")
    converted = MULTI_HALANT_RE.sub(r"\1\2", converted)

    converted = ORPHAN_U_RE.sub(r"\1ು", converted)
    converted = ORPHAN_UU_RE.sub(r"\1ೂ", converted)
    converted = ORPHAN_R_RE.sub(r"\1ೃ", converted)

    converted = converted.replace("A", "ಂ").replace("B", "ಃ")

    converted = (
        converted.replace("ÉÆÃ", "ೋ")
        .replace("ÉÆ", "ೊ")
        .replace("ÉÊ", "ೈ")
        .replace("ÉÃ", "ೇ")
        .replace("É", "ೆ")
        .replace("Á", "ಾ")
        .replace("Ë", "ೌ")
    )

    converted = DEERGA_RE.sub(
        lambda m: UNI_DEERGA_MAP.get(m.group(1), m.group(1)), converted
    )
    converted = converted.replace("ುÆ", "ೂ")

    return converted


@functools.lru_cache(maxsize=50000)
def convert_single_token(token: str, keep_english: bool = True) -> str:
    """Preserves English words, numbers, and acronyms when enabled; converts Nudi tokens."""
    stripped = token.strip()
    if not stripped or not ASCII_CHECK_RE.search(stripped):
        return token

    if keep_english:
        cleaned_token = stripped.strip(".,;:!?()[]{}'\"-").lower()
        if ACRONYM_OR_NUM_RE.match(stripped) or cleaned_token in COMMON_ENGLISH_WORDS:
            return token

    if "/" in token and not token.startswith("http"):
        sub_parts = token.split("/")
        return "/".join(convert_single_token(p, keep_english) for p in sub_parts)

    try:
        return sanchaya_nudi_word_to_unicode(token)
    except Exception:
        return token


@functools.lru_cache(maxsize=20000)
def transliterate_text_safely(text: str, keep_english: bool = True) -> str:
    if not isinstance(text, str) or not text.strip():
        return text

    if not ASCII_CHECK_RE.search(text):
        return text

    protected_items = []
    temp_text = text

    if keep_english:
        emails = EMAIL_RE.findall(text)
        urls = URL_RE.findall(text)
        protected_items = emails + urls
        for i, item in enumerate(protected_items):
            temp_text = temp_text.replace(item, f"_PROTECTED{i}__")

    tokens = SPLIT_RE.split(temp_text)
    translated_tokens = [
        token
        if (token.isspace() or (keep_english and token.startswith("_PROTECTED")))
        else convert_single_token(token, keep_english)
        for token in tokens
    ]

    converted = "".join(translated_tokens)

    for i, item in enumerate(protected_items):
        converted = converted.replace(f"_PROTECTED{i}__", item)

    return converted


# ============================================================
# DOCUMENT PROCESSING (LIBREOFFICE + DOCX + OPENPYXL)
# ============================================================
def _apply_font(run, font_name: str):
    if not font_name or font_name == "original":
        return
    run.font.name = font_name
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), font_name)


def _run_style_signature(run):
    color_rgb = None
    try:
        if run.font.color and run.font.color.rgb:
            color_rgb = str(run.font.color.rgb)
    except Exception:
        pass
    size_pt = None
    try:
        if run.font.size:
            size_pt = run.font.size.pt
    except Exception:
        pass
    return (
        bool(run.bold),
        bool(run.italic),
        bool(run.underline),
        color_rgb,
        size_pt,
        run.font.highlight_color,
    )


def _convert_paragraph(para, output_font: str, preserve_style: bool, keep_english: bool):
    raw_text = para.text
    if not raw_text or not raw_text.strip():
        return None

    runs = [r for r in para.runs if r.text]
    translated_full = transliterate_text_safely(raw_text, keep_english=keep_english)

    if preserve_style and runs:
        # If paragraph has multiple distinct inline styles, convert run-by-run so bold/color survives.
        sigs = {_run_style_signature(r) for r in runs}
        if len(sigs) > 1:
            for r in runs:
                if r.text and r.text.strip():
                    r.text = transliterate_text_safely(r.text, keep_english=keep_english)
                _apply_font(r, output_font)
        else:
            # Uniform style: convert whole paragraph safely (prevents broken split-run conjuncts)
            # while keeping the shared formatting on the first run.
            first = runs[0]
            first.text = translated_full
            _apply_font(first, output_font)
            for extra in runs[1:]:
                extra.text = ""
    else:
        para.clear()
        new_run = para.add_run(translated_full)
        _apply_font(new_run, output_font if output_font != "original" else "Noto Sans Kannada")

    if translated_full != raw_text:
        return (raw_text.strip()[:140], translated_full.strip()[:140])
    return None


def _process_tables_recursive(
    tables,
    output_font: str,
    preserve_style: bool,
    keep_english: bool,
    seen_cells: set,
    stats: dict,
    preview_box: list,
):
    for table in tables:
        stats["tables"] += 1
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen_cells:
                    continue
                seen_cells.add(cell._tc)
                for para in cell.paragraphs:
                    pair = _convert_paragraph(para, output_font, preserve_style, keep_english)
                    if para.text and para.text.strip():
                        stats["paragraphs"] += 1
                    if pair and not preview_box[0]:
                        preview_box[0] = pair
                if cell.tables:
                    _process_tables_recursive(
                        cell.tables,
                        output_font,
                        preserve_style,
                        keep_english,
                        seen_cells,
                        stats,
                        preview_box,
                    )


def convert_with_libreoffice(input_file: str, target_ext: str) -> Optional[str]:
    out_dir = os.path.dirname(os.path.abspath(input_file))
    profile_dir = tempfile.mkdtemp(prefix="lo_profile_")
    try:
        env = os.environ.copy()
        env["HOME"] = "/tmp"

        subprocess.run(
            [
                "soffice",
                "--headless",
                "--invisible",
                "--nodefault",
                "--nologo",
                "--nolockcheck",
                "--nofirststartwizard",
                "--norestore",
                f"-env:UserInstallation=file://{profile_dir}",
                "--convert-to",
                target_ext,
                "--outdir",
                out_dir,
                input_file,
            ],
            env=env,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=120,
            check=False,
        )
    except Exception as e:
        print(f"LibreOffice conversion error: {e}", flush=True)
        return None
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)

    output_file = f"{os.path.splitext(input_file)[0]}.{target_ext}"
    return output_file if os.path.exists(output_file) else None


def process_word_document(
    input_path: str,
    output_path: str,
    output_font: str = "Noto Sans Kannada",
    preserve_style: bool = True,
    include_headers_footers: bool = True,
    keep_english: bool = True,
):
    doc = docx.Document(input_path)
    stats = {"paragraphs": 0, "tables": 0, "sheets": 0, "cells": 0}
    preview_box = [None]
    seen_cells = set()

    for para in doc.paragraphs:
        pair = _convert_paragraph(para, output_font, preserve_style, keep_english)
        if para.text and para.text.strip():
            stats["paragraphs"] += 1
        if pair and not preview_box[0]:
            preview_box[0] = pair

    _process_tables_recursive(
        doc.tables, output_font, preserve_style, keep_english, seen_cells, stats, preview_box
    )

    if include_headers_footers:
        seen_hf = set()
        odd_even = False
        try:
            odd_even = bool(doc.settings.odd_and_even_pages_header_footer)
        except Exception:
            odd_even = False

        for sec_idx, section in enumerate(doc.sections):
            candidates = [section.header, section.footer]
            if getattr(section, "different_first_page_header_footer", False):
                candidates.extend([section.first_page_header, section.first_page_footer])
            if odd_even:
                candidates.extend([section.even_page_header, section.even_page_footer])

            for hf in candidates:
                if hf is None:
                    continue
                if sec_idx > 0 and getattr(hf, "is_linked_to_previous", False):
                    continue
                if hf._element in seen_hf:
                    continue
                seen_hf.add(hf._element)
                for para in hf.paragraphs:
                    pair = _convert_paragraph(para, output_font, preserve_style, keep_english)
                    if para.text and para.text.strip():
                        stats["paragraphs"] += 1
                    if pair and not preview_box[0]:
                        preview_box[0] = pair
                if hf.tables:
                    _process_tables_recursive(
                        hf.tables,
                        output_font,
                        preserve_style,
                        keep_english,
                        seen_cells,
                        stats,
                        preview_box,
                    )

    doc.save(output_path)
    return stats, preview_box[0]


def process_excel_document(input_path: str, output_path: str, keep_english: bool = True):
    wb = openpyxl.load_workbook(input_path)
    stats = {"paragraphs": 0, "tables": 0, "sheets": len(wb.worksheets), "cells": 0}
    preview_pair = None

    for sheet in wb.worksheets:
        cells_dict = getattr(sheet, "_cells", None)
        cell_iterable = (
            cells_dict.values()
            if cells_dict is not None
            else (c for row in sheet.iter_rows() for c in row)
        )

        for cell in cell_iterable:
            val = cell.value
            if isinstance(val, str):
                val_str = val.strip()
                if val_str and not val_str.startswith("="):
                    converted = transliterate_text_safely(val, keep_english=keep_english)
                    cell.value = converted
                    stats["cells"] += 1
                    if not preview_pair and converted != val:
                        preview_pair = (val_str[:140], converted.strip()[:140])

    wb.save(output_path)
    return stats, preview_pair


# ============================================================
# FASTAPI ROUTES
# ============================================================
@app.api_route("/health", methods=["GET", "HEAD"])
async def health():
    """Lightweight endpoint for keep-alive monitors (e.g. UptimeRobot, cron-job.org)."""
    return JSONResponse({"status": "ok"})


async def _save_upload_limited(upload: UploadFile, dest_path: str) -> int:
    total = 0
    with open(dest_path, "wb") as out_f:
        while True:
            chunk = await upload.read(UPLOAD_CHUNK_BYTES)
            if not chunk:
                break
            total += len(chunk)
            if total > MAX_FILE_SIZE_BYTES:
                raise HTTPException(
                    status_code=413,
                    detail=f'"{_sanitize_filename(upload.filename)}" exceeds the {MAX_FILE_SIZE_MB} MB limit.',
                )
            out_f.write(chunk)
    return total


@app.post("/convert")
async def convert_document(
    request: Request,
    background_tasks: BackgroundTasks,
    files: Optional[List[UploadFile]] = File(None),
    file: Optional[UploadFile] = File(None),
    tz: str = Form("Asia/Kolkata"),
    output_font: str = Form("Noto Sans Kannada"),
    preserve_style: str = Form("true"),
    include_headers_footers: str = Form("true"),
    keep_english: str = Form("true"),
):
    uploads: List[UploadFile] = []
    if files:
        uploads.extend(files)
    if file is not None:
        uploads.append(file)

    if not uploads:
        raise HTTPException(status_code=400, detail="Please select at least one file to convert.")
    if len(uploads) > MAX_BATCH_FILES:
        raise HTTPException(
            status_code=400,
            detail=f"You can convert up to {MAX_BATCH_FILES} files at once.",
        )

    if output_font not in ALLOWED_OUTPUT_FONTS:
        output_font = "Noto Sans Kannada"
    opt_preserve_style = _parse_bool(preserve_style)
    opt_headers_footers = _parse_bool(include_headers_footers)
    opt_keep_english = _parse_bool(keep_english)

    started = time.perf_counter()
    tmpdir = tempfile.mkdtemp(prefix="nudi_conv_")
    keep_tmpdir = False

    try:
        total_bytes = 0
        outputs = []
        agg_stats = {"paragraphs": 0, "tables": 0, "sheets": 0, "cells": 0, "files": len(uploads)}
        first_preview = None
        summary_names = []

        for idx, upload in enumerate(uploads):
            safe_name = _sanitize_filename(upload.filename)
            base_name, file_ext = os.path.splitext(safe_name)
            file_ext = file_ext.lower()

            if file_ext not in ALLOWED_EXTENSIONS:
                raise HTTPException(
                    status_code=400,
                    detail=f'"{safe_name}" is not supported. Upload .doc, .docx, .xls, or .xlsx files.',
                )

            input_path = os.path.join(tmpdir, f"in_{idx}_{safe_name}")
            size_bytes = await _save_upload_limited(upload, input_path)
            total_bytes += size_bytes
            summary_names.append(safe_name)

            output_ext = ".docx" if file_ext in {".doc", ".docx"} else ".xlsx"
            download_filename = f"kannada_unicode_{base_name}{output_ext}"
            final_output_path = os.path.join(tmpdir, f"out_{idx}_{download_filename}")

            file_stats = None
            file_preview = None

            if file_ext == ".doc":
                converted_path = convert_with_libreoffice(input_path, "docx")
                if not converted_path:
                    raise HTTPException(
                        status_code=500,
                        detail=f'LibreOffice could not convert "{safe_name}". Try re-saving it as .docx and upload again.',
                    )
                file_stats, file_preview = process_word_document(
                    converted_path,
                    final_output_path,
                    output_font=output_font,
                    preserve_style=opt_preserve_style,
                    include_headers_footers=opt_headers_footers,
                    keep_english=opt_keep_english,
                )
            elif file_ext == ".docx":
                file_stats, file_preview = process_word_document(
                    input_path,
                    final_output_path,
                    output_font=output_font,
                    preserve_style=opt_preserve_style,
                    include_headers_footers=opt_headers_footers,
                    keep_english=opt_keep_english,
                )
            elif file_ext == ".xls":
                converted_path = convert_with_libreoffice(input_path, "xlsx")
                if not converted_path:
                    raise HTTPException(
                        status_code=500,
                        detail=f'LibreOffice could not convert "{safe_name}". Try re-saving it as .xlsx and upload again.',
                    )
                file_stats, file_preview = process_excel_document(
                    converted_path,
                    final_output_path,
                    keep_english=opt_keep_english,
                )
            elif file_ext == ".xlsx":
                file_stats, file_preview = process_excel_document(
                    input_path,
                    final_output_path,
                    keep_english=opt_keep_english,
                )

            if not os.path.exists(final_output_path):
                raise HTTPException(
                    status_code=500,
                    detail=f'Conversion failed or timed out for "{safe_name}".',
                )

            if file_stats:
                for k in ("paragraphs", "tables", "sheets", "cells"):
                    agg_stats[k] += file_stats.get(k, 0)
            if file_preview and not first_preview:
                first_preview = file_preview

            outputs.append((final_output_path, download_filename, output_ext))

        # Non-blocking activity alert (runs once per request)
        size_kb = f"{total_bytes / 1024:.1f} KB"
        alert_label = (
            f"{summary_names[0]} ({size_kb})"
            if len(summary_names) == 1
            else f"{len(summary_names)} files: {', '.join(summary_names[:3])} ({size_kb})"
        )
        notify_file_upload(request, alert_label, tz)

        agg_stats["elapsed_ms"] = int((time.perf_counter() - started) * 1000)

        if len(outputs) == 1:
            out_path, out_name, out_ext = outputs[0]
            media_type = (
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                if out_ext == ".docx"
                else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            final_path, final_name = out_path, out_name
        else:
            final_name = f"kannada_unicode_batch_{len(outputs)}_files.zip"
            final_path = os.path.join(tmpdir, final_name)
            used_names = set()
            with zipfile.ZipFile(final_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for out_path, out_name, _ in outputs:
                    arc_name = out_name
                    stem, ext = os.path.splitext(out_name)
                    counter = 2
                    while arc_name in used_names:
                        arc_name = f"{stem}_{counter}{ext}"
                        counter += 1
                    used_names.add(arc_name)
                    zf.write(out_path, arcname=arc_name)
            media_type = "application/zip"

        headers = {
            "X-Convert-Stats": json.dumps(agg_stats),
            "X-Output-Filename": _encode_header_b64(final_name),
        }
        if first_preview:
            headers["X-Preview-Before"] = _encode_header_b64(first_preview[0])
            headers["X-Preview-After"] = _encode_header_b64(first_preview[1])

        keep_tmpdir = True
        background_tasks.add_task(shutil.rmtree, tmpdir, ignore_errors=True)
        return FileResponse(
            final_path,
            filename=final_name,
            media_type=media_type,
            headers=headers,
        )

    except HTTPException:
        raise
    except Exception as e:
        print(f"Conversion error: {e}", flush=True)
        raise HTTPException(
            status_code=500,
            detail="Could not process this file. Ensure it is not password-protected or corrupted.",
        )
    finally:
        if not keep_tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)


# ============================================================
# REDESIGNED SELF-CONTAINED WEB INTERFACE (NO TAILWIND CDN)
# ============================================================
@app.get("/", response_class=HTMLResponse)
async def serve_ui():
    return r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta name="description" content="Convert legacy NUDI / Baraha Kannada Word (.doc, .docx) and Excel (.xls, .xlsx) documents or pasted ASCII text into clean Unicode Kannada." />
  <title>NUDI → Unicode Converter | MI Kannada Document Tool</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Kannada:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet" />
  <style>
    *, *::before, *::after { box-sizing: border-box; }
    html, body { margin: 0; padding: 0; min-height: 100%; }

    body {
      font-family: 'Plus Jakarta Sans', 'Noto Sans Kannada', 'Nirmala UI', 'Tunga', 'Lohit Kannada', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      background-color: var(--bg);
      background-image: radial-gradient(circle at 18% 0%, var(--glow-a), transparent 48%),
                        radial-gradient(circle at 86% 100%, var(--glow-b), transparent 44%);
      background-attachment: fixed;
      color: var(--text);
      line-height: 1.5;
      transition: background-color 0.3s ease, color 0.3s ease;
      display: flex;
      flex-direction: column;
      min-height: 100vh;
    }

    /* 1. Warm Paper (Default Eye-Care) */
    body[data-theme="warm"] {
      --bg: #F1ECE3;
      --glow-a: rgba(180, 83, 9, 0.06);
      --glow-b: rgba(15, 118, 110, 0.06);
      --surface: #FCFBF8;
      --surface-2: #F4EFE6;
      --surface-3: #EAE3D6;
      --text: #221D19;
      --muted: #625951;
      --border: #DDD6C9;
      --border-strong: #C2B8A6;
      --accent: #0F766E;
      --accent-hover: #0C6059;
      --accent-soft: rgba(15, 118, 110, 0.10);
      --accent-text: #FFFFFF;
      --ok: #15803D;
      --ok-soft: rgba(21, 128, 61, 0.10);
      --warn: #B45309;
      --warn-soft: rgba(180, 83, 9, 0.10);
      --err: #B91C1C;
      --err-soft: rgba(185, 28, 28, 0.09);
      --shadow: 0 18px 42px -18px rgba(72, 58, 42, 0.18), 0 2px 8px -2px rgba(72, 58, 42, 0.06);
      --btn-shadow: 0 4px 12px -2px rgba(15, 118, 110, 0.28);
    }

    /* 2. Soft Slate */
    body[data-theme="slate"] {
      --bg: #E7EDF4;
      --glow-a: rgba(3, 105, 161, 0.07);
      --glow-b: rgba(15, 23, 42, 0.04);
      --surface: #FFFFFF;
      --surface-2: #F3F6FA;
      --surface-3: #E6ECF4;
      --text: #0F172A;
      --muted: #475569;
      --border: #CBD5E1;
      --border-strong: #94A3B8;
      --accent: #0369A1;
      --accent-hover: #075985;
      --accent-soft: rgba(3, 105, 161, 0.09);
      --accent-text: #FFFFFF;
      --ok: #15803D;
      --ok-soft: rgba(21, 128, 61, 0.09);
      --warn: #B45309;
      --warn-soft: rgba(180, 83, 9, 0.10);
      --err: #B91C1C;
      --err-soft: rgba(185, 28, 28, 0.09);
      --shadow: 0 18px 42px -18px rgba(15, 23, 42, 0.14), 0 2px 8px -2px rgba(15, 23, 42, 0.05);
      --btn-shadow: 0 4px 12px -2px rgba(3, 105, 161, 0.25);
    }

    /* 3. Midnight (Calm Charcoal-Navy + Seafoam Teal) */
    body[data-theme="dark"] {
      --bg: #0B131A;
      --glow-a: rgba(45, 212, 191, 0.08);
      --glow-b: rgba(14, 165, 233, 0.06);
      --surface: #121D26;
      --surface-2: #0D161E;
      --surface-3: #1B2A37;
      --text: #EDF2F7;
      --muted: #98A9BA;
      --border: #233341;
      --border-strong: #374E62;
      --accent: #2DD4BF;
      --accent-hover: #5EEAD4;
      --accent-soft: rgba(45, 212, 191, 0.12);
      --accent-text: #042F2E;
      --ok: #4ADE80;
      --ok-soft: rgba(74, 222, 128, 0.12);
      --warn: #FBBF24;
      --warn-soft: rgba(251, 191, 36, 0.12);
      --err: #F87171;
      --err-soft: rgba(248, 113, 113, 0.12);
      --shadow: 0 22px 48px -18px rgba(0, 0, 0, 0.62), 0 2px 10px -2px rgba(0, 0, 0, 0.36);
      --btn-shadow: 0 4px 14px -2px rgba(45, 212, 191, 0.22);
    }

    .shell {
      width: 100%;
      max-width: 820px;
      margin: 0 auto;
      padding: 24px 20px 28px;
      flex: 1;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 28px;
    }

    .kn { font-family: 'Noto Sans Kannada', 'Nirmala UI', 'Tunga', 'Lohit Kannada', sans-serif; line-height: 1.6; }
    .mono { font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace; }
    .hidden { display: none !important; }
    .sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip: rect(0,0,0,0); border: 0; }

    /* Header */
    .header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      flex-wrap: wrap;
    }
    .brand { display: flex; align-items: center; gap: 12px; min-width: 0; }
    .brand-mark {
      width: 38px;
      height: 38px;
      border-radius: 11px;
      background: var(--accent);
      color: var(--accent-text);
      display: flex;
      align-items: center;
      justify-content: center;
      font-weight: 700;
      font-size: 18px;
      flex-shrink: 0;
      box-shadow: 0 2px 6px rgba(0, 0, 0, 0.12);
    }
    .brand-title { font-weight: 700; font-size: 14px; letter-spacing: -0.01em; line-height: 1.25; }
    .brand-sub { font-size: 12px; color: var(--muted); line-height: 1.25; margin-top: 2px; }

    .header-controls { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
    .seg {
      display: inline-flex;
      align-items: center;
      padding: 3px;
      border-radius: 9px;
      background: var(--surface-2);
      border: 1px solid var(--border);
      gap: 2px;
    }
    .seg-btn {
      appearance: none;
      border: 0;
      background: transparent;
      color: var(--muted);
      font-family: inherit;
      font-size: 12px;
      font-weight: 600;
      padding: 5px 9px;
      border-radius: 6px;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      transition: background-color 0.2s ease, color 0.2s ease, box-shadow 0.2s ease;
    }
    .seg-btn:hover { color: var(--text); }
    .seg-btn[aria-pressed="true"] {
      background: var(--surface);
      color: var(--text);
      box-shadow: 0 1px 3px rgba(0,0,0,0.10), 0 0 0 1px var(--border);
    }
    .seg-btn svg, .icon-btn svg, .tab-btn svg, .btn svg { width: 14px; height: 14px; flex-shrink: 0; }

    .icon-btn {
      width: 34px;
      height: 34px;
      border-radius: 9px;
      border: 1px solid var(--border);
      background: transparent;
      color: var(--muted);
      display: inline-flex;
      align-items: center;
      justify-content: center;
      text-decoration: none;
      transition: background-color 0.2s ease, color 0.2s ease, border-color 0.2s ease;
    }
    .icon-btn:hover { background: var(--surface-2); color: var(--text); border-color: var(--border-strong); }

    /* Hero */
    .main { flex: 1; display: flex; flex-direction: column; justify-content: center; }
    .hero { text-align: center; margin-bottom: 24px; }
    .hero h1 {
      margin: 0 0 8px;
      font-size: clamp(1.45rem, 3.6vw, 2rem);
      font-weight: 800;
      letter-spacing: -0.025em;
      line-height: 1.2;
    }
    .hero p {
      margin: 0 auto;
      max-width: 540px;
      font-size: 14px;
      color: var(--muted);
    }

    /* Card */
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 18px;
      box-shadow: var(--shadow);
      overflow: hidden;
      transition: background-color 0.3s ease, border-color 0.3s ease, box-shadow 0.3s ease;
    }

    /* Tabs */
    .tabs-bar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 0 22px;
      border-bottom: 1px solid var(--border);
      overflow-x: auto;
      white-space: nowrap;
    }
    .tabs-group { display: flex; align-items: center; gap: 20px; }
    .tab-btn {
      appearance: none;
      border: 0;
      border-bottom: 2px solid transparent;
      background: transparent;
      color: var(--muted);
      font-family: inherit;
      font-size: 14px;
      font-weight: 600;
      padding: 14px 0;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 7px;
      transition: color 0.2s ease, border-color 0.2s ease;
    }
    .tab-btn:hover { color: var(--text); }
    .tab-btn[aria-selected="true"] { color: var(--accent); border-bottom-color: var(--accent); }
    .live-badge {
      font-size: 12px;
      font-weight: 600;
      padding: 1px 6px;
      border-radius: 5px;
      background: var(--accent-soft);
      color: var(--accent);
    }
    .ext-hint { font-size: 12px; color: var(--muted); }

    .panel { padding: 22px; }

    /* Dropzone */
    .dropzone {
      background: var(--surface-2);
      border: 1.5px dashed var(--border-strong);
      border-radius: 14px;
      min-height: 220px;
      padding: 26px 20px;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      text-align: center;
      cursor: pointer;
      transition: background-color 0.22s ease, border-color 0.22s ease, transform 0.22s ease;
    }
    .dropzone:hover, .dropzone:focus-visible {
      border-color: var(--accent);
      background: var(--accent-soft);
      outline: none;
    }
    .dropzone:focus-visible { box-shadow: 0 0 0 3px var(--accent-soft); }
    .dropzone.is-dragover {
      border-color: var(--accent);
      border-style: solid;
      background: var(--accent-soft);
      transform: scale(1.01);
    }

    .state { display: flex; flex-direction: column; align-items: center; width: 100%; max-width: 520px; animation: fadeUp 0.25s ease-out both; }
    .state-icon {
      width: 48px;
      height: 48px;
      border-radius: 13px;
      background: var(--accent-soft);
      color: var(--accent);
      display: flex;
      align-items: center;
      justify-content: center;
      margin-bottom: 12px;
    }
    .state-icon.circle { border-radius: 999px; width: 44px; height: 44px; }
    .state-icon.ok { background: var(--ok-soft); color: var(--ok); }
    .state-icon.err { background: var(--err-soft); color: var(--err); }
    .state-icon svg { width: 22px; height: 22px; }

    .state-title { margin: 0 0 4px; font-size: 16px; font-weight: 700; }
    .state-sub { margin: 0 0 14px; font-size: 12px; color: var(--muted); max-width: 420px; }
    .file-label { font-size: 14px; font-weight: 700; margin: 0 0 2px; max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .file-meta { font-size: 12px; color: var(--muted); margin: 0 0 12px; }

    .progress-track { width: 100%; max-width: 340px; height: 6px; border-radius: 999px; background: var(--surface-3); overflow: hidden; margin-bottom: 10px; }
    .progress-fill { height: 100%; border-radius: 999px; background: var(--accent); transition: width 0.3s ease; }
    .legacy-note {
      font-size: 12px;
      color: var(--warn);
      background: var(--warn-soft);
      padding: 5px 10px;
      border-radius: 7px;
      margin: 0 0 12px;
    }

    /* Before/After Strip */
    .preview-strip {
      width: 100%;
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 10px;
      text-align: left;
      padding: 12px;
      border-radius: 10px;
      background: var(--surface);
      border: 1px solid var(--border);
      margin-bottom: 16px;
    }
    .preview-col { min-width: 0; }
    .preview-label { font-size: 12px; font-weight: 600; color: var(--muted); margin-bottom: 3px; }
    .preview-label.after { color: var(--accent); }
    .preview-val { font-size: 12px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }

    /* Buttons */
    .btn-row { display: flex; flex-wrap: wrap; align-items: center; justify-content: center; gap: 10px; }
    .btn {
      appearance: none;
      font-family: inherit;
      font-size: 12px;
      font-weight: 600;
      padding: 9px 15px;
      border-radius: 9px;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 7px;
      transition: background-color 0.2s ease, transform 0.15s ease, border-color 0.2s ease, color 0.2s ease;
    }
    .btn-primary {
      background: var(--accent);
      color: var(--accent-text);
      border: 1px solid transparent;
      box-shadow: var(--btn-shadow);
    }
    .btn-primary:hover { background: var(--accent-hover); transform: translateY(-1px); }
    .btn-ghost {
      background: transparent;
      color: var(--muted);
      border: 1px solid var(--border);
    }
    .btn-ghost:hover { background: var(--surface-2); color: var(--text); border-color: var(--border-strong); }
    .btn-sm { padding: 5px 10px; border-radius: 7px; }

    /* Options Bar */
    .meta-bar {
      margin-top: 12px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      flex-wrap: wrap;
      font-size: 12px;
      color: var(--muted);
    }
    .options-toggle {
      appearance: none;
      background: transparent;
      border: 0;
      padding: 4px 0;
      font-family: inherit;
      font-size: 12px;
      font-weight: 600;
      color: var(--muted);
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .options-toggle:hover { color: var(--text); }
    .options-toggle svg { width: 14px; height: 14px; transition: transform 0.2s ease; }
    .options-toggle[aria-expanded="true"] svg.chev { transform: rotate(180deg); }

    .options-drawer {
      margin-top: 14px;
      padding-top: 14px;
      border-top: 1px solid var(--border);
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 12px 24px;
      font-size: 12px;
      animation: fadeUp 0.2s ease-out both;
    }
    .opt-item { display: flex; align-items: center; justify-content: space-between; gap: 12px; cursor: pointer; }
    .opt-item span.lbl { font-weight: 500; color: var(--text); }

    .select, .textarea {
      font-family: inherit;
      font-size: 12px;
      background: var(--surface-2);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 8px;
      transition: border-color 0.2s ease, box-shadow 0.2s ease;
    }
    .select { padding: 6px 10px; font-weight: 500; cursor: pointer; }
    .select:focus, .textarea:focus { outline: none; border-color: var(--accent); box-shadow: 0 0 0 3px var(--accent-soft); }

    .toggle-track {
      position: relative;
      width: 34px;
      height: 20px;
      border-radius: 999px;
      background: var(--surface-3);
      border: 1px solid var(--border-strong);
      flex-shrink: 0;
      transition: background-color 0.2s ease, border-color 0.2s ease;
    }
    .toggle-track::after {
      content: '';
      position: absolute;
      top: 2px;
      left: 2px;
      width: 14px;
      height: 14px;
      border-radius: 999px;
      background: var(--surface);
      box-shadow: 0 1px 2px rgba(0,0,0,0.2);
      transition: transform 0.2s cubic-bezier(0.16, 1, 0.3, 1);
    }
    input:checked + .toggle-track { background: var(--accent); border-color: var(--accent); }
    input:checked + .toggle-track::after { transform: translateX(14px); }
    input:focus-visible + .toggle-track { box-shadow: 0 0 0 3px var(--accent-soft); }

    /* Paste Text Tab */
    .text-toolbar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      flex-wrap: wrap;
      margin-bottom: 12px;
      font-size: 12px;
      color: var(--muted);
    }
    .text-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
    .field { display: flex; flex-direction: column; gap: 6px; min-width: 0; }
    .field-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
    .field label { font-size: 12px; font-weight: 600; color: var(--muted); }
    .field label.out { color: var(--accent); }
    .copy-link {
      appearance: none;
      border: 0;
      background: transparent;
      color: var(--accent);
      font-family: inherit;
      font-size: 12px;
      font-weight: 600;
      padding: 0;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 4px;
    }
    .copy-link svg { width: 13px; height: 13px; }
    .textarea { width: 100%; min-height: 185px; padding: 12px; font-size: 14px; resize: vertical; }
    .textarea::placeholder { color: var(--muted); opacity: 0.72; }

    /* Toast */
    .toast {
      margin: 12px auto 0;
      padding: 6px 14px;
      border-radius: 999px;
      background: var(--text);
      color: var(--surface);
      font-size: 12px;
      font-weight: 600;
      opacity: 0;
      pointer-events: none;
      transition: opacity 0.2s ease;
      text-align: center;
      width: fit-content;
    }
    .toast.show { opacity: 1; }

    /* Footer */
    .footer {
      border-top: 1px solid var(--border);
      padding-top: 16px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      flex-wrap: wrap;
      font-size: 12px;
      color: var(--muted);
    }
    .trust { display: inline-flex; align-items: center; gap: 6px; }
    .trust svg { width: 14px; height: 14px; flex-shrink: 0; }
    .footer-links { display: inline-flex; align-items: center; gap: 12px; }
    .footer a { color: var(--text); text-decoration: underline; text-underline-offset: 2px; }
    .footer a:hover { opacity: 0.8; }

    @keyframes spin { to { transform: rotate(360deg); } }
    .spin { animation: spin 0.85s linear infinite; }
    @keyframes fadeUp {
      from { opacity: 0; transform: translateY(6px); }
      to { opacity: 1; transform: translateY(0); }
    }

    @media (max-width: 640px) {
      .shell { padding: 16px 14px 22px; gap: 20px; }
      .header { flex-direction: column; align-items: flex-start; gap: 12px; }
      .header-controls { width: 100%; justify-content: space-between; }
      .theme-lbl { display: none; }
      .ext-hint { display: none; }
      .panel { padding: 16px; }
      .tabs-bar { padding: 0 16px; }
      .options-drawer, .text-grid, .preview-strip { grid-template-columns: 1fr; }
      .btn-row { flex-direction: column; width: 100%; }
      .btn-row .btn { width: 100%; }
      .footer { flex-direction: column; align-items: flex-start; gap: 8px; }
    }
  </style>
</head>
<body data-theme="warm">
  <div class="shell">
    <!-- Header -->
    <header class="header">
      <div class="brand">
        <div class="brand-mark kn" aria-hidden="true">ಅ</div>
        <div>
          <div class="brand-title">NUDI → Unicode</div>
          <div class="brand-sub" data-i18n="brandSub">MI Kannada Document Converter</div>
        </div>
      </div>

      <div class="header-controls">
        <div class="seg" role="group" aria-label="Language">
          <button type="button" class="seg-btn" data-lang="en" aria-pressed="true">EN</button>
          <button type="button" class="seg-btn kn" data-lang="kn" aria-pressed="false">ಕನ್ನಡ</button>
        </div>

        <div class="seg" role="group" aria-label="Color theme">
          <button type="button" class="seg-btn" data-theme-btn="warm" aria-pressed="true" title="Warm Paper">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/></svg>
            <span class="theme-lbl">Paper</span>
          </button>
          <button type="button" class="seg-btn" data-theme-btn="slate" aria-pressed="false" title="Soft Slate">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/></svg>
            <span class="theme-lbl">Slate</span>
          </button>
          <button type="button" class="seg-btn" data-theme-btn="dark" aria-pressed="false" title="Midnight">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/></svg>
            <span class="theme-lbl">Midnight</span>
          </button>
        </div>

        <a class="icon-btn" href="https://github.com/NethenDatascientist/NUDI-to-Unicode-converter" target="_blank" rel="noopener noreferrer" title="View source on GitHub" aria-label="View source on GitHub">
          <svg fill="currentColor" viewBox="0 0 16 16"><path d="M8 0C3.58 0 0 3.58 0 8c0 3.54 2.29 6.53 5.47 7.59.4.07.55-.17.55-.38 0-.19-.01-.82-.01-1.49-2.01.37-2.53-.49-2.69-.94-.09-.23-.48-.94-.82-1.13-.28-.15-.68-.52-.01-.53.63-.01 1.08.58 1.23.82.72 1.21 1.87.87 2.33.66.07-.52.28-.87.51-1.07-1.78-.2-3.64-.89-3.64-3.95 0-.87.31-1.59.82-2.15-.08-.2-.36-1.02.08-2.12 0 0 .67-.21 2.2.82.64-.18 1.32-.27 2-.27.68 0 1.36.09 2 .27 1.53-1.04 2.2-.82 2.2-.82.44 1.1.16 1.92.08 2.12.51.56.82 1.27.82 2.15 0 3.07-1.87 3.75-3.65 3.95.29.25.54.73.54 1.48 0 1.07-.01 1.93-.01 2.2 0 .21.15.46.55.38A8.013 8.013 0 0016 8c0-4.42-3.58-8-8-8z"/></svg>
        </a>
      </div>
    </header>

    <!-- Main Content -->
    <main class="main">
      <div class="hero">
        <h1 data-i18n="heroTitle">Convert NUDI documents to clean Unicode</h1>
        <p data-i18n="heroSub">Upload legacy Kannada Word or Excel files, or paste raw ASCII text directly for instant conversion.</p>
      </div>

      <section class="card">
        <div class="tabs-bar" role="tablist" aria-label="Converter mode">
          <div class="tabs-group">
            <button type="button" id="tabFiles" class="tab-btn" role="tab" aria-selected="true" aria-controls="panelFiles">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M12 18v-6"/><path d="m9 15 3-3 3 3"/></svg>
              <span data-i18n="tabFiles">File Converter</span>
            </button>
            <button type="button" id="tabText" class="tab-btn" role="tab" aria-selected="false" aria-controls="panelText">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 6H3"/><path d="M21 12H8"/><path d="M21 18H8"/><path d="M3 12h.01"/><path d="M3 18h.01"/></svg>
              <span data-i18n="tabText">Paste Text</span>
              <span class="live-badge">Live</span>
            </button>
          </div>
          <span class="ext-hint mono">.doc · .docx · .xls · .xlsx</span>
        </div>

        <!-- PANEL 1: File Converter -->
        <div id="panelFiles" class="panel" role="tabpanel" aria-labelledby="tabFiles">
          <input type="file" id="fileInput" class="hidden" accept=".doc,.docx,.xls,.xlsx" multiple />

          <div id="dropzone" class="dropzone" tabindex="0" role="button" aria-label="Upload Word or Excel file">
            <!-- Idle -->
            <div id="stateIdle" class="state">
              <div class="state-icon">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>
              </div>
              <p class="state-title" data-i18n="dropTitle">Click to choose files or drag &amp; drop here</p>
              <p class="state-sub" data-i18n="dropSub">Supports .DOC, .DOCX, .XLS, .XLSX • Single or batch (up to 10) • Max 30 MB per file</p>
              <span class="btn btn-primary">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 5v14M5 12h14"/></svg>
                <span data-i18n="browseBtn">Select Files</span>
              </span>
            </div>

            <!-- Processing -->
            <div id="stateLoading" class="state hidden">
              <div class="state-icon circle">
                <svg class="spin" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><path d="M21 12a9 9 0 1 1-6.219-8.56"/></svg>
              </div>
              <p id="loadingFilename" class="file-label"></p>
              <p id="loadingMeta" class="file-meta mono"></p>
              <div class="progress-track">
                <div id="loadingBar" class="progress-fill" style="width: 20%;"></div>
              </div>
              <p id="loadingStage" class="state-sub" style="margin-bottom: 10px;"></p>
              <p id="loadingLegacyNote" class="legacy-note hidden" data-i18n="legacyNote">Legacy .doc/.xls files use LibreOffice and may take longer.</p>
              <button type="button" id="cancelBtn" class="btn btn-ghost btn-sm" data-i18n="cancel">Cancel</button>
            </div>

            <!-- Success -->
            <div id="stateSuccess" class="state hidden">
              <div class="state-icon circle ok">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
              </div>
              <p class="state-title" style="color: var(--ok);" data-i18n="doneTitle">Conversion complete</p>
              <p id="successSummary" class="file-meta mono" style="margin-bottom: 14px;"></p>

              <div id="previewStrip" class="preview-strip hidden">
                <div class="preview-col">
                  <div class="preview-label" data-i18n="previewBefore">Original (NUDI)</div>
                  <div id="previewOriginal" class="preview-val mono"></div>
                </div>
                <div class="preview-col">
                  <div class="preview-label after" data-i18n="previewAfter">Output (Unicode)</div>
                  <div id="previewConverted" class="preview-val kn"></div>
                </div>
              </div>

              <div class="btn-row">
                <button type="button" id="downloadBtn" class="btn btn-primary">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
                  <span id="downloadBtnLabel" data-i18n="downloadBtn">Download Converted File</span>
                </button>
                <button type="button" id="resetBtn" class="btn btn-ghost">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/></svg>
                  <span data-i18n="convertAnother">Convert Another</span>
                </button>
              </div>
            </div>

            <!-- Error -->
            <div id="stateError" class="state hidden">
              <div class="state-icon circle err">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>
              </div>
              <p class="state-title" style="color: var(--err);" data-i18n="errTitle">Couldn't convert this file</p>
              <p id="errorMessage" class="state-sub"></p>
              <button type="button" id="errorRetryBtn" class="btn btn-ghost" data-i18n="tryAnother">Try Another File</button>
            </div>
          </div>

          <div class="meta-bar">
            <span data-i18n="tipHint">Tip: You can drop multiple files to download them together as a ZIP.</span>
            <button type="button" id="optionsToggle" class="options-toggle" aria-expanded="false" aria-controls="optionsDrawer">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9c.26.604.852.997 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>
              <span data-i18n="optionsBtn">Options</span>
              <svg class="chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>
            </button>
          </div>

          <div id="optionsDrawer" class="options-drawer hidden">
            <label class="opt-item">
              <span class="lbl" data-i18n="optFont">Output Word font</span>
              <select id="optFont" class="select">
                <option value="Noto Sans Kannada">Noto Sans Kannada</option>
                <option value="Tunga">Tunga (Windows)</option>
                <option value="Nirmala UI">Nirmala UI</option>
                <option value="original">Keep original</option>
              </select>
            </label>
            <label class="opt-item">
              <span class="lbl" data-i18n="optStyle">Preserve bold, italic &amp; colors</span>
              <input id="optStyle" type="checkbox" class="sr-only" checked />
              <span class="toggle-track" aria-hidden="true"></span>
            </label>
            <label class="opt-item">
              <span class="lbl" data-i18n="optHeaders">Include headers, footers &amp; nested tables</span>
              <input id="optHeaders" type="checkbox" class="sr-only" checked />
              <span class="toggle-track" aria-hidden="true"></span>
            </label>
            <label class="opt-item">
              <span class="lbl" data-i18n="optKeepEng">Keep English, URLs &amp; emails untouched</span>
              <input id="optKeepEng" type="checkbox" class="sr-only" checked />
              <span class="toggle-track" aria-hidden="true"></span>
            </label>
          </div>
        </div>

        <!-- PANEL 2: Live Paste Text Converter -->
        <div id="panelText" class="panel hidden" role="tabpanel" aria-labelledby="tabText">
          <div class="text-toolbar">
            <div style="display: flex; gap: 8px; flex-wrap: wrap;">
              <button type="button" id="loadSampleBtn" class="btn btn-ghost btn-sm" data-i18n="loadSample">Load Sample</button>
              <button type="button" id="clearTextBtn" class="btn btn-ghost btn-sm" data-i18n="clear">Clear</button>
            </div>
            <span id="liveStats" class="mono">0 words • 0 ms</span>
          </div>

          <div class="text-grid">
            <div class="field">
              <label for="nudiInput" data-i18n="inputLabel">NUDI / ASCII Input</label>
              <textarea id="nudiInput" class="textarea mono" placeholder="Paste NUDI / Baraha text here (e.g. PÀ£ÁðlPÀ ¸ÀPÁðgÀ)..."></textarea>
            </div>
            <div class="field">
              <div class="field-head">
                <label for="unicodeOutput" class="out" data-i18n="outputLabel">Unicode Kannada Output</label>
                <button type="button" id="copyUnicodeBtn" class="copy-link">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
                  <span id="copyBtnLabel" data-i18n="copy">Copy</span>
                </button>
              </div>
              <textarea id="unicodeOutput" class="textarea kn" readonly placeholder="Converted Unicode Kannada appears live here…"></textarea>
            </div>
          </div>
        </div>
      </section>

      <div id="toast" class="toast" role="status" aria-live="polite"></div>
    </main>

    <!-- Footer -->
    <footer class="footer">
      <div class="trust">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/></svg>
        <span data-i18n="trustNote">Temporary processing only — files are deleted immediately after download.</span>
      </div>
      <div class="footer-links">
        <span>Sanchaya Engine • FastAPI</span>
        <a href="https://github.com/NethenDatascientist/NUDI-to-Unicode-converter" target="_blank" rel="noopener noreferrer">GitHub</a>
      </div>
    </footer>
  </div>

  <script>
    // ============================================================
    // 1. LIVE SANCHAYA NUDI/BARAHA JS ENGINE (Paste Text Tab)
    // ============================================================
    const VOWEL_MAPS = [
      ["A","ಂ"],["B","ಃ"],["CA","ಅಂ"],["CB","ಅಃ"],
      ["C","ಅ"],["D","ಆ"],["E","ಇ"],["F","ಈ"],
      ["G","ಉ"],["H","ಊ"],["IÄ","ಋ"],["IÆ","ೠ"],
      ["J","ಎ"],["K","ಏ"],["L","ಐ"],["M","ಒ"],
      ["N","ಓ"],["O","ಔ"],["x","ಕ್ಷ"],["GY","ಜ್ಞ"]
    ];

    const CONSONANT_MAPS = [
      ["Pï","ಕ್"],["PÀ","ಕ"],["PÁ","ಕಾ"],["Q","ಕಿ"],["QÃ","ಕೀ"],["PÀÄ","ಕು"],["PÀÆ","ಕೂ"],["PÀÈ","ಕೃ"],["PÉ","ಕೆ"],["PÉÃ","ಕೇ"],["PÉÊ","ಕೈ"],["PÉÆ","ಕೊ"],["PÉÆÃ","ಕೋ"],["PË","ಕೌ"],
      ["Sï","ಖ್"],["R","ಖ"],["SÁ","ಖಾ"],["T","ಖಿ"],["TÃ","ಖೀ"],["RÄ","ಖು"],["RÆ","ಖೂ"],["RÈ","ಖೃ"],["SÉ","ಖೆ"],["SÉÃ","ಖೇ"],["SÉÊ","ಖೈ"],["SÉÆ","ಖೊ"],["SÉÆÃ","ಖೋ"],["SË","ಖೌ"],
      ["Uï","ಗ್"],["UÀ","ಗ"],["UÁ","ಗಾ"],["V","ಗಿ"],["VÃ","ಗೀ"],["UÀÄ","ಗು"],["UÀÆ","ಗೂ"],["UÀÈ","ಗೃ"],["UÉ","ಗೆ"],["UÉÃ","ಗೇ"],["UÉÊ","ಗೈ"],["UÉÆ","ಗೊ"],["UÉÆÃ","ಗೋ"],["UË","ಗೌ"],
      ["Wï","ಘ್"],["WÀ","ಘ"],["WÁ","ಘಾ"],["X","ಘಿ"],["XÃ","ಘೀ"],["WÀÄ","ಘು"],["WÀÆ","ಘೂ"],["WÀÈ","ಘೃ"],["WÉ","ಘೆ"],["WÉÃ","ಘೇ"],["WÉÊ","ಘೈ"],["WÉÆ","ಘೊ"],["WÉÆÃ","ಘೋ"],["WË","ಘೌ"],
      ["Yï","ಙ್"],["Y","ಙ"],
      ["Zï","ಚ್"],["ZÀ","ಚ"],["ZÁ","ಚಾ"],["a","ಚಿ"],["aÃ","ಚೀ"],["ZÀÄ","ಚು"],["ZÀÆ","ಚೂ"],["ZÀÈ","ಚೃ"],["ZÉ","ಚೆ"],["ZÉÃ","ಚೇ"],["ZÉÊ","ಚೈ"],["ZÉÆ","ಚೊ"],["ZÉÆÃ","ಚೋ"],["ZË","ಚೌ"],
      ["bï","ಛ್"],["bÀ","ಛ"],["bÁ","ಛಾ"],["c","ಛಿ"],["cÃ","ಛೀ"],["bÀÄ","ಛು"],["bÀÆ","ಛೂ"],["bÀÈ","ಛೃ"],["bÉ","ಛೆ"],["bÉÃ","ಛೇ"],["bÉÊ","ಛೈ"],["bÉÆ","ಛೊ"],["bÉÆÃ","ಛೋ"],["bË","ಛೌ"],
      ["eï","ಜ್"],["d","ಜ"],["eÁ","ಜಾ"],["f","ಜಿ"],["fÃ","ಜೀ"],["dÄ","ಜು"],["dÆ","ಜೂ"],["dÈ","ಜೃ"],["eÉ","ಜೆ"],["eÉÃ","ಜೇ"],["eÉÊ","ಜೈ"],["eÉÆ","ಜೊ"],["eÉÆÃ","ಜೋ"],["eË","ಜೌ"],
      ["gÀhiï","ಝ್"],["gÀhÄ","ಝ"],["gÀhiÁ","ಝಾ"],["jhÄ","ಝಿ"],["jhÄÃ","ಝೀ"],["gÀhÄÄ","ಝು"],["gÀhÄÆ","ಝೂ"],["gÀhÄÈ","ಝೃ"],["gÉhÄ","ಝೆ"],["gÉhÄÃ","ಝೇ"],["gÉhÄÊ","ಝೈ"],["gÉhÆ","ಝೊ"],["gÉhÆÃ","ಝೋ"],["gÀhiË","ಝೌ"],
      ["kï","ಞ್"],["k","ಞ"],
      ["mï","ಟ್"],["l","ಟ"],["mÁ","ಟಾ"],["n","ಟಿ"],["nÃ","ಟೀ"],["lÄ","ಟು"],["lÆ","ಟೂ"],["lÈ","ಟೃ"],["mÉ","ಟೆ"],["mÉÃ","ಟೇ"],["mÉÊ","ಟೈ"],["mÉÆ","ಟೊ"],["mÉÆÃ","ಟೋ"],["mË","ಟೌ"],
      ["oï","ಠ್"],["oÀ","ಠ"],["oÁ","ಠಾ"],["p","ಠಿ"],["pÃ","ಠೀ"],["oÀÄ","ಠು"],["oÀÆ","ಠೂ"],["oÀÈ","ಠೃ"],["oÉ","ಠೆ"],["oÉÃ","ಠೇ"],["oÉÊ","ಠೈ"],["oÉÆ","ಠೊ"],["oÉÆÃ","ಠೋ"],["oË","ಠೌ"],
      ["qï","ಡ್"],["qÀ","ಡ"],["qÁ","ಡಾ"],["r","ಡಿ"],["rÃ","ಡೀ"],["qÀÄ","ಡು"],["qÀÆ","ಡೂ"],["qÀÈ","ಡೃ"],["qÉ","ಡೆ"],["qÉÃ","ಡೇ"],["qÉÊ","ಡೈ"],["qÉÆ","ಡೊ"],["qÉÆÃ","ಡೋ"],["qË","ಡೌ"],
      ["qsï","ಢ್"],["qsÀ","ಢ"],["qsÁ","ಢಾ"],["rü","ಢಿ"],["rüÃ","ಢೀ"],["qsÀÄ","ಢು"],["qsÀÆ","ಢೂ"],["qsÀÈ","ಢೃ"],["qsÉ","ಢೆ"],["qsÉÃ","ಢೇ"],["qsÉÊ","ಢೈ"],["qsÉÆ","ಢೊ"],["qsÉÆÃ","ಢೋ"],["qsË","ಢೌ"],
      ["uï","ಣ್"],["t","ಣ"],["uÁ","ಣಾ"],["tÂ","ಣಿ"],["tÂÃ","ಣೀ"],["tÄ","ಣು"],["tÆ","ಣೂ"],["tÈ","ಣೃ"],["uÉ","ಣೆ"],["uÉÃ","ಣೇ"],["uÉÊ","ಣೈ"],["uÉÆ","ಣೊ"],["uÉÆÃ","ಣೋ"],["uË","ಣೌ"],
      ["vï","ತ್"],["vÀ","ತ"],["vÁ","ತಾ"],["w","ತಿ"],["wÃ","ತೀ"],["vÀÄ","ತು"],["vÀÆ","ತೂ"],["vÀÈ","ತೃ"],["vÉ","ತೆ"],["vÉÃ","ತೇ"],["vÉÊ","ತೈ"],["vÉÆ","ತೊ"],["vÉÆÃ","ತೋ"],["vË","ತೌ"],
      ["xï","ಥ್"],["xÀ","ಥ"],["xÁ","ಥಾ"],["y","ಥಿ"],["yÃ","ಥೀ"],["xÀÄ","ಥು"],["xÀÆ","ಥೂ"],["xÀÈ","ಥೃ"],["xÉ","ಥೆ"],["xÉÃ","ಥೇ"],["xÉÊ","ಥೈ"],["xÉÆ","ಥೊ"],["xÉÆÃ","ಥೋ"],["xË","ಥೌ"],
      ["zï","ದ್"],["zÀ","ದ"],["zÁ","ದಾ"],["¢","ದಿ"],["¢Ã","ದೀ"],["zÀÄ","ದು"],["zÀÆ","ದೂ"],["zÀÈ","ದೃ"],["zÉ","ದೆ"],["zÉÃ","ದೇ"],["zÉÊ","ದೈ"],["zÉÆ","ದೊ"],["zÉÆÃ","ದೋ"],["zË","ದೌ"],
      ["zsï","ಧ್"],["zsÀ","ಧ"],["zsÁ","ಧಾ"],["¢ü","ಧಿ"],["¢üÃ","ಧೀ"],["zsÀÄ","ಧು"],["zsÀÆ","ಧೂ"],["zsÀÈ","ಧೃ"],["zsÉ","ಧೆ"],["zsÉÃ","ಧೇ"],["zsÉÊ","ಧೈ"],["zsÉÆ","ಧೊ"],["zsÉÆÃ","ಧೋ"],["zsË","ಧೌ"],
      ["£ï","ನ್"],["£À","ನ"],["£Á","ನಾ"],["¤","ನಿ"],["¤Ã","ನೀ"],["£ÀÄ","ನು"],["£ÀÆ","ನೂ"],["£ÀÈ","ನೃ"],["£É","ನೆ"],["£ÉÃ","ನೇ"],["£ÉÊ","ನೈ"],["£ÉÆ","ನೊ"],["£ÉÆÃ","ನೋ"],["£Ë","ನೌ"],
      ["¥ï","ಪ್"],["¥À","ಪ"],["¥Á","ಪಾ"],["¦","ಪಿ"],["¦Ã","ಪೀ"],["¥ÀÄ","ಪು"],["¥ÀÅ","ಪು"],["¥ÀÆ","ಪೂ"],["¥ÀÇ","ಪೂ"],["¥ÀÈ","ಪೃ"],["¥É","ಪೆ"],["¥ÉÃ","ಪೇ"],["¥ÉÊ","ಪೈ"],["¥ÉÆ","ಪೊ"],["¥ÉÇ","ಪೊ"],["¥ÉÆÃ","ಪೋ"],["¥ÉÇÃ","ಪೋ"],["¥Ë","ಪೌ"],
      ["¥sï","ಫ್"],["¥sÀ","ಫ"],["¥sÁ","ಫಾ"],["¦ü","ಫಿ"],["¦üÃ","ಫೀ"],["¥sÀÄ","ಫು"],["¥sÀÅ","ಫು"],["¥sÀÆ","ಫೂ"],["¥sÀÇ","ಫೂ"],["¥sÀÈ","ಫೃ"],["¥sÉ","ಫೆ"],["¥sÉÃ","ಫೇ"],["¥sÉÊ","ಫೈ"],["¥sÉÆ","ಫೊ"],["¥sÉÇ","ಫೊ"],["¥sÉÆÃ","ಫೋ"],["¥sÉÇÃ","ಫೋ"],["¥sË","ಫೌ"],
      ["¨ï","ಬ್"],["§","ಬ"],["¨Á","ಬಾ"],["©","ಬಿ"],["©Ã","ಬೀ"],["§Ä","ಬು"],["§Æ","ಬೂ"],["§È","ಬೃ"],["¨É","ಬೆ"],["¨ÉÃ","ಬೇ"],["¨ÉÊ","ಬೈ"],["¨ÉÆ","ಬೊ"],["¨ÉÆÃ","ಬೋ"],["¨Ë","ಬೌ"],
      ["¨sï","ಭ್"],["¨sÀ","ಭ"],["¨sÁ","ಭಾ"],["©ü","ಭಿ"],["©üÃ","ಭೀ"],["¨sÀÄ","ಭು"],["¨sÀÆ","ಭೂ"],["¨sÀÈ","ಭೃ"],["¨sÉ","ಭೆ"],["¨sÉÃ","ಭೇ"],["¨sÉÊ","ಭೈ"],["¨sÉÆ","ಭೊ"],["¨sÉÆÃ","ಭೋ"],["¨sË","ಭೌ"],
      ["ªÀiï","ಮ್"],["ªÀÄ","ಮ"],["ªÀiÁ","ಮಾ"],["«Ä","ಮಿ"],["«ÄÃ","ಮೀ"],["ªÀÄÄ","ಮು"],["ªÀÄÆ","ಮೂ"],["ªÀÄÈ","ಮೃ"],["ªÉÄ","ಮೆ"],["ªÉÄÃ","ಮೇ"],["ªÉÄÊ","ಮೈ"],["ªÉÆ","ಮೊ"],["ªÉÆÃ","ಮೋ"],["ªÀiË","ಮೌ"],
      ["AiÀiï","ಯ್"],["AiÀÄ","ಯ"],["AiÀiÁ","ಯಾ"],["¬Ä","ಯಿ"],["¬ÄÃ","ಯೀ"],["AiÀÄÄ","ಯು"],["AiÀÄÆ","ಯೂ"],["AiÀÄÈ","ಯೃ"],["AiÉÄ","ಯೆ"],["AiÉÄÃ","ಯೇ"],["AiÉÄÊ","ಯೈ"],["AiÉÆ","ಯೊ"],["AiÉÆÃ","ಯೋ"],["AiÀiË","ಯೌ"],
      ["gï","ರ್"],["gÀ","ರ"],["gÁ","ರಾ"],["j","ರಿ"],["jÃ","ರೀ"],["gÀÄ","ರು"],["gÀÆ","ರೂ"],["gÀÈ","ರೃ"],["gÉ","ರೆ"],["gÉÃ","ರೇ"],["gÉÊ","ರೈ"],["gÉÆ","ರೊ"],["gÉÆÃ","ರೋ"],["gË","ರೌ"],
      ["¯ï","ಲ್"],["¯i","ಲ್"],["®","ಲ"],["¯Á","ಲಾ"],["°","ಲಿ"],["°Ã","ಲೀ"],["®Ä","ಲು"],["®Æ","ಲೂ"],["®È","ಲೃ"],["¯É","ಲೆ"],["¯ÉÃ","ಲೇ"],["¯ÉÊ","ಲೈ"],["¯ÉÆ","ಲೊ"],["¯ÉÆÃ","ಲೋ"],["¯Ë","ಲೌ"],
      ["ªï","ವ್"],["ªÀ","ವ"],["ªÁ","ವಾ"],["«","ವಿ"],["«Ã","ವೀ"],["ªÀÅ","ವು"],["ªÀÇ","ವೂ"],["ªÀÈ","ವೃ"],["ªÉ","ವೆ"],["ªÉÃ","ವೇ"],["ªÉÊ","ವೈ"],["ªÉÇ","ವೊ"],["ªÉÇÃ","ವೋ"],["ªË","ವೌ"],
      ["±ï","ಶ್"],["±À","ಶ"],["±Á","ಶಾ"],["²","ಶಿ"],["²Ã","ಶೀ"],["±ÀÄ","ಶು"],["±ÀÆ","ಶೂ"],["±ÀÈ","ಶೃ"],["±É","ಶೆ"],["±ÉÃ","ಶೇ"],["±ÉÊ","ಶೈ"],["±ÉÆ","ಶೊ"],["±ÉÆÃ","ಶೋ"],["±Ë","ಶೌ"],
      ["μï","ಷ್"],["μÀ","ಷ"],["μÁ","ಷಾ"],["¶","ಷಿ"],["¶Ã","ಷೀ"],["μÀÄ","ಷು"],["μÀÆ","ಷೂ"],["μÀÈ","ಷೃ"],["μÉ","ಷೆ"],["μÉÃ","ಷೇ"],["μÉÊ","ಷೈ"],["μÉÆ","ಷೊ"],["μÉÆÃ","ಷೋ"],["μË","ಷೌ"],
      ["¸ï","ಸ್"],["¸À","ಸ"],["¸Á","ಸಾ"],["¹","ಸಿ"],["¹Ã","ಸೀ"],["¸ÀÄ","ಸು"],["¸ÀÆ","ಸೂ"],["¸ÀÈ","ಸೃ"],["¸É","ಸೆ"],["¸ÉÃ","ಸೇ"],["¸ÉÊ","ಸೈ"],["¸ÉÆ","ಸೊ"],["¸ÉÆÃ","ಸೋ"],["¸Ë","ಸೌ"],
      ["ºï","ಹ್"],["ºÀ","ಹ"],["ºÁ","ಹಾ"],["»","ಹಿ"],["»Ã","ಹೀ"],["ºÀÄ","ಹು"],["ºÀÆ","ಹೂ"],["ºÀÈ","ಹೃ"],["ºÉ","ಹೆ"],["ºÉÃ","ಹೇ"],["ºÉÊ","ಹೈ"],["ºÉÆ","ಹೊ"],["ºÉÆÃ","ಹೋ"],["ºË","ಹೌ"],
      ["¼ï","ಳ್"],["¼À","ಳ"],["¼Á","ಳಾ"],["½","ಳಿ"],["½Ã","ಳೀ"],["¼ÀÄ","ಳು"],["¼ÀÆ","ಳೂ"],["¼ÀÈ","ಳೃ"],["¼É","ಳೆ"],["¼ÉÃ","ಳೇ"],["¼ÉÊ","ಳೈ"],["¼ÉÆ","ಳೊ"],["¼ÉÆÃ","ಳೋ"],["¼Ë","ಳೌ"]
    ];

    const A2U_MAP = Object.create(null);
    for (const [k, v] of VOWEL_MAPS) A2U_MAP[k] = v;
    for (const [k, v] of CONSONANT_MAPS) A2U_MAP[k] = v;

    const escapeRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const A2U_KEYS = Object.keys(A2U_MAP).filter(k => k && k !== 'ï').sort((a, b) => b.length - a.length);
    const A2U_MASTER_RE = new RegExp(A2U_KEYS.map(escapeRe).join('|'), 'g');

    const VATTAKSHARA_MAP = {
      "Ì":"ಕ್","Í":"ಖ್","Î":"ಗ್","Ï":"ಘ್","Ð":"ಙ್","Ñ":"ಚ್","Ò":"ಛ್","Ó":"ಜ್","Ô":"ಝ್","Õ":"ಞ್",
      "Ö":"ಟ್","×":"ಠ್","Ø":"ಡ್","Ù":"ಢ್","Ú":"ಣ್","Û":"ತ್","Ü":"ಥ್","Ý":"ದ್","Þ":"ಧ್","ß":"ನ್",
      "à":"ಪ್","á":"ಫ್","â":"ಬ್","ã":"ಭ್","ä":"ಮ್","å":"ಯ್","æ":"ರ್","è":"ಲ್","é":"ವ್","ê":"ಶ್",
      "ë":"ಷ್","ì":"ಸ್","í":"ಹ್","î":"ಳ್","ç":"ರ್","ö":"ಯ್"
    };
    const VATT_MARKER = "\u0001";
    const OTHER_MAP = { "ø":"ೃ", "ñ":"ೄ", "„":"ಽ", "ó":"಼", "ð":"ರ", "ï":"್" };

    const ASCII_VATTAKSHARA = "ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæçèéêëìíîö";
    const DEP_VOWELS = "್ಾಿೀುೂೃೆೇೈೊೋೌ";
    const VATT_REORDER_3_RE = /([ೆೇೊ])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])/g;
    const VATT_REORDER_2_RE = /([ೆೇೊ])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])/g;
    const VATT_REORDER_1_RE = /([ೆೇೊ])([ÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæèéêëìíî])/g;
    const DUP_E_RE = /É{2,}/g;
    const ASPIRATE_VOWEL_RUN = "É(?:ÆÃ|Æ|Ê|Ã)?|À(?:Ä|Å|Æ|Ç|È)?|[ÁË]";
    const ASPIRATE_REORDER_RE = new RegExp(`([¥¨qz])(${ASPIRATE_VOWEL_RUN})s`, 'g');
    const VATTU_VOWEL_RUN = "É(?:ÆÃ|Æ|Ê|Ã)?|À(?:Ä|Å|Æ|Ç|È)?|Â(?:Ã)?|[ÁË]|rü|¢ü|¦ü|©ü|jhÄ|«Ä|Q|T|V|X|a|c|f|n|p|r|w|y|¢|¦|©|j|°|«|²|¶|¹|»|½";
    const VATTU_BEFORE_A_RE = new RegExp(`([${ASCII_VATTAKSHARA}])(${VATTU_VOWEL_RUN})`, 'g');
    const REPH_RE = new RegExp(`([ಕ-ಹೞ])([${DEP_VOWELS}]?)ð`, 'g');
    const CONJUNCT_RE = new RegExp(`([ಕ-ಹೞ])([ಾಿೀುೂೃೄೆೇೈೊೋೌ]?)${VATT_MARKER}([ಕ-ಹೞ])`, 'g');
    const CONJUNCT_TEST_RE = new RegExp(`([ಕ-ಹೞ])([ಾಿೀುೂೃೄೆೇೈೊೋೌ]?)${VATT_MARKER}([ಕ-ಹೞ])`);
    const MULTI_HALANT_RE = /([ಕ-ಹ])(್){2,}/g;
    const ORPHAN_U_RE = /([ಕ-ಹೞ])[ÄÅ]/g;
    const ORPHAN_UU_RE = /([ಕ-ಹೞ])[ÆÇ]/g;
    const ORPHAN_R_RE = /([ಕ-ಹೞ])È/g;
    const DEERGA_RE = /([ಿೆೇೊ])Ã/g;
    const UNI_DEERGA_MAP = { "ಿ":"ೀ", "ೆ":"ೇ", "ೊ":"ೋ" };
    const EMAIL_RE = /[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+/g;
    const URL_RE = /https?:\/\/\S+|www\.\S+/g;
    const ACRONYM_OR_NUM_RE = /^[A-Z0-9\-\.\/]+$|^[0-9\-\.\/]+$/;
    const ASCII_CHECK_RE = /[\x21-\x7E\x80-\xFFµ]/;

    const COMMON_ENGLISH_WORDS = new Set([
      "after","again","all","also","amount","an","and","annexure","answer","any","are","as","assembly","assistant","at","be","been","being","both","bridge","bridges","building","buildings","but","by","can","canal","canals","central","chief","cost","council","crores","date","department","description","district","document","down","each","engineer","estimated","every","executive","few","file","financial","for","from","further","grant","gulbarga","here","honble","how","if","in","into","irrigation","is","it","its","junior","just","kalaburagi","karnataka","lake","lakes","lakhs","major","memo","minister","minor","mla","mlc","more","most","no","nor","nos","not","note","now","of","off","office","officer","on","once","only","or","other","out","over","own","page","para","pmksy","project","question","reference","report","resource","resources","road","roads","rs","rupees","same","scheme","secretary","share","should","sl","smi","so","some","state","sub","subject","such","superintending","taluk","tank","tanks","than","that","the","then","there","these","this","those","to","too","total","up","very","was","water","were","when","where","which","who","whom","whose","why","will","with","works","yadgir","year","years"
    ]);

    function sanchayaNudiWordToUnicode(word) {
      let converted = word.replaceAll("µ", "μ");
      converted = converted.replace(VATT_REORDER_3_RE, "$2$3$4$1");
      converted = converted.replace(VATT_REORDER_2_RE, "$2$3$1");
      converted = converted.replace(VATT_REORDER_1_RE, "$2$1");
      converted = converted.replace(DUP_E_RE, "É");
      converted = converted.replace(ASPIRATE_REORDER_RE, "$1s$2");
      converted = converted.replace(VATTU_BEFORE_A_RE, "$2$1");
      converted = converted.replace(A2U_MASTER_RE, (m) => A2U_MAP[m]);
      converted = converted.replaceAll("À", "");
      converted = converted.replace(REPH_RE, "ರ್$1$2");
      for (const [k, v] of Object.entries(VATTAKSHARA_MAP)) {
        if (converted.includes(k)) converted = converted.replaceAll(k, VATT_MARKER + v.slice(0, -1));
      }
      for (const [k, v] of Object.entries(OTHER_MAP)) {
        if (converted.includes(k)) converted = converted.replaceAll(k, v);
      }
      let guard = 0;
      while (CONJUNCT_TEST_RE.test(converted) && guard < 12) {
        converted = converted.replace(CONJUNCT_RE, "$1್$3$2");
        guard++;
      }
      converted = converted.replaceAll(VATT_MARKER, "್");
      converted = converted.replace(MULTI_HALANT_RE, "$1$2");
      converted = converted.replace(ORPHAN_U_RE, "$1ು");
      converted = converted.replace(ORPHAN_UU_RE, "$1ೂ");
      converted = converted.replace(ORPHAN_R_RE, "$1ೃ");
      converted = converted.replaceAll("A", "ಂ").replaceAll("B", "ಃ");
      converted = converted
        .replaceAll("ÉÆÃ", "ೋ").replaceAll("ÉÆ", "ೊ").replaceAll("ÉÊ", "ೈ")
        .replaceAll("ÉÃ", "ೇ").replaceAll("É", "ೆ").replaceAll("Á", "ಾ").replaceAll("Ë", "ೌ");
      converted = converted.replace(DEERGA_RE, (_, g1) => UNI_DEERGA_MAP[g1] || g1);
      converted = converted.replaceAll("ುÆ", "ೂ");
      return converted;
    }

    function convertSingleToken(token, keepEnglish) {
      const stripped = token.trim();
      if (!stripped || !ASCII_CHECK_RE.test(stripped)) return token;
      if (keepEnglish) {
        const cleaned = stripped.replace(/^[.,;:!?()[\]{}'"-]+|[.,;:!?()[\]{}'"-]+$/g, '').toLowerCase();
        if (ACRONYM_OR_NUM_RE.test(stripped) || COMMON_ENGLISH_WORDS.has(cleaned)) return token;
      }
      if (token.includes("/") && !token.startsWith("http")) {
        return token.split("/").map(p => convertSingleToken(p, keepEnglish)).join("/");
      }
      try {
        return sanchayaNudiWordToUnicode(token);
      } catch {
        return token;
      }
    }

    function transliterateTextSafely(text, keepEnglish = true) {
      if (!text || !text.trim() || !ASCII_CHECK_RE.test(text)) return text;
      let protectedItems = [];
      let temp = text;
      if (keepEnglish) {
        const emails = text.match(EMAIL_RE) || [];
        const urls = text.match(URL_RE) || [];
        protectedItems = emails.concat(urls);
        protectedItems.forEach((item, i) => { temp = temp.replaceAll(item, `_PROTECTED${i}__`); });
      }
      const tokens = temp.split(/(\s+)/);
      let out = tokens.map(tok => (/^\s+$/.test(tok) || (keepEnglish && tok.startsWith("_PROTECTED"))) ? tok : convertSingleToken(tok, keepEnglish)).join("");
      protectedItems.forEach((item, i) => { out = out.replaceAll(`_PROTECTED${i}__`, item); });
      return out;
    }

    // ============================================================
    // 2. BILINGUAL UI DICTIONARY (EN / ಕನ್ನಡ)
    // ============================================================
    const I18N = {
      en: {
        brandSub: "MI Kannada Document Converter",
        heroTitle: "Convert NUDI documents to clean Unicode",
        heroSub: "Upload legacy Kannada Word or Excel files, or paste raw ASCII text directly for instant conversion.",
        tabFiles: "File Converter",
        tabText: "Paste Text",
        dropTitle: "Click to choose files or drag & drop here",
        dropSub: "Supports .DOC, .DOCX, .XLS, .XLSX • Single or batch (up to 10) • Max 30 MB per file",
        browseBtn: "Select Files",
        legacyNote: "Legacy .doc/.xls files use LibreOffice and may take longer.",
        cancel: "Cancel",
        doneTitle: "Conversion complete",
        previewBefore: "Original (NUDI)",
        previewAfter: "Output (Unicode)",
        downloadBtn: "Download Converted File",
        downloadZipBtn: "Download All (.zip)",
        convertAnother: "Convert Another",
        errTitle: "Couldn't convert this file",
        tryAnother: "Try Another File",
        tipHint: "Tip: You can drop multiple files to download them together as a ZIP.",
        optionsBtn: "Options",
        optFont: "Output Word font",
        optStyle: "Preserve bold, italic & colors",
        optHeaders: "Include headers, footers & nested tables",
        optKeepEng: "Keep English, URLs & emails untouched",
        loadSample: "Load Sample",
        clear: "Clear",
        inputLabel: "NUDI / ASCII Input",
        outputLabel: "Unicode Kannada Output",
        copy: "Copy",
        copied: "Copied!",
        trustNote: "Temporary processing only — files are deleted immediately after download.",
        inputPlaceholder: "Paste NUDI / Baraha text here (e.g. PÀ£ÁðlPÀ ¸ÀPÁðgÀ)...",
        outputPlaceholder: "Converted Unicode Kannada appears live here…"
      },
      kn: {
        brandSub: "MI ಕನ್ನಡ ದಾಖಲೆ ಪರಿವರ್ತಕ",
        heroTitle: "ನುಡಿ ದಾಖಲೆಗಳನ್ನು ಶುದ್ಧ ಯೂನಿಕೋಡ್‌ಗೆ ಪರಿವರ್ತಿಸಿ",
        heroSub: "ಹಳೆಯ ಕನ್ನಡ ವರ್ಡ್ ಅಥವಾ ಎಕ್ಸೆಲ್ ಫೈಲ್‌ಗಳನ್ನು ಅಪ್‌ಲೋಡ್ ಮಾಡಿ, ಅಥವಾ ನೇರವಾಗಿ ಪಠ್ಯವನ್ನು ಪೇಸ್ಟ್ ಮಾಡಿ.",
        tabFiles: "ಫೈಲ್ ಪರಿವರ್ತಕ",
        tabText: "ಪಠ್ಯ ಪೇಸ್ಟ್ ಮಾಡಿ",
        dropTitle: "ಫೈಲ್‌ಗಳನ್ನು ಆಯ್ಕೆ ಮಾಡಿ ಅಥವಾ ಇಲ್ಲಿ ಡ್ರಾಗ್ ಮಾಡಿ",
        dropSub: ".DOC, .DOCX, .XLS, .XLSX • ಒಂದೇ ಅಥವಾ ಗರಿಷ್ಠ 10 ಫೈಲ್‌ಗಳು • ಪ್ರತಿ ಫೈಲ್ ಗರಿಷ್ಠ 30 MB",
        browseBtn: "ಫೈಲ್ ಆಯ್ಕೆ ಮಾಡಿ",
        legacyNote: "ಹಳೆಯ .doc/.xls ಫೈಲ್‌ಗಳು LibreOffice ಬಳಸುವುದರಿಂದ ಸ್ವಲ್ಪ ಹೆಚ್ಚು ಸಮಯ ತೆಗೆದುಕೊಳ್ಳಬಹುದು.",
        cancel: "ರದ್ದುಮಾಡಿ",
        doneTitle: "ಪರಿವರ್ತನೆ ಪೂರ್ಣಗೊಂಡಿದೆ",
        previewBefore: "ಮೂಲ (ನುಡಿ)",
        previewAfter: "ಫಲಿತಾಂಶ (ಯೂನಿಕೋಡ್)",
        downloadBtn: "ಫೈಲ್ ಡೌನ್‌ಲೋಡ್ ಮಾಡಿ",
        downloadZipBtn: "ಎಲ್ಲವನ್ನೂ ಡೌನ್‌ಲೋಡ್ ಮಾಡಿ (.zip)",
        convertAnother: "ಮತ್ತೊಂದು ಪರಿವರ್ತಿಸಿ",
        errTitle: "ಈ ಫೈಲ್ ಪರಿವರ್ತಿಸಲು ಸಾಧ್ಯವಾಗಲಿಲ್ಲ",
        tryAnother: "ಬೇರೆ ಫೈಲ್ ಪ್ರಯತ್ನಿಸಿ",
        tipHint: "ಸಲಹೆ: ಹಲವು ಫೈಲ್‌ಗಳನ್ನು ಒಟ್ಟಿಗೆ ಹಾಕಿದರೆ ZIP ಆಗಿ ಡೌನ್‌ಲೋಡ್ ಆಗುತ್ತವೆ.",
        optionsBtn: "ಆಯ್ಕೆಗಳು",
        optFont: "ವರ್ಡ್ ಫಾಂಟ್ ಆಯ್ಕೆ",
        optStyle: "ಬೋಲ್ಡ್, ಇಟಾಲಿಕ್ ಮತ್ತು ಬಣ್ಣ ಉಳಿಸಿ",
        optHeaders: "ಹೆಡರ್, ಫೂಟರ್ ಮತ್ತು ಒಳ ಕೋಷ್ಟಕಗಳು",
        optKeepEng: "ಇಂಗ್ಲಿಷ್ ಪದ, URL, ಇಮೇಲ್ ಹಾಗೆಯೇ ಇಡಿ",
        loadSample: "ಮಾದರಿ ಪಠ್ಯ",
        clear: "ತೆರವುಗೊಳಿಸಿ",
        inputLabel: "ನುಡಿ / ASCII ಪಠ್ಯ",
        outputLabel: "ಯೂನಿಕೋಡ್ ಕನ್ನಡ ಫಲಿತಾಂಶ",
        copy: "ಕಾಪಿ ಮಾಡಿ",
        copied: "ಕಾಪಿಯಾಯಿತು!",
        trustNote: "ತಾತ್ಕಾಲಿಕ ಸಂಸ್ಕರಣೆ ಮಾತ್ರ — ಡೌನ್‌ಲೋಡ್ ನಂತರ ಫೈಲ್‌ಗಳು ತಕ್ಷಣವೇ ಅಳಿಸಲ್ಪಡುತ್ತವೆ.",
        inputPlaceholder: "ನುಡಿ ಪಠ್ಯವನ್ನು ಇಲ್ಲಿ ಪೇಸ್ಟ್ ಮಾಡಿ (ಉದಾ: PÀ£ÁðlPÀ ¸ÀPÁðgÀ)...",
        outputPlaceholder: "ಪರಿವರ್ತಿತ ಯೂನಿಕೋಡ್ ಕನ್ನಡ ಇಲ್ಲಿ ತಕ್ಷಣ ಕಾಣಿಸುತ್ತದೆ…"
      }
    };

    const SAMPLE_NUDI = [
      "PÀ£ÁðlPÀ ¸ÀPÁðgÀ — ¸ÀtÚ ¤ÃgÁªÀj E¯ÁSÉ",
      "PÀ®§ÄgÀV f¯Éè - PMKSY Scheme report 2026",
      "CzsÀåPÀëgÀÄ, ªÀiÁ£Àå ¸ÀaªÀgÀÄ ªÀÄvÀÄÛ EAf¤AiÀÄgï",
      "©üÃªÀÄ £À¢ ¤Ãj£À §¼ÀPÉ test@gov.in https://karnataka.gov.in",
      "¥sÀ® ªÀÄvÀÄÛ PÀÈ¶ PÁAiÀÄðPÀæªÀÄ"
    ].join("\n");

    const MAX_FILE_BYTES = 30 * 1024 * 1024;
    const MAX_BATCH = 10;
    const VALID_EXTS = [".doc", ".docx", ".xls", ".xlsx"];

    let currentLang = localStorage.getItem("preferredLang") || "en";
    let lastBlobUrl = null;
    let lastOutName = null;
    let isBatchResult = false;
    let activeController = null;
    let timerInterval = null;
    let stageTimeout = null;
    let toastTimeout = null;

    // Theme Initialization (respects saved preference, else prefers-color-scheme, else Warm Paper)
    function setTheme(theme) {
      if (!["warm", "slate", "dark"].includes(theme)) theme = "warm";
      document.body.setAttribute("data-theme", theme);
      localStorage.setItem("preferredTheme", theme);
      document.querySelectorAll("[data-theme-btn]").forEach(btn => {
        btn.setAttribute("aria-pressed", String(btn.dataset.themeBtn === theme));
      });
    }
    const savedTheme = localStorage.getItem("preferredTheme");
    if (savedTheme) {
      setTheme(savedTheme);
    } else if (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches) {
      setTheme("dark");
    } else {
      setTheme("warm");
    }
    document.querySelectorAll("[data-theme-btn]").forEach(btn => {
      btn.addEventListener("click", () => setTheme(btn.dataset.themeBtn));
    });

    // Language Initialization
    function applyLanguage(lang) {
      currentLang = I18N[lang] ? lang : "en";
      localStorage.setItem("preferredLang", currentLang);
      const dict = I18N[currentLang];
      document.querySelectorAll("[data-i18n]").forEach(el => {
        const key = el.dataset.i18n;
        if (dict[key]) el.textContent = dict[key];
      });
      document.getElementById("nudiInput").placeholder = dict.inputPlaceholder;
      document.getElementById("unicodeOutput").placeholder = dict.outputPlaceholder;
      document.getElementById("downloadBtnLabel").textContent = isBatchResult ? dict.downloadZipBtn : dict.downloadBtn;
      document.querySelectorAll("[data-lang]").forEach(btn => {
        btn.setAttribute("aria-pressed", String(btn.dataset.lang === currentLang));
      });
    }
    applyLanguage(currentLang);
    document.querySelectorAll("[data-lang]").forEach(btn => {
      btn.addEventListener("click", () => applyLanguage(btn.dataset.lang));
    });

    // Tabs
    const tabFiles = document.getElementById("tabFiles");
    const tabText = document.getElementById("tabText");
    const panelFiles = document.getElementById("panelFiles");
    const panelText = document.getElementById("panelText");
    function switchTab(mode) {
      const files = mode === "files";
      tabFiles.setAttribute("aria-selected", String(files));
      tabText.setAttribute("aria-selected", String(!files));
      panelFiles.classList.toggle("hidden", !files);
      panelText.classList.toggle("hidden", files);
    }
    tabFiles.addEventListener("click", () => switchTab("files"));
    tabText.addEventListener("click", () => switchTab("text"));

    // Options Drawer
    const optionsToggle = document.getElementById("optionsToggle");
    const optionsDrawer = document.getElementById("optionsDrawer");
    optionsToggle.addEventListener("click", () => {
      const isOpen = !optionsDrawer.classList.toggle("hidden");
      optionsToggle.setAttribute("aria-expanded", String(isOpen));
    });

    // Toast
    const toast = document.getElementById("toast");
    function showToast(msg) {
      toast.textContent = msg;
      toast.classList.add("show");
      clearTimeout(toastTimeout);
      toastTimeout = setTimeout(() => toast.classList.remove("show"), 2000);
    }

    // Helpers
    function formatSize(bytes) {
      if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
      return `${Math.max(1, Math.round(bytes / 1024))} KB`;
    }
    function decodeB64Utf8(b64) {
      if (!b64) return "";
      try {
        const bin = atob(b64);
        const bytes = Uint8Array.from(bin, c => c.charCodeAt(0));
        return new TextDecoder("utf-8").decode(bytes);
      } catch {
        return "";
      }
    }
    function triggerDownload(url, filename) {
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
    }

    // Dropzone State Machine
    const dropzone = document.getElementById("dropzone");
    const fileInput = document.getElementById("fileInput");
    const stateIdle = document.getElementById("stateIdle");
    const stateLoading = document.getElementById("stateLoading");
    const stateSuccess = document.getElementById("stateSuccess");
    const stateError = document.getElementById("stateError");

    function clearTimers() {
      clearInterval(timerInterval);
      clearTimeout(stageTimeout);
    }
    function setState(state) {
      [stateIdle, stateLoading, stateSuccess, stateError].forEach(el => el.classList.add("hidden"));
      ({ idle: stateIdle, loading: stateLoading, success: stateSuccess, error: stateError })[state].classList.remove("hidden");
    }
    function showError(msg) {
      clearTimers();
      document.getElementById("errorMessage").textContent = msg;
      setState("error");
    }

    dropzone.addEventListener("click", (e) => {
      if (e.target.closest("button") && !stateIdle.contains(e.target)) return;
      fileInput.click();
    });
    dropzone.addEventListener("keydown", (e) => {
      if ((e.key === "Enter" || e.key === " ") && !stateIdle.classList.contains("hidden")) {
        e.preventDefault();
        fileInput.click();
      }
    });
    fileInput.addEventListener("change", (e) => {
      if (e.target.files.length) handleFiles(e.target.files);
      fileInput.value = "";
    });
    ["dragenter", "dragover"].forEach(ev => dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropzone.classList.add("is-dragover");
    }));
    ["dragleave", "drop"].forEach(ev => dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropzone.classList.remove("is-dragover");
    }));
    dropzone.addEventListener("drop", (e) => {
      if (e.dataTransfer.files.length) handleFiles(e.dataTransfer.files);
    });

    document.getElementById("cancelBtn").addEventListener("click", (e) => {
      e.stopPropagation();
      if (activeController) activeController.abort();
      clearTimers();
      setState("idle");
      showToast("Conversion cancelled");
    });
    document.getElementById("resetBtn").addEventListener("click", (e) => {
      e.stopPropagation();
      clearTimers();
      setState("idle");
    });
    document.getElementById("errorRetryBtn").addEventListener("click", (e) => {
      e.stopPropagation();
      setState("idle");
    });
    document.getElementById("downloadBtn").addEventListener("click", (e) => {
      e.stopPropagation();
      if (lastBlobUrl && lastOutName) triggerDownload(lastBlobUrl, lastOutName);
    });

    async function handleFiles(fileList) {
      const files = Array.from(fileList);
      if (!files.length) return;

      if (files.length > MAX_BATCH) {
        showError(`Please upload at most ${MAX_BATCH} files at a time.`);
        return;
      }
      for (const f of files) {
        const lower = f.name.toLowerCase();
        if (!VALID_EXTS.some(ext => lower.endsWith(ext))) {
          showError(`"${f.name}" is not supported. Upload .doc, .docx, .xls, or .xlsx files.`);
          return;
        }
        if (f.size > MAX_FILE_BYTES) {
          showError(`"${f.name}" is ${formatSize(f.size)}, which exceeds the 30 MB limit. Split the file or re-save as .docx.`);
          return;
        }
      }

      clearTimers();
      if (activeController) activeController.abort();
      activeController = new AbortController();

      const totalBytes = files.reduce((sum, f) => sum + f.size, 0);
      const isBatch = files.length > 1;
      const isLegacy = files.some(f => /\.(doc|xls)$/i.test(f.name));
      const sizeLabel = formatSize(totalBytes);
      const bar = document.getElementById("loadingBar");
      const meta = document.getElementById("loadingMeta");
      const stage = document.getElementById("loadingStage");

      document.getElementById("loadingFilename").textContent = isBatch
        ? `${files.length} files (${files[0].name}…)`
        : files[0].name;
      document.getElementById("loadingLegacyNote").classList.toggle("hidden", !isLegacy);
      bar.style.width = "18%";
      meta.textContent = `${sizeLabel} • 0.0s elapsed`;
      stage.textContent = isLegacy
        ? "Uploading & converting via LibreOffice…"
        : "Uploading & reading document…";
      setState("loading");

      const startTime = performance.now();
      timerInterval = setInterval(() => {
        const s = ((performance.now() - startTime) / 1000).toFixed(1);
        meta.textContent = `${sizeLabel} • ${s}s elapsed`;
      }, 100);

      stageTimeout = setTimeout(() => {
        bar.style.width = "55%";
        stage.textContent = "Transliterating via Sanchaya engine…";
      }, isLegacy ? 1400 : 700);

      const formData = new FormData();
      files.forEach(f => formData.append("files", f));
      try {
        formData.append("tz", Intl.DateTimeFormat().resolvedOptions().timeZone || "Asia/Kolkata");
      } catch {
        formData.append("tz", "Asia/Kolkata");
      }
      formData.append("output_font", document.getElementById("optFont").value);
      formData.append("preserve_style", String(document.getElementById("optStyle").checked));
      formData.append("include_headers_footers", String(document.getElementById("optHeaders").checked));
      formData.append("keep_english", String(document.getElementById("optKeepEng").checked));

      try {
        const resp = await fetch("/convert", {
          method: "POST",
          body: formData,
          signal: activeController.signal
        });
        clearTimers();

        if (!resp.ok) {
          let errText = "Conversion failed. Please try again.";
          try {
            const payload = await resp.json();
            if (payload && payload.detail) errText = payload.detail;
          } catch {}
          showError(errText);
          return;
        }

        bar.style.width = "100%";
        const blob = await resp.blob();
        const elapsedSec = ((performance.now() - startTime) / 1000).toFixed(1);

        let outName = decodeB64Utf8(resp.headers.get("X-Output-Filename"));
        if (!outName) {
          if (isBatch) {
            outName = `kannada_unicode_batch_${files.length}_files.zip`;
          } else {
            const lower = files[0].name.toLowerCase();
            const ext = (lower.endsWith(".doc") || lower.endsWith(".docx")) ? ".docx" : ".xlsx";
            const dot = files[0].name.lastIndexOf(".");
            const base = dot !== -1 ? files[0].name.substring(0, dot) : files[0].name;
            outName = `kannada_unicode_${base}${ext}`;
          }
        }

        const statsParts = [];
        try {
          const stats = JSON.parse(resp.headers.get("X-Convert-Stats") || "{}");
          if (isBatch) statsParts.push(`${stats.files || files.length} files`);
          if (stats.paragraphs) statsParts.push(`${stats.paragraphs} paragraphs`);
          if (stats.tables) statsParts.push(`${stats.tables} tables`);
          if (stats.sheets) statsParts.push(`${stats.sheets} ${stats.sheets === 1 ? "sheet" : "sheets"}`);
          if (stats.cells) statsParts.push(`${stats.cells} cells`);
        } catch {}
        statsParts.push(`${elapsedSec}s`);
        document.getElementById("successSummary").textContent = `${outName} • ${statsParts.join(" • ")}`;

        const prevBefore = decodeB64Utf8(resp.headers.get("X-Preview-Before"));
        const prevAfter = decodeB64Utf8(resp.headers.get("X-Preview-After"));
        const previewStrip = document.getElementById("previewStrip");
        if (prevBefore && prevAfter) {
          document.getElementById("previewOriginal").textContent = prevBefore;
          document.getElementById("previewConverted").textContent = prevAfter;
          previewStrip.classList.remove("hidden");
        } else {
          previewStrip.classList.add("hidden");
        }

        if (lastBlobUrl) window.URL.revokeObjectURL(lastBlobUrl);
        lastBlobUrl = window.URL.createObjectURL(blob);
        lastOutName = outName;
        isBatchResult = isBatch;
        document.getElementById("downloadBtnLabel").textContent = isBatch
          ? I18N[currentLang].downloadZipBtn
          : I18N[currentLang].downloadBtn;

        triggerDownload(lastBlobUrl, lastOutName);
        setState("success");
      } catch (err) {
        clearTimers();
        if (err && err.name === "AbortError") return;
        showError("Network error while reaching the server. Please check your connection and try again.");
      } finally {
        activeController = null;
      }
    }

    // Paste Text Live Converter
    const nudiInput = document.getElementById("nudiInput");
    const unicodeOutput = document.getElementById("unicodeOutput");
    const liveStats = document.getElementById("liveStats");
    const copyBtnLabel = document.getElementById("copyBtnLabel");
    const optKeepEng = document.getElementById("optKeepEng");

    function updateLive() {
      const val = nudiInput.value;
      if (!val.trim()) {
        unicodeOutput.value = "";
        liveStats.textContent = "0 words • 0 ms";
        return;
      }
      const t0 = performance.now();
      const out = transliterateTextSafely(val, optKeepEng.checked);
      const ms = (performance.now() - t0).toFixed(1);
      const words = val.trim().split(/\s+/).length;
      unicodeOutput.value = out;
      liveStats.textContent = `${words} ${words === 1 ? "word" : "words"} • ${ms} ms`;
    }
    nudiInput.addEventListener("input", updateLive);
    optKeepEng.addEventListener("change", updateLive);

    document.getElementById("loadSampleBtn").addEventListener("click", () => {
      nudiInput.value = SAMPLE_NUDI;
      updateLive();
    });
    document.getElementById("clearTextBtn").addEventListener("click", () => {
      nudiInput.value = "";
      updateLive();
      nudiInput.focus();
    });
    document.getElementById("copyUnicodeBtn").addEventListener("click", async () => {
      if (!unicodeOutput.value) return;
      try {
        await navigator.clipboard.writeText(unicodeOutput.value);
      } catch {
        unicodeOutput.select();
        document.execCommand("copy");
      }
      copyBtnLabel.textContent = I18N[currentLang].copied;
      showToast(I18N[currentLang].copied);
      setTimeout(() => { copyBtnLabel.textContent = I18N[currentLang].copy; }, 1600);
    });
  </script>
</body>
</html>
"""
