import io
import re
from datetime import datetime

import streamlit as st
from googleapiclient.http import MediaIoBaseUpload
from pyzotero import zotero

DEFAULT_ZOTERO_COLLECTION = "HACT5MW3"


@st.cache_resource
def init_zotero_client():
    uid = st.secrets.get("ZOTERO_USER_ID") or st.secrets.get("ZOTERO_LIBRARY_ID", "")
    api_key = st.secrets.get("ZOTERO_API_KEY", "")
    if not (uid and api_key):
        return None
    return zotero.Zotero(str(uid).strip(), "user", str(api_key).strip())


@st.cache_data(ttl=120)
def load_zotero_collections(_zot) -> dict:
    if not _zot:
        return {}
    try:
        cols = _zot.collections()
        return {c["data"]["name"]: c["key"] for c in cols}
    except Exception as e:
        st.error(
            f"שגיאה בחיבור ל-Zotero (בדוק ש-ZOTERO_USER_ID הוא המספר ולא שם המשתמש, ושלמפתח יש הרשאת קריאה): {e}"
        )
        return {}


def fetch_zotero_items(_zot, collection_key: str = DEFAULT_ZOTERO_COLLECTION, limit: int = 50) -> list[dict]:
    """שולף פריטים מזוטרו ומצמיד לכל פריט את מפתח קובץ ה-PDF המלא אם קיים."""
    if not _zot:
        return []
    try:
        raw_items = (
            _zot.collection_items(collection_key, limit=limit * 2)
            if collection_key
            else _zot.items(limit=limit * 2)
        )
    except Exception as e:
        st.error(f"שגיאה בשליפת פריטים מ-Zotero: {e}")
        return []

    pdf_attachments = {}
    for it in raw_items:
        data = it.get("data", {})
        if data.get("itemType") == "attachment" and data.get("contentType") == "application/pdf":
            parent_key = data.get("parentItem")
            if parent_key:
                pdf_attachments[parent_key] = {
                    "attachment_key": data.get("key", ""),
                    "pdf_filename": data.get("filename") or f"{parent_key}.pdf",
                }

    parsed = []
    for it in raw_items:
        data = it.get("data", {})
        if data.get("itemType") in ("attachment", "note"):
            continue
        item_key = data.get("key", "")
        creators = data.get("creators", [])
        authors = [
            f"{c.get('firstName', '')} {c.get('lastName', '')}".strip() or c.get("name", "")
            for c in creators[:4]
        ]
        year_match = re.search(r"\d{4}", str(data.get("date", "")))
        att_info = pdf_attachments.get(item_key, {})

        parsed.append(
            {
                "zotero_key": item_key,
                "כותרת": data.get("title", "ללא כותרת"),
                "מחברים_או_גוף": ", ".join([a for a in authors if a]) or "לא צוין",
                "שנה": year_match.group(0) if year_match else "",
                "DOI": data.get("DOI", ""),
                "קישור": data.get("url", ""),
                "תקציר": data.get("abstractNote", ""),
                "attachment_key": att_info.get("attachment_key", ""),
                "pdf_filename": att_info.get("pdf_filename", ""),
                "מקור_איתור": "Zotero",
            }
        )
        if len(parsed) >= limit:
            break
    return parsed


def fetch_zotero_pdf_stream(_zot, attachment_key: str, filename: str) -> io.BytesIO:
    """מוריד את מלוא קובץ ה-PDF מ-Zotero ומחזיר אובייקט BytesIO מוכן לקריאה ולהעלאה."""
    pdf_bytes = _zot.file(attachment_key)
    stream = io.BytesIO(pdf_bytes)
    stream.name = filename
    return stream


def upload_pdf_to_drive(drive_service, uploaded_file, folder_id: str) -> str:
    """מעלה קובץ PDF (מהעלאה ידנית או מזוטרו) לתיקיית המקורות ב-Google Drive."""
    if not (drive_service and folder_id and uploaded_file):
        return ""
    file_name = getattr(uploaded_file, "name", f"document_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    file_metadata = {
        "name": file_name,
        "parents": [folder_id],
    }
    uploaded_file.seek(0)
    media = MediaIoBaseUpload(uploaded_file, mimetype="application/pdf", resumable=True)
    created = (
        drive_service.files()
        .create(
            body=file_metadata,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True,
        )
        .execute()
    )
    uploaded_file.seek(0)
    return created.get("webViewLink", "")
