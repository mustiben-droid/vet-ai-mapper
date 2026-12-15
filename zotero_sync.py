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
    """מחזיר מילון של כל האוספים ותיקיות המשנה עם תצוגת היררכיה."""
    if not _zot:
        return {}
    try:
        cols = _zot.everything(_zot.collections())
        by_key = {c["key"]: c["data"] for c in cols}
        result = {}
        for c in cols:
            key = c["key"]
            data = c["data"]
            parent_key = data.get("parentCollection")
            if parent_key and parent_key in by_key:
                label = f"{by_key[parent_key]['name']} ↳ {data['name']}"
            else:
                label = data["name"]
            result[label] = key
        return result
    except Exception as e:
        st.error(f"שגיאה בחיבור ל-Zotero: {e}")
        return {}


def _get_descendant_collection_keys(_zot, root_key: str) -> list[str]:
    """מאתר את מפתח תיקיית האב יחד עם כל מפתחות תיקיות המשנה שמתחתיה."""
    all_cols = _zot.everything(_zot.collections())
    children_map = {}
    for c in all_cols:
        parent = c["data"].get("parentCollection")
        if parent:
            children_map.setdefault(parent, []).append(c["key"])

    keys = [root_key]
    queue = [root_key]
    while queue:
        curr = queue.pop(0)
        for child_key in children_map.get(curr, []):
            if child_key not in keys:
                keys.append(child_key)
                queue.append(child_key)
    return keys


def fetch_zotero_items(
    _zot,
    collection_key: str = DEFAULT_ZOTERO_COLLECTION,
    include_subcollections: bool = True,
    limit: int | None = None,
) -> list[dict]:
    """שולף את כל הפריטים מזוטרו (כולל תיקיות משנה) ומאתר קובצי PDF מצורפים."""
    if not _zot:
        return []
    try:
        if collection_key:
            target_keys = (
                _get_descendant_collection_keys(_zot, collection_key)
                if include_subcollections
                else [collection_key]
            )
            raw_items_map = {}
            for k in target_keys:
                for it in _zot.everything(_zot.collection_items(k)):
                    raw_items_map[it["key"]] = it
            raw_items = list(raw_items_map.values())
        else:
            raw_items = _zot.everything(_zot.items())
    except Exception as e:
        st.error(f"שגיאה בשליפת פריטים מ-Zotero: {e}")
        return []

    pdf_attachments = {}
    for it in raw_items:
        data = it.get("data", {})
        if data.get("itemType") == "attachment":
            filename = data.get("filename") or data.get("title") or ""
            is_pdf = (
                data.get("contentType") == "application/pdf"
                or filename.lower().endswith(".pdf")
            )
            parent_key = data.get("parentItem")
            if is_pdf and parent_key:
                pdf_attachments[parent_key] = {
                    "attachment_key": data.get("key", ""),
                    "pdf_filename": filename if filename.lower().endswith(".pdf") else f"{parent_key}.pdf",
                }

    parsed = []
    for it in raw_items:
        data = it.get("data", {})
        if data.get("itemType") in ("attachment", "note", "annotation"):
            continue
        item_key = data.get("key", "")
        creators = data.get("creators", [])
        authors = [
            f"{c.get('firstName', '')} {c.get('lastName', '')}".strip() or c.get("name", "")
            for c in creators[:6]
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
                "כתב_עת_או_מוסד": data.get("publicationTitle") or data.get("institution") or data.get("publisher", ""),
                "קישור": data.get("url", ""),
                "תקציר": data.get("abstractNote", ""),
                "attachment_key": att_info.get("attachment_key", ""),
                "pdf_filename": att_info.get("pdf_filename", ""),
                "מקור_איתור": "Zotero",
            }
        )
        if limit and len(parsed) >= limit:
            break
    return parsed


def fetch_zotero_pdf_stream(_zot, attachment_key: str, filename: str) -> io.BytesIO:
    """מוריד את מלוא קובץ ה-PDF מ-Zotero ומחזיר אובייקט BytesIO."""
    pdf_bytes = _zot.file(attachment_key)
    stream = io.BytesIO(pdf_bytes)
    stream.name = filename
    return stream


def upload_pdf_to_drive(drive_service, uploaded_file, folder_id: str) -> str:
    """מעלה קובץ PDF לתיקיית המקורות ב-Google Drive."""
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
