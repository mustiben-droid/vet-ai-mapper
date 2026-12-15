import io
import streamlit as st
from pyzotero import zotero
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


@st.cache_resource
def get_zotero_client():
    """מאתחל חיבור לספריית Zotero האישית."""
    return zotero.Zotero(
        library_id=st.secrets["ZOTERO_LIBRARY_ID"],
        library_type="user",
        api_key=st.secrets["ZOTERO_API_KEY"],
    )


@st.cache_resource
def get_drive_service():
    """מאתחל חיבור ל-Google Drive API עם הרשאות כתיבה."""
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = service_account.Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    return build("drive", "v3", credentials=creds)


def list_zotero_collections() -> dict[str, str]:
    """מחזיר מילון של {שם האוסף: מזהה האוסף} מתוך Zotero."""
    zot = get_zotero_client()
    collections = zot.collections()
    return {col["data"]["name"]: col["key"] for col in collections}


def get_items_with_pdfs_from_collection(collection_key: str) -> list[dict]:
    """
    שולף את כל הפריטים מתוך אוסף מוגדר ב-Zotero ומאתר עבור כל פריט
    את קובץ ה-PDF המצורף (Attachment) ואת מטא-הנתונים הביבליוגרפיים.
    """
    zot = get_zotero_client()
    items = zot.collection_items(collection_key)
    
    # מיפוי פריטי-אב (מאמרים/דוחות) וקובצי PDF מצורפים
    parent_items = {}
    pdf_attachments = {}
    
    for item in items:
        data = item["data"]
        item_type = data.get("itemType")
        if item_type == "attachment" and data.get("contentType") == "application/pdf":
            parent_key = data.get("parentItem")
            if parent_key:
                pdf_attachments[parent_key] = {
                    "attachment_key": item["key"],
                    "filename": data.get("filename", f"{parent_key}.pdf"),
                }
        elif item_type not in ("attachment", "note"):
            creators = data.get("creators", [])
            authors = ", ".join(
                f"{c.get('lastName', '')} {c.get('firstName', '')}".strip()
                for c in creators
            )
            parent_items[item["key"]] = {
                "key": item["key"],
                "title": data.get("title", "ללא כותרת"),
                "authors": authors,
                "date": data.get("date", ""),
                "doi": data.get("DOI", ""),
                "url": data.get("url", ""),
                "publication": data.get("publicationTitle") or data.get("institution", ""),
            }
            
    results = []
    for key, meta in parent_items.items():
        if key in pdf_attachments:
            meta.update(pdf_attachments[key])
            results.append(meta)
            
    return results


def fetch_pdf_bytes_from_zotero(attachment_key: str) -> bytes:
    """מוריד את הבינארי המלא של קובץ ה-PDF משרתי Zotero Cloud."""
    zot = get_zotero_client()
    return zot.file(attachment_key)


def upload_bytes_to_drive(pdf_bytes: bytes, filename: str, folder_id: str) -> str:
    """מעלה את קובץ ה-PDF לתיקיית המקורות ב-Google Drive ומחזיר קישור צפייה."""
    drive_service = get_drive_service()
    file_metadata = {
        "name": filename,
        "parents": [folder_id],
    }
    media = MediaIoBaseUpload(
        io.BytesIO(pdf_bytes),
        mimetype="application/pdf",
        resumable=True,
    )
    created_file = (
        drive_service.files()
        .create(
            body=file_metadata,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True,
        )
        .execute()
    )
    return created_file.get("webViewLink", "")
