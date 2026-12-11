import base64
import io
import json
import os
from datetime import datetime
import pandas as pd
import plotly.express as px
import streamlit as st
from pypdf import PdfReader
from docx import Document

# Google GenAI SDK
from google import genai
from google.genai import types

# Google Workspace (Sheets & Drive)
import gspread
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# ==========================================
# 1. הגדרות עמוד ועיצוב RTL בעברית
# ==========================================
st.set_page_config(
    page_title="VET-AI Doctoral Mapper | מאגר מחקר השוואתי",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .stApp, .main, [data-testid="stSidebar"] {
        direction: rtl;
        text-align: right;
    }
    h1, h2, h3, h4, p, div, label, span {
        text-align: right;
    }
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea,
    .stSelectbox > div > div {
        direction: rtl;
        text-align: right;
    }
    .stDataFrame {
        direction: rtl;
    }
    [data-testid="stMetricValue"], [data-testid="stMetricLabel"] {
        text-align: right;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# 2. קבועים וסכמת התגיות של הדוקטורט
# ==========================================
COUNTRIES = ["גרמניה", "הולנד", "סינגפור", "ישראל", "השוואתי / בינלאומי"]

SOURCE_TYPES = [
    "מאמר אקדמי (שפיט)",
    "דף מדיניות / אסטרטגיה",
    "חוזר מפמ״ר / הנחיית פיקוח",
    "סילבוס / תכנית לימודים",
    "דוח הערכה אמפירי",
    "מקרה בוחן מוסדי"
]

DOMAINS = [
    "כללי / רוחבי (כלל החינוך המקצועי)",
    "מכונות ומכטרוניקה",
    "תוכנה, תקשוב ונתונים",
    "אוטומציה, ייצור ותיב״ם",
    "אלקטרוניקה וחשמל",
    "אחר"
]

CHAIN_LINKS = [
    "רקע תיאורטי / מסגרת מושגית",
    "1. יעד מדיניות",
    "2. החלטה והנחיה מקצועית",
    "3. מנגנון יישום ותקצוב",
    "4. סילבוס ותכנית לימודים",
    "5. משימת לומד והערכה",
    "6. עדות ליישום ותוצאות"
]

EPISTEMIC_STATUS = ["מתועד", "משוער", "טרם אותר / פער מחקרי"]

ISRAEL_RELEVANCE = [
    "יישום עצמאי במכללה / מגמה",
    "דורש החלטת פיקוח / בחינה (מפמ״ר / מה״ט)",
    "הבדל מבני-מערכתי",
    "מקור ישראלי ישיר"
]

COLUMNS = [
    "ID", "תאריך_הזנה", "כותרת", "מדינה", "סוג_מקור", "שנה", "גוף_מפרסם",
    "תחום_מקצועי", "חוליות_בשרשרת", "סטטוס_סיבתי", "רלוונטיות_לישראל",
    "תמצית_וממצאים", "משימת_לומד_AI_מול_אדם", "השלכות_ליג_יד",
    "ציטוט_APA7", "קישור_Drive"
]

LOCAL_BACKUP_FILE = "vet_ai_db_local.csv"

# ==========================================
# 3. חיבור ל-Google Sheets, Drive ו-Gemini
# ==========================================
def get_secret(key_name: str, fallback_key: str = "") -> str:
    """שליפת מפתח מ-st.secrets או ממשתני סביבה עם תמיכה בשם חלופי."""
    val = st.secrets.get(key_name) or (st.secrets.get(fallback_key) if fallback_key else None)
    if not val:
        val = os.environ.get(key_name) or (os.environ.get(fallback_key) if fallback_key else "")
    return str(val).strip() if val else ""

@st.cache_resource
def init_google_services():
    """מתחבר ל-Google Sheets ו-Drive באמצעות GDRIVE_SERVICE_ACCOUNT_B64."""
    try:
        b64_raw = get_secret("GDRIVE_SERVICE_ACCOUNT_B64")
        if not b64_raw:
            return None, None

        # ניקוי תווים עודפים (כגון סוגר מסולסל או רווחים/ירידות שורה) לפני פענוח Base64
        cleaned_b64 = b64_raw.strip().lstrip("{").rstrip("}").strip()
        sa_json = base64.b64decode(cleaned_b64).decode("utf-8")
        sa_info = json.loads(sa_json)

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]
        creds = Credentials.from_service_account_info(sa_info, scopes=scopes)
        gc = gspread.authorize(creds)
        drive_service = build("drive", "v3", credentials=creds)
        return gc, drive_service
    except Exception as e:
        st.sidebar.warning(f"מצב עבודה מקומי (שגיאת חיבור Cloud): {e}")
        return None, None

def get_gemini_client():
    api_key = get_secret("GOOGLE_API_KEY", "GEMINI_API_KEY")
    if not api_key:
        return None
    return genai.Client(api_key=api_key)

def load_database(gc) -> pd.DataFrame:
    """טוען את הנתונים מ-Google Sheets (MASTER_FILE_ID) או מקובץ CSV מקומי."""
    sheet_id = get_secret("MASTER_FILE_ID", "SHEET_ID")
    if gc and sheet_id:
        try:
            sh = gc.open_by_key(sheet_id)
            ws = sh.sheet1
            records = ws.get_all_records()
            if not records:
                ws.append_row(COLUMNS)
                return pd.DataFrame(columns=COLUMNS)
            df = pd.DataFrame(records)
            for col in COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            return df[COLUMNS]
        except Exception as e:
            st.error(f"שגיאה בטעינת Google Sheet: {e}")

    if os.path.exists(LOCAL_BACKUP_FILE):
        return pd.read_csv(LOCAL_BACKUP_FILE).fillna("")
    return pd.DataFrame(columns=COLUMNS)

def save_record(gc, row_dict: dict):
    """שומר רשומה חדשה ל-Google Sheets (MASTER_FILE_ID) וגם לגיבוי מקומי."""
    row_values = [str(row_dict.get(col, "")) for col in COLUMNS]
    sheet_id = get_secret("MASTER_FILE_ID", "SHEET_ID")

    if gc and sheet_id:
        sh = gc.open_by_key(sheet_id)
        ws = sh.sheet1
        if not ws.row_values(1):
            ws.append_row(COLUMNS)
        ws.append_row(row_values)

    df = load_database(None)
    new_df = pd.DataFrame([row_dict])
    df = pd.concat([df, new_df], ignore_index=True)
    df.to_csv(LOCAL_BACKUP_FILE, index=False, encoding="utf-8-sig")

def upload_pdf_to_drive(drive_service, uploaded_file) -> str:
    """מעלה PDF לתיקייה ב-Shared Drive (GDRIVE_FOLDER_ID) ומחזיר קישור לצפייה."""
    folder_id = get_secret("GDRIVE_FOLDER_ID", "DRIVE_FOLDER_ID")
    if not drive_service or not folder_id:
        return "נשמר מקומית (לא הוגדרה תיקיית Drive)"
    try:
        file_metadata = {
            "name": uploaded_file.name,
            "parents": [folder_id]
        }
        media = MediaIoBaseUpload(
            io.BytesIO(uploaded_file.getvalue()),
            mimetype="application/pdf",
            resumable=True
        )
        created = drive_service.files().create(
            body=file_metadata,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True
        ).execute()
        return created.get("webViewLink", "")
    except Exception as e:
        return f"שגיאת העלאה ל-Drive: {e}"

def extract_text_from_pdf(uploaded_file) -> str:
    reader = PdfReader(io.BytesIO(uploaded_file.getvalue()))
    pages = []
    for i, page in enumerate(reader.pages[:25]):
        txt = page.extract_text() or ""
        pages.append(f"--- עמוד {i+1} ---\n{txt}")
    return "\n".join(pages)

# ==========================================
# 4. מנוע ניתוח ותיוג אוטומטי (Gemini)
# ==========================================
def analyze_document_with_gemini(client, raw_text: str, user_hint: str = "") -> dict:
    prompt_parts = [
        "אתה עוזר מחקר לדוקטורט בחינוך מדעי וטכנולוגי (הטכניון).",
        "נתח את הטקסט הבא העוסק בשילוב כלי AI בחינוך מקצועי-טכנולוגי (VET), וחלץ ממנו מטא-דאטה מובנה בדיוק לפי הסכמה המבוקשת.",
        f"הערת הקשר מהחוקר: {user_hint}",
        "",
        "הנחיות מתודולוגיות מחייבות:",
        "1. אל תמציא ציטוטים או עובדות שאינן בטקסט. אם פרט חסר, ציין 'לא צוין במקור'.",
        "2. הבחן בקפידה בין קשר מתועד ('מתועד'), קשר משוער ('משוער'), לבין חוסר מידע ('טרם אותר / פער מחקרי').",
        "3. כתוב את כל שדות התוכן בעברית אקדמית תקנית (למעט ציטוט APA 7 שיכול להיות באנגלית או עברית בהתאם לשפת המקור).",
        "",
        "החזר תשובה בפורמט JSON בלבד עם המפתחות הבאים:",
        "{",
        f'  "כותרת": "כותרת המסמך או המאמר",',
        f'  "מדינה": "אחת מתוך: {COUNTRIES}",',
        f'  "סוג_מקור": "אחת מתוך: {SOURCE_TYPES}",',
        '  "שנה": "שנת פרסום (מספר)",',
        '  "גוף_מפרסם": "שם משרד החינוך, מכון מחקר (למשל BIBB, SBB, MOE), או כתב עת",',
        f'  "תחום_מקצועי": ["בחירה אחת או יותר מתוך: {DOMAINS}"],',
        f'  "חוליות_בשרשרת": ["בחירה אחת או יותר מתוך: {CHAIN_LINKS}"],',
        f'  "סטטוס_סיבתי": "אחת מתוך: {EPISTEMIC_STATUS}",',
        f'  "רלוונטיות_לישראל": ["בחירה אחת או יותר מתוך: {ISRAEL_RELEVANCE}"],',
        '  "תמצית_וממצאים": "תמצית של 4-6 משפטים: מה הבעיה/מטרה, מי השחקנים, מה הממצא האמפירי או ההנחיה המרכזית.",',
        '  "משימת_לומד_AI_מול_אדם": "פירוט מה הלומד עושה עם AI, מה הוא מאמת/מבצע בעצמו, ואיך נמדדת המיומנות (אם לא מופיע, כתוב טרם אותר במקור זה).",',
        '  "השלכות_ליג_יד": "מה ניתן לאמץ במכללות יג-יד / מגמות טכנולוגיות בישראל, מה דורש אישור פיקוח, ומה ההבדל המבני.",',
        '  "ציטוט_APA7": "ציטוט מלא בפורמט APA 7th edition"',
        "}",
        "",
        "טקסט לניתוח:",
        raw_text[:45000]
    ]
    prompt = "\n".join(prompt_parts)
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.1
        )
    )
    return json.loads(response.text)
