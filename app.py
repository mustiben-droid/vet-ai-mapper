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
    "0. רקע תיאורטי / מסגרת מושגית",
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
    "DOI", "תחום_מקצועי", "חוליות_בשרשרת", "סטטוס_סיבתי", "רלוונטיות_לישראל",
    "תמצית_וממצאים", "משימת_לומד_AI_מול_אדם", "השלכות_ליג_יד", "ציטוט_APA7",
    "קישור_Drive", "שפת_מקור", "ציטוט_מקורי_ועמוד", "אומת_ידנית",
    "הערות_חוקר", "קישור_מקור_מקורי"
]

LOCAL_BACKUP_FILE = "vet_ai_db_local.csv"

# ==========================================
# 3. חיבור ל-Google Sheets, Drive ו-Gemini
# ==========================================
def get_secret(key_name: str, fallback_key: str = "") -> str:
    val = st.secrets.get(key_name) or (st.secrets.get(fallback_key) if fallback_key else None)
    if not val:
        val = os.environ.get(key_name) or (os.environ.get(fallback_key) if fallback_key else "")
    return str(val).strip() if val else ""

@st.cache_resource
def init_google_services():
    try:
        b64_raw = get_secret("GDRIVE_SERVICE_ACCOUNT_B64")
        if not b64_raw:
            return None, None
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
            # ניקוי רווחים נסתרים משמות העמודות בגיליון
            df.columns = [str(c).strip() for c in df.columns]
            for col in COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            return df[COLUMNS]
        except Exception as e:
            st.error(f"שגיאה בטעינת Google Sheet ({type(e).__name__}): {repr(e)}")

    if os.path.exists(LOCAL_BACKUP_FILE):
        df = pd.read_csv(LOCAL_BACKUP_FILE).fillna("")
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[COLUMNS]
    return pd.DataFrame(columns=COLUMNS)

def save_record(gc, row_dict: dict):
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
        '  "כותרת": "כותרת המסמך או המאמר",',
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

def query_filtered_database(client, filtered_df: pd.DataFrame, question: str) -> str:
    records_json = filtered_df.to_dict(orient="records")
    prompt_parts = [
        "אתה אנליסט מחקר אקדמי המלווה הצעת דוקטורט בנושא שילוב AI בחינוך מקצועי-טכנולוגי (VET).",
        "עליך לענות על שאלת החוקר בהתבסס אך ורק על הרשומות המסוננות ממאגר הנתונים המצורף למטה.",
        "",
        "כללי עבודה:",
        "- לכל טענה, ציין בסוגריים את מזהה הרשומה ושם המקור [ID: X | מחבר/גוף, שנה].",
        "- שמור על הפרדה אפיסטמית בין ממצא שסומן כ-[מתועד] לבין ממצא שסומן כ-[משוער] או פער מחקרי.",
        "- הצג השוואה מובנית (טבלאות או סעיפים ברורים) וציין היכן חסרים נתונים במאגר.",
        "- אל תשתמש בידע חיצוני שאינו מופיע ברשומות המצורפות.",
        "",
        f"רשומות המאגר המסוננות ({len(records_json)} פריטים):",
        json.dumps(records_json, ensure_ascii=False, indent=2),
        "",
        "שאלת המחקר / החיתוך המבוקש:",
        question
    ]
    prompt = "\n".join(prompt_parts)
    response = client.models.generate_content(
        model="gemini-2.5-pro",
        contents=prompt,
        config=types.GenerateContentConfig(temperature=0.2)
    )
    return response.text

def export_to_docx(df: pd.DataFrame, analysis_text: str = "") -> bytes:
    doc = Document()
    doc.add_heading("דוח מיפוי מחקרי: שילוב AI בחינוך המקצועי-טכנולוגי", level=1)
    doc.add_paragraph(f"תאריך הפקה: {datetime.now().strftime('%d/%m/%Y')} | סה״כ מקורות בחתך: {len(df)}")

    if analysis_text:
        doc.add_heading("סינתזה והשוואה מחקרית", level=2)
        doc.add_paragraph(analysis_text)

    doc.add_heading("פירוט המקורות במאגר", level=2)
    for _, row in df.iterrows():
        doc.add_heading(f"[{row['מדינה']}] {row['כותרת']} ({row['שנה']})", level=3)
        doc.add_paragraph(f"סוג מקור: {row['סוג_מקור']} | סטטוס סיבתי: {row['סטטוס_סיבתי']}")
        doc.add_paragraph(f"חוליות בשרשרת: {row['חוליות_בשרשרת']}")
        doc.add_paragraph(f"תמצית וממצאים: {row['תמצית_וממצאים']}")
        doc.add_paragraph(f"השלכות לישראל (י״ג–י״ד): {row['השלכות_ליג_יד']}")
        doc.add_paragraph(f"ציטוט APA 7: {row['ציטוט_APA7']}")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

import requests
import trafilatura
from urllib.parse import urlparse, urlunparse

def clean_url(raw_url: str) -> str:
    parsed = urlparse(raw_url.strip())
    return urlunparse((parsed.scheme, parsed.netloc, parsed.path, "", "", ""))

def extract_text_from_url(url: str) -> tuple[str, str]:
    cleaned = clean_url(url)
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "he-IL,he;q=0.9,en-US;q=0.8,en;q=0.7",
    }
    html_content = None
    try:
        resp = requests.get(cleaned, headers=headers, timeout=15)
        if resp.status_code == 200 and resp.text:
            html_content = resp.text
    except Exception:
        pass

    if not html_content:
        html_content = trafilatura.fetch_url(cleaned)

    if not html_content:
        return cleaned, ""

    text = trafilatura.extract(html_content, include_tables=True, include_comments=False) or ""
    return cleaned, text

# ==========================================
# 5. ממשק המשתמש הראשי (Tabs)
# ==========================================
gc, drive_service = init_google_services()
gemini_client = get_gemini_client()
df_db = load_database(gc)

st.title("🎓 מאגר מחקר השוואתי: כלי AI בחינוך המקצועי-טכנולוגי")
st.caption("כלי עזר להצעת דוקטורט | גרמניה • הולנד • סינגפור • ישראל (משרד החינוך וי״ג–י״ד)")

with st.sidebar:
    st.header("מצב המאגר והגדרות")
    st.metric("סה״כ פריטים במאגר", len(df_db))
    sheet_connected = bool(gc and get_secret("MASTER_FILE_ID", "SHEET_ID"))
    if sheet_connected:
        st.success("מחובר ל-Google Sheets & Shared Drive")
    else:
        st.info("מצב עבודה מקומי (CSV)")

    if not gemini_client:
        st.error("חסר GOOGLE_API_KEY ב-Secrets")

    st.divider()
    st.markdown("**מקרא תיוג סיבתי:**")
    st.markdown("- **מתועד:** קיים ביסוס אמפירי או מסמך רשמי מקשר.")
    st.markdown("- **משוער:** קשר סביר אך חלקי / עקיף.")
    st.markdown("- **טרם אותר:** פער מחקרי או היעדר תיעוד.")

tab_ingest, tab_explore, tab_ai, tab_gaps = st.tabs([
    "➕ הזנה ותיוג אוטומטי (AI)",
    "🗂️ סינון, עיון וייצוא (Explorer)",
    "🤖 סוכן חיתוך והשוואה (AI Analyst)",
    "📊 מפת פערים מחקריים (Research Gaps)"
])

with tab_ingest:
    st.subheader("הוספת מקור חדש למאגר (מאמר, חוזר מפמ״ר, דף מדיניות או סילבוס)")

    col_in1, col_in2 = st.columns([1, 1])
    with col_in1:
        uploaded_pdf = st.file_uploader("העלאת קובץ PDF (יישמר אוטומטית ב-Drive)", type=["pdf"])
        user_context_note = st.text_input(
            "הערת הכוונה ל-AI (אופציונלי)",
            placeholder="למשל: חוזר מפמ״ר מכטרוניקה תשפ״ו או מאמר על BIBB בגרמניה"
        )
    with col_in2:
        pasted_text = st.text_area(
            "או הדבקת טקסט / תקציר / קישור ישיר למסמך (URL)",
            height=135,
            placeholder="הדבק כאן קישור (https://...) או טקסט מתוך מסמך מדיניות, מאמר אקדמי או תכנית לימודים..."
        )

    if st.button("✨ נתח וסווג אוטומטית בעזרת Gemini", type="primary"):
        if not gemini_client:
            st.error("יש להגדיר GOOGLE_API_KEY כדי להפעיל את התיוג האוטומטי.")
        else:
            source_text = ""
            detected_url = ""

            if uploaded_pdf:
                with st.spinner("מחלץ טקסט מקובץ ה-PDF..."):
                    source_text = extract_text_from_pdf(uploaded_pdf)
            elif pasted_text.strip():
                raw_val = pasted_text.strip()
                if raw_val.startswith(("http://", "https://")):
                    with st.spinner("שולף את תוכן הדף ומסנן תפריטים..."):
                        detected_url, page_text = extract_text_from_url(raw_val)
                        if page_text:
                            source_text = page_text
                            st.success(f"תוכן הדף חולץ בהצלחה ({len(page_text)} תווים) מתוך: {detected_url}")
                            with st.expander("תצוגה מקדימה של הטקסט שחולץ"):
                                st.text(page_text[:1500] + ("..." if len(page_text) > 1500 else ""))
                        else:
                            st.warning("לא ניתן היה לחלץ טקסט אוטומטית מהקישור. הדבק את הטקסט ידנית או העלה קובץ PDF.")
                else:
                    source_text = raw_val

            if not source_text:
                st.warning("אנא העלה קובץ PDF, הזן קישור תקין או הדבק טקסט לניתוח.")
            else:
                with st.spinner("מנתח את המסמך לפי מתודולוגיית 6 השלבים..."):
                    try:
                        extracted = analyze_document_with_gemini(gemini_client, source_text, user_context_note)
                        if detected_url:
                            extracted["קישור_מקור_מקורי"] = detected_url
                        st.session_state["draft_record"] = extracted
                        st.session_state["draft_pdf"] = uploaded_pdf
                        st.success("הניתוח הושלם! בדוק וערוך את הטיוטה למטה לפני השמירה למאגר.")
                    except Exception as e:
                        st.error(f"שגיאה בניתוח המסמך: {e}")

    draft = st.session_state.get("draft_record", {})
    with st.form("save_record_form"):
        st.markdown("### פרטי הרשומה לשמירה במאגר")
        c1, c2, c3 = st.columns(3)
        with c1:
            f_title = st.text_input("כותרת המסמך *", value=draft.get("כותרת", ""))
            default_country = draft.get("מדינה", COUNTRIES[0])
            f_country = st.selectbox("מדינה *", COUNTRIES, index=COUNTRIES.index(default_country) if default_country in COUNTRIES else 0)
        with c2:
            default_type = draft.get("סוג_מקור", SOURCE_TYPES[0])
            f_type = st.selectbox("סוג מקור *", SOURCE_TYPES, index=SOURCE_TYPES.index(default_type) if default_type in SOURCE_TYPES else 0)
            f_year = st.text_input("שנת פרסום", value=str(draft.get("שנה", datetime.now().year)))
        with c3:
            f_publisher = st.text_input("גוף מפרסם / כתב עת", value=draft.get("גוף_מפרסם", ""))
            default_status = draft.get("סטטוס_סיבתי", EPISTEMIC_STATUS[0])
            f_status = st.selectbox("סטטוס ביסוס סיבתי *", EPISTEMIC_STATUS, index=EPISTEMIC_STATUS.index(default_status) if default_status in EPISTEMIC_STATUS else 0)

        d1, d2, d3 = st.columns(3)
        with d1:
            f_doi = st.text_input("מזהה DOI (ללא קידומת URL)", value=draft.get("DOI", ""))
        with d2:
            f_lang = st.text_input("שפת מקור", value=draft.get("שפת_מקור", "עברית" if f_country == "ישראל" else "אנגלית"))
        with d3:
            f_verified = st.selectbox("אומת ידנית מול המקור?", ["לא", "כן"], index=0)

        m1, m2, m3 = st.columns(3)
        with m1:
            valid_domains = [d for d in draft.get("תחום_מקצועי", []) if d in DOMAINS]
            f_domains = st.multiselect("תחום מקצועי", DOMAINS, default=valid_domains or [DOMAINS[0]])
        with m2:
            valid_links = [l for l in draft.get("חוליות_בשרשרת", []) if l in CHAIN_LINKS]
            f_links = st.multiselect("מיקום בשרשרת מדיניות-פרקטיקה", CHAIN_LINKS, default=valid_links)
        with m3:
            valid_rel = [r for r in draft.get("רלוונטיות_לישראל", []) if r in ISRAEL_RELEVANCE]
            f_rel = st.multiselect("רלוונטיות לישראל / י״ג–י״ד", ISRAEL_RELEVANCE, default=valid_rel)

        f_summary = st.text_area("תמצית וממצאים מרכזיים", value=draft.get("תמצית_וממצאים", ""), height=110)
        f_task = st.text_area("פירוט משימת לומד (AI מול אימות אנושי והערכה)", value=draft.get("משימת_לומד_AI_מול_אדם", ""), height=90)
        f_israel = st.text_area("השלכות והיתכנות יישום בישראל (משרד החינוך / מכללות י״ג–י״ד)", value=draft.get("השלכות_ליג_יד", ""), height=90)
        f_quote = st.text_input("ציטוט מפתח בשפת המקור + מספר עמוד לאימות", value=draft.get("ציטוט_מקורי_ועמוד", ""))
        f_notes = st.text_input("הערות חוקר", value=draft.get("הערות_חוקר", ""))
        f_apa = st.text_input("ציטוט תקני (APA 7th)", value=draft.get("ציטוט_APA7", ""))
        f_manual_link = st.text_input("קישור מקור מקורי (URL)", value=draft.get("קישור_מקור_מקורי", ""))

        submitted = st.form_submit_button("💾 שמור רשומה למאגר (Google Sheets & Drive)", type="primary")
        if submitted:
            if not f_title.strip():
                st.error("חובה להזין כותרת למסמך.")
            else:
                drive_url = ""
                if st.session_state.get("draft_pdf"):
                    with st.spinner("מעלה קובץ PDF ל-Google Drive..."):
                        drive_url = upload_pdf_to_drive(drive_service, st.session_state["draft_pdf"])

                ids = pd.to_numeric(df_db["ID"], errors="coerce") if not df_db.empty and "ID" in df_db.columns else pd.Series(dtype=float)
                next_id = int(ids.max() + 1) if ids.notna().any() else 1

                new_row = {
                    "ID": next_id,
                    "תאריך_הזנה": datetime.now().strftime("%Y-%m-%d"),
                    "כותרת": f_title.strip(),
                    "מדינה": f_country,
                    "סוג_מקור": f_type,
                    "שנה": f_year.strip(),
                    "גוף_מפרסם": f_publisher.strip(),
                    "DOI": f_doi.strip(),
                    "תחום_מקצועי": ", ".join(f_domains),
                    "חוליות_בשרשרת": ", ".join(f_links),
                    "סטטוס_סיבתי": f_status,
                    "רלוונטיות_לישראל": ", ".join(f_rel),
                    "תמצית_וממצאים": f_summary.strip(),
                    "משימת_לומד_AI_מול_אדם": f_task.strip(),
                    "השלכות_ליג_יד": f_israel.strip(),
                    "ציטוט_APA7": f_apa.strip(),
                    "קישור_Drive": drive_url,
                    "שפת_מקור": f_lang.strip(),
                    "ציטוט_מקורי_ועמוד": f_quote.strip(),
                    "אומת_ידנית": f_verified,
                    "הערות_חוקר": f_notes.strip(),
                    "קישור_מקור_מקורי": f_manual_link.strip()
                }
                save_record(gc, new_row)
                st.session_state.pop("draft_record", None)
                st.session_state.pop("draft_pdf", None)
                st.success(f"הרשומה '{f_title}' נשמרה בהצלחה למאגר (ID {next_id})!")
                st.rerun()
with tab_explore:
    st.subheader("חיתוך ועיון במקורות המאגר")

    if df_db.empty:
        st.info("המאגר עדיין ריק. עבור ללשונית 'הזנה ותיוג אוטומטי' כדי להוסיף את המקור הראשון (או ייבא את seed_data.csv לגיליון).")
    else:
        fc1, fc2, fc3, fc4 = st.columns(4)
        with fc1:
            sel_countries = st.multiselect("סינון לפי מדינה", COUNTRIES, default=COUNTRIES)
        with fc2:
            sel_types = st.multiselect("סינון לפי סוג מקור", SOURCE_TYPES, default=SOURCE_TYPES)
        with fc3:
            sel_link = st.selectbox("חוליה בשרשרת", ["הכל"] + CHAIN_LINKS)
        with fc4:
            sel_status = st.multiselect("סטטוס סיבתי", EPISTEMIC_STATUS, default=EPISTEMIC_STATUS)

        search_kw = st.text_input("חיפוש חופשי בכותרת, תמצית או ציטוט", placeholder="הקלד מילת מפתח (למשל: BIBB, מכונות, הערכה, IHK)...")

        filtered_df = df_db[
            (df_db["מדינה"].isin(sel_countries)) &
            (df_db["סוג_מקור"].isin(sel_types)) &
            (df_db["סטטוס_סיבתי"].isin(sel_status))
        ]
        if sel_link != "הכל":
            filtered_df = filtered_df[filtered_df["חוליות_בשרשרת"].str.contains(sel_link, na=False, regex=False)]
        if search_kw.strip():
            mask = (
                filtered_df["כותרת"].astype(str).str.contains(search_kw, case=False, na=False) |
                filtered_df["תמצית_וממצאים"].astype(str).str.contains(search_kw, case=False, na=False) |
                filtered_df["ציטוט_APA7"].astype(str).str.contains(search_kw, case=False, na=False)
            )
            filtered_df = filtered_df[mask]

        st.markdown(f"**מוצגות {len(filtered_df)} רשומות מתוך {len(df_db)}:**")
        st.dataframe(filtered_df, use_container_width=True, hide_index=True)

        exp1, exp2 = st.columns(2)
        with exp1:
            docx_bytes = export_to_docx(filtered_df, st.session_state.get("last_ai_analysis", ""))
            st.download_button(
                label="📄 ייצוא החתך לקובץ Word (.docx)",
                data=docx_bytes,
                file_name=f"VET_AI_Review_{datetime.now().strftime('%Y%m%d')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        with exp2:
            csv_bytes = filtered_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button(
                label="📊 ייצוא החתך ל-CSV (לניתוח חיצוני)",
                data=csv_bytes,
                file_name=f"VET_AI_Data_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv"
            )

        st.session_state["active_filtered_df"] = filtered_df

with tab_ai:
    st.subheader("🤖 סוכן חיתוך והשוואה מבוסס-מאגר (Grounded Research Analyst)")
    st.markdown("הסוכן מנתח **אך ורק את הרשומות המסוננות בלשונית 'סינון ועיון'** (כדי למנוע הזיות ולשמור על תוקף אקדמי).")

    active_df = st.session_state.get("active_filtered_df", df_db)
    st.info(f"היקף הניתוח הנוכחי: **{len(active_df)} רשומות** מתוך המאגר.")

    preset_queries = {
        "בחר תבנית ניתוח מוכנה (או כתוב שאלה חופשית למטה)...": "",
        "השוואת מנגנוני הערכה ובחינות בין המדינות": "השווה בין מנגנוני ההערכה והבחינות (חוליה 5) בכל המדינות המופיעות בחתך. כיצד מפרידים בין תוצר AI למיומנות עצמאית של הלומד?",
        "מיפוי פערי מדיניות-פרקטיקה (Policy-to-Practice Gaps)": "זהה היכן בשרשרת (חוליות 1 עד 6) קיימים פערים מתועדים או קשרים משוערים בלבד, והסבר מה המשמעות להצעת הדוקטורט.",
        "גזירת המלצות יישומיות למכללות י״ג–י״ד בישראל": "סכם את הממצאים הרלוונטיים ביותר למכללות י״ג–י״ד ולמגמות הטכנולוגיות של משרד החינוך בישראל, תוך הפרדה בין מה שניתן ליישם מיידית לבין מה שדורש החלטת מפמ״ר/מה״ט.",
        "כתיבת פסקת סקירת ספרות משווה (טיוטה להצעת מחקר)": "כתוב טיוטה אקדמית רציפה של סקירת ספרות השוואתית המבוססת על הרשומות הללו, כולל הפניות מדויקות למקורות."
    }

    chosen_preset = st.selectbox("תבניות שאילתה לדוקטורט:", list(preset_queries.keys()))
    user_q = st.text_area(
        "שאלת המחקר / בקשת הניתוח:",
        value=preset_queries[chosen_preset],
        height=100,
        placeholder="למשל: השווה בין התפקיד של גופי תעשייה (כמו IHK בגרמניה ו-SBB בהולנד) לבין המצב בישראל..."
    )

    if st.button("🔍 הפעל ניתוח השוואתי", type="primary"):
        if active_df.empty:
            st.warning("אין רשומות בחתך הנוכחי לניתוח.")
        elif not gemini_client:
            st.error("חסר GOOGLE_API_KEY.")
        elif not user_q.strip():
            st.warning("אנא הזן שאלת ניתוח.")
        else:
            with st.spinner("מבצע הצלבה וניתוח עומק על הרשומות המסוננות..."):
                try:
                    analysis_res = query_filtered_database(gemini_client, active_df, user_q.strip())
                    st.session_state["last_ai_analysis"] = analysis_res
                    st.markdown("---")
                    st.markdown(analysis_res)
                except Exception as e:
                    st.error(f"שגיאה בהרצת הניתוח: {e}")

with tab_gaps:
    st.subheader("📊 מפת כיסוי ופערים מחקריים (מדינה × חוליה בשרשרת)")
    if df_db.empty:
        st.info("הוסף רשומות למאגר כדי לראות את מפת הכיסוי המחקרי.")
    else:
        matrix_rows = []
        for country in COUNTRIES[:4]:
            c_df = df_db[df_db["מדינה"] == country]
            row_counts = {"מדינה": country}
            for link in CHAIN_LINKS:
                count = c_df["חוליות_בשרשרת"].astype(str).str.contains(link, na=False, regex=False).sum()
                row_counts[link] = int(count)
            matrix_rows.append(row_counts)

        df_matrix = pd.DataFrame(matrix_rows).set_index("מדינה")
        fig = px.imshow(
            df_matrix,
            text_auto=True,
            aspect="auto",
            color_continuous_scale="Blues",
            labels=dict(x="חוליה בשרשרת המדיניות–פרקטיקה", y="מדינה", color="מספר מקורות")
        )
        fig.update_layout(title="התפלגות המקורות במאגר לפי מדינה וחוליה בשרשרת")
        st.plotly_chart(fig, use_container_width=True)
        st.caption("תאים עם ערך 0 או 1 מצביעים על פערים מחקריים (Research Gaps) שניתן להדגיש בהצעת הדוקטורט.")
