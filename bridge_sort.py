"""Local, reviewable, additive classification of research items."""
import re
from uuid import uuid4

import httpx
import streamlit as st
from pyzotero import zotero
from bridge_import import ROOT, pages

RULES = {
    "Germany": r"germany|german|deutschland|deutsche\w*|bibb|גרמניה|בגרמניה",
    "Netherlands": r"netherlands|dutch|nederland\w*|npuls|kennisnet|הולנד|בהולנד",
    "Singapore": r"singapore\w*|סינגפור|בסינגפור",
    "Israel": r"israel\w*|ישראל\w*|בישראל",
    "International & Comparative Studies": r"cross[- ]national|cross[- ]country|comparative study|international comparison|השוואה בין מדינות",
    "AI in CAD & Engineering Design": r"cad|solidworks|engineering design|computer.aided design|parametric design|תכן הנדסי|תיב.ם",
    "Assessment & Professional Competencies": r"assessment\w*|competenc\w*|rubric\w*|bewertung|kompetenz\w*|beoordeling|הערכה|כשירות|מיומנויות",
    "Theoretical Framework": r"conceptual framework|theoretical framework|learning theor\w*|מסגרת תאורטית|מסגרת תיאורטית",
}
COUNTRIES = dict(zip(list(RULES)[:4], ["גרמניה", "הולנד", "סינגפור", "ישראל"]))
PENDING = "Pending Classification"
NAMES = [*RULES, PENDING]


def suggest(row, body=""):
    title = " ".join([row.get("title", ""), *row.get("tags", [])])
    abstract = row.get("abstractNote", "")
    hits = {}
    for name, rule in RULES.items():
        pattern = re.compile(r"(?<!\w)(?:" + rule + r")(?!\w)", re.I)
        for source, text, minimum in [("כותרת/תגיות", title, 1), ("תקציר", abstract, 1), ("PDF", body, 4)]:
            matches = pattern.findall(text)
            if len(matches) >= minimum:
                hits[name] = source + " · " + matches[0]
                break
    if not re.search(r"\b(ai|genai|llms?|artificial intelligence|ki|chatgpt|claude)\b|בינה מלאכותית",
                     " ".join([title, abstract, body]), re.I):
        hits.pop("AI in CAD & Engineering Design", None)
    if len(hits.keys() & COUNTRIES.keys()) >= 2:
        hits.setdefault("International & Comparative Studies", "אזכור מספר מדינות")
    if not hits.keys() & COUNTRIES.keys() and NAMES[4] not in hits:
        hits[PENDING] = "מדינה לא זוהתה"
    return hits


def scope(folders):
    if ROOT not in folders:
        raise ValueError("missing root")
    keys = {ROOT}
    while True:
        more = {k for k, d in folders.items() if d.get("parentCollection") in keys} - keys
        if not more:
            return keys
        keys.update(more)


def targets(folders):
    keys = scope(folders) - {ROOT}
    found = {}
    for name in NAMES:
        aliases = {name.casefold(), COUNTRIES.get(name, name), "holland" if name == "Netherlands" else name}
        matches = [k for k in keys if folders[k]["name"].strip().casefold() in aliases]
        if len(matches) > 1:
            raise ValueError("ambiguous folder")
        if matches:
            found[name] = matches[0]
    return found


def apply(api, expected, changes):
    folders = {x["key"]: x["data"] for x in pages(api, "collections")}
    allowed = scope(folders)
    dest = targets(folders)
    if dest != expected:
        raise ValueError("refresh")
    count = skipped = 0
    for key, names in changes.items():
        if not names or not set(names) <= set(NAMES):
            continue
        path = "items/" + key
        item = api.get(path).raise_for_status().json()
        old = item["data"]["collections"]
        if not allowed.intersection(old) or item["data"].get("deleted"):
            skipped += 1
            continue
        for name in names:
            if name not in dest:
                result = api.post("collections", json=[dict(name=name, parentCollection=ROOT)]).raise_for_status().json()
                dest[name] = result["successful"]["0"]["key"]
        new = sorted({dest[n] for n in names} - set(old))
        if not new:
            continue
        api.patch(path, json={"collections": old + new},
                  headers={"If-Unmodified-Since-Version": str(item["version"])}).raise_for_status()
        saved = api.get(path).raise_for_status().json()["data"]["collections"]
        if not set(old + new).issubset(saved):
            raise ValueError("verification")
        count += 1
    return count, skipped


def render_sort(catalog, documents, paths):
    state = st.session_state
    with st.expander("מיון אוטומטי של ספריית המחקר"):
        st.caption("הצעות לפי מילות מפתח בכותרת, בתגיות ובתקציר. אזכור מדינה לא תמיד מעיד היכן נערך המחקר. אין שליחה למודל חיצוני.")
        full = st.checkbox("סרוק גם טקסט בקובצי PDF זמינים (עשוי לקחת זמן)", key="bridge_scan_pdf")
        uid = str(st.secrets.get("ZOTERO_USER_ID") or st.secrets.get("ZOTERO_LIBRARY_ID")).strip()
        token = str(st.secrets["ZOTERO_API_KEY"]).strip()
        if st.button("הכן תצוגה מקדימה למיון", key="bridge_scan"):
            state.pop("bridge_sort", None)
            try:
                client = zotero.Zotero(uid, "user", token)
                labels, folders = paths(client)
                dest = targets(folders)
                rows = catalog(client, folders, [ROOT], True)
                table = []
                bar = st.progress(0)
                for i, (key, row) in enumerate(rows.items()):
                    body, status = "", ""
                    if full:
                        try:
                            docs = list(documents(client, row))
                            body = " ".join(p["text"] for doc in docs for p in doc["pages"])
                            status = "נקרא" if body.strip() else "אין טקסט"
                            if any(d["status"] != "ok" for d in docs):
                                status = "חלקי או נכשל"
                        except Exception:
                            status = "נכשל"
                    hits = suggest(row, body)
                    table.append({"כותרת": row.get("title", key), "מזהה": key, "בסיס להצעה": " | ".join(hits.values()),
                                  "PDF": status, **{n: n in hits for n in NAMES}})
                    bar.progress((i+1)/len(rows))
                bar.empty()
                state.bridge_sort = (uuid4().hex, full, table, dest, labels)
            except Exception:
                st.error("הסריקה נעצרה. בדוק חיבור, גישה לאוסף המחקר ושמות תיקיות כפולים.")
        if "bridge_sort" not in state:
            return
        run, mode, table, dest, labels = state.bridge_sort
        if mode != full or not table:
            st.info("אין תוצאות להצגה. הפעל סריקה מחדש לאחר שינוי האפשרויות.")
            return
        st.write("סמן את השיוכים שברצונך להוסיף. ביטול סימון אינו מסיר שיוך קיים. גלול לצדדים כדי לראות את כל העמודות.")
        edited = st.data_editor(table, disabled=["כותרת", "מזהה", "בסיס להצעה", "PDF"],
                                hide_index=True, key="bridge_edit_"+run)
        changes = {r["מזהה"]: [n for n in NAMES if r[n]] for r in edited}
        for name in NAMES:
            total = sum(name in names for names in changes.values())
            if total:
                st.text(f"{total} · " + (labels[dest[name]] if name in dest else name + " (תיקייה חדשה באוסף המחקר)"))
        if st.button("אשר הוספת שיוכים ויצירת תיקיות חסרות", disabled=not any(changes.values()), key="bridge_apply_"+run):
            state.pop("bridge_sort", None)
            try:
                with httpx.Client(base_url=f"https://api.zotero.org/users/{int(uid)}/", timeout=30,
                                  headers={"Zotero-API-Key": token, "Zotero-API-Version": "3"}) as api:
                    rights = api.get("https://api.zotero.org/keys/current").raise_for_status().json()
                    if not rights["access"]["user"].get("write"):
                        st.error("למפתח Zotero אין הרשאת כתיבה.")
                        return
                    count, skipped = apply(api, dest, changes)
                st.success(f"אומתו שינויים ב־{count} פריטים. דילוגים עקב שינוי באוסף או מחיקה: {skipped}. רענן אוספים להצגת התיקיות.")
            except Exception:
                st.error("השמירה נעצרה. ייתכן שחלק מהשיוכים נשמרו. רענן אוספים וסרוק מחדש לפני ניסיון נוסף.")
