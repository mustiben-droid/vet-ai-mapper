"""Append missing direct PDFs only after a fresh scope and attachment check."""
from urllib.parse import urlsplit

import httpx
import streamlit as st
from bridge_import import ROOT, HOSTS, attach, pages, pdf_link
from bridge_sort import scope


def eligible(row):
    url = row.get("url", "")
    return (row.get("itemType") not in {"attachment", "note", "annotation"}
            and not row.get("deleted") and pdf_link(url)
            and urlsplit(url).netloc in HOSTS and urlsplit(url).scheme == "https")


def is_pdf(d):
    return d.get("itemType") == "attachment" and (
        d.get("contentType") == "application/pdf" or
        any((d.get(f) or "").lower().endswith(".pdf") for f in ("filename", "title")))


def has_pdf(api, key):
    return any(is_pdf(c["data"]) for c in pages(api, f"items/{key}/children"))


def repair(api, uid, token, selected):
    rights = api.get("https://api.zotero.org/keys/current").raise_for_status().json()
    if not rights["access"]["user"].get("write"):
        raise PermissionError()
    allowed = scope({c["key"]: c["data"] for c in pages(api, "collections")})
    results = {}
    for key, original in selected.items():
        try:
            d = api.get("items/"+key).raise_for_status().json()["data"]
            if not eligible(d) or not allowed.intersection(d.get("collections", [])) or d["url"] != original:
                results[key] = "דילוג • מקור השתנה או מחוץ לאוסף"
            elif has_pdf(api, key):
                results[key] = "דילוג • כבר קיים קובץ או קישור PDF"
            elif attach(uid, token, key, original):
                results[key] = "צורף ואומת"
            else:
                results[key] = "לא אומת • בדוק את הקישור ואת הקבצים ב־Zotero"
        except Exception:
            results[key] = "לא אומת • בדוק הרשאת קבצים, זמינות ואחסון"
    return results


def render_repair(client, paths, catalog):
    state = st.session_state
    with st.expander("השלמת PDF למקורות שכבר יובאו"):
        st.caption("סריקה באוסף הדוקטורט בלבד. נבדקים קישורי PDF ישירים מאתרים מאושרים, עד 25 MB. דפי אתר נקראים בנפרד בדוח.")
        if st.button("אתר קישורי PDF חסרים", key="bridge_pdf_scan"):
            state.pop("bridge_missing", None)
            try:
                _, folders = paths(client)
                rows = catalog(client, folders, [ROOT], True)
                candidates = {}
                for key, row in rows.items():
                    if eligible(row):
                        children = client.everything(client.children(key))
                        if not any(is_pdf(c["data"]) for c in children):
                            candidates[key] = row
                state.bridge_missing = candidates
            except Exception:
                st.error("הסריקה לא הושלמה. בדוק חיבור והרשאות.")
        if "bridge_missing" not in state:
            return
        rows = state.bridge_missing
        if not rows:
            st.info("לא נמצאו קישורי PDF ישירים מתאימים ללא קובץ.")
            return
        chosen = st.multiselect("מקורות להשלמה", list(rows), default=list(rows),
                                format_func=lambda k: rows[k].get("title", k)+" · "+k,
                                key="bridge_missing_keys")
        for k in chosen:
            st.text(rows[k]["url"])
        if st.button(f"אשר ניסיון צירוף PDF ל־{len(chosen)} מקורות", disabled=not chosen, key="bridge_pdf_apply"):
            uid = str(st.secrets.get("ZOTERO_USER_ID") or st.secrets.get("ZOTERO_LIBRARY_ID")).strip()
            token = str(st.secrets["ZOTERO_API_KEY"]).strip()
            try:
                with httpx.Client(base_url=f"https://api.zotero.org/users/{int(uid)}/", timeout=30,
                                  headers={"Zotero-API-Key":token, "Zotero-API-Version":"3"}) as api:
                    result = repair(api, uid, token, {k:rows[k]["url"] for k in chosen})
                for k, status in result.items():
                    st.text(rows[k].get("title", k)+" · "+status)
                state.pop("bridge_missing", None)
                for k in ("bridge_result","bridge_online_docs"):
                    state.pop(k, None)
                st.info("לתמונה עדכנית הכן ייצוא חדש.")
            except Exception:
                st.error("בדוק הרשאת כתיבה וחיבור לספרייה.")
