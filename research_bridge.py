"""Zotero bridge. Keep generated data in this Streamlit session."""
import hmac
import io
import json
from datetime import datetime, timezone

import streamlit as st
from pypdf import PdfReader


def paths(client):
    folders = {c["key"]: c["data"] for c in client.everything(client.collections())}
    labels = {}
    for key in folders:
        chain, current = [], key
        while current in folders and current not in chain:
            chain.append(current)
            current = folders[current].get("parentCollection")
        labels[key] = " / ".join(folders[k]["name"] for k in reversed(chain)) + f" [{key}]"
    return labels, folders


def catalog(client, folders, selected, recursive):
    keys = set(selected)
    if recursive:
        while True:
            more = {k for k, v in folders.items() if v.get("parentCollection") in keys} - keys
            if not more:
                break
            keys.update(more)
    rows = {}
    for key in sorted(keys):
        for item in client.everything(client.collection_items_top(key)):
            data = item["data"]
            kind = data.get("itemType")
            if kind in ("note", "annotation"):
                continue
            fields = ("itemType", "title", "creators", "date", "DOI", "publicationTitle",
                      "institution", "publisher", "language", "abstractNote", "dateAdded",
                      "volume", "issue", "pages", "url")
            row = {f: data[f] for f in fields if data.get(f)}
            row["tags"] = [t["tag"] for t in data.get("tags", []) if t.get("tag")]
            row["zotero_key"] = item["key"]
            rows[item["key"]] = row
    return dict(sorted(rows.items(), key=lambda x: x[1].get("dateAdded", ""), reverse=True))


def documents(client, row):
    key = row["zotero_key"]
    if row.get("itemType") == "attachment":
        files = [client.item(key)]
    else:
        files = client.everything(client.children(key))
    for file in files:
        d = file["data"]
        if d.get("itemType") != "attachment":
            continue
        if d.get("contentType") != "application/pdf" and not (d.get("filename") or "").lower().endswith(".pdf"):
            continue
        doc = {"attachment_key": file["key"], "filename": d.get("filename", ""), "pages": []}
        try:
            reader = PdfReader(io.BytesIO(client.file(file["key"])))
            for n, page in enumerate(reader.pages, 1):
                try:
                    body = (page.extract_text() or "").strip()
                    status = "ok" if body else "no_text"
                except Exception:
                    body, status = "", "error"
                doc["pages"].append({"page": n, "text": body, "status": status})
            doc["status"] = "ok" if doc["pages"] and all(p["status"] == "ok" for p in doc["pages"]) else "partial"
        except Exception:
            doc["status"] = "error"
        yield doc


def render_bridge(client, default, generate=None):
    st.subheader("ChatGPT Research Bridge")
    st.caption("ייצוא מ־Zotero לקובץ JSON להעלאה ידנית. אין שליחה אוטומטית ל־ChatGPT או ל־Drive.")
    state = st.session_state

    def clear():
        for key in list(state):
            if key.startswith("bridge_") and key != "bridge_password":
                del state[key]

    if client is None:
        st.info("נדרש חיבור פעיל ל־Zotero.")
        return
    secret = str(st.secrets.get("BRIDGE_PASSWORD", ""))
    if not secret.strip():
        st.info("להפעלת הייצוא יש להגדיר BRIDGE_PASSWORD ב־Streamlit Secrets.")
        return
    password = st.text_input("סיסמת הגשר", type="password", key="bridge_password", on_change=clear)
    if not hmac.compare_digest(password.encode(), secret.encode()):
        if password:
            st.error("סיסמת הגשר שגויה.")
        return
    st.button("נקה את הייצוא ונעל", on_click=lambda: (clear(), state.pop("bridge_password", None)))
    if st.button("טען או רענן אוספים", key="load_bridge_folders"):
        clear()
        try:
            state.bridge_catalog = paths(client)
        except Exception:
            st.error("טעינת האוספים נכשלה. בדוק את החיבור ל־Zotero.")
    if "bridge_catalog" not in state:
        return
    labels, folders = state.bridge_catalog
    from bridge_import import render_import
    render_import(labels, folders)
    from bridge_sort import render_sort
    render_sort(catalog, documents, paths)
    from bridge_tags import render_tags
    render_tags(catalog, documents, paths, generate)
    roots = st.multiselect("אוספים לייצוא", sorted(labels, key=labels.get),
                           default=[default] if default in labels else [],
                           format_func=labels.get, key="bridge_roots")
    recursive = st.checkbox("כלול תתי־אוספים בכל עומק", True, key="bridge_recursive")
    scope = (tuple(roots), recursive)
    if st.button("טען מקורות לבחירה", disabled=not roots):
        for k in ("bridge_rows", "bridge_result", "bridge_selected"):
            state.pop(k, None)
        try:
            state.bridge_rows = (scope, catalog(client, folders, roots, recursive))
        except Exception:
            st.error("טעינת המקורות נכשלה. נסה לרענן את האוספים.")
    old, rows = state.get("bridge_rows", (None, {}))
    if scope != old:
        return
    if not rows:
        st.info("לא נמצאו מקורות באוספים שנבחרו.")
        return
    recent = st.checkbox("רק מקורות שנוספו לספריית Zotero מתאריך מסוים", key="bridge_recent")
    since = st.date_input("מתאריך זה כולל, לפי UTC", key="bridge_date").isoformat() if recent else ""
    options = [k for k, r in rows.items() if r.get("dateAdded", "")[:10] >= since]
    st.caption(f"{len(options)} מקורות לאחר סינון והסרת כפילויות לפי מזהה Zotero")
    if st.checkbox("בחר את כל המקורות המסוננים", key="bridge_all"):
        chosen = options
    else:
        chosen = st.multiselect("בחר מקורות", options, key="bridge_selected",
                                format_func=lambda k: f"{rows[k].get('title', 'ללא כותרת')} [{k}]")
    full = st.checkbox("כלול טקסט מכל קובצי ה־PDF המצורפים, לפי עמודים", key="bridge_full")
    st.caption("הקובץ כולל גם תקצירים, כתובות מקור ותגיות. יש לשתף רק חומרים שמותר לך להעביר. אין OCR.")
    signature = (scope, tuple(chosen), full, since)
    if st.button(f"הכן ייצוא של {len(chosen)} מקורות", disabled=not chosen):
        state.pop("bridge_result", None)
        records, warnings = [], []
        progress = st.progress(0)
        for i, key in enumerate(chosen, 1):
            record = rows[key].copy()
            if full:
                try:
                    docs = list(documents(client, record))
                    record["pdfs"] = docs
                    if not docs:
                        warnings.append(f"{key} — לא אותר PDF")
                    for doc in docs:
                        if doc["status"] != "ok":
                            missing = [str(p["page"]) for p in doc["pages"] if p["status"] != "ok"]
                            detail = "עמודים ללא טקסט זמין " + ", ".join(missing) if missing else "קריאה חלקית או כשל בהורדה"
                            warnings.append(f"{key} / {doc['attachment_key']} — {detail}")
                except Exception:
                    record["pdf_error"] = True
                    warnings.append(f"{key} — שליפת רשימת הקבצים נכשלה")
            records.append(record)
            progress.progress(i / len(chosen))
        now = datetime.now(timezone.utc)
        payload = {"exported_at": now.isoformat(), "pdf_text_requested": full,
                   "items": records, "warnings": warnings}
        state.bridge_result = (signature, json.dumps(payload, ensure_ascii=False, indent=2).encode(),
                               warnings, now.strftime("zotero_%Y%m%d_%H%M%S.json"))
    if "bridge_result" in state:
        saved, content, warnings, name = state.bridge_result
        if saved == signature:
            if warnings:
                st.warning("\n\n".join(warnings))
            st.download_button("הורד JSON ל־ChatGPT", content, name, "application/json")

