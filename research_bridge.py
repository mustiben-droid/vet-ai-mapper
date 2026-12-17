"""Zotero bridge. Keep generated data in this Streamlit session."""
import hmac
import re
import io
import json
from datetime import datetime, timezone

import streamlit as st
from pypdf import PdfReader
from bridge_import import ROOT
from bridge_sort import scope as allowed_scope, COUNTRIES
from bridge_audit import audit, complete

AUDIT_VERSION = 2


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
    allowed = allowed_scope(folders)
    keys = set(selected)
    if not keys <= allowed:
        raise ValueError("Collection outside research scope")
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
            membership = set(data.get("collections", [])) & allowed
            membership.add(key)
            membership.update(rows.get(item["key"], {}).get("collection_keys", []))
            row["collection_keys"] = sorted(membership)
            row["collection_names"] = [folders[k]["name"] for k in sorted(membership)]
            branch = set(membership)
            for k in membership:
                while k != ROOT:
                    k = folders[k]["parentCollection"]
                    branch.add(k)
            names = {folders[k]["name"].casefold().strip() for k in branch}
            row["countries"] = [n for n,h in COUNTRIES.items()
                                if n.casefold() in names or h in names or (n=="Netherlands" and "holland" in names)]
            doi = re.search(r"10\.\d{4,9}/\S+",data.get("extra",""))
            if doi and not row.get("DOI"):
                row["DOI"] = doi[0]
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
    if ROOT not in folders:
        st.error("אוסף הדוקטורט לא נמצא. הייצוא חסום.")
        return
    allowed = allowed_scope(folders)
    labels = {k: labels[k] for k in allowed}
    folders = {k: folders[k] for k in allowed}
    from bridge_import import render_import
    render_import(labels, folders)
    from bridge_repair import render_repair
    render_repair(client, paths, catalog)
    from bridge_sort import render_sort
    render_sort(catalog, documents, paths)
    from bridge_tags import render_tags
    render_tags(catalog, documents, paths, generate)
    st.subheader("דוח תקינות וייצוא • אוסף הדוקטורט בלבד")
    st.caption("הספירה מבוססת על שיוך ב־Zotero. רשומה שמשויכת גם למחקר אחר עדיין תיכלל אם היא באוסף הדוקטורט.")
    roots = st.multiselect("אוספים לייצוא", sorted(labels, key=labels.get),
                           default=[ROOT],
                           format_func=labels.get, key="bridge_vet_roots")
    recursive = st.checkbox("כלול תתי־אוספים בכל עומק", True, key="bridge_recursive")
    scope = (AUDIT_VERSION, tuple(roots), recursive)
    if st.button("טען מקורות לבחירה", disabled=not roots):
        for k in ("bridge_rows", "bridge_result", "bridge_selected"):
            state.pop(k, None)
        try:
            _, current = paths(client)
            state.bridge_rows = (scope, catalog(client, current, roots, recursive))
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
    online = full and st.checkbox("כשאין טקסט PDF, נסה לקרוא את קישור המקור באתר ציבורי מאושר", key="bridge_online")
    if online:
        st.caption("פנייה לקישורים הישירים בלבד. תוכן האתר עשוי להיות חלקי. הטקסט נשמר בייצוא ובהפעלה זו בלבד, ללא צירוף ל־Zotero.")
    signature = (scope, tuple(chosen), full, since, online)
    if st.button(f"הכן ייצוא של {len(chosen)} מקורות", disabled=not chosen):
        state.pop("bridge_result", None)
        try:
            _, current = paths(client)
            fresh = catalog(client, current, roots, recursive)
            if not set(chosen) <= set(fresh):
                raise ValueError()
        except Exception:
            st.error("לא ניתן לאמת את שיוך כל המקורות לאוסף הדוקטורט. טען מחדש את האוספים.")
            return
        records, warnings = [], []
        progress = st.progress(0)
        for i, key in enumerate(chosen, 1):
            record = fresh[key].copy()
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
            if online:
                complete(record)
            records.append(record)
            progress.progress(i / len(chosen))
        now = datetime.now(timezone.utc)
        report = audit(records)
        state.bridge_online_docs = {r["zotero_key"]:(r["url"], r["online"]) for r in records
                                    if r.get("online", {}).get("pages")}
        payload = {"root":ROOT, "collections":roots, "recursive":recursive, "audit":report,
                   "online_requested":online,"exported_at": now.isoformat(), "pdf_text_requested": full,
                   "items": records, "warnings": warnings}
        state.bridge_result = (signature, json.dumps(payload, ensure_ascii=False, indent=2).encode(),
                               report, warnings, now.strftime("zotero_%Y%m%d_%H%M%S.json"))
    if "bridge_result" in state:
        saved, content, report, warnings, name = state.bridge_result
        if saved == signature:
            st.subheader("כיסוי לפי תיקיות מדינה")
            if not full:
                st.warning("לא נבדקו קובצי PDF. נתוני התוכן מתייחסים למטא־נתונים בלבד.")
            st.caption("מקור עשוי להיכלל בכמה מדינות ונספר פעם אחת בסך הכול. רישום טקסט מעיד על חילוץ בלבד.")
            st.dataframe(report["coverage"], hide_index=True)
            st.write(f'קבוצות לבדיקה עקב התאמה בכותרת, ב־DOI או בטקסט • {len(report["candidates"])}')
            if report["candidates"]:
                st.dataframe(report["candidates"], hide_index=True)
            st.caption("ההתאמות מיועדות לבדיקה בלבד. DOI בתחילת PDF עשוי להיות ציטוט. אין איחוד או מחיקה אוטומטיים.")
            st.subheader("סוגי הראיות")
            st.caption("הצעה לפי פרטי הרשומה, כתובת המקור ותגיות. אינה מעידה על שיפוט מדעי או על יישום בפועל.")
            from collections import Counter
            counts = Counter(d["סוג מוצע"] for d in report["details"])
            st.table([{"סוג מוצע":k,"רשומות":v} for k,v in counts.most_common()])
            category = st.selectbox("סינון פרטי הדוח בלבד", ["הכול", *sorted(counts)],key="bridge_evidence")
            st.dataframe([d for d in report["details"] if category=="הכול" or d["סוג מוצע"]==category], hide_index=True)
            if warnings:
                with st.expander("פירוט בעיות קריאה ב־Zotero"):
                    st.text("\n".join(warnings))
            st.download_button("הורד JSON ל־ChatGPT", content, name, "application/json")

