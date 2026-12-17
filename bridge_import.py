"""Session-only RIS preview and additive Zotero import."""
import html
import hashlib
import re
import tempfile
from pathlib import Path
from urllib.parse import urlsplit, urljoin
import httpx
import rispy
import streamlit as st
from pyzotero import zotero

ROOT = "HACT5MW3"
HOSTS = {"www.ial.edu.sg", "file.go.gov.sg", "ojs.aaai.org", "arxiv.org", "www.moe.gov.sg",
         "www.isi.fraunhofer.de", "star-ai.eu", "www.star-ai.eu", "www.cbs.gov.il",
         "www.vdma.eu", "vdma.eu", "isomer-user-content.by.gov.sg",
         "www.kmk.org", "www.ihk.de", "ovis-kennisbank.nl", "www.bwp-zeitschrift.de"}


def pdf_link(url):
    path = urlsplit(url).path.lower()
    return path.endswith(".pdf") or ".pdf/" in path or "/article/download/" in path


def creator(name):
    last, _, first = name.partition(",")
    fields = ({"lastName": last.strip(), "firstName": first.strip()}
              if first.strip() else {"name": last.strip()})
    return dict(fields, creatorType="author")


def parse(raw):
    records = rispy.loads(raw.lstrip("\ufeff").strip() + "\n")
    if not 1 <= len(records) <= 50 or len(records) != len(re.findall(r"(?m)^TY  -", raw.lstrip("\ufeff"))):
        raise ValueError()
    result = []
    for r in records:
        kind = {"CONF": "conferencePaper", "CPAPER": "conferencePaper",
                "JOUR": "journalArticle", "RPRT": "report", "ELEC": "webpage",
                "WEB": "webpage", "BOOK": "book"}[r["type_of_reference"]]
        title = (r.get("title") or r.get("primary_title") or "").strip()
        url = (r.get("urls") or [""])[0]
        if not title or (url and urlsplit(url).scheme not in ("http", "https")):
            raise ValueError()
        item = dict(itemType=kind, title=title, url=url,
                    creators=[creator(a) for a in r.get("authors", [])],
                    date=r.get("date") or r.get("year", ""),
                    abstractNote=r.get("abstract", ""),
                    tags=[{"tag": t} for t in dict.fromkeys(r.get("keywords", []))])
        if r.get("access_date"):
            item["accessDate"] = r["access_date"].replace("/", "-")
        if r.get("doi"):
            item["extra"] = "DOI: " + r["doi"]
        if kind == "journalArticle":
            item["publicationTitle"] = r.get("secondary_title") or r.get("journal_name", "")
            if r.get("doi"):
                item["DOI"] = r["doi"]
                del item["extra"]
        if kind == "conferencePaper":
            item["proceedingsTitle"] = r.get("secondary_title", "")
        result.append((item, "\n".join(r.get("notes", []))))
    return result


def identifiers(d):
    title = re.sub(r"[\W_]+", "", d.get("title", "").casefold())
    url = d.get("url", "").split("#")[0].rstrip("/")
    doi = re.search(r"10\.\d{4,9}/\S+", " ".join([d.get("DOI", ""), d.get("extra", ""), url]))
    return {k for k in [title and "t:"+title, url and "u:"+url,
                        doi and "d:"+doi[0].lower()] if k}


def pages(api, path):
    start = 0
    while True:
        batch = api.get(path, params={"start": start, "limit": 100}).raise_for_status().json()
        yield from batch
        if len(batch) < 100:
            return
        start += len(batch)


def plan(api, dest, rows):
    rights = api.get("https://api.zotero.org/keys/current").raise_for_status().json()["access"]["user"]
    if not rights.get("write"):
        raise PermissionError()
    folders = {c["key"]: c["data"] for c in pages(api, "collections")}
    current, visited = dest, set()
    while current != ROOT:
        if current in visited or current not in folders:
            raise PermissionError()
        visited.add(current)
        current = folders[current].get("parentCollection")
    if ROOT not in folders:
        raise PermissionError()
    seen = set()
    for x in pages(api, "items/top"):
        seen.update(identifiers(x["data"]))
    flags = []
    for item, _ in rows:
        ids = identifiers(item)
        flags.append(bool(ids) and not bool(ids & seen))
        seen.update(ids)
    return flags


def create(api, data):
    out = api.post("items", json=[data]).raise_for_status().json()
    return out["successful"]["0"]["key"]


def attach(uid, token, parent, url):
    for _ in range(4):
        u = urlsplit(url)
        if u.scheme != "https" or u.netloc not in HOSTS:
            return False
        with httpx.stream("GET", url, timeout=15) as r:
            if r.is_redirect:
                url = urljoin(url, r.headers["location"])
                continue
            r.raise_for_status()
            with tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / (parent + ".pdf")
                with path.open("wb") as f:
                    for chunk in r.iter_bytes(65536):
                        if f.tell() + len(chunk) > 25000000:
                            return False
                        f.write(chunk)
                with path.open("rb") as f:
                    if f.read(5) != b"%PDF-":
                        return False
                client = zotero.Zotero(uid, "user", token)
                digest = hashlib.md5(path.read_bytes(), usedforsecurity=False).hexdigest()
                client.attachment_simple([str(path)], parentid=parent)
                return any(
                    x["data"].get("md5") == digest and x["data"].get("parentItem") == parent
                    for x in client.everything(client.children(parent)))
    return False


def save(api, dest, rows, flags, pdf, uid, token):
    for (item, note), fresh in zip(rows, flags):
        if not fresh:
            continue
        key = create(api, dict(item, collections=[dest]))
        status = [key]
        if note:
            try:
                create(api, dict(itemType="note", parentItem=key,
                                 note="<p>"+html.escape(note).replace("\n", "<br>")+"</p>"))
                status.append("הערה נשמרה")
            except Exception:
                status.append("שמירת הערה לא אומתה")
        url = item["url"]
        if pdf and pdf_link(url):
            try:
                ok = attach(uid, token, key, url)
            except Exception:
                ok = False
            status.append("PDF צורף" if ok else "צירוף PDF לא אומת")
        st.text(item["title"] + " — " + " · ".join(status))


def render_import(labels, folders):
    allowed = {ROOT} if ROOT in folders else set()
    while True:
        children = {k for k, v in folders.items() if v.get("parentCollection") in allowed} - allowed
        if not children:
            break
        allowed.update(children)
    if not allowed:
        return
    with st.expander("ייבוא מקורות ל־Zotero"):
        dest = st.selectbox("אוסף יעד", [ROOT]+sorted(allowed-{ROOT}, key=labels.get),
                            format_func=labels.get, key="bridge_dest")
        file = st.file_uploader("קובץ RIS", type="ris", key="bridge_ris")
        raw = st.text_area("או הדבק רשומות RIS", key="bridge_paste") if not file else ""
        pdf = st.checkbox("נסה לצרף PDF מקישורים ישירים באתרים מאושרים", True, key="bridge_pdf")
        if file:
            raw = file.getvalue().decode("utf-8-sig", errors="replace")
        if not raw:
            return
        try:
            rows = parse(raw)
        except Exception:
            st.error("בדוק את פורמט הקובץ. ניתן לייבא עד 50 רשומות RIS נתמכות.")
            return
        sig = (raw, dest, pdf)
        preview = st.session_state.get("bridge_plan")
        check = st.button("בדוק הרשאות וכפילויות", key="bridge_check")
        if not check and (not preview or preview[0] != sig):
            return
        uid = str(st.secrets.get("ZOTERO_USER_ID") or st.secrets.get("ZOTERO_LIBRARY_ID")).strip()
        token = str(st.secrets["ZOTERO_API_KEY"]).strip()
        try:
            with httpx.Client(base_url="https://api.zotero.org", timeout=30,
                              headers={"Zotero-API-Key": token, "Zotero-API-Version": "3"}) as api:
                api.base_url = f"https://api.zotero.org/users/{int(uid)}/"
                if check:
                    st.session_state.pop("bridge_plan", None)
                    flags = plan(api, dest, rows)
                    st.session_state.bridge_plan = (sig, flags)
                else:
                    flags = preview[1]
                st.table([{"כותרת": i["title"], "פעולה": "הוספה" if f else "דילוג על כפילות אפשרית"}
                          for (i, _), f in zip(rows, flags)])
                if sum(flags) and st.button(f"הוסף {sum(flags)} מקורות ל־Zotero", key="bridge_commit"):
                    st.session_state.pop("bridge_plan", None)
                    if plan(api, dest, rows) != flags:
                        st.warning("הספרייה השתנתה. בצע בדיקה חוזרת.")
                        return
                    save(api, dest, rows, flags, pdf, uid, token)
                    st.success(f"נוספו {sum(flags)} רשומות. בדוק את מצב ההערות והקבצים בפירוט למעלה.")
        except PermissionError:
            st.error("בדוק הרשאת כתיבה וגישה לאוסף המחקר.")
        except Exception:
            st.error("הפעולה נעצרה. ייתכן שחלק מהפריטים נשמרו. בדוק כפילויות לפני ניסיון נוסף.")
