"""Read-only research collection audit and optional public text retrieval."""
import hashlib
import io
import re
import unicodedata
from collections import defaultdict
from urllib.parse import urljoin, urlsplit

import httpx
from pypdf import PdfReader
from bridge_import import HOSTS
from bridge_sort import COUNTRIES

PUBLIC = HOSTS | set("""
www.getleo.ai twentynext.nl research.tudelft.nl link.springer.com www.asml.com
group.mercedes-benz.com media.mercedes-benz.com mencast.com.sg www.hyundaimotorgroup.com
www.calcalist.co.il cadbench.ai claude.com il.linkedin.com micron.wd1.myworkdayjobs.com
cos.moe.gov.sg openhansard.sg news.nus.edu.sg www.ite.edu.sg jpace.polytechnic.edu.sg
www.tp.edu.sg www.sp.edu.sg www.sutd.edu.sg isomer-user-content.by.gov.sg
www.bibb.de lit.bibb.de www.bwp-zeitschrift.de www.kmk.org www.ihk.de
www.onderwijsenexaminering.nl ovis-kennisbank.nl npuls.nl www.kennisnet.nl
www.oecd.org data.europa.eu www.cambridge.org www.hksmp.com
meyda.education.gov.il pop.education.gov.il www.gov.il
""".split())


def fetch(url):
    for _ in range(5):
        parsed = urlsplit(url)
        if parsed.scheme != "https" or parsed.netloc not in PUBLIC:
            return {"status":"host_not_allowed"}
        with httpx.stream("GET", url, timeout=12, follow_redirects=False) as res:
            if res.is_redirect:
                url = urljoin(url, res.headers["location"])
                continue
            res.raise_for_status()
            buf = bytearray()
            for chunk in res.iter_bytes(65536):
                buf.extend(chunk)
                if len(buf) > 25000000:
                    return {"status":"too_large"}
            if buf.startswith(b"%PDF-"):
                reader = PdfReader(io.BytesIO(buf))
                pages = []
                for n, page in enumerate(reader.pages, 1):
                    try:
                        body = (page.extract_text() or "").strip()
                    except Exception:
                        body = ""
                    pages.append(dict(page=n, text=body, status="ok" if body else "no_text"))
                if any(p["text"] for p in pages):
                    return dict(kind="PDF", pages=pages, status="ok" if all(p["text"] for p in pages) else "partial")
            elif "html" in res.headers.get("content-type","").lower():
                import trafilatura
                body = trafilatura.extract(bytes(buf), include_comments=False) or ""
                if len(body.strip()) >= 200:
                    return dict(kind="HTML", status="partial", pages=[dict(page=1, text=body, status="ok")])
            return {"status":"no_text"}
    return {"status":"redirect_limit"}


def readable(doc):
    return any(p.get("text","").strip() for p in doc.get("pages", []))


def complete(row):
    if not row.get("url") or any(map(readable, row.get("pdfs", []))):
        return
    try:
        row["online"] = fetch(row["url"])
    except Exception:
        row["online"] = {"status":"fetch_error"}


def status(row):
    docs = row.get("pdfs", [])
    if any(map(readable, docs)):
        return "PDF" if all(d["status"]=="ok" for d in docs) else "PDF חלקי"
    online = row.get("online", {})
    if readable(online):
        return "אתר" if online["kind"]=="HTML" else "PDF מהרשת"
    if row.get("abstractNote","").strip():
        return "תקציר בלבד"
    return "ללא טקסט"


def evidence(row):
    host = urlsplit(row.get("url","")).hostname
    title = row.get("title","").casefold()
    tags = {t.get("tag") if isinstance(t, dict) else t for t in row.get("tags", [])}
    if host in {"il.linkedin.com","micron.wd1.myworkdayjobs.com"} or (host=="mencast.com.sg" and "careers" in title):
        return "גיוס ותיאור תפקיד"
    if host in {"www.getleo.ai","claude.com","twentynext.nl"} or "Vendor Evidence" in tags:
        return "דיווח ספק או שותף"
    if host in {"www.cbs.gov.il","www.isi.fraunhofer.de","www.vdma.eu","vdma.eu"}:
        return "סקר או דוח מחקר"
    if host=="www.calcalist.co.il":
        return "עיתונות • בדוק חסות"
    if host=="cadbench.ai":
        return "מבחן יכולת טכנולוגית"
    if host in {"www.asml.com","group.mercedes-benz.com"}:
        return "הנחיות חברה"
    if row.get("itemType") in {"journalArticle","bookSection","conferencePaper","thesis"} or host in {"link.springer.com","research.tudelft.nl"}:
        return "פרסום אקדמי"
    if "Curriculum" in tags or re.search("rahmenplan|rahmenlehrplan|higher-nitec|מדריך למורה",title):
        return "תוכנית לימודים והנחיות הוראה"
    if "Policy" in tags or re.search("handlungsempfehlungen|landelijke-richtlijn|hozer2026|nationale_ki|strategie|policy_briefs",title):
        return "מדיניות והמלצות"
    if "Industry Practice" in tags or host in {"www.hyundaimotorgroup.com","mencast.com.sg","media.mercedes-benz.com"}:
        return "תיעוד תעשייתי"
    return "לבדיקה"


def recommendation(keys, types, lookup):
    parents = [k for k in keys if lookup[k].get("itemType") != "attachment"]
    if len(parents)==1:
        return "בדוק צירוף הקובץ לרשומה "+parents[0]+" לאחר אימות כותרת ומחברים"
    if "טקסט" in types or "DOI" in types:
        return "השווה גרסה, הערות, שיוכים ותגיות לפני איחוד ידני"
    return "התאמה ראשונית בלבד • יש לבדוק את המקור"


def audit(records):
    groups = defaultdict(set)
    counts = {name:defaultdict(int) for name in [*COUNTRIES, "ללא תיקיית מדינה", "סך רשומות"]}
    details = []
    for r in records:
        key = r["zotero_key"]
        r["evidence_suggestion"] = evidence(r)
        countries = r.get("countries") or ["ללא תיקיית מדינה"]
        label = status(r)
        for name in countries + ["סך רשומות"]:
            counts[name][label] += 1
        title = unicodedata.normalize("NFKC", r.get("title","")).casefold()
        title = re.sub(r"\s*\(\d+\)(?=\.pdf$)", "", title)
        title = re.sub(r"[\W_]+", " ", title).strip()
        if title:
            groups["כותרת", title].add(key)
        doi = re.search(r"10\.\d{4,9}/\S+", r.get("DOI","") or r.get("extra",""), re.I)
        if not doi:
            prefix = " ".join(p["text"] for doc in r.get("pdfs",[]) for p in doc["pages"][:4])[:4500]
            doi = re.search(r"10\.\d{4,9}/[-._;()/:A-Z0-9]+",prefix,re.I)
        if doi:
            groups["DOI", doi[0].casefold().rstrip(".,;")].add(key)
        docs = r.get("pdfs", [])
        online = r.get("online", {})
        for doc in docs + [online]:
            if not readable(doc):
                continue
            body = " ".join(" ".join(p["text"] for p in doc["pages"]).split())
            if len(body) >= 200:
                groups["טקסט", hashlib.sha256(body.encode()).hexdigest()].add(key)
        pdf = "לא נבדק" if "pdfs" not in r else "אין קובץ"
        if docs:
            pdf = ", ".join(d["status"] for d in docs)
        details.append({"מזהה":key,"סוג מוצע":r["evidence_suggestion"],"מקור":r.get("title",""),"שיוך":", ".join(countries),
                        "תוכן":label,"PDF בזוטרו":"error" if r.get("pdf_error") else pdf,
                        "רשת":online.get("status","—")})
    lookup = {r["zotero_key"]:r for r in records}
    titles = {r["zotero_key"]:r.get("title","") for r in records}
    matches = defaultdict(list)
    for (kind, _), keys in groups.items():
        if len(keys)>1:
            matches[tuple(sorted(keys))].append(kind)
    columns = ["PDF","PDF חלקי","PDF מהרשת","אתר","תקציר בלבד","ללא טקסט"]
    return {"coverage":[{"מדינה":n,"רשומות":sum(v.values()),**{k:v[k] for k in columns}} for n,v in counts.items()],
            "candidates":[{"המלצה":recommendation(keys,types,lookup), "מקורות":" | ".join(titles[k] for k in keys), "מזהים":", ".join(keys),"התאמה":", ".join(sorted(set(types)))}
                          for keys,types in matches.items()], "details":details}
