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


import io
import tempfile
import hashlib
from pathlib import Path
from threading import Lock
from urllib.parse import urljoin
from pypdf import PdfReader
from bridge_audit import PUBLIC
from pyzotero import zotero

SITES = PUBLIC | {'www.isb.bayern.de','wm.baden-wuerttemberg.de','www.mboraad.nl',
                  'edu-tech.education.gov.il','publications.jrc.ec.europa.eu'}
LOCK = Lock()
GREEN='🟢 PDF קריא'
YELLOW='🟡 PDF חיצוני'
ORANGE='🟠 PDF לבדיקה'
RED='🔴 אין מקור נגיש'
BLUE='🔵 דף אינטרנט קריא'
GRAY='⚪ לא ניתן לאמת'
LIMIT=25_000_000


def inspect_pdf(raw):
    if not raw.startswith(b'%PDF-'):
        raise ValueError('format')
    reader=PdfReader(io.BytesIO(raw),strict=False)
    count=len(reader.pages)
    if not count:
        raise ValueError('empty')
    good=errors=0
    for page in reader.pages:
        try:
            text=page.extract_text() or ''
            good+=int(sum(c.isalnum() for c in text)>=15)
        except Exception:
            errors+=1
    return good,count,errors


def public(url):
    for _ in range(5):
        u=urlsplit(url)
        if u.scheme!='https' or u.netloc not in SITES:
            raise PermissionError()
        with httpx.stream('GET',url,timeout=15,follow_redirects=False) as res:
            if res.is_redirect:
                url=urljoin(url,res.headers['location'])
                continue
            res.raise_for_status()
            buf=bytearray()
            for chunk in res.iter_bytes(65536):
                if len(buf)+len(chunk)>LIMIT:
                    raise OverflowError()
                buf.extend(chunk)
            if buf.startswith(b'%PDF-'):
                stats=inspect_pdf(buf)
                return bytes(buf),stats
            if 'html' in res.headers.get('content-type','').lower():
                import trafilatura
                if len((trafilatura.extract(bytes(buf)) or '').strip())>=150:
                    return None,None
            raise ValueError('unsupported')
    raise ValueError('redirect')


def stored(d):
    return d.get('linkMode')!='linked_url' and is_pdf(d)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def scan_one(client,k,r):
    out={'מזהה':k,'כותרת':r.get('title',''),'מצב':GRAY,'פירוט':'','קישור':r.get('url','')}
    try:
        standalone=r.get('itemType')=='attachment'
        children=[client.item(k)] if standalone else client.everything(client.children(k))
        files=[x for x in children if stored(x['data'])]
        if files:
            details=[]
            for x in files:
                try:
                    good,total,err=inspect_pdf(client.file(x['key']))
                    msg=f'{good}/{total} עמ׳ עם טקסט'
                    if not good:
                        msg+=' • ייתכן שנדרש OCR'
                    if err:
                        msg+=f' • שגיאות חילוץ {err}'
                    if good==total:
                        out['מצב']=GREEN
                    elif out['מצב']!=GREEN:
                        out['מצב']=ORANGE
                except httpx.HTTPError:
                    msg='אין גישה לקובץ'
                except Exception:
                    msg='שגיאת הורדה, הצפנה או קובץ לא תקין'
                    if out['מצב']!=GREEN:
                        out['מצב']=ORANGE
                details.append(x['key']+' '+msg)
            out['פירוט']=' | '.join(details)
            return out,None
        urls=[r.get('url','')]+[x['data'].get('url','') for x in children
            if x['data'].get('linkMode')=='linked_url']
        urls=list(dict.fromkeys(filter(None,urls)))
        if not urls:
            out.update(מצב=RED,פירוט='אין קובץ או כתובת')
            return out,None
        errors=[]
        web=''
        for url in urls:
            try:
                raw,stats=public(url)
                if raw is None:
                    web=web or url
                    continue
                good,total,err=stats
                out.update(מצב=YELLOW,קישור=url,פירוט=f'{good}/{total} עמ׳ עם טקסט')
                if not good:
                    out['פירוט']+=' • ייתכן שנדרש OCR'
                if not standalone and not any(x['data'].get('itemType')=='attachment' and x['data'].get('linkMode')!='linked_url' and x['data'].get('url')==url and not x['data'].get('contentType') for x in children):
                    return out,(url,digest(raw),r.get('title',''))
                out['פירוט']+=' • נדרשת בדיקה ידנית של הצירוף'
                return out,None
            except PermissionError:
                errors.append('האתר אינו ברשימה המאושרת')
            except OverflowError:
                errors.append('מעל 25 MB')
            except httpx.HTTPStatusError as e:
                errors.append(str(e.response.status_code))
            except Exception:
                errors.append('לא ניתן לקרוא את התוכן')
        if web:
            out.update(מצב=BLUE,קישור=web,פירוט='חולץ טקסט מהדף')
        elif errors and all(e in ('404','410') for e in errors):
            out['מצב']=RED
        out['פירוט']+=' '.join(errors)
    except Exception:
        out['פירוט']='קריאת פרטי הרשומה נכשלה'
    return out,None


def complete_one(client,k,candidate,allowed):
    url,sha,title=candidate
    raw,_=public(url)
    if not raw or digest(raw)!=sha:
        return 'דילוג • תוכן המקור השתנה'
    with LOCK:
        d=client.item(k)['data']
        if (d.get('deleted') or d.get('itemType') in ('attachment','annotation','note')
                or not allowed.intersection(d.get('collections',[])) or d.get('title','')!=title):
            return 'דילוג • הרשומה השתנתה או יצאה מהאוסף'
        current=client.everything(client.children(k))
        if any(stored(x['data']) for x in current):
            return 'דילוג • כבר קיים PDF'
        links=[d.get('url')]+[x['data'].get('url') for x in current if x['data'].get('linkMode')=='linked_url']
        if url not in links:
            return 'דילוג • הקישור השתנה'
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/(k+'.pdf')
            path.write_bytes(raw)
            client.attachment_simple([str(path)],parentid=k)
        for x in client.everything(client.children(k)):
            if stored(x['data']) and x['data'].get('parentItem')==k:
                actual=client.file(x['key'])
                if digest(actual)==sha:
                    good,total,_=inspect_pdf(actual)
                    return f'צורף ואומת • {x["key"]} • {good}/{total} עמ׳ עם טקסט'
    return 'לא אומת • בדוק את רשומת האב לפני ניסיון נוסף'


def render_repair(client, paths, catalog):
    state=st.session_state
    with st.expander('בדיקת תקינות מקורות והשלמת PDF'):
        st.caption('אוסף הדוקטורט ותתי־האוספים בלבד. הסריקה קוראת קבצים מ־Zotero ופונה לקישורים ציבוריים באתרים מאושרים בלבד. אין שליחה למודל. עד 25 MB לקובץ חיצוני.')
        st.caption('ירוק דורש לפחות 15 אותיות או ספרות בכל עמוד של קובץ אחד. כתום עשוי לכלול עמוד ריק או סרוק. אפור מציין מגבלת גישה או בדיקה. הבדיקה אינה מבצעת OCR.')
        if st.button('סרוק את כל מקורות הדוקטורט',key='bridge_pdf_scan'):
            for field in ('bridge_health','bridge_missing_keys','bridge_health_filter','bridge_completed'):
                state.pop(field,None)
            try:
                _,folders=paths(client)
                rows=catalog(client,folders,[ROOT],True)
                if not rows:
                    st.warning('לא נמצאו מקורות')
                    return
                bar=st.progress(0)
                report={}
                candidates={}
                for i,(k,r) in enumerate(rows.items(),1):
                    report[k],candidate=scan_one(client,k,r)
                    if candidate:
                        candidates[k]=candidate
                    bar.progress(i/len(rows),text=f'נבדקו {i} מתוך {len(rows)}')
                state.bridge_health=(report,candidates)
            except Exception:
                st.error('טעינת אוסף הדוקטורט נכשלה. בדוק את החיבור ל־Zotero.')
        if 'bridge_health' not in state:
            return
        report,candidates=state.bridge_health
        if state.get('bridge_completed'):
            st.caption('לאימות נוסף או לניסיון חוזר יש להפעיל סריקה חדשה.')
        for k,msg in state.get('bridge_completed',{}).items():
            st.text(k+' • '+msg)
        statuses=[GREEN,YELLOW,ORANGE,RED,BLUE,GRAY]
        st.write(f'סך הכול {len(report)} רשומות')
        st.caption(' | '.join(f"{s} {sum(r['מצב']==s for r in report.values())}" for s in statuses))
        filt=st.multiselect('סינון לפי מצב הקובץ',statuses,key='bridge_health_filter')
        shown=[r for r in report.values() if not filt or r['מצב'] in filt]
        st.dataframe(shown,hide_index=True,use_container_width=True)
        options=[r['מזהה'] for r in shown if r['מזהה'] in candidates]
        if not options:
            st.info('אין קישורי PDF מאומתים להשלמה בתצוגה זו.')
            return
        st.caption('רק PDF ישיר שנבדק ניתן לצירוף. הפעולה מוסיפה קובץ לרשומה קיימת ושומרת את התגיות והקבצים הקיימים.')
        chosen=st.multiselect('מקורות להשלמה',options,default=options,
                format_func=lambda k:report[k]['כותרת']+' · '+k,key='bridge_missing_keys')
        if st.button(f'השלם קובצי PDF חסרים ({len(chosen)})',disabled=not chosen,key='bridge_pdf_apply'):
            try:
                uid=str(int(st.secrets.get('ZOTERO_USER_ID') or st.secrets['ZOTERO_LIBRARY_ID']))
                token=str(st.secrets['ZOTERO_API_KEY']).strip()
                with httpx.Client(timeout=20,headers={'Zotero-API-Key':token,'Zotero-API-Version':'3'}) as api:
                    if not api.get('https://api.zotero.org/keys/current').raise_for_status().json()['access']['user'].get('write'):
                        raise PermissionError()
                writer=zotero.Zotero(uid,'user',token)
                allowed=scope(paths(writer)[1])
                if ROOT not in allowed:
                    raise ValueError()
            except Exception:
                st.error('לא ניתן לאמת את הרשאות הכתיבה והגישה לאוסף')
                return
            results={}
            bar=st.progress(0)
            for i,k in enumerate(chosen,1):
                try:
                    results[k]=complete_one(writer,k,candidates[k],allowed)
                except Exception:
                    results[k]='לא אומת • בדוק הרשאות קבצים, חיבור ושטח אחסון'
                candidates.pop(k,None)
                try:
                    d=writer.item(k)['data']
                    report[k],_=scan_one(writer,k,d)
                except Exception:
                    report[k].update(מצב=GRAY,פירוט='נדרשת סריקה חוזרת')
                bar.progress(i/len(chosen))
            state.bridge_health=(report,candidates)
            state.bridge_completed=results
            for key in ('bridge_result','bridge_online_docs','bridge_rows','zotero_items'):
                state.pop(key,None)
            st.rerun()
