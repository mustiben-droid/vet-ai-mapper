"""Reconcile a scoped Zotero catalogue with the master sheet, without altering research."""
import re
import unicodedata
from collections import defaultdict
from datetime import date
from threading import Lock

LOCK = Lock()
QUEUE = "תור_מקורות"
LINKS = "התאמות_Zotero"
HEAD = ["ID", "zotero_key", "כותרת", "כותרת Zotero", "DOI", "בסיס ההתאמה", "תאריך"]
MATCH = "התאמה"
REVIEW = "לבדיקה"
ONLY = "בגיליון בלבד"
NEW = "בזוטרו בלבד"
DUP = "חשד לכפילות בזוטרו"
WAIT = "בתור הקריאה"


def norm(value):
    return ' '.join(re.findall(r'[^\W_]+', unicodedata.normalize('NFKC', str(value)).casefold()))


def doi(value):
    match = re.search(r'10\.\d{4,9}/[^\s"<>]+', str(value), re.I)
    return match[0].lower().rstrip('.,;') if match else ''


def compare(master, catalog, links, queue):
    index = defaultdict(set)
    linked = defaultdict(set)
    previous = {}
    pending = set()
    for row in links:
        linked[str(row['ID'])].add(row['zotero_key'])
        previous[str(row['ID'])]=row
    for row in queue:
        pending.update(re.findall(r'Zotero:([A-Z0-9]{8})\b', str(row.get('הערה',''))))
        pending.update([doi(row.get('DOI')), norm(row.get('כותרת'))])
    pending.discard('')
    def tokens(t, d):
        return {x for x in (norm(t), doi(d)) if x}
    for k, item in catalog.items():
        for token in tokens(re.sub(r' \(\d+\)(?=\.pdf$)', '', item.get('title',''),flags=re.I),item.get('DOI','')):
            index[token].add(k)
    def group(keys):
        return set().union(*(index[x] for x in keys))
    zdups = {k for values in index.values() if len(values)>1 for k in values}
    used, owners, output = set(), defaultdict(list), []
    for row in master:
        rid, title = str(row['ID']), row.get('כותרת','')
        d = doi(row.get('DOI',''))
        keys = group(tokens(title,d)) | linked[rid]
        reason = []
        if rid in previous and norm(previous[rid].get('כותרת','')) != norm(title):
            reason.append('כותרת הגיליון השתנתה מאז הקישור')
        if re.search(r'author,\s*a\.\s*&\s*researcher|placeholder|lorem ipsum',str(row.get('ציטוט_APA7','')),re.I):
            reason.append('שמות או טקסט לדוגמה')
        if not norm(title) or 'רשימת קבצים' in title:
            reason.append('נדרשת כותרת של מקור יחיד')
        if len(keys)>1 or keys & zdups:
            reason.append('מספר מועמדים או כפילות')
        key = next(iter(keys)) if len(keys)==1 else ''
        item = catalog.get(key,{})
        zd = doi(item.get('DOI',''))
        if keys - catalog.keys():
            reason.append('מזהה שמור מחוץ לאוסף או חסר')
        if d and zd and d!=zd:
            reason.append('סתירה במזהה DOI')
        basis = 'מזהה שמור' if key in linked[rid] else ('DOI' if d and d==zd else 'כותרת')
        if key and norm(title)!=norm(item.get('title','')) and basis=='כותרת':
            reason.append('כותרת שונה')
        if key and basis=='כותרת' and (len(norm(title))<15 or d or zd):
            reason.append('כותרת בלבד, דרוש אימות')
        state = REVIEW if reason else MATCH if keys else ONLY
        entry = {'ID':rid,'מצב':state,'כותרת':title,'DOI':d,'מזהים':', '.join(sorted(keys)),
                 'הסבר':', '.join(reason) or (basis if keys else 'אין זיהוי ודאי לפי DOI או כותרת')}
        for k in keys:
            owners[k].append(entry)
        used.update(keys)
        output.append(entry)
    for entries in owners.values():
        if len(entries)>1:
            for e in entries:
                e.update(מצב=REVIEW, הסבר='כמה שורות בגיליון לאותו מזהה')
    candidates, pairs = {}, {}
    for e in output:
        if e['מצב']==MATCH and not linked[e['ID']]:
            k = e['מזהים']
            pairs[e['ID']] = [e['ID'],k,e['כותרת'],catalog[k].get('title',''),e['DOI'],e['הסבר'],date.today().isoformat()]
    inventory=[]
    for k,item in catalog.items():
        title = item.get('title','')
        d = doi(item.get('DOI',''))
        state = DUP if k in zdups else owners[k][0]['מצב'] if k in used else WAIT if k in pending or pending & tokens(title,d) else NEW
        if state==NEW and norm(title):
            candidates[k]=item
        inventory.append({'מזהה':k,'מצב':state,'כותרת':title,'DOI':d,
                          'ID בגיליון':', '.join(e['ID'] for e in owners[k]),
                          'חשד לכפילות עם':', '.join(sorted(group(tokens(re.sub(' [(][0-9]+[)](?=[.]pdf$)', '', title,flags=re.I),d))-{k})),
                          'אוספים':', '.join(item.get('collection_names',[])),
                          'תגיות':', '.join(item.get('tags',[]))})
    return output, inventory, pairs, candidates


def read_sheet(sh, name, headers):
    import gspread
    try:
        ws=sh.worksheet(name)
    except gspread.WorksheetNotFound:
        return []
    values=ws.get_all_values()
    if not values:
        return []
    fields=[h.strip() for h in values[0]]
    if len(values)>1 and not set(headers)<=set(fields):
        raise ValueError(name)
    return [dict(zip(fields,line)) for line in values[1:] if any(line)]


def scan(sh, client, bridge, columns):
    data=sh.sheet1.get_all_values()
    master=[dict(zip(data[0],line)) for line in data[1:] if any(line)]
    ids=[str(r['ID']) for r in master]
    if not master or len(ids)!=len(set(ids)) or not all(x.isdigit() for x in ids):
        raise ValueError('master')
    _,folders=bridge.paths(client)
    if bridge.ROOT not in folders:
        raise ValueError('root')
    cat=bridge.catalog(client,folders,[bridge.ROOT],True)
    if not cat:
        raise ValueError('empty')
    return compare(master,cat,read_sheet(sh,LINKS,HEAD),read_sheet(sh,QUEUE,columns))


def append(sh, name, headers, rows):
    import gspread
    if not rows:
        return
    try:
        ws=sh.worksheet(name)
    except gspread.WorksheetNotFound:
        ws=sh.add_worksheet(title=name,rows=max(200,len(rows)+1),cols=len(headers))
        ws.append_row(headers,value_input_option='RAW')
    fields=[v.strip() for v in ws.row_values(1)]
    if name==QUEUE and not fields and not ws.get_all_values():
        ws.append_row(headers,value_input_option='RAW')
        fields=headers
    if name==QUEUE and fields!=headers and len(ws.get_all_values())==1 and 'כותרת' in fields:
        extra=[h for h in headers if h not in fields]
        if extra:
            if ws.col_count<len(fields)+len(extra):
                ws.add_cols(len(fields)+len(extra)-ws.col_count)
            ws.update(values=[extra],range_name=gspread.utils.rowcol_to_a1(1,len(fields)+1),raw=True)
            fields=[v.strip() for v in ws.row_values(1)]
    if not set(headers)<=set(fields) or len(set(fields))!=len(fields):
        raise ValueError(name)
    rows=[[dict(zip(headers,row)).get(h,'') for h in fields] for row in rows]
    ws.append_rows(rows,value_input_option='RAW')


def stage(k,x):
    creators = ', '.join(c.get('name') or c.get('lastName','') for c in x.get('creators',[]))
    year=re.search(r'\d{4}',x.get('date',''))
    return [date.today().isoformat(),x['title'],creators,year[0] if year else '',
            ', '.join(x.get('countries',[])),doi(x.get('DOI','')),x.get('url',''),
            'Zotero','ממתין לקריאה','Zotero:'+k]


def batch(raw,missing,candidates,excluded):
    additions={}
    occupied=set(excluded)
    for line in raw.splitlines():
        if not line.strip():
            continue
        rid,key=line.split()
        if rid not in missing or key not in candidates or key in occupied or rid in additions:
            raise ValueError()
        entry=missing[rid]
        item=candidates[key]
        d=doi(item.get('DOI'))
        if d and entry['DOI'] and d!=entry['DOI']:
            raise ValueError()
        occupied.add(key)
        additions[rid]=[rid,key,entry['כותרת'],item['title'],entry['DOI'],'ידני',date.today().isoformat()]
    return additions


def render(gc, sid, client, bridge, columns, clear_queue):
    import streamlit as st
    import pandas as pd
    state=st.session_state
    with st.expander('סנכרון ובקרת איכות • גיליון מול Zotero'):
        st.caption('אוסף הדוקטורט וכל תתי־האוספים. הבדיקה קוראת מטא־נתונים בלבד. שמות קבצים עשויים להיות שונים מכותרות. התאמת DOI אינה בודקת את אמינות הפרסום.')
        if not gc or not sid:
            st.warning('נדרש חיבור לגיליון.')
            return
        if st.button('בדוק התאמה מול הגיליון'):
            state.pop('bridge_sync_report',None)
            try:
                state.bridge_sync_report=scan(gc.open_by_key(sid),client,bridge,columns)
            except Exception as exc:
                import traceback
                location=traceback.extract_tb(exc.__traceback__)
                detail=' '.join(str(f.lineno) for f in location if f.filename.endswith('vet_reconcile.py'))
                st.error(f'הבדיקה לא הושלמה. קוד תקלה {type(exc).__name__} {detail}')
        report=state.get('bridge_sync_report')
        if not report:
            return
        if state.pop('bridge_sync_saved',False):
            st.success('השמירה אומתה בקריאה חוזרת.')
        master,inventory,pairs,candidates=report
        for name,table in [('גיליון',master),('Zotero',inventory)]:
            frame=pd.DataFrame(table)
            st.write(f'{name} · {len(table)}')
            st.caption(' | '.join(f'{k} {v}' for k,v in frame['מצב'].value_counts().items()))
            st.dataframe(frame,hide_index=True,use_container_width=True)
        st.caption('שמירת התאמות מוסיפה שורות לגיליון התאמות_Zotero. מקורות שנבחרו יתווספו לתור_מקורות בלבד. אין שינוי בניתוחים, בתגיות או בספריית Zotero.')
        ids=st.multiselect('התאמות לשמירה',list(pairs),format_func=lambda i:f'{i} · {pairs[i][5]} · {pairs[i][2]} ↔ {pairs[i][3]}')
        keys=st.multiselect('מקורות להעברה לתור לאחר בדיקה',list(candidates),format_func=lambda k:f"{candidates[k]['title']} [{k}]")
        missing={e['ID']:e for e in master if e['מצב']==ONLY}
        manual=st.selectbox('קישור ידני לפי ID למסמך ששמו שונה', ['']+list(missing),
                            format_func=lambda i:f"{i} · {missing[i]['כותרת']}" if i else 'ללא קישור ידני')
        if manual:
            entry=missing[manual]
            valid=[k for k,x in candidates.items() if k not in keys and
                   (not entry['DOI'] or not doi(x.get('DOI')) or entry['DOI']==doi(x.get('DOI')))]
            target=st.selectbox('רשומה תואמת בזוטרו',['']+valid,
                                format_func=lambda k:f"{candidates[k]['title']} [{k}]" if k else 'בחר לאחר אימות')
            if target:
                st.write(candidates[target].get('url',''))
                pairs=dict(pairs)
                pairs[manual]=[manual,target,entry['כותרת'],candidates[target]['title'],entry['DOI'],'ידני',date.today().isoformat()]
                ids=[*ids,manual]
        raw=st.text_area('קישור מרובה לאחר בדיקה. בכל שורה ID ורווח ואז מזהה Zotero',
                         key='bridge_sync_batch_'+str(len(missing)))
        if raw.strip():
            try:
                extra=batch(raw,{i:m for i,m in missing.items() if i not in ids},candidates,
                            keys+[pairs[i][1] for i in ids])
            except ValueError:
                st.warning('יש לבדוק את המזהים. ייתכן קישור קיים, כפילות או סתירה ב־DOI.')
                return
            st.dataframe(pd.DataFrame(list(extra.values()),columns=HEAD),hide_index=True)
            pairs={**pairs,**extra}
            ids=[*ids,*extra]
        if (ids or keys) and st.button(f'שמור {len(ids)} התאמות והוסף {len(keys)} לתור'):
            try:
                with LOCK:
                    sh=gc.open_by_key(sid)
                    fresh=scan(sh,client,bridge,columns)
                    if fresh!=report:
                        state.bridge_sync_report=fresh
                        st.warning('הנתונים השתנו. לא נשמרו שינויים. פתח שוב את הבדיקה.')
                        return
                    append(sh,LINKS,HEAD,[pairs[i] for i in ids])
                    append(sh,QUEUE,columns,[stage(k,candidates[k]) for k in keys])
                    clear_queue()
                    updated=scan(sh,client,bridge,columns)
                    saved=read_sheet(sh,LINKS,HEAD)
                    queued=read_sheet(sh,QUEUE,columns)
                    if not all(any(str(r['ID'])==i and r['zotero_key']==pairs[i][1] for r in saved) for i in ids) or not all(any(r['הערה']=='Zotero:'+k for r in queued) for k in keys):
                        raise ValueError('verify')
                    state.bridge_sync_report=updated
                state.bridge_sync_saved=True
                st.rerun()
            except Exception as exc:
                import traceback
                location=traceback.extract_tb(exc.__traceback__)
                detail=' '.join(str(f.lineno) for f in location if f.filename.endswith('vet_reconcile.py'))
                st.warning(f'{type(exc).__name__} {detail}')
                clear_queue()
                state.pop('bridge_sync_report',None)
                st.error('השמירה לא אומתה במלואה. ייתכן שחלק מהשורות נשמרו. בצע בדיקה חוזרת לפני ניסיון נוסף.')
