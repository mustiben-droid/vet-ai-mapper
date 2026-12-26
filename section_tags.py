"""Additive review index. All identifiers and classifications stay in private storage."""
from vet_reconcile import read_sheet, append, LOCK, LINKS, HEAD
SHEET='תגיות_סקירה'
FIELDS=['מזהה','כותרת','מדינות','סעיפים']
C=dict(DE='גרמניה',NL='הולנד',SG='סינגפור',IL='ישראל',US='ארה״ב',EU='אירופה',X='בינלאומי והשוואתי',U='ללא שיוך מדינתי')
T=dict(D='1 מידול ותכן הנדסי',S='2 מבנה החינוך המקצועי',P='3.1 מדיניות ממשלתית',I='3.1 מנגנוני הטמעה',B='3.1 יוזמות מהשטח',L='3.2 שותפות חינוך ותעשייה',W='3.2 שימוש בתעשייה ודרישות מקצועיות',C='3.3 תוכניות לימודים',T='3.3 הכשרת מורים',H='3.3 דרכי הוראה',A='3.4 הערכה והסמכה',F='3.5 חסמים ומוכנות',E='3.5 אתיקה ופרטיות',J='4 מומחיות ושיקול דעת מקצועי',R='לבדיקת מקור')
SEP=' | '

def parse(raw,inventory):
    plan={}
    for line in raw.strip().splitlines():
        k,c,t=line.split()
        if k not in inventory or k in plan:
            raise ValueError(k)
        plan[k]=[k,inventory[k],SEP.join(C[i] for i in dict.fromkeys(c.split(','))),SEP.join(T[i] for i in dict.fromkeys(t))]
    return plan

def matches(row,c,t):
    return (not c or bool(set(c)&set(row['מדינות'].split(SEP)))) and set(t)<=set(row['סעיפים'].split(SEP))

def filters(df,gc,sid):
    import streamlit as st
    c=st.multiselect('מדינות בסקירה (אחת לפחות)',list(C.values()))
    t=st.multiselect('סעיפי הסקירה (כולם יחד)',list(T.values()))
    if not (c or t):
        return df
    try:
        index={r['מזהה']:r for r in read_sheet(gc.open_by_key(sid),SHEET,FIELDS)}
        ids={k[2:] for k,r in index.items() if k.startswith('M:') and matches(r,c,t)}
        return df[df['ID'].astype(str).str.replace(r'\.0$','',regex=True).isin(ids)]
    except Exception:
        st.warning('מסנן הסקירה אינו זמין')
        return df.iloc[:0]

def sync(api,plan,allowed,progress):
    failures=[]
    for n,(k,row) in enumerate(plan.items(),1):
        progress.progress(n/len(plan))
        if not k.startswith('Z:'):
            continue
        path='items/'+k[2:]
        try:
            item=api.get(path).raise_for_status().json()
            d=item['data']
            if d.get('deleted') or not allowed.intersection(d.get('collections',[])) or d.get('title','')!=row[1]:
                raise ValueError()
            old=d.get('tags',[])
            existing={x['tag'] for x in old}
            wanted={'VET · '+x for x in (row[2]+SEP+row[3]).split(SEP)}
            add=[{'tag':x} for x in sorted(wanted-existing)]
            if add:
                api.patch(path,json={'tags':old+add},headers={'If-Unmodified-Since-Version':str(item['version'])}).raise_for_status()
                check=api.get(path).raise_for_status().json()['data']['tags']
                if not (existing|wanted)<={x['tag'] for x in check}:
                    raise ValueError()
        except Exception:
            failures.append(k)
    return failures

def render(gc,sid,client,bridge):
    import streamlit as st
    import httpx
    with st.expander('סעיפי הסקירה • חיתוך וסנכרון תגיות'):
        try:
            if st.button('טען אינדקס סקירה'):
                sh=gc.open_by_key(sid)
                data=sh.sheet1.get_all_values()
                master=[dict(zip(data[0],r)) for r in data[1:] if any(r)]
                _,folders=bridge.paths(client)
                cat=bridge.catalog(client,folders,[bridge.ROOT],True)
                inv={'M:'+r['ID']:r['כותרת'] for r in master}
                if len(inv)!=len(master): raise ValueError()
                inv.update({'Z:'+k:r.get('title','') for k,r in cat.items()})
                info={**{'M:'+r['ID']:r.get('מדינה','') for r in master},**{'Z:'+k:','.join(r['countries']) for k,r in cat.items()}}
                st.session_state.review_inv=(inv,info)
            if 'review_inv' not in st.session_state: return
            inv,info=st.session_state.review_inv
            st.code('\n'.join(k+' '+str(info[k])+' | '+v.replace('\n',' ') for k,v in inv.items()))
            st.caption(str(C)+' • '+str(T))
            raw=st.text_area('מפת תיוג לפי מזהה',help='שורה לכל מקור, לדוגמה M:12 DE,NL PT')
            plan=parse(raw,inv)
            if plan:
                st.caption(f"מאגר {sum(k.startswith('M:') for k in plan)} • Zotero {sum(k.startswith('Z:') for k in plan)} • חסרים {len(inv)-len(plan)}")
                st.dataframe([dict(zip(FIELDS,r)) for r in plan.values()])
            if st.button('הוסף תגיות למאגר ול־Zotero ואמת',disabled=not plan):
                sh=gc.open_by_key(sid)
                fresh=sh.sheet1.get_all_values()
                titles={'M:'+r[fresh[0].index('ID')]:r[fresh[0].index('כותרת')] for r in fresh[1:] if any(r)}
                if any(k.startswith('M:') and titles.get(k)!=r[1] for k,r in plan.items()): raise ValueError()
                for link in read_sheet(sh,LINKS,HEAD):
                    a,b='M:'+link['ID'],'Z:'+link['zotero_key']
                    if a in plan and b in plan and plan[a][2:]!=plan[b][2:]:
                        st.error('סתירת תיוג '+a+' '+b)
                        return
                with LOCK:
                    old={r['מזהה']:[r[h] for h in FIELDS] for r in read_sheet(sh,SHEET,FIELDS)}
                    if any(old.get(k,v)!=v for k,v in plan.items()):
                        st.error('קיים סיווג שונה באינדקס')
                        return
                    append(sh,SHEET,FIELDS,[r for k,r in plan.items() if k not in old])
                    saved={r['מזהה']:[r[h] for h in FIELDS] for r in read_sheet(sh,SHEET,FIELDS)}
                    if any(saved.get(k)!=v for k,v in plan.items()): raise ValueError()
                st.success(f'אומתו באינדקס {len(plan)} רשומות')
                uid=int(st.secrets.get('ZOTERO_USER_ID') or st.secrets['ZOTERO_LIBRARY_ID'])
                with httpx.Client(base_url=f'https://api.zotero.org/users/{uid}/',timeout=30,headers={'Zotero-API-Key':str(st.secrets['ZOTERO_API_KEY']).strip(),'Zotero-API-Version':'3'}) as api:
                    failures=sync(api,plan,set(bridge.allowed_scope(bridge.paths(client)[1])),st.progress(0))
                st.success(f"אומתו ב־Zotero {sum(k.startswith('Z:') for k in plan)-len(failures)}")
                if failures: st.warning('לא אומתו '+', '.join(failures))
            if st.checkbox('חיתוך האינדקס השמור כולל מקורות Zotero'):
                c=st.multiselect('מדינות באינדקס',list(C.values()))
                t=st.multiselect('כל הסעיפים הנבחרים',list(T.values()))
                result=[r for r in read_sheet(gc.open_by_key(sid),SHEET,FIELDS) if matches(r,c,t)]
                st.caption(f'{len(result)} רשומות משתי המערכות, כולל חפיפות')
                st.dataframe(result)
        except Exception as e:
            st.error('בדוק את המיפוי ואת החיבור • '+type(e).__name__)
