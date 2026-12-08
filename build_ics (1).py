"""Builds schedule.ics for Arian's groups from the Avicenna Fall 2026-27 sheet.
Usage: python build_ics.py sheet.xlsx schedule.ics"""
import sys, re, hashlib
from openpyxl import load_workbook

# ---- your groups (edit here if they change) ----
def keep_av01(code,typ,grp,ci): return code=='AV-01' and ((ci==23 and grp=='SG4') or (ci==5 and typ=='Lect' and grp=='LG1'))
def keep_av13(code,typ,grp,ci): return code=='AV-13' and (grp=='SG2' or typ in('Lec','Lab'))
def keep_av3132(code,typ,grp,ci): return code in('AV-31','AV-32') and (grp in('PG3','LG3') or (grp=='' and typ in('Lec','Sem')))
def keep_av46(code,typ,grp,ci): return code in('AV-46','AV-46') and (grp=='LG2' or (grp=='' and typ in('Lec','Sem')))
def keep_av50(code,typ,grp,ci): return code=='AV-50'
SPECS=[('L1 - 1 Year',[5,23],keep_av01),('2 Year',[5,11],keep_av13),
       ('4 Year',[5,11,17],keep_av3132),('6 Year',[5],lambda *a:keep_av46(*a) or keep_av50(*a))]
# -------------------------------------------------
P={1:('09:00','09:45'),2:('09:55','10:40'),3:('10:50','11:35'),4:('11:45','12:30'),5:('12:40','13:25'),6:('13:35','14:20'),7:('14:30','15:15'),8:('15:25','16:10'),9:('16:20','17:05'),10:('17:15','18:00'),11:('18:10','18:55'),12:('19:05','19:50'),13:('20:00','20:45')}
TY={'Lec':'Lecture','Lect':'Lecture','Sem':'Seminar','Lab':'Lab','Pract':'Practical','Exam':'Exam'}
FIX={'Cinical':'Clinical','Reproductiive':'Reproductive','Bionformatics':'Bioinformatics'}
SHORT={'AV-01':'Comm & Collab A','AV-13':'Reproduction Block','AV-31':'Cardio-Vascular Block','AV-32':'Connective Tissue Block','AV-46':'Geriatrics Block','AV-50':'Pediatrics'}

def s(x):
    if x is None: return ''
    if isinstance(x,float) and x==int(x): return str(int(x))
    return re.sub(r'\s+',' ',str(x)).strip()
def iso(x):
    dd,mm,yy=x.split('.'); return f'{yy}-{int(mm):02d}-{int(dd):02d}'

wb=load_workbook(sys.argv[1]); names={n.strip():n for n in wb.sheetnames}
rows=[]; exams=[]
for sh,cols,fn in SPECS:
    ws=wb[names[sh.strip()]]; date=None
    for r in ws.iter_rows(min_row=4,values_only=True):
        if r[0]: date=s(r[0])
        for ci in cols:
            c=s(r[ci]) if ci<len(r) else ''
            if not c: continue
            m=re.match(r'(AV-?\s?\d+)',c); code=m.group(1).replace(' ','') if m else ''
            if code.startswith('AV') and '-' not in code: code='AV-'+code[2:]
            if 'Exam' in c:
                mm=re.search(r'AV-\d+',c)
                if mm and mm.group(0) in SHORT and r[3]: exams.append((date,int(r[3]),mm.group(0),sh))
                continue
            typ=s(r[ci+2]); grp=s(r[ci+3])
            if fn(code,typ,grp,ci) and r[3]:
                rows.append(dict(date=iso(date),p=int(r[3]),code=code,course=c,lect=s(r[ci+1]),type=typ,grp=grp,room=s(r[ci+4])))
rows.sort(key=lambda r:(r['date'],r['p'],r['course']))
ev=[]
for r in rows:
    key=(r['date'],r['code'],r['course'],r['type'],r['grp'],r['room'],r['lect'])
    if ev and ev[-1]['key']==key and ev[-1]['p1']==r['p']-1: ev[-1]['p1']=r['p']; continue
    ev.append(dict(key=key,p0=r['p'],p1=r['p'],**{k:r[k] for k in('date','code','course','type','grp','room','lect')}))
for x in ev: x['start']=P[x['p0']][0]; x['end']=P[x['p1']][1]
for date,p,code,sh in exams:
    ev.append(dict(date=iso(date),code=code,course='Midterm exam — '+SHORT[code],type='Exam',grp='',room='',lect='',p0=p,p1=p,start=P[p][0],end=P[p][1]))
ev.sort(key=lambda e:(e['date'],e['start']))

def esc(x): return x.replace('\\','\\\\').replace(';','\\;').replace(',','\\,').replace('\n','\\n')
def fold(l):
    parts=[];b=l.encode();first=True
    while True:
        lim=75 if first else 74
        if len(b)<=lim: parts.append(b.decode()); break
        k=lim
        while (b[k]&0xC0)==0x80: k-=1
        parts.append(b[:k].decode()); b=b[k:]; first=False
    return '\r\n '.join(parts)
L=['BEGIN:VCALENDAR','VERSION:2.0','PRODID:-//Fall 2026 Schedule//EN','CALSCALE:GREGORIAN','X-WR-CALNAME:Fall 2026 Schedule','X-WR-TIMEZONE:Asia/Tbilisi','REFRESH-INTERVAL;VALUE=DURATION:PT3H','X-PUBLISHED-TTL:PT3H',
'BEGIN:VTIMEZONE','TZID:Asia/Tbilisi','BEGIN:STANDARD','DTSTART:19700101T000000','TZOFFSETFROM:+0400','TZOFFSETTO:+0400','TZNAME:+04','END:STANDARD','END:VTIMEZONE']
for e in ev:
    if e['type']=='Exam': t=e['course']
    else:
        t=re.sub(r'^AV-?\s?\d+\s*-?\s*','',e['course']).strip(' ,-')
        for k,v in FIX.items(): t=t.replace(k,v)
        t=f"{e['code']} {t} ({TY[e['type']]})"
    room=e['room']; room='Room '+room if room.isdigit() else room
    d=e['date'].replace('-','')
    desc=' · '.join(x for x in [TY[e['type']],('Group '+e['grp']) if e['grp'] else '',e['lect']] if x)
    uid=hashlib.md5(f"{e['date']}{e['start']}{e['code']}{e['course']}{e['type']}{e['grp']}".encode()).hexdigest()
    L+=['BEGIN:VEVENT',f'UID:{uid}@fall26','DTSTAMP:20260101T000000Z',
        f'DTSTART;TZID=Asia/Tbilisi:{d}T{e["start"].replace(":","")}00',f'DTEND;TZID=Asia/Tbilisi:{d}T{e["end"].replace(":","")}00','SUMMARY:'+esc(t)]
    if room: L.append('LOCATION:'+esc(room))
    L.append('DESCRIPTION:'+esc(desc))
    L+=['BEGIN:VALARM','ACTION:DISPLAY','DESCRIPTION:'+esc(t),'TRIGGER:-PT30M','END:VALARM']
    if e['type']=='Exam': L+=['BEGIN:VALARM','ACTION:DISPLAY','DESCRIPTION:'+esc(t),'TRIGGER:-P1D','END:VALARM']
    L.append('END:VEVENT')
L.append('END:VCALENDAR')
open(sys.argv[2],'w',newline='',encoding='utf-8').write('\r\n'.join(fold(x) for x in L)+'\r\n')
print(len(ev),'events written')
