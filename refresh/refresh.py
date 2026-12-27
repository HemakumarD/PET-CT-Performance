"""Rebuild the de-identified PET-CT case list from the tracker and patch it into ../index.html.
Usage: python3 refresh/refresh.py "<tracker.xlsx>" [cases_out.json]
Prints CHANGED or UNCHANGED. Patient names, UHIDs and bill numbers are never read into the output."""
import openpyxl,json,sys,re,datetime,warnings,os
warnings.filterwarnings('ignore')
src=sys.argv[1];out=sys.argv[2] if len(sys.argv)>2 else '/tmp/cases.json'
wb=openpyxl.load_workbook(src,data_only=True,read_only=False)
ws=wb['PET-CT'];t=ws.tables['Table2']
from openpyxl.utils import range_boundaries
c0,r0,c1,r1=range_boundaries(t.ref)
rows=[];blank=0
for cells in ws.iter_rows(min_row=r0,max_row=r0+20000,min_col=c0,max_col=c1):   # also picks up rows typed below the table's end
    if cells[0].row==r0 or any(c.value not in (None,'') for c in cells):blank=0;rows.append(list(cells))
    else:
        blank+=1
        if blank>=30:break
hdr=[str(c.value).strip() for c in rows[0]]
ix={h:i for i,h in enumerate(hdr)}
def proper(s):
    s=re.sub(r'\s+',' ',str(s or '').strip())
    return s
def study(s):
    s=str(s or '').lower()
    if 'brain' in s:return 'Brain'
    if 'cardiac' in s:return 'Cardiac'
    if 'head' in s:return 'Head & Neck'
    return 'Whole body'
def num(v):
    try:
        f=float(v);return int(f) if f==int(f) else f
    except:return 0
res=[]
for r in rows[1:]:
    v=[c.value for c in r]
    d=v[ix['Date']]
    if not d:continue
    if isinstance(d,datetime.datetime):d=d.date().isoformat()
    else:d=str(d)[:10]
    ref=proper(v[ix['Referred By']])
    if ref=='Dr. Prabu P - Dr. Satya Prasad N':ref='Dr. Prabu P'
    unit=proper(v[ix['Unit Name']]);mgr=proper(v[ix['Manager Name']])
    if unit in('','Unspecified','Outside'):unit='Walk-In'
    if mgr in('','Unspecified'):mgr='Walk-In'
    sp=proper(v[ix['Speciality']]) or 'Unspecified'
    if not ref or re.fullmatch(r'[\d.]+',ref):ref='Unspecified'
    g=str(v[ix['Gender']] or '').strip().upper()[:1]
    res.append(dict(date=d,month=d[:7],mode=str(v[ix['Mode']]).strip().upper(),unit=unit,manager=mgr,speciality=sp,referrer=ref,study=study(v[ix['Study']]),actual=num(v[ix['Actual Amount']]),discount=num(v[ix['Discount']]),total=(num(v[ix['Total Amount']]) if v[ix['Total Amount']] not in (None,'') else num(v[ix['Actual Amount']])-num(v[ix['Discount']])),gender=g))

assert len(res)>500,'too few rows read: '+str(len(res))
js=json.dumps(res,separators=(',',':'))
open(out,'w').write(js)
html=os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','index.html')
t=open(html,encoding='utf-8').read()
a=t.index('dash.setCases([')+len('dash.setCases(');b=t.index('.map(norm));',a)
cur=json.loads(t[a:b])
if len(res)<len(cur) or max(r['date'] for r in res)<max(r['date'] for r in cur):
    print('STALE: tracker has',len(res),'cases up to',max(r['date'] for r in res),'but the dashboard already has',len(cur),'up to',max(r['date'] for r in cur),'- not overwriting');sys.exit(0)
if t[a:b]==js:
    print('UNCHANGED',len(res))
else:
    open(html,'w',encoding='utf-8').write(t[:a]+js+t[b:]);print('CHANGED',len(res))
