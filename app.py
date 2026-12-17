"""Local faculty portal. Run: python app.py"""
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from io import BytesIO
from datetime import date, datetime, time
from urllib.parse import urlparse
from collections import Counter
import json, re, threading
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
DATA = ROOT / 'data' / 'preferences.xlsx'
LOCK = threading.RLock()
LIMIT = 20 * 1024 * 1024

def norm(s): return re.sub(r'[^a-z0-9]', '', str(s).lower())
def cell(v):
    if v is None: return ''
    if isinstance(v, (datetime, date, time)): return v.isoformat(sep=' ') if isinstance(v, datetime) else v.isoformat()
    return v if isinstance(v, (str, int, float, bool)) else str(v)

def columns(headers):
    h = [norm(v) for v in headers]
    def find(*names): return next((i for i,x in enumerate(h) if x in names), None)
    def pref(n): return next((i for i,x in enumerate(h) if re.match(rf'^(?:subject)?preference0?{n}(?!\d)',x) or x in (f'pref{n}',f'choice{n}',f'priority{n}')),None)
    return dict(name=find('facultyname','nameof faculty'.replace(' ',''),'nameoffaculty','name','employeename','staffname'), employee=find('employeeid','empid','facultyid','staffid','employeenumber'), email=find('gitammailid','giitammailid','gitamemailid','gitamemail','emailaddress','email','mailid'), experience=next((i for i,x in enumerate(h) if 'experience' in x),None), semester=find('semester','sem','semestername','semester number'.replace(' ','')), branch=find('branch','department','dept','program','programme','specialization'), designation=find('designation','position','role'), prefs=[pref(n) for n in (1,2,3)])

def subject(value):
    raw=str(value or '').strip()
    urls=re.findall(r'https?://[^\s,]+',raw)
    clean=re.sub(r'https?://[^\s,]+','',raw).strip()
    # Google Form choices start with a serial number, then a course code.
    clean=re.sub(r'^\d+\s+(?=[A-Za-z0-9]*[A-Za-z])','',clean)
    m=re.match(r'^((?:\d{2})?[A-Za-z]{2,}[A-Za-z0-9]*\d[A-Za-z0-9]*)\s*[-–:]?\s+(.+)$',clean)
    return dict(raw=raw, code=m.group(1) if m else '', title=m.group(2).strip() if m else clean, url=urls[0] if urls else '')

def parse(blob):
    wb=load_workbook(BytesIO(blob),read_only=True,data_only=True)
    sheets=[]; candidates=[]
    try:
        for ws in wb.worksheets:
            values=[[cell(x) for x in r] for r in ws.iter_rows(values_only=True)]
            width=max((i+1 for r in values for i,v in enumerate(r) if v!=''),default=0)
            while values and not any(x!='' for x in values[-1]): values.pop()
            values=[(r+['']*width)[:width] for r in values]
            sheets.append(dict(name=ws.title,rows=values))
            for index,row in enumerate(values[:30]):
                c=columns(row)
                if c['name'] is not None and all(p is not None for p in c['prefs']):
                    candidates.append((len(candidates),ws.title,index,row,c,values)); break
        if not candidates: raise ValueError('No faculty preference sheet found. Include Faculty Name and Preference 1, Preference 2, Preference 3 headers.')
        _,sheet,header_index,headers,c,values=candidates[0]
        def get(row,key): return row[c[key]] if c[key] is not None else ''
        records=[]
        for rownum,row in enumerate(values[header_index+1:],header_index+2):
            if not any(x!='' for x in row): continue
            name=str(get(row,'name')).strip(); employee=str(get(row,'employee')).strip()
            records.append(dict(id=rownum,name=name,employee=employee,email=str(get(row,'email')),experience=get(row,'experience'),semester=str(get(row,'semester')).strip(),branch=str(get(row,'branch')).strip(),designation=str(get(row,'designation')).strip(),prefs=[subject(row[i]) for i in c['prefs']],values=row))
        if not records: raise ValueError('The preference sheet has headers but no responses.')
        ids=Counter((r['employee'] or r['name'].casefold() or f"row-{r['id']}") for r in records)
        for r in records: r['duplicate']=ids[r['employee'] or r['name'].casefold() or f"row-{r['id']}"]>1
        return dict(sheet=sheet,headers=headers,records=records,sheets=sheets,faculty=len(ids),duplicates=sum(n>1 for n in ids.values()),fields={k:c[k] is not None for k in ('semester','branch','designation','employee','experience')},extraPreferenceSheets=[x[1] for x in candidates[1:]])
    finally: wb.close()

def current():
    with LOCK: return parse(DATA.read_bytes())

def export(data, ids, rank):
    wb=Workbook(); ws=wb.active; ws.title='Filtered preferences'
    headers=['Selected preference rank','Selected course code','Selected subject']+data['headers'] if rank in (1,2,3) else data['headers']
    def append(values):
        ws.append(values)
        # Force user-supplied text to remain text, not an Excel formula.
        for c in ws[ws.max_row]:
            if isinstance(c.value,str): c.data_type='s'
    append(headers)
    for r in data['records']:
        if r['id'] not in ids: continue
        p=r['prefs'][rank-1] if rank in (1,2,3) else None
        append(([rank,p['code'],p['title']] if p else [])+r['values'])
    for c in ws[1]: c.fill=PatternFill('solid',fgColor='07564B'); c.font=Font(bold=True,color='FFFFFF'); c.alignment=Alignment(wrap_text=True)
    ws.row_dimensions[1].height=44; ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    for i,h in enumerate(headers,1): ws.column_dimensions[get_column_letter(i)].width=min(65,max(18,len(str(h))//2+8))
    out=BytesIO(); wb.save(out); return out.getvalue()

class Handler(BaseHTTPRequestHandler):
    def send_bytes(self,b,kind,status=200,filename=None):
        self.send_response(status); self.send_header('Content-Type',kind); self.send_header('Content-Length',str(len(b))); self.send_header('Cache-Control','no-store'); self.send_header('X-Content-Type-Options','nosniff'); self.send_header('Content-Security-Policy',"default-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; object-src 'none'; frame-ancestors 'none'")
        if filename: self.send_header('Content-Disposition',f'attachment; filename="{filename}"')
        self.end_headers(); self.wfile.write(b)
    def json(self,obj,status=200): self.send_bytes(json.dumps(obj,ensure_ascii=False).encode(),'application/json; charset=utf-8',status)
    def do_GET(self):
        path=urlparse(self.path).path
        try:
            if path=='/api/data': self.json(current()); return
            if path=='/api/original':
                with LOCK: b=DATA.read_bytes()
                self.send_bytes(b,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',filename='faculty_preferences_original.xlsx'); return
            files={'/':('index.html','text/html'),'/style.css':('style.css','text/css'),'/app.js':('app.js','application/javascript')}
            if path in files:
                f,t=files[path]; self.send_bytes((ROOT/'static'/f).read_bytes(),t+'; charset=utf-8'); return
            self.json({'error':'Not found'},404)
        except Exception as e: self.json({'error':str(e)},400)
    def do_POST(self):
        try:
            # The local API accepts only same-origin browser requests.
            origin=self.headers.get('Origin')
            if origin and origin not in ('http://127.0.0.1:8000','http://localhost:8000'): raise ValueError('Invalid origin.')
            length=int(self.headers.get('Content-Length','0'))
            if not 0<length<=LIMIT: raise ValueError('File is empty or exceeds 20 MB.')
            b=self.rfile.read(length); path=urlparse(self.path).path
            if path=='/api/import':
                data=parse(b) # validate before replacing the saved workbook
                with LOCK:
                    DATA.parent.mkdir(exist_ok=True); temp=DATA.with_suffix('.tmp'); temp.write_bytes(b); temp.replace(DATA)
                self.json(data); return
            if path=='/api/export':
                req=json.loads(b); data=current(); out=export(data,set(req['ids']),int(req.get('rank',0)))
                self.send_bytes(out,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',filename='filtered_faculty_preferences.xlsx'); return
            self.json({'error':'Not found'},404)
        except Exception as e: self.json({'error':str(e)},400)

if __name__=='__main__':
    print('GITAM Faculty Preference Portal: http://127.0.0.1:8000',flush=True)
    print('Press Control+C to stop. Local access only.',flush=True)
    ThreadingHTTPServer(('127.0.0.1',8000),Handler).serve_forever()
