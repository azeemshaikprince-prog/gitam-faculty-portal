"""Hosted WSGI portal. Run with one Gunicorn worker and multiple threads."""
import os, json, base64, hmac, shutil, zipfile
from io import BytesIO
from pathlib import Path
from urllib.parse import urlsplit
import app as core

ROOT=Path(__file__).resolve().parent
core.DATA=Path(os.environ.get('DATA_DIR', str(ROOT/'storage'))) / 'preferences.xlsx'
ADMIN=os.environ.get('ADMIN_PASSWORD','')
VIEWER=os.environ.get('VIEWER_PASSWORD','')
if len(ADMIN)<12 or len(VIEWER)<12 or ADMIN==VIEWER:
    raise RuntimeError('Set different ADMIN_PASSWORD and VIEWER_PASSWORD values, at least 12 characters each.')
core.DATA.parent.mkdir(parents=True,exist_ok=True)
if not core.DATA.exists(): shutil.copyfile(ROOT/'sample'/'preferences.xlsx',core.DATA)
XLS='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

def application(env, start):
    def response(body,status='200 OK',mime='application/json; charset=utf-8',extra=()):
        if not isinstance(body,bytes): body=json.dumps(body,ensure_ascii=False).encode()
        headers=[('Content-Type',mime),('Content-Length',str(len(body))),('Cache-Control','no-store'),('X-Content-Type-Options','nosniff'),('Referrer-Policy','no-referrer'),('X-Frame-Options','DENY'),('Content-Security-Policy',"default-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; object-src 'none'; frame-ancestors 'none'")]
        start(status,headers+list(extra));return [body]
    path=env.get('PATH_INFO','/');method=env.get('REQUEST_METHOD','GET')
    if path=='/healthz' and method=='GET': return response({'ok':True})
    role=None
    try:
        a=env.get('HTTP_AUTHORIZATION','');scheme,token=a.split(' ',1)
        if scheme.lower()=='basic':
            u,p=base64.b64decode(token,validate=True).decode().split(':',1)
            if u=='admin' and hmac.compare_digest(p.encode(),ADMIN.encode()):role='admin'
            if u=='viewer' and hmac.compare_digest(p.encode(),VIEWER.encode()):role='viewer'
    except (ValueError,UnicodeError): pass
    if role is None:return response({'error':'Sign in required'},'401 Unauthorized',extra=[('WWW-Authenticate','Basic realm="Faculty Portal", charset="UTF-8"')])
    def dataset():
        d=core.current();d['canImport']=role=='admin';return d
    try:
        if method=='GET':
            if path=='/api/data':return response(dataset())
            if path=='/api/original':
                with core.LOCK:b=core.DATA.read_bytes()
                return response(b,mime=XLS,extra=[('Content-Disposition','attachment; filename="faculty_preferences_original.xlsx"')])
            files={'/':('index.html','text/html'),'/style.css':('style.css','text/css'),'/app.js':('app.js','application/javascript')}
            if path in files:
                f,t=files[path];return response((ROOT/'static'/f).read_bytes(),mime=t+'; charset=utf-8')
        if method=='POST':
            # Custom header cannot be sent cross-origin by a browser without CORS permission.
            if env.get('HTTP_X_PORTAL_REQUEST')!='1':return response({'error':'Invalid request'},'403 Forbidden')
            origin=env.get('HTTP_ORIGIN',''); expected=os.environ.get('RENDER_EXTERNAL_URL','') or os.environ.get('PUBLIC_ORIGIN','')
            if origin and expected and origin.rstrip('/')!=expected.rstrip('/'):return response({'error':'Invalid origin'},'403 Forbidden')
            if path=='/api/import' and role!='admin':return response({'error':'Only administrators may import'},'403 Forbidden')
            if path not in ('/api/import','/api/export'):return response({'error':'Not found'},'404 Not Found')
            n=int(env.get('CONTENT_LENGTH') or '0'); limit=core.LIMIT if path=='/api/import' else 1024*1024
            if not 0<n<=limit:return response({'error':'Empty or oversized request'},'413 Payload Too Large')
            b=env['wsgi.input'].read(n)
            if path=='/api/import':
                with zipfile.ZipFile(BytesIO(b)) as z:
                    entries=z.infolist()
                    if len(entries)>1000 or sum(x.file_size for x in entries)>80*1024*1024:raise ValueError('Workbook exceeds processing limits')
                d=core.parse(b)
                with core.LOCK:
                    temp=core.DATA.with_suffix('.tmp');temp.write_bytes(b);temp.replace(core.DATA)
                d['canImport']=True;return response(d)
            req=json.loads(b);out=core.export(core.current(),set(req['ids']),int(req.get('rank',0)))
            return response(out,mime=XLS,extra=[('Content-Disposition','attachment; filename="filtered_faculty_preferences.xlsx"')])
    except (ValueError,KeyError,TypeError,zipfile.BadZipFile, OSError):return response({'error':'Invalid request or workbook. Check the file format and headers.'},'400 Bad Request')
    except Exception:
        return response({'error':'Unable to process request. Check the server logs or workbook.'},'400 Bad Request')
    return response({'error':'Not found'},'404 Not Found')
