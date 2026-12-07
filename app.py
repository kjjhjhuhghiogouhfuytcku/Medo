import os, hmac, secrets, sqlite3, csv, json, uuid, re, hashlib, base64
from io import BytesIO
from contextlib import contextmanager
from datetime import datetime
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, abort, send_file, send_from_directory
from werkzeug.security import generate_password_hash, check_password_hash
try:
    import psycopg2
    from psycopg2.extras import DictCursor
except ImportError:
    psycopg2=None; DictCursor=None
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

APP_DIR=os.path.dirname(os.path.abspath(__file__))
DB_PATH=os.environ.get('DATABASE_PATH',('/tmp/algeneral.db' if os.environ.get('VERCEL') else os.path.join(APP_DIR,'algeneral.db')))
STAGING_DIR=os.path.join('/tmp','algeneral_staging') if os.environ.get('VERCEL') else os.path.join(APP_DIR,'staging')
os.makedirs(STAGING_DIR,exist_ok=True)
app=Flask(__name__)
app.secret_key=os.environ.get('SECRET_KEY') or secrets.token_hex(32)
app.config.update(MAX_CONTENT_LENGTH=5*1024*1024,SESSION_COOKIE_HTTPONLY=True,SESSION_COOKIE_SAMESITE='Lax',SESSION_COOKIE_SECURE=os.environ.get('COOKIE_SECURE','0')=='1')


class PGCursorProxy:
    def __init__(self, cursor): self.cursor=cursor
    def execute(self, sql, args=None):
        sql=sql.replace('?', '%s')
        if 'INSERT OR IGNORE INTO' in sql.upper(): sql=re.sub(r'INSERT\s+OR\s+IGNORE\s+INTO','INSERT INTO',sql,flags=re.I); sql += ' ON CONFLICT DO NOTHING'
        self.cursor.execute(sql,args or ())
        return self
    def fetchone(self): return self.cursor.fetchone()
    def fetchall(self): return self.cursor.fetchall()
    @property
    def rowcount(self): return self.cursor.rowcount
    def __iter__(self): return iter(self.cursor)
class PGConnProxy:
    def __init__(self, conn): self.conn=conn
    def cursor(self): return PGCursorProxy(self.conn.cursor())
    def execute(self, sql, args=None): return self.cursor().execute(sql,args)
    def __getattr__(self,n): return getattr(self.conn,n)

@contextmanager
def db():
    database_url=os.environ.get('DATABASE_URL','').strip()
    if database_url:
        if not psycopg2: raise RuntimeError('ثبّت psycopg2-binary للاتصال بقاعدة Neon.')
        conn=psycopg2.connect(database_url,sslmode='require',cursor_factory=DictCursor)
        try:
            yield PGConnProxy(conn); conn.commit()
        except Exception:
            conn.rollback(); raise
        finally: conn.close()
    else:
        conn=sqlite3.connect(DB_PATH,timeout=20); conn.row_factory=sqlite3.Row; conn.execute('PRAGMA foreign_keys=ON')
        try:
            yield conn; conn.commit()
        except Exception:
            conn.rollback(); raise
        finally: conn.close()

def init_db():
    if os.environ.get('DATABASE_URL'):
        with db() as c:
            cur=c.cursor()
            statements=[
            "CREATE TABLE IF NOT EXISTS records(id BIGSERIAL PRIMARY KEY,name TEXT NOT NULL,phone TEXT NOT NULL UNIQUE,details TEXT NOT NULL DEFAULT '',consent INTEGER NOT NULL DEFAULT 0,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)",
            "CREATE TABLE IF NOT EXISTS accounts(role TEXT PRIMARY KEY,username TEXT NOT NULL,password_hash TEXT NOT NULL,updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)",
            "CREATE TABLE IF NOT EXISTS activity(id BIGSERIAL PRIMARY KEY,role TEXT,action TEXT NOT NULL,target TEXT DEFAULT '',created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)",
            "CREATE TABLE IF NOT EXISTS notifications(id BIGSERIAL PRIMARY KEY,role TEXT NOT NULL,title TEXT NOT NULL,message TEXT NOT NULL,read_at TIMESTAMP,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)",
            "CREATE TABLE IF NOT EXISTS favorites(id BIGSERIAL PRIMARY KEY,role TEXT NOT NULL,record_id BIGINT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,UNIQUE(role,record_id),FOREIGN KEY(record_id) REFERENCES records(id) ON DELETE CASCADE)",
            "CREATE TABLE IF NOT EXISTS saved_searches(id BIGSERIAL PRIMARY KEY,role TEXT NOT NULL,label TEXT NOT NULL,query TEXT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)",
            "CREATE TABLE IF NOT EXISTS support_tickets(id BIGSERIAL PRIMARY KEY,ticket_no TEXT UNIQUE NOT NULL,role TEXT NOT NULL,owner_username TEXT NOT NULL,subject TEXT NOT NULL,category TEXT NOT NULL DEFAULT 'عام',priority TEXT NOT NULL DEFAULT 'عادي',status TEXT NOT NULL DEFAULT 'جديدة',created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,rating INTEGER)",
            "CREATE TABLE IF NOT EXISTS support_messages(id BIGSERIAL PRIMARY KEY,ticket_id BIGINT NOT NULL REFERENCES support_tickets(id) ON DELETE CASCADE,sender_role TEXT NOT NULL,message TEXT NOT NULL,attachment_name TEXT,attachment_data BYTEA,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)",
            "CREATE TABLE IF NOT EXISTS api_keys(id BIGSERIAL PRIMARY KEY,label TEXT NOT NULL,key_hash TEXT UNIQUE NOT NULL,key_prefix TEXT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,last_used_at TIMESTAMP,revoked INTEGER NOT NULL DEFAULT 0)",
            "CREATE TABLE IF NOT EXISTS import_staging(token TEXT PRIMARY KEY,payload TEXT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP)"
            ]
            for q in statements: cur.execute(q)
            cur.execute('CREATE INDEX IF NOT EXISTS idx_records_name ON records(name)')
            cur.execute('CREATE INDEX IF NOT EXISTS idx_records_phone ON records(phone)')
            cur.execute('CREATE INDEX IF NOT EXISTS idx_notifications_role ON notifications(role,read_at)')
            cur.execute('CREATE INDEX IF NOT EXISTS idx_tickets_role ON support_tickets(role,status)')
            for role in ('user','admin','developer'):
                prefix={'user':'USER','admin':'ADMIN','developer':'DEV'}[role]; uname=os.environ.get(prefix+'_USERNAME'); pwd=os.environ.get(prefix+'_PASSWORD'); ph=os.environ.get(prefix+'_PASSWORD_HASH')
                if uname and (pwd or ph):
                    cur.execute('SELECT 1 FROM accounts WHERE role=%s',(role,))
                    if not cur.fetchone(): cur.execute('INSERT INTO accounts(role,username,password_hash) VALUES(%s,%s,%s)',(role,uname,ph or generate_password_hash(pwd)))
    else:
        with db() as c:
            c.executescript('''
            CREATE TABLE IF NOT EXISTS records(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT NOT NULL,phone TEXT NOT NULL UNIQUE,details TEXT NOT NULL DEFAULT '',consent INTEGER NOT NULL DEFAULT 0,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS accounts(role TEXT PRIMARY KEY,username TEXT NOT NULL,password_hash TEXT NOT NULL,updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS activity(id INTEGER PRIMARY KEY AUTOINCREMENT,role TEXT,action TEXT NOT NULL,target TEXT DEFAULT '',created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS notifications(id INTEGER PRIMARY KEY AUTOINCREMENT,role TEXT NOT NULL,title TEXT NOT NULL,message TEXT NOT NULL,read_at TIMESTAMP,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS favorites(id INTEGER PRIMARY KEY AUTOINCREMENT,role TEXT NOT NULL,record_id INTEGER NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,UNIQUE(role,record_id),FOREIGN KEY(record_id) REFERENCES records(id) ON DELETE CASCADE);
            CREATE TABLE IF NOT EXISTS saved_searches(id INTEGER PRIMARY KEY AUTOINCREMENT,role TEXT NOT NULL,label TEXT NOT NULL,query TEXT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS support_tickets(id INTEGER PRIMARY KEY AUTOINCREMENT,ticket_no TEXT UNIQUE NOT NULL,role TEXT NOT NULL,owner_username TEXT NOT NULL,subject TEXT NOT NULL,category TEXT NOT NULL DEFAULT 'عام',priority TEXT NOT NULL DEFAULT 'عادي',status TEXT NOT NULL DEFAULT 'جديدة',created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,rating INTEGER);
            CREATE TABLE IF NOT EXISTS support_messages(id INTEGER PRIMARY KEY AUTOINCREMENT,ticket_id INTEGER NOT NULL REFERENCES support_tickets(id) ON DELETE CASCADE,sender_role TEXT NOT NULL,message TEXT NOT NULL,attachment_name TEXT,attachment_data BLOB,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS api_keys(id INTEGER PRIMARY KEY AUTOINCREMENT,label TEXT NOT NULL,key_hash TEXT UNIQUE NOT NULL,key_prefix TEXT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,last_used_at TIMESTAMP,revoked INTEGER NOT NULL DEFAULT 0);
            CREATE TABLE IF NOT EXISTS import_staging(token TEXT PRIMARY KEY,payload TEXT NOT NULL,created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
            ''')
            c.execute('CREATE INDEX IF NOT EXISTS idx_records_name ON records(name)'); c.execute('CREATE INDEX IF NOT EXISTS idx_records_phone ON records(phone)'); c.execute('CREATE INDEX IF NOT EXISTS idx_notifications_role ON notifications(role,read_at)'); c.execute('CREATE INDEX IF NOT EXISTS idx_tickets_role ON support_tickets(role,status)')
            for role in ('user','admin','developer'):
                prefix={'user':'USER','admin':'ADMIN','developer':'DEV'}[role]; uname=os.environ.get(prefix+'_USERNAME'); pwd=os.environ.get(prefix+'_PASSWORD'); ph=os.environ.get(prefix+'_PASSWORD_HASH')
                if uname and (pwd or ph):
                    if not c.execute('SELECT 1 FROM accounts WHERE role=?',(role,)).fetchone(): c.execute('INSERT INTO accounts(role,username,password_hash) VALUES(?,?,?)',(role,uname,ph or generate_password_hash(pwd)))
init_db()

def csrf_token():
    if 'csrf' not in session: session['csrf']=secrets.token_urlsafe(32)
    return session['csrf']
app.jinja_env.globals['csrf_token']=csrf_token
@app.before_request
def verify_csrf():
    if request.method=='POST':
        if not session.get('csrf') or not hmac.compare_digest(request.form.get('csrf_token',''),session['csrf']): abort(400,'طلب غير صالح. حدّث الصفحة وحاول مرة أخرى.')

def require_role(role):
    def deco(fn):
        @wraps(fn)
        def wrapped(*a,**kw):
            if session.get('role')!=role: return redirect(url_for('developer_login' if role=='developer' else 'admin_login' if role=='admin' else 'login'))
            return fn(*a,**kw)
        return wrapped
    return deco

def audit(action,target=''):
    role=session.get('role','system')
    with db() as c: c.execute('INSERT INTO activity(role,action,target) VALUES(?,?,?)',(role,action,str(target)[:250]))

def notify(role,title,message):
    with db() as c: c.execute('INSERT INTO notifications(role,title,message) VALUES(?,?,?)',(role,title,message[:500]))

def account(role):
    with db() as c: return c.execute('SELECT * FROM accounts WHERE role=?',(role,)).fetchone()

def check_login(role,username,password):
    a=account(role)
    return bool(a and hmac.compare_digest(username,a['username']) and check_password_hash(a['password_hash'],password))

@app.get('/')
def home(): return redirect(url_for('developer_api') if session.get('role')=='developer' else url_for('admin') if session.get('role')=='admin' else url_for('search') if session.get('role')=='user' else url_for('login'))
@app.route('/login',methods=['GET','POST'])
def login():
    if request.method=='POST':
        username=request.form.get('username','').strip()
        if check_login('user',username,request.form.get('password','')):
            session.clear(); session['role']='user'; session['username']=username; session['csrf']=secrets.token_urlsafe(32); audit('تسجيل دخول','حساب المستخدم'); return redirect(url_for('search'))
        flash('اسم المستخدم أو كلمة المرور غير صحيحة.','error')
    return render_template('login.html',title='دخول المستخدم',panel='user')
@app.route('/admin/login',methods=['GET','POST'])
def admin_login():
    if request.method=='POST':
        username=request.form.get('username','').strip()
        if check_login('admin',username,request.form.get('password','')):
            session.clear(); session['role']='admin'; session['username']=username; session['csrf']=secrets.token_urlsafe(32); audit('تسجيل دخول','حساب الأدمن'); return redirect(url_for('admin'))
        flash('بيانات دخول الأدمن غير صحيحة.','error')
    return render_template('login.html',title='دخول الأدمن',panel='admin')

@app.route('/developer/login',methods=['GET','POST'])
def developer_login():
    if request.method=='POST':
        username=request.form.get('username','').strip(); password=request.form.get('password','')
        if check_login('developer',username,password):
            session.clear(); session['role']='developer'; session['username']=username; session['csrf']=secrets.token_urlsafe(32)
            audit('دخول المطور','Developer Console'); return redirect(url_for('developer_api'))
        flash('بيانات دخول المطور غير صحيحة.','error')
    return render_template('login.html',title='دخول المطور',panel='developer')

@app.get('/developer')
@require_role('developer')
def developer_api():
    with db() as c: keys=c.execute('SELECT id,label,key_prefix,created_at,last_used_at,revoked FROM api_keys ORDER BY id DESC').fetchall()
    return render_template('developer_api.html',keys=keys,new_key=session.pop('new_api_key',None))

@app.get('/ip-scanner')
def ip_scanner():
    if session.get('role') not in ('user','admin'):
        return redirect(url_for('login'))
    audit('فتح قسم ماسح IP','IP Scanner')
    return render_template('ip_scanner.html',title='ماسح IP')

@app.get('/ip-scanner/module')
def ip_scanner_asset():
    if session.get('role') not in ('user','admin'):
        abort(403)
    return send_from_directory(os.path.join(APP_DIR,'static'),'ip_scanner_module.html')

@app.get('/dashboard')
@require_role('admin')
def dashboard():
    with db() as c:
        today_sql="SELECT COUNT(*) FROM records WHERE created_at::date=CURRENT_DATE" if os.environ.get('DATABASE_URL') else "SELECT COUNT(*) FROM records WHERE date(created_at)=date('now','localtime')"
        stats={'total':c.execute('SELECT COUNT(*) FROM records').fetchone()[0],'approved':c.execute('SELECT COUNT(*) FROM records WHERE consent=1').fetchone()[0],'favorites':c.execute('SELECT COUNT(*) FROM favorites').fetchone()[0],'today':c.execute(today_sql).fetchone()[0],'tickets':c.execute('SELECT COUNT(*) FROM support_tickets').fetchone()[0]}
        recent=c.execute('SELECT id,name,created_at FROM records ORDER BY id DESC LIMIT 6').fetchall()
        activity=c.execute('SELECT * FROM activity ORDER BY id DESC LIMIT 7').fetchall()
    return render_template('dashboard.html',stats=stats,recent=recent,activity=activity)

@app.get('/search')
@require_role('user')
def search():
    q=request.args.get('q','').strip(); results=[]
    if q:
        term='%'+q.replace('%','\\%').replace('_','\\_')+'%'
        with db() as c: results=c.execute("SELECT id,name,phone,details FROM records WHERE consent=1 AND (name LIKE ? ESCAPE '\\' OR phone LIKE ? ESCAPE '\\' OR details LIKE ? ESCAPE '\\') ORDER BY name LIMIT 100",(term,term,term)).fetchall()
        audit('بحث',q[:100])
    return render_template('search.html',query=q,results=results)
@app.post('/search/save')
@require_role('user')
def save_search():
    q=request.form.get('query','').strip(); label=request.form.get('label','').strip() or q[:60]
    if q:
        with db() as c: c.execute('INSERT INTO saved_searches(role,label,query) VALUES(?,?,?)',('user',label[:80],q[:150]))
        audit('حفظ بحث',label); flash('تم حفظ البحث.','success')
    return redirect(url_for('search',q=q))
@app.post('/favorite/<int:rid>')
@require_role('user')
def toggle_favorite(rid):
    with db() as c:
        exists=c.execute('SELECT id FROM favorites WHERE role=? AND record_id=?',('user',rid)).fetchone()
        if exists: c.execute('DELETE FROM favorites WHERE id=?',(exists['id'],)); flash('تمت إزالة السجل من المفضلة.','success')
        else:
            ok=c.execute('SELECT id FROM records WHERE id=? AND consent=1',(rid,)).fetchone()
            if ok: c.execute('INSERT INTO favorites(role,record_id) VALUES(?,?) ON CONFLICT DO NOTHING',('user',rid)); flash('تمت الإضافة للمفضلة.','success')
    return redirect(url_for('search'))
@app.get('/favorites')
@require_role('user')
def favorites():
    with db() as c: rows=c.execute('SELECT r.* FROM favorites f JOIN records r ON r.id=f.record_id WHERE f.role=? AND r.consent=1 ORDER BY f.id DESC',('user',)).fetchall()
    return render_template('favorites.html',records=rows)
@app.get('/saved-searches')
@require_role('user')
def saved_searches():
    with db() as c: rows=c.execute('SELECT * FROM saved_searches WHERE role=? ORDER BY id DESC',('user',)).fetchall()
    return render_template('saved_searches.html',rows=rows)
@app.post('/saved-searches/delete/<int:sid>')
@require_role('user')
def delete_saved_search(sid):
    with db() as c: c.execute('DELETE FROM saved_searches WHERE id=? AND role=?',(sid,'user'))
    flash('تم حذف البحث المحفوظ.','success'); return redirect(url_for('saved_searches'))

@app.get('/admin')
@require_role('admin')
def admin():
    q=request.args.get('q','').strip(); sql='SELECT * FROM records'; args=[]
    if q: sql+=' WHERE name LIKE ? OR phone LIKE ? OR details LIKE ?'; args=['%'+q+'%']*3
    sql+=' ORDER BY id DESC LIMIT 300'
    with db() as c: records=c.execute(sql,args).fetchall()
    return render_template('admin.html',records=records,query=q)
@app.post('/admin/add')
@require_role('admin')
def add_record():
    name=request.form.get('name','').strip(); phone=''.join(x for x in request.form.get('phone','') if x.isdigit()); details=request.form.get('details','').strip(); consent=request.form.get('consent')=='yes'
    if not name or not phone or not consent: flash('أدخل الاسم والرقم وأكد وجود موافقة على استخدام البيانات.','error'); return redirect(url_for('admin'))
    try:
        with db() as c: c.execute('INSERT INTO records(name,phone,details,consent) VALUES(?,?,?,1)',(name,phone,details))
        audit('إضافة سجل',name); notify('user','سجل جديد متاح','تمت إضافة سجل جديد مصرح بمشاركته.'); notify('admin','تمت إضافة سجل','تم حفظ سجل جديد في قاعدة البيانات.'); flash('تمت إضافة السجل.','success')
    except (sqlite3.IntegrityError, psycopg2.IntegrityError if psycopg2 else sqlite3.IntegrityError): flash('رقم الهاتف موجود بالفعل.','error')
    return redirect(url_for('admin'))
@app.route('/admin/edit/<int:rid>',methods=['GET','POST'])
@require_role('admin')
def edit_record(rid):
    with db() as c: rec=c.execute('SELECT * FROM records WHERE id=?',(rid,)).fetchone()
    if not rec: abort(404)
    if request.method=='POST':
        name=request.form.get('name','').strip(); phone=''.join(x for x in request.form.get('phone','') if x.isdigit()); details=request.form.get('details','').strip(); consent=1 if request.form.get('consent')=='yes' else 0
        if not name or not phone: flash('الاسم والرقم مطلوبان.','error'); return redirect(url_for('edit_record',rid=rid))
        try:
            with db() as c: c.execute('UPDATE records SET name=?,phone=?,details=?,consent=?,updated_at=CURRENT_TIMESTAMP WHERE id=?',(name,phone,details,consent,rid))
            audit('تعديل سجل',f'#{rid} {name}'); notify('user','تم تحديث البيانات','تم تحديث أحد السجلات.'); notify('admin','تم تعديل سجل','تم حفظ تعديلات سجل في قاعدة البيانات.'); flash('تم تحديث السجل.','success'); return redirect(url_for('admin'))
        except (sqlite3.IntegrityError, psycopg2.IntegrityError if psycopg2 else sqlite3.IntegrityError): flash('رقم الهاتف مستخدم في سجل آخر.','error')
    return render_template('edit_record.html',record=rec)
@app.post('/admin/delete/<int:rid>')
@require_role('admin')
def delete_record(rid):
    with db() as c: c.execute('DELETE FROM records WHERE id=?',(rid,))
    audit('حذف سجل',f'#{rid}'); notify('user','تحديث قاعدة البيانات','تم حذف سجل من قاعدة البيانات.'); notify('admin','تم حذف سجل','تم حذف سجل من قاعدة البيانات.'); flash('تم حذف السجل.','success'); return redirect(url_for('admin'))

ALIASES={'name':{'name','fullname','الاسم','اسم','الاسمكامل','اسمكامل'},'phone':{'phone','mobile','number','telephone','phonenumber','الهاتف','رقمالهاتف','الموبايل','رقمالموبايل'},'details':{'details','notes','description','info','التفاصيل','ملاحظات','بيانات','الوصف'}}
def norm_header(v): return ''.join(c for c in str(v or '').strip().lower() if c.isalnum() or '\u0600'<=c<='\u06ff')
def detect_columns(headers):
    out={}
    for i,h in enumerate(headers):
        for k,aliases in ALIASES.items():
            if norm_header(h) in {norm_header(x) for x in aliases} and k not in out: out[k]=i
    return out
def read_spreadsheet(fs):
    raw=fs.read(); fn=(fs.filename or '').lower()
    if not raw: raise ValueError('الملف فارغ.')
    if fn.endswith('.csv'):
        data=None
        for enc in ('utf-8-sig','cp1256','utf-8'):
            try: data=raw.decode(enc); break
            except UnicodeDecodeError: pass
        if data is None: raise ValueError('تعذر قراءة ترميز CSV.')
        rows=list(csv.reader(data.splitlines()))
    elif fn.endswith('.xlsx'):
        wb=load_workbook(BytesIO(raw),read_only=True,data_only=True); rows=[list(x) for x in wb.active.iter_rows(values_only=True)]; wb.close()
    else: raise ValueError('الصيغ المدعومة CSV وXLSX فقط.')
    rows=[[str(x).strip() if x is not None else '' for x in r] for r in rows]; rows=[r for r in rows if any(r)]
    if len(rows)<2: raise ValueError('يجب وجود عناوين وصف بيانات على الأقل.')
    width=len(rows[0]); return rows[0],[(r+['']*width)[:width] for r in rows[1:]]
@app.post('/admin/import/preview')
@require_role('admin')
def import_preview():
    fs=request.files.get('data_file')
    if not fs or not fs.filename: flash('اختار ملف CSV أو XLSX.','error'); return redirect(url_for('admin'))
    try:
        headers,rows=read_spreadsheet(fs); token=uuid.uuid4().hex
        with db() as c: c.execute('INSERT INTO import_staging(token,payload) VALUES(?,?)',(token,json.dumps({'headers':headers,'rows':rows},ensure_ascii=False)))
        session['import_token']=token; return render_template('import_preview.html',headers=headers,preview=rows[:8],detected=detect_columns(headers),total=len(rows),token=token)
    except Exception as e: flash(str(e) if isinstance(e,ValueError) else 'تعذر قراءة الملف.','error'); return redirect(url_for('admin'))
@app.post('/admin/import/commit')
@require_role('admin')
def import_commit():
    token=request.form.get('token','')
    if not token or token!=session.get('import_token') or not token.isalnum(): abort(400,'انتهت صلاحية المعاينة. ارفع الملف مرة أخرى.')
    if request.form.get('consent')!='yes': flash('أكد تصريحك باستخدام البيانات.','error'); return redirect(url_for('admin'))
    try:
        with db() as c: staged=c.execute('SELECT payload FROM import_staging WHERE token=?',(token,)).fetchone()
        if not staged: raise ValueError('انتهت صلاحية المعاينة.')
        payload=json.loads(staged['payload'])
        headers,rows=payload['headers'],payload['rows']; ni=int(request.form.get('name_col','-1')); pi=int(request.form.get('phone_col','-1')); d=request.form.get('details_col',''); di=int(d) if d else -1
        if not(0<=ni<len(headers) and 0<=pi<len(headers)) or ni==pi: raise ValueError()
        added=dupes=invalid=0
        with db() as c:
            for row in rows:
                name=row[ni].strip(); phone=''.join(x for x in row[pi] if x.isdigit())
                if not name or not phone: invalid+=1; continue
                details=row[di].strip() if 0<=di<len(headers) else ' | '.join(f'{headers[i]}: {v}' for i,v in enumerate(row) if i not in (ni,pi) and v.strip())
                cur=c.execute('INSERT INTO records(name,phone,details,consent) VALUES(?,?,?,1) ON CONFLICT(phone) DO NOTHING',(name,phone,details))
                if cur.rowcount == 1: added+=1
                else: dupes+=1
        audit('استيراد ملف',f'أضيف {added}، مكرر {dupes}'); notify('user','تم تحديث قاعدة البيانات',f'تم استيراد {added} سجل جديد.'); notify('admin','اكتمل استيراد الملف',f'تم استيراد {added} سجل جديد.'); flash(f'تم الاستيراد: أُضيف {added}، مكرر {dupes}، غير مكتمل {invalid}.','success')
    except Exception: flash('تعذر الاستيراد. راجع الأعمدة وحاول مرة أخرى.','error')
    finally:
        with db() as c: c.execute('DELETE FROM import_staging WHERE token=?',(token,))
        session.pop('import_token',None)
    return redirect(url_for('admin'))

@app.get('/support')
@require_role('user')
def support_home():
    with db() as c: tickets=c.execute("SELECT * FROM support_tickets WHERE role='user' AND owner_username=? ORDER BY id DESC LIMIT 100",(session.get('username',''),)).fetchall()
    return render_template('support.html',tickets=tickets,admin=False)

@app.post('/support/create')
@require_role('user')
def support_create():
    subject=request.form.get('subject','').strip(); message=request.form.get('message','').strip(); category=request.form.get('category','عام')
    if not subject or not message or len(subject)>120 or len(message)>4000:
        flash('اكتب عنوانًا ورسالة واضحة (حتى 4000 حرف).','error'); return redirect(url_for('support_home'))
    ticket_no='AG-'+secrets.token_hex(4).upper()
    with db() as c:
        cur=c.execute("INSERT INTO support_tickets(ticket_no,role,owner_username,subject,category,priority,status) VALUES(?,?,?,?,?,?,'جديدة') RETURNING id" if os.environ.get('DATABASE_URL') else "INSERT INTO support_tickets(ticket_no,role,owner_username,subject,category,priority,status) VALUES(?,?,?,?,?,?,'جديدة')",(ticket_no,'user',session.get('username','user'),subject,category,'عادي'))
        tid=cur.fetchone()['id'] if os.environ.get('DATABASE_URL') else cur.lastrowid
        c.execute('INSERT INTO support_messages(ticket_id,sender_role,message) VALUES(?,?,?)',(tid,'user',message))
    notify('admin','تذكرة دعم جديدة',f'{ticket_no}: {subject}'); audit('فتح تذكرة دعم',ticket_no); flash(f'تم فتح التذكرة {ticket_no}.','success')
    return redirect(url_for('support_ticket',ticket_id=tid))

@app.get('/support/ticket/<int:ticket_id>')
def support_ticket(ticket_id):
    role=session.get('role')
    if role not in ('user','admin'): return redirect(url_for('login'))
    with db() as c:
        ticket=c.execute('SELECT * FROM support_tickets WHERE id=?',(ticket_id,)).fetchone()
        if not ticket or (role=='user' and (ticket['role']!='user' or ticket['owner_username']!=session.get('username'))): abort(404)
        messages=c.execute('SELECT * FROM support_messages WHERE ticket_id=? ORDER BY id',(ticket_id,)).fetchall()
    return render_template('support_ticket.html',ticket=ticket,messages=messages,admin=role=='admin')

@app.post('/support/ticket/<int:ticket_id>/reply')
def support_reply(ticket_id):
    role=session.get('role')
    if role not in ('user','admin'): return redirect(url_for('login'))
    message=request.form.get('message','').strip()
    if not message or len(message)>4000: flash('الرسالة مطلوبة وبحد أقصى 4000 حرف.','error'); return redirect(url_for('support_ticket',ticket_id=ticket_id))
    fs=request.files.get('attachment'); attachment_name=None; attachment_data=None
    if fs and fs.filename:
        if len(fs.filename)>120 or len(fs.read())>2*1024*1024: flash('المرفق يجب ألا يتجاوز 2 ميجابايت.','error'); return redirect(url_for('support_ticket',ticket_id=ticket_id))
        fs.stream.seek(0); attachment_name=os.path.basename(fs.filename); attachment_data=fs.read()
    with db() as c:
        ticket=c.execute('SELECT * FROM support_tickets WHERE id=?',(ticket_id,)).fetchone()
        if not ticket or (role=='user' and (ticket['role']!='user' or ticket['owner_username']!=session.get('username'))): abort(404)
        c.execute('INSERT INTO support_messages(ticket_id,sender_role,message,attachment_name,attachment_data) VALUES(?,?,?,?,?)',(ticket_id,role,message,attachment_name,attachment_data))
        status='بانتظار رد المستخدم' if role=='admin' else 'قيد المراجعة'
        c.execute('UPDATE support_tickets SET status=?,updated_at=CURRENT_TIMESTAMP WHERE id=?',(status,ticket_id))
    notify('admin' if role=='user' else 'user','رد جديد على تذكرة الدعم',ticket['ticket_no']); audit('رد على تذكرة دعم',ticket['ticket_no'])
    return redirect(url_for('support_ticket',ticket_id=ticket_id))

@app.get('/support/attachment/<int:message_id>')
def support_attachment(message_id):
    role=session.get('role')
    if role not in ('user','admin'): return redirect(url_for('login'))
    with db() as c:
        row=c.execute('SELECT m.*,t.role AS ticket_role,t.owner_username FROM support_messages m JOIN support_tickets t ON t.id=m.ticket_id WHERE m.id=?',(message_id,)).fetchone()
    if not row or (role=='user' and (row['ticket_role']!='user' or row['owner_username']!=session.get('username'))) or not row['attachment_data']: abort(404)
    return send_file(BytesIO(bytes(row['attachment_data'])),as_attachment=True,download_name=row['attachment_name'] or 'attachment.bin')

@app.get('/admin/support')
@require_role('admin')
def admin_support():
    with db() as c: tickets=c.execute("SELECT * FROM support_tickets ORDER BY CASE status WHEN 'جديدة' THEN 0 ELSE 1 END,id DESC LIMIT 300").fetchall()
    return render_template('support.html',tickets=tickets,admin=True)

@app.post('/admin/support/ticket/<int:ticket_id>/status')
@require_role('admin')
def support_status(ticket_id):
    status=request.form.get('status','')
    if status not in ('جديدة','قيد المراجعة','بانتظار رد المستخدم','تم الحل','مغلقة'): abort(400)
    with db() as c: c.execute('UPDATE support_tickets SET status=?,updated_at=CURRENT_TIMESTAMP WHERE id=?',(status,ticket_id))
    audit('تغيير حالة تذكرة',f'#{ticket_id} {status}'); flash('تم تحديث حالة التذكرة.','success'); return redirect(url_for('support_ticket',ticket_id=ticket_id))

@app.post('/support/ticket/<int:ticket_id>/rate')
@require_role('user')
def support_rate(ticket_id):
    try: rating=int(request.form.get('rating','0'))
    except ValueError: rating=0
    if rating not in range(1,6): abort(400)
    with db() as c: c.execute("UPDATE support_tickets SET rating=? WHERE id=? AND role='user' AND owner_username=? AND status IN ('تم الحل','مغلقة')",(rating,ticket_id,session.get('username','')))
    flash('شكرًا لتقييم الدعم.','success'); return redirect(url_for('support_ticket',ticket_id=ticket_id))

@app.post('/developer/api-keys/create')
@require_role('developer')
def api_key_create():
    label=request.form.get('label','').strip()[:80]
    if not label: flash('اكتب اسمًا للمفتاح.','error'); return redirect(url_for('developer_api'))
    raw='ag_live_'+secrets.token_urlsafe(32); digest=hashlib.sha256(raw.encode()).hexdigest()
    with db() as c: c.execute('INSERT INTO api_keys(label,key_hash,key_prefix) VALUES(?,?,?)',(label,digest,raw[:15]))
    session['new_api_key']=raw; audit('إنشاء مفتاح API',label); return redirect(url_for('developer_api'))

@app.post('/developer/api-keys/<int:key_id>/revoke')
@require_role('developer')
def api_key_revoke(key_id):
    with db() as c: c.execute('UPDATE api_keys SET revoked=1 WHERE id=?',(key_id,))
    audit('إلغاء مفتاح API',f'#{key_id}'); return redirect(url_for('developer_api'))

def api_auth_key():
    auth=request.headers.get('Authorization','')
    raw=auth[7:] if auth.lower().startswith('bearer ') else ''
    if not raw: return None
    digest=hashlib.sha256(raw.encode()).hexdigest()
    with db() as c:
        key=c.execute('SELECT id FROM api_keys WHERE key_hash=? AND revoked=0',(digest,)).fetchone()
        if key: c.execute('UPDATE api_keys SET last_used_at=CURRENT_TIMESTAMP WHERE id=?',(key['id'],))
    return key

@app.get('/api/v1/health')
def api_health(): return {'system':'ALGENERAL','version':'4.2','status':'ok'}

@app.get('/api/v1/search')
def api_search():
    key=api_auth_key()
    if not key: return {'error':'unauthorized','message':'Provide a valid Bearer API key.'},401
    q=request.args.get('q','').strip()
    if len(q)<2: return {'error':'invalid_query','message':'Search query must contain at least 2 characters.'},400
    q=q[:100]; term='%'+q.replace('\\','\\\\').replace('%','\\%').replace('_','\\_')+'%'
    try: limit=max(1,min(int(request.args.get('limit','20')),50))
    except ValueError: limit=20
    with db() as c:
        rows=c.execute("SELECT id,name,phone,details,created_at FROM records WHERE consent=1 AND (name LIKE ? ESCAPE '\\' OR phone LIKE ? ESCAPE '\\' OR details LIKE ? ESCAPE '\\') ORDER BY name LIMIT ?",(term,term,term,limit)).fetchall()
    return {'system':'ALGENERAL','query':q,'count':len(rows),'results':[dict(r) for r in rows]}

# Compatibility route: the records endpoint now requires a search term and never dumps the full database.
@app.get('/api/v1/records')
def api_records(): return api_search()

@app.get('/admin/backup.json')
@require_role('admin')
def backup_json():
    payload={}
    for table in ('records','accounts','activity','notifications','favorites','saved_searches','support_tickets','support_messages','api_keys'):
        with db() as c: payload[table]=[dict(row) for row in c.execute(f'SELECT * FROM {table}').fetchall()]
    # Do not include password hashes, API hashes, or attachment bytes in portable backup.
    for row in payload.get('accounts',[]): row.pop('password_hash',None)
    for row in payload.get('api_keys',[]): row.pop('key_hash',None)
    for row in payload.get('support_messages',[]): row.pop('attachment_data',None)
    audit('تنزيل نسخة احتياطية','JSON')
    return send_file(BytesIO(json.dumps(payload,ensure_ascii=False,default=str).encode('utf-8')),as_attachment=True,download_name='ALGENERAL_backup.json',mimetype='application/json')

@app.get('/exports.xlsx')
@require_role('admin')
def export_xlsx():
    with db() as c: rows=c.execute('SELECT id,name,phone,details,consent,created_at FROM records WHERE consent=1 ORDER BY id').fetchall()
    wb=Workbook(); ws=wb.active; ws.title='ALGENERAL'; ws.append(['المعرف','الاسم','رقم الهاتف','التفاصيل','موافقة','تاريخ الإضافة'])
    for cell in ws[1]: cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='172554'); cell.alignment=Alignment(horizontal='right')
    for r in rows: ws.append([r['id'],r['name'],r['phone'],r['details'],'نعم',str(r['created_at'])])
    for col,width in {'A':12,'B':28,'C':20,'D':55,'E':14,'F':24}.items(): ws.column_dimensions[col].width=width
    out=BytesIO(); wb.save(out); out.seek(0); audit('تصدير Excel',f'{len(rows)} سجل')
    return send_file(out,as_attachment=True,download_name='ALGENERAL_report.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
@app.get('/exports.pdf')
@require_role('admin')
def export_pdf():
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        import arabic_reshaper
        from bidi.algorithm import get_display
    except ImportError:
        flash('مكتبات PDF غير مثبتة. ثبّت requirements.txt ثم أعد التشغيل.','error'); return redirect(url_for('admin'))
    with db() as c: rows=c.execute('SELECT id,name,phone,details,created_at FROM records WHERE consent=1 ORDER BY id').fetchall()
    font_path=os.path.join(APP_DIR,'static','fonts','NotoSansArabic-Regular.ttf')
    pdfmetrics.registerFont(TTFont('NotoArabic',font_path))
    def rtl(value): return get_display(arabic_reshaper.reshape(str(value or '')))
    out=BytesIO(); p=canvas.Canvas(out,pagesize=A4); w,h=A4; y=h-45
    p.setTitle('ALGENERAL Report'); p.setFont('NotoArabic',16); p.drawRightString(w-40,y,rtl('تقرير ALGENERAL للسجلات المصرح بها')); y-=30
    p.setFont('NotoArabic',9); p.drawRightString(w-40,y,rtl(f'عدد السجلات: {len(rows)}')); y-=24
    for r in rows:
        lines=[f"#{r['id']}  |  {r['name']}  |  {r['phone']}"]
        if r['details']: lines.extend([r['details'][i:i+75] for i in range(0,len(r['details']),75)])
        for line in lines:
            if y<48: p.showPage(); y=h-45; p.setFont('NotoArabic',9)
            p.drawRightString(w-40,y,rtl(line)); y-=16
        y-=5
    p.save(); out.seek(0); audit('تصدير PDF',f'{len(rows)} سجل')
    return send_file(out,as_attachment=True,download_name='ALGENERAL_report.pdf',mimetype='application/pdf')

@app.get('/activity')
@require_role('admin')
def activity():
    with db() as c: rows=c.execute('SELECT * FROM activity ORDER BY id DESC LIMIT 300').fetchall()
    return render_template('activity.html',rows=rows)
@app.get('/notifications')
def notifications():
    role=session.get('role')
    if role not in ('user','admin','developer'): return redirect(url_for('login'))
    with db() as c: rows=c.execute("SELECT * FROM notifications WHERE role IN (?, 'all') ORDER BY id DESC LIMIT 100",(role,)).fetchall(); c.execute("UPDATE notifications SET read_at=CURRENT_TIMESTAMP WHERE role IN (?, 'all') AND read_at IS NULL",(role,))
    return render_template('notifications.html',rows=rows)
@app.get('/settings')
@require_role('user')
def settings(): return render_template('settings.html',role='user')
@app.get('/admin/settings')
@require_role('admin')
def admin_settings(): return render_template('settings.html',role='admin')
@app.post('/settings/password')
def change_password():
    role=session.get('role')
    if role not in ('user','admin','developer'): return redirect(url_for('login'))
    old=request.form.get('old_password',''); new=request.form.get('new_password',''); confirm=request.form.get('confirm_password','')
    a=account(role)
    if not a or not check_password_hash(a['password_hash'],old): flash('كلمة المرور الحالية غير صحيحة.','error')
    elif len(new)<10: flash('كلمة المرور الجديدة يجب ألا تقل عن 10 أحرف.','error')
    elif new!=confirm: flash('تأكيد كلمة المرور غير مطابق.','error')
    else:
        with db() as c: c.execute('UPDATE accounts SET password_hash=?,updated_at=CURRENT_TIMESTAMP WHERE role=?',(generate_password_hash(new),role))
        audit('تغيير كلمة المرور','الحساب الحالي'); notify(role,'تم تغيير كلمة المرور','تم تحديث كلمة مرور حسابك.'); flash('تم تغيير كلمة المرور بنجاح.','success')
    return redirect(url_for('developer_api') if role=='developer' else url_for('admin_settings' if role=='admin' else 'settings'))
@app.post('/logout')
def logout():
    old_role=session.get('role'); audit('تسجيل خروج',''); session.clear(); return redirect(url_for('developer_login' if old_role=='developer' else 'admin_login' if old_role=='admin' else 'login'))
@app.errorhandler(400)
def bad_request(e): return render_template('error.html',message=getattr(e,'description','طلب غير صالح.')),400
@app.errorhandler(404)
def not_found(e): return render_template('error.html',message='العنصر المطلوب غير موجود.'),404
if __name__=='__main__': app.run(host='0.0.0.0',port=int(os.environ.get('PORT','5000')),debug=False)
