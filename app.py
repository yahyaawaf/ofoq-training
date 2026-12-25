import os, io, json, secrets, hashlib, time, re, csv
from datetime import datetime, timezone, timedelta
from decimal import Decimal, InvalidOperation
from functools import wraps
from pathlib import Path
from urllib.parse import urlparse
from zoneinfo import ZoneInfo
from flask import Flask, render_template, request, redirect, url_for, flash, session, abort, send_file, jsonify, g
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import UniqueConstraint, func, update
from sqlalchemy.exc import IntegrityError
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from arabic_reshaper import reshape
from bidi.algorithm import get_display

db = SQLAlchemy()
def now(): return datetime.now(timezone.utc).replace(tzinfo=None)
def timestamp(dt): return dt.replace(tzinfo=timezone.utc).astimezone(ZoneInfo("Asia/Riyadh")).strftime("%Y-%m-%d %H:%M") if dt else "—"
def norm(v): return re.sub(r'[^\w]','',str(v or '').strip().lower().translate(str.maketrans('٠١٢٣٤٥٦٧٨٩','0123456789'))).replace('_','')
def money(v):
    try:
        val=Decimal(str(v).translate(str.maketrans('٠١٢٣٤٥٦٧٨٩','0123456789')).replace('٬','').replace(',','').replace('٫','.').strip())
        if not val.is_finite(): return None
        return int((val*100).quantize(Decimal('1')))
    except (InvalidOperation, ValueError, OverflowError): return None

class User(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    name=db.Column(db.String(160),nullable=False)
    email=db.Column(db.String(180),unique=True,nullable=False)
    phone=db.Column(db.String(30),default='')
    password=db.Column(db.String(255),nullable=False)
    role=db.Column(db.String(20),default='trainee',nullable=False)
    created=db.Column(db.DateTime,default=now)

class Course(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    title=db.Column(db.String(200),nullable=False)
    summary=db.Column(db.Text,default='')
    category=db.Column(db.String(100),default='تطوير مهني')
    price=db.Column(db.Integer,nullable=False)
    hours=db.Column(db.Integer,default=4)
    start=db.Column(db.String(40),default='')
    instructor=db.Column(db.String(120),default='سمية مقلد')
    color=db.Column(db.String(20),default='emerald')
    published=db.Column(db.Boolean,default=True)
    channel=db.Column(db.String(500),default='')
    contact=db.Column(db.String(500),default='')
    created=db.Column(db.DateTime,default=now)

class Upload(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    original_name=db.Column(db.String(200),nullable=False)
    mime=db.Column(db.String(100),nullable=False)
    content=db.Column(db.LargeBinary,nullable=False)
    owner_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    created=db.Column(db.DateTime,default=now)

class Order(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    code=db.Column(db.String(40),unique=True,nullable=False)
    user_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    qty=db.Column(db.Integer,default=1)
    total=db.Column(db.Integer,nullable=False)
    ref=db.Column(db.String(100),default='')
    receipt_id=db.Column(db.Integer,db.ForeignKey('upload.id'),nullable=False)
    status=db.Column(db.String(20),default='pending',nullable=False)
    payment_key=db.Column(db.String(64),unique=True)
    note=db.Column(db.Text,default='')
    created=db.Column(db.DateTime,default=now)
    approved_at=db.Column(db.DateTime)
    user=db.relationship(User)
    course=db.relationship(Course)

class BankRow(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    fingerprint=db.Column(db.String(64),unique=True,nullable=False)
    ref=db.Column(db.String(150),nullable=False)
    amount=db.Column(db.Integer,nullable=False)
    date=db.Column(db.String(100),default='')
    memo=db.Column(db.String(250),default='')
    order_id=db.Column(db.Integer,db.ForeignKey('order.id'),unique=True)
    created=db.Column(db.DateTime,default=now)

class Enrollment(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    user_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    order_id=db.Column(db.Integer,db.ForeignKey('order.id'),nullable=False)
    created=db.Column(db.DateTime,default=now)
    user=db.relationship(User)
    course=db.relationship(Course)
    __table_args__=(UniqueConstraint('user_id','course_id'),)

class Lesson(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    title=db.Column(db.String(180),nullable=False)
    date=db.Column(db.String(80),default='')
    live_url=db.Column(db.String(500),default='')
    recording_url=db.Column(db.String(500),default='')
    recording_id=db.Column(db.Integer,db.ForeignKey('upload.id'))
    created=db.Column(db.DateTime,default=now)
    course=db.relationship(Course)

class AttendanceWindow(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    lesson_id=db.Column(db.Integer,db.ForeignKey('lesson.id'),nullable=False)
    kind=db.Column(db.String(20),nullable=False)
    code=db.Column(db.String(12),nullable=False)
    opened=db.Column(db.DateTime,default=now)
    closes=db.Column(db.DateTime,nullable=False)
    lesson=db.relationship(Lesson)

class Attendance(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    window_id=db.Column(db.Integer,db.ForeignKey('attendance_window.id'),nullable=False)
    user_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    created=db.Column(db.DateTime,default=now)
    user=db.relationship(User)
    window=db.relationship(AttendanceWindow)
    __table_args__=(UniqueConstraint('window_id','user_id'),)

class Resource(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    title=db.Column(db.String(180),nullable=False)
    kind=db.Column(db.String(20),default='pdf')
    file_id=db.Column(db.Integer,db.ForeignKey('upload.id'))
    details=db.Column(db.Text,default='')
    created=db.Column(db.DateTime,default=now)

class Submission(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    resource_id=db.Column(db.Integer,db.ForeignKey('resource.id'),nullable=False)
    user_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    file_id=db.Column(db.Integer,db.ForeignKey('upload.id'))
    text=db.Column(db.Text,default='')
    grade=db.Column(db.String(40),default='')
    feedback=db.Column(db.Text,default='')
    created=db.Column(db.DateTime,default=now)
    resource=db.relationship(Resource)
    user=db.relationship(User)
    __table_args__=(UniqueConstraint('resource_id','user_id'),)

class Assessment(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    kind=db.Column(db.String(20),nullable=False)
    title=db.Column(db.String(180),nullable=False)
    questions=db.Column(db.Text,nullable=False)
    published=db.Column(db.Boolean,default=True)
    course=db.relationship(Course)
    @property
    def items(self): return json.loads(self.questions)

class Response(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    assessment_id=db.Column(db.Integer,db.ForeignKey('assessment.id'),nullable=False)
    user_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    answers=db.Column(db.Text,nullable=False)
    score=db.Column(db.Integer,default=0)
    maximum=db.Column(db.Integer,default=0)
    created=db.Column(db.DateTime,default=now)
    assessment=db.relationship(Assessment)
    user=db.relationship(User)
    @property
    def pairs(self): return list(zip(self.assessment.items,json.loads(self.answers)))
    __table_args__=(UniqueConstraint('assessment_id','user_id'),)

class Credential(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    code=db.Column(db.String(32),unique=True,nullable=False)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    user_id=db.Column(db.Integer,db.ForeignKey('user.id'),nullable=False)
    file_id=db.Column(db.Integer,db.ForeignKey('upload.id'),nullable=False)
    kind=db.Column(db.String(20),nullable=False)
    issue_count=db.Column(db.Integer,default=0,nullable=False)
    created=db.Column(db.DateTime,default=now)
    user=db.relationship(User)
    course=db.relationship(Course)
    __table_args__=(UniqueConstraint('user_id','course_id','kind'),)

class Notice(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    course_id=db.Column(db.Integer,db.ForeignKey('course.id'),nullable=False)
    title=db.Column(db.String(180),nullable=False)
    body=db.Column(db.Text,nullable=False)
    created=db.Column(db.DateTime,default=now)

class Audit(db.Model):
    id=db.Column(db.Integer,primary_key=True)
    actor_id=db.Column(db.Integer,db.ForeignKey('user.id'))
    action=db.Column(db.String(100),nullable=False)
    detail=db.Column(db.String(300),default='')
    created=db.Column(db.DateTime,default=now)
    actor=db.relationship(User)

class Setting(db.Model):
    key=db.Column(db.String(80),primary_key=True)
    value=db.Column(db.Text,default='')

def setting(key, default=''):
    v=db.session.get(Setting,key)
    return v.value if v else default
def audit(action,detail=''):
    db.session.add(Audit(actor_id=g.user.id if getattr(g,'user',None) else None,action=action,detail=str(detail)[:300]))
def enroll_exists(course_id,user_id=None):
    return Enrollment.query.filter_by(user_id=user_id or g.user.id,course_id=course_id).first()
def role(required=None):
    def wrap(fn):
        @wraps(fn)
        def run(*a,**kw):
            if not g.user: return redirect(url_for('login'))
            if required and g.user.role!=required: abort(403)
            return fn(*a,**kw)
        return run
    return wrap
def course_access(course_id):
    if not g.user or (g.user.role!='admin' and not enroll_exists(course_id)): abort(403)
def clean_url(v):
    v=(v or '').strip()
    if not v: return ''
    u=urlparse(v)
    if u.scheme!='https' or not u.netloc or u.username or u.password: raise ValueError('استخدم رابط HTTPS صالحًا.')
    return v[:500]
def save_upload(file, types=('pdf','image'), max_mb=20):
    if not file or not file.filename: raise ValueError('يرجى إرفاق الملف.')
    raw=file.stream.read(max_mb*1024*1024+1)
    if len(raw)>max_mb*1024*1024 or not raw: raise ValueError(f'الحد المسموح {max_mb} ميجابايت.')
    kind=None; mime=''
    if raw.startswith(b'%PDF-'): kind='pdf'; mime='application/pdf'
    elif raw.startswith(b'\x89PNG\r\n\x1a\n'): kind='image'; mime='image/png'
    elif raw.startswith(b'\xff\xd8\xff'): kind='image'; mime='image/jpeg'
    elif raw[:4]==b'RIFF' and raw[8:12]==b'WEBP': kind='image'; mime='image/webp'
    elif len(raw)>12 and raw[4:8]==b'ftyp': kind='video'; mime='video/mp4'
    if kind not in types: raise ValueError('نوع الملف غير مدعوم. استخدم PDF أو PNG أو JPG أو WebP أو MP4 بحسب الحقل.')
    if kind=='pdf':
        try:
            reader=PdfReader(io.BytesIO(raw))
            if reader.is_encrypted or not reader.pages: raise ValueError()
        except Exception: raise ValueError('ملف PDF غير قابل للقراءة أو مشفر.')
    obj=Upload(original_name=file.filename.replace('/','_').replace('\\','_')[:200],mime=mime,content=raw,owner_id=g.user.id)
    db.session.add(obj); db.session.flush(); return obj.id

def approve(order, bank=None):
    order=db.session.get(Order,order.id,with_for_update=True)
    if order.status=='approved': return
    if bank:
        bank=db.session.get(BankRow,bank.id,with_for_update=True)
        if bank.order_id and bank.order_id!=order.id: raise ValueError('تم استخدام هذه الحركة البنكية من قبل.')
        if bank.amount!=order.total or norm(bank.ref)!=norm(order.ref): raise ValueError('المرجع أو المبلغ غير متطابق.')
        bank.order_id=order.id
    payment_key=hashlib.sha256(f'{norm(order.ref)}|{order.total}'.encode()).hexdigest()
    if Order.query.filter(Order.payment_key==payment_key,Order.id!=order.id).first(): raise ValueError('هذا المرجع والمبلغ معتمدان بالفعل لطلب آخر.')
    order.payment_key=payment_key
    order.status='approved'; order.approved_at=now()
    if not enroll_exists(order.course_id,order.user_id):
        db.session.add(Enrollment(user_id=order.user_id,course_id=order.course_id,order_id=order.id))
    audit('اعتماد السداد',order.code)

def create_app(config=None):
    app=Flask(__name__)
    database=os.getenv('DATABASE_URL','sqlite:///academy.sqlite3')
    if database.startswith('postgres://'): database=database.replace('postgres://','postgresql+psycopg://',1)
    elif database.startswith('postgresql://'): database=database.replace('postgresql://','postgresql+psycopg://',1)
    production=bool(os.getenv('RENDER') or os.getenv('APP_ENV')=='production')
    key=os.getenv('SECRET_KEY')
    if production and not key: raise RuntimeError('SECRET_KEY is required in production')
    app.config.update(SECRET_KEY=key or secrets.token_hex(32),SQLALCHEMY_DATABASE_URI=database,
        SQLALCHEMY_TRACK_MODIFICATIONS=False,MAX_CONTENT_LENGTH=120*1024*1024,
        SESSION_COOKIE_HTTPONLY=True,SESSION_COOKIE_SAMESITE='Lax',SESSION_COOKIE_SECURE=production,
        PERMANENT_SESSION_LIFETIME=timedelta(hours=12))
    if config: app.config.update(config)
    db.init_app(app)
    @app.before_request
    def before():
        g.user=db.session.get(User,session.get('uid')) if session.get('uid') else None
        if request.method=='POST':
            token=request.form.get('_csrf') or request.headers.get('X-CSRF-Token')
            if not token or not secrets.compare_digest(str(token),str(session.get('csrf',''))): abort(400)
    @app.context_processor
    def common():
        if 'csrf' not in session: session['csrf']=secrets.token_urlsafe(24)
        return dict(csrf=session['csrf'],user=g.user,brand=setting('brand','أُفُق'),now=now(),timestamp=timestamp,
          status_labels={'pending':'بانتظار المراجعة','approved':'معتمد','rejected':'مرفوض'},
          assessment_labels={'pre':'اختبار قبلي','post':'اختبار بعدي','evaluation':'تقييم الدورة'},
          attendance_labels={'start':'تحضير البداية','surprise':'تحضير فجائي','end':'تحضير النهاية'},
          credential_labels={'certificate':'الشهادة','record':'السجل المهني التقييمي'})
    @app.template_filter('sar')
    def sar(cents): return f'{(cents or 0)/100:,.2f}'.removesuffix('.00')+' ر.س'
    @app.after_request
    def headers(r):
        r.headers['X-Content-Type-Options']='nosniff';r.headers['X-Frame-Options']='SAMEORIGIN';r.headers['Referrer-Policy']='strict-origin-when-cross-origin'
        if getattr(g,'user',None): r.headers['Cache-Control']='private, no-store'
        return r
    @app.errorhandler(403)
    @app.errorhandler(404)
    @app.errorhandler(400)
    @app.errorhandler(413)
    def err(e): return render_template('error.html',error=e.code),e.code
    @app.errorhandler(IntegrityError)
    def integrity_error(e):
        db.session.rollback()
        flash('حدث تعارض أو تكرار في البيانات. تحقق من السجلات وحاول مجددًا.','error')
        return render_template('error.html',error=409),409
    @app.get('/health')
    def health(): return jsonify(status='ok')
    @app.get('/')
    def home():
        courses=Course.query.filter_by(published=True).order_by(Course.created.desc()).all()
        return render_template('home.html',courses=courses)
    @app.route('/register',methods=['GET','POST'])
    def register():
        if request.method=='POST':
            name=request.form.get('name','').strip();email=request.form.get('email','').strip().lower();pw=request.form.get('password','')
            if not name or '@' not in email or len(pw)<10 or len(name)>160 or len(email)>180:
                flash('أدخل اسمًا وبريدًا صالحًا وكلمة مرور لا تقل عن 10 أحرف.','error')
            elif User.query.filter_by(email=email).first(): flash('هذا البريد مسجل مسبقًا.','error')
            else:
                u=User(name=name,email=email,phone=request.form.get('phone','')[:30],password=generate_password_hash(pw),role='trainee')
                db.session.add(u);db.session.commit();session.clear();session['uid']=u.id;session.permanent=True;flash('أهلًا بك في منصة أُفُق!','success');return redirect(url_for('home'))
        return render_template('auth.html',register=True)
    @app.route('/login',methods=['GET','POST'])
    def login():
        if request.method=='POST':
            email=request.form.get('email','').lower().strip();password=request.form.get('password','')
            if session.get('locked_until',0)>time.time(): flash('حاول مرة أخرى بعد دقيقة.','error')
            else:
                u=User.query.filter_by(email=email).first()
                if u and check_password_hash(u.password,password):
                    session.clear();session['uid']=u.id;session.permanent=True
                    return redirect(url_for('admin') if u.role=='admin' else url_for('dashboard'))
                session['attempts']=session.get('attempts',0)+1
                if session['attempts']>=5: session['locked_until']=time.time()+60;session['attempts']=0
                flash('بيانات الدخول غير صحيحة.','error')
        return render_template('auth.html',register=False)
    @app.post('/logout')
    def logout(): session.clear();return redirect(url_for('home'))
    @app.route('/checkout/<int:course_id>',methods=['GET','POST'])
    @role('trainee')
    def checkout(course_id):
        c=db.get_or_404(Course,course_id)
        if not c.published: abort(404)
        existing=Order.query.filter_by(user_id=g.user.id,course_id=c.id).filter(Order.status.in_(['pending','approved'])).first()
        if existing: flash('لديك طلب قائم لهذه الدورة.','info');return redirect(url_for('dashboard'))
        if request.method=='POST':
            try:
                qty=int(request.form.get('qty',1))
                ref=request.form.get('reference','').strip()
                if not (1<=qty<=20) or len(norm(ref))<4 or len(ref)>100: raise ValueError('يرجى إدخال العدد والرقم المرجعي البنكي الصحيح.')
                rid=save_upload(request.files.get('receipt'))
                o=Order(code='UF-'+secrets.token_hex(5).upper(),user_id=g.user.id,course_id=c.id,qty=qty,total=c.price*qty,ref=ref,receipt_id=rid,note=request.form.get('note','')[:1000])
                db.session.add(o);db.session.commit()
                flash('تم استلام طلبكم، سيتم اعتماد طلبكم بعد مراجعة الإدارة.','success');return redirect(url_for('dashboard'))
            except (ValueError,TypeError) as e: db.session.rollback();flash(str(e),'error')
        return render_template('checkout.html',course=c,bank_details=setting('bank_details','يرجى التواصل مع الإدارة للحصول على بيانات التحويل.'))
    @app.get('/dashboard')
    @role('trainee')
    def dashboard():
        enrolls=Enrollment.query.filter_by(user_id=g.user.id).all()
        orders=Order.query.filter_by(user_id=g.user.id).order_by(Order.created.desc()).all()
        credentials=Credential.query.filter_by(user_id=g.user.id).all()
        notices=Notice.query.filter(Notice.course_id.in_([e.course_id for e in enrolls])).order_by(Notice.created.desc()).limit(8).all() if enrolls else []
        active=AttendanceWindow.query.join(Lesson).filter(Lesson.course_id.in_([e.course_id for e in enrolls]),AttendanceWindow.closes>now()).all() if enrolls else []
        return render_template('dashboard.html',enrolls=enrolls,orders=orders,credentials=credentials,notices=notices,active=active)
    @app.get('/learn/<int:course_id>')
    @role()
    def learn(course_id):
        course_access(course_id);c=db.get_or_404(Course,course_id)
        lessons=Lesson.query.filter_by(course_id=c.id).all();resources=Resource.query.filter_by(course_id=c.id).all()
        assessments=Assessment.query.filter_by(course_id=c.id,published=True).all()
        responses={r.assessment_id:r for r in Response.query.filter_by(user_id=g.user.id).all()}
        submissions={s.resource_id:s for s in Submission.query.filter_by(user_id=g.user.id).all()}
        windows=AttendanceWindow.query.join(Lesson).filter(Lesson.course_id==c.id,AttendanceWindow.closes>now()).all()
        attendance_ids={a.window_id for a in Attendance.query.filter_by(user_id=g.user.id).all()}
        return render_template('learn.html',course=c,lessons=lessons,resources=resources,assessments=assessments,responses=responses,submissions=submissions,windows=windows,attendance_ids=attendance_ids,credentials=Credential.query.filter_by(course_id=c.id,user_id=g.user.id).all())
    @app.post('/attendance/<int:wid>')
    @role('trainee')
    def attendance(wid):
        w=db.get_or_404(AttendanceWindow,wid);course_access(w.lesson.course_id)
        if w.closes<=now(): flash('انتهت مهلة التحضير.','error')
        elif request.form.get('code','').strip()!=w.code: flash('رمز التحضير غير صحيح.','error')
        elif not Attendance.query.filter_by(window_id=w.id,user_id=g.user.id).first():
            db.session.add(Attendance(window_id=w.id,user_id=g.user.id));db.session.commit();flash('تم تسجيل حضورك بنجاح.','success')
        return redirect(url_for('learn',course_id=w.lesson.course_id))
    @app.route('/assessment/<int:aid>',methods=['GET','POST'])
    @role('trainee')
    def assessment(aid):
        a=db.get_or_404(Assessment,aid);course_access(a.course_id)
        if not a.published: abort(403)
        resp=Response.query.filter_by(assessment_id=aid,user_id=g.user.id).first()
        if request.method=='POST' and not resp:
            answers=[];score=maximum=0
            for i,q in enumerate(a.items):
                v=request.form.get(f'q{i}','').strip()[:3000]
                if not v: flash('يرجى الإجابة عن جميع الأسئلة.','error');return render_template('assessment.html',a=a,response=None)
                if q['type']=='choice':
                    if v not in q['options']: abort(400)
                    if 'correct' in q: maximum+=1;score+=int(v==q['correct'])
                if q['type']=='rating' and v not in ['1','2','3','4','5']: abort(400)
                answers.append(v)
            db.session.add(Response(assessment_id=aid,user_id=g.user.id,answers=json.dumps(answers,ensure_ascii=False),score=score,maximum=maximum));db.session.commit();flash('تم إرسال إجاباتك.','success');return redirect(url_for('assessment',aid=aid))
        return render_template('assessment.html',a=a,response=resp)
    @app.post('/submit/<int:rid>')
    @role('trainee')
    def submit(rid):
        r=db.get_or_404(Resource,rid);course_access(r.course_id)
        if r.kind!='activity': abort(400)
        if Submission.query.filter_by(resource_id=rid,user_id=g.user.id).first(): flash('تم تسليم النشاط مسبقًا.','info')
        else:
            try:
                f=request.files.get('file');text=request.form.get('text','').strip()[:3000]
                if not text and not (f and f.filename): raise ValueError('اكتب إجابة أو أرفق ملفًا.')
                fid=save_upload(f) if f and f.filename else None
                db.session.add(Submission(resource_id=rid,user_id=g.user.id,file_id=fid,text=text));db.session.commit();flash('تم تسليم النشاط.','success')
            except ValueError as e: db.session.rollback();flash(str(e),'error')
        return redirect(url_for('learn',course_id=r.course_id))
    @app.get('/file/<int:fid>')
    @role()
    def file(fid):
        f=db.get_or_404(Upload,fid)
        allowed=g.user.role=='admin' or f.owner_id==g.user.id
        if not allowed:
            r=Resource.query.filter_by(file_id=fid).first();l=Lesson.query.filter_by(recording_id=fid).first()
            allowed=bool((r and enroll_exists(r.course_id)) or (l and enroll_exists(l.course_id)))
        if not allowed: abort(403)
        # Credential files must be issued through the audited route.
        if Credential.query.filter_by(file_id=fid).first() and g.user.role!='admin': abort(403)
        response=send_file(io.BytesIO(f.content),mimetype=f.mime,as_attachment=False,download_name=f.original_name,conditional=True,max_age=0)
        response.headers['Cache-Control']='private, no-store';return response
    @app.post('/credential/<int:cid>/issue')
    @role('trainee')
    def issue(cid):
        c=db.get_or_404(Credential,cid)
        if c.user_id!=g.user.id: abort(403)
        db.session.execute(update(Credential).where(Credential.id==cid).values(issue_count=Credential.issue_count+1))
        db.session.refresh(c);count=c.issue_count
        try:
            raw=db.session.get(Upload,c.file_id).content;reader=PdfReader(io.BytesIO(raw));writer=PdfWriter()
            for i,source_page in enumerate(reader.pages):
                page=writer.add_page(source_page)
                if i==0:
                    width,height=float(page.mediabox.width),float(page.mediabox.height);buff=io.BytesIO()
                    cv=canvas.Canvas(buff,pagesize=(width,height))
                    cv.setFillColorRGB(0.08,0.12,0.16);cv.setFillAlpha(.92);cv.roundRect(12,10,width-24,28,6,stroke=0,fill=1);cv.setFillAlpha(1)
                    font='NotoArabic';pdfmetrics.registerFont(TTFont(font,str(Path(__file__).parent/'static/fonts/NotoSansArabic-Regular.ttf')))
                    cv.setFillColorRGB(1,1,1);cv.setFont(font,10)
                    label=get_display(reshape(f'طلب الإصدار رقم {count}  |  {c.code}'))
                    cv.drawCentredString(width/2,20,label);cv.save();buff.seek(0);page.merge_page(PdfReader(buff).pages[0])
            result=io.BytesIO();writer.write(result);result.seek(0);audit('إصدار مستند',f'{c.code} / {count}');db.session.commit()
            return send_file(result,mimetype='application/pdf',as_attachment=True,download_name=f'{c.code}-{count}.pdf')
        except Exception:
            app.logger.exception('Credential issuance failed')
            db.session.rollback();flash('تعذر إصدار الملف. تواصل مع الإدارة.','error');return redirect(url_for('dashboard'))
    @app.get('/verify/<code>')
    def verify(code):
        c=Credential.query.filter_by(code=code).first()
        # public verification omits private identifying information
        return render_template('verify.html',credential=c)
    @app.get('/admin')
    @role('admin')
    def admin():
        stats=dict(courses=Course.query.count(),trainees=User.query.filter_by(role='trainee').count(),pending=Order.query.filter_by(status='pending').count(),approved=Order.query.filter_by(status='approved').count(),revenue=db.session.query(func.coalesce(func.sum(Order.total),0)).filter(Order.status=='approved').scalar(),attendance=Attendance.query.count(),responses=Response.query.count(),credentials=Credential.query.count())
        orders=Order.query.order_by(Order.created.desc()).limit(8).all()
        courses=Course.query.order_by(Course.created.desc()).all()
        counts=[(c,Enrollment.query.filter_by(course_id=c.id).count()) for c in courses]
        return render_template('admin.html',stats=stats,orders=orders,counts=counts,audits=Audit.query.order_by(Audit.created.desc()).limit(6).all())
    @app.route('/admin/courses',methods=['GET','POST'])
    @role('admin')
    def courses():
        if request.method=='POST':
            try:
                p=money(request.form.get('price'))
                if p is None or p<0 or p>100000000: raise ValueError('السعر غير صالح.')
                title=request.form.get('title','').strip()
                if not title: raise ValueError('اكتب اسم الدورة.')
                c=Course(title=title[:200],summary=request.form.get('summary','')[:4000],category=request.form.get('category','تطوير مهني')[:100],price=p,hours=max(1,min(999,int(request.form.get('hours',4)))),start=request.form.get('start','')[:40],instructor=request.form.get('instructor','سمية مقلد')[:120],color=request.form.get('color','emerald'),channel=clean_url(request.form.get('channel')),contact=clean_url(request.form.get('contact')),published=bool(request.form.get('published')))
                db.session.add(c);audit('إضافة دورة',title);db.session.commit();flash('تم إنشاء الدورة.','success');return redirect(url_for('manage_course',course_id=c.id))
            except (ValueError,TypeError) as e: db.session.rollback();flash(str(e),'error')
        return render_template('courses.html',courses=Course.query.order_by(Course.created.desc()).all())
    @app.route('/admin/course/<int:course_id>',methods=['GET','POST'])
    @role('admin')
    def manage_course(course_id):
        c=db.get_or_404(Course,course_id)
        if request.method=='POST':
            try:
                action=request.form.get('action')
                if action=='edit':
                    p=money(request.form.get('price'))
                    if p is None or p<0: raise ValueError('السعر غير صحيح.')
                    c.title=request.form['title'][:200];c.summary=request.form.get('summary','')[:4000];c.category=request.form.get('category','')[:100];c.price=p;c.hours=max(1,min(999,int(request.form.get('hours',4))));c.start=request.form.get('start','')[:40];c.instructor=request.form.get('instructor','')[:120];c.channel=clean_url(request.form.get('channel'));c.contact=clean_url(request.form.get('contact'));c.published=bool(request.form.get('published'));c.color=request.form.get('color','emerald')
                elif action=='lesson':
                    f=request.files.get('recording')
                    db.session.add(Lesson(course_id=c.id,title=request.form['title'][:180],date=request.form.get('date','')[:80],live_url=clean_url(request.form.get('live_url')),recording_url=clean_url(request.form.get('recording_url')),recording_id=save_upload(f,('video',),100) if f and f.filename else None))
                elif action=='lesson_edit':
                    l=db.get_or_404(Lesson,int(request.form['lesson_id']))
                    if l.course_id!=c.id: abort(400)
                    l.title=request.form['title'][:180];l.date=request.form.get('date','')[:80]
                    l.live_url=clean_url(request.form.get('live_url'));l.recording_url=clean_url(request.form.get('recording_url'))
                    f=request.files.get('recording')
                    if f and f.filename: l.recording_id=save_upload(f,('video',),100)
                    if request.form.get('remove_recording'): l.recording_id=None;l.recording_url=''
                elif action=='window':
                    l=db.get_or_404(Lesson,int(request.form['lesson_id']))
                    if l.course_id!=c.id: abort(400)
                    kind=request.form['kind']
                    if kind not in ['start','surprise','end']: abort(400)
                    mins=max(1,min(60,int(request.form['minutes'])))
                    db.session.add(AttendanceWindow(lesson_id=l.id,kind=kind,code=str(secrets.randbelow(900000)+100000),closes=now()+timedelta(minutes=mins)))
                elif action=='close':
                    w=db.get_or_404(AttendanceWindow,int(request.form['window_id']))
                    if w.lesson.course_id!=c.id: abort(400)
                    w.closes=now()
                elif action=='resource':
                    kind=request.form['kind'];f=request.files.get('file')
                    if kind not in ['pdf','activity']: abort(400)
                    fid=save_upload(f,('pdf','image')) if f and f.filename else None
                    if kind=='pdf' and not fid: raise ValueError('أرفق ملف المادة.')
                    db.session.add(Resource(course_id=c.id,title=request.form['title'][:180],kind=kind,details=request.form.get('details','')[:3000],file_id=fid))
                elif action=='assessment':
                    kind=request.form['kind'];questions=json.loads(request.form['questions'])
                    if kind not in ['pre','post','evaluation'] or not isinstance(questions,list) or not (1<=len(questions)<=50): raise ValueError('تحقق من نوع التقييم والأسئلة.')
                    for q in questions:
                        if not isinstance(q,dict) or not q.get('text') or q.get('type') not in ['choice','rating','text']: raise ValueError('صيغة الأسئلة غير صحيحة.')
                        if q['type']=='choice':
                            if not isinstance(q.get('options'),list) or len(q['options'])<2 or not all(isinstance(x,str) for x in q['options']): raise ValueError('أضف خيارين على الأقل.')
                            if kind!='evaluation' and q.get('correct') not in q['options']: raise ValueError('حدد الإجابة الصحيحة.')
                            if kind=='evaluation': q.pop('correct',None)
                    db.session.add(Assessment(course_id=c.id,kind=kind,title=request.form['title'][:180],questions=json.dumps(questions,ensure_ascii=False),published=True))
                elif action=='assessment_toggle':
                    a=db.get_or_404(Assessment,int(request.form['id']))
                    if a.course_id!=c.id: abort(400)
                    a.published=not a.published
                elif action=='notice':
                    db.session.add(Notice(course_id=c.id,title=request.form['title'][:180],body=request.form['body'][:3000]))
                elif action=='credential':
                    uid=int(request.form['user_id']);kind=request.form['kind']
                    if not enroll_exists(c.id,uid) or kind not in ['certificate','record']: raise ValueError('المتدرب غير مسجل في الدورة.')
                    fid=save_upload(request.files.get('file'),('pdf',))
                    cr=Credential.query.filter_by(user_id=uid,course_id=c.id,kind=kind).first()
                    if cr: cr.file_id=fid
                    else: db.session.add(Credential(user_id=uid,course_id=c.id,kind=kind,file_id=fid,code='UF-'+secrets.token_hex(8).upper()))
                elif action=='grade':
                    s=db.get_or_404(Submission,int(request.form['submission_id']))
                    if s.resource.course_id!=c.id: abort(400)
                    s.grade=request.form.get('grade','')[:40];s.feedback=request.form.get('feedback','')[:2000]
                elif action=='assign_seat':
                    o=db.get_or_404(Order,int(request.form['order_id']))
                    email=request.form.get('email','').strip().lower()
                    u=User.query.filter_by(email=email,role='trainee').first()
                    if not u or o.course_id!=c.id or o.status!='approved': raise ValueError('لا يوجد حساب متدرب مطابق أو طلب معتمد.')
                    if Enrollment.query.filter_by(order_id=o.id).count()>=o.qty: raise ValueError('جميع مقاعد الطلب مستخدمة.')
                    if enroll_exists(c.id,u.id): raise ValueError('المتدرب مسجل بالفعل.')
                    db.session.add(Enrollment(user_id=u.id,course_id=c.id,order_id=o.id))
                else: abort(400)
                audit('إدارة الدورة',f'{c.title} / {action}');db.session.commit();flash('تم الحفظ بنجاح.','success')
            except (ValueError,KeyError,TypeError,AttributeError) as e: db.session.rollback();flash(str(e),'error')
            return redirect(url_for('manage_course',course_id=course_id,tab=request.form.get('tab','overview')))
        lessons=Lesson.query.filter_by(course_id=c.id).all()
        windows=AttendanceWindow.query.join(Lesson).filter(Lesson.course_id==c.id).order_by(AttendanceWindow.opened.desc()).all()
        enrolls=Enrollment.query.filter_by(course_id=c.id).all()
        resources=Resource.query.filter_by(course_id=c.id).all()
        submissions=Submission.query.join(Resource).filter(Resource.course_id==c.id).all()
        assessments=Assessment.query.filter_by(course_id=c.id).all()
        orders=Order.query.filter_by(course_id=c.id,status='approved').all()
        responses=Response.query.join(Assessment).filter(Assessment.course_id==c.id).all()
        attend=Attendance.query.join(AttendanceWindow).join(Lesson).filter(Lesson.course_id==c.id).all()
        return render_template('manage.html',course=c,lessons=lessons,windows=windows,enrolls=enrolls,resources=resources,submissions=submissions,assessments=assessments,responses=responses,attend=attend,credentials=Credential.query.filter_by(course_id=c.id).all(),notices=Notice.query.filter_by(course_id=c.id).all(),orders=orders,tab=request.args.get('tab','overview'))
    @app.route('/admin/orders',methods=['GET','POST'])
    @role('admin')
    def orders():
        if request.method=='POST':
            try:
                o=db.get_or_404(Order,int(request.form['id']))
                if o.status=='approved': raise ValueError('الطلب معتمد بالفعل. لا يمكن إلغاء اعتماده من هذه الشاشة.')
                if request.form['action']=='approve':
                    if request.form.get('confirmed')!='yes': raise ValueError('أكد مراجعة التحويل قبل الاعتماد اليدوي.')
                    approve(o)
                elif request.form['action']=='reject': o.status='rejected';o.note=request.form.get('note','')[:1000];audit('رفض السداد',o.code)
                else: abort(400)
                db.session.commit();flash('تم تحديث الطلب.','success')
            except ValueError as e: db.session.rollback();flash(str(e),'error')
            return redirect(url_for('orders'))
        status=request.args.get('status','all')
        q=Order.query
        if status in ['pending','approved','rejected']: q=q.filter_by(status=status)
        return render_template('orders.html',orders=q.order_by(Order.created.desc()).all(),status=status)
    @app.route('/admin/bank',methods=['GET','POST'])
    @role('admin')
    def bank():
        if request.method=='POST':
            try:
                if request.form.get('action')=='match':
                    br=db.get_or_404(BankRow,int(request.form['bank_id']));o=db.get_or_404(Order,int(request.form['order_id']))
                    if o.status!='pending': raise ValueError('الطلب ليس قيد المراجعة.')
                    approve(o,br);db.session.commit();flash('تم اعتماد الطلب وربط التحويل.','success')
                else:
                    f=request.files.get('file')
                    if not f or not f.filename.lower().endswith('.xlsx'): raise ValueError('ارفع ملف XLSX.')
                    data=f.stream.read(10*1024*1024+1)
                    if len(data)>10*1024*1024: raise ValueError('الحد الأقصى 10 ميجابايت.')
                    wb=load_workbook(io.BytesIO(data),read_only=True,data_only=True);ws=wb.active
                    ref_col=int(request.form['ref_col'])-1;amount_col=int(request.form['amount_col'])-1;date_col=int(request.form.get('date_col','0'))-1;memo_col=int(request.form.get('memo_col','0'))-1
                    if min(ref_col,amount_col)<0 or max(ref_col,amount_col,date_col,memo_col)>99: raise ValueError('أرقام الأعمدة غير صحيحة.')
                    row_start=max(1,min(100,int(request.form.get('row_start','2'))))
                    imported=0;matched=0;skipped=0
                    for i,row in enumerate(ws.iter_rows(min_row=row_start,max_row=row_start+4999,max_col=max(ref_col,amount_col,date_col,memo_col)+1,values_only=True)):
                        ref=str(row[ref_col] or '').strip();amount=money(row[amount_col])
                        date=str(row[date_col] or '')[:100] if date_col>=0 else '';memo=str(row[memo_col] or '')[:250] if memo_col>=0 else ''
                        if len(norm(ref))<4 or amount is None or amount<=0: skipped+=1;continue
                        fingerprint=hashlib.sha256(f'{norm(ref)}|{amount}'.encode()).hexdigest()
                        existing=BankRow.query.filter_by(fingerprint=fingerprint).first()
                        if existing: skipped+=1;continue
                        br=BankRow(fingerprint=fingerprint,ref=ref[:150],amount=amount,date=date,memo=memo);db.session.add(br);db.session.flush();imported+=1
                    wb.close()
                    # Never auto-approve a nonunique reference/amount in either side.
                    if request.form.get('auto')=='yes':
                        pending=Order.query.filter_by(status='pending').all()
                        rows=BankRow.query.filter_by(order_id=None).all()
                        for br in rows:
                            candidates=[o for o in pending if o.status=='pending' and o.total==br.amount and norm(o.ref)==norm(br.ref)]
                            same=[x for x in rows if x.amount==br.amount and norm(x.ref)==norm(br.ref)]
                            used=BankRow.query.filter(BankRow.order_id.isnot(None),BankRow.fingerprint==br.fingerprint).first()
                            approved_same=[o for o in Order.query.filter_by(status='approved').all() if o.total==br.amount and norm(o.ref)==norm(br.ref)]
                            if len(candidates)==1 and len(same)==1 and not used and not approved_same: approve(candidates[0],br);matched+=1
                    audit('استيراد كشف بنكي',f'جديد {imported} / معتمد {matched}');db.session.commit();flash(f'تم استيراد {imported} حركة، واعتماد {matched}، وتجاوز {skipped} صفًا مكررًا أو غير صالح.','success')
            except Exception as e:
                db.session.rollback();flash('تعذر معالجة الكشف. تحقق من صيغة الملف وأرقام الأعمدة. '+(str(e) if isinstance(e,ValueError) else ''),'error')
            return redirect(url_for('bank'))
        rows=BankRow.query.order_by(BankRow.created.desc()).limit(300).all();pending=Order.query.filter_by(status='pending').all()
        candidates={r.id:[o for o in pending if norm(o.ref)==norm(r.ref) and o.total==r.amount] for r in rows if not r.order_id}
        return render_template('bank.html',rows=rows,candidates=candidates)
    @app.get('/admin/trainees')
    @role('admin')
    def trainees(): return render_template('trainees.html',trainees=User.query.filter_by(role='trainee').order_by(User.created.desc()).all(),enrolls=Enrollment.query.all())
    @app.route('/admin/settings',methods=['GET','POST'])
    @role('admin')
    def settings():
        if request.method=='POST':
            for k in ['brand','bank_details']:
                v=request.form.get(k,'')[:1200];obj=db.session.get(Setting,k)
                if obj: obj.value=v
                else: db.session.add(Setting(key=k,value=v))
            audit('تحديث إعدادات المنصة');db.session.commit();flash('تم حفظ الإعدادات.','success');return redirect(url_for('settings'))
        return render_template('settings.html',bank_details=setting('bank_details',''))
    @app.get('/admin/export/<int:course_id>/<kind>')
    @role('admin')
    def export(course_id,kind):
        c=db.get_or_404(Course,course_id);data=io.StringIO();writer=csv.writer(data)
        def safe(v):
            s=str(v or '');return "'"+s if s.startswith(('=','+','-','@')) else s
        if kind=='attendance':
            writer.writerow(['المتدرب','البريد','المحاضرة','نوع التحضير','وقت التسجيل (الرياض)'])
            for a in Attendance.query.join(AttendanceWindow).join(Lesson).filter(Lesson.course_id==c.id): writer.writerow([safe(a.user.name),safe(a.user.email),safe(a.window.lesson.title),a.window.kind,timestamp(a.created)])
        elif kind=='responses':
            writer.writerow(['المتدرب','البريد','التقييم','النقاط','من','الإجابات'])
            for r in Response.query.join(Assessment).filter(Assessment.course_id==c.id): writer.writerow([safe(r.user.name),safe(r.user.email),safe(r.assessment.title),r.score,r.maximum,safe(r.answers)])
        elif kind=='enrollments':
            writer.writerow(['المتدرب','البريد','الطلب'])
            for e in Enrollment.query.filter_by(course_id=c.id): writer.writerow([safe(e.user.name),safe(e.user.email),e.order_id])
        else: abort(404)
        return send_file(io.BytesIO(('\ufeff'+data.getvalue()).encode()),as_attachment=True,download_name=f'course-{c.id}-{kind}.csv',mimetype='text/csv')
    @app.cli.command('init-db')
    def init_db():
        db.create_all();seed();print('Database initialized.')
    def seed():
        email=os.getenv('ADMIN_EMAIL','').lower().strip();password=os.getenv('ADMIN_PASSWORD','')
        if email and password and len(password)>=12 and not User.query.filter_by(email=email).first():
            db.session.add(User(name=os.getenv('ADMIN_NAME','سمية مقلد'),email=email,password=generate_password_hash(password),role='admin'))
        if os.getenv('DEMO_MODE')=='1' and not production:
            if not User.query.filter_by(email='admin@example.com').first(): db.session.add(User(name='سمية مقلد',email='admin@example.com',password=generate_password_hash('DemoAdmin2026!'),role='admin'))
            if not User.query.filter_by(email='trainee@example.com').first(): db.session.add(User(name='نورة أحمد',email='trainee@example.com',password=generate_password_hash('DemoTrainee2026!'),role='trainee'))
            if not Course.query.count():
                db.session.add_all([Course(title='صناعة الألعاب التعليمية بالذكاء الاصطناعي',summary='صممي أنشطة تفاعلية واستراتيجيات تعلم ممتعة، من الفكرة إلى التطبيق باستخدام أدوات الذكاء الاصطناعي.',category='الذكاء الاصطناعي',price=15000,hours=6,start='2027-01-10',color='emerald'),Course(title='صناعة الفيديوهات التعليمية السينمائية',summary='رحلة عملية من كتابة السيناريو إلى المشاهد ثلاثية الأبعاد والمونتاج الاحترافي.',category='التصميم والإبداع',price=19900,hours=8,start='2027-01-16',color='violet'),Course(title='ملف الأداء المهني الرقمي',summary='أنشئي ملفًا احترافيًا منظمًا يعكس إنجازاتك وشواهد التطوير المهني.',category='التطوير المهني',price=9900,hours=3,start='2027-01-20',color='amber')])
        db.session.commit()
    return app
app=create_app()
if __name__=='__main__':
    with app.app_context(): db.create_all()
    app.run(host='127.0.0.1',port=int(os.getenv('PORT','5000')),debug=False)
