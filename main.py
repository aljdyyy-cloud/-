# -*- coding: utf-8 -*-
import os, sqlite3, datetime
from functools import wraps
from flask import Flask, request, redirect, url_for, session, send_file
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

APP_TITLE = "بوابة التقارير الشهرية"
DB_PATH = "reports.db"
SECRET_KEY = "CHANGE_ME_TO_ANY_RANDOM_STRING"

# ====== أكواد الطلاب (عدّل الأكواد لاحقاً كما تريد) ======
STUDENTS = [
    {"id": 1, "name": "أنس خالد حزام علي فرعة", "code": "1001"},
    {"id": 2, "name": "أنس محمد علي حزام الزجام", "code": "1002"},
    {"id": 3, "name": "حسان ثابت عبد الملك أحمد الصغير البكالي", "code": "1003"},
    {"id": 4, "name": "سعد فرحش عبدالله الحيدري", "code": "1004"},
    {"id": 5, "name": "عبد الرحمن عارف غالب ناصر الزراع", "code": "1005"},
    {"id": 6, "name": "عبد الرحمن عبدالله أحمد حسن الرهاوي", "code": "1006"},
    {"id": 7, "name": "عبد الله رضوان علي أحمد الفقيه", "code": "1007"},
    {"id": 8, "name": "عبد الرحمن محمد عبد الرحمن علي زقيل", "code": "1008"},
    {"id": 9, "name": "عبد الكريم عبد الله محمد اليغاعي", "code": "1009"},
    {"id": 10, "name": "عبد الله محمد منصور صالح الجحيصي", "code": "1010"},
    {"id": 11, "name": "عرفات علي صالح محمد عمران", "code": "1011"},
    {"id": 12, "name": "علاء الدين صلاح عبد العزيز مبخوت الفخري", "code": "1012"},
    {"id": 13, "name": "محسن محمد محسن محمد الجحيصي", "code": "1013"},
    {"id": 14, "name": "محمد محمد حسن صلاح", "code": "1014"},
    {"id": 15, "name": "نجم الدين صالح أحمد عبد الله القاضي", "code": "1015"},
    {"id": 16, "name": "نسيم عبد الغني محمد عبده المصعبي", "code": "1016"},
    {"id": 17, "name": "يحيى عبد الله حمود دحان مخارش", "code": "1017"},
    {"id": 18, "name": "يحيى محسن أحمد حسن الجديدي", "code": "1018"},
    {"id": 19, "name": "يونس صادق حمود محمد الملكي", "code": "1019"},
    {"id": 20, "name": "يونس صالح محمد عبد الله القحيف", "code": "1020"},
]

ADMIN_CODE = "9999"

WEIGHTS = {
    "khutbah": 25.0,
    "dars": 5.0,
    "khatirah": 12.5,
    "lecture": 10.0,
    "seminar": 10.0,
    "mawaiz": 10.0,
    "research": 10.0,
    "channel": 10.0,
    "magazine": 10.0,
    "conference": 10.0,
    "post": 10.0,
    "other": 10.0,
    "family_lesson": 5.0,
    "individual_guidance": 5.0,
}

app = Flask(__name__)
app.secret_key = SECRET_KEY

def now_local():
    return datetime.datetime.now()

def today_str():
    return now_local().date().isoformat()

def month_name_ar(m):
    names = ["يناير","فبراير","مارس","أبريل","مايو","يونيو","يوليو","أغسطس","سبتمبر","أكتوبر","نوفمبر","ديسمبر"]
    return names[m-1] if 1 <= m <= 12 else str(m)

def grade(score):
    try:
        s = float(score)
    except:
        return "—"
    if s >= 90: return "ممتاز"
    if s >= 85: return "جيد جداً"
    if s < 70: return "ضعيف"
    return "جيد"

def dict_by_code():
    return {s["code"]: s for s in STUDENTS}

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS students (
        id INTEGER PRIMARY KEY,
        name TEXT NOT NULL,
        code TEXT NOT NULL UNIQUE
    );
    """)
    cur.execute("""
    CREATE TABLE IF NOT EXISTS reports (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id INTEGER NOT NULL,
        year INTEGER NOT NULL,
        month INTEGER NOT NULL,

        course_name TEXT,
        pages_required INTEGER,
        pages_read INTEGER,

        related_1 TEXT, related_2 TEXT, related_3 TEXT, related_4 TEXT,

        lesson1_attended INTEGER, lesson1_delay INTEGER,
        lesson2_attended INTEGER, lesson2_delay INTEGER,
        lesson3_attended INTEGER, lesson3_delay INTEGER,
        lesson4_attended INTEGER, lesson4_delay INTEGER,

        khutbah INTEGER,
        lecture INTEGER,
        seminar INTEGER,
        dars INTEGER,
        mawaiz INTEGER,
        khatirah INTEGER,

        research_titles TEXT,

        channel_type TEXT,
        channel_count INTEGER,

        magazine_published INTEGER,
        magazine_title TEXT,
        magazine_name TEXT,

        conference_name TEXT,
        conference_paper_title TEXT,
        conference_role TEXT,

        family_lesson INTEGER,
        individual_guidance INTEGER,
        posts INTEGER,

        others TEXT,
        notes TEXT,

        scientific_score REAL,
        dawah_score REAL,

        created_at TEXT,
        updated_at TEXT,

        UNIQUE(student_id, year, month),
        FOREIGN KEY(student_id) REFERENCES students(id)
    );
    """)
    conn.commit()

    cur.execute("SELECT COUNT(*) AS c FROM students;")
    if cur.fetchone()["c"] == 0:
        for s in STUDENTS:
            cur.execute("INSERT INTO students (id,name,code) VALUES (?,?,?)", (s["id"], s["name"], s["code"]))
        conn.commit()
    conn.close()

def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("student_id"):
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped

def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("is_admin"):
            return redirect(url_for("admin_login"))
        return view(*args, **kwargs)
    return wrapped

def clamp_int(x, default=0):
    try:
        if x is None or x == "":
            return default
        return int(x)
    except:
        return default

def compute_scientific(pages_required, pages_read, lessons_attended_count, related_count):
    pr = max(0, int(pages_required or 0))
    pd = max(0, int(pages_read or 0))
    if pr <= 0:
        self_score = 0.0
    else:
        ratio = min(1.0, pd / pr)
        self_score = ratio * 70.0
    halaqat_score = min(4, max(0, lessons_attended_count)) * 5.0
    related_score = min(4, max(0, related_count)) * 2.5
    return round(self_score + halaqat_score + related_score, 2)

def compute_dawah(form):
    total = 0.0
    def add(weight_key, field):
        nonlocal total
        total += float(WEIGHTS.get(weight_key, 0.0)) * float(max(0, clamp_int(form.get(field), 0)))

    add("khutbah", "khutbah")
    add("lecture", "lecture")
    add("seminar", "seminar")
    add("dars", "dars")
    add("mawaiz", "mawaiz")
    add("khatirah", "khatirah")

    titles = (form.get("research_titles") or "").strip()
    research_count = len([t for t in titles.splitlines() if t.strip()]) if titles else 0
    total += WEIGHTS.get("research", 0.0) * float(research_count)

    total += WEIGHTS.get("channel", 0.0) * float(max(0, clamp_int(form.get("channel_count"), 0)))
    total += WEIGHTS.get("magazine", 0.0) * float(1 if clamp_int(form.get("magazine_published"), 0) == 1 else 0)
    if (form.get("conference_name") or "").strip():
        total += WEIGHTS.get("conference", 0.0)

    total += WEIGHTS.get("family_lesson", 0.0) * float(max(0, clamp_int(form.get("family_lesson"), 0)))
    total += WEIGHTS.get("individual_guidance", 0.0) * float(max(0, clamp_int(form.get("individual_guidance"), 0)))
    total += WEIGHTS.get("post", 0.0) * float(max(0, clamp_int(form.get("posts"), 0)))

    others = (form.get("others") or "").strip()
    other_count = len([t for t in others.splitlines() if t.strip()]) if others else 0
    total += WEIGHTS.get("other", 0.0) * float(other_count)

    return round(total, 2)

BASE_HEAD = """
<!doctype html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>{title}</title>
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.rtl.min.css" rel="stylesheet">
  <style>
    body {{ background: #f6f7fb; }}
    .brand {{ font-weight: 800; }}
    .card {{ border: 0; border-radius: 16px; box-shadow: 0 12px 40px rgba(16,24,40,.08); }}
    .badge-soft {{ background:#eef2ff; color:#3730a3; }}
    .small-muted {{ color:#6b7280; font-size:.9rem; }}
    .form-control, .form-select {{ border-radius: 12px; }}
    .btn {{ border-radius: 12px; }}
    .section-title {{ font-weight:800; }}
    .print-wrap {{ background:#fff; padding:24px; border-radius:16px; }}
    @media print {{
      body {{ background:#fff; }}
      .no-print {{ display:none !important; }}
      .print-wrap {{ box-shadow:none; border-radius:0; padding:0; }}
    }}
  </style>
</head>
<body>
<nav class="navbar navbar-expand-lg bg-white border-bottom no-print">
  <div class="container">
    <span class="navbar-brand brand">{app}</span>
    <div class="ms-auto d-flex gap-2">
      {nav_right}
    </div>
  </div>
</nav>
<div class="container my-4">
{body}
</div>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
</body>
</html>
"""

def render_page(title, body, nav_right=""):
    return BASE_HEAD.format(title=title, app=APP_TITLE, body=body, nav_right=nav_right)

def student_nav():
    return f'''
      <a class="btn btn-sm btn-outline-secondary" href="{url_for("dashboard")}">لوحة الطالب</a>
      <a class="btn btn-sm btn-outline-danger" href="{url_for("logout")}">خروج</a>
    '''

def admin_nav():
    return f'''
      <a class="btn btn-sm btn-outline-secondary" href="{url_for("admin_dashboard")}">لوحة الإدارة</a>
      <a class="btn btn-sm btn-outline-danger" href="{url_for("admin_logout")}">خروج</a>
    '''

@app.route("/login", methods=["GET","POST"])
def login():
    msg = ""
    if request.method == "POST":
        code = (request.form.get("code") or "").strip()
        by_code = dict_by_code()
        if code in by_code:
            session.clear()
            session["student_id"] = by_code[code]["id"]
            session["student_name"] = by_code[code]["name"]
            return redirect(url_for("dashboard"))
        msg = "❌ الكود غير صحيح"
    body = f"""
    <div class="row justify-content-center">
      <div class="col-lg-5">
        <div class="card p-4">
          <h4 class="mb-2 section-title">دخول الطالب</h4>
          <div class="small-muted mb-3">أدخل كودك الخاص لفتح نموذج التقرير.</div>
          {f'<div class="alert alert-danger py-2">{msg}</div>' if msg else ''}
          <form method="post">
            <label class="form-label">كود الطالب</label>
            <input class="form-control form-control-lg" name="code" placeholder="مثال: 1001" required>
            <button class="btn btn-primary btn-lg w-100 mt-3">دخول</button>
          </form>
        </div>
      </div>
    </div>
    """
    return render_page("دخول الطالب", body)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
def home():
    if session.get("student_id"): return redirect(url_for("dashboard"))
    if session.get("is_admin"): return redirect(url_for("admin_dashboard"))
    return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    sid = session["student_id"]
    name = session.get("student_name","")
    now = now_local()
    y, m = now.year, now.month
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT year, month, updated_at FROM reports WHERE student_id=? ORDER BY year DESC, month DESC LIMIT 6", (sid,))
    rows = cur.fetchall()
    conn.close()
    recent = ""
    if rows:
        recent += '<div class="card p-3 mb-3"><div class="section-title mb-2">آخر التقارير</div>'
        recent += '<div class="table-responsive"><table class="table align-middle"><thead><tr><th>الشهر</th><th>آخر تحديث</th><th></th></tr></thead><tbody>'
        for r in rows:
            recent += f'<tr><td>{month_name_ar(r["month"])} {r["year"]}</td><td class="small-muted">{r["updated_at"] or ""}</td><td><a class="btn btn-sm btn-outline-primary" href="/view/{r["year"]}/{r["month"]}">عرض/طباعة</a></td></tr>'
        recent += '</tbody></table></div></div>'
    body = f"""
    <div class="row g-3">
      <div class="col-lg-8">
        <div class="card p-4">
          <div class="badge badge-soft mb-2">طالب</div>
          <h4 class="section-title mb-0">{name}</h4>
          <div class="small-muted mb-3">ارفع تقريرك الشهري من هنا.</div>
          <a class="btn btn-primary" href="/report?year={y}&month={m}">كتابة تقرير هذا الشهر</a>
        </div>
        {recent}
      </div>
      <div class="col-lg-4">
        <div class="card p-4">
          <div class="section-title mb-2">مهم</div>
          <ul class="small-muted mb-0">
            <li>تقرير واحد لكل شهر.</li>
            <li>التعديل مسموح في نفس اليوم فقط.</li>
            <li>بعد الإرسال: طباعة ثم Save as PDF.</li>
          </ul>
        </div>
      </div>
    </div>
    """
    return render_page("لوحة الطالب", body, nav_right=student_nav())

def lesson_row(i, existing):
    def v(k, d=0):
        if not existing: return d
        x = existing[k]
        return d if x is None else x
    attended = str(v(f"lesson{i}_attended",0))
    delay = v(f"lesson{i}_delay",0)
    return f"""
    <div class="row g-3 align-items-end mb-2">
      <div class="col-lg-6">
        <label class="form-label">الدرس {i}</label>
        <select class="form-select" name="lesson{i}_attended">
          <option value="1" {"selected" if attended=="1" else ""}>حضر</option>
          <option value="0" {"selected" if attended=="0" else ""}>لم يحضر</option>
        </select>
      </div>
      <div class="col-lg-6">
        <label class="form-label">دقائق التأخير</label>
        <input class="form-control" type="number" name="lesson{i}_delay" value="{delay}">
      </div>
    </div>
    """

@app.route("/report")
@login_required
def report_form():
    sid = session["student_id"]
    name = session.get("student_name","")
    year = clamp_int(request.args.get("year"), now_local().year)
    month = clamp_int(request.args.get("month"), now_local().month)

    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM reports WHERE student_id=? AND year=? AND month=?", (sid, year, month))
    existing = cur.fetchone()
    conn.close()

    can_edit = True
    lock_msg = ""
    if existing:
        updated_at = (existing["updated_at"] or existing["created_at"] or "")
        if updated_at and updated_at.split(" ")[0].strip() != today_str():
            can_edit = False
            lock_msg = "⚠️ انتهى وقت التعديل (مسموح في نفس اليوم فقط)."

    readonly = 'readonly' if (existing and not can_edit) else ''
    disabled = 'disabled' if (existing and not can_edit) else ''

    def val(k, default=""):
        if not existing: return default
        x = existing[k]
        return default if x is None else x

    body = f"""
    <div class="card p-4 mb-3">
      <div class="d-flex justify-content-between flex-wrap gap-2 align-items-start">
        <div>
          <div class="badge badge-soft mb-2">نموذج التقرير</div>
          <h4 class="section-title mb-0">{name}</h4>
          <div class="small-muted">{month_name_ar(month)} {year}</div>
        </div>
        <div class="d-flex gap-2">
          <a class="btn btn-outline-secondary" href="/dashboard">رجوع</a>
          <a class="btn btn-outline-primary" href="/view/{year}/{month}">عرض/طباعة</a>
        </div>
      </div>
      {f'<div class="alert alert-warning mt-3">{lock_msg}</div>' if lock_msg else ''}
    </div>

    <form method="post" action="/submit">
      <input type="hidden" name="year" value="{year}">
      <input type="hidden" name="month" value="{month}">

      <div class="card p-4 mb-3">
        <h5 class="section-title mb-3">الأداء العلمي</h5>
        <div class="row g-3">
          <div class="col-lg-6">
            <label class="form-label">اسم المقرر</label>
            <input class="form-control" name="course_name" value="{val('course_name')}" {readonly}>
          </div>
          <div class="col-lg-3">
            <label class="form-label">صفحات المقرر (المطلوب)</label>
            <input class="form-control" type="number" name="pages_required" value="{val('pages_required', 0)}" {readonly}>
          </div>
          <div class="col-lg-3">
            <label class="form-label">الصفحات المقروءة (المنجز)</label>
            <input class="form-control" type="number" name="pages_read" value="{val('pages_read', 0)}" {readonly}>
          </div>
        </div>

        <hr class="my-4">
        <label class="form-label">أعمال ذات صلة بالمقرر</label>
        <div class="row g-3">
          <div class="col-lg-6"><input class="form-control" name="related_1" value="{val('related_1')}" placeholder="1) ..." {readonly}></div>
          <div class="col-lg-6"><input class="form-control" name="related_2" value="{val('related_2')}" placeholder="2) ..." {readonly}></div>
          <div class="col-lg-6"><input class="form-control" name="related_3" value="{val('related_3')}" placeholder="3) ..." {readonly}></div>
          <div class="col-lg-6"><input class="form-control" name="related_4" value="{val('related_4')}" placeholder="4) ..." {readonly}></div>
        </div>

        <hr class="my-4">
        <h6 class="section-title mb-2">جانب التلقي (4 دروس)</h6>
        {lesson_row(1, existing)}
        {lesson_row(2, existing)}
        {lesson_row(3, existing)}
        {lesson_row(4, existing)}
      </div>

      <div class="card p-4 mb-3">
        <h5 class="section-title mb-3">الأداء الدعوي</h5>
        <div class="row g-3">
          <div class="col-lg-2 col-6"><label class="form-label">الخطب</label><input class="form-control" type="number" name="khutbah" value="{val('khutbah',0)}" {readonly}></div>
          <div class="col-lg-2 col-6"><label class="form-label">المحاضرات</label><input class="form-control" type="number" name="lecture" value="{val('lecture',0)}" {readonly}></div>
          <div class="col-lg-2 col-6"><label class="form-label">الندوات</label><input class="form-control" type="number" name="seminar" value="{val('seminar',0)}" {readonly}></div>
          <div class="col-lg-2 col-6"><label class="form-label">الدروس</label><input class="form-control" type="number" name="dars" value="{val('dars',0)}" {readonly}></div>
          <div class="col-lg-2 col-6"><label class="form-label">المواعظ</label><input class="form-control" type="number" name="mawaiz" value="{val('mawaiz',0)}" {readonly}></div>
          <div class="col-lg-2 col-6"><label class="form-label">الخواطر</label><input class="form-control" type="number" name="khatirah" value="{val('khatirah',0)}" {readonly}></div>
        </div>

        <hr class="my-4">
        <label class="form-label">بحث/أوراق (كل عنوان في سطر)</label>
        <textarea class="form-control" rows="4" name="research_titles" {readonly}>{val('research_titles')}</textarea>

        <hr class="my-4">
        <div class="row g-3">
          <div class="col-lg-8">
            <label class="form-label">القناة - نوع المحتوى</label>
            <input class="form-control" name="channel_type" value="{val('channel_type')}" {readonly}>
          </div>
          <div class="col-lg-4">
            <label class="form-label">عدد القناة</label>
            <input class="form-control" type="number" name="channel_count" value="{val('channel_count',0)}" {readonly}>
          </div>
        </div>

        <hr class="my-4">
        <div class="row g-3">
          <div class="col-lg-4">
            <label class="form-label">نشر في مجلة؟</label>
            <select class="form-select" name="magazine_published" {disabled}>
              <option value="0" {"selected" if str(val('magazine_published',0))=="0" else ""}>لا</option>
              <option value="1" {"selected" if str(val('magazine_published',0))=="1" else ""}>نعم</option>
            </select>
          </div>
          <div class="col-lg-4">
            <label class="form-label">عنوان الورقة (المجلة)</label>
            <input class="form-control" name="magazine_title" value="{val('magazine_title')}" {readonly}>
          </div>
          <div class="col-lg-4">
            <label class="form-label">اسم المجلة</label>
            <input class="form-control" name="magazine_name" value="{val('magazine_name')}" {readonly}>
          </div>
        </div>

        <hr class="my-4">
        <div class="row g-3">
          <div class="col-lg-4"><label class="form-label">اسم المؤتمر</label><input class="form-control" name="conference_name" value="{val('conference_name')}" {readonly}></div>
          <div class="col-lg-4"><label class="form-label">عنوان الورقة</label><input class="form-control" name="conference_paper_title" value="{val('conference_paper_title')}" {readonly}></div>
          <div class="col-lg-4"><label class="form-label">نوع المشاركة</label><input class="form-control" name="conference_role" value="{val('conference_role')}" {readonly}></div>
        </div>

        <hr class="my-4">
        <div class="row g-3">
          <div class="col-lg-4"><label class="form-label">درس عائلي</label><input class="form-control" type="number" name="family_lesson" value="{val('family_lesson',0)}" {readonly}></div>
          <div class="col-lg-4"><label class="form-label">توجيه فردي</label><input class="form-control" type="number" name="individual_guidance" value="{val('individual_guidance',0)}" {readonly}></div>
          <div class="col-lg-4"><label class="form-label">منشورات/حالات</label><input class="form-control" type="number" name="posts" value="{val('posts',0)}" {readonly}></div>
        </div>

        <hr class="my-4">
        <label class="form-label">أخرى (كل سطر عنصر)</label>
        <textarea class="form-control" rows="3" name="others" {readonly}>{val('others')}</textarea>

        <label class="form-label mt-3">ملاحظات</label>
        <textarea class="form-control" rows="2" name="notes" {readonly}>{val('notes')}</textarea>
      </div>

      <div class="d-flex gap-2 justify-content-end no-print">
        <button class="btn btn-primary btn-lg" {disabled}>حفظ التقرير</button>
      </div>
    </form>
    """
    return render_page("نموذج التقرير", body, nav_right=student_nav())

@app.route("/submit", methods=["POST"])
@login_required
def submit():
    sid = session["student_id"]
    year = clamp_int(request.form.get("year"), now_local().year)
    month = clamp_int(request.form.get("month"), now_local().month)

    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM reports WHERE student_id=? AND year=? AND month=?", (sid, year, month))
    existing = cur.fetchone()

    if existing:
        updated_at = (existing["updated_at"] or existing["created_at"] or "")
        if updated_at and updated_at.split(" ")[0].strip() != today_str():
            conn.close()
            return redirect(f"/view/{year}/{month}")

    f = request.form

    pages_required = clamp_int(f.get("pages_required"), 0)
    pages_read = clamp_int(f.get("pages_read"), 0)

    lessons_att = sum([1 if clamp_int(f.get(f"lesson{i}_attended"),0)==1 else 0 for i in [1,2,3,4]])
    related_count = sum([1 if (f.get(k) or "").strip() else 0 for k in ["related_1","related_2","related_3","related_4"]])

    sci = compute_scientific(pages_required, pages_read, lessons_att, related_count)
    daw = compute_dawah(f)

    ts = now_local().strftime("%Y-%m-%d %H:%M:%S")

    data = (
        f.get("course_name"), pages_required, pages_read,
        f.get("related_1"), f.get("related_2"), f.get("related_3"), f.get("related_4"),
        clamp_int(f.get("lesson1_attended"),0), clamp_int(f.get("lesson1_delay"),0),
        clamp_int(f.get("lesson2_attended"),0), clamp_int(f.get("lesson2_delay"),0),
        clamp_int(f.get("lesson3_attended"),0), clamp_int(f.get("lesson3_delay"),0),
        clamp_int(f.get("lesson4_attended"),0), clamp_int(f.get("lesson4_delay"),0),
        clamp_int(f.get("khutbah"),0), clamp_int(f.get("lecture"),0), clamp_int(f.get("seminar"),0),
        clamp_int(f.get("dars"),0), clamp_int(f.get("mawaiz"),0), clamp_int(f.get("khatirah"),0),
        f.get("research_titles"),
        f.get("channel_type"), clamp_int(f.get("channel_count"),0),
        clamp_int(f.get("magazine_published"),0), f.get("magazine_title"), f.get("magazine_name"),
        f.get("conference_name"), f.get("conference_paper_title"), f.get("conference_role"),
        clamp_int(f.get("family_lesson"),0), clamp_int(f.get("individual_guidance"),0), clamp_int(f.get("posts"),0),
        f.get("others"), f.get("notes"),
        sci, daw,
        ts
    )

    if not existing:
        cur.execute("""
        INSERT INTO reports (
          student_id, year, month,
          course_name, pages_required, pages_read,
          related_1, related_2, related_3, related_4,
          lesson1_attended, lesson1_delay, lesson2_attended, lesson2_delay,
          lesson3_attended, lesson3_delay, lesson4_attended, lesson4_delay,
          khutbah, lecture, seminar, dars, mawaiz, khatirah,
          research_titles,
          channel_type, channel_count,
          magazine_published, magazine_title, magazine_name,
          conference_name, conference_paper_title, conference_role,
          family_lesson, individual_guidance, posts,
          others, notes,
          scientific_score, dawah_score,
          created_at, updated_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, (sid, year, month) + data + (ts,))
    else:
        cur.execute("""
        UPDATE reports SET
          course_name=?, pages_required=?, pages_read=?,
          related_1=?, related_2=?, related_3=?, related_4=?,
          lesson1_attended=?, lesson1_delay=?, lesson2_attended=?, lesson2_delay=?,
          lesson3_attended=?, lesson3_delay=?, lesson4_attended=?, lesson4_delay=?,
          khutbah=?, lecture=?, seminar=?, dars=?, mawaiz=?, khatirah=?,
          research_titles=?,
          channel_type=?, channel_count=?,
          magazine_published=?, magazine_title=?, magazine_name=?,
          conference_name=?, conference_paper_title=?, conference_role=?,
          family_lesson=?, individual_guidance=?, posts=?,
          others=?, notes=?,
          scientific_score=?, dawah_score=?,
          updated_at=?
        WHERE student_id=? AND year=? AND month=?
        """, data + (sid, year, month))

    conn.commit()
    conn.close()
    return redirect(f"/view/{year}/{month}")

@app.route("/view/<int:year>/<int:month>")
@login_required
def view_report(year, month):
    sid = session["student_id"]
    name = session.get("student_name","")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM reports WHERE student_id=? AND year=? AND month=?", (sid, year, month))
    r = cur.fetchone()
    conn.close()

    if not r:
        body = f"""
        <div class="card p-4">
          <div class="alert alert-warning mb-0">لا يوجد تقرير لهذا الشهر بعد.</div>
          <div class="mt-3">
            <a class="btn btn-primary" href="/report?year={year}&month={month}">كتابة التقرير</a>
            <a class="btn btn-outline-secondary" href="/dashboard">رجوع</a>
          </div>
        </div>
        """
        return render_page("عرض التقرير", body, nav_right=student_nav())

    sci = float(r["scientific_score"] or 0)
    daw = float(r["dawah_score"] or 0)

    body = f"""
    <div class="print-wrap">
      <div class="d-flex justify-content-between align-items-center no-print mb-3">
        <a class="btn btn-outline-secondary" href="/report?year={year}&month={month}">عودة للنموذج</a>
        <button class="btn btn-primary" onclick="window.print()">طباعة / حفظ PDF</button>
      </div>

      <div class="mb-3">
        <div class="badge badge-soft">تقرير</div>
        <h3 class="section-title mb-0">{name}</h3>
        <div class="small-muted">{month_name_ar(month)} {year}</div>
        <div class="small-muted">آخر تحديث: <b>{r["updated_at"] or r["created_at"]}</b></div>
      </div>

      <div class="row g-3">
        <div class="col-lg-6">
          <div class="card p-4">
            <h5 class="section-title">العلمي</h5>
            <div class="small-muted">الدرجة: <b>{sci}</b> — التقدير: <b>{grade(sci)}</b></div>
          </div>
        </div>
        <div class="col-lg-6">
          <div class="card p-4">
            <h5 class="section-title">الدعوي</h5>
            <div class="small-muted">المجموع: <b>{daw}</b> (قد يتجاوز 100) — التقدير (على 100): <b>{grade(min(100.0, daw))}</b></div>
          </div>
        </div>
      </div>

      <div class="mt-3 small-muted">لحفظ PDF من الجوال: طباعة ثم Save as PDF.</div>
    </div>
    """
    return render_page("عرض التقرير", body, nav_right=student_nav())

@app.route("/admin", methods=["GET","POST"])
def admin_login():
    msg = ""
    if request.method == "POST":
        code = (request.form.get("code") or "").strip()
        if code == ADMIN_CODE:
            session.clear()
            session["is_admin"] = True
            return redirect(url_for("admin_dashboard"))
        msg = "❌ كود الإدارة غير صحيح"
    body = f"""
    <div class="row justify-content-center">
      <div class="col-lg-5">
        <div class="card p-4">
          <h4 class="section-title mb-1">دخول الإدارة</h4>
          {f'<div class="alert alert-danger py-2">{msg}</div>' if msg else ''}
          <form method="post">
            <label class="form-label">كود الإدارة</label>
            <input class="form-control form-control-lg" name="code" required>
            <button class="btn btn-dark btn-lg w-100 mt-3">دخول</button>
          </form>
        </div>
      </div>
    </div>
    """
    return render_page("دخول الإدارة", body)

@app.route("/admin/logout")
def admin_logout():
    session.clear()
    return redirect(url_for("admin_login"))

@app.route("/admin/dashboard")
@admin_required
def admin_dashboard():
    y = clamp_int(request.args.get("year"), now_local().year)
    m = clamp_int(request.args.get("month"), now_local().month)

    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
      SELECT r.*, s.name AS student_name, s.code AS student_code
      FROM reports r JOIN students s ON s.id=r.student_id
      WHERE r.year=? AND r.month=?
      ORDER BY s.id ASC
    """, (y,m))
    rows = cur.fetchall()
    conn.close()

    trs = ""
    for r in rows:
        sci = float(r["scientific_score"] or 0)
        daw = float(r["dawah_score"] or 0)
        trs += f"""
        <tr>
          <td>{r["student_id"]}</td>
          <td>{r["student_name"]}</td>
          <td>{r["student_code"]}</td>
          <td>{sci}</td>
          <td>{grade(sci)}</td>
          <td>{daw}</td>
          <td>{grade(min(100.0,daw))}</td>
        </tr>
        """

    body = f"""
    <div class="card p-4 mb-3">
      <div class="d-flex justify-content-between flex-wrap gap-2 align-items-center">
        <div>
          <div class="badge badge-soft">إدارة</div>
          <h4 class="section-title mb-0">لوحة التقارير</h4>
          <div class="small-muted">الشهر: {month_name_ar(m)} {y}</div>
        </div>
        <form class="d-flex gap-2" method="get">
          <input class="form-control" style="max-width:140px" type="number" name="year" value="{y}">
          <input class="form-control" style="max-width:140px" type="number" name="month" value="{m}">
          <button class="btn btn-dark">عرض</button>
          <a class="btn btn-outline-success" href="/admin/export_excel?year={y}&month={m}">تصدير Excel</a>
        </form>
      </div>
    </div>

    <div class="card p-3">
      <div class="table-responsive">
        <table class="table align-middle mb-0">
          <thead>
            <tr>
              <th>#</th><th>الاسم</th><th>الكود</th>
              <th>العلمي</th><th>تقدير</th>
              <th>الدعوي</th><th>تقدير (على 100)</th>
            </tr>
          </thead>
          <tbody>{trs or '<tr><td colspan="7" class="small-muted">لا توجد تقارير بعد.</td></tr>'}</tbody>
        </table>
      </div>
    </div>
    """
    return render_page("لوحة الإدارة", body, nav_right=admin_nav())

@app.route("/admin/export_excel")
@admin_required
def admin_export_excel():
    y = clamp_int(request.args.get("year"), now_local().year)
    m = clamp_int(request.args.get("month"), now_local().month)

    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
      SELECT r.*, s.name AS student_name, s.code AS student_code
      FROM reports r JOIN students s ON s.id=r.student_id
      WHERE r.year=? AND r.month=?
      ORDER BY s.id ASC
    """, (y,m))
    rows = cur.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = f"{y}-{m:02d}"

    headers = ["ID","الاسم","الكود","السنة","الشهر","العلمي","تقدير العلمي","الدعوي","تقدير الدعوي","آخر تحديث"]
    ws.append(headers)

    for r in rows:
        sci = float(r["scientific_score"] or 0)
        daw = float(r["dawah_score"] or 0)
        ws.append([
            r["student_id"], r["student_name"], r["student_code"], r["year"], r["month"],
            sci, grade(sci),
            daw, grade(min(100.0, daw)),
            r["updated_at"] or r["created_at"]
        ])

    for col in range(1, len(headers)+1):
        ws.column_dimensions[get_column_letter(col)].width = 18

    filename = f"reports_{y}_{m:02d}.xlsx"
    wb.save(filename)
    return send_file(filename, as_attachment=True)

if __name__ == "__main__":
    import os
    init_db()
    port = int(os.environ.get("PORT", 8000))
    app.run(host="0.0.0.0", port=port)
