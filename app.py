# -*- coding: utf-8 -*-
"""海招人才库。"""
import math
import os
import re
import secrets
import sqlite3
import threading
from datetime import datetime
from functools import wraps

from flask import (
    Flask, abort, flash, g, redirect, render_template, request, send_file, session, url_for,
)
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "talent.db")
RESUME_DIR = r"C:\Users\DELL\Desktop\全部简历"
PREVIEW_DIR = os.path.join(BASE_DIR, "resume_preview")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
PHOTO_DIR = os.path.join(BASE_DIR, "photos")
PAGE_SIZE = 10
ALLOWED_ATTACHMENTS = {".pdf", ".doc", ".docx", ".png", ".jpg", ".jpeg"}

def app_secret():
    path = os.path.join(BASE_DIR, ".secret_key")
    if os.path.isfile(path):
        with open(path, encoding="utf-8") as handle:
            key = handle.read().strip()
            if key:
                return key
    key = secrets.token_hex(32)
    with open(path, "w", encoding="utf-8") as handle:
        handle.write(key)
    return key


app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1)
app.config["SECRET_KEY"] = app_secret()
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.config["JSON_AS_ASCII"] = False
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024

FIELDS = [
    ("name", "姓名"),
    ("gender", "性别"),
    ("age", "年龄"),
    ("birth_date", "出生年月"),
    ("phd_graduation", "博士毕业时间"),
    ("phd_school", "博士毕业学校"),
    ("research_direction", "研究方向"),
    ("work_status", "目前工作状态或近期工作情况"),
    ("contact", "联系方式"),
    ("email", "邮箱"),
    ("category", "类别"),
    ("research_summary", "科研情况（第一作者）"),
]


SCHOOL_ALIASES = (
    ("香港大学", "香港大学"),
    ("The University of Hong Kong", "香港大学"),
    ("University of Hong Kong", "香港大学"),
    ("香港中文大学", "香港中文大学"),
    ("The Chinese University of Hong Kong", "香港中文大学"),
    ("悉尼大学", "悉尼大学"),
    ("The University of Sydney", "悉尼大学"),
    ("University of Sydney", "悉尼大学"),
    ("剑桥大学", "剑桥大学"),
    ("University of Cambridge", "剑桥大学"),
    ("伦敦大学学院", "伦敦大学学院"),
    ("University College London", "伦敦大学学院"),
    ("首尔国立大学", "首尔国立大学"),
    ("首尔大学", "首尔国立大学"),
    ("Seoul National University", "首尔国立大学"),
    ("墨尔本大学", "墨尔本大学"),
    ("The University of Melbourne", "墨尔本大学"),
    ("昆士兰大学", "昆士兰大学"),
    ("The University of Queensland", "昆士兰大学"),
    ("新南威尔士大学", "新南威尔士大学"),
    ("University of New South Wales", "新南威尔士大学"),
    ("新加坡国立大学", "新加坡国立大学"),
    ("National University of Singapore", "新加坡国立大学"),
    ("成均馆大学", "成均馆大学"),
    ("Sungkyunkwan University", "成均馆大学"),
    ("延世大学", "延世大学"),
    ("Yonsei University", "延世大学"),
    ("梨花女子大学", "梨花女子大学"),
    ("Ewha Womans University", "梨花女子大学"),
    ("卧龙岗大学", "卧龙岗大学"),
    ("University of Wollongong", "卧龙岗大学"),
    ("曼彻斯特大学", "曼彻斯特大学"),
    ("University of Manchester", "曼彻斯特大学"),
    ("埃塞克斯大学", "埃塞克斯大学"),
    ("University of Essex", "埃塞克斯大学"),
    ("圣母大学", "圣母大学"),
    ("University of Notre Dame", "圣母大学"),
    ("科廷大学", "科廷大学"),
    ("Curtin University", "科廷大学"),
    ("兰卡斯特大学", "兰卡斯特大学"),
    ("Lancaster University", "兰卡斯特大学"),
    ("巴黎科学艺术人文大学", "巴黎科学艺术人文大学"),
    ("PSL University", "巴黎科学艺术人文大学"),
    ("苏黎世联邦理工大学", "苏黎世联邦理工大学"),
    ("ETH Zurich", "苏黎世联邦理工大学"),
    ("Swiss Federal Institute of Technology, Zurich", "苏黎世联邦理工大学"),
    ("中国石油大学（北京）", "中国石油大学（北京）"),
    ("China University of Petroleum (Beijing)", "中国石油大学（北京）"),
    ("中国科学院大学", "中国科学院大学"),
    ("University of Chinese Academy of Sciences", "中国科学院大学"),
    ("郑州大学", "郑州大学"),
    ("Zhengzhou University", "郑州大学"),
    ("兰州大学", "兰州大学"),
    ("重庆医科大学", "重庆医科大学"),
    ("西安交通大学", "西安交通大学"),
)


def school_key(name):
    text = (name or "").strip().lower().replace("’", "'")
    text = re.sub(r"^the\s+", "", text)
    text = re.sub(r"[（()）]", " ", text)
    text = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


SCHOOL_ZH = {school_key(alias): label for alias, label in SCHOOL_ALIASES}
CANONICAL_SCHOOLS = {label.casefold() for label in SCHOOL_ZH.values()}


def school_zh(name):
    text = (name or "").strip()
    if not text:
        return ""
    return SCHOOL_ZH.get(school_key(text), text)


def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def get_db():
    if "db" not in g:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        g.db = conn
    return g.db


@app.after_request
def force_utf8(response):
    content_type = response.headers.get("Content-Type", "")
    if content_type.startswith("text/") and "charset" not in content_type.lower():
        response.headers["Content-Type"] = content_type + "; charset=utf-8"
    return response


@app.teardown_appcontext
def close_db(_exc):
    conn = g.pop("db", None)
    if conn is not None:
        conn.close()


def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('admin', 'user')),
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS resumes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER UNIQUE,
            name TEXT NOT NULL,
            gender TEXT DEFAULT '',
            age TEXT DEFAULT '',
            birth_date TEXT DEFAULT '',
            phd_graduation TEXT DEFAULT '',
            phd_school TEXT DEFAULT '',
            research_direction TEXT DEFAULT '',
            work_status TEXT DEFAULT '',
            contact TEXT DEFAULT '',
            email TEXT DEFAULT '',
            research_summary TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );
        """
    )
    columns = {item[1] for item in conn.execute("PRAGMA table_info(resumes)")}
    if "attachment" not in columns:
        conn.execute("ALTER TABLE resumes ADD COLUMN attachment TEXT DEFAULT ''")
    if "attachment_name" not in columns:
        conn.execute("ALTER TABLE resumes ADD COLUMN attachment_name TEXT DEFAULT ''")
    if "listed_at" not in columns:
        conn.execute("ALTER TABLE resumes ADD COLUMN listed_at TEXT DEFAULT ''")
        conn.execute("UPDATE resumes SET listed_at = updated_at WHERE listed_at IS NULL OR listed_at = ''")
        conn.execute(
            "UPDATE resumes SET listed_at = ? WHERE id = ? AND name = ?",
            ("2026-12-01 16:41", 1279, "Zhongyang Guan"),
        )
    if "category" not in columns:
        conn.execute("ALTER TABLE resumes ADD COLUMN category TEXT DEFAULT ''")
    if "photo" not in columns:
        conn.execute("ALTER TABLE resumes ADD COLUMN photo TEXT DEFAULT ''")
    conn.execute(
        "UPDATE resumes SET category = '医学' WHERE user_id IS NULL AND (category IS NULL OR category = '')"
    )
    conn.execute("DROP TABLE IF EXISTS sms_codes")
    conn.execute("DROP INDEX IF EXISTS users_phone")
    user_columns = {item[1] for item in conn.execute("PRAGMA table_info(users)")}
    if "phone" in user_columns:
        conn.execute("ALTER TABLE users DROP COLUMN phone")
    row = conn.execute("SELECT id FROM users WHERE username = ?", ("admin",)).fetchone()
    if row is None:
        conn.execute(
            "INSERT INTO users (username, password_hash, role, created_at) VALUES (?, ?, 'admin', ?)",
            ("admin", generate_password_hash("admin123"), now_text()),
        )
    conn.commit()
    conn.close()


def login_required(role=None):
    def decorator(view):
        @wraps(view)
        def wrapped(*args, **kwargs):
            if not session.get("user_id"):
                flash("请先登录。", "warn")
                return redirect(url_for("login"))
            if role and session.get("role") != role:
                flash("没有访问权限。", "warn")
                return redirect(url_for("home"))
            return view(*args, **kwargs)
        return wrapped
    return decorator


def current_user():
    if not session.get("user_id"):
        return None
    return get_db().execute("SELECT * FROM users WHERE id = ?", (session["user_id"],)).fetchone()


def form_payload():
    data = {}
    for key, _label in FIELDS:
        data[key] = (request.form.get(key) or "").strip()
    if not data["name"]:
        return None, "请填写姓名。"
    if data["gender"] and data["gender"] not in ("男", "女"):
        return None, "性别请填写男或女。"
    return data, None


def remember_list(page, q):
    session["admin_page"] = page
    session["admin_q"] = q


def list_url():
    return url_for("admin_list", page=session.get("admin_page", 1), q=session.get("admin_q", ""))


@app.route("/")
def home():
    if session.get("role") == "admin":
        return redirect(url_for("admin_analysis"))
    if session.get("role") == "user":
        return redirect(url_for("user_resume"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        user = get_db().execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
        if user is None or not check_password_hash(user["password_hash"], password):
            flash("账号或密码不正确。", "warn")
        else:
            session.clear()
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session["role"] = user["role"]
            flash("登录成功。", "ok")
            return redirect(url_for("home"))
    return render_template("login.html")


@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        again = request.form.get("password2") or ""
        if len(username) < 2:
            flash("用户名至少 2 个字符。", "warn")
        elif username.lower() == "admin":
            flash("该用户名不可注册。", "warn")
        elif len(password) < 6:
            flash("密码至少 6 位。", "warn")
        elif password != again:
            flash("两次输入的密码不一致。", "warn")
        else:
            try:
                get_db().execute(
                    "INSERT INTO users (username, password_hash, role, created_at) VALUES (?, ?, 'user', ?)",
                    (username, generate_password_hash(password), now_text()),
                )
                get_db().commit()
            except sqlite3.IntegrityError:
                flash("该用户名已存在。", "warn")
            else:
                flash("注册成功，请登录后填写简历信息。", "ok")
                return redirect(url_for("login"))
    return render_template("register.html")


@app.route("/logout")
def logout():
    session.clear()
    flash("已退出登录。", "ok")
    return redirect(url_for("login"))


def own_resume():
    return get_db().execute("SELECT * FROM resumes WHERE user_id = ?", (session["user_id"],)).fetchone()


def read_portrait(upload):
    if upload is None or not (upload.filename or "").strip():
        return None, None
    ext = os.path.splitext(upload.filename)[1].lower()
    if ext not in {".png", ".jpg", ".jpeg"}:
        return None, "照片请上传 JPG 或 PNG。"
    try:
        from io import BytesIO
        from PIL import Image, ImageOps

        image = ImageOps.exif_transpose(Image.open(BytesIO(upload.read())))
        image = image.convert("RGB")
        image.thumbnail((1200, 1600))
    except Exception:
        return None, "这张照片无法打开，请换一张 JPG 或 PNG。"
    return image, None


def write_portrait(image, resume_id):
    os.makedirs(PHOTO_DIR, exist_ok=True)
    filename = f"{resume_id}.jpg"
    path = os.path.join(PHOTO_DIR, filename)
    image.save(path, quality=90)
    return filename


def remove_photo(filename):
    if not filename:
        return
    path = os.path.join(PHOTO_DIR, os.path.basename(filename))
    if os.path.isfile(path) and inside_dir(path, PHOTO_DIR):
        os.remove(path)


def save_attachment(upload, user_id):
    if upload is None or not (upload.filename or "").strip():
        return ("", ""), None
    original = os.path.basename(upload.filename).replace("\\", "").replace("/", "")
    ext = os.path.splitext(original)[1].lower()
    if ext not in ALLOWED_ATTACHMENTS:
        return None, "简历附件请上传 PDF、Word 或图片。"
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    stored = f"{user_id}_{datetime.now().strftime('%Y%m%d%H%M%S')}{ext}"
    upload.save(os.path.join(UPLOAD_DIR, stored))
    return (stored, original), None


def remove_upload(filename):
    if not filename:
        return
    stored = os.path.basename(filename)
    path = os.path.join(UPLOAD_DIR, stored)
    if os.path.isfile(path) and inside_dir(path, UPLOAD_DIR):
        os.remove(path)
    preview = os.path.join(PREVIEW_DIR, stored + ".pdf")
    if os.path.isfile(preview) and inside_dir(preview, PREVIEW_DIR):
        os.remove(preview)


def file_kind(filename):
    ext = os.path.splitext(filename)[1].lower()
    if ext in {".png", ".jpg", ".jpeg"}:
        return "image"
    if ext in {".pdf", ".doc", ".docx"}:
        return "pdf"
    return "other"


@app.route("/resume")
@login_required("user")
def user_resume():
    row = own_resume()
    kind = file_kind(row["attachment"]) if row and row["attachment"] else ""
    return render_template("user_resume.html", resume=row, fields=FIELDS, attachment_kind=kind)


@app.route("/resume/edit", methods=["GET", "POST"])
@login_required("user")
def user_resume_edit():
    db = get_db()
    row = own_resume()
    if request.method == "POST":
        data, error = form_payload()
        saved, file_error = save_attachment(request.files.get("attachment"), session["user_id"])
        portrait, photo_error = read_portrait(request.files.get("photo"))
        if error or file_error or photo_error:
            if saved and saved[0]:
                remove_upload(saved[0])
            flash(error or file_error or photo_error, "warn")
            return render_template("user_form.html", resume=row, form=data or {})
        stored, original = saved
        stamp = now_text()
        if row is None:
            cursor = db.execute(
                """
                INSERT INTO resumes (
                    user_id, name, gender, age, birth_date, phd_graduation, phd_school,
                    research_direction, work_status, contact, email, research_summary,
                    attachment, attachment_name, created_at, updated_at, listed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    session["user_id"], data["name"], data["gender"], data["age"],
                    data["birth_date"], data["phd_graduation"], data["phd_school"],
                    data["research_direction"], data["work_status"], data["contact"],
                    data["email"], data["research_summary"], stored, original, stamp, stamp, stamp,
                ),
            )
            resume_id = cursor.lastrowid
            flash("简历已提交。", "ok")
        else:
            if stored:
                remove_upload(row["attachment"])
            else:
                stored = row["attachment"] or ""
                original = row["attachment_name"] or ""
            db.execute(
                """
                UPDATE resumes SET
                    name=?, gender=?, age=?, birth_date=?, phd_graduation=?, phd_school=?,
                    research_direction=?, work_status=?, contact=?, email=?, research_summary=?,
                    attachment=?, attachment_name=?, updated_at=?
                WHERE user_id=?
                """,
                (
                    data["name"], data["gender"], data["age"], data["birth_date"],
                    data["phd_graduation"], data["phd_school"], data["research_direction"],
                    data["work_status"], data["contact"], data["email"], data["research_summary"],
                    stored, original, stamp, session["user_id"],
                ),
            )
            resume_id = row["id"]
            flash("简历已更新。", "ok")
        if portrait is not None:
            filename = write_portrait(portrait, resume_id)
            db.execute("UPDATE resumes SET photo = ? WHERE id = ?", (filename, resume_id))
        db.commit()
        return redirect(url_for("user_resume"))
    return render_template("user_form.html", resume=row, form=None)


@app.route("/resume/photo")
@login_required("user")
def user_resume_photo():
    row = own_resume()
    if row is None or not row["photo"]:
        abort(404)
    path = os.path.join(PHOTO_DIR, os.path.basename(row["photo"]))
    if not inside_dir(path, PHOTO_DIR) or not os.path.isfile(path):
        abort(404)
    return send_file(path, mimetype="image/jpeg", conditional=True)


@app.route("/resume/file")
@login_required("user")
def user_resume_file():
    row = own_resume()
    if row is None or not row["attachment"]:
        abort(404)
    return send_stored(row["attachment"])


@app.route("/account", methods=["GET", "POST"])
@login_required("user")
def user_account():
    user = current_user()
    if request.method == "POST":
        username, _password, _again, _role = read_user_form()
        error = validate_account(username, "", "", require_password=False, user_id=user["id"])
        if error:
            flash(error, "warn")
        else:
            get_db().execute("UPDATE users SET username = ? WHERE id = ?", (username, user["id"]))
            get_db().commit()
            session["username"] = username
            flash("账号信息已更新。", "ok")
            return redirect(url_for("user_account"))
    return render_template("user_account.html", user=user)


@app.route("/account/password", methods=["POST"])
@login_required("user")
def user_account_password():
    error = change_password(session["user_id"])
    if error:
        flash(error, "warn")
        return redirect(url_for("user_account", password=1))
    flash("密码已修改。", "ok")
    return redirect(url_for("user_account"))


@app.route("/admin")
@login_required("admin")
def admin_list():
    q = (request.args.get("q") or "").strip()
    needle = q.casefold()
    db = get_db()
    everyone = db.execute(
        "SELECT * FROM resumes ORDER BY listed_at DESC, id DESC"
    ).fetchall()
    total = len(everyone)

    def matches(row):
        if not needle:
            return True
        values = (
            row["name"], row["gender"], row["research_direction"], row["work_status"],
            row["email"], row["contact"], row["research_summary"], row["category"],
        )
        if any(needle in (value or "").casefold() for value in values):
            return True
        raw = row["phd_school"] or ""
        label = school_zh(raw)
        if needle == label.casefold() or needle == raw.casefold():
            return True
        key = school_key(q)
        if key and key == school_key(raw):
            return True
        if needle in CANONICAL_SCHOOLS or key in SCHOOL_ZH:
            return False
        return needle in raw.casefold() or needle in label.casefold()

    found = [row for row in everyone if matches(row)]
    matched = len(found)
    pages = max(1, (matched + PAGE_SIZE - 1) // PAGE_SIZE)
    page = request.args.get("page", 1, type=int) or 1
    if page < 1:
        page = 1
    if page > pages:
        page = pages
    remember_list(page, q)
    start = (page - 1) * PAGE_SIZE
    rows = []
    for row in found[start:start + PAGE_SIZE]:
        item = dict(row)
        item["school_label"] = school_zh(row["phd_school"])
        rows.append(item)
    return render_template(
        "admin_list.html",
        rows=rows,
        q=q,
        total=total,
        matched=matched,
        shown=len(rows),
        page=page,
        pages=pages,
    )


def read_user_form():
    username = (request.form.get("username") or "").strip()
    password = request.form.get("password") or ""
    again = request.form.get("password2") or ""
    role = request.form.get("role") or "user"
    if role not in ("admin", "user"):
        role = "user"
    return username, password, again, role


def change_password(user_id):
    password = request.form.get("password") or ""
    again = request.form.get("password2") or ""
    if len(password) < 6:
        return "密码至少 6 位。"
    if password != again:
        return "两次输入的密码不一致。"
    get_db().execute(
        "UPDATE users SET password_hash = ? WHERE id = ?",
        (generate_password_hash(password), user_id),
    )
    get_db().commit()
    return None


def validate_account(username, password, again, *, require_password, user_id=None):
    if len(username) < 2:
        return "用户名至少 2 个字符。"
    if require_password and not password:
        return "请填写密码。"
    if password and len(password) < 6:
        return "密码至少 6 位。"
    if password != again:
        return "两次输入的密码不一致。"
    existing = get_db().execute("SELECT id FROM users WHERE username = ?", (username,)).fetchone()
    if existing is not None and existing["id"] != user_id:
        return "该用户名已存在。"
    return None


def admin_total():
    return get_db().execute("SELECT COUNT(*) AS n FROM users WHERE role = 'admin'").fetchone()["n"]


FIELD_RULES = (
    ("人工智能与信息技术", ("人工智能", "机器学习", "大数据", "计算机", "软件", "算法", "深度学习", "智能", "人机")),
    ("生命科学与医学", ("生物", "生化", "医学", "临床", "免疫", "基因", "细胞", "肿瘤", "健康", "护理", "病", "病毒", "外科", "脑", "眼", "毒理", "昆虫", "植物", "心脏", "代谢", "核酸")),
    ("药学与化学", ("药物", "药学", "制药", "药剂", "药理", "化学", "催化", "化工", "电池", "光伏", "光电", "纳米", "传感", "发光")),
    ("材料", ("材料",)),
    ("工程与环境", ("工程", "机械", "电气", "电子", "通信", "机器人", "能源", "环境", "污水", "水处理", "光学", "管道")),
    ("数理", ("物理", "数学", "统计", "概率", "量子", "拓扑")),
    ("管理与人文社科", ("管理", "经济", "教育", "社会", "法学", "法律", "语言", "建筑", "设计", "金融", "会计", "营销", "市场", "零售", "消费者", "期权", "传播", "逻辑", "文学", "音乐", "体育")),
)


def classify_field(text):
    text = text or ""
    for name, keys in FIELD_RULES:
        if any(key in text for key in keys):
            return name
    return "其他" if text.strip() else "未填写"


def age_band(value):
    digits = "".join(ch for ch in (value or "") if ch.isdigit())
    if not digits:
        return "未填写"
    age = int(digits)
    if age <= 25:
        return "25岁及以下"
    if age <= 30:
        return "26–30岁"
    if age <= 35:
        return "31–35岁"
    if age <= 40:
        return "36–40岁"
    return "41岁及以上"


CHART_COLORS = (
    "#1a6fd4",
    "#3d8ee0",
    "#5aa6ea",
    "#7dbcf0",
    "#9dcef5",
    "#b7d7f6",
    "#8aa4c4",
    "#d5e6f5",
)
GENDER_COLORS = {"男": "#1a6fd4", "女": "#7dbcf0", "未填写": "#d5e4f2"}


def as_bars(pairs, limit=None, keep_zero=False):
    items = [(name, count) for name, count in pairs if count or keep_zero]
    rest = 0
    if limit and len(items) > limit:
        rest = sum(count for _, count in items[limit:])
        items = items[:limit]
    total = sum(count for _, count in items) + rest
    widest = max([count for _, count in items] or [1])
    rows = [
        {
            "name": name,
            "count": count,
            "share": round(count * 100 / total, 1) if total else 0,
            "width": max(round(count * 100 / widest), 2) if count else 0,
        }
        for name, count in items
    ]
    return rows, rest


def _point(cx, cy, radius, angle):
    rad = math.radians(angle - 90)
    return cx + radius * math.cos(rad), cy + radius * math.sin(rad)


def add_slices(rows, colors, inner=58, outer=96, cx=110, cy=110):
    total = sum(row["count"] for row in rows) or 1
    angle = 0.0
    painted = []
    for index, row in enumerate(rows):
        sweep = row["count"] / total * 360
        color = colors[row["name"]] if isinstance(colors, dict) else colors[index % len(colors)]
        item = dict(row)
        item["color"] = color
        item["path"] = ""
        if sweep >= 359.99:
            if inner:
                item["path"] = (
                    f"M {cx} {cy - outer:.2f} "
                    f"A {outer} {outer} 0 1 1 {cx - 0.01:.2f} {cy - outer:.2f} "
                    f"L {cx - 0.01:.2f} {cy - inner:.2f} "
                    f"A {inner} {inner} 0 1 0 {cx} {cy - inner:.2f} Z"
                )
            else:
                item["path"] = (
                    f"M {cx} {cy - outer:.2f} "
                    f"A {outer} {outer} 0 1 1 {cx - 0.01:.2f} {cy - outer:.2f} Z"
                )
        elif sweep > 0:
            ox1, oy1 = _point(cx, cy, outer, angle)
            ox2, oy2 = _point(cx, cy, outer, angle + sweep)
            large = 1 if sweep > 180 else 0
            if inner:
                ix1, iy1 = _point(cx, cy, inner, angle)
                ix2, iy2 = _point(cx, cy, inner, angle + sweep)
                item["path"] = (
                    f"M {ox1:.2f} {oy1:.2f} "
                    f"A {outer} {outer} 0 {large} 1 {ox2:.2f} {oy2:.2f} "
                    f"L {ix2:.2f} {iy2:.2f} "
                    f"A {inner} {inner} 0 {large} 0 {ix1:.2f} {iy1:.2f} Z"
                )
            else:
                item["path"] = (
                    f"M {cx} {cy} L {ox1:.2f} {oy1:.2f} "
                    f"A {outer} {outer} 0 {large} 1 {ox2:.2f} {oy2:.2f} Z"
                )
        painted.append(item)
        angle += sweep
    return painted


def area_series(rows, width=520, height=188):
    top, bottom, left = 22, 132, 28
    right = width - 18
    peak = max([row["count"] for row in rows] or [1]) or 1
    span = max(len(rows) - 1, 1)
    dots = []
    for index, row in enumerate(rows):
        x = left + (right - left) * index / span
        y = bottom - (bottom - top) * row["count"] / peak
        dots.append({**row, "x": round(x, 1), "y": round(y, 1)})
    line = " ".join(f"{dot['x']},{dot['y']}" for dot in dots)
    area = ""
    if dots:
        area = f"{dots[0]['x']},{bottom} {line} {dots[-1]['x']},{bottom}"
    return {
        "width": width,
        "height": height,
        "area": area,
        "line": line,
        "dots": dots,
        "baseline": bottom,
        "peak": peak,
        "mid": round(peak / 2),
    }


def build_analysis():
    rows = get_db().execute(
        "SELECT gender, age, phd_school, research_direction, user_id, category FROM resumes"
    ).fetchall()
    schools = {}
    fields = {}
    genders = {}
    ages = {}
    school_names = set()
    linked = 0
    for row in rows:
        school = school_zh(row["phd_school"]) or "未填写"
        if school != "未填写":
            school_names.add(school)
        schools[school] = schools.get(school, 0) + 1
        if (row["category"] or "") == "医药交叉类":
            field = "医药交叉类"
        else:
            field = classify_field(row["research_direction"])
        fields[field] = fields.get(field, 0) + 1
        gender = row["gender"] if row["gender"] in ("男", "女") else "未填写"
        genders[gender] = genders.get(gender, 0) + 1
        band = age_band(row["age"])
        ages[band] = ages.get(band, 0) + 1
        if row["user_id"]:
            linked += 1
    age_order = ["25岁及以下", "26–30岁", "31–35岁", "36–40岁", "41岁及以上", "未填写"]
    gender_order = ["男", "女", "未填写"]
    fields, _fields_rest = as_bars(sorted(fields.items(), key=lambda item: (-item[1], item[0])))
    schools, school_rest = as_bars(sorted(schools.items(), key=lambda item: (-item[1], item[0])), 10)
    genders, _gender_rest = as_bars(
        [(name, genders.get(name, 0)) for name in gender_order], keep_zero=True
    )
    ages, _age_rest = as_bars([(name, ages.get(name, 0)) for name in age_order], keep_zero=True)
    gender_map = {item["name"]: item["count"] for item in genders}
    return {
        "total": len(rows),
        "schools_n": len(school_names),
        "male": gender_map.get("男", 0),
        "female": gender_map.get("女", 0),
        "linked": linked,
        "school_rest": school_rest,
        "fields": add_slices(fields, CHART_COLORS),
        "schools": schools,
        "genders": add_slices(genders, GENDER_COLORS, inner=0, outer=86),
        "ages": ages,
        "age_chart": area_series(ages),
    }


@app.route("/admin/analysis")
@login_required("admin")
def admin_analysis():
    return render_template("admin_analysis.html", analysis=build_analysis())


@app.route("/admin/users")
@login_required("admin")
def admin_users():
    q = (request.args.get("q") or "").strip()
    sql = """
        SELECT users.id, users.username, users.role, users.created_at,
               resumes.id AS resume_id, resumes.name AS resume_name
        FROM users
        LEFT JOIN resumes ON resumes.user_id = users.id
    """
    params = []
    if q:
        sql += " WHERE users.username LIKE ?"
        params.append(f"%{q}%")
    sql += " ORDER BY users.id"
    rows = get_db().execute(sql, params).fetchall()
    return render_template("admin_users.html", rows=rows, q=q, current_id=session.get("user_id"))


@app.route("/admin/users/new", methods=["GET", "POST"])
@login_required("admin")
def admin_user_new():
    form = {"username": "", "role": "user"}
    if request.method == "POST":
        username, password, again, role = read_user_form()
        form = {"username": username, "role": role}
        error = validate_account(username, password, again, require_password=True)
        if error:
            flash(error, "warn")
        else:
            get_db().execute(
                "INSERT INTO users (username, password_hash, role, created_at) VALUES (?, ?, ?, ?)",
                (username, generate_password_hash(password), role, now_text()),
            )
            get_db().commit()
            flash("用户已新增。", "ok")
            return redirect(url_for("admin_users"))
    return render_template("admin_user_form.html", user=None, form=form)


@app.route("/admin/users/<int:user_id>/edit", methods=["GET", "POST"])
@login_required("admin")
def admin_user_edit(user_id):
    db = get_db()
    user = db.execute(
        """
        SELECT users.id, users.username, users.role, users.created_at,
               resumes.id AS resume_id, resumes.name AS resume_name
        FROM users
        LEFT JOIN resumes ON resumes.user_id = users.id
        WHERE users.id = ?
        """,
        (user_id,),
    ).fetchone()
    if user is None:
        flash("未找到该用户。", "warn")
        return redirect(url_for("admin_users"))
    form = {"username": user["username"], "role": user["role"]}
    if request.method == "POST":
        username, _password, _again, role = read_user_form()
        if user["id"] == session.get("user_id"):
            role = "admin"
        form = {"username": username, "role": role}
        error = validate_account(username, "", "", require_password=False, user_id=user["id"])
        if error is None and user["role"] == "admin" and role != "admin" and admin_total() <= 1:
            error = "至少保留一个管理员。"
        if error:
            flash(error, "warn")
        else:
            db.execute(
                "UPDATE users SET username = ?, role = ? WHERE id = ?",
                (username, role, user["id"]),
            )
            db.commit()
            if user["id"] == session.get("user_id"):
                session["username"] = username
            flash("用户信息已更新。", "ok")
            return redirect(url_for("admin_users"))
    return render_template("admin_user_form.html", user=user, form=form, self_account=user["id"] == session.get("user_id"))


@app.route("/admin/users/<int:user_id>/password", methods=["POST"])
@login_required("admin")
def admin_user_password(user_id):
    user = get_db().execute("SELECT id FROM users WHERE id = ?", (user_id,)).fetchone()
    if user is None:
        flash("未找到该用户。", "warn")
        return redirect(url_for("admin_users"))
    error = change_password(user_id)
    if error:
        flash(error, "warn")
        return redirect(url_for("admin_user_edit", user_id=user_id, password=1))
    flash("密码已修改。", "ok")
    return redirect(url_for("admin_user_edit", user_id=user_id))


def load_managed_user(user_id):
    return get_db().execute(
        "SELECT id, username, role, created_at FROM users WHERE id = ?",
        (user_id,),
    ).fetchone()


def resume_of(user_id):
    return get_db().execute("SELECT * FROM resumes WHERE user_id = ?", (user_id,)).fetchone()


@app.route("/admin/users/<int:user_id>/profile")
@login_required("admin")
def admin_user_profile(user_id):
    user = load_managed_user(user_id)
    if user is None:
        flash("未找到该用户。", "warn")
        return redirect(url_for("admin_users"))
    resume = resume_of(user_id)
    kind = file_kind(resume["attachment"]) if resume and resume["attachment"] else ""
    return render_template(
        "admin_user_profile.html",
        user=user,
        resume=resume,
        fields=FIELDS,
        attachment_kind=kind,
    )


@app.route("/admin/users/<int:user_id>/profile/edit", methods=["GET", "POST"])
@login_required("admin")
def admin_user_profile_edit(user_id):
    db = get_db()
    user = load_managed_user(user_id)
    if user is None:
        flash("未找到该用户。", "warn")
        return redirect(url_for("admin_users"))
    resume = resume_of(user_id)
    if request.method == "POST":
        data, error = form_payload()
        saved, file_error = save_attachment(request.files.get("attachment"), user_id)
        if error or file_error:
            if saved and saved[0]:
                remove_upload(saved[0])
            flash(error or file_error, "warn")
            return render_template("admin_user_profile_form.html", user=user, resume=resume, form=data or {})
        stored, original = saved
        stamp = now_text()
        if resume is None:
            db.execute(
                """
                INSERT INTO resumes (
                    user_id, name, gender, age, birth_date, phd_graduation, phd_school,
                    research_direction, work_status, contact, email, research_summary,
                    attachment, attachment_name, created_at, updated_at, listed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    user_id, data["name"], data["gender"], data["age"], data["birth_date"],
                    data["phd_graduation"], data["phd_school"], data["research_direction"],
                    data["work_status"], data["contact"], data["email"], data["research_summary"],
                    stored, original, stamp, stamp, stamp,
                ),
            )
        else:
            if stored:
                remove_upload(resume["attachment"])
            else:
                stored = resume["attachment"] or ""
                original = resume["attachment_name"] or ""
            db.execute(
                """
                UPDATE resumes SET
                    name=?, gender=?, age=?, birth_date=?, phd_graduation=?, phd_school=?,
                    research_direction=?, work_status=?, contact=?, email=?, research_summary=?,
                    attachment=?, attachment_name=?, updated_at=?
                WHERE user_id=?
                """,
                (
                    data["name"], data["gender"], data["age"], data["birth_date"],
                    data["phd_graduation"], data["phd_school"], data["research_direction"],
                    data["work_status"], data["contact"], data["email"], data["research_summary"],
                    stored, original, stamp, user_id,
                ),
            )
        db.commit()
        flash("个人信息已更新。", "ok")
        return redirect(url_for("admin_user_profile", user_id=user_id))
    return render_template("admin_user_profile_form.html", user=user, resume=resume, form=None)


@app.route("/admin/users/<int:user_id>/delete", methods=["POST"])
@login_required("admin")
def admin_user_delete(user_id):
    db = get_db()
    user = db.execute("SELECT id, role FROM users WHERE id = ?", (user_id,)).fetchone()
    if user is None:
        flash("未找到该用户。", "warn")
    elif user["id"] == session.get("user_id"):
        flash("不能删除当前登录的账号。", "warn")
    elif user["role"] == "admin" and admin_total() <= 1:
        flash("至少保留一个管理员。", "warn")
    else:
        for item in db.execute("SELECT attachment, photo FROM resumes WHERE user_id = ?", (user_id,)):
            remove_upload(item["attachment"])
            remove_photo(item["photo"])
        db.execute("DELETE FROM resumes WHERE user_id = ?", (user_id,))
        db.execute("DELETE FROM users WHERE id = ?", (user_id,))
        db.commit()
        flash("已删除该用户。", "ok")
    return redirect(url_for("admin_users", q=(request.args.get("q") or "").strip()))


def file_index():
    if not hasattr(app, "resume_files"):
        from import_data import DROP, names_for_file, norm
        grouped = {}
        if os.path.isdir(RESUME_DIR):
            for filename in sorted(os.listdir(RESUME_DIR)):
                if filename.lower().endswith(".xlsx"):
                    continue
                display, key = names_for_file(filename)
                if norm(display) in {norm(name) for name in DROP} or norm(key) in {norm(name) for name in DROP}:
                    continue
                grouped.setdefault(norm(display), []).append(filename)
                if key and norm(key) != norm(display):
                    grouped.setdefault(norm(key), []).append(filename)
        app.resume_files = grouped
    return app.resume_files


def files_for(name):
    from import_data import norm
    return file_index().get(norm(name), [])


def inside_dir(path, folder):
    path = os.path.abspath(path)
    folder = os.path.abspath(folder)
    return os.path.commonpath([path, folder]) == folder


_WORD_LOCK = threading.Lock()


def word_to_pdf(source, destination):
    import pythoncom
    import win32com.client

    source = os.path.abspath(source)
    destination = os.path.abspath(destination)
    temporary = destination + ".part"
    pythoncom.CoInitialize()
    word = None
    document = None
    try:
        with _WORD_LOCK:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            document = word.Documents.Open(source, ReadOnly=True, AddToRecentFiles=False)
            document.ExportAsFixedFormat(temporary, 17)
        os.replace(temporary, destination)
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        if os.path.isfile(temporary):
            try:
                os.remove(temporary)
            except OSError:
                pass
        pythoncom.CoUninitialize()


def preview_unavailable():
    page = (
        "<!DOCTYPE html><html><head><meta charset='utf-8'></head><body>"
        "<p style='font-family:Microsoft YaHei,sans-serif;color:#333'>"
        "这份 Word 文件暂时无法在页面中打开。</p></body></html>"
    )
    return page, 200, {"Content-Type": "text/html; charset=utf-8"}


def view_path(filename, folder=None):
    folder = folder or RESUME_DIR
    filename = os.path.basename(filename)
    source = os.path.join(folder, filename)
    if not inside_dir(source, folder) or not os.path.isfile(source):
        abort(404)
    ext = os.path.splitext(filename)[1].lower()
    if ext in {".pdf", ".png", ".jpg", ".jpeg"}:
        return source, ext
    if ext in {".doc", ".docx"}:
        os.makedirs(PREVIEW_DIR, exist_ok=True)
        preview = os.path.join(PREVIEW_DIR, filename + ".pdf")
        if not (os.path.isfile(preview) and os.path.getmtime(preview) >= os.path.getmtime(source)):
            try:
                word_to_pdf(source, preview)
            except Exception:
                app.logger.exception("无法把 Word 简历转成预览：%s", source)
        if os.path.isfile(preview):
            return preview, ".pdf"
        return None, ext
    abort(404)


def send_stored(filename):
    path, ext = view_path(filename, UPLOAD_DIR)
    if path is None:
        return preview_unavailable()
    mime = {
        ".pdf": "application/pdf",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
    }.get(ext, "application/octet-stream")
    return send_file(path, mimetype=mime, conditional=True)


@app.route("/admin/<int:resume_id>")
@login_required("admin")
def admin_detail(resume_id):
    row = get_db().execute("SELECT * FROM resumes WHERE id = ?", (resume_id,)).fetchone()
    page = request.args.get("page", type=int)
    q = request.args.get("q")
    if page is None:
        page = session.get("admin_page") or 1
    if q is None:
        q = session.get("admin_q") or ""
    else:
        q = q.strip()
    if page < 1:
        page = 1
    remember_list(page, q)
    if row is None:
        flash("未找到该简历。", "warn")
        return redirect(list_url())
    originals = []
    if row["attachment"]:
        originals.append({
            "index": -1,
            "name": row["attachment_name"] or row["attachment"],
            "kind": file_kind(row["attachment"]),
            "upload": True,
        })
    for index, filename in enumerate(files_for(row["name"])):
        ext = os.path.splitext(filename)[1].lower()
        if ext in {".png", ".jpg", ".jpeg"}:
            kind = "image"
        elif ext in {".pdf", ".doc", ".docx"}:
            kind = "pdf"
        else:
            kind = "other"
        originals.append({"index": index, "name": filename, "kind": kind, "upload": False})
    return render_template(
        "admin_detail.html", resume=row, fields=FIELDS, originals=originals, back_page=page, back_q=q,
    )


@app.route("/admin/<int:resume_id>/file/<int:file_index>")
@login_required("admin")
def admin_file(resume_id, file_index):
    row = get_db().execute("SELECT name FROM resumes WHERE id = ?", (resume_id,)).fetchone()
    if row is None:
        abort(404)
    names = files_for(row["name"])
    if file_index < 0 or file_index >= len(names):
        abort(404)
    path, ext = view_path(names[file_index])
    if path is None:
        return preview_unavailable()
    mime = {
        ".pdf": "application/pdf",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
    }.get(ext, "application/octet-stream")
    return send_file(path, mimetype=mime, conditional=True)


@app.route("/admin/<int:resume_id>/photo")
@login_required("admin")
def admin_photo(resume_id):
    row = get_db().execute("SELECT photo FROM resumes WHERE id = ?", (resume_id,)).fetchone()
    if row is None or not row["photo"]:
        abort(404)
    path = os.path.join(PHOTO_DIR, os.path.basename(row["photo"]))
    if not inside_dir(path, PHOTO_DIR) or not os.path.isfile(path):
        abort(404)
    return send_file(path, mimetype="image/jpeg", conditional=True)


@app.route("/admin/<int:resume_id>/upload")
@login_required("admin")
def admin_upload(resume_id):
    row = get_db().execute("SELECT attachment FROM resumes WHERE id = ?", (resume_id,)).fetchone()
    if row is None or not row["attachment"]:
        abort(404)
    return send_stored(row["attachment"])


@app.errorhandler(413)
def file_too_large(_error):
    flash("简历附件不能超过 20MB。", "warn")
    return redirect(url_for("user_resume_edit"))


def listen_addresses():
    import socket
    found = []
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = info[4][0]
            if ip.startswith("127.") or ip.startswith("169.254."):
                continue
            if ip not in found:
                found.append(ip)
    except OSError:
        pass
    return found


if __name__ == "__main__":
    init_db()
    print("本机访问 http://127.0.0.1:5050")
    for ip in listen_addresses():
        print(f"同一网络访问 http://{ip}:5050")
    app.run(host="0.0.0.0", port=5050, debug=False)
