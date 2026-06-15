import io
import hmac
import os
import secrets
import sqlite3
from datetime import datetime, timedelta
from functools import wraps
from hashlib import sha256

import qrcode
from flask import (
    Flask,
    flash,
    g,
    make_response,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from openpyxl import Workbook
from werkzeug.security import check_password_hash, generate_password_hash


BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_PATH = os.getenv("DB_PATH", os.path.join(BASE_DIR, "meeting_checkin.db"))
DB_DIR = os.path.dirname(DB_PATH)
if DB_DIR:
    os.makedirs(DB_DIR, exist_ok=True)

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "meeting-checkin-secret")
app.config["ADMIN_USERNAME"] = os.getenv("ADMIN_USERNAME", "admin")
app.config["ADMIN_PASSWORD"] = os.getenv("ADMIN_PASSWORD", "admin123")
app.config["CHECKIN_OPEN_MINUTES_DEFAULT"] = int(os.getenv("CHECKIN_OPEN_MINUTES_DEFAULT", "30"))
app.config["MEETING_DURATION_MINUTES_DEFAULT"] = int(os.getenv("MEETING_DURATION_MINUTES_DEFAULT", "120"))
app.config["DEBUG_CHECKIN_BYPASS_KEY"] = os.getenv("DEBUG_CHECKIN_BYPASS_KEY", "dev-bypass")
app.config["DYNAMIC_QR_INTERVAL_SECONDS"] = int(os.getenv("DYNAMIC_QR_INTERVAL_SECONDS", "10"))
app.config["PENDING_CONFIRM_MINUTES"] = int(os.getenv("PENDING_CONFIRM_MINUTES", "10"))

DEFAULT_CATEGORIES = [
    "轮转主治医师",
    "住院医师",
    "其他人员",
]

DEFAULT_DEPARTMENTS = [
    "瘢痕与创面治疗科",
    "综合整形科",
    "毛发移植中心",
    "妇科",
    "急诊医学中心",
    "颅颌面整形科",
    "脂肪整形科",
    "数字化技术中心",
    "营养科",
    "神经外科",
    "面颈整形科",
    "创伤修复与组织再生科",
    "肥胖与代谢病中心",
    "麻醉科",
    "瘢痕微创治疗中心",
    "会阴整形与性别重塑科",
    "皮肤科",
    "神经内科",
    "放射科",
    "鼻整形再造科",
    "乳腺综合整形科",
    "口腔医学美容中心",
    "肾内科",
    "乳房整形科",
    "外耳整形再造科",
    "激光美容中心",
    "唇腭裂整形科",
    "血管瘤与脉管畸形整...",
    "注射美容中心",
    "耳鼻咽喉科",
    "基本外科",
]


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH, timeout=20)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA journal_mode=WAL")
        g.db.execute("PRAGMA busy_timeout=20000")
        g.db.execute("PRAGMA synchronous=NORMAL")
    return g.db


@app.teardown_appcontext
def close_db(_=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(DB_PATH, timeout=20)
    db.execute("PRAGMA journal_mode=WAL")
    db.execute("PRAGMA busy_timeout=20000")
    db.execute("PRAGMA synchronous=NORMAL")
    cur = db.cursor()
    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS meetings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            location TEXT,
            start_at TEXT NOT NULL,
            checkin_open_minutes INTEGER NOT NULL DEFAULT 10,
            duration_minutes INTEGER NOT NULL DEFAULT 120,
            qr_token TEXT NOT NULL UNIQUE,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS doctors (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            employee_id TEXT NOT NULL UNIQUE,
            department_id INTEGER,
            category_id INTEGER,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS checkins (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            meeting_id INTEGER NOT NULL,
            doctor_id INTEGER NOT NULL,
            checkin_at TEXT NOT NULL,
            UNIQUE (meeting_id, doctor_id),
            FOREIGN KEY (meeting_id) REFERENCES meetings(id),
            FOREIGN KEY (doctor_id) REFERENCES doctors(id)
        );

        CREATE TABLE IF NOT EXISTS admins (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS export_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            admin_id INTEGER NOT NULL,
            query_keyword TEXT NOT NULL,
            row_count INTEGER NOT NULL,
            exported_at TEXT NOT NULL,
            ip_address TEXT,
            user_agent TEXT,
            FOREIGN KEY (admin_id) REFERENCES admins(id)
        );

        CREATE TABLE IF NOT EXISTS pending_checkins (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            meeting_id INTEGER NOT NULL,
            doctor_id INTEGER NOT NULL,
            pending_token TEXT NOT NULL UNIQUE,
            created_at TEXT NOT NULL,
            expires_at TEXT NOT NULL,
            consumed_at TEXT,
            FOREIGN KEY (meeting_id) REFERENCES meetings(id),
            FOREIGN KEY (doctor_id) REFERENCES doctors(id)
        );

        CREATE TABLE IF NOT EXISTS departments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );
        """
    )

    columns = [r[1] for r in cur.execute("PRAGMA table_info(meetings)").fetchall()]
    if "checkin_open_minutes" not in columns:
        cur.execute("ALTER TABLE meetings ADD COLUMN checkin_open_minutes INTEGER NOT NULL DEFAULT 10")
    if "duration_minutes" not in columns:
        cur.execute("ALTER TABLE meetings ADD COLUMN duration_minutes INTEGER NOT NULL DEFAULT 120")

    doctor_columns = [r[1] for r in cur.execute("PRAGMA table_info(doctors)").fetchall()]
    if "department_id" not in doctor_columns:
        cur.execute("ALTER TABLE doctors ADD COLUMN department_id INTEGER")
    if "category_id" not in doctor_columns:
        cur.execute("ALTER TABLE doctors ADD COLUMN category_id INTEGER")

    dep_count = cur.execute("SELECT COUNT(1) FROM departments").fetchone()[0]
    if dep_count == 0:
        now = datetime.now().isoformat(timespec="seconds")
        cur.executemany(
            "INSERT INTO departments (name, is_active, created_at) VALUES (?, 1, ?)",
            [(name, now) for name in DEFAULT_DEPARTMENTS],
        )

    cat_count = cur.execute("SELECT COUNT(1) FROM categories").fetchone()[0]
    if cat_count == 0:
        now = datetime.now().isoformat(timespec="seconds")
        cur.executemany(
            "INSERT INTO categories (name, is_active, created_at) VALUES (?, 1, ?)",
            [(name, now) for name in DEFAULT_CATEGORIES],
        )

    admin_exists = cur.execute(
        "SELECT id FROM admins WHERE username = ?",
        (app.config["ADMIN_USERNAME"],),
    ).fetchone()
    if admin_exists is None:
        now = datetime.now().isoformat(timespec="seconds")
        cur.execute(
            "INSERT INTO admins (username, password_hash, created_at) VALUES (?, ?, ?)",
            (
                app.config["ADMIN_USERNAME"],
                generate_password_hash(app.config["ADMIN_PASSWORD"]),
                now,
            ),
        )

    db.commit()
    db.close()


def parse_meeting_datetime(value):
    try:
        return datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return None


def get_checkin_options(db):
    departments = db.execute(
        "SELECT id, name, is_active FROM departments ORDER BY is_active DESC, name ASC"
    ).fetchall()
    categories = db.execute(
        "SELECT id, name, is_active FROM categories ORDER BY is_active DESC, id ASC"
    ).fetchall()
    active_departments = [d for d in departments if d["is_active"] == 1]
    active_categories = [c for c in categories if c["is_active"] == 1]
    return departments, categories, active_departments, active_categories


def compute_open_at(meeting):
    start_at = parse_meeting_datetime(meeting["start_at"])
    if not start_at:
        return None
    minutes = int(meeting["checkin_open_minutes"] or app.config["CHECKIN_OPEN_MINUTES_DEFAULT"])
    return start_at - timedelta(minutes=minutes)


def compute_end_at(meeting):
    start_at = parse_meeting_datetime(meeting["start_at"])
    if not start_at:
        return None
    duration = int(meeting["duration_minutes"] or app.config["MEETING_DURATION_MINUTES_DEFAULT"])
    return start_at + timedelta(minutes=duration)


def is_debug_bypass():
    return request.args.get("debug_key", "") == app.config["DEBUG_CHECKIN_BYPASS_KEY"]


def is_checkin_open(meeting):
    if is_debug_bypass():
        return True
    open_at = compute_open_at(meeting)
    end_at = compute_end_at(meeting)
    if open_at is None or end_at is None:
        return True
    now = datetime.now()
    return open_at <= now <= end_at


def dynamic_qr_slot(dt=None):
    now = dt or datetime.now()
    interval = max(5, int(app.config["DYNAMIC_QR_INTERVAL_SECONDS"]))
    return int(now.timestamp()) // interval


def dynamic_qr_code(meeting_token, slot):
    payload = f"{meeting_token}:{slot}".encode("utf-8")
    secret = app.config["SECRET_KEY"].encode("utf-8")
    return hmac.new(secret, payload, sha256).hexdigest()[:16]


def is_valid_dynamic_code(meeting_token, code):
    now_slot = dynamic_qr_slot()
    for slot in (now_slot - 1, now_slot, now_slot + 1):
        if hmac.compare_digest(dynamic_qr_code(meeting_token, slot), code):
            return True
    return False


def signed_checkin_payload(meeting_token):
    slot = dynamic_qr_slot()
    sig = dynamic_qr_code(meeting_token, slot)
    return str(slot), sig


def is_valid_signed_checkin(meeting_token, slot_raw, sig):
    if not slot_raw or not sig:
        return False
    try:
        slot = int(slot_raw)
    except ValueError:
        return False
    now_slot = dynamic_qr_slot()
    if abs(now_slot - slot) > 1:
        return False
    return hmac.compare_digest(dynamic_qr_code(meeting_token, slot), sig)


def login_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if "admin_id" not in session:
            return redirect(url_for("admin_login", next=request.path))
        return view_func(*args, **kwargs)

    return wrapped


@app.context_processor
def inject_admin():
    return {"logged_in_admin": session.get("admin_username")}


@app.route("/")
def index():
    if "admin_id" in session:
        return redirect(url_for("admin_meetings"))
    return redirect(url_for("admin_login"))


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()
        db = get_db()
        admin = db.execute(
            "SELECT * FROM admins WHERE username = ?",
            (username,),
        ).fetchone()
        if admin and check_password_hash(admin["password_hash"], password):
            session["admin_id"] = admin["id"]
            session["admin_username"] = admin["username"]
            flash("登录成功。", "success")
            next_url = request.args.get("next", "")
            if next_url.startswith("/"):
                return redirect(next_url)
            return redirect(url_for("admin_meetings"))
        flash("账号或密码错误。", "danger")
    return render_template("admin_login_v2.html")


@app.route("/admin/logout")
@login_required
def admin_logout():
    session.clear()
    flash("您已退出登录。", "success")
    return redirect(url_for("admin_login"))


@app.route("/admin/meetings", methods=["GET", "POST"])
@login_required
def admin_meetings():
    db = get_db()
    if request.method == "POST":
        title = request.form.get("title", "").strip()
        location = request.form.get("location", "").strip()
        start_at = request.form.get("start_at", "").strip()
        open_minutes_raw = request.form.get("checkin_open_minutes", "").strip()
        duration_minutes_raw = request.form.get("duration_minutes", "").strip()

        if not title or not start_at:
            flash("会议名称和开始时间为必填项。", "danger")
            return redirect(url_for("admin_meetings"))

        try:
            checkin_open_minutes = int(open_minutes_raw or app.config["CHECKIN_OPEN_MINUTES_DEFAULT"])
        except ValueError:
            flash("签到开放分钟必须是数字。", "danger")
            return redirect(url_for("admin_meetings"))
        if checkin_open_minutes < 0 or checkin_open_minutes > 120:
            flash("签到开放分钟请设置在 0-120 之间。", "danger")
            return redirect(url_for("admin_meetings"))
        try:
            duration_minutes = int(duration_minutes_raw or app.config["MEETING_DURATION_MINUTES_DEFAULT"])
        except ValueError:
            flash("会议时长必须是数字。", "danger")
            return redirect(url_for("admin_meetings"))
        if duration_minutes < 10 or duration_minutes > 1440:
            flash("会议时长请设置在 10-1440 分钟之间。", "danger")
            return redirect(url_for("admin_meetings"))

        token = secrets.token_urlsafe(24)
        now = datetime.now().isoformat(timespec="seconds")
        db.execute(
            """
            INSERT INTO meetings (title, location, start_at, checkin_open_minutes, duration_minutes, qr_token, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (title, location, start_at, checkin_open_minutes, duration_minutes, token, now),
        )
        db.commit()
        flash("会议创建成功，已生成签到二维码。", "success")
        return redirect(url_for("admin_meetings"))

    meetings_raw = db.execute(
        "SELECT * FROM meetings ORDER BY datetime(start_at) DESC"
    ).fetchall()
    now = datetime.now()
    active_meetings = []
    expired_meetings = []
    for m in meetings_raw:
        end_at = compute_end_at(m)
        item = dict(m)
        item["open_at_text"] = (compute_open_at(m) or now).strftime("%Y-%m-%d %H:%M:%S")
        item["end_at_text"] = end_at.strftime("%Y-%m-%d %H:%M:%S") if end_at else "-"
        if end_at and end_at < now:
            expired_meetings.append(item)
        else:
            active_meetings.append(item)

    return render_template(
        "admin_meetings_v4.html",
        active_meetings=active_meetings,
        expired_meetings=expired_meetings,
        default_duration_minutes=app.config["MEETING_DURATION_MINUTES_DEFAULT"],
    )


@app.route("/admin/dictionaries")
@login_required
def admin_dictionaries():
    db = get_db()
    departments, categories, _, _ = get_checkin_options(db)
    return render_template(
        "admin_dictionaries_v2.html",
        departments=departments,
        categories=categories,
    )


@app.route("/admin/dictionaries/departments", methods=["POST"])
@login_required
def add_department():
    db = get_db()
    name = request.form.get("name", "").strip()
    if not name:
        flash("科室名称不能为空。", "danger")
        return redirect(url_for("admin_dictionaries"))
    try:
        db.execute(
            "INSERT INTO departments (name, is_active, created_at) VALUES (?, 1, ?)",
            (name, datetime.now().isoformat(timespec="seconds")),
        )
        db.commit()
        flash("科室已新增。", "success")
    except sqlite3.IntegrityError:
        flash("科室已存在。", "warning")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/departments/<int:department_id>/toggle", methods=["POST"])
@login_required
def toggle_department(department_id):
    db = get_db()
    row = db.execute(
        "SELECT id, is_active FROM departments WHERE id = ?",
        (department_id,),
    ).fetchone()
    if not row:
        flash("科室不存在。", "danger")
        return redirect(url_for("admin_dictionaries"))
    next_state = 0 if row["is_active"] == 1 else 1
    db.execute(
        "UPDATE departments SET is_active = ? WHERE id = ?",
        (next_state, department_id),
    )
    db.commit()
    flash("科室状态已更新。", "success")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/departments/<int:department_id>/update", methods=["POST"])
@login_required
def update_department(department_id):
    db = get_db()
    name = request.form.get("name", "").strip()
    if not name:
        flash("科室名称不能为空。", "danger")
        return redirect(url_for("admin_dictionaries"))
    try:
        updated = db.execute(
            "UPDATE departments SET name = ? WHERE id = ?",
            (name, department_id),
        )
        if updated.rowcount == 0:
            flash("科室不存在。", "danger")
        else:
            db.commit()
            flash("科室名称已更新。", "success")
    except sqlite3.IntegrityError:
        flash("科室名称重复，请换一个名称。", "warning")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/departments/batch", methods=["POST"])
@login_required
def batch_departments():
    db = get_db()
    raw = request.form.get("names", "")
    names = [line.strip() for line in raw.splitlines() if line.strip()]
    if not names:
        flash("请至少输入一条科室名称。", "danger")
        return redirect(url_for("admin_dictionaries"))

    now = datetime.now().isoformat(timespec="seconds")
    created = 0
    for name in names:
        try:
            db.execute(
                "INSERT INTO departments (name, is_active, created_at) VALUES (?, 1, ?)",
                (name, now),
            )
            created += 1
        except sqlite3.IntegrityError:
            continue
    db.commit()
    flash(f"批量导入完成，新增 {created} 条科室（重复项已跳过）。", "success")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/categories", methods=["POST"])
@login_required
def add_category():
    db = get_db()
    name = request.form.get("name", "").strip()
    if not name:
        flash("类别名称不能为空。", "danger")
        return redirect(url_for("admin_dictionaries"))
    try:
        db.execute(
            "INSERT INTO categories (name, is_active, created_at) VALUES (?, 1, ?)",
            (name, datetime.now().isoformat(timespec="seconds")),
        )
        db.commit()
        flash("类别已新增。", "success")
    except sqlite3.IntegrityError:
        flash("类别已存在。", "warning")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/categories/<int:category_id>/toggle", methods=["POST"])
@login_required
def toggle_category(category_id):
    db = get_db()
    row = db.execute(
        "SELECT id, is_active FROM categories WHERE id = ?",
        (category_id,),
    ).fetchone()
    if not row:
        flash("类别不存在。", "danger")
        return redirect(url_for("admin_dictionaries"))
    next_state = 0 if row["is_active"] == 1 else 1
    db.execute(
        "UPDATE categories SET is_active = ? WHERE id = ?",
        (next_state, category_id),
    )
    db.commit()
    flash("类别状态已更新。", "success")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/categories/<int:category_id>/update", methods=["POST"])
@login_required
def update_category(category_id):
    db = get_db()
    name = request.form.get("name", "").strip()
    if not name:
        flash("类别名称不能为空。", "danger")
        return redirect(url_for("admin_dictionaries"))
    try:
        updated = db.execute(
            "UPDATE categories SET name = ? WHERE id = ?",
            (name, category_id),
        )
        if updated.rowcount == 0:
            flash("类别不存在。", "danger")
        else:
            db.commit()
            flash("类别名称已更新。", "success")
    except sqlite3.IntegrityError:
        flash("类别名称重复，请换一个名称。", "warning")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/dictionaries/categories/batch", methods=["POST"])
@login_required
def batch_categories():
    db = get_db()
    raw = request.form.get("names", "")
    names = [line.strip() for line in raw.splitlines() if line.strip()]
    if not names:
        flash("请至少输入一条类别名称。", "danger")
        return redirect(url_for("admin_dictionaries"))

    now = datetime.now().isoformat(timespec="seconds")
    created = 0
    for name in names:
        try:
            db.execute(
                "INSERT INTO categories (name, is_active, created_at) VALUES (?, 1, ?)",
                (name, now),
            )
            created += 1
        except sqlite3.IntegrityError:
            continue
    db.commit()
    flash(f"批量导入完成，新增 {created} 条类别（重复项已跳过）。", "success")
    return redirect(url_for("admin_dictionaries"))


@app.route("/admin/meetings/<int:meeting_id>/qr")
@login_required
def meeting_qr(meeting_id):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE id = ?",
        (meeting_id,),
    ).fetchone()
    if not meeting:
        return "Meeting not found", 404

    checkin_url = url_for("checkin", token=meeting["qr_token"], _external=True)
    img = qrcode.make(checkin_url)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return send_file(buf, mimetype="image/png")


@app.route("/admin/meetings/<int:meeting_id>/screen")
def meeting_qr_screen(meeting_id):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE id = ?",
        (meeting_id,),
    ).fetchone()
    if not meeting:
        return "Meeting not found", 404
    slot, sig = signed_checkin_payload(meeting["qr_token"])
    checkin_url = url_for("checkin", token=meeting["qr_token"], slot=slot, sig=sig, _external=True)
    return render_template(
        "meeting_qr_screen_v3.html",
        meeting=meeting,
        checkin_url=checkin_url,
        dynamic_qr_interval=app.config["DYNAMIC_QR_INTERVAL_SECONDS"],
    )


@app.route("/checkin/<token>/entry-qr.png")
def entry_qr_image(token):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE qr_token = ?",
        (token,),
    ).fetchone()
    if not meeting:
        return "Not found", 404

    checkin_url = url_for("checkin", token=token, _external=True)
    img = qrcode.make(checkin_url)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    response = make_response(send_file(buf, mimetype="image/png"))
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.route("/checkin/<token>/dynamic-qr.png")
def dynamic_qr_image(token):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE qr_token = ?",
        (token,),
    ).fetchone()
    if not meeting:
        return "Not found", 404

    slot, sig = signed_checkin_payload(token)
    signed_url = url_for("checkin", token=token, slot=slot, sig=sig, _external=True)
    img = qrcode.make(signed_url)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    response = make_response(send_file(buf, mimetype="image/png"))
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.route("/checkin-debug/<token>")
def checkin_debug(token):
    return redirect(
        url_for(
            "checkin",
            token=token,
            debug_key=app.config["DEBUG_CHECKIN_BYPASS_KEY"],
        )
    )


@app.route("/checkin/<token>", methods=["GET", "POST"])
def checkin(token):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE qr_token = ?",
        (token,),
    ).fetchone()
    if not meeting:
        return (
            render_template("checkin_result_v2.html", ok=False, message="二维码无效或已过期。"),
            404,
        )

    open_at = compute_open_at(meeting)
    end_at = compute_end_at(meeting)
    open_at_text = open_at.strftime("%Y-%m-%d %H:%M:%S") if open_at else "-"
    end_at_text = end_at.strftime("%Y-%m-%d %H:%M:%S") if end_at else "-"
    _, _, _, active_categories = get_checkin_options(db)
    signed_slot = request.args.get("slot", "").strip()
    signed_sig = request.args.get("sig", "").strip()
    signed_ok = is_valid_signed_checkin(token, signed_slot, signed_sig)
    if is_debug_bypass():
        signed_ok = True

    if request.method == "POST":
        post_slot = request.form.get("signed_slot", "").strip()
        post_sig = request.form.get("signed_sig", "").strip()
        post_signed_ok = is_valid_signed_checkin(token, post_slot, post_sig)
        if is_debug_bypass():
            post_signed_ok = True
        if not post_signed_ok:
            return render_template(
                "checkin_result_v2.html",
                ok=False,
                message="二维码已过期或无效，请返回会场大屏重新扫码。",
            )

        if not is_checkin_open(meeting):
            now_dt = datetime.now()
            if open_at and now_dt < open_at:
                msg = f"签到尚未开放，请在 {open_at_text} 之后再试。"
            elif end_at and now_dt > end_at:
                msg = f"本场会议签到已于 {end_at_text} 结束。"
            else:
                msg = "当前不在可签到时间范围内。"
            return render_template(
                "checkin_result_v2.html",
                ok=False,
                message=msg,
            )

        name = request.form.get("name", "").strip()
        employee_id = request.form.get("employee_id", "").strip()
        department_name = request.form.get("department_name", "").strip()
        category_id_raw = request.form.get("category_id", "").strip()

        if not name or not employee_id or not department_name or not category_id_raw:
            flash("姓名、工号、科室、类别均为必填。", "danger")
            return redirect(url_for("checkin", token=token, debug_key=request.args.get("debug_key", "")))

        try:
            category_id = int(category_id_raw)
        except ValueError:
            flash("类别参数非法。", "danger")
            return redirect(url_for("checkin", token=token, debug_key=request.args.get("debug_key", "")))

        now = datetime.now().isoformat(timespec="seconds")
        dep_row = db.execute(
            "SELECT id FROM departments WHERE name = ?",
            (department_name,),
        ).fetchone()
        if dep_row is None:
            inserted = db.execute(
                "INSERT INTO departments (name, is_active, created_at) VALUES (?, 1, ?)",
                (department_name, now),
            )
            db.commit()
            department_id = inserted.lastrowid
        else:
            department_id = dep_row["id"]

        cat_ok = db.execute(
            "SELECT id FROM categories WHERE id = ? AND is_active = 1",
            (category_id,),
        ).fetchone()
        if not cat_ok:
            flash("所选类别当前不可用，请重新选择。", "danger")
            return redirect(url_for("checkin", token=token, debug_key=request.args.get("debug_key", "")))
        doctor = db.execute(
            "SELECT * FROM doctors WHERE employee_id = ?",
            (employee_id,),
        ).fetchone()

        if doctor is None:
            db.execute(
                "INSERT INTO doctors (name, employee_id, department_id, category_id, created_at) VALUES (?, ?, ?, ?, ?)",
                (name, employee_id, department_id, category_id, now),
            )
            db.commit()
            doctor = db.execute(
                "SELECT * FROM doctors WHERE employee_id = ?",
                (employee_id,),
            ).fetchone()
        elif (
            doctor["name"] != name
            or doctor["department_id"] != department_id
            or doctor["category_id"] != category_id
        ):
            db.execute(
                "UPDATE doctors SET name = ?, department_id = ?, category_id = ? WHERE id = ?",
                (name, department_id, category_id, doctor["id"]),
            )
            db.commit()

        already = db.execute(
            "SELECT id FROM checkins WHERE meeting_id = ? AND doctor_id = ?",
            (meeting["id"], doctor["id"]),
        ).fetchone()
        if already:
            return render_template(
                "checkin_result_v2.html",
                ok=False,
                message="您已签到过本场会议，无需重复签到。",
            )

        db.execute(
            "INSERT INTO checkins (meeting_id, doctor_id, checkin_at) VALUES (?, ?, ?)",
            (meeting["id"], doctor["id"], now),
        )
        db.commit()

        response = make_response(
            render_template("checkin_result_v2.html", ok=True, message="签到成功，感谢参与。")
        )
        response.set_cookie("doctor_name", name, max_age=31536000)
        response.set_cookie("doctor_employee_id", employee_id, max_age=31536000)
        response.set_cookie("doctor_department_name", department_name, max_age=31536000)
        response.set_cookie("doctor_category_id", str(category_id), max_age=31536000)
        response.delete_cookie("pending_checkin_token")
        return response

    if not signed_ok:
        return render_template(
            "checkin_result_v2.html",
            ok=False,
            message="请扫描会场实时二维码进入签到页面，截图或过期二维码不可用。",
        )

    return render_template(
        "checkin_v2.html",
        meeting=meeting,
        cached_name=request.cookies.get("doctor_name", ""),
        cached_employee_id=request.cookies.get("doctor_employee_id", ""),
        cached_department_name=request.cookies.get("doctor_department_name", ""),
        cached_category_id=request.cookies.get("doctor_category_id", ""),
        categories=active_categories,
        checkin_open=is_checkin_open(meeting),
        open_at_text=open_at_text,
        end_at_text=end_at_text,
        is_debug_bypass=is_debug_bypass(),
        debug_key=request.args.get("debug_key", ""),
        signed_slot=signed_slot,
        signed_sig=signed_sig,
    )


@app.route("/checkin/<token>/pending/<pending_token>")
def checkin_pending(token, pending_token):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE qr_token = ?",
        (token,),
    ).fetchone()
    if not meeting:
        return render_template("checkin_result_v2.html", ok=False, message="会议不存在。"), 404

    pending = db.execute(
        """
        SELECT p.*, d.name, d.employee_id, dep.name AS department_name, cat.name AS category_name
        FROM pending_checkins p
        JOIN doctors d ON d.id = p.doctor_id
        LEFT JOIN departments dep ON dep.id = d.department_id
        LEFT JOIN categories cat ON cat.id = d.category_id
        WHERE p.pending_token = ? AND p.meeting_id = ?
        """,
        (pending_token, meeting["id"]),
    ).fetchone()
    if not pending:
        return render_template("checkin_result_v2.html", ok=False, message="确认会话不存在，请重新扫码。"), 404

    if pending["consumed_at"]:
        return render_template("checkin_result_v2.html", ok=False, message="该确认会话已使用，请勿重复。")
    if datetime.now() > datetime.fromisoformat(pending["expires_at"]):
        return render_template("checkin_result_v2.html", ok=False, message="确认会话已超时，请重新扫码。")

    return render_template(
        "checkin_pending_v2.html",
        meeting=meeting,
        doctor_name=pending["name"],
        employee_id=pending["employee_id"],
        department_name=pending["department_name"] or "-",
        category_name=pending["category_name"] or "-",
        expires_at=pending["expires_at"],
    )


@app.route("/checkin/<token>/confirm/<code>")
def dynamic_confirm(token, code):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE qr_token = ?",
        (token,),
    ).fetchone()
    if not meeting:
        return render_template("checkin_result_v2.html", ok=False, message="会议不存在。"), 404

    if not is_valid_dynamic_code(token, code):
        return render_template("checkin_result_v2.html", ok=False, message="动态二维码已过期，请扫描最新二维码。")

    pending_token = request.cookies.get("pending_checkin_token", "")
    if not pending_token:
        return render_template("checkin_result_v2.html", ok=False, message="请先扫描左侧签到码完成第一步登记。")

    pending = db.execute(
        """
        SELECT p.*, d.name, d.employee_id, d.department_id, d.category_id, dep.name AS department_name, cat.name AS category_name
        FROM pending_checkins p
        JOIN doctors d ON d.id = p.doctor_id
        LEFT JOIN departments dep ON dep.id = d.department_id
        LEFT JOIN categories cat ON cat.id = d.category_id
        WHERE p.pending_token = ? AND p.meeting_id = ?
        """,
        (pending_token, meeting["id"]),
    ).fetchone()
    if not pending:
        return render_template("checkin_result_v2.html", ok=False, message="确认会话不存在，请重新扫码签到。")
    if pending["consumed_at"]:
        return render_template("checkin_result_v2.html", ok=False, message="该确认会话已使用，请勿重复。")
    if datetime.now() > datetime.fromisoformat(pending["expires_at"]):
        return render_template("checkin_result_v2.html", ok=False, message="确认会话已超时，请重新扫码。")

    now = datetime.now().isoformat(timespec="seconds")
    try:
        db.execute(
            "INSERT INTO checkins (meeting_id, doctor_id, checkin_at) VALUES (?, ?, ?)",
            (meeting["id"], pending["doctor_id"], now),
        )
    except sqlite3.IntegrityError:
        db.execute(
            "UPDATE pending_checkins SET consumed_at = ? WHERE id = ?",
            (now, pending["id"]),
        )
        db.commit()
        response = make_response(
            render_template("checkin_result_v2.html", ok=False, message="您已签到过本场会议，无需重复签到。")
        )
        response.delete_cookie("pending_checkin_token")
        return response

    db.execute(
        "UPDATE pending_checkins SET consumed_at = ? WHERE id = ?",
        (now, pending["id"]),
    )
    db.commit()

    response = make_response(
        render_template("checkin_result_v2.html", ok=True, message="签到成功，感谢参与。")
    )
    response.set_cookie("doctor_name", pending["name"], max_age=31536000)
    response.set_cookie("doctor_employee_id", pending["employee_id"], max_age=31536000)
    response.set_cookie("doctor_department_name", pending["department_name"] or "", max_age=31536000)
    response.set_cookie("doctor_category_id", str(pending["category_id"] or ""), max_age=31536000)
    response.delete_cookie("pending_checkin_token")
    return response


@app.route("/admin/dashboard")
@login_required
def admin_dashboard():
    db = get_db()
    year = datetime.now().year
    q = request.args.get("q", "").strip()
    department_id_raw = request.args.get("department_id", "").strip()
    category_id_raw = request.args.get("category_id", "").strip()
    q_norm = q.replace(" ", "").replace("　", "")
    pattern = f"%{q_norm}%"

    department_id = None
    category_id = None
    if department_id_raw:
        try:
            department_id = int(department_id_raw)
        except ValueError:
            department_id_raw = ""
    if category_id_raw:
        try:
            category_id = int(category_id_raw)
        except ValueError:
            category_id_raw = ""

    sql = """
        SELECT
            d.id,
            d.name,
            d.employee_id,
            dep.name AS department_name,
            cat.name AS category_name,
            COUNT(c.id) AS yearly_count,
            MAX(c.checkin_at) AS last_checkin
        FROM doctors d
        LEFT JOIN departments dep ON dep.id = d.department_id
        LEFT JOIN categories cat ON cat.id = d.category_id
        LEFT JOIN checkins c ON c.doctor_id = d.id
            AND strftime('%Y', c.checkin_at) = ?
        WHERE (
            REPLACE(d.name, ' ', '') LIKE ?
            OR d.employee_id LIKE ?
            OR REPLACE(IFNULL(dep.name, ''), ' ', '') LIKE ?
            OR REPLACE(IFNULL(cat.name, ''), ' ', '') LIKE ?
        )
    """
    params = [str(year), pattern, pattern, pattern, pattern]
    if department_id is not None:
        sql += " AND d.department_id = ?"
        params.append(department_id)
    if category_id is not None:
        sql += " AND d.category_id = ?"
        params.append(category_id)
    sql += """
        GROUP BY d.id, d.name, d.employee_id, dep.name, cat.name
        ORDER BY yearly_count DESC, d.name ASC
    """

    rows = db.execute(sql, params).fetchall()
    departments, categories, _, _ = get_checkin_options(db)
    return render_template(
        "admin_dashboard_v2.html",
        year=year,
        rows=rows,
        q=q,
        department_id_raw=department_id_raw,
        category_id_raw=category_id_raw,
        departments=departments,
        categories=categories,
    )


@app.route("/admin/export.xlsx")
@login_required
def export_excel():
    db = get_db()
    year = datetime.now().year
    q = request.args.get("q", "").strip()
    department_id_raw = request.args.get("department_id", "").strip()
    category_id_raw = request.args.get("category_id", "").strip()
    q_norm = q.replace(" ", "").replace("　", "")
    pattern = f"%{q_norm}%"

    department_id = None
    category_id = None
    if department_id_raw:
        try:
            department_id = int(department_id_raw)
        except ValueError:
            department_id_raw = ""
    if category_id_raw:
        try:
            category_id = int(category_id_raw)
        except ValueError:
            category_id_raw = ""

    sql = """
        SELECT
            d.id AS doctor_id,
            d.name AS doctor_name,
            d.employee_id,
            dep.name AS department_name,
            cat.name AS category_name,
            m.title AS meeting_title,
            m.location,
            m.start_at,
            c.checkin_at
        FROM checkins c
        JOIN doctors d ON d.id = c.doctor_id
        LEFT JOIN departments dep ON dep.id = d.department_id
        LEFT JOIN categories cat ON cat.id = d.category_id
        JOIN meetings m ON m.id = c.meeting_id
        WHERE strftime('%Y', c.checkin_at) = ?
          AND (
              REPLACE(d.name, ' ', '') LIKE ?
              OR d.employee_id LIKE ?
              OR REPLACE(IFNULL(dep.name, ''), ' ', '') LIKE ?
              OR REPLACE(IFNULL(cat.name, ''), ' ', '') LIKE ?
          )
    """
    params = [str(year), pattern, pattern, pattern, pattern]
    if department_id is not None:
        sql += " AND d.department_id = ?"
        params.append(department_id)
    if category_id is not None:
        sql += " AND d.category_id = ?"
        params.append(category_id)
    sql += " ORDER BY d.name ASC, c.checkin_at DESC"

    rows = db.execute(sql, params).fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = f"{year}签到清单"

    grouped = {}
    order = []
    for row in rows:
        did = row["doctor_id"]
        if did not in grouped:
            grouped[did] = {
                "doctor_name": row["doctor_name"],
                "employee_id": row["employee_id"],
                "department_name": row["department_name"] or "-",
                "category_name": row["category_name"] or "-",
                "meetings": [],
            }
            order.append(did)
        grouped[did]["meetings"].append(row)

    ws.append([f"{year}年度会议签到导出（按医生分组）"])
    ws.append(["筛选关键字", q or "全部"])
    ws.append([])

    for did in order:
        doctor = grouped[did]
        total = len(doctor["meetings"])
        ws.append(
            [
                "医生",
                doctor["doctor_name"],
                "工号",
                doctor["employee_id"],
                "科室",
                doctor["department_name"],
                "类别",
                doctor["category_name"],
                "年度总次数",
                total,
            ]
        )
        ws.append(["序号", "会议名称", "会议地点", "会议开始时间", "签到时间"])
        for idx, m in enumerate(doctor["meetings"], start=1):
            ws.append(
                [
                    idx,
                    m["meeting_title"],
                    m["location"] or "-",
                    m["start_at"],
                    m["checkin_at"],
                ]
            )
        ws.append([])

    db.execute(
        """
        INSERT INTO export_logs (admin_id, query_keyword, row_count, exported_at, ip_address, user_agent)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            session["admin_id"],
            f"q={q};department_id={department_id_raw or '*'};category_id={category_id_raw or '*'}",
            len(rows),
            datetime.now().isoformat(timespec="seconds"),
            request.headers.get("X-Forwarded-For", request.remote_addr),
            (request.user_agent.string or "")[:255],
        ),
    )
    db.commit()

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"meeting_checkin_{year}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/export-logs")
@login_required
def admin_export_logs():
    db = get_db()
    logs = db.execute(
        """
        SELECT
            l.id,
            l.query_keyword,
            l.row_count,
            l.exported_at,
            l.ip_address,
            a.username AS admin_username
        FROM export_logs l
        JOIN admins a ON a.id = l.admin_id
        ORDER BY l.id DESC
        LIMIT 200
        """
    ).fetchall()
    return render_template("admin_export_logs_v2.html", logs=logs)


init_db()


if __name__ == "__main__":
    debug_mode = os.getenv("FLASK_DEBUG", "0") == "1"
    host = os.getenv("HOST", "0.0.0.0")
    port = int(os.getenv("PORT", "5000"))
    app.run(debug=debug_mode, host=host, port=port)
