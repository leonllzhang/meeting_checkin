import io
import os
import secrets
import sqlite3
from datetime import datetime
from functools import wraps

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
DB_PATH = os.path.join(BASE_DIR, "meeting_checkin.db")

app = Flask(__name__)
app.config["SECRET_KEY"] = "meeting-checkin-secret"
app.config["ADMIN_USERNAME"] = os.getenv("ADMIN_USERNAME", "admin")
app.config["ADMIN_PASSWORD"] = os.getenv("ADMIN_PASSWORD", "admin123")


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(_=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(DB_PATH)
    cur = db.cursor()
    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS meetings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            location TEXT,
            start_at TEXT NOT NULL,
            qr_token TEXT NOT NULL UNIQUE,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS doctors (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            employee_id TEXT NOT NULL UNIQUE,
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
        """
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
    return render_template("admin_login.html")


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

        if not title or not start_at:
            flash("会议名称和开始时间为必填项。", "danger")
            return redirect(url_for("admin_meetings"))

        token = secrets.token_urlsafe(24)
        now = datetime.now().isoformat(timespec="seconds")
        db.execute(
            """
            INSERT INTO meetings (title, location, start_at, qr_token, created_at)
            VALUES (?, ?, ?, ?, ?)
            """,
            (title, location, start_at, token, now),
        )
        db.commit()
        flash("会议创建成功，已生成签到二维码。", "success")
        return redirect(url_for("admin_meetings"))

    meetings = db.execute(
        "SELECT * FROM meetings ORDER BY datetime(start_at) DESC"
    ).fetchall()
    return render_template("admin_meetings.html", meetings=meetings)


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


@app.route("/checkin/<token>", methods=["GET", "POST"])
def checkin(token):
    db = get_db()
    meeting = db.execute(
        "SELECT * FROM meetings WHERE qr_token = ?",
        (token,),
    ).fetchone()
    if not meeting:
        return (
            render_template("checkin_result.html", ok=False, message="二维码无效或已过期。"),
            404,
        )

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        employee_id = request.form.get("employee_id", "").strip()

        if not name or not employee_id:
            flash("姓名和工号不能为空。", "danger")
            return redirect(url_for("checkin", token=token))

        now = datetime.now().isoformat(timespec="seconds")
        doctor = db.execute(
            "SELECT * FROM doctors WHERE employee_id = ?",
            (employee_id,),
        ).fetchone()

        if doctor is None:
            db.execute(
                "INSERT INTO doctors (name, employee_id, created_at) VALUES (?, ?, ?)",
                (name, employee_id, now),
            )
            db.commit()
            doctor = db.execute(
                "SELECT * FROM doctors WHERE employee_id = ?",
                (employee_id,),
            ).fetchone()
        elif doctor["name"] != name:
            db.execute(
                "UPDATE doctors SET name = ? WHERE id = ?",
                (name, doctor["id"]),
            )
            db.commit()

        message = "签到成功，感谢参与。"
        ok = True
        try:
            db.execute(
                "INSERT INTO checkins (meeting_id, doctor_id, checkin_at) VALUES (?, ?, ?)",
                (meeting["id"], doctor["id"], now),
            )
            db.commit()
        except sqlite3.IntegrityError:
            ok = False
            message = "您已签到过本场会议，无需重复签到。"

        response = make_response(render_template("checkin_result.html", ok=ok, message=message))
        response.set_cookie("doctor_name", name, max_age=31536000)
        response.set_cookie("doctor_employee_id", employee_id, max_age=31536000)
        return response

    return render_template(
        "checkin.html",
        meeting=meeting,
        cached_name=request.cookies.get("doctor_name", ""),
        cached_employee_id=request.cookies.get("doctor_employee_id", ""),
    )


@app.route("/admin/dashboard")
@login_required
def admin_dashboard():
    db = get_db()
    year = datetime.now().year
    q = request.args.get("q", "").strip()

    rows = db.execute(
        """
        SELECT
            d.id,
            d.name,
            d.employee_id,
            COUNT(c.id) AS yearly_count,
            MAX(c.checkin_at) AS last_checkin
        FROM doctors d
        LEFT JOIN checkins c ON c.doctor_id = d.id
            AND strftime('%Y', c.checkin_at) = ?
        WHERE d.name LIKE ?
        GROUP BY d.id, d.name, d.employee_id
        ORDER BY yearly_count DESC, d.name ASC
        """,
        (str(year), f"%{q}%"),
    ).fetchall()
    return render_template("admin_dashboard.html", year=year, rows=rows, q=q)


@app.route("/admin/export.xlsx")
@login_required
def export_excel():
    db = get_db()
    year = datetime.now().year
    q = request.args.get("q", "").strip()
    rows = db.execute(
        """
        SELECT
            d.name AS doctor_name,
            d.employee_id,
            m.title AS meeting_title,
            m.location,
            m.start_at,
            c.checkin_at
        FROM checkins c
        JOIN doctors d ON d.id = c.doctor_id
        JOIN meetings m ON m.id = c.meeting_id
        WHERE strftime('%Y', c.checkin_at) = ?
          AND d.name LIKE ?
        ORDER BY d.name ASC, c.checkin_at DESC
        """,
        (str(year), f"%{q}%"),
    ).fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = f"{year}签到清单"
    ws.append(["医生姓名", "工号", "会议名称", "会议地点", "会议开始时间", "签到时间"])

    for row in rows:
        ws.append(
            [
                row["doctor_name"],
                row["employee_id"],
                row["meeting_title"],
                row["location"],
                row["start_at"],
                row["checkin_at"],
            ]
        )

    db.execute(
        """
        INSERT INTO export_logs (admin_id, query_keyword, row_count, exported_at, ip_address, user_agent)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            session["admin_id"],
            q,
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
    return render_template("admin_export_logs.html", logs=logs)


init_db()


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
