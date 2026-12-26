import os
import secrets
import sqlite3
from datetime import date, datetime
from functools import wraps
from io import BytesIO

from flask import (
    Flask, abort, flash, g, make_response, redirect, render_template,
    request, send_file, session, url_for
)
from werkzeug.security import check_password_hash, generate_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE = os.environ.get("DATABASE_PATH", os.path.join(APP_DIR, "finance.db"))

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.environ.get("SECRET_KEY") or secrets.token_hex(32),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("COOKIE_SECURE", "0") == "1",
    PERMANENT_SESSION_LIFETIME=60 * 60 * 8,
)

INCOME_CATEGORIES = ["เงินเดือน", "งานเสริม", "ค่าขนม", "ของขวัญ", "อื่น ๆ"]
EXPENSE_CATEGORIES = ["อาหาร", "เดินทาง", "การศึกษา", "บันเทิง", "ช้อปปิ้ง", "บิล/ค่าสาธารณูปโภค", "สุขภาพ", "อื่น ๆ"]
THAI_MONTHS = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]


def format_thai_date(value, include_day=True):
    """Format ISO date/month strings as Thai Buddhist-calendar labels."""
    try:
        if len(value) == 7:
            parsed = datetime.strptime(value, "%Y-%m")
            return f"{THAI_MONTHS[parsed.month - 1]} {parsed.year + 543}"
        parsed = datetime.strptime(value, "%Y-%m-%d")
        month_label = THAI_MONTHS[parsed.month - 1]
        if include_day:
            return f"{parsed.day} {month_label} {parsed.year + 543}"
        return f"{month_label} {parsed.year + 543}"
    except (TypeError, ValueError):
        return value


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DATABASE)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def close_db(_error=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(DATABASE)
    db.execute("PRAGMA foreign_keys = ON")
    db.executescript("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL UNIQUE COLLATE NOCASE,
        password_hash TEXT NOT NULL,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE IF NOT EXISTS transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        kind TEXT NOT NULL CHECK(kind IN ('รายรับ','รายจ่าย')),
        category TEXT NOT NULL,
        description TEXT NOT NULL,
        amount REAL NOT NULL CHECK(amount > 0),
        trans_date TEXT NOT NULL,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(user_id) REFERENCES users(id) ON DELETE CASCADE
    );
    CREATE INDEX IF NOT EXISTS idx_transactions_user_date
        ON transactions(user_id, trans_date);
    CREATE TABLE IF NOT EXISTS app_meta (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
    );
    """)
    # สร้างบัญชีเดโมและข้อมูลตัวอย่าง 3 เดือน เฉพาะครั้งแรกเท่านั้น
    demo = db.execute("SELECT id FROM users WHERE username = ?", ("demo",)).fetchone()
    if demo is None:
        cur = db.execute(
            "INSERT INTO users(username, password_hash) VALUES (?, ?)",
            ("demo", generate_password_hash("Demo1234!"))
        )
        demo_id = cur.lastrowid
        today = date.today()
        samples = [
            ("รายรับ", "เงินเดือน", "เงินเดือนประจำ", 18000, 5),
            ("รายจ่าย", "อาหาร", "ค่าอาหาร", 2200, 6),
            ("รายจ่าย", "เดินทาง", "ค่าเดินทาง", 850, 9),
            ("รายรับ", "งานเสริม", "งานฟรีแลนซ์", 3500, 15),
            ("รายจ่าย", "บิล/ค่าสาธารณูปโภค", "ค่าอินเทอร์เน็ตและโทรศัพท์", 790, 20),
            ("รายจ่าย", "การศึกษา", "หนังสือและอุปกรณ์เรียน", 1200, 23),
        ]
        for month_offset in (2, 1, 0):
            year = today.year
            month = today.month - month_offset
            while month <= 0:
                month += 12
                year -= 1
            for kind, category, description, amount, day in samples:
                # ใช้วันที่ที่ถูกต้องแม้เดือนนั้นมีวันไม่ถึงวันที่ตัวอย่าง
                import calendar
                safe_day = min(day, calendar.monthrange(year, month)[1])
                db.execute("""INSERT INTO transactions
                    (user_id, kind, category, description, amount, trans_date)
                    VALUES (?, ?, ?, ?, ?, ?)""",
                    (demo_id, kind, category, description, amount,
                     date(year, month, safe_day).isoformat()))

    # เติมตัวอย่างชุดที่ 2 ให้บัญชีเดโมเดิมด้วย (ทำครั้งเดียว ไม่ซ้ำเมื่อรีสตาร์ต)
    seeded_v2 = db.execute("SELECT value FROM app_meta WHERE key='demo_seed_v2'").fetchone()
    if demo is not None:
        demo_id = demo[0]
    if seeded_v2 is None:
        today = date.today()
        extra_samples = [
            ("รายจ่าย", "บันเทิง", "ดูหนังและกิจกรรม", 520, 12),
            ("รายจ่าย", "ช้อปปิ้ง", "ของใช้ส่วนตัว", 680, 17),
            ("รายจ่าย", "สุขภาพ", "ยาและอุปกรณ์สุขภาพ", 350, 22),
            ("รายรับ", "ของขวัญ", "เงินของขวัญ", 1000, 25),
        ]
        for month_offset in (2, 1, 0):
            year = today.year
            month = today.month - month_offset
            while month <= 0:
                month += 12
                year -= 1
            import calendar
            for kind, category, description, amount, day in extra_samples:
                safe_day = min(day, calendar.monthrange(year, month)[1])
                db.execute("""INSERT INTO transactions
                    (user_id, kind, category, description, amount, trans_date)
                    VALUES (?, ?, ?, ?, ?, ?)""",
                    (demo_id, kind, category, description, amount,
                     date(year, month, safe_day).isoformat()))
        db.execute("INSERT INTO app_meta(key, value) VALUES ('demo_seed_v2', '1')")
    db.commit()
    db.close()


@app.before_request
def csrf_protect():
    if request.method == "POST":
        token = session.get("_csrf")
        submitted = request.form.get("_csrf")
        if not token or not submitted or not secrets.compare_digest(token, submitted):
            abort(400, description="คำขอไม่ถูกต้องหรือหมดอายุ กรุณาลองใหม่")


@app.context_processor
def inject_globals():
    if "_csrf" not in session:
        session["_csrf"] = secrets.token_urlsafe(32)
    return {
        "csrf_token": session["_csrf"],
        "income_categories": INCOME_CATEGORIES,
        "expense_categories": EXPENSE_CATEGORIES,
        "today": date.today().isoformat(),
        "thai_date": format_thai_date,
    }


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            flash("กรุณาเข้าสู่ระบบก่อนใช้งาน", "warning")
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped


def current_user():
    if "user_id" not in session:
        return None
    return get_db().execute(
        "SELECT id, username FROM users WHERE id = ?", (session["user_id"],)
    ).fetchone()


def filtered_transactions(user_id, limit=None, offset=0):
    clauses = ["user_id = ?"]
    params = [user_id]
    q = request.args.get("q", "").strip()
    kind = request.args.get("kind", "").strip()
    category = request.args.get("category", "").strip()
    start = request.args.get("start", "").strip()
    end = request.args.get("end", "").strip()
    month = request.args.get("month", "").strip()

    if q:
        clauses.append("(description LIKE ? OR category LIKE ?)")
        params.extend([f"%{q}%", f"%{q}%"])
    if kind in ("รายรับ", "รายจ่าย"):
        clauses.append("kind = ?")
        params.append(kind)
    if category:
        clauses.append("category = ?")
        params.append(category)
    if month:
        try:
            datetime.strptime(month, "%Y-%m")
            clauses.append("substr(trans_date,1,7) = ?")
            params.append(month)
        except ValueError:
            month = ""
    for field, value, operator in (("trans_date", start, ">="), ("trans_date", end, "<=")):
        if value:
            try:
                datetime.strptime(value, "%Y-%m-%d")
                clauses.append(f"{field} {operator} ?")
                params.append(value)
            except ValueError:
                pass

    sql = "SELECT * FROM transactions WHERE " + " AND ".join(clauses) + " ORDER BY trans_date DESC, id DESC"
    if limit is not None:
        sql += " LIMIT ? OFFSET ?"
        params.extend([limit, offset])
    return get_db().execute(sql, params).fetchall()


def count_filtered_transactions(user_id):
    # Reuse the same validated filters, but count without loading every row.
    clauses = ["user_id = ?"]
    params = [user_id]
    q = request.args.get("q", "").strip()
    kind = request.args.get("kind", "").strip()
    category = request.args.get("category", "").strip()
    start = request.args.get("start", "").strip()
    end = request.args.get("end", "").strip()
    month = request.args.get("month", "").strip()
    if q:
        clauses.append("(description LIKE ? OR category LIKE ?)")
        params.extend([f"%{q}%", f"%{q}%"])
    if kind in ("รายรับ", "รายจ่าย"):
        clauses.append("kind = ?")
        params.append(kind)
    if category:
        clauses.append("category = ?")
        params.append(category)
    if month:
        try:
            datetime.strptime(month, "%Y-%m")
            clauses.append("substr(trans_date,1,7) = ?")
            params.append(month)
        except ValueError:
            pass
    for field, value, operator in (("trans_date", start, ">="), ("trans_date", end, "<=")):
        if value:
            try:
                datetime.strptime(value, "%Y-%m-%d")
                clauses.append(f"{field} {operator} ?")
                params.append(value)
            except ValueError:
                pass
    sql = "SELECT COUNT(*) FROM transactions WHERE " + " AND ".join(clauses)
    return get_db().execute(sql, params).fetchone()[0]


@app.route("/")
def index():
    if "user_id" in session:
        return redirect(url_for("dashboard"))
    return redirect(url_for("login"))


@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        confirm = request.form.get("confirm", "")
        if len(username) < 3 or len(username) > 30:
            flash("ชื่อผู้ใช้ต้องมี 3–30 ตัวอักษร", "danger")
        elif not username.replace("_", "").isalnum():
            flash("ชื่อผู้ใช้ใช้ได้เฉพาะตัวอักษร ตัวเลข และ _", "danger")
        elif len(password) < 8:
            flash("รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร", "danger")
        elif password != confirm:
            flash("รหัสผ่านทั้งสองช่องไม่ตรงกัน", "danger")
        else:
            try:
                db = get_db()
                cur = db.execute(
                    "INSERT INTO users(username, password_hash) VALUES (?, ?)",
                    (username, generate_password_hash(password))
                )
                db.commit()
                session.clear()
                session["user_id"] = cur.lastrowid
                session["username"] = username
                session.permanent = True
                flash("สมัครสมาชิกสำเร็จ ยินดีต้อนรับ!", "success")
                return redirect(url_for("dashboard"))
            except sqlite3.IntegrityError:
                flash("ชื่อผู้ใช้นี้ถูกใช้แล้ว", "danger")
    return render_template("register.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = get_db().execute(
            "SELECT * FROM users WHERE username = ? COLLATE NOCASE", (username,)
        ).fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session.permanent = True
            flash("เข้าสู่ระบบสำเร็จ", "success")
            return redirect(url_for("dashboard"))
        flash("ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง", "danger")
    return render_template("login.html")


@app.post("/logout")
@login_required
def logout():
    session.clear()
    flash("ออกจากระบบแล้ว", "success")
    return redirect(url_for("login"))


@app.route("/dashboard")
@login_required
def dashboard():
    user = current_user()
    db = get_db()
    page = max(1, request.args.get("page", 1, type=int))
    per_page = 10
    total_rows = count_filtered_transactions(user["id"])
    total_pages = max(1, (total_rows + per_page - 1) // per_page)
    page = min(page, total_pages)
    rows = filtered_transactions(user["id"], limit=per_page, offset=(page - 1) * per_page)
    selected_month = request.args.get("month", "").strip()
    month_options = db.execute("""
        SELECT DISTINCT substr(trans_date,1,7) month FROM transactions
        WHERE user_id=? ORDER BY month DESC
    """, (user["id"],)).fetchall()
    totals_sql = """
        SELECT
          COALESCE(SUM(CASE WHEN kind='รายรับ' THEN amount ELSE 0 END),0) income,
          COALESCE(SUM(CASE WHEN kind='รายจ่าย' THEN amount ELSE 0 END),0) expense
        FROM transactions WHERE user_id=?
    """
    totals_params = [user["id"]]
    if selected_month:
        try:
            datetime.strptime(selected_month, "%Y-%m")
            totals_sql += " AND substr(trans_date,1,7)=?"
            totals_params.append(selected_month)
        except ValueError:
            selected_month = ""
    totals = db.execute(totals_sql, totals_params).fetchone()
    return render_template(
        "dashboard.html", user=user, rows=rows, totals=totals,
        query=request.args.get("q", ""), selected_kind=request.args.get("kind", ""),
        selected_category=request.args.get("category", ""),
        start=request.args.get("start", ""), end=request.args.get("end", ""),
        selected_month=selected_month, month_options=month_options, page=page,
        total_pages=total_pages, total_rows=total_rows, per_page=per_page
    )


@app.post("/transaction/add")
@login_required
def add_transaction():
    kind = request.form.get("kind", "")
    category = request.form.get("category", "").strip()
    description = request.form.get("description", "").strip()
    raw_amount = request.form.get("amount", "").strip()
    trans_date = request.form.get("trans_date", "")

    allowed = INCOME_CATEGORIES if kind == "รายรับ" else EXPENSE_CATEGORIES if kind == "รายจ่าย" else []
    try:
        amount = float(raw_amount)
        if amount <= 0 or amount > 1_000_000_000:
            raise ValueError
        datetime.strptime(trans_date, "%Y-%m-%d")
    except ValueError:
        flash("กรุณาตรวจสอบจำนวนเงินและวันที่", "danger")
        return redirect(url_for("dashboard"))

    if category not in allowed or not description or len(description) > 120:
        flash("กรุณากรอกรายละเอียดและหมวดหมู่ให้ถูกต้อง", "danger")
        return redirect(url_for("dashboard"))

    get_db().execute("""
        INSERT INTO transactions(user_id, kind, category, description, amount, trans_date)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (session["user_id"], kind, category, description, amount, trans_date))
    get_db().commit()
    flash("เพิ่มรายการเรียบร้อย", "success")
    return redirect(url_for("dashboard"))


@app.route("/transaction/<int:transaction_id>/edit", methods=["GET", "POST"])
@login_required
def edit_transaction(transaction_id):
    db = get_db()
    row = db.execute(
        "SELECT * FROM transactions WHERE id=? AND user_id=?",
        (transaction_id, session["user_id"])
    ).fetchone()
    if row is None:
        abort(404)
    if request.method == "POST":
        kind = request.form.get("kind", "")
        category = request.form.get("category", "").strip()
        description = request.form.get("description", "").strip()
        trans_date = request.form.get("trans_date", "")
        allowed = INCOME_CATEGORIES if kind == "รายรับ" else EXPENSE_CATEGORIES if kind == "รายจ่าย" else []
        try:
            amount = float(request.form.get("amount", ""))
            if amount <= 0 or amount > 1_000_000_000:
                raise ValueError
            datetime.strptime(trans_date, "%Y-%m-%d")
        except ValueError:
            flash("กรุณาตรวจสอบจำนวนเงินและวันที่", "danger")
            return redirect(url_for("edit_transaction", transaction_id=transaction_id))
        if category not in allowed or not description or len(description) > 120:
            flash("กรุณากรอกรายละเอียดและหมวดหมู่ให้ถูกต้อง", "danger")
            return redirect(url_for("edit_transaction", transaction_id=transaction_id))
        db.execute("""UPDATE transactions SET kind=?, category=?, description=?, amount=?, trans_date=?
            WHERE id=? AND user_id=?""",
            (kind, category, description, amount, trans_date, transaction_id, session["user_id"]))
        db.commit()
        flash("แก้ไขรายการเรียบร้อย", "success")
        return redirect(url_for("dashboard"))
    return render_template("edit.html", row=row)


@app.post("/transaction/<int:transaction_id>/delete")
@login_required
def delete_transaction(transaction_id):
    cur = get_db().execute(
        "DELETE FROM transactions WHERE id=? AND user_id=?",
        (transaction_id, session["user_id"])
    )
    get_db().commit()
    flash("ลบรายการแล้ว" if cur.rowcount else "ไม่พบรายการที่ต้องการลบ", "success" if cur.rowcount else "warning")
    return redirect(url_for("dashboard"))


@app.get("/api/chart")
@login_required
def chart_data():
    user_id = session["user_id"]
    rows = get_db().execute("""
        SELECT substr(trans_date,1,7) month,
          SUM(CASE WHEN kind='รายรับ' THEN amount ELSE 0 END) income,
          SUM(CASE WHEN kind='รายจ่าย' THEN amount ELSE 0 END) expense
        FROM transactions
        WHERE user_id=?
        GROUP BY substr(trans_date,1,7)
        ORDER BY month
    """, (user_id,)).fetchall()
    selected_month = request.args.get("month", "").strip()
    category_sql = """
        SELECT category, SUM(amount) total
        FROM transactions
        WHERE user_id=? AND kind='รายจ่าย'
    """
    category_params = [user_id]
    if selected_month:
        try:
            datetime.strptime(selected_month, "%Y-%m")
            category_sql += " AND substr(trans_date,1,7)=?"
            category_params.append(selected_month)
        except ValueError:
            pass
    category_sql += " GROUP BY category ORDER BY total DESC"
    categories = get_db().execute(category_sql, category_params).fetchall()
    return {
        "labels": [format_thai_date(r["month"], include_day=False) for r in rows],
        "income": [round(r["income"], 2) for r in rows],
        "expense": [round(r["expense"], 2) for r in rows],
        "expense_categories": [r["category"] for r in categories],
        "expense_category_amounts": [round(r["total"], 2) for r in categories],
    }


@app.get("/export.xlsx")
@login_required
def export_excel():
    rows = filtered_transactions(session["user_id"])
    wb = Workbook()
    ws = wb.active
    ws.title = "รายรับรายจ่าย"
    ws.append(["วันที่", "ประเภท", "หมวดหมู่", "รายละเอียด", "จำนวนเงิน (บาท)"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2563EB")
        cell.alignment = Alignment(horizontal="center")
    for r in rows:
        ws.append([r["trans_date"], r["kind"], r["category"], r["description"], r["amount"]])
    for col, width in enumerate([16, 14, 22, 35, 20], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output, as_attachment=True,
        download_name=f"รายรับรายจ่าย_{date.today().isoformat()}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.errorhandler(400)
def bad_request(error):
    return render_template("error.html", code=400, message=getattr(error, "description", "คำขอไม่ถูกต้อง")), 400


@app.errorhandler(404)
def not_found(_error):
    return render_template("error.html", code=404, message="ไม่พบรายการที่ต้องการ หรือคุณไม่มีสิทธิ์เข้าถึง"), 404


# เรียกตอน import ด้วย เพื่อให้ Gunicorn บนโฮสต์ออนไลน์สร้างฐานข้อมูลได้
init_db()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5000)), debug=os.environ.get("FLASK_DEBUG") == "1")
