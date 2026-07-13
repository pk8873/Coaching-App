"""
Coaching Management System - Flask app.
Features: students by class, billing, payments (online/offline), receipts,
Telegram/WhatsApp notifications, dashboards with graphs, Excel export,
QR code for online payment, screenshot upload approval flow, PWA offline.
"""
import os
import io
import smtplib
import secrets
from datetime import datetime, date, timedelta
from email.message import EmailMessage
from functools import wraps

import requests
from flask import (
    Flask, render_template, request, redirect, url_for, flash,
    send_file, jsonify, abort, session
)
from flask_sqlalchemy import SQLAlchemy
from flask_login import (
    LoginManager, UserMixin, login_user, logout_user,
    login_required, current_user
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from sqlalchemy import func, extract
from openpyxl import Workbook
from dotenv import load_dotenv

load_dotenv()

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-secret-change-me")

db_url = os.environ.get("DATABASE_URL", "postgresql://coaching_db_z3qj_user:r9igJLLXXxFwcV433zvX35USiY2j699f@dpg-d9ah2j0458ps739lf3m0-a/coaching_db_z3qj").strip()
if db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)
if not db_url:
    db_url = "sqlite:///coaching.db"
app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024

UPLOAD_FOLDER = os.path.join(app.root_path, "static", "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"


# ---------- Models ----------
class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    email = db.Column(db.String(200), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    reset_token = db.Column(db.String(120))
    reset_expires = db.Column(db.DateTime)

    def set_password(self, pw):
        self.password_hash = generate_password_hash(pw)

    def check_password(self, pw):
        return check_password_hash(self.password_hash, pw)


class Setting(db.Model):
    key = db.Column(db.String(80), primary_key=True)
    value = db.Column(db.Text)


class ClassRoom(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), unique=True, nullable=False)
    fee = db.Column(db.Float, default=0.0)
    students = db.relationship("Student", backref="classroom", cascade="all, delete-orphan")


class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False, index=True)
    roll_no = db.Column(db.String(60))
    parent_name = db.Column(db.String(200))
    phone = db.Column(db.String(30))
    whatsapp = db.Column(db.String(30))
    email = db.Column(db.String(200))
    address = db.Column(db.Text)
    dob = db.Column(db.Date)
    gender = db.Column(db.String(20))
    admission_date = db.Column(db.Date, default=date.today)
    class_id = db.Column(db.Integer, db.ForeignKey("class_room.id"), nullable=False)
    monthly_fee = db.Column(db.Float, default=0.0)
    notes = db.Column(db.Text)
    bills = db.relationship("Bill", backref="student", cascade="all, delete-orphan")


class Bill(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey("student.id"), nullable=False)
    month = db.Column(db.Integer, nullable=False)   # 1-12
    year = db.Column(db.Integer, nullable=False)
    amount = db.Column(db.Float, nullable=False)
    paid_amount = db.Column(db.Float, default=0.0)
    status = db.Column(db.String(20), default="unpaid")  # unpaid, pending, paid
    mode = db.Column(db.String(20))  # online / offline
    screenshot = db.Column(db.String(255))
    note = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    paid_at = db.Column(db.DateTime)


# ---------- Helpers ----------
@login_manager.user_loader
def load_user(uid):
    return User.query.get(int(uid))


def get_setting(key, default=""):
    row = Setting.query.get(key)
    return row.value if row and row.value is not None else default


def set_setting(key, value):
    row = Setting.query.get(key)
    if not row:
        row = Setting(key=key, value=value)
        db.session.add(row)
    else:
        row.value = value
    db.session.commit()


def send_telegram(text, photo_path=None):
    token = get_setting("telegram_token") or os.environ.get("TELEGRAM_BOT_TOKEN", "")
    chat_id = get_setting("telegram_chat_id") or os.environ.get("TELEGRAM_CHAT_ID", "")
    if not token or not chat_id:
        return False, "Telegram not configured"
    try:
        if photo_path and os.path.exists(photo_path):
            with open(photo_path, "rb") as f:
                r = requests.post(
                    f"https://api.telegram.org/bot{token}/sendPhoto",
                    data={"chat_id": chat_id, "caption": text},
                    files={"photo": f}, timeout=15,
                )
        else:
            r = requests.post(
                f"https://api.telegram.org/bot{token}/sendMessage",
                data={"chat_id": chat_id, "text": text, "parse_mode": "HTML"},
                timeout=15,
            )
        return r.ok, r.text
    except Exception as e:
        return False, str(e)


def send_whatsapp(phone, message):
    """Uses CallMeBot free WhatsApp API. Student must have activated bot with their number."""
    apikey = get_setting("callmebot_apikey") or os.environ.get("CALLMEBOT_APIKEY", "")
    if not apikey or not phone:
        return False, "WhatsApp not configured"
    try:
        r = requests.get(
            "https://api.callmebot.com/whatsapp.php",
            params={"phone": phone, "text": message, "apikey": apikey},
            timeout=15,
        )
        return r.ok, r.text[:200]
    except Exception as e:
        return False, str(e)


def send_email(to, subject, body):
    host = os.environ.get("SMTP_HOST")
    if not host or not to:
        return False
    try:
        msg = EmailMessage()
        msg["From"] = os.environ.get("SMTP_FROM", os.environ.get("SMTP_USER", "no-reply@example.com"))
        msg["To"] = to
        msg["Subject"] = subject
        msg.set_content(body)
        with smtplib.SMTP(host, int(os.environ.get("SMTP_PORT", "587"))) as s:
            s.starttls()
            user = os.environ.get("SMTP_USER")
            pw = os.environ.get("SMTP_PASS")
            if user:
                s.login(user, pw or "")
            s.send_message(msg)
        return True
    except Exception as e:
        app.logger.warning("email failed: %s", e)
        return False


@app.context_processor
def inject_globals():
    return {
        "app_name": get_setting("app_name", "Coaching Manager"),
        "current_year": date.today().year,
    }


# ---------- Auth ----------
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        u = User.query.filter_by(username=request.form["username"].strip()).first()
        if u and u.check_password(request.form["password"]):
            login_user(u)
            return redirect(url_for("dashboard"))
        flash("Invalid credentials", "error")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


@app.route("/forgot", methods=["GET", "POST"])
def forgot():
    if request.method == "POST":
        email = request.form["email"].strip()
        u = User.query.filter_by(email=email).first()
        if u:
            u.reset_token = secrets.token_urlsafe(24)
            u.reset_expires = datetime.utcnow() + timedelta(hours=1)
            db.session.commit()
            link = request.host_url.rstrip("/") + url_for("reset", token=u.reset_token)
            sent = send_email(email, "Password reset", f"Reset your password: {link}")
            send_telegram(f"🔑 Password reset requested for {u.username}\nLink: {link}")
            if not sent:
                flash(f"Email not configured. Reset link: {link}", "info")
            else:
                flash("Reset link sent to your email.", "success")
        else:
            flash("If that email exists, a link was sent.", "info")
        return redirect(url_for("login"))
    return render_template("forgot.html")


@app.route("/reset/<token>", methods=["GET", "POST"])
def reset(token):
    u = User.query.filter_by(reset_token=token).first()
    if not u or not u.reset_expires or u.reset_expires < datetime.utcnow():
        flash("Invalid or expired token", "error")
        return redirect(url_for("login"))
    if request.method == "POST":
        u.set_password(request.form["password"])
        u.reset_token = None
        u.reset_expires = None
        db.session.commit()
        flash("Password updated. Please login.", "success")
        return redirect(url_for("login"))
    return render_template("reset.html")


# ---------- Dashboard ----------
@app.route("/")
@login_required
def dashboard():
    total_students = Student.query.count()
    total_classes = ClassRoom.query.count()
    total_paid = db.session.query(func.coalesce(func.sum(Bill.paid_amount), 0)).scalar() or 0
    total_due = db.session.query(
        func.coalesce(func.sum(Bill.amount - Bill.paid_amount), 0)
    ).filter(Bill.status != "paid").scalar() or 0

    # month-wise totals for current year
    yr = date.today().year
    monthly = [0] * 12
    rows = db.session.query(Bill.month, func.sum(Bill.paid_amount)).filter(
        Bill.year == yr, Bill.status == "paid"
    ).group_by(Bill.month).all()
    for m, s in rows:
        monthly[m - 1] = float(s or 0)

    # class-wise paid vs due
    class_stats = []
    for c in ClassRoom.query.order_by(ClassRoom.name).all():
        paid = db.session.query(func.coalesce(func.sum(Bill.paid_amount), 0)).join(Student).filter(Student.class_id == c.id).scalar() or 0
        due = db.session.query(func.coalesce(func.sum(Bill.amount - Bill.paid_amount), 0)).join(Student).filter(Student.class_id == c.id, Bill.status != "paid").scalar() or 0
        class_stats.append({
            "name": c.name,
            "students": len(c.students),
            "paid": float(paid),
            "due": float(due),
        })

    pending_bills = Bill.query.filter_by(status="pending").order_by(Bill.created_at.desc()).limit(10).all()

    total = (total_paid + total_due) or 1
    paid_pct = round((total_paid / total) * 100, 1)

    return render_template(
        "dashboard.html",
        total_students=total_students, total_classes=total_classes,
        total_paid=total_paid, total_due=total_due,
        monthly=monthly, class_stats=class_stats,
        pending_bills=pending_bills, paid_pct=paid_pct, year=yr,
    )


# ---------- Classes ----------
@app.route("/classes")
@login_required
def classes():
    q = ClassRoom.query.order_by(ClassRoom.name).all()
    return render_template("classes.html", classes=q)


@app.route("/classes/new", methods=["POST"])
@login_required
def class_new():
    name = request.form["name"].strip()
    fee = float(request.form.get("fee") or 0)
    if name:
        db.session.add(ClassRoom(name=name, fee=fee))
        db.session.commit()
        flash("Class added", "success")
    return redirect(url_for("classes"))


@app.route("/classes/<int:cid>/delete", methods=["POST"])
@login_required
def class_delete(cid):
    c = ClassRoom.query.get_or_404(cid)
    db.session.delete(c)
    db.session.commit()
    flash("Class deleted", "success")
    return redirect(url_for("classes"))


@app.route("/classes/<int:cid>")
@login_required
def class_view(cid):
    c = ClassRoom.query.get_or_404(cid)
    q = request.args.get("q", "").strip()
    students = Student.query.filter_by(class_id=cid)
    if q:
        students = students.filter(Student.name.ilike(f"%{q}%"))
    students = students.order_by(Student.name).all()
    return render_template("class_view.html", classroom=c, students=students, q=q)


# ---------- Students ----------
@app.route("/students")
@login_required
def students():
    q = request.args.get("q", "").strip()
    cid = request.args.get("class_id", type=int)
    query = Student.query
    if q:
        query = query.filter(Student.name.ilike(f"%{q}%"))
    if cid:
        query = query.filter_by(class_id=cid)
    result = query.order_by(Student.name).all()
    return render_template("students.html", students=result, q=q,
                           classes=ClassRoom.query.order_by(ClassRoom.name).all(),
                           cid=cid)


@app.route("/students/new", methods=["GET", "POST"])
@login_required
def student_new():
    classes_all = ClassRoom.query.order_by(ClassRoom.name).all()
    if request.method == "POST":
        try:
            dob = datetime.strptime(request.form["dob"], "%Y-%m-%d").date() if request.form.get("dob") else None
        except ValueError:
            dob = None
        s = Student(
            name=request.form["name"].strip(),
            roll_no=request.form.get("roll_no"),
            parent_name=request.form.get("parent_name"),
            phone=request.form.get("phone"),
            whatsapp=request.form.get("whatsapp") or request.form.get("phone"),
            email=request.form.get("email"),
            address=request.form.get("address"),
            dob=dob,
            gender=request.form.get("gender"),
            class_id=int(request.form["class_id"]),
            monthly_fee=float(request.form.get("monthly_fee") or 0),
            notes=request.form.get("notes"),
        )
        db.session.add(s)
        db.session.commit()
        flash("Student added", "success")
        return redirect(url_for("student_view", sid=s.id))
    return render_template("student_form.html", classes=classes_all, student=None)


@app.route("/students/<int:sid>/edit", methods=["GET", "POST"])
@login_required
def student_edit(sid):
    s = Student.query.get_or_404(sid)
    if request.method == "POST":
        s.name = request.form["name"].strip()
        s.roll_no = request.form.get("roll_no")
        s.parent_name = request.form.get("parent_name")
        s.phone = request.form.get("phone")
        s.whatsapp = request.form.get("whatsapp") or s.phone
        s.email = request.form.get("email")
        s.address = request.form.get("address")
        try:
            s.dob = datetime.strptime(request.form["dob"], "%Y-%m-%d").date() if request.form.get("dob") else None
        except ValueError:
            pass
        s.gender = request.form.get("gender")
        s.class_id = int(request.form["class_id"])
        s.monthly_fee = float(request.form.get("monthly_fee") or 0)
        s.notes = request.form.get("notes")
        db.session.commit()
        flash("Student updated", "success")
        return redirect(url_for("student_view", sid=s.id))
    return render_template("student_form.html", classes=ClassRoom.query.order_by(ClassRoom.name).all(), student=s)


@app.route("/students/<int:sid>")
@login_required
def student_view(sid):
    s = Student.query.get_or_404(sid)
    bills = Bill.query.filter_by(student_id=sid).order_by(Bill.year.desc(), Bill.month.desc()).all()
    yr = date.today().year
    monthly = [0] * 12
    for b in bills:
        if b.year == yr and b.status == "paid":
            monthly[b.month - 1] += b.paid_amount
    total_paid = sum(b.paid_amount for b in bills)
    total_due = sum((b.amount - b.paid_amount) for b in bills if b.status != "paid")
    return render_template("student_view.html", student=s, bills=bills,
                           monthly=monthly, year=yr,
                           total_paid=total_paid, total_due=total_due)


@app.route("/students/<int:sid>/delete", methods=["POST"])
@login_required
def student_delete(sid):
    s = Student.query.get_or_404(sid)
    db.session.delete(s)
    db.session.commit()
    flash("Student deleted", "success")
    return redirect(url_for("students"))


# ---------- Bills ----------
MONTH_NAMES = ["January", "February", "March", "April", "May", "June",
               "July", "August", "September", "October", "November", "December"]


@app.route("/students/<int:sid>/bills/new", methods=["POST"])
@login_required
def bill_new(sid):
    s = Student.query.get_or_404(sid)
    month = int(request.form["month"])
    year = int(request.form["year"])
    amount = float(request.form.get("amount") or s.monthly_fee or 0)
    existing = Bill.query.filter_by(student_id=sid, month=month, year=year).first()
    if existing:
        flash("Bill for that month already exists.", "error")
        return redirect(url_for("student_view", sid=sid))
    b = Bill(student_id=sid, month=month, year=year, amount=amount, status="unpaid")
    db.session.add(b)
    db.session.commit()

    # Notify student on WhatsApp + Telegram
    msg = (f"Hello {s.name},\nBill generated for {MONTH_NAMES[month-1]} {year}.\n"
           f"Amount: ₹{amount:.2f}\nStatus: Unpaid\nPay online or offline.\n"
           f"- {get_setting('app_name', 'Coaching Manager')}")
    if s.whatsapp:
        send_whatsapp(s.whatsapp, msg)
    send_telegram(f"🧾 New bill: {s.name} ({s.classroom.name}) — {MONTH_NAMES[month-1]} {year} ₹{amount:.2f}")
    flash("Bill created and student notified", "success")
    return redirect(url_for("student_view", sid=sid))


@app.route("/bills/<int:bid>/pay-offline", methods=["POST"])
@login_required
def bill_pay_offline(bid):
    b = Bill.query.get_or_404(bid)
    paid = float(request.form.get("paid_amount") or b.amount)
    b.paid_amount = paid
    b.mode = "offline"
    b.status = "paid" if paid >= b.amount else "pending"
    b.paid_at = datetime.utcnow()
    db.session.commit()
    _notify_paid(b)
    flash("Offline payment recorded", "success")
    return redirect(url_for("student_view", sid=b.student_id))


@app.route("/bills/<int:bid>/pay-online", methods=["GET", "POST"])
def bill_pay_online(bid):
    """Public page — student uploads payment screenshot."""
    b = Bill.query.get_or_404(bid)
    if request.method == "POST":
        f = request.files.get("screenshot")
        if not f or not f.filename:
            flash("Please upload payment screenshot", "error")
            return redirect(request.url)
        fname = f"bill_{b.id}_{int(datetime.utcnow().timestamp())}_{secure_filename(f.filename)}"
        path = os.path.join(app.config["UPLOAD_FOLDER"], fname)
        f.save(path)
        b.screenshot = fname
        b.mode = "online"
        b.status = "pending"
        b.note = request.form.get("note")
        db.session.commit()
        send_telegram(
            f"💰 Online payment submitted\nStudent: {b.student.name}\nClass: {b.student.classroom.name}\n"
            f"Bill: {MONTH_NAMES[b.month-1]} {b.year}\nAmount: ₹{b.amount:.2f}\nAwaiting approval.",
            photo_path=path,
        )
        return render_template("pay_thanks.html", bill=b)
    qr = get_setting("payment_qr")
    upi = get_setting("upi_id")
    return render_template("pay_online.html", bill=b, qr=qr, upi=upi,
                           month_name=MONTH_NAMES[b.month-1])


@app.route("/bills/<int:bid>/approve", methods=["POST"])
@login_required
def bill_approve(bid):
    b = Bill.query.get_or_404(bid)
    b.paid_amount = b.amount
    b.status = "paid"
    b.paid_at = datetime.utcnow()
    db.session.commit()
    _notify_paid(b)
    flash("Payment approved & receipt sent", "success")
    return redirect(request.referrer or url_for("dashboard"))


@app.route("/bills/<int:bid>/reject", methods=["POST"])
@login_required
def bill_reject(bid):
    b = Bill.query.get_or_404(bid)
    b.status = "unpaid"
    b.paid_amount = 0
    b.screenshot = None
    db.session.commit()
    if b.student.whatsapp:
        send_whatsapp(b.student.whatsapp,
                      f"Hi {b.student.name}, your payment for {MONTH_NAMES[b.month-1]} {b.year} "
                      f"could not be verified. Please retry or contact admin.")
    send_telegram(f"❌ Payment rejected: {b.student.name} — {MONTH_NAMES[b.month-1]} {b.year}")
    flash("Payment rejected", "success")
    return redirect(request.referrer or url_for("dashboard"))


@app.route("/bills/<int:bid>/delete", methods=["POST"])
@login_required
def bill_delete(bid):
    b = Bill.query.get_or_404(bid)
    sid = b.student_id
    db.session.delete(b)
    db.session.commit()
    return redirect(url_for("student_view", sid=sid))


def _notify_paid(b: Bill):
    s = b.student
    receipt_url = (os.environ.get("APP_BASE_URL", "").rstrip("/") or "") + url_for("receipt", bid=b.id)
    msg = (f"✅ Payment received\nStudent: {s.name}\nClass: {s.classroom.name}\n"
           f"Month: {MONTH_NAMES[b.month-1]} {b.year}\nAmount paid: ₹{b.paid_amount:.2f}\n"
           f"Mode: {b.mode or 'N/A'}\nReceipt: {receipt_url}")
    if s.whatsapp:
        send_whatsapp(s.whatsapp, msg)
    send_telegram(msg)


@app.route("/receipt/<int:bid>")
def receipt(bid):
    b = Bill.query.get_or_404(bid)
    return render_template("receipt.html", bill=b, month_name=MONTH_NAMES[b.month-1])


# ---------- Excel export ----------
@app.route("/export")
@login_required
def export_page():
    return render_template("export.html", classes=ClassRoom.query.order_by(ClassRoom.name).all(),
                           current_year=date.today().year)


@app.route("/export/run")
@login_required
def export_run():
    period = request.args.get("period", "monthly")  # monthly | yearly
    year = int(request.args.get("year") or date.today().year)
    month = request.args.get("month", type=int)
    class_id = request.args.get("class_id", type=int)

    q = Bill.query.join(Student).filter(Bill.year == year)
    if period == "monthly" and month:
        q = q.filter(Bill.month == month)
    if class_id:
        q = q.filter(Student.class_id == class_id)
    bills = q.order_by(Student.name, Bill.month).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Bills"
    ws.append(["Student", "Class", "Roll No", "Phone", "Month", "Year",
               "Amount", "Paid", "Due", "Status", "Mode", "Paid At"])
    for b in bills:
        ws.append([
            b.student.name, b.student.classroom.name, b.student.roll_no or "",
            b.student.phone or "", MONTH_NAMES[b.month - 1], b.year,
            b.amount, b.paid_amount, b.amount - b.paid_amount,
            b.status, b.mode or "",
            b.paid_at.strftime("%Y-%m-%d %H:%M") if b.paid_at else "",
        ])
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 16

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"bills_{year}" + (f"_{MONTH_NAMES[month-1]}" if month else "") + ".xlsx"
    return send_file(buf, download_name=fname, as_attachment=True,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------- Settings ----------
@app.route("/settings", methods=["GET", "POST"])
@login_required
def settings():
    if request.method == "POST":
        for k in ["app_name", "upi_id", "telegram_token", "telegram_chat_id", "callmebot_apikey"]:
            set_setting(k, request.form.get(k, "").strip())
        qr = request.files.get("qr")
        if qr and qr.filename:
            fname = "qr_" + secure_filename(qr.filename)
            qr.save(os.path.join(app.config["UPLOAD_FOLDER"], fname))
            set_setting("payment_qr", fname)
        # password change
        new_pw = request.form.get("new_password", "").strip()
        if new_pw:
            current_user.set_password(new_pw)
            db.session.commit()
        flash("Settings saved", "success")
        return redirect(url_for("settings"))
    return render_template("settings.html", s={
        "app_name": get_setting("app_name", "Coaching Manager"),
        "upi_id": get_setting("upi_id", ""),
        "telegram_token": get_setting("telegram_token", ""),
        "telegram_chat_id": get_setting("telegram_chat_id", ""),
        "callmebot_apikey": get_setting("callmebot_apikey", ""),
        "payment_qr": get_setting("payment_qr", ""),
    })


# ---------- PWA ----------
@app.route("/manifest.webmanifest")
def manifest():
    return jsonify({
        "name": get_setting("app_name", "Coaching Manager"),
        "short_name": "Coaching",
        "start_url": "/",
        "display": "standalone",
        "background_color": "#0f172a",
        "theme_color": "#0ea5e9",
        "icons": [
            {"src": "/static/icons/icon-192.png", "sizes": "192x192", "type": "image/png"},
            {"src": "/static/icons/icon-512.png", "sizes": "512x512", "type": "image/png"},
        ],
    })


@app.route("/sw.js")
def service_worker():
    return app.send_static_file("sw.js")


# ---------- Bootstrap ----------
def bootstrap():
    with app.app_context():
        db.create_all()
        if not User.query.first():
            u = User(
                username=os.environ.get("ADMIN_USERNAME", "admin"),
                email=os.environ.get("ADMIN_EMAIL", "admin@example.com"),
            )
            u.set_password(os.environ.get("ADMIN_PASSWORD", "admin123"))
            db.session.add(u)
            db.session.commit()
        if not get_setting("app_name"):
            set_setting("app_name", "Coaching Manager")


bootstrap()


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
