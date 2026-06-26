"""
מערכת ניהול חדר כושר - אפליקציית Web
כולל מערכת התחברות וניהול משתמשים
הפעלה: py app.py  ואז פתח http://localhost:5000
"""
from flask import Flask, render_template, request, redirect, url_for, flash, session
from functools import wraps
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os, json, hashlib

app = Flask(__name__)
app.secret_key = "gym_kosher_kasher_2026_secret"

EXCEL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gym_database.xlsx")
USERS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "users.json")

# שמות גיליונות
S_MEMBERS   = "מתאמנים"
S_MEMBTYPE  = "מנויים"
S_TRAINERS  = "מאמנים"
S_EXPENSES  = "הוצאות"

# שמות עמודות
F = {
    "first":"שם פרטי","last":"שם משפחה","id":"תעודת זהות",
    "bdate":"תאריך לידה","gender":"מגדר","email":"אימייל",
    "phone":"מספר טלפון","street":"רחוב","house":"מספר בית",
    "apt":"מספר דירה","years":"שנות חברות במועדון",
    "membtype":"סוג מנוי","vip":"VIP","startmonth":"חודש תחילת המנוי",
    "duration":"זמן המנוי","trainer":"מאמן אחראי","price":"עלות",
    "salary":"שכר חודשי","trtype":"סוג מאמן","exptype":"סוג הוצאה",
    "freq":"תדירות","amount":"סכום הוצאה","payments":"מספר תשלומים שנתי",
}

# ─── ניהול משתמשים ────────────────────────────────────────────
def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

def load_users():
    if not os.path.exists(USERS_FILE):
        default = {
            "admin": {"password": hash_password("admin123"), "role": "admin", "name": "מנהל מערכת"},
        }
        save_users(default)
        return default
    with open(USERS_FILE, "r", encoding="utf-8") as f:
        return json.load(f)

def save_users(users):
    with open(USERS_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=2)

# ─── הגנה על דפים ─────────────────────────────────────────────
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "username" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "username" not in session:
            return redirect(url_for("login"))
        if session.get("role") != "admin":
            flash("אין לך הרשאה לדף זה.", "error")
            return redirect(url_for("index"))
        return f(*args, **kwargs)
    return decorated

# ─── Excel helpers ────────────────────────────────────────────
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
ALT_FILL    = PatternFill("solid", fgColor="D6E4F0")
BORDER      = Border(
    left=Side(style="thin", color="B0C4DE"),
    right=Side(style="thin", color="B0C4DE"),
    top=Side(style="thin", color="B0C4DE"),
    bottom=Side(style="thin", color="B0C4DE"),
)

def load_wb():
    return openpyxl.load_workbook(EXCEL_FILE)

def save_wb(wb):
    wb.save(EXCEL_FILE)

def sheet_to_list(wb, name):
    ws   = wb[name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    headers = [str(h) if h is not None else "" for h in rows[0]]
    data    = [dict(zip(headers, row)) for row in rows[1:]
               if any(v is not None for v in row)]
    return headers, data

def style_sheet(ws, headers, data):
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
    ws.row_dimensions[1].height = 20
    for row_idx, record in enumerate(data, 2):
        fill = ALT_FILL if row_idx % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=record.get(h))
            cell.fill = fill
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = BORDER
    for col_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            (len(str(ws.cell(row=r, column=col_idx).value or ""))
             for r in range(1, len(data) + 2)), default=10)
        ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

def rewrite_sheet(wb, sheet_name, headers, data):
    idx = wb.sheetnames.index(sheet_name) if sheet_name in wb.sheetnames else len(wb.sheetnames)
    if sheet_name in wb.sheetnames:
        wb.remove(wb[sheet_name])
    ws = wb.create_sheet(title=sheet_name, index=idx)
    style_sheet(ws, headers, data)

# ═══════════════════════════════════════════════════════════════
# התחברות / התנתקות
# ═══════════════════════════════════════════════════════════════
@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username","").strip()
        password = request.form.get("password","").strip()
        users = load_users()

        if username in users and users[username]["password"] == hash_password(password):
            session["username"] = username
            session["role"]     = users[username]["role"]
            session["name"]     = users[username].get("name", username)
            flash(f"ברוך הבא, {session['name']}!", "success")
            return redirect(url_for("index"))
        else:
            flash("שם משתמש או סיסמה שגויים.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    flash("התנתקת בהצלחה.", "success")
    return redirect(url_for("login"))

# ═══════════════════════════════════════════════════════════════
# שינוי סיסמה (כל משתמש)
# ═══════════════════════════════════════════════════════════════
@app.route("/change-password", methods=["GET","POST"])
@login_required
def change_password():
    if request.method == "POST":
        current  = request.form.get("current","").strip()
        new_pass = request.form.get("new_pass","").strip()
        confirm  = request.form.get("confirm","").strip()
        users    = load_users()
        username = session["username"]

        if users[username]["password"] != hash_password(current):
            flash("הסיסמה הנוכחית שגויה.", "error")
        elif len(new_pass) < 4:
            flash("הסיסמה החדשה חייבת להכיל לפחות 4 תווים.", "error")
        elif new_pass != confirm:
            flash("הסיסמאות החדשות לא תואמות.", "error")
        else:
            users[username]["password"] = hash_password(new_pass)
            save_users(users)
            flash("הסיסמה שונתה בהצלחה!", "success")
            return redirect(url_for("index"))
    return render_template("change_password.html")

# ═══════════════════════════════════════════════════════════════
# ניהול משתמשים (אדמין בלבד)
# ═══════════════════════════════════════════════════════════════
@app.route("/users")
@admin_required
def users_list():
    users = load_users()
    return render_template("users.html", users=users)

@app.route("/users/add", methods=["GET","POST"])
@admin_required
def add_user():
    if request.method == "POST":
        username = request.form.get("username","").strip()
        password = request.form.get("password","").strip()
        name     = request.form.get("name","").strip()
        role     = request.form.get("role","user").strip()
        users    = load_users()

        if not username or not password:
            flash("יש למלא שם משתמש וסיסמה.", "error")
        elif username in users:
            flash(f"משתמש '{username}' כבר קיים.", "error")
        else:
            users[username] = {
                "password": hash_password(password),
                "role": role,
                "name": name or username
            }
            save_users(users)
            flash(f"המשתמש '{name or username}' נוצר בהצלחה!", "success")
            return redirect(url_for("users_list"))
    return render_template("add_user.html")

@app.route("/users/<username>/reset", methods=["POST"])
@admin_required
def reset_user_password(username):
    users = load_users()
    if username in users:
        new_pass = request.form.get("new_pass","1234").strip()
        users[username]["password"] = hash_password(new_pass)
        save_users(users)
        flash(f"סיסמת '{username}' אופסה ל: {new_pass}", "success")
    return redirect(url_for("users_list"))

@app.route("/users/<username>/delete", methods=["POST"])
@admin_required
def delete_user(username):
    users = load_users()
    if username == session["username"]:
        flash("לא ניתן למחוק את עצמך.", "error")
    elif username in users:
        del users[username]
        save_users(users)
        flash(f"המשתמש '{username}' נמחק.", "success")
    return redirect(url_for("users_list"))

# ═══════════════════════════════════════════════════════════════
# דף הבית
# ═══════════════════════════════════════════════════════════════
@app.route("/")
@login_required
def index():
    wb = load_wb()
    _, members  = sheet_to_list(wb, S_MEMBERS)
    _, membtype = sheet_to_list(wb, S_MEMBTYPE)
    _, trainers = sheet_to_list(wb, S_TRAINERS)
    _, expenses = sheet_to_list(wb, S_EXPENSES)

    total_members  = len([m for m in members if m.get(F["id"])])
    vip_count      = sum(1 for m in members if str(m.get(F["vip"])) in ("1","True"))
    monthly_income = sum(
        int(mt.get(F["price"]) or 0) *
        sum(1 for m in members if m.get(F["membtype"]) == mt.get(F["membtype"]))
        for mt in membtype
    )
    monthly_expense = sum(
        int(e.get(F["amount"]) or 0) / max(int(e.get(F["payments"]) or 1), 1)
        for e in expenses
    )
    stats = {
        "total_members": total_members, "vip_count": vip_count,
        "monthly_income": monthly_income, "monthly_expense": round(monthly_expense),
        "profit": round(monthly_income - monthly_expense),
        "trainers_count": len(trainers),
    }
    return render_template("index.html", stats=stats)

@app.route("/members")
@login_required
def members():
    wb = load_wb()
    _, members  = sheet_to_list(wb, S_MEMBERS)
    _, membtype = sheet_to_list(wb, S_MEMBTYPE)
    search = request.args.get("q","").strip().lower()
    mt_filter = request.args.get("mt","").strip()
    vip_filter = request.args.get("vip","").strip()

    filtered = []
    for m in members:
        if not m.get(F["id"]):
            continue
        full = f"{m.get(F['first'],'')} {m.get(F['last'],'')} {m.get(F['id'],'')}".lower()
        if search and search not in full:
            continue
        if mt_filter and m.get(F["membtype"]) != mt_filter:
            continue
        if vip_filter == "1" and str(m.get(F["vip"])) not in ("1","True"):
            continue
        filtered.append(m)

    membtype_names = [mt.get(F["membtype"]) for mt in membtype]
    return render_template("members.html", members=filtered,
                           membtype_names=membtype_names,
                           search=search, mt_filter=mt_filter,
                           vip_filter=vip_filter, F=F)

@app.route("/register", methods=["GET","POST"])
@login_required
def register():
    wb = load_wb()
    _, membtype = sheet_to_list(wb, S_MEMBTYPE)
    _, trainers = sheet_to_list(wb, S_TRAINERS)

    if request.method == "POST":
        headers, members = sheet_to_list(wb, S_MEMBERS)
        idn = request.form.get("id","").strip()
        if any(str(m.get(F["id"])) == idn for m in members):
            flash(f"מתאמן עם ת.ז. {idn} כבר קיים במערכת!", "error")
            return render_template("register.html", membtype=membtype, trainers=trainers, F=F)

        new = {h: None for h in headers}
        new.update({
            F["first"]:request.form.get("first","").strip(),
            F["last"]:request.form.get("last","").strip(),
            F["id"]:idn,
            F["bdate"]:request.form.get("bdate","").strip(),
            F["gender"]:request.form.get("gender","").strip(),
            F["email"]:request.form.get("email","").strip(),
            F["phone"]:request.form.get("phone","").strip(),
            F["street"]:request.form.get("street","").strip(),
            F["house"]:int(request.form.get("house",0) or 0),
            F["apt"]:int(request.form.get("apt",0) or 0),
            F["years"]:0,
            F["membtype"]:request.form.get("membtype","").strip(),
            F["vip"]:1 if request.form.get("vip") else 0,
            F["startmonth"]:request.form.get("startmonth","").strip(),
            F["duration"]:request.form.get("duration","").strip(),
            F["trainer"]:request.form.get("trainer","").strip(),
        })
        members.append(new)
        rewrite_sheet(wb, S_MEMBERS, headers, members)
        save_wb(wb)
        flash(f"המתאמן {new[F['first']]} {new[F['last']]} נרשם בהצלחה!", "success")
        return redirect(url_for("members"))
    return render_template("register.html", membtype=membtype, trainers=trainers, F=F)

@app.route("/member/<idn>/edit", methods=["GET","POST"])
@login_required
def edit_member(idn):
    wb = load_wb()
    headers, members = sheet_to_list(wb, S_MEMBERS)
    _, membtype = sheet_to_list(wb, S_MEMBTYPE)
    _, trainers = sheet_to_list(wb, S_TRAINERS)
    member = next((m for m in members if str(m.get(F["id"])) == idn), None)
    if not member:
        flash("מתאמן לא נמצא.", "error")
        return redirect(url_for("members"))
    if request.method == "POST":
        member[F["email"]]    = request.form.get("email","").strip()
        member[F["phone"]]    = request.form.get("phone","").strip()
        member[F["street"]]   = request.form.get("street","").strip()
        member[F["membtype"]] = request.form.get("membtype","").strip()
        member[F["trainer"]]  = request.form.get("trainer","").strip()
        member[F["vip"]]      = 1 if request.form.get("vip") else 0
        rewrite_sheet(wb, S_MEMBERS, headers, members)
        save_wb(wb)
        flash("פרטי המתאמן עודכנו בהצלחה!", "success")
        return redirect(url_for("members"))
    return render_template("edit_member.html", member=member,
                           membtype=membtype, trainers=trainers, F=F)

@app.route("/member/<idn>/delete", methods=["POST"])
@login_required
def delete_member(idn):
    wb = load_wb()
    headers, members = sheet_to_list(wb, S_MEMBERS)
    members = [m for m in members if str(m.get(F["id"])) != idn]
    rewrite_sheet(wb, S_MEMBERS, headers, members)
    save_wb(wb)
    flash("המתאמן הוסר מהמערכת.", "success")
    return redirect(url_for("members"))

@app.route("/reports")
@login_required
def reports():
    wb = load_wb()
    _, members  = sheet_to_list(wb, S_MEMBERS)
    _, membtype = sheet_to_list(wb, S_MEMBTYPE)
    _, trainers = sheet_to_list(wb, S_TRAINERS)
    _, expenses = sheet_to_list(wb, S_EXPENSES)

    membtype_report = []
    for mt in membtype:
        name  = mt.get(F["membtype"])
        price = int(mt.get(F["price"]) or 0)
        count = sum(1 for m in members if m.get(F["membtype"]) == name)
        membtype_report.append({"name":name,"price":price,"count":count,"income":count*price})

    trainer_report = []
    for t in trainers:
        tid   = str(t.get(F["id"]))
        count = sum(1 for m in members if str(m.get(F["trainer"])) == tid)
        trainer_report.append({
            "id":tid, "name":f"{t.get(F['first'],'')} {t.get(F['last'],'')}",
            "type":t.get(F["trtype"],""), "salary":int(t.get(F["salary"]) or 0),
            "trainees":count,
        })

    expense_report = []
    total_expense  = 0
    for e in expenses:
        amount  = int(e.get(F["amount"]) or 0)
        pays    = max(int(e.get(F["payments"]) or 1), 1)
        monthly = round(amount / pays)
        total_expense += monthly
        expense_report.append({"type":e.get(F["exptype"],""),"freq":e.get(F["freq"],""),
                                "amount":amount,"monthly":monthly})

    total_income = sum(r["income"] for r in membtype_report)
    return render_template("reports.html",
                           membtype_report=membtype_report, trainer_report=trainer_report,
                           expense_report=expense_report, total_income=total_income,
                           total_expense=total_expense, profit=total_income-total_expense)

@app.route("/trainers")
@login_required
def trainers():
    wb = load_wb()
    _, trainers = sheet_to_list(wb, S_TRAINERS)
    _, members  = sheet_to_list(wb, S_MEMBERS)
    data = []
    for t in trainers:
        tid   = str(t.get(F["id"]))
        count = sum(1 for m in members if str(m.get(F["trainer"])) == tid)
        data.append({**t, "trainees": count})
    return render_template("trainers.html", trainers=data, F=F)

if __name__ == "__main__":
    import webbrowser, threading
    load_users()  # יוצר קובץ משתמשים אם לא קיים
    def open_browser():
        import time; time.sleep(1)
        webbrowser.open("http://localhost:5000")
    threading.Thread(target=open_browser, daemon=True).start()
    print("=" * 45)
    print("  מערכת ניהול חדר כושר")
    print("  פותח דפדפן אוטומטית...")
    print("  לעצור: Ctrl+C")
    print("=" * 45)
    app.run(debug=False, port=5000)
