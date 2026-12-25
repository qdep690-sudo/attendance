"""Login, employee view and admin screens."""
import csv
import hashlib
import hmac
import io
import os
import secrets
from datetime import date, datetime, timedelta, timezone
from html import escape

import psycopg2
from fastapi import APIRouter, Depends, Form, HTTPException, Request
from fastapi.responses import HTMLResponse, RedirectResponse, Response

from db import query

router = APIRouter()
IST = timezone(timedelta(hours=5, minutes=30))
TYPES = {"checkIn": "Check in", "breakOut": "Break out",
         "breakIn": "Break in", "checkOut": "Check out"}


def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.scrypt(password.encode(), salt=salt.encode(), n=2**14, r=8, p=1)
    return f"{salt}${digest.hex()}"


def check_password(password, stored):
    return hmac.compare_digest(hash_password(password, stored.split("$")[0]), stored)


def current_user(request: Request):
    rows = query("SELECT * FROM users WHERE id=%s AND active", (request.session.get("uid"),))
    # A password reset signs out older sessions.
    if not rows or request.session.get("v") != rows[0]["password_hash"][-16:]:
        raise HTTPException(303, headers={"Location": "/login"})
    return rows[0]


def admin_user(user=Depends(current_user)):
    if user["role"] != "admin":
        raise HTTPException(403, "Admins only")
    return user


def sign_in(request, user_id, password_hash):
    request.session.clear()
    request.session.update(uid=user_id, v=password_hash[-16:])


def redirect(url):
    return RedirectResponse(url, status_code=303)


def page(title, body, user=None):
    nav = ""
    if user:
        links = '<a href="/">My attendance</a> <a href="/password">Password</a> '
        if user["role"] == "admin":
            links += '<a href="/admin/people">People</a> <a href="/admin/records">Records</a> '
        nav = f'<nav>{links}<form method="post" action="/logout"><button>Log out</button></form></nav>'
    return HTMLResponse(f"""<!doctype html><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{escape(title)}</title>
<style>body{{font-family:system-ui,sans-serif;max-width:960px;margin:auto;padding:16px}}
nav{{display:flex;gap:16px;flex-wrap:wrap;align-items:center}}form{{margin:8px 0}}
input,select,button{{font:inherit;padding:6px;margin:2px}}.scroll{{overflow-x:auto}}
table{{border-collapse:collapse;width:100%}}td,th{{border:1px solid #ccc;padding:6px;text-align:left}}
td form{{display:inline}}</style>{nav}<h1>{escape(title)}</h1>{body}""")


def table(headers, rows):
    """Cells are HTML: escape any stored text before passing it in."""
    head = "".join(f"<th>{h}</th>" for h in headers)
    body = "".join("<tr>" + "".join(f"<td>{c}</td>" for c in row) + "</tr>" for row in rows)
    return f'<div class="scroll"><table><tr>{head}</tr>{body}</table></div>'


def month_range(month):
    try:
        start = datetime.strptime(month or f"{datetime.now(IST):%Y-%m}", "%Y-%m").replace(tzinfo=IST)
    except ValueError:
        raise HTTPException(400, "Invalid month")
    return start, (start + timedelta(days=32)).replace(day=1)


def month_picker(start):
    return (f'<form><input type="month" name="month" value="{start:%Y-%m}">'
            '<button>Show</button></form>')


def punches(start, end, device_emp_no=None):
    sql = """SELECT p.*, u.name, u.emp_code FROM attendance_punches p
             LEFT JOIN users u ON u.device_emp_no = p.device_emp_no
             WHERE p.punch_time >= %s AND p.punch_time < %s"""
    params = [start, end]
    if device_emp_no is not None:
        sql += " AND p.device_emp_no = %s AND p.voided_by IS NULL"
        params.append(device_emp_no)
    return query(sql + " ORDER BY p.punch_time", params)


@router.get("/login")
def login_form():
    return page("Attendance login", """<form method="post">
<input name="emp_code" placeholder="Employee ID" required>
<input name="password" type="password" placeholder="Password" required><button>Log in</button></form>""")


@router.post("/login")
def login(request: Request, emp_code: str = Form(), password: str = Form()):
    emp_code = emp_code.strip()
    # Creates the first admin from ADMIN_PASSWORD while the users table is empty.
    if emp_code == "admin" and not query("SELECT 1 FROM users LIMIT 1"):
        if hmac.compare_digest(password.encode(), os.environ["ADMIN_PASSWORD"].encode()):
            query("INSERT INTO users (emp_code,name,role,password_hash) VALUES ('admin','Admin','admin',%s)",
                  (hash_password(password),))
    rows = query("""SELECT *, COALESCE(locked_until > now(), FALSE) AS locked
                    FROM users WHERE emp_code=%s AND active""", (emp_code,))
    if rows and not rows[0]["locked"]:
        user = rows[0]
        if check_password(password, user["password_hash"]):
            query("UPDATE users SET failed_logins=0 WHERE id=%s", (user["id"],))
            sign_in(request, user["id"], user["password_hash"])
            return redirect("/")
        query("""UPDATE users SET failed_logins = (failed_logins+1) %% 5,
                 locked_until = CASE WHEN failed_logins >= 4 THEN now() + interval '15 minutes'
                 ELSE locked_until END WHERE id=%s""", (user["id"],))
    return page("Attendance login", '<p>Login failed. After 5 wrong tries, wait 15 minutes.</p>'
                '<a href="/login">Try again</a>')


@router.post("/logout")
def logout(request: Request):
    request.session.clear()
    return redirect("/login")


@router.get("/")
def my_attendance(month: str = "", user=Depends(current_user)):
    start, end = month_range(month)
    days = {}
    for p in punches(start, end, user["device_emp_no"] or ""):
        t = p["punch_time"].astimezone(IST)
        days.setdefault(t.date(), {}).setdefault(p["punch_type"], []).append(f"{t:%H:%M}")
    rows = [[f"{d:%d %b, %a}"] + [", ".join(v.get(k, [])) or "-" for k in TYPES]
            for d, v in sorted(days.items(), reverse=True)]
    return page(f"{user['name']}: attendance",
                month_picker(start) + table(["Date", *TYPES.values()], rows), user)


@router.get("/password")
def password_form(user=Depends(current_user)):
    return page("Change password", """<form method="post">
<input name="old" type="password" placeholder="Current password" required>
<input name="new" type="password" placeholder="New password (8+)" minlength="8" required>
<button>Change</button></form>""", user)


@router.post("/password")
def change_password(request: Request, old: str = Form(), new: str = Form(), user=Depends(current_user)):
    if len(new) < 8 or not check_password(old, user["password_hash"]):
        raise HTTPException(400, "Wrong current password, or new one is under 8 characters")
    hashed = hash_password(new)
    query("UPDATE users SET password_hash=%s WHERE id=%s", (hashed, user["id"]))
    sign_in(request, user["id"], hashed)
    return redirect("/")


@router.get("/admin/people")
def people(user=Depends(admin_user)):
    rows = []
    for u in query("SELECT * FROM users ORDER BY active DESC, name"):
        actions = (f'<form method="post" action="/admin/people/{u["id"]}/reset">'
                   '<input name="password" type="password" placeholder="New password" minlength="8" required>'
                   '<button>Reset</button></form>')
        if u["id"] != user["id"]:
            actions += (f'<form method="post" action="/admin/people/{u["id"]}/toggle">'
                        f'<button>{"Disable" if u["active"] else "Enable"}</button></form>')
        rows.append([escape(u["emp_code"]), escape(u["name"]), u["role"],
                     escape(u["device_emp_no"] or "-"), actions])
    form = """<form method="post" action="/admin/people">
<input name="emp_code" placeholder="Login ID" required> <input name="name" placeholder="Full name" required>
<select name="role"><option>employee</option><option>intern</option><option>admin</option></select>
<input name="device_emp_no" placeholder="Device ID">
<input name="password" type="password" placeholder="Temporary password" minlength="8" required>
<button>Add</button></form>"""
    return page("People", form + table(["Login ID", "Name", "Role", "Device ID", ""], rows), user)


@router.post("/admin/people")
def add_person(emp_code: str = Form(), name: str = Form(), role: str = Form(),
               password: str = Form(), device_emp_no: str = Form(""), user=Depends(admin_user)):
    if len(password) < 8 or role not in ("employee", "intern", "admin"):
        raise HTTPException(400, "Check the role and use 8+ characters for the password")
    try:
        query("""INSERT INTO users (emp_code,name,role,device_emp_no,password_hash)
                 VALUES (%s,%s,%s,%s,%s)""",
              (emp_code.strip(), name.strip(), role, device_emp_no.strip() or None,
               hash_password(password)))
    except psycopg2.IntegrityError:
        raise HTTPException(400, "That login ID or device ID is already used")
    return redirect("/admin/people")


@router.post("/admin/people/{uid}/reset")
def reset_password(uid: int, password: str = Form(), user=Depends(admin_user)):
    if len(password) < 8:
        raise HTTPException(400, "Use 8+ characters")
    query("UPDATE users SET password_hash=%s, failed_logins=0, locked_until=NULL WHERE id=%s",
          (hash_password(password), uid))
    return redirect("/admin/people")


@router.post("/admin/people/{uid}/toggle")
def toggle(uid: int, user=Depends(admin_user)):
    if uid != user["id"]:
        query("UPDATE users SET active = NOT active WHERE id=%s", (uid,))
    return redirect("/admin/people")


@router.get("/admin/records")
def records(month: str = "", user=Depends(admin_user)):
    start, end = month_range(month)
    options = "".join(
        f'<option value="{escape(u["device_emp_no"])}">{escape(u["name"])}</option>'
        for u in query("SELECT name, device_emp_no FROM users WHERE device_emp_no IS NOT NULL ORDER BY name"))
    types = "".join(f'<option value="{k}">{v}</option>' for k, v in TYPES.items())
    form = f"""<form method="post" action="/admin/records"><select name="device_emp_no">{options}</select>
<select name="punch_type">{types}</select><input type="datetime-local" name="when" required>
<input name="note" placeholder="Reason" required><button>Add record</button></form>"""
    rows = []
    for p in reversed(punches(start, end)):
        status = (f"Removed by {escape(p['voided_by'])}" if p["voided_by"] else
                  f'<form method="post" action="/admin/records/{p["id"]}/void">'
                  '<input name="note" placeholder="Reason" required><button>Remove</button></form>')
        source = f"Added by {escape(p['added_by'])}" if p["added_by"] else "Device"
        rows.append([f"{p['punch_time'].astimezone(IST):%d %b %H:%M}",
                     escape(p["name"] or f"Unlinked ID {p['device_emp_no']}"),
                     TYPES[p["punch_type"]], source, escape(p["note"] or ""), status])
    export = f'<a href="/admin/export.csv?month={start:%Y-%m}">Export this month (CSV)</a>'
    return page("Records", month_picker(start) + export + form +
                table(["Time", "Name", "Type", "Source", "Note", ""], rows), user)


@router.post("/admin/records")
def add_record(device_emp_no: str = Form(), punch_type: str = Form(), when: datetime = Form(),
               note: str = Form(), user=Depends(admin_user)):
    if punch_type not in TYPES:
        raise HTTPException(400, "Unknown type")
    query("""INSERT INTO attendance_punches
             (device_emp_no,punch_time,punch_type,serial_no,added_by,note)
             VALUES (%s,%s,%s,-nextval('manual_serial'),%s,%s)""",
          (device_emp_no, when.replace(tzinfo=IST), punch_type, user["emp_code"], note))
    return redirect(f"/admin/records?month={when:%Y-%m}")


@router.post("/admin/records/{pid}/void")
def void_record(pid: int, note: str = Form(), user=Depends(admin_user)):
    query("UPDATE attendance_punches SET voided_by=%s, note=%s WHERE id=%s AND voided_by IS NULL",
          (user["emp_code"], note, pid))
    return redirect("/admin/records")


def safe_cell(value):
    """Stop spreadsheet programs from running a cell as a formula."""
    text = str(value or "")
    return "'" + text if text.startswith(("=", "+", "-", "@")) else text


@router.get("/admin/export.csv")
def export(month: str = "", user=Depends(admin_user)):
    start, end = month_range(month)
    out = io.StringIO()
    writer = csv.writer(out)
    writer.writerow(["Date", "Time", "Login ID", "Name", "Type", "Added by", "Note"])
    for p in punches(start, end):
        if p["voided_by"]:
            continue
        t = p["punch_time"].astimezone(IST)
        writer.writerow([f"{t:%Y-%m-%d}", f"{t:%H:%M:%S}"] + [safe_cell(v) for v in (
            p["emp_code"], p["name"] or p["device_name"], TYPES[p["punch_type"]],
            p["added_by"], p["note"])])
    return Response("\ufeff" + out.getvalue(), media_type="text/csv", headers={
        "Content-Disposition": f'attachment; filename="attendance-{start:%Y-%m}.csv"'})
