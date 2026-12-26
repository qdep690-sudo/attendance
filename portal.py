"""Login, employee view and admin screens."""
import hashlib
import hmac
import io
import os
import secrets
from datetime import date, datetime, time as clock, timedelta, timezone
from html import escape
from urllib.parse import urlencode

import psycopg2
from fastapi import APIRouter, Depends, Form, HTTPException, Query, Request
from fastapi.responses import HTMLResponse, RedirectResponse, Response
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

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


CSS = """
:root{--ink:#0f2537;--mute:#5c6b7a;--line:#dce6f0;--brand:#0470b9;--brand-dark:#035792;--soft:#e8f3fb}
*{box-sizing:border-box}body{margin:0;font-family:system-ui,'Segoe UI',sans-serif;background:#f4f8fc;color:var(--ink)}
header{background:#fff;border-bottom:3px solid var(--brand);box-shadow:0 1px 6px #0f25370d;
display:flex;flex-wrap:wrap;gap:12px;align-items:center;padding:12px 24px}
.brand{display:inline-flex;align-items:center;text-decoration:none;flex-shrink:0}
.brand img{height:34px;width:auto;display:block}
.who{display:flex;flex-direction:column;margin-right:auto;line-height:1.25}
.who b{font-size:15px;color:var(--ink)}.who span{font-size:12px;color:var(--mute)}
.nav-wrap{display:flex;flex-wrap:wrap;gap:6px;align-items:center}
header form{margin:0}
header nav{display:flex;flex-wrap:wrap;gap:6px;align-items:center}
header nav a{color:var(--ink);text-decoration:none;padding:7px 12px;border-radius:8px;font-weight:500;font-size:14px}
header nav a.on{background:var(--brand);color:#fff}
header nav a:hover:not(.on){background:var(--soft);color:var(--brand)}
main{max-width:1180px;margin:auto;padding:24px 16px}h1{margin:0 0 18px;font-size:25px}h2{font-size:17px;margin:0 0 12px}
.card{background:#fff;border:1px solid var(--line);border-radius:14px;padding:18px;margin-bottom:18px;
box-shadow:0 2px 8px #0f25370a}.row{display:flex;flex-wrap:wrap;gap:10px;align-items:flex-end;margin:0}
.stack{display:flex;flex-direction:column;gap:12px}.stack button{align-self:flex-start}
label{display:flex;flex-direction:column;font-size:12px;color:var(--mute);gap:4px}
input,select,textarea{font:inherit;font-size:14px;padding:9px 11px;border:1px solid #c9d6e3;border-radius:9px;background:#fff;color:var(--ink)}
textarea{width:100%;resize:vertical;min-height:68px}
button,.btn{font:inherit;font-size:14px;font-weight:600;padding:9px 16px;border:0;border-radius:9px;
background:var(--brand);color:#fff;cursor:pointer;text-decoration:none;display:inline-block}
button:hover,.btn:hover{background:var(--brand-dark)}
.alt{background:var(--soft);color:var(--brand)}.alt:hover{background:#d7ebfa}
.green{background:#059f06}.green:hover{background:#048205}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:14px;margin-bottom:18px}
.stats .card{margin:0}.stats span{color:var(--mute);font-size:13px}.stats strong{display:block;font-size:28px;color:var(--brand)}
.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:14px;white-space:nowrap}
th{text-align:left;font-size:12px;text-transform:uppercase;color:var(--mute);background:#f6f9fc}
th,td{padding:11px 12px;border-bottom:1px solid var(--line);vertical-align:top}tr:hover td{background:#f8fbff}
td form{display:inline-flex;gap:6px;margin-right:6px}
.pill{display:inline-block;padding:3px 10px;border-radius:99px;font-weight:600;font-size:13px}
.checkIn,.badge-ok{background:#e7f7e7;color:#067647}.breakOut{background:#fef4e0;color:#9a5b00}
.breakIn{background:#e8f3fb;color:#0470b9}.checkOut,.badge-miss{background:#fee4e2;color:#b42318}
.alert-warn{background:#fff8eb;border:1px solid #f8b041;border-left:4px solid #f8b041;color:#7a4b00;
border-radius:10px;padding:12px 14px;margin-bottom:14px;font-size:14px;line-height:1.45}
.task-head{display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between;margin-bottom:10px}
.task-head h2{margin:0}.sub{color:var(--mute);font-size:13px;margin:0 0 12px}
.task-text{white-space:pre-wrap;min-width:180px;max-width:420px;word-break:break-word;line-height:1.45}
.none{color:#b0bcc8}summary{cursor:pointer;font-weight:600}.empty{text-align:center;color:var(--mute);padding:28px}
.login{max-width:400px;margin:8vh auto;padding:0 12px}
.login-logo{display:block;max-width:220px;width:100%;height:auto;margin:4px auto 18px}
.login form{flex-direction:column;align-items:stretch}
.login h2{text-align:center;color:var(--mute);font-size:14px;font-weight:600;margin-bottom:16px}
@media (max-width:720px){
  header{padding:12px 14px;gap:10px}
  .brand img{height:28px}
  .who{order:1;min-width:120px}
  .nav-wrap{width:100%;order:2;justify-content:space-between}
  header nav{gap:4px}
  header nav a{padding:6px 10px;font-size:13px}
  main{padding:16px 12px}
  h1{font-size:21px}
  .card{padding:14px}
  .row{flex-direction:column;align-items:stretch}
  .row input,.row select,.row button,.row .btn,.stack button{width:100%;text-align:center}
}
"""


def page(title, body, user=None, active=""):
    header = ""
    if user:
        links = [("/", "My attendance")]
        if user["role"] == "admin":
            links = [("/admin/records", "Attendance"), ("/admin/tasks", "Tasks"), ("/admin/people", "People")] + links
        links.append(("/password", "Password"))
        nav = "".join(f'<a href="{u}" class="{"on" if u == active else ""}">{t}</a>' for u, t in links)
        today_label = f"{datetime.now(IST):%d %b %Y}"
        header = (f'<header><a class="brand" href="/"><img src="/static/logo.png" alt="LinQway"></a>'
                  f'<div class="who"><b>{escape(user["name"])}</b><span>{today_label}</span></div>'
                  f'<div class="nav-wrap"><nav>{nav}</nav>'
                  '<form method="post" action="/logout"><button class="alt">Log out</button></form></div></header>')
    else:
        body = f'<div class="login">{body}</div>'
    heading = f"<h1>{escape(title)}</h1>" if user else ""
    return HTMLResponse(f"""<!doctype html><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{escape(title)}</title>
<link rel="icon" type="image/png" href="/static/favicon.png">
<style>{CSS}</style>{header}<main>{heading}{body}</main>""")


def card(body, title=""):
    heading = f"<h2>{title}</h2>" if title else ""
    return f'<section class="card">{heading}{body}</section>'


def table(headers, rows, empty_msg="No records for these dates"):
    """Cells are HTML: escape any stored text before passing it in."""
    head = "".join(f"<th>{h}</th>" for h in headers)
    body = "".join("<tr>" + "".join(f"<td>{c}</td>" for c in row) + "</tr>" for row in rows)
    if not rows:
        body = f'<tr><td class="empty" colspan="{len(headers)}">{escape(empty_msg)}</td></tr>'
    return f'<div class="scroll"><table><tr>{head}</tr>{body}</table></div>'


def date_range(from_date, to_date):
    """Return (first day, last day); defaults to this month up to today."""
    today = datetime.now(IST).date()
    try:
        first = date.fromisoformat(from_date) if from_date else today.replace(day=1)
        last = date.fromisoformat(to_date) if to_date else max(today, first)
    except ValueError:
        raise HTTPException(400, "Invalid date")
    return min(first, last), max(first, last)


def bounds(first, last):
    start = datetime(first.year, first.month, first.day, tzinfo=IST)
    return start, datetime(last.year, last.month, last.day, tzinfo=IST) + timedelta(days=1)


def daily(rows):
    """One entry per person per day, newest day first."""
    days = {}
    for p in rows:
        if p["voided_by"]:
            continue
        t = p["punch_time"].astimezone(IST)
        entry = days.setdefault((t.date(), p["device_emp_no"]), {
            "date": t.date(), "code": p["emp_code"] or "",
            "name": p["name"] or p["device_name"] or f"Device ID {p['device_emp_no']}",
            **{k: [] for k in TYPES}})
        entry[p["punch_type"]].append(t.replace(second=0, microsecond=0))
    for e in days.values():
        for k in TYPES:
            e[k].sort()
        # Earliest check in and latest check out; every break is kept.
        e["checkIn"], e["checkOut"] = e["checkIn"][:1], e["checkOut"][-1:]
        breaks, out = timedelta(), None
        for t, kind in sorted([(t, "o") for t in e["breakOut"]] + [(t, "i") for t in e["breakIn"]],
                              key=lambda p: (p[0], p[1] == "i")):
            if kind == "o":
                out = out or t
            elif out:
                breaks, out = breaks + (t - out), None
        e["break"] = breaks or None
        complete = e["checkIn"] and e["checkOut"] and not out
        e["worked"] = e["checkOut"][0] - e["checkIn"][0] - breaks if complete else None
    return sorted(days.values(), key=lambda e: (-e["date"].toordinal(), e["name"].lower()))


def duration(value):
    if value is None:
        return '<span class="none">-</span>'
    minutes = int(value.total_seconds() // 60)
    return f"{minutes // 60}h {minutes % 60:02d}m"


def time_cells(entry):
    return [" ".join(f'<span class="pill {k}">{t:%I:%M %p}</span>' for t in entry[k])
            or '<span class="none">-</span>' for k in TYPES]


def filters(first, last, path, extra=""):
    today = datetime.now(IST).date()
    quick = [("Today", today, today), ("Last 7 days", today - timedelta(days=6), today),
             ("This month", today.replace(day=1), today)]
    links = "".join(f'<a class="btn alt" href="{path}?from={a}&to={b}">{t}</a>' for t, a, b in quick)
    return card(f"""<form class="row"><label>From<input type="date" name="from" value="{first}"></label>
<label>To<input type="date" name="to" value="{last}"></label>{extra}<button>Apply filter</button>{links}</form>""")


def stats(items):
    return '<div class="stats">' + "".join(
        f'<div class="card"><span>{t}</span><strong>{v}</strong></div>' for t, v in items) + "</div>"


HEADERS = [*TYPES.values(), "Break time", "Worked"]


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
    return page("Attendance login", card("""<img class="login-logo" src="/static/logo.png" alt="LinQway">
<h2>Attendance Portal</h2>
<form method="post" class="row">
<label>Employee ID<input name="emp_code" required autofocus></label>
<label>Password<input name="password" type="password" required></label><button>Log in</button></form>"""))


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
    return page("Attendance login", card('<img class="login-logo" src="/static/logo.png" alt="LinQway">'
                                         '<p>Login failed. After 5 wrong tries, wait 15 minutes.</p>'
                                         '<a class="btn" href="/login">Try again</a>'))


@router.post("/logout")
def logout(request: Request):
    request.session.clear()
    return redirect("/login")


def task_text_cell(value):
    if not value:
        return '<span class="none">-</span>'
    return f'<div class="task-text">{escape(value)}</div>'


@router.get("/")
def my_attendance(from_date: str = Query("", alias="from"), to_date: str = Query("", alias="to"),
                  user=Depends(current_user)):
    if user["role"] == "admin" and not user["device_emp_no"]:
        return redirect("/admin/records")
    first, last = date_range(from_date, to_date)
    days = daily(punches(*bounds(first, last), user["device_emp_no"] or ""))
    worked = sum((e["worked"] for e in days if e["worked"]), timedelta())
    rows = [[f"<b>{e['date']:%d %b %Y}</b> {e['date']:%a}", *time_cells(e),
             duration(e["break"]), duration(e["worked"])] for e in days]

    today = datetime.now(IST).date()
    today_start, today_end = bounds(today, today)
    checked_in_today = bool(user["device_emp_no"] and query(
        """SELECT 1 FROM attendance_punches
           WHERE device_emp_no = %s AND punch_type = 'checkIn'
             AND voided_by IS NULL AND punch_time >= %s AND punch_time < %s
           LIMIT 1""",
        (user["device_emp_no"], today_start, today_end)))
    today_rows = query("SELECT * FROM daily_tasks WHERE user_id = %s AND task_date = %s",
                       (user["id"], today))
    today_task = today_rows[0] if today_rows else None
    reminder = ""
    if checked_in_today and not today_task:
        reminder = ('<div class="alert-warn">'
                    '<b>Daily task report needed:</b> You checked in today and have not submitted your '
                    'tasks yet. Please enter at least one task before checking out (visible until midnight IST).'
                    '</div>')

    badge = ('<span class="pill badge-ok">Submitted</span>' if today_task
             else '<span class="pill badge-miss">Not submitted</span>')
    completed_val = escape(today_task["tasks_completed"]) if today_task else ""
    blockers_val = escape(today_task["blockers"] or "") if today_task else ""
    btn_label = "Update today's tasks" if today_task else "Save today's tasks"
    task_card = card(f"""<div class="task-head"><h2>What did you do today?</h2>{badge}</div>
<p class="sub">Entry for <b>{today:%d %b %Y}</b> (IST). You can edit today's entry until midnight IST.</p>
{reminder}<form class="stack" method="post" action="/tasks">
<label>Tasks completed (required)<textarea name="tasks_completed" required placeholder="List the tasks you completed today...">{completed_val}</textarea></label>
<label>Pending work or blockers (optional)<textarea name="blockers" placeholder="Optional: any pending items or blockers...">{blockers_val}</textarea></label>
<button>{btn_label}</button></form>""")

    past_tasks = query(
        """SELECT task_date, tasks_completed, blockers
           FROM daily_tasks
           WHERE user_id = %s AND task_date < %s
           ORDER BY task_date DESC
           LIMIT 60""",
        (user["id"], today))
    past_rows = [[f"<b>{t['task_date']:%d %b %Y}</b> {t['task_date']:%a}",
                  task_text_cell(t["tasks_completed"]),
                  task_text_cell(t["blockers"])] for t in past_tasks]

    body = (task_card +
            filters(first, last, "/") +
            stats([("Days present", len(days)), ("Hours worked", duration(worked))]) +
            card(table(["Date", *HEADERS], rows), "Attendance") +
            card(table(["Date", "Tasks completed", "Pending work / blockers"],
                       past_rows, "No past task reports yet"), "Past task reports (read only)"))
    return page(f"Hello, {user['name']}", body, user, "/")


@router.post("/tasks")
def save_task(tasks_completed: str = Form(), blockers: str = Form(""), user=Depends(current_user)):
    completed = tasks_completed.strip()
    if not completed:
        raise HTTPException(400, "Please enter at least one completed task")
    pending = blockers.strip() or None
    today = datetime.now(IST).date()
    query("""INSERT INTO daily_tasks (user_id, task_date, tasks_completed, blockers)
             VALUES (%s, %s, %s, %s)
             ON CONFLICT (user_id, task_date) DO UPDATE
             SET tasks_completed = EXCLUDED.tasks_completed,
                 blockers = EXCLUDED.blockers,
                 updated_at = now()""",
          (user["id"], today, completed, pending))
    return redirect("/")


@router.get("/password")
def password_form(user=Depends(current_user)):
    return page("Change password", card("""<form method="post" class="row">
<input name="old" type="password" placeholder="Current password" required>
<input name="new" type="password" placeholder="New password (8+)" minlength="8" required>
<button>Change</button></form>"""), user, "/password")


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
    form = """<form class="row" method="post" action="/admin/people">
<input name="emp_code" placeholder="Login ID" required> <input name="name" placeholder="Full name" required>
<select name="role"><option>employee</option><option>intern</option><option>admin</option></select>
<input name="device_emp_no" placeholder="Device ID">
<input name="password" type="password" placeholder="Temporary password" minlength="8" required>
<button>Add</button></form>"""
    return page("People", card(form, "Add a person") + card(table(["Login ID", "Name", "Role", "Device ID", "Actions"], rows)),
                user, "/admin/people")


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


def filtered(first, last, person):
    rows = punches(*bounds(first, last))
    return [p for p in rows if not person or p["device_emp_no"] == person]


@router.get("/admin/records")
def records(from_date: str = Query("", alias="from"), to_date: str = Query("", alias="to"),
            person: str = "", user=Depends(admin_user)):
    first, last = date_range(from_date, to_date)
    staff = query("SELECT name, device_emp_no FROM users WHERE device_emp_no IS NOT NULL ORDER BY name")

    def options(selected):
        return "".join(f'<option value="{escape(u["device_emp_no"])}"'
                       f'{" selected" if u["device_emp_no"] == selected else ""}>{escape(u["name"])}</option>'
                       for u in staff)

    entries = filtered(first, last, person)
    days = daily(entries)
    link = escape(urlencode({"from": first, "to": last, "person": person}))
    select = f'<label>Person<select name="person"><option value="">Everyone</option>{options(person)}</select></label>'
    export_button = f'<p><a class="btn green" href="/admin/export.xlsx?{link}">Download Excel</a></p>'
    summary = table(["Date", "Name", *HEADERS], [
        [f"{e['date']:%d %b %Y}", f"<b>{escape(e['name'])}</b>", *time_cells(e),
         duration(e["break"]), duration(e["worked"])] for e in days])

    types = "".join(f'<option value="{k}">{v}</option>' for k, v in TYPES.items())
    add = f"""<form class="row" method="post" action="/admin/records">
<label>Person<select name="device_emp_no">{options(person)}</select></label>
<label>Type<select name="punch_type">{types}</select></label>
<label>Date and time<input type="datetime-local" name="when" required></label>
<label>Reason<input name="note" required></label><button>Add record</button></form>"""

    log = []
    for p in reversed(entries):
        status = (f"Removed by {escape(p['voided_by'])}" if p["voided_by"] else
                  f'<form method="post" action="/admin/records/{p["id"]}/void">'
                  f'<input type="hidden" name="back" value="{link}">'
                  '<input name="note" placeholder="Reason" required><button class="alt">Remove</button></form>')
        source = f"Added by {escape(p['added_by'])}" if p["added_by"] else "Device"
        log.append([f"{p['punch_time'].astimezone(IST):%d %b %Y, %I:%M %p}",
                    escape(p["name"] or f"Unlinked ID {p['device_emp_no']}"),
                    f'<span class="pill {p["punch_type"]}">{TYPES[p["punch_type"]]}</span>',
                    source, escape(p["note"] or ""), status])

    body = (filters(first, last, "/admin/records", select) +
            stats([("People present", len({e["name"] for e in days})), ("Day records", len(days)),
                   ("Missing check out", sum(not e["checkOut"] for e in days))]) +
            card(export_button + summary, "Daily summary") +
            card(add, "Add a missed record") +
            card("<details><summary>All entries (correct or remove)</summary>" +
                 table(["Time", "Name", "Type", "Source", "Note", "Action"], log) + "</details>"))
    return page("Attendance", body, user, "/admin/records")


@router.post("/admin/records")
def add_record(device_emp_no: str = Form(), punch_type: str = Form(), when: datetime = Form(),
               note: str = Form(), user=Depends(admin_user)):
    if punch_type not in TYPES:
        raise HTTPException(400, "Unknown type")
    query("""INSERT INTO attendance_punches
             (device_emp_no,punch_time,punch_type,serial_no,added_by,note)
             VALUES (%s,%s,%s,-nextval('manual_serial'),%s,%s)""",
          (device_emp_no, when.replace(tzinfo=IST), punch_type, user["emp_code"], note))
    return redirect(f"/admin/records?from={when.date()}&to={when.date()}")


@router.post("/admin/records/{pid}/void")
def void_record(pid: int, note: str = Form(), back: str = Form(""), user=Depends(admin_user)):
    query("UPDATE attendance_punches SET voided_by=%s, note=%s WHERE id=%s AND voided_by IS NULL",
          (user["emp_code"], note, pid))
    return redirect("/admin/records?" + back)


@router.get("/admin/tasks")
def admin_tasks(from_date: str = Query("", alias="from"), to_date: str = Query("", alias="to"),
                emp: str = "", user=Depends(admin_user)):
    first, last = date_range(from_date, to_date)
    start, end = bounds(first, last)
    staff = query("SELECT emp_code, name FROM users WHERE role != 'admin' ORDER BY active DESC, name")
    options = "".join(
        f'<option value="{escape(u["emp_code"])}"'
        f'{" selected" if u["emp_code"] == emp else ""}>{escape(u["name"])}</option>'
        for u in staff)
    select = f'<label>Person<select name="emp"><option value="">Everyone</option>{options}</select></label>'

    task_sql = """SELECT t.task_date, t.tasks_completed, t.blockers, t.updated_at,
                         u.name, u.emp_code
                  FROM daily_tasks t
                  JOIN users u ON u.id = t.user_id
                  WHERE t.task_date >= %s AND t.task_date <= %s"""
    task_params = [first, last]
    if emp:
        task_sql += " AND u.emp_code = %s"
        task_params.append(emp)
    task_rows = query(task_sql + " ORDER BY t.task_date DESC, u.name", task_params)

    miss_sql = """SELECT DISTINCT (p.punch_time AT TIME ZONE 'Asia/Kolkata')::date AS task_date,
                         u.name, u.emp_code
                  FROM attendance_punches p
                  JOIN users u ON u.device_emp_no = p.device_emp_no
                  LEFT JOIN daily_tasks t ON t.user_id = u.id
                    AND t.task_date = (p.punch_time AT TIME ZONE 'Asia/Kolkata')::date
                  WHERE p.punch_time >= %s AND p.punch_time < %s
                    AND p.punch_type = 'checkIn'
                    AND p.voided_by IS NULL
                    AND u.active
                    AND u.role != 'admin'
                    AND t.id IS NULL"""
    miss_params = [start, end]
    if emp:
        miss_sql += " AND u.emp_code = %s"
        miss_params.append(emp)
    missing_rows = query(miss_sql + " ORDER BY task_date DESC, u.name", miss_params)

    link = escape(urlencode({"from": first, "to": last, "emp": emp}))
    export_button = f'<p><a class="btn green" href="/admin/export.xlsx?{link}">Download Excel</a></p>'
    missing_table = table(
        ["Date", "Name", "Login ID", "Status"],
        [[f"{m['task_date']:%d %b %Y}", f"<b>{escape(m['name'])}</b>", escape(m["emp_code"]),
          '<span class="pill badge-miss">Not submitted</span>'] for m in missing_rows],
        "Everyone who checked in has submitted")
    submitted_table = table(
        ["Date", "Name", "Login ID", "Tasks completed", "Pending work / blockers", "Updated"],
        [[f"{t['task_date']:%d %b %Y}", f"<b>{escape(t['name'])}</b>", escape(t["emp_code"]),
          task_text_cell(t["tasks_completed"]), task_text_cell(t["blockers"]),
          f"{t['updated_at'].astimezone(IST):%d %b %Y, %I:%M %p}"] for t in task_rows],
        "No task reports for these dates")

    body = (filters(first, last, "/admin/tasks", select) +
            stats([("Submitted reports", len(task_rows)), ("Checked in, not submitted", len(missing_rows))]) +
            card(missing_table, "Who hasn't submitted") +
            card(export_button + submitted_table, "Daily task reports"))
    return page("Daily tasks", body, user, "/admin/tasks")


def safe_excel(value):
    if isinstance(value, str) and value and value[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + value
    return value


def sheet(ws, headers, rows, widths):
    ws.append([safe_excel(h) for h in headers])
    for row in rows:
        ws.append([safe_excel(v) for v in row])
    for line in ws.iter_rows():
        for cell in line:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # never run stored text as a formula
                if "\n" in cell.value or len(cell.value) > 30:
                    cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
                else:
                    cell.alignment = Alignment(vertical="center", horizontal="center")
            else:
                cell.alignment = Alignment(vertical="center", horizontal="center")
                if isinstance(cell.value, datetime):
                    cell.number_format = "dd-mmm-yyyy hh:mm AM/PM"
                elif isinstance(cell.value, date):
                    cell.number_format = "dd-mmm-yyyy"
                elif isinstance(cell.value, clock):
                    cell.number_format = "hh:mm AM/PM"
                elif isinstance(cell.value, timedelta):
                    cell.number_format = "[h]:mm"
            cell.border = Border(bottom=Side(style="thin", color="D0D5DD"))
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0470B9")
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def excel_times(times):
    if len(times) == 1:
        return times[0].time()
    return ", ".join(f"{t:%I:%M %p}" for t in times) or None


@router.get("/admin/export.xlsx")
def export(from_date: str = Query("", alias="from"), to_date: str = Query("", alias="to"),
           person: str = "", emp: str = "", user=Depends(admin_user)):
    first, last = date_range(from_date, to_date)
    entries = [p for p in filtered(first, last, person) if not emp or p["emp_code"] == emp]

    task_sql = """SELECT t.task_date, t.tasks_completed, t.blockers, t.updated_at,
                         u.emp_code, u.name
                  FROM daily_tasks t
                  JOIN users u ON u.id = t.user_id
                  WHERE t.task_date >= %s AND t.task_date <= %s"""
    task_params = [first, last]
    if person:
        task_sql += " AND u.device_emp_no = %s"
        task_params.append(person)
    if emp:
        task_sql += " AND u.emp_code = %s"
        task_params.append(emp)
    task_rows = query(task_sql + " ORDER BY t.task_date DESC, u.name", task_params)
    task_map = {(t["task_date"], t["emp_code"]): t for t in task_rows}

    book = Workbook()
    book.active.title = "Daily summary"
    sheet(book.active, ["Date", "Day", "Login ID", "Name", *TYPES.values(),
                        "Break time", "Worked hours", "Tasks completed", "Pending / blockers"],
          [[e["date"], f"{e['date']:%A}", e["code"], e["name"], *[excel_times(e[k]) for k in TYPES],
            e["break"], e["worked"],
            (task_map.get((e["date"], e["code"])) or {}).get("tasks_completed"),
            (task_map.get((e["date"], e["code"])) or {}).get("blockers")]
           for e in daily(entries)],
          [15, 13, 14, 20, 14, 18, 18, 14, 13, 15, 42, 30])
    sheet(book.create_sheet("All entries"), ["Date and time", "Login ID", "Name", "Type", "Added by", "Note"],
          [[p["punch_time"].astimezone(IST).replace(tzinfo=None), p["emp_code"],
            p["name"] or p["device_name"], TYPES[p["punch_type"]], p["added_by"], p["note"]]
           for p in entries if not p["voided_by"]],
          [24, 14, 20, 14, 14, 30])
    sheet(book.create_sheet("Daily tasks"),
          ["Date", "Day", "Login ID", "Name", "Tasks completed", "Pending / blockers", "Updated (IST)"],
          [[t["task_date"], f"{t['task_date']:%A}", t["emp_code"], t["name"],
            t["tasks_completed"], t["blockers"],
            t["updated_at"].astimezone(IST).replace(tzinfo=None)]
           for t in task_rows],
          [15, 13, 14, 20, 44, 30, 22])
    out = io.BytesIO()
    book.save(out)
    return Response(out.getvalue(),
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="attendance-{first}-to-{last}.xlsx"'})
