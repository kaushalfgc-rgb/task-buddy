# ===============================================================
# TASK ASSIGNMENT WEBSITE - PRODUCTION VERSION (Supabase + Render)
# ===============================================================
# FEATURES
# ✔ Add Task requires Name + Password = Add
# ✔ Remove Task requires Name + Password = Remove
# ✔ Password hidden
# ✔ Duplicate task prevention popup
# ✔ Track who added / removed task
# ✔ Show date/time added
# ✔ Show date/time removed
# ✔ Logs all actions
# ✔ Equal task distribution
# ✔ Linked task rule (Glimpse Part 1&2 + File Check 12PM same person)
# ✔ Excel download
# ✔ Email support
# ✔ Modern UI
# ✔ Supabase PostgreSQL (permanent storage)
# ✔ Production-ready (Render.com deployment)
# ===============================================================

from flask import Flask, request, redirect, render_template_string, send_file
import os
import random
import logging
import tempfile
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

import smtplib
from email.message import EmailMessage

from supabase import create_client, Client

# ===============================================================
# APP CONFIG
# ===============================================================

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "taskbuddy-secret-2024")

# ---------------------------------------------------------------
# Supabase — set these in Render Environment Variables
# ---------------------------------------------------------------
SUPABASE_URL = os.environ.get("SUPABASE_URL")
SUPABASE_KEY = os.environ.get("SUPABASE_KEY")
supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

# ---------------------------------------------------------------
# Email Config — set these in Render Environment Variables
# ---------------------------------------------------------------
EMAIL_ADDRESS  = os.environ.get("EMAIL_ADDRESS",  "kaushal.fgc@gmail.com")
EMAIL_PASSWORD = os.environ.get("EMAIL_PASSWORD",  "liwt ehsx ctnm dryt")
CC_EMAIL       = os.environ.get("CC_EMAIL",        "kaushal.tank@fintechglobal.center")

#
# EMAIL_MAP = {
#     "kaushal":  "kaushal.tank@fintechglobal.center",
#     "vijay":    "kaushal.fgc@gmail.com",
#     "samarth":  "ktank@fintechglobal.center",
#     "jay":      "ktank@fintechglobal.center",
#     "klinton":  "ktank@fintechglobal.center",
#     "shivangi": "ktank@fintechglobal.center",
# }
#

# ---------------------------------------------------------------
# In-memory store for last assignment (per Render instance)
# ---------------------------------------------------------------
LAST_ASSIGNMENT = {}
LAST_FILE       = ""

# ===============================================================
# LOGGING  (stdout so Render shows logs in dashboard)
# ===============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)
logger = logging.getLogger(__name__)

# ===============================================================
# DATABASE FUNCTIONS
# ===============================================================

def load_tasks():
    """Fetch all tasks from Supabase ordered by id."""
    try:
        resp = supabase.table("tasks").select("*").order("id").execute()
        return resp.data
    except Exception as e:
        logger.error(f"load_tasks error: {e}")
        return []


def add_task_db(task: str, added_by: str, added_on: str):
    """Insert a new task row into Supabase."""
    supabase.table("tasks").insert({
        "task":     task,
        "added_by": added_by,
        "added_on": added_on
    }).execute()


def remove_task_db(task: str):
    """Delete task by name (case-insensitive via ilike)."""
    supabase.table("tasks").delete().ilike("task", task).execute()

def load_email_map():
    """Fetch email map from Supabase at runtime."""
    try:
        resp = supabase.table("email_map").select("*").execute()
        return {row["name"].lower(): row["email"] for row in resp.data}
    except Exception as e:
        logger.error(f"load_email_map error: {e}")
        return {}

# ===============================================================
# ASSIGNMENT LOGIC
# ===============================================================

def assign_tasks(names, task_objects):
    """
    Distribute tasks equally.
    Rule: 'Glimpse Part 1 & 2' and 'Glimpse File Check at 12 PM'
          always go to the SAME random person.
    """
    tasks       = [x["task"] for x in task_objects]
    assignments = {name: [] for name in names}

    special1 = "Glimpse Part 1 & 2"
    special2 = "Glimpse File Check at 12 PM"
    remaining = tasks.copy()

    if special1 in remaining and special2 in remaining:
        selected = random.choice(names)
        assignments[selected].extend([special1, special2])
        remaining.remove(special1)
        remaining.remove(special2)

    random.shuffle(remaining)

    for task in remaining:
        least = min(assignments, key=lambda x: len(assignments[x]))
        assignments[least].append(task)

    return assignments

# ===============================================================
# EXCEL
# ===============================================================

def create_excel(assignments):
    """Build a colour-coded Excel file and return its temp path."""
    today    = datetime.now().strftime("%d-%m-%Y")
    tmpdir   = tempfile.gettempdir()
    filepath = os.path.join(tmpdir, f"Task_Assignment_{today}.xlsx")

    rows = [
        [member, task]
        for member, tasks in assignments.items()
        for task in tasks
    ]

    df = pd.DataFrame(rows, columns=["Team Member", "Task"])
    df.to_excel(filepath, index=False)

    wb = load_workbook(filepath)
    ws = wb.active

    colors  = ["FFC7CE", "C6EFCE", "FFEB9C", "BDD7EE", "D9EAD3"]
    members = list(assignments.keys())
    cmap    = {m: colors[i % len(colors)] for i, m in enumerate(members)}

    for row in ws.iter_rows(min_row=2):
        member = row[0].value
        fill   = PatternFill(start_color=cmap[member],
                             end_color=cmap[member],
                             fill_type="solid")
        for cell in row:
            cell.fill = fill

    for cell in ws[1]:
        cell.font = Font(bold=True)

    wb.save(filepath)
    logger.info(f"Excel created: {filepath}")
    return filepath

# ===============================================================
# EMAIL
# ===============================================================

# def send_emails(assignments, filepath):
#     """Send individual task emails to each team member."""
#     today = datetime.now().strftime("%d-%m-%Y")

#     try:
#         smtp = smtplib.SMTP("smtp.gmail.com", 587)
#         smtp.starttls()
#         smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)

#         for member, task_list in assignments.items():
#             key      = member.lower()
#             receiver = EMAIL_MAP.get(key)

#             if not receiver:
#                 logger.warning(f"No email mapped for: {member}")
#                 continue

#             msg            = EmailMessage()
#             msg["Subject"] = f"Task Assignment - {today}"
#             msg["From"]    = EMAIL_ADDRESS
#             msg["To"]      = receiver
#             msg["Cc"]      = CC_EMAIL

#             body = (
#                 f"Hello {member},\n\n"
#                 f"Please find your assigned tasks for today:\n\n"
#                 + "\n".join(f"-> {t}" for t in task_list)
#                 + "\n\nExcel sheet attached.\n\nRegards,\nTask System"
#             )
#             msg.set_content(body)

#             with open(filepath, "rb") as f:
#                 msg.add_attachment(
#                     f.read(),
#                     maintype="application",
#                     subtype="octet-stream",
#                     filename=os.path.basename(filepath)
#                 )

#             smtp.send_message(msg)
#             logger.info(f"Email sent → {member} ({receiver})")

#         smtp.quit()

#     except Exception as e:
#         logger.error(f"Email error: {e}")

def send_emails(assignments, filepath):
    today    = datetime.now().strftime("%d-%m-%Y")
    EMAIL_MAP = load_email_map()          # ← fetch fresh from DB each time

    try:
        smtp = smtplib.SMTP("smtp.gmail.com", 587)
        smtp.starttls()
        smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)

        for member, task_list in assignments.items():
            key      = member.lower()
            receiver = EMAIL_MAP.get(key)

            if not receiver:
                logger.warning(f"No email mapped for: {member}")
                continue

            msg            = EmailMessage()
            msg["Subject"] = f"Task Assignment - {today}"
            msg["From"]    = EMAIL_ADDRESS
            msg["To"]      = receiver
            msg["Cc"]      = CC_EMAIL

            body = (
                f"Hello {member},\n\n"
                f"Please find your assigned tasks for today:\n\n"
                + "\n".join(f"-> {t}" for t in task_list)
                + "\n\nExcel sheet attached.\n\nRegards,\nTask System"
            )
            msg.set_content(body)

            with open(filepath, "rb") as f:
                msg.add_attachment(
                    f.read(),
                    maintype="application",
                    subtype="octet-stream",
                    filename=os.path.basename(filepath)
                )

            smtp.send_message(msg)
            logger.info(f"Email sent → {member} ({receiver})")

        smtp.quit()

    except Exception as e:
        logger.error(f"Email error: {e}")

# ===============================================================
# HTML TEMPLATES
# ===============================================================

HOME_HTML = '''
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Task Assignment Portal</title>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{font-family:Arial,sans-serif;background:#f1f2f6;padding:30px}
  .box{background:#fff;padding:30px;border-radius:15px;max-width:1100px;
       margin:auto;box-shadow:0 4px 15px rgba(0,0,0,0.1)}
  h1{color:#2c3e50;margin-bottom:5px}
  h3{color:#34495e;margin:25px 0 10px}
  hr{border:none;border-top:1px solid #eee;margin:25px 0}
  input,textarea{width:100%;padding:10px 12px;margin:6px 0;
                 border:1px solid #ccc;border-radius:8px;font-size:14px}
  textarea{height:60px;resize:vertical}
  button{padding:10px 22px;border:none;border-radius:8px;cursor:pointer;
         color:#fff;font-size:14px;font-weight:bold}
  .btn-green{background:#28a745}.btn-green:hover{background:#218838}
  .btn-red  {background:#dc3545}.btn-red:hover  {background:#c82333}
  .btn-blue {background:#007bff}.btn-blue:hover {background:#0069d9}
  table{width:100%;border-collapse:collapse;margin-top:10px;font-size:14px}
  th,td{border:1px solid #dee2e6;padding:10px;text-align:left}
  th{background:#007bff;color:#fff}
  tr:nth-child(even){background:#f8f9fa}
  .badge{display:inline-block;padding:2px 8px;border-radius:12px;
         font-size:12px;background:#e9ecef;color:#495057}
</style>
</head>
<body>
<div class="box">

  <h1>🗂️ Task Assignment Portal</h1>
  <p style="color:#888;margin-bottom:10px">Manage and assign daily OPS tasks</p>

  <h3>📋 Available Tasks</h3>
  <table>
    <tr><th>Task</th><th>Added By</th><th>Added On</th></tr>
    {% for row in tasks %}
    <tr>
      <td>{{row.task}}</td>
      <td><span class="badge">{{row.added_by}}</span></td>
      <td>{{row.added_on}}</td>
    </tr>
    {% endfor %}
  </table>

  <hr>

  <h3>👥 Assign Tasks to Team</h3>
  <form method="post" action="/assign">
    <input name="count" type="number" min="1"
           placeholder="Number of available team members today" required>
    <textarea name="names"
              placeholder="Enter names separated by comma  e.g.  Kaushal, Vijay, Jay"></textarea>
    <br>
    <button class="btn-blue" style="margin-top:8px">
      ⚡ Generate Assignments
    </button>
  </form>

  <hr>

  <h3>➕ Add Task</h3>
  <form method="post" action="/add">
    <input name="user"     placeholder="Your Name" required>
    <input name="password" type="password" placeholder="Password (= Add)" required>
    <input name="task"     placeholder="Enter new task name" required>
    <button class="btn-green" style="margin-top:8px">Add Task</button>
  </form>

  <hr>

  <h3>🗑️ Remove Task</h3>
  <form method="post" action="/remove">
    <input name="user"     placeholder="Your Name" required>
    <input name="password" type="password" placeholder="Password (= Remove)" required>
    <input name="task"     placeholder="Exact task name to remove" required>
    <button class="btn-red" style="margin-top:8px">Remove Task</button>
  </form>

</div>
</body>
</html>
'''

RESULT_HTML = '''
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Task Assignment Result</title>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{font-family:Arial,sans-serif;background:#eef2f7;padding:30px}
  .box{background:#fff;padding:30px;border-radius:15px;max-width:900px;
       margin:auto;box-shadow:0 4px 15px rgba(0,0,0,0.1)}
  h1{color:#2c3e50;margin-bottom:15px}
  h2{color:#007bff;margin:20px 0 8px}
  ul{list-style:none;padding:0}
  ul li{padding:8px 12px;background:#f8f9fa;border-left:4px solid #007bff;
        margin-bottom:6px;border-radius:4px;font-size:14px}
  .btn-green{display:inline-block;padding:12px 24px;border:none;
             background:#28a745;color:#fff;border-radius:8px;cursor:pointer;
             font-size:15px;font-weight:bold;text-decoration:none}
  .btn-green:hover{background:#218838}
  .back{display:inline-block;margin-top:15px;color:#007bff;text-decoration:none}
  .back:hover{text-decoration:underline}
</style>
</head>
<body>
<div class="box">

  <h1>✅ Assignment Result</h1>
  <p style="color:#555;margin-bottom:10px">Tasks assigned for today:</p>

  {% for user, tasks in assignments.items() %}
  <h2>👤 {{user}}</h2>
  <ul>
    {% for t in tasks %}<li>{{t}}</li>{% endfor %}
  </ul>
  {% endfor %}

  <br>
  <form method="get" action="/download">
    <button class="btn-green">📧 Send Emails &amp; Download Excel</button>
  </form>

  <a class="back" href="/">⬅ Back to Home</a>

</div>
</body>
</html>
'''

# ===============================================================
# ROUTES
# ===============================================================

@app.route("/")
def home():
    return render_template_string(HOME_HTML, tasks=load_tasks())


@app.route("/add", methods=["POST"])
def add():
    user     = request.form["user"].strip()
    password = request.form["password"]
    task     = request.form["task"].strip()

    if password != "Add":
        return "<script>alert('❌ Wrong Password');window.location='/'</script>"

    tasks = load_tasks()

    for row in tasks:
        if row["task"].lower() == task.lower():
            return "<script>alert('⚠️ Duplicate Task — Already Exists');window.location='/'</script>"

    now = datetime.now().strftime("%d-%m-%Y %I:%M %p")
    add_task_db(task, user, now)
    logger.info(f"{user} added task: {task}")

    return redirect("/")


@app.route("/remove", methods=["POST"])
def remove():
    user     = request.form["user"].strip()
    password = request.form["password"]
    task     = request.form["task"].strip()

    if password != "Remove":
        return "<script>alert('❌ Wrong Password');window.location='/'</script>"

    tasks = load_tasks()
    found = any(row["task"].lower() == task.lower() for row in tasks)

    if not found:
        return "<script>alert('⚠️ Task Not Found');window.location='/'</script>"

    remove_task_db(task)
    logger.info(f"{user} removed task: {task}")

    return redirect("/")


@app.route("/assign", methods=["POST"])
def assign():
    global LAST_ASSIGNMENT, LAST_FILE

    try:
        count = int(request.form["count"])
    except ValueError:
        return "<script>alert('Please enter a valid number');window.location='/'</script>"

    names = [x.strip() for x in request.form["names"].split(",") if x.strip()]

    if len(names) != count:
        return (
            f"<script>alert('Mismatch: you said {count} members "
            f"but entered {len(names)} names.');window.location='/'</script>"
        )

    tasks = load_tasks()

    if not tasks:
        return "<script>alert('No tasks found in database.');window.location='/'</script>"

    result       = assign_tasks(names, tasks)
    file         = create_excel(result)
    LAST_ASSIGNMENT = result
    LAST_FILE       = file

    return redirect("/result")


@app.route("/result")
def result():
    if not LAST_ASSIGNMENT:
        return redirect("/")
    return render_template_string(RESULT_HTML, assignments=LAST_ASSIGNMENT)


@app.route("/download")
def download():
    global LAST_FILE, LAST_ASSIGNMENT

    if not LAST_FILE or not os.path.exists(LAST_FILE):
        return "<script>alert('No file found. Please generate assignments first.');window.location='/'</script>"

    send_emails(LAST_ASSIGNMENT, LAST_FILE)
    return send_file(LAST_FILE, as_attachment=True)


# ===============================================================
# HEALTH CHECK  (Render pings this to keep service alive)
# ===============================================================

@app.route("/health")
def health():
    return {"status": "ok"}, 200


# ===============================================================
# RUN
# ===============================================================

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
