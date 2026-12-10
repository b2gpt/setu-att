"""
Telegram Attendance Bot (Class, Student and Monthly Attendance, PDF me date+time)
-----------------------------------------------------------------------------
Install:  pip install "python-telegram-bot>=20" reportlab
Run:      set BOT_TOKEN / OWNER_ID / BACKUP_CHANNEL_ID phir python attendance_bot_v6.py

Mini App ke liye (extra):  pip install aiohttp  +  HTTPS URL (WEBAPP_URL)

Commands:
  /attendance            -> Open Mini App
  /app                   -> Open Mini App
  /grant <id | @user>    -> permission do (sirf owner)
  /remove <id | @user>   -> permission hatao (sirf owner)
  /list                  -> permission wale users (sirf owner)
  /myid                  -> apni Telegram ID
  /add <class name>      -> class banaye aur student entries start kare
  /done                  -> student entries khatam kare
  /remove_student <roll> [class] -> student aur uski attendance remove kare
  /submit [class name]   -> selected class ke liye attendance submit guide
  /backup [month]        -> monthly PDF + Excel; e.g. /backup April ya /backup last 3 months

Backup:   Private Telegram channel me bot ko admin banao aur uska ID BACKUP_CHANNEL_ID me set karo.
"""

import hashlib
import hmac
import io
import json
import os
import sqlite3
import time
import calendar
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone, time as dt_time
from urllib.parse import parse_qsl

from aiohttp import web
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Update,
    WebAppInfo,
)
from telegram.error import TelegramError
from telegram.ext import (
    Application,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

BOT_TOKEN = os.environ["BOT_TOKEN"]
OWNER_ID = int(os.environ["OWNER_ID"])
BACKUP_CHANNEL_ID = int(os.environ["BACKUP_CHANNEL_ID"])
WEBAPP_URL = os.environ.get("WEBAPP_URL", "").strip().rstrip("/")  # https://....
PORT = int(os.environ.get("PORT", "8080"))
IST = timezone(timedelta(hours=5, minutes=30))  # tzdata ki zaroorat nahi
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
COACHING_NAME = os.environ.get("COACHING_NAME", "Success Setu").strip() or "Success Setu"

# ------------------------------------------------------------------ database
db = sqlite3.connect(os.path.join(BASE_DIR, "bot.db"), check_same_thread=False)
db.execute("CREATE TABLE IF NOT EXISTS allowed (user_id INTEGER PRIMARY KEY)")
db.execute("CREATE TABLE IF NOT EXISTS seen (user_id INTEGER PRIMARY KEY, username TEXT)")
db.execute("""CREATE TABLE IF NOT EXISTS classes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE,
    created_at TEXT NOT NULL
)""")
db.execute("""CREATE TABLE IF NOT EXISTS students (
    class_id INTEGER NOT NULL,
    roll TEXT NOT NULL,
    name TEXT NOT NULL,
    PRIMARY KEY(class_id, roll),
    FOREIGN KEY(class_id) REFERENCES classes(id) ON DELETE CASCADE
)""")
db.execute("""CREATE TABLE IF NOT EXISTS attendance (
    class_id INTEGER NOT NULL,
    attendance_date TEXT NOT NULL,
    roll TEXT NOT NULL,
    PRIMARY KEY(class_id, attendance_date, roll),
    FOREIGN KEY(class_id) REFERENCES classes(id) ON DELETE CASCADE
)""")
db.execute("""CREATE TABLE IF NOT EXISTS active_add (
    user_id INTEGER PRIMARY KEY,
    class_id INTEGER NOT NULL,
    FOREIGN KEY(class_id) REFERENCES classes(id) ON DELETE CASCADE
)""")
db.commit()


def is_allowed(uid: int) -> bool:
    if uid == OWNER_ID:
        return True
    return db.execute("SELECT 1 FROM allowed WHERE user_id=?", (uid,)).fetchone() is not None


def remember(update: Update):
    u = update.effective_user
    if u:
        db.execute(
            "INSERT OR REPLACE INTO seen(user_id, username) VALUES(?,?)",
            (u.id, (u.username or "").lower()),
        )
        db.commit()


async def track_users(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)


def resolve_target(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = update.message
    if msg.reply_to_message and msg.reply_to_message.from_user:
        return msg.reply_to_message.from_user.id
    if not context.args:
        return None
    arg = context.args[0].strip()
    if arg.lstrip("-").isdigit():
        return int(arg)
    row = db.execute(
        "SELECT user_id FROM seen WHERE username=?", (arg.lstrip("@").lower(),)
    ).fetchone()
    return row[0] if row else None


# ------------------------------------------------------------------ admin cmds
async def myid(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    await update.message.reply_text(f"Aapki ID: {update.effective_user.id}")


async def grant(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if update.effective_user.id != OWNER_ID:
        return await update.message.reply_text("⛔ Sirf @B2GPT Access Granted.")
    uid = resolve_target(update, context)
    if uid is None:
        return await update.message.reply_text(
            "Usage: /grant <id> ya /grant @username\n"
            "(@username tabhi chalega jab us user ne bot ko ek baar message kiya ho. "
            "Warna ID do, ya uske message pe reply karke /grant likho.)"
        )
    db.execute("INSERT OR IGNORE INTO allowed(user_id) VALUES(?)", (uid,))
    db.commit()
    await update.message.reply_text(f"✅ Access Granted: {uid}")


async def remove(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if update.effective_user.id != OWNER_ID:
        return await update.message.reply_text("⛔ Sirf @B2GPT Access Removed.")
    uid = resolve_target(update, context)
    if uid is None:
        return await update.message.reply_text("Usage: /remove <id> ya /remove @username")
    db.execute("DELETE FROM allowed WHERE user_id=?", (uid,))
    db.commit()
    await update.message.reply_text(f"🗑 Access Removed: {uid}")


async def users(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if update.effective_user.id != OWNER_ID:
        return await update.message.reply_text("⛔ Sirf @B2GPT granted users List.")
    rows = db.execute(
        "SELECT a.user_id, COALESCE(s.username,'') FROM allowed a "
        "LEFT JOIN seen s ON s.user_id=a.user_id"
    ).fetchall()
    text = "\n".join(f"{i} (@{u})" if u else str(i) for i, u in rows) or "Koi nahi."
    await update.message.reply_text("Granted users:\n" + text)


def get_class_by_name(name: str):
    return db.execute(
        "SELECT id, name FROM classes WHERE lower(name)=lower(?)", (name.strip(),)
    ).fetchone()


def get_class_students(class_id: int):
    return db.execute(
        "SELECT roll, name FROM students WHERE class_id=? "
        "ORDER BY CAST(roll AS INTEGER), roll",
        (class_id,),
    ).fetchall()


async def add_class(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    uid = update.effective_user.id
    if not is_allowed(uid):
        return await update.message.reply_text("⛔ You are not allowed to use this command.")
    name = " ".join(context.args).strip()
    if not name:
        return await update.message.reply_text(
            "Usage: /add <class name>\nExample: /add 11th"
        )
    existing = get_class_by_name(name)
    if existing:
        class_id = existing[0]
    else:
        cur = db.execute(
            "INSERT INTO classes(name, created_at) VALUES(?,?)",
            (name, datetime.now(IST).isoformat()),
        )
        db.commit()
        class_id = cur.lastrowid
    db.execute(
        "INSERT OR REPLACE INTO active_add(user_id, class_id) VALUES(?,?)",
        (uid, class_id),
    )
    db.commit()
    await update.message.reply_text(
        f"Class '{name}' ready hai.\n"
        "Ab students alag-alag ya ek sath bhejo:\n"
        "01 Bittu Kumar\n"
        "02 Rahul Kumar\n"
        "04 Amit Kumar"
    )


async def receive_student(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    uid = update.effective_user.id
    if not is_allowed(uid) or not update.message or not update.message.text:
        return
    row = db.execute(
        "SELECT class_id FROM active_add WHERE user_id=?", (uid,)
    ).fetchone()
    if not row:
        return
    class_id = row[0]
    class_row = db.execute("SELECT name FROM classes WHERE id=?", (class_id,)).fetchone()
    class_name = class_row[0] if class_row else "Class"

    added = []
    updated = []
    invalid = []
    for line in update.message.text.strip().splitlines():
        match = re.match(r"^\s*(\d+)\s+(.+?)\s*$", line)
        if not match:
            if line.strip():
                invalid.append(line.strip())
            continue
        roll = str(int(match.group(1))).zfill(2)
        name = re.sub(r"\s+", " ", match.group(2)).strip()
        exists = db.execute(
            "SELECT 1 FROM students WHERE class_id=? AND roll=?", (class_id, roll)
        ).fetchone()
        db.execute(
            "INSERT OR REPLACE INTO students(class_id, roll, name) VALUES(?,?,?)",
            (class_id, roll, name),
        )
        (updated if exists else added).append(f"{roll} {name}")
    db.commit()

    messages = [f"Class: {class_name}"]
    if added:
        messages.append("Added:\n" + "\n".join(added))
    if updated:
        messages.append("Updated:\n" + "\n".join(updated))
    if invalid:
        messages.append("Invalid format:\n" + "\n".join(invalid))
    messages.append("Aur roll/name bhejo. Add khatam karne ke liye /done")
    await update.message.reply_text("\n\n".join(messages))


async def done_add(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    uid = update.effective_user.id
    row = db.execute("SELECT class_id FROM active_add WHERE user_id=?", (uid,)).fetchone()
    if not row:
        return await update.message.reply_text("Koi active class add process nahi hai.")
    class_row = db.execute("SELECT name FROM classes WHERE id=?", (row[0],)).fetchone()
    count = db.execute("SELECT COUNT(*) FROM students WHERE class_id=?", (row[0],)).fetchone()[0]
    db.execute("DELETE FROM active_add WHERE user_id=?", (uid,))
    db.commit()
    await update.message.reply_text(
        f"Done: {class_row[0] if class_row else 'Class'} me {count} students hain."
    )


async def remove_student(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    uid = update.effective_user.id
    if not is_allowed(uid):
        return await update.message.reply_text("⛔ You are not allowed.")
    if len(context.args) < 1:
        return await update.message.reply_text(
            "Usage: /remove_student <roll> [class name]\n"
            "Example: /remove_student 15\n"
            "Example: /remove_student 15 11th"
        )

    roll = str(int(context.args[0]))
    roll = roll.zfill(2)
    class_name = " ".join(context.args[1:]).strip()
    if class_name:
        class_row = get_class_by_name(class_name)
    else:
        class_row = db.execute(
            "SELECT id, name FROM classes ORDER BY id DESC LIMIT 1"
        ).fetchone()
    if not class_row:
        return await update.message.reply_text("Class nahi mili.")

    class_id, found_class_name = class_row
    student = db.execute(
        "SELECT name FROM students WHERE class_id=? AND roll=?",
        (class_id, roll),
    ).fetchone()
    if not student:
        return await update.message.reply_text(
            f"Roll {roll} class '{found_class_name}' me nahi mila."
        )

    db.execute(
        "DELETE FROM attendance WHERE class_id=? AND roll=?",
        (class_id, roll),
    )
    db.execute(
        "DELETE FROM students WHERE class_id=? AND roll=?",
        (class_id, roll),
    )
    db.commit()
    await update.message.reply_text(
        f"Removed: {roll} {student[0]} ({found_class_name}).\n"
        "Baki students unchanged hain."
    )


# ------------------------------------------------------------------ UI helpers
def today_str() -> str:
    return datetime.now(IST).strftime("%d %B %Y")


def time_str() -> str:
    return datetime.now(IST).strftime("%I:%M %p")


# ------------------------------------------------------------------ PDF
def format_iso_date(iso_date: str) -> str:
    try:
        return datetime.strptime(iso_date, "%Y-%m-%d").strftime("%d %B %Y")
    except ValueError:
        return iso_date


def build_daily_pdf(class_name: str, present_rolls: list, attendance_date: str | None = None) -> bytes:
    class_row = get_class_by_name(class_name)
    if not class_row:
        return b""
    class_id = class_row[0]
    names = dict(get_class_students(class_id))
    styles = getSampleStyleSheet()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=40, bottomMargin=40)

    data = [["S. No.", "Name", "Roll No."]]
    for i, roll in enumerate(present_rolls, 1):
        data.append([str(i), names[roll], roll])

    table = Table(data, colWidths=[50, 280, 80], repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#222222")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f2f2f2")]),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (2, -1), "CENTER"),
    ]))
    date_text = today_str() if attendance_date is None else format_iso_date(attendance_date)
    doc.build([
        Paragraph(f"<b>{COACHING_NAME} - {class_name} ATTENDANCE</b>", styles["Title"]),
        Paragraph(f"Date: {date_text} &nbsp;&nbsp;|&nbsp;&nbsp; Time: {time_str()} IST", styles["Normal"]),
        Spacer(1, 12),
        table,
        Spacer(1, 12),
        Paragraph(f"<b>Total Students: {len(present_rolls)}</b>", styles["Normal"]),
    ])
    return buf.getvalue()


def build_monthly_pdf(class_name: str, year: int, month: int) -> bytes:
    class_row = get_class_by_name(class_name)
    if not class_row:
        return b""
    class_id = class_row[0]
    students = get_class_students(class_id)
    days = calendar.monthrange(year, month)[1]
    buf = io.BytesIO()
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(A4),
        leftMargin=20, rightMargin=20, topMargin=30, bottomMargin=30,
    )

    prefix = f"{year}-{month:02d}-"
    recorded_dates = [
        row[0] for row in db.execute(
            "SELECT DISTINCT attendance_date FROM attendance "
            "WHERE class_id=? AND attendance_date LIKE ?",
            (class_id, prefix + "%"),
        ).fetchall()
    ]
    recorded_days = len(recorded_dates)

    data = [["Roll", "Name"] + [str(day) for day in range(1, days + 1)] + ["Present", "Percent"]]
    summary = []
    for roll, name in students:
        present_days = {
            int(date_text[-2:])
            for date_text, in db.execute(
                "SELECT DISTINCT attendance_date FROM attendance "
                "WHERE class_id=? AND roll=? AND attendance_date LIKE ?",
                (class_id, roll, prefix + "%"),
            ).fetchall()
        }
        present_count = len(present_days)
        percentage = (present_count * 100.0 / recorded_days) if recorded_days else 0.0
        summary.append((roll, name, present_count, percentage))
        data.append(
            [roll, name]
            + ["P" if day in present_days else "" for day in range(1, days + 1)]
            + [str(present_count), f"{percentage:.1f}%"]
        )

    top_three = sorted(summary, key=lambda item: (-item[3], int(item[0]), item[1]))[:3]
    bottom_three = sorted(summary, key=lambda item: (item[3], int(item[0]), item[1]))[:3]

    col_widths = [38, 105] + [18] * days + [42, 42]
    table = Table(data, colWidths=col_widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#222222")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 1), (-1, -1), "CENTER"),
        ("ALIGN", (days + 2, 1), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f2f2f2")]),
    ]
    table.setStyle(TableStyle(style))
    month_name = calendar.month_name[month]
    top_text = ", ".join(
        f"{name} ({roll}) - {percentage:.1f}%"
        for roll, name, _, percentage in top_three
    ) or "No data"
    bottom_text = ", ".join(
        f"{name} ({roll}) - {percentage:.1f}%"
        for roll, name, _, percentage in bottom_three
    ) or "No data"
    doc.build([
        Paragraph(
            f"<b>{COACHING_NAME} - {class_name} ATTENDANCE</b>",
            styles["Title"],
        ),
        Paragraph(
            f"Month: {month_name} {year} &nbsp;&nbsp;|&nbsp;&nbsp; Generated: {today_str()} {time_str()} IST",
            styles["Normal"],
        ),
        Spacer(1, 8),
        table,
        Spacer(1, 10),
        Paragraph(
            f"<b>Top 3:</b> {top_text}",
            styles["Normal"],
        ),
        Paragraph(
            f"<b>Bottom 3:</b> {bottom_text}",
            styles["Normal"],
        ),
        Paragraph(
            f"<b>Recorded class days:</b> {recorded_days}",
            styles["Normal"],
        ),
    ])
    return buf.getvalue()


def build_xlsx(rows: list[list[str]], sheet_name: str = "Attendance") -> bytes:
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    document_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    content_types_ns = "http://schemas.openxmlformats.org/package/2006/content-types"

    def tag(namespace: str, name: str) -> str:
        return f"{{{namespace}}}{name}"

    def column_name(number: int) -> str:
        name = ""
        while number:
            number, remainder = divmod(number - 1, 26)
            name = chr(65 + remainder) + name
        return name

    worksheet = ET.Element(tag(main_ns, "worksheet"))
    sheet_data = ET.SubElement(worksheet, tag(main_ns, "sheetData"))
    for row_number, values in enumerate(rows, 1):
        row = ET.SubElement(sheet_data, tag(main_ns, "row"), {"r": str(row_number)})
        for column_number, value in enumerate(values, 1):
            cell = ET.SubElement(
                row,
                tag(main_ns, "c"),
                {"r": f"{column_name(column_number)}{row_number}", "t": "inlineStr"},
            )
            inline_string = ET.SubElement(cell, tag(main_ns, "is"))
            ET.SubElement(inline_string, tag(main_ns, "t")).text = str(value)

    workbook = ET.Element(tag(main_ns, "workbook"))
    sheets = ET.SubElement(workbook, tag(main_ns, "sheets"))
    ET.SubElement(
        sheets,
        tag(main_ns, "sheet"),
        {"name": sheet_name, "sheetId": "1", tag(document_rel_ns, "id"): "rId1"},
    )

    package_relationships = ET.Element(tag(package_rel_ns, "Relationships"))
    ET.SubElement(
        package_relationships,
        tag(package_rel_ns, "Relationship"),
        {
            "Id": "rId1",
            "Type": f"{document_rel_ns}/officeDocument",
            "Target": "xl/workbook.xml",
        },
    )
    workbook_relationships = ET.Element(tag(package_rel_ns, "Relationships"))
    ET.SubElement(
        workbook_relationships,
        tag(package_rel_ns, "Relationship"),
        {
            "Id": "rId1",
            "Type": f"{document_rel_ns}/worksheet",
            "Target": "worksheets/sheet1.xml",
        },
    )

    content_types = ET.Element(tag(content_types_ns, "Types"))
    ET.SubElement(
        content_types,
        tag(content_types_ns, "Default"),
        {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"},
    )
    ET.SubElement(content_types, tag(content_types_ns, "Default"), {
        "Extension": "xml",
        "ContentType": "application/xml",
    })
    ET.SubElement(
        content_types,
        tag(content_types_ns, "Override"),
        {
            "PartName": "/xl/workbook.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        },
    )
    ET.SubElement(
        content_types,
        tag(content_types_ns, "Override"),
        {
            "PartName": "/xl/worksheets/sheet1.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        },
    )

    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as xlsx:
        xlsx.writestr("[Content_Types].xml", ET.tostring(content_types, encoding="utf-8", xml_declaration=True))
        xlsx.writestr("_rels/.rels", ET.tostring(package_relationships, encoding="utf-8", xml_declaration=True))
        xlsx.writestr("xl/workbook.xml", ET.tostring(workbook, encoding="utf-8", xml_declaration=True))
        xlsx.writestr("xl/_rels/workbook.xml.rels", ET.tostring(workbook_relationships, encoding="utf-8", xml_declaration=True))
        xlsx.writestr("xl/worksheets/sheet1.xml", ET.tostring(worksheet, encoding="utf-8", xml_declaration=True))
    return output.getvalue()


def build_daily_xlsx(class_id: int, present_rolls: list[str], attendance_date: str) -> bytes:
    present = set(present_rolls)
    rows = [[f"Attendance: {format_iso_date(attendance_date)}"], [], ["Roll", "Name", "Status"]]
    rows.extend(
        [roll, name, "Present" if roll in present else "Absent"]
        for roll, name in get_class_students(class_id)
    )
    return build_xlsx(rows)


def build_monthly_xlsx(class_id: int, class_name: str, year: int, month: int) -> bytes:
    days_in_month = calendar.monthrange(year, month)[1]
    prefix = f"{year}-{month:02d}-"
    recorded_days = db.execute(
        "SELECT COUNT(DISTINCT attendance_date) FROM attendance "
        "WHERE class_id=? AND attendance_date LIKE ?",
        (class_id, prefix + "%"),
    ).fetchone()[0]
    rows = [
        [f"{COACHING_NAME} - {class_name} Attendance"],
        [f"Month: {calendar.month_name[month]} {year}"],
        [],
        ["Roll", "Name"] + [str(day) for day in range(1, days_in_month + 1)] + ["Present", "Percent"],
    ]
    for roll, name in get_class_students(class_id):
        present_days = {
            int(date_text[-2:])
            for date_text, in db.execute(
                "SELECT DISTINCT attendance_date FROM attendance "
                "WHERE class_id=? AND roll=? AND attendance_date LIKE ?",
                (class_id, roll, prefix + "%"),
            ).fetchall()
        }
        present_count = len(present_days)
        percentage = present_count * 100.0 / recorded_days if recorded_days else 0.0
        rows.append(
            [roll, name]
            + ["P" if day in present_days else "" for day in range(1, days_in_month + 1)]
            + [str(present_count), f"{percentage:.1f}%"]
        )
    rows.extend([[], ["Recorded class days", str(recorded_days)]])
    return build_xlsx(rows)


# ------------------------------------------------------------------ MINI APP (web server)
INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<title>Attendance</title>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<style>
:root{
  --bg:var(--tg-theme-bg-color,#ffffff);
  --fg:var(--tg-theme-text-color,#111111);
  --hint:var(--tg-theme-hint-color,#7a7a7a);
  --btn:var(--tg-theme-button-color,#2481cc);
  --btnt:var(--tg-theme-button-text-color,#ffffff);
  --sec:var(--tg-theme-secondary-bg-color,#f1f1f1);
  --ok:#1d9e55;
}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;background:var(--bg);color:var(--fg);font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;padding-bottom:84px}
.top{position:sticky;top:0;z-index:5;background:var(--bg);padding:10px 12px 8px;border-bottom:1px solid var(--sec)}
.subject-select,.search{width:100%;padding:11px 12px;border:1px solid var(--sec);border-radius:10px;background:var(--sec);color:var(--fg);font:inherit;font-size:15px}
.class-row{display:flex;gap:8px;align-items:center}
.class-row .subject-select{flex:1}
.date-input{width:145px;padding:9px 8px;border:1px solid var(--sec);border-radius:10px;background:var(--sec);color:var(--fg);font:inherit}
.month-input{width:145px;padding:9px 8px;border:1px solid var(--sec);border-radius:10px;background:var(--sec);color:var(--fg);font:inherit}
.search{margin-top:8px}
.bar{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-top:4px}
.count{font-size:15px;font-weight:700}
.count small{color:var(--hint);font-weight:500}
.acts{display:flex;gap:6px}
.act{padding:7px 11px;border-radius:8px;background:var(--sec);color:var(--fg);font-size:13px;font-weight:600;border:0}
.hint{margin:10px 12px 0;padding:10px 12px;border-radius:10px;background:var(--sec);font-size:14px;color:var(--hint)}
.class-list{display:grid;grid-template-columns:1fr;gap:22px;padding:24px 7%}
.class-option{min-height:68px;border:0;border-radius:16px;background:#666;color:#fff;box-shadow:0 6px 12px #0004;font:inherit;font-size:18px;font-weight:700}
.class-option:active{transform:scale(.98)}
.toolbar{display:flex;flex-wrap:wrap;gap:8px;padding:10px 12px}
.view-title{padding:0 12px 4px;font-weight:700}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:10px;padding:12px}
.card{position:relative;border-radius:12px;overflow:hidden;background:var(--sec);border:3px solid transparent;transition:transform .08s;min-height:92px}
.card:active{transform:scale(.97)}
.card.on{border-color:var(--ok)}
.badge{position:absolute;top:6px;right:6px;width:28px;height:28px;border-radius:50%;background:var(--ok);display:none;align-items:center;justify-content:center}
.card.on .badge{display:flex}
.badge svg{width:18px;height:18px;stroke:#fff;fill:none;stroke-width:3.2;stroke-linecap:round;stroke-linejoin:round}
.meta{padding:7px 8px 8px}
.nm{font-size:14px;font-weight:600;line-height:1.25;word-break:break-word}
.rl{font-size:12px;color:var(--hint);margin-top:2px}
.card.on .meta{background:rgba(29,158,85,.14)}
.foot{position:fixed;left:0;right:0;bottom:0;padding:10px 12px calc(10px + env(safe-area-inset-bottom,0px));background:var(--bg);border-top:1px solid var(--sec);display:none}
.foot.show{display:block}
.sub{width:100%;padding:14px;border:0;border-radius:12px;background:var(--btn);color:var(--btnt);font-size:16px;font-weight:700}
.sub:disabled{opacity:.6}
.err{margin:30px 16px;text-align:center;color:var(--hint);font-size:15px;line-height:1.5}
.attendance-view{margin:10px 12px;padding:10px;border-radius:10px;background:var(--sec);overflow:auto}
.attendance-view table{border-collapse:collapse;width:100%;font-size:12px}
.attendance-view th,.attendance-view td{border:1px solid var(--hint);padding:5px;text-align:center;white-space:nowrap}
.attendance-view th:nth-child(2),.attendance-view td:nth-child(2){text-align:left;position:sticky;left:38px;background:var(--sec)}
.attendance-view th:first-child,.attendance-view td:first-child{position:sticky;left:0;background:var(--sec)}
.attendance-view th{position:sticky;top:0;background:var(--sec)}
.present-mark{color:var(--ok);font-weight:800}
@media (min-width:768px){.top{padding-top:48px}}
</style>
</head>
<body>
<div class="top" id="detailTop" style="display:none">
  <div class="class-row">
    <select class="subject-select" id="classSelect" aria-label="Select Class">
      <option value="">Select Class</option>
    </select>
    <input class="date-input" id="attendanceDate" type="date" aria-label="Attendance date">
    <input class="month-input" id="monthSelect" type="month" aria-label="Select month and year">
  </div>
  <div class="bar" id="dailyBar" style="display:none">
    <div class="count" id="count">Present: 0 <small>/ 0</small></div>
    <div class="acts">
      <button class="act" id="btnAll">Select All</button>
      <button class="act" id="btnClear">Clear</button>
    </div>
  </div>
</div>
<div id="classScreen">
  <div class="hint">Class select karein:</div>
  <div class="class-list" id="classList"></div>
  <div class="hint" id="noClasses" style="display:none">Koi class nahi mili.</div>
</div>
<div id="classView" style="display:none">
  <div class="toolbar">
    <button class="act" id="backClasses">Classes</button>
    <button class="act" id="markAttendance">Mark Attendance</button>
    <button class="act" id="exportPdf">PDF</button>
    <button class="act" id="exportExcel">Excel</button>
  </div>
  <div class="view-title" id="monthLabel"></div>
  <div class="attendance-view" id="attendanceView"></div>
</div>
<div id="dailyView" style="display:none">
  <div class="toolbar">
    <button class="act" id="backMonthly">Monthly Attendance</button>
  </div>
  <input class="search" id="search" type="search" placeholder="Search by Name or Roll Number" aria-label="Students search karein" style="margin:0 12px;width:calc(100% - 24px)">
  <div class="hint" id="dailyHint">Present students select karein.</div>
<div class="hint" id="empty" style="display:none">No students found.</div>
<div class="grid" id="grid"></div>
</div>
<div class="err" id="err" style="display:none"></div>
<div class="foot" id="foot"><button class="sub" id="submit">Submit</button></div>

<script>
const tg = window.Telegram && window.Telegram.WebApp;
if (tg) { tg.ready(); tg.expand(); }
const INIT = tg ? tg.initData : "";
const $ = (id) => document.getElementById(id);
let students = [], classes = [], selectedClass = null;
const sel = new Set();

const now = new Date();
const monthDefault = now.getFullYear() + "-" + String(now.getMonth() + 1).padStart(2, "0");
const dateDefault = now.getFullYear() + "-" + String(now.getMonth() + 1).padStart(2, "0") + "-" + String(now.getDate()).padStart(2, "0");
$("attendanceDate").value = dateDefault;
$("monthSelect").value = monthDefault;

function showError(msg) {
  $("classScreen").style.display = "none";
  $("detailTop").style.display = "none";
  $("classView").style.display = "none";
  $("dailyView").style.display = "none";
  $("err").style.display = "block"; $("err").textContent = msg;
}
function alertMsg(msg, cb) { if (tg && tg.showAlert) tg.showAlert(msg, cb); else { alert(msg); if (cb) cb(); } }

async function api(path, opts) {
  const r = await fetch(path, Object.assign({}, opts, {
    headers: { "X-Init-Data": INIT, "Content-Type": "application/json" }
  }));
  if (!r.ok) {
    let m = "Error " + r.status;
    try { m = (await r.json()).error || m; } catch (e) {}
    throw new Error(m);
  }
  return r;
}

function updateCount() {
  $("count").innerHTML = "Present: " + sel.size + " <small>/ " + students.length + "</small>";
  document.querySelectorAll(".card").forEach((c) => c.classList.toggle("on", sel.has(c.dataset.roll)));
  const f = $("foot");
  f.classList.toggle("show", !!selectedClass && $("dailyView").style.display !== "none");
  $("submit").textContent = "Submit (" + sel.size + ")";
  document.body.style.paddingBottom = f.classList.contains("show") ? "84px" : "12px";
}

function drawClasses() {
  const select = $("classSelect");
  const list = $("classList");
  classes.forEach((c) => {
    const option = document.createElement("option");
    option.value = c.id;
    option.textContent = c.name;
    select.appendChild(option);

    const card = document.createElement("button");
    card.type = "button";
    card.className = "class-option";
    card.textContent = c.name;
    card.onclick = () => openClass(c.id);
    list.appendChild(card);
  });
  $("noClasses").style.display = classes.length ? "none" : "block";
}

async function loadAttendanceView() {
  if (!selectedClass) return;
  const month = $("monthSelect").value;
  if (!month) return;
  const view = $("attendanceView");
  view.innerHTML = "";
  try {
    const d = await (await api(
      "/api/classes/" + selectedClass.id + "/attendance?month=" + encodeURIComponent(month)
    )).json();
    $("monthLabel").textContent = selectedClass.name + " - " +
      new Date(month + "-01T00:00:00").toLocaleDateString(undefined, { month: "long", year: "numeric" });

    const table = document.createElement("table");
    const thead = document.createElement("thead");
    const header = document.createElement("tr");
    ["Roll", "Name", ...d.days.map(String), "Present", "Percent"].forEach((label) => {
      const th = document.createElement("th");
      th.textContent = label;
      header.appendChild(th);
    });
    thead.appendChild(header);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    d.students.forEach((student) => {
      const row = document.createElement("tr");
      [student.roll, student.name].forEach((value) => {
        const td = document.createElement("td");
        td.textContent = value;
        row.appendChild(td);
      });
      d.days.forEach((day) => {
        const date = month + "-" + String(day).padStart(2, "0");
        const td = document.createElement("td");
        if (student.present_dates.includes(date)) {
          td.textContent = "P";
          td.className = "present-mark";
        }
        row.appendChild(td);
      });
      [String(student.present_count), student.percentage.toFixed(1) + "%"].forEach((value) => {
        const td = document.createElement("td");
        td.textContent = value;
        row.appendChild(td);
      });
      tbody.appendChild(row);
    });
    table.appendChild(tbody);
    view.appendChild(table);

    const summary = document.createElement("p");
    summary.textContent = "Recorded class days: " + d.recorded_days;
    view.appendChild(summary);
  } catch (e) {
    alertMsg("Attendance table load nahi hui: " + e.message);
  }
}

const CHECK = '<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>';
function drawGrid() {
  const g = $("grid"); g.innerHTML = "";
  students.forEach((s) => {
    const c = document.createElement("div");
    c.className = "card"; c.dataset.roll = s.roll;
    c.dataset.search = (s.name + " " + s.roll).toLocaleLowerCase();
    c.innerHTML = '<div class="badge">' + CHECK + '</div>' +
      '<div class="meta"><div class="nm"></div><div class="rl">Roll No: ' + s.roll + '</div></div>';
    c.querySelector(".nm").textContent = s.name;
    c.onclick = () => {
      if (!selectedClass) { alertMsg("First select a class."); return; }
      if (sel.has(s.roll)) sel.delete(s.roll); else sel.add(s.roll);
      if (tg && tg.HapticFeedback) tg.HapticFeedback.selectionChanged();
      updateCount();
    };
    g.appendChild(c);
  });
  applySearch();
}

async function loadDailySelection() {
  if (!selectedClass) {
    sel.clear();
    updateCount();
    return;
  }
  const attendanceDate = $("attendanceDate").value;
  if (!attendanceDate) {
    sel.clear();
    updateCount();
    return;
  }
  try {
    const d = await (await api(
      "/api/classes/" + selectedClass.id + "/attendance-date?date=" + encodeURIComponent(attendanceDate)
    )).json();
    sel.clear();
    d.present.forEach((roll) => sel.add(String(roll)));
  } catch (e) {
    alertMsg(e.message);
  }
  updateCount();
}

async function openClass(classId) {
  const found = classes.find((c) => c.id === Number(classId));
  if (!found) return;
  selectedClass = found;
  $("classSelect").value = String(found.id);
  $("classScreen").style.display = "none";
  $("detailTop").style.display = "block";
  $("classView").style.display = "block";
  $("dailyView").style.display = "none";
  $("dailyBar").style.display = "none";
  $("foot").classList.remove("show");
  document.body.style.paddingBottom = "12px";
  $("search").value = "";
  sel.clear();
  try {
    const d = await (await api("/api/classes/" + found.id + "/students")).json();
    students = d.students;
    drawGrid();
    await loadAttendanceView();
  } catch (e) {
    alertMsg("Class load nahi hui: " + e.message);
    backToClasses();
  }
}

function filteredStudents() {
  const query = $("search").value.trim().toLocaleLowerCase();
  return students.filter((s) => (s.name + " " + s.roll).toLocaleLowerCase().includes(query));
}

function applySearch() {
  const query = $("search").value.trim().toLocaleLowerCase();
  let visible = 0;
  document.querySelectorAll(".card").forEach((card) => {
    const matches = card.dataset.search.includes(query);
    card.style.display = matches ? "" : "none";
    if (matches) visible++;
  });
  $("empty").style.display = visible === 0 ? "block" : "none";
}

function backToClasses() {
  selectedClass = null;
  students = [];
  sel.clear();
  $("classSelect").value = "";
  $("detailTop").style.display = "none";
  $("classView").style.display = "none";
  $("dailyView").style.display = "none";
  $("classScreen").style.display = "block";
  $("dailyBar").style.display = "none";
  $("foot").classList.remove("show");
  document.body.style.paddingBottom = "12px";
}

$("classSelect").onchange = () => {
  const classId = $("classSelect").value;
  if (classId) openClass(classId);
  else backToClasses();
};
$("backClasses").onclick = backToClasses;
$("markAttendance").onclick = async () => {
  $("classView").style.display = "none";
  $("dailyView").style.display = "block";
  $("dailyBar").style.display = "flex";
  $("search").value = "";
  applySearch();
  await loadDailySelection();
};
$("backMonthly").onclick = () => {
  $("dailyView").style.display = "none";
  $("dailyBar").style.display = "none";
  $("classView").style.display = "block";
  $("foot").classList.remove("show");
  document.body.style.paddingBottom = "12px";
};
$("search").oninput = applySearch;
$("attendanceDate").onchange = async () => {
  if ($("dailyView").style.display !== "none") await loadDailySelection();
};
$("monthSelect").onchange = loadAttendanceView;

$("btnAll").onclick = () => { filteredStudents().forEach((s) => sel.add(s.roll)); updateCount(); };
$("btnClear").onclick = () => { sel.clear(); updateCount(); };

async function exportMonthly(format) {
  const button = format === "pdf" ? $("exportPdf") : $("exportExcel");
  button.disabled = true;
  try {
    await api(
      "/api/classes/" + selectedClass.id + "/export?month=" +
      encodeURIComponent($("monthSelect").value) + "&format=" + format
    );
    alertMsg(format === "pdf" ? "Monthly PDF Telegram chat me bhej di." : "Excel file Telegram chat me bhej di.");
  } catch (e) {
    alertMsg("Export nahi hua: " + e.message);
  } finally {
    button.disabled = false;
  }
}
$("exportPdf").onclick = () => exportMonthly("pdf");
$("exportExcel").onclick = () => exportMonthly("xlsx");

async function doSubmit() {
  const btn = $("submit"); btn.disabled = true; btn.textContent = "Bhej raha hu...";
  try {
    await api("/api/submit", { method: "POST", body: JSON.stringify({
      class_id: selectedClass.id,
      attendance_date: $("attendanceDate").value,
      present: Array.from(sel)
    }) });
    await loadDailySelection();
    await loadAttendanceView();
    alertMsg("Attendance PDF aur Excel Telegram chat me bhej diye.", () => { if (tg) tg.close(); });
    btn.disabled = false;
    updateCount();
  } catch (e) {
    alertMsg("Submit nahi hua: " + e.message);
    btn.disabled = false; updateCount();
  }
}
$("submit").onclick = () => {
  const msg = selectedClass.name + " (" + $("attendanceDate").value + "): " + sel.size + " present, " + (students.length - sel.size) + " absent. Submit karu?";
  if (tg && tg.showConfirm) tg.showConfirm(msg, (ok) => { if (ok) doSubmit(); });
  else if (confirm(msg)) doSubmit();
};

(async function init() {
  if (!INIT) { showError("Ye page Telegram bot ke andar se kholo (/attendance -> Mini App)."); return; }
  try {
    const d = await (await api("/api/init")).json();
    classes = d.classes;
    drawClasses();
  } catch (e) {
    showError("Access nahi mila: " + e.message);
  }
})();
</script>
</body>
</html>
"""

def verify_init_data(init_data: str):
    """Telegram Mini App ka signed initData verify karta hai. Valid ho to user dict deta hai."""
    if not init_data:
        return None
    try:
        pairs = dict(parse_qsl(init_data, keep_blank_values=True))
        recv_hash = pairs.pop("hash", None)
        if not recv_hash:
            return None
        check = "\n".join(f"{k}={v}" for k, v in sorted(pairs.items()))
        secret = hmac.new(b"WebAppData", BOT_TOKEN.encode(), hashlib.sha256).digest()
        calc = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(calc, recv_hash):
            return None
        if time.time() - int(pairs.get("auth_date", "0")) > 86400:
            return None
        return json.loads(pairs["user"])
    except Exception:
        return None


def auth_user(request: web.Request):
    """(user, error_response). Valid + permission wale user ko hi aage jane deta hai."""
    user = verify_init_data(request.headers.get("X-Init-Data", ""))
    if not user:
        return None, web.json_response({"error": "Telegram se login verify nahi hua"}, status=401)
    if not is_allowed(user["id"]):
        return None, web.json_response({"error": "Aapko permission nahi hai"}, status=403)
    return user, None


async def web_index(request):
    return web.Response(text=INDEX_HTML, content_type="text/html")


async def web_init(request):
    user, err = auth_user(request)
    if err:
        return err
    return web.json_response({
        "classes": [
            {"id": row[0], "name": row[1]}
            for row in db.execute("SELECT id, name FROM classes ORDER BY name").fetchall()
        ],
    })


async def web_class_students(request):
    user, err = auth_user(request)
    if err:
        return err
    class_id = int(request.match_info["class_id"])
    return web.json_response({
        "students": [
            {"roll": roll, "name": name}
            for roll, name in get_class_students(class_id)
        ],
    })


async def web_class_attendance(request):
    user, err = auth_user(request)
    if err:
        return err
    class_id = int(request.match_info["class_id"])
    month = request.query.get("month", datetime.now(IST).strftime("%Y-%m"))
    if not re.fullmatch(r"\d{4}-\d{2}", month):
        return web.json_response({"error": "invalid month"}, status=400)
    year, month_number = map(int, month.split("-"))
    if month_number < 1 or month_number > 12:
        return web.json_response({"error": "invalid month"}, status=400)
    days = list(range(1, calendar.monthrange(year, month_number)[1] + 1))
    recorded_dates = [
        row[0]
        for row in db.execute(
            "SELECT DISTINCT attendance_date FROM attendance "
            "WHERE class_id=? AND attendance_date LIKE ?",
            (class_id, f"{year}-{month_number:02d}-%"),
        ).fetchall()
    ]
    recorded_days = len(recorded_dates)
    students = []
    for roll, name in get_class_students(class_id):
        present_dates = [
            row[0]
            for row in db.execute(
                "SELECT attendance_date FROM attendance "
                "WHERE class_id=? AND roll=? AND attendance_date LIKE ? "
                "ORDER BY attendance_date",
                (class_id, roll, f"{year}-{month_number:02d}-%"),
            ).fetchall()
        ]
        students.append({
            "roll": roll,
            "name": name,
            "present_dates": present_dates,
            "present_count": len(present_dates),
            "percentage": round(len(present_dates) * 100.0 / recorded_days, 1) if recorded_days else 0.0,
        })
    top_three = sorted(
        students,
        key=lambda item: (-item["percentage"], int(item["roll"]), item["name"]),
    )[:3]
    bottom_three = sorted(
        students,
        key=lambda item: (item["percentage"], int(item["roll"]), item["name"]),
    )[:3]
    return web.json_response({
        "days": days,
        "students": students,
        "recorded_days": recorded_days,
        "top_three": top_three,
        "bottom_three": bottom_three,
    })


async def web_monthly_export(request):
    user, err = auth_user(request)
    if err:
        return err
    class_id = int(request.match_info["class_id"])
    class_row = db.execute("SELECT name FROM classes WHERE id=?", (class_id,)).fetchone()
    if not class_row:
        return web.json_response({"error": "galat class"}, status=400)
    class_name = class_row[0]

    month = request.query.get("month", "")
    if not re.fullmatch(r"\d{4}-\d{2}", month):
        return web.json_response({"error": "galat month"}, status=400)
    year, month_number = map(int, month.split("-"))
    if month_number < 1 or month_number > 12:
        return web.json_response({"error": "galat month"}, status=400)

    report_format = request.query.get("format")
    if report_format == "pdf":
        data = build_monthly_pdf(class_name, year, month_number)
        extension = "pdf"
        caption = f"{COACHING_NAME} • {class_name} • {calendar.month_name[month_number]} {year} Attendance"
    elif report_format == "xlsx":
        data = build_monthly_xlsx(class_id, class_name, year, month_number)
        extension = "xlsx"
        caption = f"{COACHING_NAME} • {class_name} • {calendar.month_name[month_number]} {year} Attendance (Excel)"
    else:
        return web.json_response({"error": "format pdf ya xlsx hona chahiye"}, status=400)

    filename = f"{class_name}_{calendar.month_name[month_number]}_{year}_Attendance.{extension}"
    bot = request.app["bot"]
    try:
        await bot.send_document(
            chat_id=BACKUP_CHANNEL_ID,
            document=io.BytesIO(data),
            filename=filename,
            caption=caption,
        )
    except TelegramError as e:
        return web.json_response({"error": f"Backup channel me report nahi bhej paya: {e}"}, status=502)
    try:
        await bot.send_document(
            chat_id=user["id"],
            document=io.BytesIO(data),
            filename=filename,
            caption=caption,
        )
    except TelegramError as e:
        return web.json_response(
            {"error": f"Report backup channel me save hui, lekin aapko DM nahi bhej paya: {e}"},
            status=502,
        )
    return web.json_response({"ok": True, "format": report_format})


async def web_class_attendance_date(request):
    user, err = auth_user(request)
    if err:
        return err
    class_id = int(request.match_info["class_id"])
    attendance_date = request.query.get("date", "")
    try:
        attendance_date = datetime.strptime(attendance_date, "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        return web.json_response({"error": "galat attendance date"}, status=400)
    present = [
        roll
        for roll, in db.execute(
            "SELECT roll FROM attendance "
            "WHERE class_id=? AND attendance_date=? "
            "ORDER BY CAST(roll AS INTEGER), roll",
            (class_id, attendance_date),
        ).fetchall()
    ]
    return web.json_response({"present": present})


async def web_submit(request):
    user, err = auth_user(request)
    if err:
        return err
    try:
        body = await request.json()
        class_id = int(body["class_id"])
        wanted = set(body["present"])
        attendance_date = body.get("attendance_date")
    except Exception:
        return web.json_response({"error": "galat data"}, status=400)
    class_row = db.execute("SELECT name FROM classes WHERE id=?", (class_id,)).fetchone()
    if not class_row:
        return web.json_response({"error": "galat class"}, status=400)
    class_name = class_row[0]
    present = [r for r, _ in get_class_students(class_id) if r in wanted]
    if attendance_date:
        try:
            attendance_date = datetime.strptime(attendance_date, "%Y-%m-%d").strftime("%Y-%m-%d")
        except ValueError:
            return web.json_response({"error": "galat attendance date"}, status=400)
    else:
        attendance_date = datetime.now(IST).strftime("%Y-%m-%d")
    db.execute(
        "DELETE FROM attendance WHERE class_id=? AND attendance_date=?",
        (class_id, attendance_date),
    )
    db.executemany(
        "INSERT OR IGNORE INTO attendance(class_id, attendance_date, roll) VALUES(?,?,?)",
        [(class_id, attendance_date, roll) for roll in present],
    )
    db.commit()
    pdf = build_daily_pdf(class_name, present, attendance_date)
    excel = build_daily_xlsx(class_id, present, attendance_date)
    tag = datetime.strptime(attendance_date, "%Y-%m-%d").strftime("%d_%B_%Y")
    reports = [
        (pdf, f"{class_name}_Attendance_{tag}.pdf"),
        (excel, f"{class_name}_Attendance_{tag}.xlsx"),
    ]
    caption = (
        f"{COACHING_NAME} • {class_name} • {format_iso_date(attendance_date)} • Total: {len(present)}\n"
        f"Created by Telegram user ID: {user['id']}"
    )
    bot = request.app["bot"]
    for data, filename in reports:
        try:
            await bot.send_document(
                chat_id=BACKUP_CHANNEL_ID,
                document=io.BytesIO(data),
                filename=filename,
                caption=caption,
            )
        except TelegramError as e:
            return web.json_response(
                {"error": f"Backup channel me {filename} nahi bhej paya: {e}"},
                status=502,
            )
    for data, filename in reports:
        try:
            await bot.send_document(
                chat_id=user["id"],
                document=io.BytesIO(data),
                filename=filename,
                caption=caption,
            )
        except TelegramError as e:
            return web.json_response(
                {"error": f"{filename} backup channel me save hui, lekin aapko DM nahi bhej paya: {e}"},
                status=502,
            )
    return web.json_response({"ok": True, "total": len(present)})


def make_web_app(bot) -> web.Application:
    w = web.Application()
    w["bot"] = bot
    w.router.add_get("/", web_index)
    w.router.add_get("/api/init", web_init)
    w.router.add_get("/api/classes/{class_id}/students", web_class_students)
    w.router.add_get("/api/classes/{class_id}/attendance-date", web_class_attendance_date)
    w.router.add_get("/api/classes/{class_id}/attendance", web_class_attendance)
    w.router.add_get("/api/classes/{class_id}/export", web_monthly_export)
    w.router.add_post("/api/submit", web_submit)
    return w


async def on_startup(app):
    runner = web.AppRunner(make_web_app(app.bot))
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", PORT).start()
    app.bot_data["runner"] = runner
    print(f"Mini App server chal raha hai: http://localhost:{PORT}")


async def on_shutdown(app):
    runner = app.bot_data.get("runner")
    if runner:
        await runner.cleanup()


def miniapp_button():
    return InlineKeyboardButton("Mini App", web_app=WebAppInfo(url=WEBAPP_URL))


# ------------------------------------------------------------------ handlers
async def attendance(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if not is_allowed(update.effective_user.id):
        return await update.message.reply_text("⛔ You are not allowed to use this command.")
    if not WEBAPP_URL:
        return await update.message.reply_text("⛔ Mini App abhi set nahi hai (WEBAPP_URL missing).")
    await update.message.reply_text(
        "Open Mini App:", reply_markup=InlineKeyboardMarkup([[miniapp_button()]])
    )


async def app_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if not is_allowed(update.effective_user.id):
        return await update.message.reply_text("⛔ You are not allowed to use this command.")
    if not WEBAPP_URL:
        return await update.message.reply_text("Mini App abhi set nahi hai (WEBAPP_URL missing).")
    await update.message.reply_text(
        "Open Mini App:", reply_markup=InlineKeyboardMarkup([[miniapp_button()]])
    )


async def submit_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    uid = update.effective_user.id
    if not is_allowed(uid):
        return await update.message.reply_text("⛔ You are not allowed to use this command.")
    name = " ".join(context.args).strip()
    if name:
        class_row = get_class_by_name(name)
    else:
        class_row = db.execute("SELECT id, name FROM classes ORDER BY id DESC LIMIT 1").fetchone()
    if not class_row:
        return await update.message.reply_text(
            "No class found. Use /add 11th, then send roll and name."
        )
    class_id, class_name = class_row
    await update.message.reply_text(
        f"{COACHING_NAME} - {class_name}\n"
        "Daily attendance submit karne ke liye /attendance Mini App kholo."
    )


def parse_month_request(args):
    text = " ".join(args).strip().lower()
    now = datetime.now(IST)
    match = re.search(r"last\s+(\d+)\s*months?|(\d+)\s*months?", text)
    if match:
        count = int(match.group(1) or match.group(2))
        months = []
        year, month = now.year, now.month
        for _ in range(count):
            months.append((year, month))
            month -= 1
            if month == 0:
                month = 12
                year -= 1
        return months

    month_number = None
    month_names = {}
    for number in range(1, 13):
        full_name = calendar.month_name[number].lower()
        short_name = calendar.month_abbr[number].lower()
        month_names[full_name] = number
        month_names[short_name] = number

    normalized = re.sub(r"[^\w]+", " ", text).strip()
    words = normalized.split()
    for word in words:
        if word in month_names:
            month_number = month_names[word]
            break

    if month_number is None:
        ordinal_match = re.search(
            r"(?:^|\s)(\d{1,2})(?:st|nd|rd|th)?(?:$|\s)",
            text,
        )
        if ordinal_match:
            candidate = int(ordinal_match.group(1))
            if 1 <= candidate <= 12:
                month_number = candidate

    if month_number is None:
        month_number = now.month

    year_match = re.search(r"(20\d{2})", text)
    year = int(year_match.group(1)) if year_match else now.year
    return [(year, month_number)]


async def send_monthly_backup(context, class_row, year, month):
    class_id, class_name = class_row
    pdf = build_monthly_pdf(class_name, year, month)
    if not pdf:
        return
    excel = build_monthly_xlsx(class_id, class_name, year, month)
    month_name = calendar.month_name[month]
    caption = f"{COACHING_NAME} • {class_name} • {month_name} {year} Attendance"
    for data, extension in ((pdf, "pdf"), (excel, "xlsx")):
        await context.bot.send_document(
            chat_id=BACKUP_CHANNEL_ID,
            document=io.BytesIO(data),
            filename=f"{class_name}_{month_name}_{year}_Attendance.{extension}",
            caption=caption,
        )


async def backup_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    uid = update.effective_user.id
    if not is_allowed(uid):
        return await update.message.reply_text("⛔ You are not allowed.")

    class_rows = db.execute("SELECT id, name FROM classes ORDER BY id").fetchall()
    if not class_rows:
        return await update.message.reply_text("Pehle /add se class aur students add karo.")

    months = parse_month_request(context.args)
    sent = 0
    for class_row in class_rows:
        for year, month in months:
            try:
                await send_monthly_backup(context, class_row, year, month)
                sent += 1
            except TelegramError as exc:
                await update.message.reply_text(f"Backup nahi bheja gaya: {exc}")
                return
    await update.message.reply_text(
        f"✅ {sent} monthly PDF + Excel report pair{'' if sent == 1 else 's'} backup channel me bhej diye."
    )


async def monthly_auto_backup(context):
    now = datetime.now(IST)
    tomorrow = now + timedelta(days=1)
    if now.month == tomorrow.month:
        return
    year, month = now.year, now.month
    class_rows = db.execute("SELECT id, name FROM classes ORDER BY id").fetchall()
    for class_row in class_rows:
        await send_monthly_backup(context, class_row, year, month)


def main():
    class_count = db.execute("SELECT COUNT(*) FROM classes").fetchone()[0]
    student_count = db.execute("SELECT COUNT(*) FROM students").fetchone()[0]
    print(f"Classes configured: {class_count}")
    print(f"Students configured: {student_count}")
    print("Mini App:", WEBAPP_URL if WEBAPP_URL else "OFF (WEBAPP_URL set nahi hai)")
    app = (
        Application.builder().token(BOT_TOKEN)
        .post_init(on_startup).post_shutdown(on_shutdown).build()
    )
    if app.job_queue:
        app.job_queue.run_daily(
            monthly_auto_backup,
            dt_time(hour=23, minute=55, tzinfo=IST),
            name="monthly_attendance_backup",
        )
    app.add_handler(CommandHandler("start", myid))
    app.add_handler(CommandHandler("myid", myid))
    app.add_handler(CommandHandler("attendance", attendance))
    app.add_handler(CommandHandler("app", app_cmd))
    app.add_handler(CommandHandler("grant", grant))
    app.add_handler(CommandHandler("remove", remove))
    app.add_handler(CommandHandler("list", users))
    app.add_handler(CommandHandler("users", users))
    app.add_handler(CommandHandler("add", add_class))
    app.add_handler(CommandHandler("done", done_add))
    app.add_handler(CommandHandler("remove_student", remove_student))
    app.add_handler(CommandHandler("submit", submit_command))
    app.add_handler(CommandHandler("backup", backup_command))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, receive_student), group=0)
    app.add_handler(MessageHandler(filters.ALL, track_users), group=1)
    app.run_polling()


if __name__ == "__main__":
    main()
