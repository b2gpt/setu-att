"""
Telegram Attendance Bot (Class, Student and Monthly Attendance, PDF me date+time)
-----------------------------------------------------------------------------
Install:  pip install -r requirements.txt
Run:      set BOT_TOKEN / OWNER_ID / BACKUP_CHANNEL_ID phir python attendance_bot_v3.py

Mini App aur face kiosk ke liye HTTPS URL (WEBAPP_URL) zaroori hai.
Face attendance ke liye: MONGODB_URI set karein; optional MONGODB_DATABASE default attendance_bot.
Initial late cutoff: LATE_CUTOFF (default 08:10 IST); /cutoff se persistent update karein.

Commands:
  /attendance            -> Open Mini App
  /app                   -> Open Mini App
  /grant <id | @user>    -> permission do (sirf owner)
  /remove <id | @user>   -> permission hatao (sirf owner)
  /list                  -> permission wale users (sirf owner)
  /myid                  -> apni Telegram ID
  /add <class name>      -> class banaye aur student entries start kare
  /done                  -> student entries khatam kare
  /rolls <class> <from> <to> -> ek sath roll numbers banaye
  /register              -> master Excel register (+ Google Sheet sync)
  /remove_student <roll> [class] -> student aur uski attendance remove kare
  /cutoff [HH:MM]        -> IST late cutoff dekhein ya update karein
  /scan                  -> Face enrollment aur continuous attendance kiosk
  /submit [class name]   -> selected class ke liye attendance submit guide
  /backup [month]        -> monthly PDF + Excel; e.g. /backup April ya /backup last 3 months

Backup:   Private Telegram channel me bot ko admin banao aur uska ID BACKUP_CHANNEL_ID me set karo.
"""

import asyncio
import hashlib
import hmac
import io
import json
import logging
import math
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

try:  # sirf face attendance ke liye
    from pymongo import MongoClient
    from pymongo.errors import DuplicateKeyError, PyMongoError as mongo_error
except ImportError:
    MongoClient = None

    class mongo_error(Exception):
        pass

    class DuplicateKeyError(mongo_error):
        pass

from excel_register import build_register, build_register_rows, upload_google_sheet

BOT_TOKEN = os.environ["BOT_TOKEN"]
OWNER_ID = int(os.environ["OWNER_ID"])
BACKUP_CHANNEL_ID = int(os.environ["BACKUP_CHANNEL_ID"])
WEBAPP_URL = os.environ.get("WEBAPP_URL", "").strip().rstrip("/")  # https://....
PORT = int(os.environ.get("PORT", "8080"))
IST = timezone(timedelta(hours=5, minutes=30))  # tzdata ki zaroorat nahi
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
COACHING_NAME = os.environ.get("COACHING_NAME", "Success Setu").strip() or "Success Setu"
MONGODB_URI = os.environ.get("MONGODB_URI", "").strip()
MONGODB_DATABASE = os.environ.get("MONGODB_DATABASE", "attendance_bot").strip() or "attendance_bot"
DEFAULT_CUTOFF = os.environ.get("LATE_CUTOFF", "08:10")
logging.basicConfig(level=logging.INFO)

if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", DEFAULT_CUTOFF):
    raise ValueError("LATE_CUTOFF must use 24-hour HH:MM format")

mongo_client = MongoClient(MONGODB_URI, serverSelectionTimeoutMS=3000) if MONGODB_URI and MongoClient else None
mongo_db = mongo_client[MONGODB_DATABASE] if mongo_client is not None else None
if mongo_client:
    try:
        mongo_client.admin.command("ping")
    except mongo_error:
        logging.exception("MongoDB is configured but unavailable; SQLite attendance remains active")
else:
    logging.warning("Face attendance off (MONGODB_URI ya pymongo nahi hai)")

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
db.execute("""CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
)""")
db.execute("INSERT OR IGNORE INTO settings(key, value) VALUES('late_cutoff', ?)", (DEFAULT_CUTOFF,))
attendance_columns = {
    row[1] for row in db.execute("PRAGMA table_info(attendance)").fetchall()
}
for column, column_type in (
    ("entry_time", "TEXT"),
    ("status", "TEXT"),
    ("timestamp_iso", "TEXT"),
    ("method", "TEXT"),
):
    if column not in attendance_columns:
        db.execute(f"ALTER TABLE attendance ADD COLUMN {column} {column_type}")
db.execute("""CREATE TABLE IF NOT EXISTS sessions (
    class_id INTEGER NOT NULL, attendance_date TEXT NOT NULL,
    PRIMARY KEY(class_id, attendance_date)
)""")
db.execute("""CREATE VIEW IF NOT EXISTS class_days AS
    SELECT class_id, attendance_date FROM sessions
    UNION SELECT class_id, attendance_date FROM attendance""")
if "added_on" not in {r[1] for r in db.execute("PRAGMA table_info(students)")}:
    db.execute("ALTER TABLE students ADD COLUMN added_on TEXT")
# purane naam jo "- Piyush" jaise save hue the
db.execute("UPDATE students SET name=ltrim(name, '-.):| ') WHERE name GLOB '[-.):|]*'")
db.commit()

mongo_indexes_ready = False


def ensure_mongo_indexes() -> None:
    global mongo_indexes_ready
    if mongo_db is None or mongo_indexes_ready:
        return
    try:
        mongo_db["face_data"].create_index(
            [("class_id", 1), ("roll", 1)], unique=True, name="face_class_roll"
        )
        mongo_db["attendance_logs"].create_index(
            [("class_id", 1), ("date", 1), ("roll", 1)],
            unique=True,
            name="attendance_class_date_roll",
        )
        mongo_indexes_ready = True
    except mongo_error:
        logging.exception("Could not initialize MongoDB indexes")
        raise


if mongo_db is not None:
    try:
        ensure_mongo_indexes()
    except mongo_error:
        pass


def current_cutoff() -> str:
    row = db.execute("SELECT value FROM settings WHERE key='late_cutoff'").fetchone()
    return row[0] if row else DEFAULT_CUTOFF


def entry_status(now: datetime) -> str:
    return "Late" if now.strftime("%H:%M") > current_cutoff() else "Present"


def make_attendance_record(class_id: int, roll: str, attendance_date: str, method: str) -> dict:
    now = datetime.now(IST)
    return {
        "class_id": class_id,
        "date": attendance_date,
        "roll": roll,
        "entry_time": now.strftime("%I:%M %p"),
        "status": entry_status(now) if method == "face" else "Present",
        "timestamp_iso": now.isoformat(),
        "method": method,
    }


def sync_attendance_record(record: dict) -> None:
    db.execute(
        "INSERT INTO attendance "
        "(class_id, attendance_date, roll, entry_time, status, timestamp_iso, method) "
        "VALUES(?,?,?,?,?,?,?) "
        "ON CONFLICT(class_id, attendance_date, roll) DO UPDATE SET "
        "entry_time=excluded.entry_time, status=excluded.status, "
        "timestamp_iso=excluded.timestamp_iso, method=excluded.method",
        (
            record["class_id"],
            record["date"],
            record["roll"],
            record.get("entry_time"),
            record.get("status"),
            record.get("timestamp_iso"),
            record.get("method"),
        ),
    )


def save_mongo_attendance(record: dict) -> tuple[dict, bool]:
    if mongo_db is None:
        raise RuntimeError("MongoDB is not configured")
    ensure_mongo_indexes()
    collection = mongo_db["attendance_logs"]
    key = {"class_id": record["class_id"], "date": record["date"], "roll": record["roll"]}
    created = False
    try:
        result = collection.update_one(key, {"$setOnInsert": record}, upsert=True)
        created = result.upserted_id is not None
    except DuplicateKeyError:
        pass
    saved = collection.find_one(key, {"_id": 0})
    if saved is None:
        raise RuntimeError("MongoDB did not return the saved attendance record")
    return saved, created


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


def new_student_date(class_id: int):
    """Pehli attendance se pehle wale students ke liye NULL; baad me aaye to aaj ki date."""
    has_days = db.execute("SELECT 1 FROM class_days WHERE class_id=?", (class_id,)).fetchone()
    return datetime.now(IST).strftime("%Y-%m-%d") if has_days else None


async def sync_register() -> tuple[bytes, str]:
    data = build_register(db, COACHING_NAME)
    rows = build_register_rows(db, COACHING_NAME)
    return data, await asyncio.to_thread(upload_google_sheet, rows)


async def rolls_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if not is_allowed(update.effective_user.id):
        return await update.message.reply_text("⛔ You are not allowed.")
    args = context.args
    if len(args) < 3 or not (args[-2].isdecimal() and args[-1].isdecimal()):
        return await update.message.reply_text("Usage: /rolls <class> <from> <to>\nExample: /rolls 6th 1 50")
    name, first, last = " ".join(args[:-2]), int(args[-2]), int(args[-1])
    if not 1 <= first <= last <= 500:
        return await update.message.reply_text("Roll range 1 se 500 ke beech rakho.")
    if not get_class_by_name(name):
        db.execute("INSERT INTO classes(name, created_at) VALUES(?,?)", (name, datetime.now(IST).isoformat()))
    class_id = get_class_by_name(name)[0]
    added_on = new_student_date(class_id)
    added = 0
    for number in range(first, last + 1):
        roll = str(number).zfill(2)
        added += db.execute(
            "INSERT OR IGNORE INTO students(class_id, roll, name, added_on) VALUES(?,?,?,?)",
            (class_id, roll, f"Roll {roll}", added_on)).rowcount
    db.commit()
    _, status = await sync_register()
    await update.message.reply_text(
        f"✅ {name}: {added} naye roll add hue ({status}).\nNaam bharne ke liye /add {name} bhejo.")


async def register_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if not is_allowed(update.effective_user.id):
        return await update.message.reply_text("⛔ You are not allowed.")
    data, status = await sync_register()
    await update.message.reply_document(
        io.BytesIO(data), filename="Attendance_Register.xlsx", caption=status)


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
        match = re.match(r"^\s*(\d+)(?:\s*[-.):|]\s*|\s+)(.+?)\s*$", line)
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
            "INSERT INTO students(class_id, roll, name, added_on) VALUES(?,?,?,?) "
            "ON CONFLICT(class_id, roll) DO UPDATE SET name=excluded.name",
            (class_id, roll, name, new_student_date(class_id)),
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
    _, status = await sync_register()
    await update.message.reply_text(
        f"Done: {class_row[0] if class_row else 'Class'} me {count} students hain. ({status})"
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

    if mongo_db is not None:
        try:
            mongo_db["face_data"].delete_one({"class_id": class_id, "roll": roll})
            mongo_db["attendance_logs"].delete_many({"class_id": class_id, "roll": roll})
        except mongo_error:
            logging.exception(
                "MongoDB cleanup failed for deleted student class_id=%s roll=%s",
                class_id,
                roll,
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
    _, sync_status = await sync_register()
    await update.message.reply_text(
        f"Removed: {roll} {student[0]} ({found_class_name}).\n"
        f"Baki students unchanged hain. ({sync_status})"
    )


async def cutoff_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if not is_allowed(update.effective_user.id):
        return await update.message.reply_text("⛔ You are not allowed.")
    if not context.args:
        return await update.message.reply_text(
            f"Current late cutoff: {current_cutoff()} IST\nUsage: /cutoff HH:MM"
        )
    if len(context.args) != 1 or not re.fullmatch(
        r"(?:[01]\d|2[0-3]):[0-5]\d", context.args[0]
    ):
        return await update.message.reply_text("Usage: /cutoff HH:MM (24-hour IST)")
    db.execute(
        "INSERT INTO settings(key, value) VALUES('late_cutoff', ?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (context.args[0],),
    )
    db.commit()
    await update.message.reply_text(f"Late cutoff set to {context.args[0]} IST.")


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

    present = set(present_rolls)
    data = [["S. No.", "Roll No.", "Name", "Status"]]
    for i, (roll, name) in enumerate(names.items(), 1):
        data.append([str(i), roll, name, "Present" if roll in present else "Absent"])

    table = Table(data, colWidths=[45, 60, 300, 75], repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3864")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (0, 0), (1, -1), "CENTER"),
        ("ALIGN", (3, 0), (3, -1), "CENTER"),
    ]
    for i, row in enumerate(data[1:], 1):
        ok = row[3] == "Present"
        style.append(("BACKGROUND", (3, i), (3, i), colors.HexColor("#C6EFCE" if ok else "#FFC7CE")))
    table.setStyle(TableStyle(style))
    date_text = today_str() if attendance_date is None else format_iso_date(attendance_date)
    doc.build([
        Paragraph(f"<b>{COACHING_NAME} - {class_name} ATTENDANCE</b>", styles["Title"]),
        Paragraph(f"Date: {date_text} &nbsp;&nbsp;|&nbsp;&nbsp; Time: {time_str()} IST", styles["Normal"]),
        Spacer(1, 12),
        table,
        Spacer(1, 12),
        Paragraph(
            f"<b>Total: {len(names)} | Present: {len(present)} | Absent: {len(names) - len(present)}</b>",
            styles["Normal"]),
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
            "SELECT attendance_date FROM class_days "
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
        "SELECT COUNT(*) FROM class_days "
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
.hero{margin:12px;padding:20px 18px;border-radius:18px;background:linear-gradient(135deg,#1f3864,#2481cc);color:#fff}
.hero h1{margin:0;font-size:22px}.hero p{margin:6px 0 0;font-size:13px;opacity:.85}
.class-list{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:12px;padding:12px}
.class-option{display:flex;flex-direction:column;align-items:flex-start;gap:6px;padding:16px;border:1px solid #8883;border-radius:16px;background:var(--sec);color:var(--fg);font:inherit;text-align:left}
.class-option:active{transform:scale(.97)}
.class-option b{font-size:20px}.class-option span{font-size:13px;color:var(--hint)}
.class-option em{font-style:normal;font-size:12px;font-weight:700;padding:3px 9px;border-radius:20px;background:#e6910033;color:#c77700}
.class-option em.done{background:#1d9e5533;color:var(--ok)}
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
  <div class="hero"><h1 id="coaching">Attendance</h1><p id="todayText"></p></div>
  <div class="view-title">Class choose karein</div>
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
    [["b", c.name], ["span", c.total + " students"],
     ["em", c.done ? "✓ " + c.present + "/" + c.total + " present" : "Pending"]].forEach(([tag, text]) => {
      const el = document.createElement(tag);
      el.textContent = text;
      if (tag === "em" && c.done) el.className = "done";
      card.appendChild(el);
    });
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
  api("/api/init").then((r) => r.json()).then((d) => {
    classes = d.classes;
    $("classList").innerHTML = "";
    $("classSelect").length = 1;
    drawClasses();
  }).catch(() => {});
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
    const result = await (await api("/api/submit", { method: "POST", body: JSON.stringify({
      class_id: selectedClass.id,
      attendance_date: $("attendanceDate").value,
      present: Array.from(sel)
    }) })).json();
    await loadDailySelection();
    await loadAttendanceView();
    alertMsg("PDF aur Excel Telegram chat me bhej diye. " + result.sync, () => { if (tg) tg.close(); });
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
    $("coaching").textContent = d.coaching;
    $("todayText").textContent = new Date().toLocaleDateString("en-IN", { weekday: "long", day: "numeric", month: "long", year: "numeric" });
    drawClasses();
  } catch (e) {
    showError("Access nahi mila: " + e.message);
  }
})();
</script>
</body>
</html>
"""

SCAN_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<title>Face Attendance Kiosk</title>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<script defer src="https://cdn.jsdelivr.net/npm/face-api.js@0.22.2/dist/face-api.min.js"></script>
<style>
body{font-family:system-ui,sans-serif;margin:0;padding:16px;background:#f5f6f8;color:#16181d}
main{max-width:640px;margin:auto}h2{margin:4px 0 14px}
select,button{width:100%;padding:12px;margin:6px 0;border:0;border-radius:9px;font:inherit}
select{background:white;border:1px solid #ccd0d5}
button{background:#1677d2;color:white;font-weight:650}button.secondary{background:#555}
button:disabled{opacity:.55}
#camera{width:100%;max-height:65vh;background:#111;border-radius:12px;object-fit:cover}
#message{min-height:24px;padding:8px 2px;white-space:pre-wrap}
.note{font-size:13px;color:#555}
</style>
</head>
<body>
<main>
<h2>Face Attendance Kiosk</h2>
<p class="note">Face descriptors are stored in MongoDB; camera frames stay in this browser.</p>
<select id="classSelect"><option value="">Select class</option></select>
<select id="studentSelect"><option value="">Select student to enroll</option></select>
<button id="enroll" disabled>Enroll selected student's face</button>
<button id="start" disabled>Start continuous group scan</button>
<button id="stop" class="secondary" disabled>Stop camera</button>
<video id="camera" autoplay muted playsinline></video>
<div id="message">Telegram se kiosk kholen aur class select karein.</div>
</main>
<script>
const tg = window.Telegram && window.Telegram.WebApp;
if (tg) { tg.ready(); tg.expand(); }
const INIT = tg ? tg.initData : "";
const MODEL_URL = "https://cdn.jsdelivr.net/gh/justadudewhohacks/face-api.js@master/weights";
const $ = (id) => document.getElementById(id);
const camera = $("camera");
let students = [], descriptors = [], attended = new Set(), stream = null;
let scanning = false, frameBusy = false, modelsReady = false;

function message(text) { $("message").textContent = text; }
async function api(path, opts) {
  const response = await fetch(path, Object.assign({}, opts, {
    headers: {"X-Init-Data": INIT, "Content-Type": "application/json"}
  }));
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Request failed: " + response.status);
  return data;
}

async function loadClass(classId) {
  $("studentSelect").innerHTML = '<option value="">Select student to enroll</option>';
  $("enroll").disabled = true;
  $("start").disabled = true;
  descriptors = [];
  attended.clear();
  if (!classId) return;
  try {
    const [roster, faces] = await Promise.all([
      api("/api/classes/" + classId + "/students"),
      api("/api/face/descriptors?class_id=" + encodeURIComponent(classId))
    ]);
    students = roster.students;
    students.forEach((student) => {
      const option = document.createElement("option");
      option.value = student.roll;
      option.textContent = student.roll + " - " + student.name;
      $("studentSelect").appendChild(option);
    });
    descriptors = faces.faces;
    attended = new Set(faces.present);
    $("start").disabled = descriptors.length === 0;
    message(descriptors.length
      ? descriptors.length + " face(s) ready. Choose enroll or start scanning."
      : "No faces enrolled yet. Select a student and enroll first.");
  } catch (error) {
    message("MongoDB/roster load failed: " + error.message);
  }
}

async function loadModels() {
  if (modelsReady) return;
  if (!window.faceapi) throw new Error("face-api.js did not load.");
  await Promise.all([
    faceapi.nets.tinyFaceDetector.loadFromUri(MODEL_URL),
    faceapi.nets.faceLandmark68Net.loadFromUri(MODEL_URL),
    faceapi.nets.faceRecognitionNet.loadFromUri(MODEL_URL)
  ]);
  modelsReady = true;
}

async function startCamera() {
  if (stream) return;
  await loadModels();
  stream = await navigator.mediaDevices.getUserMedia({video: {facingMode: "user"}, audio: false});
  camera.srcObject = stream;
  await camera.play();
  $("stop").disabled = false;
}

function stopCamera() {
  scanning = false;
  if (stream) stream.getTracks().forEach((track) => track.stop());
  stream = null;
  camera.srcObject = null;
  $("stop").disabled = true;
  $("start").disabled = descriptors.length === 0;
  $("classSelect").disabled = false;
  $("studentSelect").disabled = false;
  $("enroll").disabled = !$("studentSelect").value;
}

function euclidean(a, b) {
  let sum = 0;
  for (let i = 0; i < a.length; i++) sum += (a[i] - b[i]) ** 2;
  return Math.sqrt(sum);
}

function beep() {
  const AudioContextClass = window.AudioContext || window.webkitAudioContext;
  if (!AudioContextClass) return;
  const audio = new AudioContextClass();
  const oscillator = audio.createOscillator();
  const gain = audio.createGain();
  oscillator.frequency.value = 880;
  gain.gain.value = 0.12;
  oscillator.connect(gain); gain.connect(audio.destination);
  oscillator.start();
  oscillator.stop(audio.currentTime + 0.12);
  oscillator.onended = () => audio.close();
}

async function enrollSelected() {
  const classId = Number($("classSelect").value);
  const roll = $("studentSelect").value;
  if (!classId || !roll) return;
  $("enroll").disabled = true;
  $("classSelect").disabled = true;
  $("studentSelect").disabled = true;
  try {
    await startCamera();
    message("Look at the camera; enrollment needs exactly one visible face.");
    const detected = await faceapi.detectAllFaces(
      camera, new faceapi.TinyFaceDetectorOptions({inputSize: 320, scoreThreshold: 0.5})
    ).withFaceLandmarks().withFaceDescriptors();
    if (detected.length !== 1) throw new Error("Exactly one face must be visible.");
    await api("/api/face/enroll", {method:"POST", body:JSON.stringify({
      class_id:classId, roll:roll, descriptor:Array.from(detected[0].descriptor)
    })});
    const face = {roll:roll, descriptor:Array.from(detected[0].descriptor)};
    descriptors = descriptors.filter((item) => item.roll !== roll);
    descriptors.push(face);
    $("start").disabled = false;
    message("Face enrolled for roll " + roll + ".");
  } catch (error) {
    message("Enrollment failed: " + error.message);
  } finally {
    $("classSelect").disabled = false;
    $("studentSelect").disabled = false;
    $("enroll").disabled = !$("studentSelect").value;
  }
}

async function markFace(best) {
  if (attended.has(best.roll)) return;
  const result = await api("/api/face/mark", {method:"POST", body:JSON.stringify({
    class_id:Number($("classSelect").value), roll:best.roll
  })});
  attended.add(best.roll);
  if (result.created) beep();
  message(best.roll + " marked " + result.status + " at " + result.entry_time + ".");
}

async function scanFrame() {
  if (!scanning || frameBusy) return;
  frameBusy = true;
  try {
    const detected = await faceapi.detectAllFaces(
      camera, new faceapi.TinyFaceDetectorOptions({inputSize: 320, scoreThreshold: 0.5})
    ).withFaceLandmarks().withFaceDescriptors();
    const matchedRolls = new Set();
    for (const face of detected) {
      let best = null, bestDistance = Infinity;
      for (const registered of descriptors) {
        const distance = euclidean(face.descriptor, registered.descriptor);
        if (distance < bestDistance) { best = registered; bestDistance = distance; }
      }
      if (best && bestDistance < 0.50 && !matchedRolls.has(best.roll)) {
        matchedRolls.add(best.roll);
        try {
          await markFace(best);
        } catch (error) {
          message("Mark failed for " + best.roll + ": " + error.message);
        }
      }
    }
  } catch (error) {
    message("Scan error: " + error.message);
  } finally {
    frameBusy = false;
    if (scanning) requestAnimationFrame(scanFrame);
  }
}

$("classSelect").onchange = () => loadClass($("classSelect").value);
$("studentSelect").onchange = () => { $("enroll").disabled = !$("studentSelect").value; };
$("enroll").onclick = enrollSelected;
$("start").onclick = async () => {
  try {
    await startCamera();
    scanning = true;
    $("classSelect").disabled = true;
    $("studentSelect").disabled = true;
    $("enroll").disabled = true;
    $("start").disabled = true;
    message("Continuous scan running. Registered faces are matched independently.");
    scanFrame();
  } catch (error) {
    message("Camera/model error: " + error.message);
  }
};
$("stop").onclick = stopCamera;
window.addEventListener("pagehide", stopCamera);

(async function init() {
  if (!INIT) { message("Open /scan from Telegram using the bot command."); return; }
  try {
    const data = await api("/api/init");
    data.classes.forEach((item) => {
      const option = document.createElement("option");
      option.value = item.id; option.textContent = item.name;
      $("classSelect").appendChild(option);
    });
    message(data.classes.length ? "Select class to enroll or scan." : "No classes are configured.");
  } catch (error) { message("Access denied: " + error.message); }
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
    today = datetime.now(IST).strftime("%Y-%m-%d")
    rows = db.execute(
        "SELECT c.id, c.name, "
        "(SELECT COUNT(*) FROM students s WHERE s.class_id=c.id), "
        "(SELECT COUNT(*) FROM attendance a WHERE a.class_id=c.id AND a.attendance_date=?), "
        "EXISTS(SELECT 1 FROM class_days d WHERE d.class_id=c.id AND d.attendance_date=?) "
        "FROM classes c ORDER BY CAST(c.name AS INTEGER), c.name", (today, today)).fetchall()
    return web.json_response({
        "coaching": COACHING_NAME,
        "classes": [
            {"id": r[0], "name": r[1], "total": r[2], "present": r[3], "done": bool(r[4])}
            for r in rows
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
            "SELECT attendance_date FROM class_days "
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


async def web_scan_index(request):
    return web.Response(text=SCAN_HTML, content_type="text/html")


async def web_face_descriptors(request):
    user, err = auth_user(request)
    if err:
        return err
    try:
        class_id = int(request.query.get("class_id", ""))
    except ValueError:
        return web.json_response({"error": "galat class"}, status=400)
    if not db.execute("SELECT 1 FROM classes WHERE id=?", (class_id,)).fetchone():
        return web.json_response({"error": "galat class"}, status=400)
    if mongo_db is None:
        return web.json_response({"error": "MongoDB configured nahi hai"}, status=503)
    attendance_date = datetime.now(IST).strftime("%Y-%m-%d")
    try:
        faces = list(
            mongo_db["face_data"].find(
                {"class_id": class_id},
                {"_id": 0, "roll": 1, "descriptor": 1},
            )
        )
        present = {
            record["roll"]
            for record in mongo_db["attendance_logs"].find(
                {"class_id": class_id, "date": attendance_date},
                {"_id": 0, "roll": 1},
            )
        }
    except mongo_error:
        logging.exception("MongoDB face descriptors could not be loaded")
        return web.json_response({"error": "MongoDB temporarily unavailable"}, status=503)
    present.update(
        row[0]
        for row in db.execute(
            "SELECT roll FROM attendance WHERE class_id=? AND attendance_date=?",
            (class_id, attendance_date),
        ).fetchall()
    )
    return web.json_response({"faces": faces, "present": sorted(present)})


async def web_face_enroll(request):
    user, err = auth_user(request)
    if err:
        return err
    if mongo_db is None:
        return web.json_response({"error": "MongoDB configured nahi hai"}, status=503)
    try:
        body = await request.json()
        class_id = int(body["class_id"])
        roll = str(body["roll"])
        descriptor = body["descriptor"]
        if (
            not isinstance(descriptor, list)
            or len(descriptor) != 128
            or any(isinstance(value, bool) for value in descriptor)
            or any(not math.isfinite(float(value)) for value in descriptor)
        ):
            raise ValueError
        descriptor = [float(value) for value in descriptor]
    except (KeyError, OverflowError, TypeError, ValueError):
        return web.json_response({"error": "galat face enrollment data"}, status=400)
    if not db.execute(
        "SELECT 1 FROM students WHERE class_id=? AND roll=?", (class_id, roll)
    ).fetchone():
        return web.json_response({"error": "student nahi mila"}, status=400)
    try:
        ensure_mongo_indexes()
        mongo_db["face_data"].update_one(
            {"class_id": class_id, "roll": roll},
            {
                "$set": {
                    "class_id": class_id,
                    "roll": roll,
                    "descriptor": descriptor,
                    "updated_at": datetime.now(IST).isoformat(),
                }
            },
            upsert=True,
        )
    except mongo_error:
        logging.exception("MongoDB face enrollment failed")
        return web.json_response({"error": "Face enroll nahi hua; MongoDB unavailable"}, status=503)
    return web.json_response({"ok": True, "roll": roll})


async def web_face_mark(request):
    user, err = auth_user(request)
    if err:
        return err
    if mongo_db is None:
        return web.json_response({"error": "MongoDB configured nahi hai"}, status=503)
    try:
        body = await request.json()
        class_id = int(body["class_id"])
        roll = str(body["roll"])
    except (KeyError, TypeError, ValueError):
        return web.json_response({"error": "galat attendance data"}, status=400)
    if not db.execute(
        "SELECT 1 FROM students WHERE class_id=? AND roll=?", (class_id, roll)
    ).fetchone():
        return web.json_response({"error": "student nahi mila"}, status=400)
    try:
        if not mongo_db["face_data"].find_one(
            {"class_id": class_id, "roll": roll}, {"_id": 1}
        ):
            return web.json_response({"error": "student ka face enroll nahi hai"}, status=400)
        attendance_date = datetime.now(IST).strftime("%Y-%m-%d")
        local_record = db.execute(
            "SELECT entry_time, status, timestamp_iso, method FROM attendance "
            "WHERE class_id=? AND attendance_date=? AND roll=?",
            (class_id, attendance_date, roll),
        ).fetchone()
        if local_record and all(value is not None for value in local_record):
            record_to_save = {
                "class_id": class_id,
                "date": attendance_date,
                "roll": roll,
                "entry_time": local_record[0],
                "status": local_record[1],
                "timestamp_iso": local_record[2],
                "method": local_record[3],
            }
        else:
            record_to_save = make_attendance_record(
                class_id, roll, attendance_date, "face"
            )
        record, created = save_mongo_attendance(
            record_to_save
        )
    except (mongo_error, RuntimeError):
        logging.exception("MongoDB face attendance write failed")
        return web.json_response({"error": "Attendance save nahi hui; MongoDB unavailable"}, status=503)
    sync_attendance_record(record)
    db.commit()
    return web.json_response({
        "ok": True,
        "created": created,
        "roll": record["roll"],
        "entry_time": record.get("entry_time", ""),
        "status": record.get("status", "Present"),
    })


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
    manual_records = [
        make_attendance_record(class_id, roll, attendance_date, "manual")
        for roll in present
    ]
    saved_records = None
    if mongo_db is not None:
        try:
            attendance_logs = mongo_db["attendance_logs"]
            attendance_logs.delete_many({
                "class_id": class_id,
                "date": attendance_date,
                "roll": {"$nin": present},
            })
            for record in manual_records:
                save_mongo_attendance(record)
            saved_records = list(attendance_logs.find(
                {
                    "class_id": class_id,
                    "date": attendance_date,
                    "roll": {"$in": present},
                },
                {"_id": 0},
            ))
        except (mongo_error, RuntimeError):
            logging.exception(
                "MongoDB manual attendance sync failed for class_id=%s date=%s",
                class_id,
                attendance_date,
            )

    if saved_records is not None:
        db.execute(
            "DELETE FROM attendance WHERE class_id=? AND attendance_date=?",
            (class_id, attendance_date),
        )
        for record in saved_records:
            sync_attendance_record(record)
    else:
        if present:
            placeholders = ",".join("?" for _ in present)
            db.execute(
                "DELETE FROM attendance WHERE class_id=? AND attendance_date=? "
                f"AND roll NOT IN ({placeholders})",
                (class_id, attendance_date, *present),
            )
        else:
            db.execute(
                "DELETE FROM attendance WHERE class_id=? AND attendance_date=?",
                (class_id, attendance_date),
            )
        for record in manual_records:
            db.execute(
                "INSERT OR IGNORE INTO attendance "
                "(class_id, attendance_date, roll, entry_time, status, timestamp_iso, method) "
                "VALUES(?,?,?,?,?,?,?)",
                (
                    class_id,
                    attendance_date,
                    record["roll"],
                    record["entry_time"],
                    record["status"],
                    record["timestamp_iso"],
                    record["method"],
                ),
            )
    db.execute("INSERT OR IGNORE INTO sessions VALUES(?,?)", (class_id, attendance_date))
    db.commit()
    pdf = build_daily_pdf(class_name, present, attendance_date)
    excel, sync_status = await sync_register()
    tag = datetime.strptime(attendance_date, "%Y-%m-%d").strftime("%d_%B_%Y")
    reports = [
        (pdf, f"{class_name}_Attendance_{tag}.pdf"),
        (excel, f"Attendance_Register_{tag}.xlsx"),
    ]
    caption = (
        f"{COACHING_NAME} • {class_name} • {format_iso_date(attendance_date)} • Total: {len(present)}\n"
        f"Created by Telegram user ID: {user['id']}\n{sync_status}"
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
    return web.json_response({"ok": True, "total": len(present), "sync": sync_status})


def make_web_app(bot) -> web.Application:
    w = web.Application()
    w["bot"] = bot
    w.router.add_get("/", web_index)
    w.router.add_get("/scan", web_scan_index)
    w.router.add_get("/api/init", web_init)
    w.router.add_get("/api/classes/{class_id}/students", web_class_students)
    w.router.add_get("/api/classes/{class_id}/attendance-date", web_class_attendance_date)
    w.router.add_get("/api/classes/{class_id}/attendance", web_class_attendance)
    w.router.add_get("/api/classes/{class_id}/export", web_monthly_export)
    w.router.add_get("/api/face/descriptors", web_face_descriptors)
    w.router.add_post("/api/face/enroll", web_face_enroll)
    w.router.add_post("/api/face/mark", web_face_mark)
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


async def scan_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    remember(update)
    if not is_allowed(update.effective_user.id):
        return await update.message.reply_text("⛔ You are not allowed.")
    if not WEBAPP_URL:
        return await update.message.reply_text("Kiosk abhi set nahi hai (WEBAPP_URL missing).")
    if mongo_db is None:
        return await update.message.reply_text("Face attendance off hai. /attendance se manual attendance lo.")
    scan_url = WEBAPP_URL + "/scan"
    button = InlineKeyboardButton("Open Face Kiosk", web_app=WebAppInfo(url=scan_url))
    await update.message.reply_text(
        "Face enrollment aur continuous attendance kiosk:",
        reply_markup=InlineKeyboardMarkup([[button]]),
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
    app.add_handler(CommandHandler("rolls", rolls_command))
    app.add_handler(CommandHandler("register", register_command))
    app.add_handler(CommandHandler("remove_student", remove_student))
    app.add_handler(CommandHandler("cutoff", cutoff_command))
    app.add_handler(CommandHandler("scan", scan_command))
    app.add_handler(CommandHandler("submit", submit_command))
    app.add_handler(CommandHandler("backup", backup_command))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, receive_student), group=0)
    app.add_handler(MessageHandler(filters.ALL, track_users), group=1)
    app.run_polling()


if __name__ == "__main__":
    main()
