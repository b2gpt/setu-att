"""Master attendance register (.xlsx) + Google Sheets sync (Apps Script webhook)."""
import io
import json
import os
import re
import urllib.error
import urllib.request
from datetime import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WEBHOOK_URL = os.environ.get("GOOGLE_SHEET_WEBHOOK_URL", "").strip() or (
    "https://script.google.com/macros/s/AKfycbzMITz3G518xAO_7b9cGaPRsMPdT1pXi5Zm7D0bXo5VEdxFl7E-SD3LLkpAzr6FRz8u/exec"
)


def _natural_key(row):
    return [(0, int(p)) if p.isdecimal() else (1, p.lower())
            for p in re.findall(r"\d+|\D+", re.sub(r"(?i)^\s*class\s*", "", row[1]))]


def _classes(db):
    return sorted(db.execute("SELECT id, name FROM classes").fetchall(), key=_natural_key)


def _dates(db):
    return [r[0] for r in db.execute(
        "SELECT DISTINCT attendance_date FROM class_days ORDER BY attendance_date")]


def _class_data(db, class_id, dates):
    """(class ke recorded days, [(roll, name, marks)])"""
    class_days = {r[0] for r in db.execute(
        "SELECT attendance_date FROM class_days WHERE class_id=?", (class_id,))}
    # Late sirf face scan se
    marked = {(roll, d): "L" if status == "Late" and method == "face" else "P"
              for roll, d, status, method in db.execute(
                  "SELECT roll, attendance_date, status, method FROM attendance "
                  "WHERE class_id=?", (class_id,))}
    students = [
        (roll, name, ["" if d not in class_days else marked.get((roll, d))
                      or ("-" if added_on and d < added_on else "A") for d in dates])
        for roll, name, added_on in db.execute(
            "SELECT roll, name, added_on FROM students WHERE class_id=? "
            "ORDER BY CAST(roll AS INTEGER), roll", (class_id,)).fetchall()
    ]
    return class_days, students


def _headers(dates):
    return ["Class", "Roll", "Name", "Present", "Late", "Absent", "Percent"] + [
        datetime.strptime(d, "%Y-%m-%d").strftime("%d-%b-%y") for d in dates]


def _percent(present, late, absent):
    total = present + late + absent
    return f"{(present + late) * 100 / total if total else 0:.1f}%"


def build_register_rows(db, coaching: str) -> list[list]:
    """Master_Register 2D list; har row ki length barabar."""
    dates = _dates(db)
    rows = [[f"{coaching} - Attendance Register"], _headers(dates)]
    for class_id, class_name in _classes(db):
        class_days, students = _class_data(db, class_id, dates)
        rows.append([f"CLASS: {class_name} ({len(students)} Students | {len(class_days)} Recorded Days)"])
        totals = [0, 0, 0]
        for roll, name, marks in students:
            counts = [marks.count(m) for m in ("P", "L", "A")]
            totals = [x + y for x, y in zip(totals, counts)]
            # ' se Sheets naam ko formula nahi samajhta
            safe = "'" + name if name.startswith(("=", "+", "-", "@")) else name
            rows.append([class_name, roll, safe, *counts, _percent(*counts), *marks])
        rows.append([f"{class_name} Total", len(students), "Students", *totals, _percent(*totals)] + [
            sum(st[2][i] in ("P", "L") for st in students) if d in class_days else ""
            for i, d in enumerate(dates)])
        rows.append([])
    width = max(len(r) for r in rows)
    return [r + [""] * (width - len(r)) for r in rows]


def build_register(db, coaching: str) -> bytes:
    wb = Workbook()
    dash, ws = wb.active, wb.create_sheet("Master_Register")
    dash.title = "Dashboard"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style(sheet, row, width, fill=None, bold=False, color="000000"):
        for col in range(1, width + 1):
            cell = sheet.cell(row, col)
            cell.border = border
            cell.font = Font(name="Arial", size=10, bold=bold, color=color)
            cell.alignment = Alignment(horizontal="center")
            if fill:
                cell.fill = PatternFill("solid", fgColor=fill)

    dates = _dates(db)
    headers = _headers(dates)
    width, first_col = len(headers), 8
    last = get_column_letter(max(width, first_col))
    ws.append(headers)
    style(ws, 1, width, "1F3864", True, "FFFFFF")
    dash.append([f"{coaching} - Attendance Dashboard"])
    dash["A1"].font = Font(name="Arial", size=14, bold=True)
    dash.append(["Class", "Students", "Recorded Days", "Attendance %"])
    style(dash, 2, 4, "1F3864", True, "FFFFFF")

    for class_id, class_name in _classes(db):
        class_days, students = _class_data(db, class_id, dates)

        ws.append([f"CLASS: {class_name} ({len(students)} Students | {len(class_days)} Recorded Days)"])
        style(ws, ws.max_row, width, "D9E1F2", True)
        ws.cell(ws.max_row, 1).alignment = Alignment(horizontal="left")
        ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=7)
        start = ws.max_row + 1
        for roll, name, marks in students:
            row = ws.max_row + 1
            span = f"H{row}:{last}{row}"
            ws.append([class_name, roll, name,
                       f'=COUNTIF({span},"P")', f'=COUNTIF({span},"L")', f'=COUNTIF({span},"A")',
                       f"=IFERROR((D{row}+E{row})/(D{row}+E{row}+F{row}),0)"] + [m or None for m in marks])
            style(ws, row, width)
            for col in (1, 3):
                ws.cell(row, col).data_type = "s"
            ws.cell(row, 3).alignment = Alignment(horizontal="left")
            ws.cell(row, 7).number_format = "0.0%"
        end, total = ws.max_row, ws.max_row + 1

        ws.cell(total, 1, f"{class_name} Total").data_type = "s"
        ws.cell(total, 2, len(students))
        ws.cell(total, 3, "Students")
        if students:
            for col in (4, 5, 6):
                letter = get_column_letter(col)
                ws.cell(total, col, f"=SUM({letter}{start}:{letter}{end})")
            ws.cell(total, 7, f"=IFERROR((D{total}+E{total})/(D{total}+E{total}+F{total}),0)")
            ws.cell(total, 7).number_format = "0.0%"
            for col, date in enumerate(dates, first_col):
                if date in class_days:
                    area = f"{get_column_letter(col)}{start}:{get_column_letter(col)}{end}"
                    ws.cell(total, col, f'=COUNTIF({area},"P")+COUNTIF({area},"L")')
        style(ws, total, width, "F2F2F2", True)
        ws.cell(total, 7).number_format = "0.0%"
        ws.append([])

        row = dash.max_row + 1
        dash.append([class_name,
                     f"=Master_Register!B{total}",
                     f"=COUNT(Master_Register!H{total}:{last}{total})" if students else len(class_days),
                     f"=Master_Register!G{total}" if students else 0])
        style(dash, row, 4)
        dash.cell(row, 1).data_type = "s"
        dash.cell(row, 4).number_format = "0.0%"

    if dates and ws.max_row > 1:
        area = f"H2:{last}{ws.max_row}"
        for mark, fill in (("P", "C6EFCE"), ("L", "FFD966"), ("A", "FFC7CE"), ("-", "D9D9D9")):
            ws.conditional_formatting.add(area, CellIsRule(
                operator="equal", formula=[f'"{mark}"'], fill=PatternFill("solid", bgColor=fill)))
    for col in range(1, width + 1):
        ws.column_dimensions[get_column_letter(col)].width = {1: 12, 3: 28}.get(col, 11)
    for letter in "ABCD":
        dash.column_dimensions[letter].width = 18
    ws.freeze_panes = "H2"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def upload_google_sheet(rows: list[list]) -> str:
    """Status message deta hai; kabhi exception nahi uthata."""
    try:
        req = urllib.request.Request(
            WEBHOOK_URL, data=json.dumps({"rows": rows}).encode("utf-8"),
            headers={"Content-Type": "application/json"}, method="POST")
        # urllib Apps Script ka 302 khud follow karta hai
        with urllib.request.urlopen(req, timeout=30) as response:
            body = response.read().decode("utf-8", "replace").strip()
        if body.startswith("<"):
            return "Google Sheet error: script ya deployment access check karo"
        try:
            reply = json.loads(body)
        except ValueError:
            reply = None
        if isinstance(reply, dict) and (
                reply.get("ok") is False or reply.get("success") is False
                or reply.get("status") == "error" or reply.get("error")):
            return f"Google Sheet error: {str(reply.get('error') or reply.get('message') or 'script failed')[:150]}"
        return "Google Sheet updated"
    except urllib.error.HTTPError as e:
        return f"Google Sheet error: HTTP {e.code}"
    except Exception as e:
        return f"Google Sheet error: {type(e).__name__}"
