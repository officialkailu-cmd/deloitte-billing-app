from flask import Flask, render_template, request, jsonify, send_file
from datetime import datetime, timedelta
import calendar
import re
import base64
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pytz
import io
import os

app = Flask(__name__)
MASTER_EXCEL = "deloitte_billing_records.xlsx"

GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.environ.get("GITHUB_REPO", "officialkailu-cmd/deloitte-billing-app").strip()
GITHUB_BRANCH = os.environ.get("GITHUB_BRANCH", "main").strip()

IST = pytz.timezone("Asia/Kolkata")
AST = pytz.timezone("America/Halifax")

MASTER_COLUMNS = [
    "Timestamp", "Status", "Request ID", "Project Code", "Client Name", "File Name",
    "Submission (IST)", "Submission (AST)", "Effective Submission (AST)",
    "Deadline (IST)", "Deadline (AST)",
    "Complexity", "ASG PP", "No. of Slides", "Base Hours",
    "Rush 6-8%", "Rush 8-12%", "Rush Overnight%", "Rush Sat%", "Rush Sun%",
    "Total Rush %", "Final Hours", "Rate (\$)", "Total Amount (\$)"
]


def github_pull_master_excel():
    if not GITHUB_TOKEN or not GITHUB_REPO:
        return None
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{MASTER_EXCEL}?ref={GITHUB_BRANCH}"
    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }
    try:
        resp = requests.get(url, headers=headers, timeout=15)
        if resp.status_code == 200:
            data = resp.json()
            content_b64 = data.get("content", "")
            sha = data.get("sha", "")
            file_bytes = base64.b64decode(content_b64)
            with open(MASTER_EXCEL, "wb") as f:
                f.write(file_bytes)
            return sha
    except Exception as exc:
        print("GitHub pull warning:", exc)
    return None


def github_push_master_excel(commit_msg: str):
    if not GITHUB_TOKEN or not GITHUB_REPO or not os.path.exists(MASTER_EXCEL):
        return False

    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{MASTER_EXCEL}"
    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }
    sha = None
    try:
        get_resp = requests.get(f"{url}?ref={GITHUB_BRANCH}", headers=headers, timeout=15)
        if get_resp.status_code == 200:
            sha = get_resp.json().get("sha")
    except Exception:
        pass

    with open(MASTER_EXCEL, "rb") as f:
        encoded = base64.b64encode(f.read()).decode("utf-8")

    payload = {
        "message": commit_msg,
        "content": encoded,
        "branch": GITHUB_BRANCH
    }
    if sha:
        payload["sha"] = sha

    try:
        put_resp = requests.put(url, headers=headers, json=payload, timeout=20)
        return put_resp.status_code in (200, 201)
    except Exception as exc:
        print("GitHub push warning:", exc)
        return False


def parse_flexible_datetime(dt_text: str):
    if not dt_text or not str(dt_text).strip():
        return None

    s = str(dt_text).strip()
    s = re.sub(r"\b(\d{1,2})(st|nd|rd|th)\b", r"\1", s, flags=re.IGNORECASE)
    s = s.replace(",", " ")
    s = re.sub(r"\b(IST|AST|EST)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"(?<!\d)(\d{1,2})\s*(AM|PM)\b", r"\1:00 \2", s, flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s).strip()

    formats = [
        "%d %B %Y %I:%M %p",
        "%d %b %Y %I:%M %p",
        "%B %d %Y %I:%M %p",
        "%b %d %Y %I:%M %p",
        "%d %B %Y %H:%M",
        "%d %b %Y %H:%M",
        "%Y-%m-%dT%H:%M",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %I:%M %p",
        "%d-%m-%Y %H:%M",
        "%d-%m-%Y %I:%M %p",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y %I:%M %p",
        "%m/%d/%Y %I:%M %p",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def get_month_sheet_name(request_id: str, sub_dt=None) -> str:
    cleaned_id = (request_id or "").strip()
    match = re.match(r"^(\d{2})(\d{2})", cleaned_id)
    if match:
        yy = int(match.group(1))
        mm = int(match.group(2))
        if 1 <= mm <= 12:
            year = 2000 + yy
            month_name = calendar.month_name[mm]
            return f"{year} {month_name}"

    if isinstance(sub_dt, datetime):
        return f"{sub_dt.year} {calendar.month_name[sub_dt.month]}"

    now = datetime.now()
    return f"{now.year} {calendar.month_name[now.month]}"


def style_master_sheet(ws):
    header_fill = PatternFill("solid", fgColor="1A237E")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CCCCCC")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.delete_rows(1, ws.max_row)
    for c_idx, col_name in enumerate(MASTER_COLUMNS, start=1):
        cell = ws.cell(1, c_idx, col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_cell

    for c_idx in range(1, len(MASTER_COLUMNS) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_idx)].width = 20


def ensure_master_workbook():
    github_pull_master_excel()
    if os.path.exists(MASTER_EXCEL):
        return openpyxl.load_workbook(MASTER_EXCEL)
    wb = openpyxl.Workbook()
    now_sheet = get_month_sheet_name("")
    ws = wb.active
    ws.title = now_sheet[:31]
    style_master_sheet(ws)
    wb.save(MASTER_EXCEL)
    return wb


def append_final_record_to_master(sheet_name: str, new_row: dict):
    wb = ensure_master_workbook()

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        existing_headers = [ws.cell(1, c).value for c in range(1, len(MASTER_COLUMNS) + 1)]
        if existing_headers != MASTER_COLUMNS:
            style_master_sheet(ws)
    else:
        ws = wb.create_sheet(title=sheet_name[:31])
        style_master_sheet(ws)

    thin = Side(border_style="thin", color="CCCCCC")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    last_row = ws.max_row
    if last_row >= 2 and str(ws.cell(last_row, 1).value).strip().upper() == "TOTAL":
        ws.delete_rows(last_row, 1)

    next_row = ws.max_row + 1
    for c_idx, col_name in enumerate(MASTER_COLUMNS, start=1):
        cell = ws.cell(next_row, c_idx, new_row.get(col_name, ""))
        cell.border = border_cell
        cell.alignment = Alignment(horizontal="center", vertical="center")

    first_data_row = 2
    last_data_row = ws.max_row
    total_row = last_data_row + 1
    total_fill = PatternFill("solid", fgColor="E8EAF6")
    total_font = Font(name="Calibri", size=11, bold=True, color="000000")

    for c_idx, col_name in enumerate(MASTER_COLUMNS, start=1):
        t_cell = ws.cell(total_row, c_idx)
        t_cell.fill = total_fill
        t_cell.border = border_cell
        t_cell.alignment = Alignment(horizontal="center", vertical="center")
        if c_idx == 1:
            t_cell.value = "TOTAL"
            t_cell.font = total_font
        elif col_name in ["Base Hours", "Final Hours", "Total Amount (\$)"]:
            col_letter = openpyxl.utils.get_column_letter(c_idx)
            t_cell.value = f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})"
            t_cell.font = total_font
            t_cell.number_format = "\$#,##0" if col_name == "Total Amount (\$)" else "0.0"

    wb.save(MASTER_EXCEL)
    req_label = new_row.get("Request ID") or sheet_name
    return github_push_master_excel(f"Update billing record: {req_label} ({sheet_name})")


def ist_to_ast_naive(naive_ist_dt):
    if not naive_ist_dt:
        return None
    aware_ist = IST.localize(naive_ist_dt)
    aware_ast = aware_ist.astimezone(AST)
    return aware_ast.replace(tzinfo=None)


def detect_multiple_rush_flags(
    eff_sub_dt,
    due_ast_dt,
    cutoff_applied: bool,
    raw_sub_ist_dt=None,
    raw_due_ist_dt=None,
    raw_sub_ast_dt=None
) -> dict:
    flags = {
        "rush_6_8": False,
        "rush_8_12": False,
        "rush_overnight": False,
        "rush_sat": False,
        "rush_sun": False,
    }
    if not eff_sub_dt or not due_ast_dt:
        return flags

    diff_hours = (due_ast_dt - eff_sub_dt).total_seconds() / 3600.0
    if 0 < diff_hours <= 8:
        flags["rush_6_8"] = True
    if 8 < diff_hours <= 12:
        flags["rush_8_12"] = True

    is_next_day_ast = eff_sub_dt.date() < due_ast_dt.date()
    sub_before_4pm_ast = (raw_sub_ast_dt.hour < 16) if raw_sub_ast_dt else (eff_sub_dt.hour < 16)
    cond_before_4pm_next_day = is_next_day_ast and sub_before_4pm_ast

    cond_night_to_morning = False
    if raw_sub_ist_dt and raw_due_ist_dt:
        is_next_day_ist = raw_sub_ist_dt.date() < raw_due_ist_dt.date()
        sub_evening_or_night = (
            raw_sub_ist_dt.hour >= 16 or
            (raw_sub_ast_dt is not None and raw_sub_ast_dt.hour >= 16)
        )
        due_morning_before_11 = (
            (is_next_day_ist and raw_due_ist_dt.hour < 11) or
            (is_next_day_ast and due_ast_dt.hour < 11)
        )
        cond_night_to_morning = sub_evening_or_night and due_morning_before_11

    if cond_before_4pm_next_day or cond_night_to_morning:
        flags["rush_overnight"] = True

    cur_date = eff_sub_dt.date()
    while cur_date <= due_ast_dt.date():
        if cur_date.weekday() == 5:
            flags["rush_sat"] = True
        if cur_date.weekday() == 6:
            flags["rush_sun"] = True
        cur_date += timedelta(days=1)

    return flags


def compute_metrics(data: dict) -> dict:
    complexity = data.get("complexity", "High")
    asg_pp = float(data.get("asg_pp") or 0)
    slides = float(data.get("slides") or 0)
    rate = float(data.get("rate") or 29)
    status = "Final" if data.get("status") == "Final" else "Tentative"

    comp_map = {
        "Medium": {"divisor": 4.0, "mins": 30.0, "rate_label": "2 slides per hour"},
        "High": {"divisor": 3.0, "mins": 45.0, "rate_label": "1.5 slides per hour"},
        "Very High": {"divisor": 2.0, "mins": 60.0, "rate_label": "1 slide per hour"}
    }
    factors = comp_map.get(complexity, comp_map["High"])

    hours_spp = asg_pp / factors["divisor"] if asg_pp else 0.0
    total_mins = slides * factors["mins"]
    hours_slides = total_mins / 60.0
    match_pct = round((hours_slides / hours_spp) * 100) if hours_spp > 0 else 0
    base_hours = (hours_spp + hours_slides) / 2.0

    sub_ist_raw = data.get("sub_time_ist", "")
    due_ist_raw = data.get("due_time_ist", "")

    sub_ist_dt = parse_flexible_datetime(sub_ist_raw)
    due_ist_dt = parse_flexible_datetime(due_ist_raw)

    sub_ast_dt = ist_to_ast_naive(sub_ist_dt)
    due_ast_dt = ist_to_ast_naive(due_ist_dt)

    sub_ist_display = sub_ist_dt.strftime("%Y-%m-%d %I:%M %p IST") if sub_ist_dt else sub_ist_raw
    due_ist_display = due_ist_dt.strftime("%Y-%m-%d %I:%M %p IST") if due_ist_dt else due_ist_raw

    sub_ast_display = ""
    due_ast_display = ""
    eff_sub_display = ""
    eff_sub_dt = None
    cutoff_applied = False
    turnaround_hours = 0.0

    if sub_ast_dt:
        sub_ast_display = sub_ast_dt.strftime("%Y-%m-%d %I:%M %p AST")
        eff_sub_dt = sub_ast_dt
        if sub_ast_dt.hour >= 17:
            eff_sub_dt = (sub_ast_dt + timedelta(days=1)).replace(hour=8, minute=0, second=0)
            cutoff_applied = True
        eff_sub_display = eff_sub_dt.strftime("%Y-%m-%d %I:%M %p AST")

        if due_ast_dt:
            due_ast_display = due_ast_dt.strftime("%Y-%m-%d %I:%M %p AST")
            turnaround_hours = round((due_ast_dt - eff_sub_dt).total_seconds() / 3600.0, 2)

    rush_rules = [
        ("rush_6_8", 50),
        ("rush_8_12", 25),
        ("rush_overnight", 40),
        ("rush_sat", 25),
        ("rush_sun", 50),
    ]
    auto_flags = detect_multiple_rush_flags(
        eff_sub_dt,
        due_ast_dt,
        cutoff_applied,
        raw_sub_ist_dt=sub_ist_dt,
        raw_due_ist_dt=due_ist_dt,
        raw_sub_ast_dt=sub_ast_dt
    )
    has_explicit_flags = any(k in data for k, _ in rush_rules)

    active_flags = {}
    applied_pcts = []
    for flag_key, pct_val in rush_rules:
        if has_explicit_flags:
            is_active = bool(data.get(flag_key))
        else:
            is_active = bool(auto_flags.get(flag_key))
        active_flags[flag_key] = is_active
        applied_pcts.append(pct_val if is_active else 0)

    r_6_8, r_8_12, r_overnight, r_sat, r_sun = applied_pcts
    total_rush_pct = sum(applied_pcts)
    final_hours = base_hours * (1 + (total_rush_pct / 100.0))
    amount = round(final_hours * rate)

    sheet_name = get_month_sheet_name(data.get("request_id", ""), sub_ist_dt)

    return {
        "status": status,
        "sheet_name": sheet_name,
        "request_id": data.get("request_id", ""),
        "project_code": data.get("project_code", ""),
        "client_name": data.get("client_name", "Deloitte"),
        "file_name": data.get("file_name", ""),
        "complexity": complexity,
        "rate_label": factors["rate_label"],
        "mins_per_slide": int(factors["mins"]),
        "asg_pp": asg_pp,
        "hours_spp": round(hours_spp, 1),
        "slides": slides,
        "total_mins": int(total_mins),
        "hours_slides": round(hours_slides, 2),
        "match_pct": match_pct,
        "base_hours": round(base_hours, 1),
        "rush_flags": active_flags,
        "r_6_8": r_6_8,
        "r_8_12": r_8_12,
        "r_overnight": r_overnight,
        "r_sat": r_sat,
        "r_sun": r_sun,
        "total_rush_pct": total_rush_pct,
        "final_hours": round(final_hours, 1),
        "rate": int(rate),
        "amount": amount,
        "sub_ist_display": sub_ist_display,
        "due_ist_display": due_ist_display,
        "sub_ast_display": sub_ast_display,
        "due_ast_display": due_ast_display,
        "effective_sub": eff_sub_display,
        "cutoff_applied": cutoff_applied,
        "turnaround_hours": turnaround_hours
    }


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/calculate", methods=["POST"])
def calculate():
    data = request.json
    res = compute_metrics(data)
    saved = False
    message = "Calculated in Tentative mode (not saved to Master Excel)."

    if data.get("save_record"):
        if res["status"] == "Final":
            new_row = {
                "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "Status": "Final",
                "Request ID": res["request_id"],
                "Project Code": res["project_code"],
                "Client Name": res["client_name"],
                "File Name": res["file_name"],
                "Submission (IST)": res["sub_ist_display"],
                "Submission (AST)": res["sub_ast_display"],
                "Effective Submission (AST)": res["effective_sub"],
                "Deadline (IST)": res["due_ist_display"],
                "Deadline (AST)": res["due_ast_display"],
                "Complexity": res["complexity"],
                "ASG PP": res["asg_pp"],
                "No. of Slides": res["slides"],
                "Base Hours": res["base_hours"],
                "Rush 6-8%": f"{res['r_6_8']}%",
                "Rush 8-12%": f"{res['r_8_12']}%",
                "Rush Overnight%": f"{res['r_overnight']}%",
                "Rush Sat%": f"{res['r_sat']}%",
                "Rush Sun%": f"{res['r_sun']}%",
                "Total Rush %": f"{res['total_rush_pct']}%",
                "Final Hours": res["final_hours"],
                "Rate (\$)": res["rate"],
                "Total Amount (\$)": res["amount"]
            }
            synced_github = append_final_record_to_master(res["sheet_name"], new_row)
            saved = True
            sync_label = " & synced to GitHub!" if synced_github else " (Local Master Excel)."
            message = f"Saved Final record to sheet '{res['sheet_name']}'{sync_label}"
        else:
            saved = False
            message = "Tentative selected: Output generated for client, but NOT saved to the Master Excel sheet."

    res["saved"] = saved
    res["save_message"] = message
    return jsonify(res)


@app.route("/download-director-excel", methods=["POST"])
def download_director_excel():
    data = request.json
    m = compute_metrics(data)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DELOITTE"

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_orange = PatternFill("solid", fgColor="E26B0A")
    fill_blue_med = PatternFill("solid", fgColor="4BACC6")
    fill_blue_sky = PatternFill("solid", fgColor="8DB4E2")
    fill_blue_light = PatternFill("solid", fgColor="D9E1F2")
    fill_grey = PatternFill("solid", fgColor="D9D9D9")

    font_bold = Font(name="Calibri", size=11, bold=True)
    font_red = Font(name="Calibri", size=11, bold=True, color="FF0000")

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 16

    meta = [
        ("Client Name", m["client_name"]),
        ("Req ID", m["request_id"]),
        ("File Name", m["file_name"]),
        ("Project Code", m["project_code"])
    ]
    for idx, (label, val) in enumerate(meta, start=1):
        ws.cell(idx, 1, label).alignment = align_center
        ws.cell(idx, 2, val).alignment = align_left
        for c in range(1, 4):
            ws.cell(idx, c).border = border_all

    ws.cell(5, 2, "Enter ASG PP").font = font_bold
    ws.cell(5, 2).alignment = align_center
    ws.cell(5, 3, "Enter %").font = font_red
    ws.cell(5, 3).alignment = align_center

    c6 = ws.cell(6, 2, m["asg_pp"])
    c6.font = font_bold
    c6.fill = fill_orange
    c6.alignment = align_center
    c6.number_format = "0.0"
    c6.border = border_all

    ws.cell(7, 1, "Based on SPP").font = font_bold
    ws.cell(7, 1).alignment = align_center
    c7b = ws.cell(7, 2, "Hours")
    c7b.fill = fill_blue_med
    c7b.alignment = align_center
    c7b.border = border_all

    divisor = 4 if m["complexity"] == "Medium" else (2 if m["complexity"] == "Very High" else 3)
    c7c = ws.cell(7, 3, f"=B6/{divisor}")
    c7c.font = font_bold
    c7c.fill = fill_blue_med
    c7c.alignment = align_center
    c7c.number_format = "0.0"
    c7c.border = border_all

    ws.cell(10, 2, "Enter No of slides").font = font_bold
    ws.cell(10, 2).alignment = align_center

    c11 = ws.cell(11, 2, m["slides"])
    c11.font = font_bold
    c11.fill = fill_orange
    c11.alignment = align_center
    c11.number_format = "0.0"
    c11.border = border_all

    ws.cell(12, 2, "No.of slides").font = font_bold
    ws.cell(12, 2).fill = fill_blue_light
    ws.cell(12, 2).border = border_all
    c12c = ws.cell(12, 3, "=B11")
    c12c.alignment = align_center
    c12c.number_format = "0.0"
    c12c.border = border_all

    ws.cell(13, 1, m["rate_label"]).font = font_bold
    ws.cell(13, 1).alignment = align_center
    ws.cell(13, 2, "Mins/slide").font = font_bold
    ws.cell(13, 2).fill = fill_blue_light
    ws.cell(13, 2).border = border_all
    c13c = ws.cell(13, 3, m["mins_per_slide"])
    c13c.alignment = align_center
    c13c.border = border_all

    ws.cell(14, 2, "Total minutes").font = font_bold
    ws.cell(14, 2).fill = fill_blue_light
    ws.cell(14, 2).border = border_all
    c14c = ws.cell(14, 3, "=C12*C13")
    c14c.alignment = align_center
    c14c.border = border_all

    ws.cell(15, 2, "Total hours").font = font_bold
    ws.cell(15, 2).fill = fill_blue_med
    ws.cell(15, 2).border = border_all
    c15c = ws.cell(15, 3, "=C14/60")
    c15c.font = font_bold
    c15c.fill = fill_blue_med
    c15c.alignment = align_center
    c15c.number_format = "0.00"
    c15c.border = border_all

    ws.cell(16, 2, "MATCH").alignment = align_center
    ws.cell(16, 2).border = border_all
    c16c = ws.cell(16, 3, "=IFERROR(C15/C7, 0)")
    c16c.alignment = align_center
    c16c.number_format = "0%"
    c16c.border = border_all

    ws.cell(18, 2, "AVERAGE").font = font_bold
    ws.cell(18, 2).alignment = align_center

    ws.cell(19, 1, "Rules").font = font_bold
    ws.cell(19, 1).alignment = align_center
    c19b = ws.cell(19, 2, "Hours")
    c19b.fill = fill_blue_sky
    c19b.alignment = align_center
    c19b.border = border_all
    c19c = ws.cell(19, 3, "=AVERAGE(C7,C15)")
    c19c.font = font_bold
    c19c.fill = fill_blue_sky
    c19c.alignment = align_center
    c19c.number_format = "0.0"
    c19c.border = border_all

    rush_rows = [
        (0.50, "6-8 Hours Rush fee%", m["r_6_8"] / 100.0),
        (0.25, "8-12 hours Rush fee %", m["r_8_12"] / 100.0),
        (0.40, "Overnight Rush Fee%", m["r_overnight"] / 100.0),
        (0.25, "Saturday Rush fee %", m["r_sat"] / 100.0),
        (0.50, "Sunday Rush fees %", m["r_sun"] / 100.0),
    ]
    for offset, (rule_pct, label, applied_pct) in enumerate(rush_rows):
        r = 20 + offset
        c_a = ws.cell(r, 1, rule_pct)
        c_a.alignment = align_center
        c_a.number_format = "0%"
        c_a.border = border_all

        c_b = ws.cell(r, 2, label)
        c_b.alignment = align_center
        c_b.border = border_all

        c_c = ws.cell(r, 3, applied_pct)
        c_c.alignment = align_center
        c_c.number_format = "0%"
        c_c.border = border_all

    c25b = ws.cell(25, 2, "Total rush fees%")
    c25b.fill = fill_grey
    c25b.alignment = align_center
    c25b.border = border_all
    c25c = ws.cell(25, 3, "=SUM(C20:C24)")
    c25c.font = font_bold
    c25c.fill = fill_grey
    c25c.alignment = align_center
    c25c.number_format = "0%"
    c25c.border = border_all

    c26b = ws.cell(26, 2, "Hours including Rush fees")
    c26b.fill = fill_blue_sky
    c26b.alignment = align_center
    c26b.border = border_all
    c26c = ws.cell(26, 3, "=C19*(1+C25)")
    c26c.fill = fill_blue_sky
    c26c.alignment = align_center
    c26c.number_format = "0.0"
    c26c.border = border_all

    c27b = ws.cell(27, 2, "Rate")
    c27b.alignment = align_center
    c27b.border = border_all
    c27c = ws.cell(27, 3, m["rate"])
    c27c.alignment = align_center
    c27c.number_format = "\$#,##0"
    c27c.border = border_all

    c28b = ws.cell(28, 2, "Amount")
    c28b.font = font_bold
    c28b.fill = fill_grey
    c28b.alignment = align_center
    c28b.border = border_all
    c28c = ws.cell(28, 3, "=C26*C27")
    c28c.font = font_bold
    c28c.fill = fill_grey
    c28c.alignment = align_center
    c28c.number_format = "\$#,##0"
    c28c.border = border_all

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"KC_Approval_{m['status']}_{m['request_id'] or 'Deloitte'}.xlsx"
    return send_file(output, as_attachment=True, download_name=filename)


@app.route("/download-monthly-report")
def download_monthly_report():
    source_wb = ensure_master_workbook()
    selected_sheet = request.args.get("sheet", "").strip()

    if selected_sheet:
        if selected_sheet not in source_wb.sheetnames:
            ws = source_wb.create_sheet(title=selected_sheet[:31])
            style_master_sheet(ws)
            source_wb.save(MASTER_EXCEL)
        sheets_to_export = [selected_sheet]
    else:
        sheets_to_export = source_wb.sheetnames

    out_wb = openpyxl.Workbook()
    out_wb.remove(out_wb.active)

    for s_name in sheets_to_export:
        src_ws = source_wb[s_name]
        dst_ws = out_wb.create_sheet(title=s_name[:31])
        for r in range(1, src_ws.max_row + 1):
            for c in range(1, src_ws.max_column + 1):
                src_cell = src_ws.cell(r, c)
                dst_cell = dst_ws.cell(r, c, src_cell.value)
                if src_cell.has_style:
                    dst_cell.font = Font(
                        name=src_cell.font.name,
                        size=src_cell.font.size,
                        bold=src_cell.font.bold,
                        color=src_cell.font.color
                    )
                    dst_cell.fill = PatternFill(
                        fill_type=src_cell.fill.fill_type,
                        fgColor=src_cell.fill.fgColor
                    )
                    dst_cell.border = Border(
                        left=src_cell.border.left,
                        right=src_cell.border.right,
                        top=src_cell.border.top,
                        bottom=src_cell.border.bottom
                    )
                    dst_cell.alignment = Alignment(
                        horizontal=src_cell.alignment.horizontal,
                        vertical=src_cell.alignment.vertical
                    )
                    dst_cell.number_format = src_cell.number_format
        for c_idx in range(1, src_ws.max_column + 1):
            col_letter = openpyxl.utils.get_column_letter(c_idx)
            dst_ws.column_dimensions[col_letter].width = src_ws.column_dimensions[col_letter].width or 20

    output = io.BytesIO()
    out_wb.save(output)
    output.seek(0)
    safe_label = selected_sheet.replace(" ", "_") if selected_sheet else "All_Months"
    return send_file(output, as_attachment=True, download_name=f"Deloitte_Report_{safe_label}.xlsx")


@app.route("/download-master-excel")
def download_master_excel():
    ensure_master_workbook()
    return send_file(MASTER_EXCEL, as_attachment=True, download_name=MASTER_EXCEL)


if __name__ == "__main__":
    app.run(debug=True)
