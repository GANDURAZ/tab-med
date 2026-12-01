import calendar
import os
from datetime import date, datetime
from io import BytesIO
from flask import (
    Flask, render_template, redirect, url_for, request, flash,
    abort, send_file, send_from_directory,
)
from flask_login import (
    LoginManager, login_user, logout_user,
    login_required, current_user,
)
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
import holidays

import db as database
from models import (
    get_user_by_id, get_user_by_username,
    get_all_users, create_user, update_user, update_password,
    get_all_shifts, get_shift_by_id,
    create_shift, update_shift, delete_shift,
    get_entries_for_month, apply_shift_changes,
    get_requirements_for_month, replace_requirements_for_month,
    get_monthly_summary, get_shift_logs_enriched,
    get_taken_count_for_month, restricted_shift_ids,
    COLOR_LABELS, shift_duration_hours,
    expire_old_shift_requests, create_shift_request, delete_shift_request,
    get_pending_requests_count, get_pending_requests_enriched,
    get_user_pending_requests, approve_shift_request, reject_shift_request,
)

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-secret-change-me")

database.init_app(app)

with app.app_context():
    database.bootstrap()

login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Требуется авторизация"
login_manager.login_message_category = "warning"


@login_manager.user_loader
def load_user(user_id):
    user = get_user_by_id(int(user_id))
    if user is None or not user.is_active:
        return None
    return user


ROLES = [
    ("user",     "Сотрудник"),
    ("observer", "Наблюдатель"),
    ("manager",  "Руководитель"),
    ("admin",    "Администратор"),
]
ROLES_MAP = dict(ROLES)
SITES = ["Балаклавский", "Айвазовского"]

MONTH_NAMES = [
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
]
WEEKDAY_SHORT = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]

# ---------- Производственный календарь ----------
RU_HOLIDAYS = holidays.Russia(years=range(2024, 2031))

# ---------- Excel ----------
_THIN_SIDE = Side(border_style="thin", color="D0D7DE")
_EXCEL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_WRAP_TOP = Alignment(wrap_text=True, vertical="top")
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _apply_borders(ws, row_from, col_from, row_to, col_to):
    for r in range(row_from, row_to + 1):
        for c in range(col_from, col_to + 1):
            ws.cell(row=r, column=c).border = _EXCEL_BORDER


@app.route("/favicon.ico")
def favicon():
    return send_from_directory(
        app.static_folder, "favicon.png", mimetype="image/png"
    )


# ---------- Права ----------

def _can_create(editor) -> bool:
    return editor.is_authenticated and editor.role in ("admin", "manager")


def _can_edit(editor, target) -> bool:
    if not editor.is_authenticated:
        return False
    if editor.role == "admin":
        return True if editor.is_first_admin else editor.id == target.id
    if editor.role == "manager":
        return target.role != "admin"
    return False


def _allowed_roles_for_create(editor) -> list[str]:
    if not editor.is_authenticated:
        return []
    if editor.role == "admin":
        return ["user", "observer", "manager", "admin"]
    if editor.role == "manager":
        return ["user"]
    return []


def _allowed_roles_for_edit(editor, target) -> list[str]:
    if not editor.is_authenticated:
        return []
    if editor.role == "admin":
        return ["user", "observer", "manager", "admin"]
    if editor.role == "manager":
        return ["user"]
    return []


def _can_edit_user_helper(target) -> bool:
    return current_user.is_authenticated and _can_edit(current_user, target)


def _visible_users_for(editor):
    if not editor.is_authenticated:
        return []
    if editor.role in ("admin", "manager"):
        return get_all_users()
    return []


@app.context_processor
def inject_constants():
    can_create = _can_create(current_user) if current_user.is_authenticated else False
    pending_count = 0
    pending_requests = []
    if current_user.is_authenticated and current_user.can_view_employees:
        expire_old_shift_requests()
        pending_count = get_pending_requests_count()
        if pending_count > 0:
            pending_requests = get_pending_requests_enriched()
    return {
        "ROLES": ROLES,
        "ROLES_MAP": ROLES_MAP,
        "SITES": SITES,
        "MONTH_NAMES": MONTH_NAMES,
        "COLOR_LABELS": COLOR_LABELS,
        "can_create_users": can_create,
        "can_edit_user": _can_edit_user_helper,
        "pending_count": pending_count,
        "pending_requests": pending_requests,
    }


# ---------- Авторизация ----------

@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("timesheet"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = get_user_by_username(username)
        if user and user.check_password(password):
            if not user.is_active:
                flash("Учётная запись уволена. Доступ закрыт.", "danger")
                return render_template("login.html"), 403
            login_user(user)
            return redirect(url_for("timesheet"))
        flash("Неверный логин или пароль", "danger")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


# ---------- Хелперы ----------

def _parse_month_param(raw: str | None) -> tuple[int, int]:
    today = date.today()
    if not raw:
        return today.year, today.month
    try:
        y, m = raw.split("-")
        y, m = int(y), int(m)
        if not (1 <= m <= 12) or not (2000 <= y <= 2100):
            raise ValueError
        return y, m
    except (ValueError, AttributeError):
        return today.year, today.month


def _build_days(year: int, month: int) -> list[dict]:
    days_in_month = calendar.monthrange(year, month)[1]
    today_iso = date.today().isoformat()
    days = []
    for d in range(1, days_in_month + 1):
        dt = date(year, month, d)
        iso = dt.isoformat()
        is_weekend = dt.weekday() >= 5
        is_holiday = dt in RU_HOLIDAYS
        days.append({
            "day": d, "date": iso,
            "weekday": WEEKDAY_SHORT[dt.weekday()],
            "is_weekend": is_weekend,
            "is_holiday": is_holiday,
            "is_non_working": is_weekend or is_holiday,
            "is_today": iso == today_iso,
            "is_past": iso < today_iso,
        })
    return days


def _month_nav(year: int, month: int) -> tuple[str, str]:
    if month == 1:
        prev_y, prev_m = year - 1, 12
    else:
        prev_y, prev_m = year, month - 1
    if month == 12:
        next_y, next_m = year + 1, 1
    else:
        next_y, next_m = year, month + 1
    return f"{prev_y:04d}-{prev_m:02d}", f"{next_y:04d}-{next_m:02d}"


def _parse_entries_form(form, year: int, month: int,
                        allow_past: bool, today_iso: str, target) -> dict:
    prefix = f"{year:04d}-{month:02d}-"
    restricted = restricted_shift_ids(target)
    result: dict = {}
    for key in form.keys():
        if not key.startswith("entry_"):
            continue
        rest = key[len("entry_"):]
        wd, _, sid_raw = rest.rpartition("_")
        if not wd.startswith(prefix):
            continue
        if not allow_past and wd < today_iso:
            continue
        if not sid_raw.isdigit():
            continue
        sid = int(sid_raw)
        if sid in restricted:
            continue
        if get_shift_by_id(sid) is None:
            continue
        result.setdefault(wd, set()).add(sid)
    return result


def _resolve_filters(all_shifts, args):
    site_filter = (args.get("site") or "").strip()
    if site_filter and site_filter not in SITES:
        site_filter = ""
    all_ids = {s.id for s in all_shifts}
    if "filter_submitted" in args:
        raw_list = args.getlist("shift")
        shift_filter = {int(x) for x in raw_list if x.isdigit()}
        shift_filter_active = bool(shift_filter)
    elif args.get("shifts") is not None:
        raw = args.get("shifts") or ""
        shift_filter = {int(x) for x in raw.split(",") if x.strip().isdigit()}
        shift_filter_active = bool(shift_filter)
    else:
        shift_filter = set()
        shift_filter_active = False
    shift_filter = shift_filter & all_ids
    if shift_filter_active and not shift_filter:
        shift_filter_active = False
    return site_filter, shift_filter, shift_filter_active


def _prepare_timesheet_data(year, month, args):
    days = _build_days(year, month)
    
    all_users = get_all_users()
    all_shifts = get_all_shifts()
    entries = get_entries_for_month(year, month)
    
    users_with_shifts_in_month = set(uid for (uid, wd) in entries.keys())

    # 1. В табеле показываем ТОЛЬКО роль "user" (даже для админа)
    visible_users = []
    for u in all_users:
        if u.role != "user":
            continue
        if not u.is_active and u.id not in users_with_shifts_in_month:
            continue
        if u.is_hidden and u.id not in users_with_shifts_in_month:
            continue
        visible_users.append(u)

    requirements = get_requirements_for_month(year, month)
    taken_counts = get_taken_count_for_month(year, month)

    site_filter, shift_filter, shift_filter_active = _resolve_filters(all_shifts, args)

    all_shift_ids = {s.id for s in all_shifts}
    if shift_filter_active:
        display_shift_ids = shift_filter
        checked_shift_ids = shift_filter
    else:
        display_shift_ids = all_shift_ids
        checked_shift_ids = set()

    display_shifts = [s for s in all_shifts if s.id in display_shift_ids]
    shifts_by_id = {s.id: s for s in display_shifts}

    users = visible_users
    if site_filter:
        users = [u for u in users if u.site == site_filter]

    if shift_filter_active:
        uid_with_shift = set()
        for (uid, wd), sids in entries.items():
            if sids & display_shift_ids:
                uid_with_shift.add(uid)
        users = [u for u in users if u.id in uid_with_shift]

    filtered_ids = {u.id for u in users}
    shift_day_counts: dict = {}
    day_totals: dict = {}
    user_totals: dict = {}
    for (uid, wd), sids in entries.items():
        if uid not in filtered_ids:
            continue
        for sid in sids:
            if sid not in display_shift_ids:
                continue
            shift_day_counts[(sid, wd)] = shift_day_counts.get((sid, wd), 0) + 1
            day_totals[wd] = day_totals.get(wd, 0) + 1
            user_totals[uid] = user_totals.get(uid, 0) + 1

    grand_total = sum(day_totals.values())

    unique_display_names: list = []
    display_name_ids: dict = {}
    for s in display_shifts:
        if s.name not in display_name_ids:
            display_name_ids[s.name] = []
            unique_display_names.append(s.name)
        display_name_ids[s.name].append(s.id)

    name_day_counts: dict = {}
    for name in unique_display_names:
        for d in days:
            cnt = sum(shift_day_counts.get((sid, d["date"]), 0) for sid in display_name_ids[name])
            if cnt:
                name_day_counts[(name, d["date"])] = cnt

    unique_all_names: list = []
    all_name_ids: dict = {}
    for s in all_shifts:
        if s.name not in all_name_ids:
            all_name_ids[s.name] = []
            unique_all_names.append(s.name)
        all_name_ids[s.name].append(s.id)

    name_req_day: dict = {}
    name_taken_day: dict = {}
    for name in unique_all_names:
        for d in days:
            req_sum = sum(requirements.get((d["date"], sid), 0) for sid in all_name_ids[name])
            taken_sum = sum(taken_counts.get((d["date"], sid), 0) for sid in all_name_ids[name])
            if req_sum or taken_sum:
                name_req_day[(name, d["date"])] = req_sum
                name_taken_day[(name, d["date"])] = taken_sum

    return {
        "days": days, "users": users, "shifts": display_shifts,
        "all_shifts": all_shifts, "shifts_by_id": shifts_by_id,
        "entries": entries, "requirements": requirements,
        "taken_counts": taken_counts, "shift_day_counts": shift_day_counts,
        "day_totals": day_totals, "user_totals": user_totals,
        "grand_total": grand_total, "site_filter": site_filter,
        "shift_filter": shift_filter, "shift_filter_active": shift_filter_active,
        "checked_shift_ids": checked_shift_ids,
        "unique_display_names": unique_display_names,
        "name_day_counts": name_day_counts,
        "unique_all_names": unique_all_names,
        "name_req_day": name_req_day, "name_taken_day": name_taken_day,
    }


# ---------- Табель ----------

@app.route("/", methods=["GET", "POST"])
@login_required
def timesheet():
    year, month = _parse_month_param(request.values.get("month"))
    month_str = f"{year:04d}-{month:02d}"

    if request.method == "POST":
        if current_user.is_observer or not current_user.can_view_employees:
            flash("Недостаточно прав для изменения потребностей.", "danger")
            return redirect(url_for("timesheet", month=month_str))
        reqs: dict = {}
        for key in request.form.keys():
            if not key.startswith("req_"):
                continue
            rest = key[len("req_"):]
            wd, _, sid_raw = rest.rpartition("_")
            if not wd.startswith(month_str + "-"):
                continue
            if not sid_raw.isdigit():
                continue
            try:
                count = int(request.form.get(key) or 0)
            except (ValueError, TypeError):
                count = 0
            if count < 0:
                count = 0
            reqs[(wd, int(sid_raw))] = count
        replace_requirements_for_month(year, month, reqs)
        flash("Потребности сохранены.", "success")
        return redirect(url_for("timesheet", month=month_str))

    data = _prepare_timesheet_data(year, month, request.args)
    prev_month, next_month = _month_nav(year, month)
    shifts_param = (",".join(str(x) for x in sorted(data["shift_filter"]))
                    if data["shift_filter_active"] else "")

    return render_template(
        "timesheet.html",
        active="timesheet",
        year=year, month=month, month_str=month_str,
        month_label=f"{MONTH_NAMES[month - 1]} {year}",
        prev_month=prev_month, next_month=next_month,
        shifts_param=shifts_param, **data,
    )


@app.route("/timesheet/export")
@login_required
def timesheet_export():
    year, month = _parse_month_param(request.values.get("month"))
    month_str = f"{year:04d}-{month:02d}"
    data = _prepare_timesheet_data(year, month, request.args)

    days = data["days"]; users = data["users"]
    shifts = data["shifts"]; shifts_by_id = data["shifts_by_id"]
    entries = data["entries"]; shift_day_counts = data["shift_day_counts"]
    display_shift_ids = {s.id for s in shifts}

    wb = Workbook()
    ws = wb.active
    ws.title = f"Табель {MONTH_NAMES[month - 1]} {year}"

    header = ["ФИО", "Площадка"] + [f"{d['day']} {d['weekday']}" for d in days]
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = _CENTER

    for u in users:
        row = [u.full_name or u.username, u.site or ""]
        for d in days:
            sids = entries.get((u.id, d["date"]), set())
            times = [f"{shifts_by_id[sid].time_start}–{shifts_by_id[sid].time_end}"
                     for sid in sorted(sids)
                     if sid in display_shift_ids and sid in shifts_by_id]
            row.append("\n".join(times) if times else "")
        ws.append(row)
        row_idx = ws.max_row
        max_lines = max([1] + [v.count("\n") + 1 for v in row if isinstance(v, str)])
        ws.row_dimensions[row_idx].height = 15 * max_lines
        for cell in ws[row_idx]:
            cell.alignment = _WRAP_TOP

    total_row = ["Итого", ""]
    max_lines_total = 1
    for d in days:
        parts = []
        for s in shifts:
            c = shift_day_counts.get((s.id, d["date"]), 0)
            if c:
                parts.append(f"{s.time_start}–{s.time_end} - {c}")
        text = "\n".join(parts)
        if text:
            max_lines_total = max(max_lines_total, text.count("\n") + 1)
        total_row.append(text)
    ws.append(total_row)
    row_idx = ws.max_row
    ws.row_dimensions[row_idx].height = 15 * max_lines_total
    for cell in ws[row_idx]:
        cell.font = Font(bold=True)
        cell.alignment = _WRAP_TOP

    name_day_counts = data["name_day_counts"]
    unique_display_names = data["unique_display_names"]
    name_row = ["Итого по названиям", ""]
    max_lines_name = 1
    for d in days:
        parts = []
        for name in unique_display_names:
            c = name_day_counts.get((name, d["date"]), 0)
            if c:
                parts.append(f"{name}: {c}")
        text = "\n".join(parts)
        if text:
            max_lines_name = max(max_lines_name, text.count("\n") + 1)
        name_row.append(text)
    ws.append(name_row)
    row_idx = ws.max_row
    ws.row_dimensions[row_idx].height = 15 * max_lines_name
    for cell in ws[row_idx]:
        cell.font = Font(bold=True)
        cell.alignment = _WRAP_TOP

    last_col = 2 + len(days)
    _apply_borders(ws, 1, 1, ws.max_row, last_col)

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 14
    for i in range(3, last_col + 1):
        col_letter = ""
        n = i
        while n > 0:
            n, r = divmod(n - 1, 26)
            col_letter = chr(65 + r) + col_letter
        ws.column_dimensions[col_letter].width = 14

    buf = BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=f"timesheet_{month_str}.xlsx")


# ---------- Выбор смен ----------

def _available_shifts_for(target):
    restricted = restricted_shift_ids(target)
    return [s for s in get_all_shifts() if s.id not in restricted]


def _build_cell_state(target, entries_map, pending_map, days, shifts):
    result = {}
    for d in days:
        for s in shifts:
            date_str = d["date"]
            sid = s.id
            applied = sid in entries_map.get(date_str, set())
            p = pending_map.get((date_str, sid))
            if p:
                checked = (p["action"] == "add")
            else:
                checked = applied
            result[(date_str, sid)] = {"checked": checked, "pending": p, "applied": applied}
    return result


def _process_shift_requests(actor, target, year, month, new_entries, days, shifts):
    today_iso = date.today().isoformat()
    prefix = f"{year:04d}-{month:02d}-"

    entries = get_entries_for_month(year, month)
    applied_map = {}
    for (uid, dt), sids in entries.items():
        if uid == target.id:
            applied_map[dt] = set(sids)

    pending_list = get_user_pending_requests(target.id)
    pending_map = {}
    for r in pending_list:
        if not r["work_date"].startswith(prefix):
            continue
        pending_map[(r["work_date"], r["shift_id"])] = r

    state = _build_cell_state(target, applied_map, pending_map, days, shifts)
    created = 0

    for d in days:
        date_str = d["date"]
        for s in shifts:
            info = state[(date_str, s.id)]
            was_checked = info["checked"]
            now_checked = s.id in new_entries.get(date_str, set())
            if was_checked == now_checked:
                continue
            p = info["pending"]
            applied = info["applied"]

            if now_checked:
                if p and p["action"] == "remove":
                    delete_shift_request(p["id"])
                elif not applied and not p:
                    req_type = "shift" if date_str >= today_iso else "change"
                    create_shift_request(target.id, date_str, s.id, req_type, "add")
                    _log_request(actor, target, f"request_{req_type}_add", date_str, s.id)
                    created += 1
            else:
                if p and p["action"] == "add":
                    delete_shift_request(p["id"])
                elif applied and not p:
                    req_type = "shift" if date_str >= today_iso else "change"
                    create_shift_request(target.id, date_str, s.id, req_type, "remove")
                    _log_request(actor, target, f"request_{req_type}_remove", date_str, s.id)
                    created += 1
    return created


def _log_request(actor, target, action, work_date, shift_id):
    db = database.get_db()
    shift = get_shift_by_id(shift_id)
    if not shift:
        return
    now_iso = datetime.now().isoformat(timespec="seconds")
    db.execute(
        "INSERT INTO shift_logs "
        " (actor_id, target_id, action, work_date, shift_id, "
        "  shift_name, time_start, time_end, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (actor.id, target.id, action, work_date, shift_id,
         shift.name, shift.time_start, shift.time_end, now_iso),
    )
    db.commit()


@app.route("/my-shifts", methods=["GET", "POST"])
@login_required
def my_shifts():
    if current_user.is_observer:
        abort(403)

    year, month = _parse_month_param(request.values.get("month"))
    month_str = f"{year:04d}-{month:02d}"
    target = current_user

    expire_old_shift_requests()

    days = _build_days(year, month)
    shifts = _available_shifts_for(target)

    if request.method == "POST":
        today_iso = date.today().isoformat()
        new_entries = _parse_entries_form(request.form, year, month, True, today_iso, target)
        count = _process_shift_requests(current_user, target, year, month, new_entries, days, shifts)
        if count:
            flash(f"Отправлено запросов: {count}. Ожидайте подтверждения руководителя.", "success")
        else:
            flash("Изменений нет.", "info")
        return redirect(url_for("my_shifts", month=month_str))

    entries = get_entries_for_month(year, month)
    my_entries: dict = {}
    for (uid, dt), sids in entries.items():
        if uid == target.id:
            my_entries[dt] = sids

    pending_list = get_user_pending_requests(target.id)
    pending_map = {}
    for r in pending_list:
        if not r["work_date"].startswith(month_str + "-"):
            continue
        pending_map[(r["work_date"], r["shift_id"])] = r

    cell_state = _build_cell_state(target, my_entries, pending_map, days, shifts)

    requirements = get_requirements_for_month(year, month)
    taken_counts = get_taken_count_for_month(year, month)
    prev_month, next_month = _month_nav(year, month)

    return render_template(
        "my_shifts.html",
        target_user=target, allow_past=True,
        self_url=url_for("my_shifts"), active=None,
        year=year, month=month,
        month_label=f"{MONTH_NAMES[month - 1]} {year}",
        days=days, shifts=shifts,
        my_entries=my_entries, cell_state=cell_state,
        requirements=requirements, taken_counts=taken_counts,
        prev_month=prev_month, next_month=next_month,
    )


@app.route("/employees/<int:user_id>/shifts", methods=["GET", "POST"])
@login_required
def employee_shifts(user_id):
    target = get_user_by_id(user_id)
    if not target:
        flash("Сотрудник не найден.", "danger")
        return redirect(url_for("employees"))
    if not _can_edit(current_user, target):
        flash("Недостаточно прав для управления сменами этого сотрудника.", "danger")
        return redirect(url_for("timesheet"))

    year, month = _parse_month_param(request.values.get("month"))
    month_str = f"{year:04d}-{month:02d}"

    if request.method == "POST":
        today_iso = date.today().isoformat()
        new_entries = _parse_entries_form(request.form, year, month, True, today_iso, target)
        apply_shift_changes(current_user, target, year, month, new_entries, allow_past=True)
        flash(f"Смены для «{target.full_name or target.username}» сохранены.", "success")
        return redirect(url_for("employee_shifts", user_id=user_id, month=month_str))

    days = _build_days(year, month)
    shifts = _available_shifts_for(target)
    entries = get_entries_for_month(year, month)
    my_entries: dict = {}
    for (uid, dt), sids in entries.items():
        if uid == target.id:
            my_entries[dt] = sids
    pending_list = get_user_pending_requests(target.id)
    pending_map = {}
    for r in pending_list:
        if not r["work_date"].startswith(month_str + "-"):
            continue
        pending_map[(r["work_date"], r["shift_id"])] = r
    cell_state = _build_cell_state(target, my_entries, pending_map, days, shifts)

    requirements = get_requirements_for_month(year, month)
    taken_counts = get_taken_count_for_month(year, month)
    prev_month, next_month = _month_nav(year, month)

    return render_template(
        "my_shifts.html",
        target_user=target, allow_past=True,
        self_url=url_for("employee_shifts", user_id=user_id), active=None,
        year=year, month=month,
        month_label=f"{MONTH_NAMES[month - 1]} {year}",
        days=days, shifts=shifts, my_entries=my_entries,
        cell_state=cell_state,
        requirements=requirements, taken_counts=taken_counts,
        prev_month=prev_month, next_month=next_month,
    )


# ---------- Уведомления (одобрение/отклонение запросов) ----------

@app.route("/requests/<int:request_id>/approve", methods=["POST"])
@login_required
def approve_request(request_id):
    if not current_user.can_view_employees:
        abort(403)
    approve_shift_request(request_id, current_user)
    flash("Запрос подтверждён.", "success")
    return redirect(request.referrer or url_for("timesheet"))


@app.route("/requests/<int:request_id>/reject", methods=["POST"])
@login_required
def reject_request(request_id):
    if not current_user.can_view_employees:
        abort(403)
    reject_shift_request(request_id, current_user)
    flash("Запрос отклонён.", "warning")
    return redirect(request.referrer or url_for("timesheet"))


# ---------- ЛК сотрудника ----------

@app.route("/employees/<int:user_id>/profile")
@login_required
def employee_profile(user_id):
    target = get_user_by_id(user_id)
    if not target:
        flash("Сотрудник не найден.", "danger")
        return redirect(url_for("employees"))
    if not _can_edit(current_user, target):
        flash("Недостаточно прав для просмотра ЛК этого сотрудника.", "danger")
        return redirect(url_for("timesheet"))

    year, month = _parse_month_param(request.values.get("month"))
    days = _build_days(year, month)
    shifts = get_all_shifts()
    shifts_by_id = {s.id: s for s in shifts}
    entries = get_entries_for_month(year, month)
    my_entries: dict = {}
    for (uid, dt), sids in entries.items():
        if uid == target.id:
            my_entries[dt] = sids
    summary = get_monthly_summary(year, month)
    my_summary = summary.get(target.id, {})
    prev_month, next_month = _month_nav(year, month)

    return render_template(
        "profile.html", active="timesheet",
        target_user=target, is_self=False,
        year=year, month=month,
        month_label=f"{MONTH_NAMES[month - 1]} {year}",
        days=days, shifts=shifts, shifts_by_id=shifts_by_id,
        my_entries=my_entries, my_summary=my_summary,
        my_pending=[], prev_month=prev_month, next_month=next_month,
    )


def _export_profile(target, month_raw):
    year, month = _parse_month_param(month_raw)
    month_str = f"{year:04d}-{month:02d}"
    days = _build_days(year, month)
    shifts = get_all_shifts()
    shifts_by_id = {s.id: s for s in shifts}
    entries = get_entries_for_month(year, month)
    my_entries: dict = {}
    for (uid, dt), sids in entries.items():
        if uid == target.id:
            my_entries[dt] = sids

    wb = Workbook()
    ws = wb.active
    ws.title = f"Смены {MONTH_NAMES[month - 1]} {year}"

    ws.append(["Сотрудник:", target.full_name or target.username, ""])
    ws.cell(row=1, column=1).font = Font(bold=True)
    ws.append(["Логин:", target.username, ""])
    ws.cell(row=2, column=1).font = Font(bold=True)
    ws.append(["Период:", f"{MONTH_NAMES[month - 1]} {year}", ""])
    ws.cell(row=3, column=1).font = Font(bold=True)
    _apply_borders(ws, 1, 1, 3, 2)

    ws.append(["", "", ""])
    day_header_row = ws.max_row + 1
    ws.append(["Дата", "День", "Смены"])
    for cell in ws[day_header_row]:
        cell.font = Font(bold=True); cell.alignment = _CENTER

    total_shifts = 0
    for d in days:
        sids = my_entries.get(d["date"], set())
        times = []
        for sid in sorted(sids):
            if sid in shifts_by_id:
                s = shifts_by_id[sid]
                times.append(f"{s.time_start}–{s.time_end}")
                total_shifts += 1
        ws.append([f"{d['day']:02d}.{month:02d}", d["weekday"],
                   "\n".join(times) if times else ""])
        row_idx = ws.max_row
        ws.row_dimensions[row_idx].height = 15 * max(1, len(times))
        for col_idx in range(1, 4):
            ws.cell(row=row_idx, column=col_idx).alignment = _WRAP_TOP

    _apply_borders(ws, day_header_row, 1, ws.max_row, 3)

    ws.append(["", "", ""])
    total_row = ws.max_row + 1
    ws.append(["Всего смен:", total_shifts, ""])
    ws.cell(row=total_row, column=1).font = Font(bold=True)
    _apply_borders(ws, total_row, 1, total_row, 2)

    ws.append(["", "", ""])
    ws.append(["Сводка по сменам:", "", ""])
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True)

    summary_header_row = ws.max_row + 1
    ws.append(["Смена", "Количество", ""])
    for cell in ws[summary_header_row]:
        cell.font = Font(bold=True); cell.alignment = _CENTER
    for s in shifts:
        cnt = sum(1 for sids in my_entries.values() if s.id in sids)
        ws.append([f"{s.time_start}–{s.time_end}", cnt, ""])
    _apply_borders(ws, summary_header_row, 1, ws.max_row, 2)

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 20

    buf = BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=f"shifts_{target.username}_{month_str}.xlsx")


@app.route("/profile/export")
@login_required
def profile_export():
    return _export_profile(current_user, request.values.get("month"))


@app.route("/employees/<int:user_id>/profile/export")
@login_required
def employee_profile_export(user_id):
    target = get_user_by_id(user_id)
    if not target:
        abort(404)
    if not _can_edit(current_user, target):
        abort(403)
    return _export_profile(target, request.values.get("month"))


# ---------- Сводка ----------

@app.route("/summary")
@login_required
def summary():
    if not current_user.can_view_summary:
        flash("Доступ только для администратора, руководителя и наблюдателя", "warning")
        return redirect(url_for("timesheet"))

    year, month = _parse_month_param(request.values.get("month"))
    all_users = get_all_users()
    
    # 3. В сводке только роль "Сотрудник"
    users = [u for u in all_users if u.role == "user"]
    
    # 4. Смены скрытые из сводки не учитываем
    all_shifts = get_all_shifts()
    shifts = [s for s in all_shifts if not s.hide_in_summary]
    
    summary_data = get_monthly_summary(year, month)

    # Оставляем только тех, у кого есть смены в этом месяце
    filtered_users = []
    user_hours = {}
    for u in users:
        udata = summary_data.get(u.id, {})
        
        # Считаем общее количество смен, видимых в сводке
        total_shifts_count = sum(udata.get(s.id, 0) for s in shifts)
        if total_shifts_count > 0:
            filtered_users.append(u)
            total_h = 0.0
            for shift in shifts:
                cnt = udata.get(shift.id, 0)
                if cnt:
                    total_h += cnt * shift_duration_hours(shift.time_start, shift.time_end)
            user_hours[u.id] = total_h

    prev_month, next_month = _month_nav(year, month)

    return render_template(
        "summary.html", active="summary",
        year=year, month=month,
        month_label=f"{MONTH_NAMES[month - 1]} {year}",
        users=filtered_users, shifts=shifts, summary=summary_data,
        user_hours=user_hours,
        prev_month=prev_month, next_month=next_month,
    )


# ---------- Логи ----------

@app.route("/logs")
@login_required
def logs():
    if not current_user.is_admin:
        flash("Доступ только для администратора", "warning")
        return redirect(url_for("timesheet"))
    log_entries = get_shift_logs_enriched(limit=500)
    return render_template("logs.html", active="logs", logs=log_entries)


@app.route("/logs/export")
@login_required
def logs_export():
    if not current_user.is_admin:
        abort(403)
    log_entries = get_shift_logs_enriched(limit=None)
    wb = Workbook()
    ws = wb.active
    ws.title = "Логи смен"
    headers = ["Кто", "Кому", "Действие", "Дата смены", "Смена", "Когда"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True); cell.alignment = _CENTER
    for log in log_entries:
        ws.append([log["actor_login"], log["target_login"], log["action_label"],
                   log["work_date"], f"{log['time_start']}–{log['time_end']}",
                   log["created_at_display"]])
    _apply_borders(ws, 1, 1, ws.max_row, 6)
    widths = [18, 18, 20, 14, 18, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w
    buf = BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=f"shift_logs_{date.today().isoformat()}.xlsx")


# ---------- Сотрудники ----------

@app.route("/employees")
@login_required
def employees():
    if not current_user.can_view_employees:
        flash("Доступ только для администратора и руководителя", "warning")
        return redirect(url_for("timesheet"))
    
    users = _visible_users_for(current_user)
    show_hidden = request.args.get("show_hidden") == "1" and current_user.can_view_employees
    
    filtered_users = []
    for u in users:
        # 1. Для не-админов только роль "Сотрудник"
        if not current_user.is_admin and u.role != "user":
            continue
            
        if not show_hidden and u.is_hidden:
            continue
        filtered_users.append(u)

    shifts = get_all_shifts()
    return render_template("employees.html", active="employees", users=filtered_users, shifts=shifts, show_hidden=show_hidden)


@app.route("/employees/export")
@login_required
def employees_export():
    if not current_user.can_view_employees:
        abort(403)
    
    users = _visible_users_for(current_user)
    show_hidden = request.args.get("show_hidden") == "1" and current_user.can_view_employees
    
    filtered_users = []
    for u in users:
        if not current_user.is_admin and u.role != "user":
            continue
        if not show_hidden and u.is_hidden:
            continue
        filtered_users.append(u)

    wb = Workbook()
    ws = wb.active
    ws.title = "Сотрудники"
    ws.append(["ФИО", "Должность", "Площадка", "Логин"])
    for cell in ws[1]:
        cell.font = Font(bold=True); cell.alignment = _CENTER
    for u in filtered_users:
        ws.append([u.full_name or "", u.position or "", u.site or "", u.username or ""])
    _apply_borders(ws, 1, 1, ws.max_row, 4)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 22
    buf = BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=f"employees_{date.today().isoformat()}.xlsx")


@app.route("/employees/new", methods=["GET", "POST"])
@login_required
def employee_new():
    if not _can_create(current_user):
        flash("Недостаточно прав для добавления сотрудников.", "danger")
        return redirect(url_for("employees"))
    shifts = get_all_shifts()
    allowed = _allowed_roles_for_create(current_user)
    if request.method == "POST":
        data = _read_employee_form()
        errors = _validate_employee_form(data, True, shifts=shifts, allowed_roles=allowed)
        if errors:
            for e in errors:
                flash(e, "danger")
            return render_template("employee_form.html", active="employees",
                                   mode="new", form=data, shifts=shifts, allowed_roles=allowed)
        create_user(
            username=data["username"], password=data["password"],
            full_name=data["full_name"], hire_date=data["hire_date"],
            dismissal_date=data["dismissal_date"],
            shift_restrictions=data["shift_restrictions"],
            site=data["site"], role=data["role"],
            position=data["position"], color_label=data["color_label"],
            is_hidden=data["is_hidden"],
        )
        flash(f"Сотрудник «{data['full_name']}» добавлен.", "success")
        return redirect(url_for("employees"))
    return render_template("employee_form.html", active="employees",
                           mode="new", shifts=shifts, allowed_roles=allowed,
                           form={"username": "", "full_name": "", "password": "",
                                 "position": "", "color_label": "", "is_hidden": 0,
                                 "hire_date": "", "dismissal_date": "",
                                 "shift_restrictions": [], "site": "",
                                 "role": allowed[0] if allowed else "user"})


@app.route("/employees/<int:user_id>/edit", methods=["GET", "POST"])
@login_required
def employee_edit(user_id):
    if not current_user.can_view_employees:
        flash("Доступ только для администратора и руководителя", "warning")
        return redirect(url_for("timesheet"))
    user = get_user_by_id(user_id)
    if not user:
        flash("Сотрудник не найден.", "danger")
        return redirect(url_for("employees"))
    if not _can_edit(current_user, user):
        flash("Недостаточно прав для редактирования этого пользователя.", "danger")
        return redirect(url_for("employees"))

    shifts = get_all_shifts()
    allowed = _allowed_roles_for_edit(current_user, user)
    if request.method == "POST":
        data = _read_employee_form()
        if len(allowed) == 1:
            data["role"] = allowed[0]
        errors = _validate_employee_form(data, False, current_id=user_id,
                                         shifts=shifts, allowed_roles=allowed)
        if errors:
            for e in errors:
                flash(e, "danger")
            return render_template("employee_form.html", active="employees",
                                   mode="edit", form=data, user=user,
                                   shifts=shifts, allowed_roles=allowed)
        update_user(
            user_id=user_id, username=data["username"],
            full_name=data["full_name"], hire_date=data["hire_date"],
            dismissal_date=data["dismissal_date"],
            shift_restrictions=data["shift_restrictions"],
            site=data["site"], role=data["role"],
            password=data["password"] or None,
            position=data["position"], color_label=data["color_label"],
            is_hidden=data["is_hidden"],
        )
        flash(f"Сотрудник «{data['full_name']}» обновлён.", "success")
        return redirect(url_for("employees"))
    return render_template("employee_form.html", active="employees",
                           mode="edit", user=user, shifts=shifts, allowed_roles=allowed,
                           form={"username": user.username,
                                 "full_name": user.full_name, "password": "",
                                 "position": user.position or "",
                                 "color_label": user.color_label or "",
                                 "is_hidden": user.is_hidden,
                                 "hire_date": user.hire_date or "",
                                 "dismissal_date": user.dismissal_date or "",
                                 "shift_restrictions": user.shift_restrictions,
                                 "site": user.site or "", "role": user.role})


# ---------- Смены ----------

@app.route("/shifts")
@login_required
def shifts():
    if not current_user.can_view_employees:
        flash("Доступ только для администратора и руководителя", "warning")
        return redirect(url_for("timesheet"))
    items = get_all_shifts()
    return render_template("shifts.html", active="shifts", shifts=items)


@app.route("/shifts/new", methods=["GET", "POST"])
@login_required
def shift_new():
    if not current_user.can_view_employees:
        flash("Доступ только для администратора и руководителя", "warning")
        return redirect(url_for("timesheet"))
    if request.method == "POST":
        data = _read_shift_form()
        errors = _validate_shift_form(data)
        if errors:
            for e in errors:
                flash(e, "danger")
            return render_template("shift_form.html", active="shifts", mode="new", form=data)
        create_shift(
            name=data["name"], 
            time_start=data["time_start"], 
            time_end=data["time_end"],
            hide_in_summary=data["hide_in_summary"]
        )
        flash(f"Смена «{data['name']}» добавлена.", "success")
        return redirect(url_for("shifts"))
    return render_template("shift_form.html", active="shifts", mode="new",
                           form={"name": "", "time_start": "", "time_end": "", "hide_in_summary": 0})


@app.route("/shifts/<int:shift_id>/edit", methods=["GET", "POST"])
@login_required
def shift_edit(shift_id):
    if not current_user.can_view_employees:
        flash("Доступ только для администратора и руководителя", "warning")
        return redirect(url_for("timesheet"))
    shift = get_shift_by_id(shift_id)
    if not shift:
        flash("Смена не найдена.", "danger")
        return redirect(url_for("shifts"))
    if request.method == "POST":
        data = _read_shift_form()
        errors = _validate_shift_form(data)
        if errors:
            for e in errors:
                flash(e, "danger")
            return render_template("shift_form.html", active="shifts",
                                   mode="edit", form=data, shift=shift)
        update_shift(
            shift_id=shift_id, 
            name=data["name"],
            time_start=data["time_start"], 
            time_end=data["time_end"],
            hide_in_summary=data["hide_in_summary"]
        )
        flash(f"Смена «{data['name']}» обновлена.", "success")
        return redirect(url_for("shifts"))
    return render_template("shift_form.html", active="shifts",
                           mode="edit", shift=shift,
                           form={"name": shift.name,
                                 "time_start": shift.time_start,
                                 "time_end": shift.time_end,
                                 "hide_in_summary": shift.hide_in_summary})


@app.route("/shifts/<int:shift_id>/delete", methods=["POST"])
@login_required
def shift_delete(shift_id):
    if not current_user.can_view_employees:
        flash("Доступ только для администратора и руководителя", "warning")
        return redirect(url_for("timesheet"))
    shift = get_shift_by_id(shift_id)
    if not shift:
        flash("Смена не найдена.", "danger")
        return redirect(url_for("shifts"))
    delete_shift(shift_id)
    flash(f"Смена «{shift.name}» удалена.", "success")
    return redirect(url_for("shifts"))


# ---------- Личный кабинет ----------

@app.route("/profile", methods=["GET", "POST"])
@login_required
def profile():
    if request.method == "POST":
        current_password = request.form.get("current_password", "")
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        errors = []
        if not current_user.check_password(current_password):
            errors.append("Текущий пароль указан неверно.")
        if len(new_password) < 4:
            errors.append("Новый пароль должен быть не короче 4 символов.")
        if new_password != confirm_password:
            errors.append("Пароли не совпадают.")
        if errors:
            for e in errors:
                flash(e, "danger")
        else:
            update_password(current_user.id, new_password)
            flash("Пароль изменён.", "success")
            month_raw = request.values.get("month") or ""
            if month_raw:
                return redirect(url_for("profile", month=month_raw))
            return redirect(url_for("profile"))

    year, month = _parse_month_param(request.values.get("month"))
    days = _build_days(year, month)
    shifts = get_all_shifts()
    shifts_by_id = {s.id: s for s in shifts}
    entries = get_entries_for_month(year, month)
    my_entries: dict = {}
    for (uid, dt), sids in entries.items():
        if uid == current_user.id:
            my_entries[dt] = sids
    summary = get_monthly_summary(year, month)
    my_summary = summary.get(current_user.id, {})
    my_pending = get_user_pending_requests(current_user.id)
    prev_month, next_month = _month_nav(year, month)

    return render_template(
        "profile.html", active="profile",
        target_user=current_user, is_self=True,
        year=year, month=month,
        month_label=f"{MONTH_NAMES[month - 1]} {year}",
        days=days, shifts=shifts, shifts_by_id=shifts_by_id,
        my_entries=my_entries, my_summary=my_summary,
        my_pending=my_pending,
        prev_month=prev_month, next_month=next_month,
    )


# ---------- Хелперы форм ----------

def _read_employee_form() -> dict:
    color = request.form.get("color_label", "").strip()
    if color not in COLOR_LABELS:
        color = None
    is_hidden = 1 if (current_user.can_view_employees and request.form.get("is_hidden")) else 0
    return {
        "username": request.form.get("username", "").strip(),
        "password": request.form.get("password", ""),
        "full_name": request.form.get("full_name", "").strip(),
        "position": request.form.get("position", "").strip() or None,
        "color_label": color,
        "is_hidden": is_hidden,
        "hire_date": request.form.get("hire_date") or None,
        "dismissal_date": request.form.get("dismissal_date") or None,
        "role": request.form.get("role", "user"),
        "site": request.form.get("site") or None,
        "shift_restrictions": request.form.getlist("shift_restrictions"),
    }


def _validate_employee_form(data: dict, is_new: bool,
                            current_id: int | None = None,
                            shifts: list | None = None,
                            allowed_roles: list | None = None) -> list[str]:
    errors = []
    if not data["full_name"]:
        errors.append("Укажите ФИО.")
    if not data["username"]:
        errors.append("Укажите логин.")
    else:
        existing = get_user_by_username(data["username"])
        if existing and (is_new or existing.id != current_id):
            errors.append("Такой логин уже занят.")
    if is_new and not data["password"]:
        errors.append("Укажите пароль.")
    if allowed_roles is None:
        allowed_roles = []
    if data["role"] not in allowed_roles:
        errors.append("Недопустимая роль.")
    if data["site"] is not None and data["site"] not in SITES:
        errors.append("Некорректная площадка.")
    if shifts is None:
        shifts = get_all_shifts()
    valid = {str(s.id) for s in shifts}
    if not set(data["shift_restrictions"]).issubset(valid):
        errors.append("Некорректные ограничения по сменам.")
    return errors


def _read_shift_form() -> dict:
    return {
        "name": request.form.get("name", "").strip(),
        "time_start": request.form.get("time_start", "").strip(),
        "time_end": request.form.get("time_end", "").strip(),
        "hide_in_summary": 1 if request.form.get("hide_in_summary") else 0,
    }


def _validate_shift_form(data: dict) -> list[str]:
    errors = []
    if not data["name"]:
        errors.append("Укажите название смены.")
    if not data["time_start"]:
        errors.append("Укажите время начала.")
    if not data["time_end"]:
        errors.append("Укажите время окончания.")
    return errors


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=14885)
