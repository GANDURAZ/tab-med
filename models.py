import json
from datetime import date, datetime
from werkzeug.security import generate_password_hash, check_password_hash
from flask_login import UserMixin

from db import get_db


LOG_ACTION_LABELS = {
    "took":      "Взял",
    "assigned":  "Назначил",
    "refused":   "Отказался",
    "cancelled": "Аннулировал",
    "request_shift_add":     "Запрос на смену — добавить",
    "request_shift_remove":  "Запрос на смену — убрать",
    "request_change_add":    "Запрос на изменение — добавить",
    "request_change_remove": "Запрос на изменение — убрать",
    "approved_shift":  "Подтвердил запрос на смену",
    "approved_change": "Подтвердил запрос на изменение",
    "rejected_shift":  "Отклонил запрос на смену",
    "rejected_change": "Отклонил запрос на изменение",
}

COLOR_LABELS = ["8EE5EE", "ADFF2F", "FF83FA", "FFFF00", "BEBEBE"]


def shift_duration_hours(time_start: str, time_end: str) -> float:
    try:
        h1, m1 = map(int, time_start.split(":"))
        h2, m2 = map(int, time_end.split(":"))
    except (ValueError, AttributeError):
        return 0.0
    start = h1 * 60 + m1
    end = h2 * 60 + m2
    if end <= start:
        end += 24 * 60
    return (end - start) / 60.0


class User(UserMixin):
    def __init__(self, id, username, password_hash, full_name,
                 hire_date=None, dismissal_date=None,
                 shift_restrictions=None, site=None, role="user",
                 position=None, color_label=None, is_hidden=0):
        self.id = id
        self.username = username
        self.password_hash = password_hash
        self.full_name = full_name
        self.position = position
        self.hire_date = hire_date
        self.dismissal_date = dismissal_date
        self.shift_restrictions = shift_restrictions or []
        self.site = site
        self.color_label = color_label
        self.is_hidden = is_hidden
        self.role = role

    def check_password(self, password: str) -> bool:
        return check_password_hash(self.password_hash, password)

    @property
    def is_active(self) -> bool:
        if not self.dismissal_date:
            return True
        return self.dismissal_date >= date.today().isoformat()

    @property
    def is_active_employee(self) -> bool:
        return self.is_active

    @property
    def is_admin(self) -> bool:
        return self.role == "admin"

    @property
    def is_manager(self) -> bool:
        return self.role == "manager"

    @property
    def is_observer(self) -> bool:
        return self.role == "observer"

    @property
    def can_view_employees(self) -> bool:
        return self.role in ("admin", "manager")

    @property
    def can_view_summary(self) -> bool:
        return self.role in ("admin", "manager", "observer")

    @property
    def is_first_admin(self) -> bool:
        first_id = get_first_admin_id()
        return first_id is not None and first_id == self.id

    @classmethod
    def from_row(cls, row):
        if row is None:
            return None
        try:
            restrictions = json.loads(row["shift_restrictions"] or "[]")
        except (ValueError, TypeError):
            restrictions = []
        return cls(
            id=row["id"], username=row["username"],
            password_hash=row["password_hash"], full_name=row["full_name"],
            hire_date=row["hire_date"], dismissal_date=row["dismissal_date"],
            shift_restrictions=restrictions,
            site=row["site"] if "site" in row.keys() else None,
            role=row["role"],
            position=row["position"] if "position" in row.keys() else None,
            color_label=row["color_label"] if "color_label" in row.keys() else None,
            is_hidden=row["is_hidden"] if "is_hidden" in row.keys() else 0,
        )


def get_first_admin_id():
    db = get_db()
    row = db.execute("SELECT MIN(id) AS id FROM users WHERE role = 'admin'").fetchone()
    if row is None or row["id"] is None:
        return None
    return row["id"]


def get_user_by_id(user_id: int):
    db = get_db()
    row = db.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
    return User.from_row(row)


def get_user_by_username(username: str):
    db = get_db()
    row = db.execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
    return User.from_row(row)


def get_all_users():
    db = get_db()
    rows = db.execute("SELECT * FROM users ORDER BY full_name COLLATE NOCASE, username").fetchall()
    return [User.from_row(r) for r in rows]


def create_user(username: str, password: str, full_name: str = "",
                hire_date=None, dismissal_date=None,
                shift_restrictions=None, site=None, role: str = "user",
                position: str | None = None, color_label: str | None = None,
                is_hidden: int = 0) -> int:
    db = get_db()
    cur = db.execute(
        """
        INSERT INTO users
            (username, password_hash, full_name, position,
             hire_date, dismissal_date, shift_restrictions, site, color_label, is_hidden, role)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (username, generate_password_hash(password), full_name,
         position or None, hire_date, dismissal_date,
         json.dumps(shift_restrictions or [], ensure_ascii=False),
         site, color_label or None, is_hidden, role),
    )
    db.commit()
    return cur.lastrowid


def update_user(user_id: int, username: str, full_name: str,
                hire_date=None, dismissal_date=None,
                shift_restrictions=None, site=None,
                role: str = "user", password: str | None = None,
                position: str | None = None,
                color_label: str | None = None,
                is_hidden: int = 0) -> None:
    db = get_db()
    site_value = site or None
    position_value = position or None
    color_value = color_label or None
    if password:
        db.execute(
            """
            UPDATE users
               SET username = ?, full_name = ?, position = ?, color_label = ?, is_hidden = ?,
                   hire_date = ?, dismissal_date = ?,
                   shift_restrictions = ?, site = ?, role = ?, password_hash = ?
             WHERE id = ?
            """,
            (username, full_name, position_value, color_value, is_hidden,
             hire_date, dismissal_date,
             json.dumps(shift_restrictions or [], ensure_ascii=False),
             site_value, role, generate_password_hash(password), user_id),
        )
    else:
        db.execute(
            """
            UPDATE users
               SET username = ?, full_name = ?, position = ?, color_label = ?, is_hidden = ?,
                   hire_date = ?, dismissal_date = ?,
                   shift_restrictions = ?, site = ?, role = ?
             WHERE id = ?
            """,
            (username, full_name, position_value, color_value, is_hidden,
             hire_date, dismissal_date,
             json.dumps(shift_restrictions or [], ensure_ascii=False),
             site_value, role, user_id),
        )
    db.commit()


def update_password(user_id: int, password: str) -> None:
    db = get_db()
    db.execute("UPDATE users SET password_hash = ? WHERE id = ?",
               (generate_password_hash(password), user_id))
    db.commit()


class Shift:
    def __init__(self, id, name, time_start, time_end, hide_in_summary=0):
        self.id = id
        self.name = name
        self.time_start = time_start
        self.time_end = time_end
        self.hide_in_summary = hide_in_summary

    @property
    def time_range(self) -> str:
        return f"{self.time_start} – {self.time_end}"

    @property
    def duration_hours(self) -> float:
        return shift_duration_hours(self.time_start, self.time_end)

    @classmethod
    def from_row(cls, row):
        if row is None:
            return None
        return cls(
            id=row["id"], name=row["name"],
            time_start=row["time_start"], time_end=row["time_end"],
            hide_in_summary=row["hide_in_summary"] if "hide_in_summary" in row.keys() else 0
        )


def get_all_shifts():
    db = get_db()
    rows = db.execute("SELECT * FROM shifts ORDER BY time_start, name COLLATE NOCASE").fetchall()
    return [Shift.from_row(r) for r in rows]


def get_shift_by_id(shift_id: int):
    db = get_db()
    row = db.execute("SELECT * FROM shifts WHERE id = ?", (shift_id,)).fetchone()
    return Shift.from_row(row)


def create_shift(name: str, time_start: str, time_end: str, hide_in_summary: int = 0) -> int:
    db = get_db()
    cur = db.execute(
        "INSERT INTO shifts (name, time_start, time_end, hide_in_summary) VALUES (?, ?, ?, ?)",
        (name, time_start, time_end, hide_in_summary)
    )
    db.commit()
    return cur.lastrowid


def update_shift(shift_id: int, name: str, time_start: str, time_end: str, hide_in_summary: int = 0) -> None:
    db = get_db()
    db.execute(
        "UPDATE shifts SET name = ?, time_start = ?, time_end = ?, hide_in_summary = ? WHERE id = ?",
        (name, time_start, time_end, hide_in_summary, shift_id)
    )
    db.commit()


def delete_shift(shift_id: int) -> None:
    db = get_db()
    db.execute("DELETE FROM shifts WHERE id = ?", (shift_id,))
    db.commit()


def restricted_shift_ids(user) -> set[int]:
    result = set()
    for x in (user.shift_restrictions or []):
        try:
            result.add(int(x))
        except (ValueError, TypeError):
            pass
    return result


def get_entries_for_month(year: int, month: int) -> dict:
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-"
    rows = db.execute(
        "SELECT user_id, work_date, shift_id FROM timesheet_entries WHERE work_date LIKE ?",
        (prefix + "%",),
    ).fetchall()
    result: dict = {}
    for r in rows:
        result.setdefault((r["user_id"], r["work_date"]), set()).add(r["shift_id"])
    return result


def get_taken_count_for_month(year: int, month: int) -> dict:
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-"
    rows = db.execute(
        "SELECT work_date, shift_id, COUNT(*) AS c FROM timesheet_entries "
        "WHERE work_date LIKE ? GROUP BY work_date, shift_id",
        (prefix + "%",),
    ).fetchall()
    return {(r["work_date"], r["shift_id"]): r["c"] for r in rows}


def apply_shift_changes(actor, target, year: int, month: int,
                        entries_by_date: dict, allow_past: bool = False) -> None:
    today_iso = date.today().isoformat()
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-"
    restricted_ids = restricted_shift_ids(target)

    old_rows = db.execute(
        "SELECT work_date, shift_id FROM timesheet_entries "
        " WHERE user_id = ? AND work_date LIKE ?",
        (target.id, prefix + "%"),
    ).fetchall()
    old_entries: dict = {}
    for r in old_rows:
        old_entries.setdefault(r["work_date"], set()).add(r["shift_id"])

    old_entries_for_diff: dict = {}
    for wd, sids in old_entries.items():
        filtered = sids - restricted_ids
        if filtered:
            old_entries_for_diff[wd] = filtered

    log_records: list[tuple[str, str, int]] = []
    all_dates = set(old_entries_for_diff.keys()) | set(entries_by_date.keys())
    for wd in all_dates:
        if not allow_past and wd < today_iso:
            continue
        old_set = old_entries_for_diff.get(wd, set())
        new_set = entries_by_date.get(wd, set())
        for sid in (new_set - old_set):
            action = "took" if actor.id == target.id else "assigned"
            log_records.append((action, wd, sid))
        for sid in (old_set - new_set):
            action = "refused" if actor.id == target.id else "cancelled"
            log_records.append((action, wd, sid))

    if restricted_ids:
        placeholders = ','.join('?' * len(restricted_ids))
        if allow_past:
            db.execute(
                f"DELETE FROM timesheet_entries "
                f" WHERE user_id = ? AND work_date LIKE ? "
                f"   AND shift_id NOT IN ({placeholders})",
                [target.id, prefix + "%"] + list(restricted_ids),
            )
        else:
            db.execute(
                f"DELETE FROM timesheet_entries "
                f" WHERE user_id = ? AND work_date LIKE ? AND work_date >= ? "
                f"   AND shift_id NOT IN ({placeholders})",
                [target.id, prefix + "%", today_iso] + list(restricted_ids),
            )
    else:
        if allow_past:
            db.execute(
                "DELETE FROM timesheet_entries WHERE user_id = ? AND work_date LIKE ?",
                (target.id, prefix + "%"),
            )
        else:
            db.execute(
                "DELETE FROM timesheet_entries "
                " WHERE user_id = ? AND work_date LIKE ? AND work_date >= ?",
                (target.id, prefix + "%", today_iso),
            )

    for wd, sids in entries_by_date.items():
        if not allow_past and wd < today_iso:
            continue
        for sid in sids:
            db.execute(
                "INSERT INTO timesheet_entries (user_id, work_date, shift_id) "
                "VALUES (?, ?, ?)",
                (target.id, wd, sid),
            )

    if log_records:
        now_iso = datetime.now().isoformat(timespec="seconds")
        for action, wd, sid in log_records:
            shift = get_shift_by_id(sid)
            if not shift:
                continue
            db.execute(
                "INSERT INTO shift_logs "
                " (actor_id, target_id, action, work_date, shift_id, "
                "  shift_name, time_start, time_end, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (actor.id, target.id, action, wd, sid,
                 shift.name, shift.time_start, shift.time_end, now_iso),
            )

    db.commit()


def get_requirements_for_month(year: int, month: int) -> dict:
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-"
    rows = db.execute(
        "SELECT work_date, shift_id, required_count FROM shift_requirements "
        "WHERE work_date LIKE ?",
        (prefix + "%",),
    ).fetchall()
    return {(r["work_date"], r["shift_id"]): r["required_count"] for r in rows}


def replace_requirements_for_month(year: int, month: int, requirements: dict) -> None:
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-"
    db.execute("DELETE FROM shift_requirements WHERE work_date LIKE ?", (prefix + "%",))
    for (wd, sid), count in requirements.items():
        if count <= 0:
            continue
        db.execute(
            "INSERT INTO shift_requirements (work_date, shift_id, required_count) "
            "VALUES (?, ?, ?)",
            (wd, sid, count),
        )
    db.commit()


def get_monthly_summary(year: int, month: int) -> dict:
    db = get_db()
    prefix = f"{year:04d}-{month:02d}-"
    rows = db.execute(
        "SELECT user_id, shift_id, COUNT(*) AS c FROM timesheet_entries "
        "WHERE work_date LIKE ? GROUP BY user_id, shift_id",
        (prefix + "%",),
    ).fetchall()
    result: dict = {}
    for r in rows:
        result.setdefault(r["user_id"], {})[r["shift_id"]] = r["c"]
    return result


def get_shift_logs_enriched(limit: int | None = None) -> list[dict]:
    db = get_db()
    sql = """
        SELECT l.*,
               COALESCE(a.username, '(удалён)') AS actor_login,
               COALESCE(t.username, '(удалён)') AS target_login
          FROM shift_logs l
          LEFT JOIN users a ON a.id = l.actor_id
          LEFT JOIN users t ON t.id = l.target_id
         ORDER BY l.created_at DESC, l.id DESC
    """
    params: list = []
    if limit is not None:
        sql += " LIMIT ?"
        params.append(limit)
    rows = db.execute(sql, params).fetchall()
    result = []
    for r in rows:
        d = {k: r[k] for k in r.keys()}
        d["action_label"] = LOG_ACTION_LABELS.get(d["action"], d["action"])
        d["created_at_display"] = (d["created_at"] or "").replace("T", " ")
        result.append(d)
    return result


# =================  Shift requests  =================

class ShiftRequest:
    def __init__(self, id, user_id, work_date, shift_id, request_type, action,
                 status, created_at, decided_at=None, decided_by=None):
        self.id = id
        self.user_id = user_id
        self.work_date = work_date
        self.shift_id = shift_id
        self.request_type = request_type
        self.action = action
        self.status = status
        self.created_at = created_at
        self.decided_at = decided_at
        self.decided_by = decided_by

    @classmethod
    def from_row(cls, row):
        if row is None:
            return None
        return cls(
            id=row["id"], user_id=row["user_id"],
            work_date=row["work_date"], shift_id=row["shift_id"],
            request_type=row["request_type"], action=row["action"],
            status=row["status"], created_at=row["created_at"],
            decided_at=row["decided_at"], decided_by=row["decided_by"],
        )


def expire_old_shift_requests() -> int:
    db = get_db()
    today_iso = date.today().isoformat()
    cur = db.execute(
        "UPDATE shift_requests SET status = 'expired' "
        " WHERE status = 'pending' AND request_type = 'shift' AND work_date < ?",
        (today_iso,),
    )
    db.commit()
    return cur.rowcount


def create_shift_request(user_id: int, work_date: str, shift_id: int,
                         request_type: str, action: str) -> int:
    db = get_db()
    now_iso = datetime.now().isoformat(timespec="seconds")
    cur = db.execute(
        "INSERT INTO shift_requests "
        " (user_id, work_date, shift_id, request_type, action, status, created_at) "
        "VALUES (?, ?, ?, ?, ?, 'pending', ?)",
        (user_id, work_date, shift_id, request_type, action, now_iso),
    )
    db.commit()
    return cur.lastrowid


def delete_shift_request(request_id: int) -> None:
    db = get_db()
    db.execute("DELETE FROM shift_requests WHERE id = ? AND status = 'pending'",
               (request_id,))
    db.commit()


def get_shift_request_by_id(request_id: int):
    db = get_db()
    row = db.execute("SELECT * FROM shift_requests WHERE id = ?", (request_id,)).fetchone()
    return ShiftRequest.from_row(row)


def get_pending_requests_count() -> int:
    db = get_db()
    row = db.execute("SELECT COUNT(*) AS c FROM shift_requests WHERE status = 'pending'").fetchone()
    return row["c"] if row else 0


def get_pending_requests_enriched() -> list[dict]:
    db = get_db()
    rows = db.execute(
        """
        SELECT r.*,
               u.username AS user_login,
               u.full_name AS user_full_name,
               s.name AS shift_name,
               s.time_start, s.time_end
          FROM shift_requests r
          JOIN users u ON u.id = r.user_id
          JOIN shifts s ON s.id = r.shift_id
         WHERE r.status = 'pending'
         ORDER BY r.created_at DESC
        """
    ).fetchall()
    return [dict(r) for r in rows]


def get_user_pending_requests(user_id: int) -> list[dict]:
    db = get_db()
    rows = db.execute(
        """
        SELECT r.*,
               s.name AS shift_name,
               s.time_start, s.time_end
          FROM shift_requests r
          JOIN shifts s ON s.id = r.shift_id
         WHERE r.user_id = ? AND r.status = 'pending'
         ORDER BY r.work_date, r.created_at
        """,
        (user_id,),
    ).fetchall()
    return [dict(r) for r in rows]


def approve_shift_request(request_id: int, actor) -> None:
    req = get_shift_request_by_id(request_id)
    if not req or req.status != "pending":
        return
    db = get_db()
    today_iso = date.today().isoformat()
    now_iso = datetime.now().isoformat(timespec="seconds")

    if req.request_type == "shift" and req.work_date < today_iso:
        db.execute(
            "UPDATE shift_requests SET status = 'expired', decided_at = ?, decided_by = ? WHERE id = ?",
            (now_iso, actor.id, request_id),
        )
        db.commit()
        return

    if req.action == "add":
        exists = db.execute(
            "SELECT 1 FROM timesheet_entries WHERE user_id = ? AND work_date = ? AND shift_id = ?",
            (req.user_id, req.work_date, req.shift_id),
        ).fetchone()
        if not exists:
            db.execute(
                "INSERT INTO timesheet_entries (user_id, work_date, shift_id) VALUES (?, ?, ?)",
                (req.user_id, req.work_date, req.shift_id),
            )
    else:
        db.execute(
            "DELETE FROM timesheet_entries WHERE user_id = ? AND work_date = ? AND shift_id = ?",
            (req.user_id, req.work_date, req.shift_id),
        )

    db.execute(
        "UPDATE shift_requests SET status = 'approved', decided_at = ?, decided_by = ? WHERE id = ?",
        (now_iso, actor.id, request_id),
    )

    shift = get_shift_by_id(req.shift_id)
    if shift:
        log_action = "approved_shift" if req.request_type == "shift" else "approved_change"
        db.execute(
            "INSERT INTO shift_logs "
            " (actor_id, target_id, action, work_date, shift_id, "
            "  shift_name, time_start, time_end, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (actor.id, req.user_id, log_action, req.work_date, req.shift_id,
             shift.name, shift.time_start, shift.time_end, now_iso),
        )
    db.commit()


def reject_shift_request(request_id: int, actor) -> None:
    req = get_shift_request_by_id(request_id)
    if not req or req.status != "pending":
        return
    db = get_db()
    now_iso = datetime.now().isoformat(timespec="seconds")
    db.execute(
        "UPDATE shift_requests SET status = 'rejected', decided_at = ?, decided_by = ? WHERE id = ?",
        (now_iso, actor.id, request_id),
    )
    shift = get_shift_by_id(req.shift_id)
    if shift:
        log_action = "rejected_shift" if req.request_type == "shift" else "rejected_change"
        db.execute(
            "INSERT INTO shift_logs "
            " (actor_id, target_id, action, work_date, shift_id, "
            "  shift_name, time_start, time_end, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (actor.id, req.user_id, log_action, req.work_date, req.shift_id,
             shift.name, shift.time_start, shift.time_end, now_iso),
        )
    db.commit()