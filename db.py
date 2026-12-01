import sqlite3
import json
import click
import os
from flask import g

DATABASE = os.environ.get("DATABASE_PATH", "medtimesheet.db")


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        g.db = sqlite3.connect(DATABASE, timeout=10)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
        g.db.execute("PRAGMA journal_mode = WAL")
        g.db.execute("PRAGMA busy_timeout = 10000")
    return g.db


def close_db(e=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = get_db()
    db.executescript(
        """
        CREATE TABLE IF NOT EXISTS users (
            id                 INTEGER PRIMARY KEY AUTOINCREMENT,
            username           TEXT    NOT NULL UNIQUE,
            password_hash      TEXT    NOT NULL,
            full_name          TEXT    NOT NULL DEFAULT '',
            position           TEXT,
            hire_date          TEXT,
            dismissal_date     TEXT,
            shift_restrictions TEXT    NOT NULL DEFAULT '[]',
            site               TEXT,
            color_label        TEXT,
            is_hidden          INTEGER NOT NULL DEFAULT 0,
            role               TEXT    NOT NULL DEFAULT 'user'
        );

        CREATE TABLE IF NOT EXISTS shifts (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            name            TEXT    NOT NULL,
            time_start      TEXT    NOT NULL,
            time_end        TEXT    NOT NULL,
            hide_in_summary INTEGER NOT NULL DEFAULT 0
        );

        CREATE TABLE IF NOT EXISTS timesheet_entries (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id    INTEGER NOT NULL,
            work_date  TEXT    NOT NULL,
            shift_id   INTEGER NOT NULL,
            FOREIGN KEY (user_id)  REFERENCES users(id)  ON DELETE CASCADE,
            FOREIGN KEY (shift_id) REFERENCES shifts(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS shift_requirements (
            work_date      TEXT    NOT NULL,
            shift_id       INTEGER NOT NULL,
            required_count INTEGER NOT NULL DEFAULT 0,
            PRIMARY KEY (work_date, shift_id),
            FOREIGN KEY (shift_id) REFERENCES shifts(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS shift_logs (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            actor_id   INTEGER,
            target_id  INTEGER,
            action     TEXT    NOT NULL,
            work_date  TEXT    NOT NULL,
            shift_id   INTEGER,
            shift_name TEXT    NOT NULL,
            time_start TEXT    NOT NULL,
            time_end   TEXT    NOT NULL,
            created_at TEXT    NOT NULL
        );

        CREATE TABLE IF NOT EXISTS shift_requests (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id      INTEGER NOT NULL,
            work_date    TEXT    NOT NULL,
            shift_id     INTEGER NOT NULL,
            request_type TEXT    NOT NULL,
            action       TEXT    NOT NULL,
            status       TEXT    NOT NULL DEFAULT 'pending',
            created_at   TEXT    NOT NULL,
            decided_at   TEXT,
            decided_by   INTEGER,
            FOREIGN KEY (user_id)  REFERENCES users(id)  ON DELETE CASCADE,
            FOREIGN KEY (shift_id) REFERENCES shifts(id) ON DELETE CASCADE
        );
        """
    )
    db.commit()
    _ensure_schema_upgrades(db)


def _ensure_schema_upgrades(db):
    # Users upgrade
    cols = [r["name"] for r in db.execute("PRAGMA table_info(users)").fetchall()]
    if "site" not in cols:
        db.execute("ALTER TABLE users ADD COLUMN site TEXT")
    if "position" not in cols:
        db.execute("ALTER TABLE users ADD COLUMN position TEXT")
    if "color_label" not in cols:
        db.execute("ALTER TABLE users ADD COLUMN color_label TEXT")
    if "is_hidden" not in cols:
        db.execute("ALTER TABLE users ADD COLUMN is_hidden INTEGER NOT NULL DEFAULT 0")
    db.commit()

    # Shifts upgrade
    sh_cols = [r["name"] for r in db.execute("PRAGMA table_info(shifts)").fetchall()]
    if "hide_in_summary" not in sh_cols:
        db.execute("ALTER TABLE shifts ADD COLUMN hide_in_summary INTEGER NOT NULL DEFAULT 0")
    db.commit()

    row = db.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name='timesheet_entries'"
    ).fetchone()
    if row and row["sql"] and "UNIQUE" in row["sql"].upper():
        db.executescript(
            """
            ALTER TABLE timesheet_entries RENAME TO timesheet_entries_old;
            CREATE TABLE timesheet_entries (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id    INTEGER NOT NULL,
                work_date  TEXT    NOT NULL,
                shift_id   INTEGER NOT NULL,
                FOREIGN KEY (user_id)  REFERENCES users(id)  ON DELETE CASCADE,
                FOREIGN KEY (shift_id) REFERENCES shifts(id) ON DELETE CASCADE
            );
            INSERT INTO timesheet_entries (user_id, work_date, shift_id)
                SELECT user_id, work_date, shift_id FROM timesheet_entries_old;
            DROP TABLE timesheet_entries_old;
            """
        )
        db.commit()


def ensure_default_admin():
    from models import create_user
    db = get_db()
    row = db.execute("SELECT COUNT(*) AS c FROM users").fetchone()
    if row["c"] == 0:
        create_user(
            username="admin", password="admin", full_name="Администратор",
            hire_date=None, dismissal_date=None, shift_restrictions=[],
            site=None, role="admin", position=None, color_label=None, is_hidden=0,
        )
        click.echo("Создан пользователь по умолчанию: admin / admin")


def bootstrap():
    init_db()
    ensure_default_admin()


def init_app(app):
    app.teardown_appcontext(close_db)
    app.cli.add_command(_init_db_command)
    app.cli.add_command(_create_user_command)


@click.command("init-db")
def _init_db_command():
    bootstrap()
    click.echo("БД инициализирована.")


@click.command("create-user")
@click.option("--username", prompt="Логин")
@click.option("--password", prompt="Пароль", hide_input=True, confirmation_prompt=True)
@click.option("--full-name", prompt="ФИО")
@click.option("--position", prompt="Должность", default="")
@click.option("--site", type=click.Choice(["", "Балаклавский", "Айвазовского"]), default="")
@click.option("--hire-date", default=None)
@click.option("--dismissal-date", default=None)
@click.option("--restrictions", default="")
@click.option("--role", type=click.Choice(["admin", "manager", "user", "observer"]), default="user")
def _create_user_command(username, password, full_name, position, site, hire_date,
                         dismissal_date, restrictions, role):
    from models import create_user, get_user_by_username
    if get_user_by_username(username):
        click.echo("Пользователь с таким логином уже существует.")
        return
    shift_restrictions = [r.strip() for r in restrictions.split(",") if r.strip()]
    create_user(
        username=username, password=password, full_name=full_name,
        hire_date=hire_date, dismissal_date=dismissal_date,
        shift_restrictions=shift_restrictions, site=site or None,
        role=role, position=position or None, color_label=None, is_hidden=0,
    )
    click.echo(f"Пользователь '{username}' создан.")
