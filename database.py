import csv
import hashlib
import hmac
import os
import sqlite3
from contextlib import closing
from datetime import datetime, timedelta

import numpy as np
from openpyxl import load_workbook

from attendance import write_excel_table

SCHEMA_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schema.sql")
DEFAULT_ADMIN_USERNAME = "chamyk"
DEFAULT_ADMIN_PASSWORD = "123"


def format_duration(minutes):
    """Format a non-negative integer minute count as a compact label (e.g. '45m', '1h 30m')."""
    mins = int(minutes or 0)
    if mins <= 0:
        return ""
    hours, rem = divmod(mins, 60)
    if hours and rem:
        return f"{hours}h {rem}m"
    if hours:
        return f"{hours}h"
    return f"{rem}m"


def _hash_password(password, salt=None):
    """Return (hash_hex, salt_hex) using PBKDF2-HMAC-SHA256."""
    if salt is None:
        salt = os.urandom(16)
    elif isinstance(salt, str):
        salt = bytes.fromhex(salt)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 100_000)
    return digest.hex(), salt.hex()


class Database:
    """SQLite + Excel attendance layer.

    Each SQLite call opens its own connection so the camera thread and GUI
    thread can access it safely, while attendance records are synced to Excel.
    """

    EXCEL_HEADER = [
        "Student No", "Name", "Section", "Date",
        "Time In", "Time Out", "Status", "Late", "Out Status", "Overtime",
    ]
    EXCEL_WIDTHS = [16, 28, 16, 14, 12, 12, 12, 12, 14, 14]

    def __init__(self, path="attendance.db", excel_path=os.path.join("attendance", "attendance.xlsx")):
        self.path = path
        self.excel_path = excel_path
        self.last_excel_error = ""
        with closing(self._connect()) as conn:
            with open(SCHEMA_PATH, encoding="utf-8") as f:
                conn.executescript(f.read())
            self._migrate_schema(conn)
        self._ensure_default_admin()

    def _connect(self):
        conn = sqlite3.connect(self.path, timeout=10)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def _migrate_schema(self, conn):
        """Upgrade existing databases in-place without losing prior records."""
        existing = {row["name"] for row in conn.execute("PRAGMA table_info(attendance)").fetchall()}
        additions = [
            ("time_out", "TEXT"),
            ("out_status", "TEXT"),
            ("late_minutes", "INTEGER NOT NULL DEFAULT 0"),
            ("overtime_minutes", "INTEGER NOT NULL DEFAULT 0"),
        ]
        added = False
        for col, col_def in additions:
            if col not in existing:
                conn.execute(f"ALTER TABLE attendance ADD COLUMN {col} {col_def}")
                added = True
        view_cols = {row["name"] for row in conn.execute("PRAGMA table_info(v_attendance)").fetchall()}
        if added or "time_out" not in view_cols:
            conn.executescript(
                """
                DROP VIEW IF EXISTS v_attendance;
                CREATE VIEW v_attendance AS
                SELECT a.attend_date,
                       p.student_no,
                       p.full_name,
                       p.section,
                       a.time_in,
                       a.time_out,
                       a.status,
                       a.out_status,
                       a.late_minutes,
                       a.overtime_minutes,
                       a.distance
                FROM attendance a
                JOIN persons p ON p.id = a.person_id;
                """
            )
        conn.commit()

    # Admin auth

    def _ensure_default_admin(self):
        with closing(self._connect()) as conn, conn:
            count = conn.execute("SELECT COUNT(*) FROM admins").fetchone()[0]
            if count == 0:
                pw_hash, salt = _hash_password(DEFAULT_ADMIN_PASSWORD)
                conn.execute(
                    "INSERT INTO admins (username, password_hash, salt) VALUES (?, ?, ?)",
                    (DEFAULT_ADMIN_USERNAME, pw_hash, salt),
                )

    def verify_admin(self, username, password):
        uname = (username or "").strip()
        if not uname or password is None:
            return False
        with closing(self._connect()) as conn:
            row = conn.execute(
                "SELECT password_hash, salt FROM admins WHERE username = ?", (uname,)
            ).fetchone()
        if row is None:
            return False
        candidate_hash, _ = _hash_password(password, row["salt"])
        return hmac.compare_digest(candidate_hash, row["password_hash"])

    def change_admin_password(self, username, current_password, new_password):
        """Change password for an admin user. Returns (ok, message)."""
        uname = (username or "").strip()
        if not self.verify_admin(uname, current_password):
            return False, "Current password is incorrect."
        if not new_password:
            return False, "New password cannot be empty."
        pw_hash, salt = _hash_password(new_password)
        with closing(self._connect()) as conn, conn:
            conn.execute(
                """UPDATE admins
                   SET password_hash = ?, salt = ?, updated_at = datetime('now', 'localtime')
                   WHERE username = ?""",
                (pw_hash, salt, uname),
            )
        return True, "Admin password updated."

    # Settings

    def get_setting(self, key, default=None):
        with closing(self._connect()) as conn:
            row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        return row["value"] if row else default

    def set_setting(self, key, value):
        with closing(self._connect()) as conn, conn:
            conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                         (key, str(value)))

    def get_schedule_settings(self):
        return {
            "class_start": self.get_setting("class_start", "08:00"),
            "time_out": self.get_setting("time_out", "17:00"),
            "grace_minutes": self.get_setting("grace_minutes", "15"),
            "overtime_grace_minutes": self.get_setting("overtime_grace_minutes", "0"),
            "checkout_cooldown_seconds": self.get_setting("checkout_cooldown_seconds", "30"),
            "tolerance": self.get_setting("tolerance", "0.5"),
        }

    # People

    def add_person(self, student_no, full_name, section=""):
        """Returns the new person id. Raises sqlite3.IntegrityError on a duplicate student number."""
        with closing(self._connect()) as conn, conn:
            cur = conn.execute(
                "INSERT INTO persons (student_no, full_name, section) VALUES (?, ?, ?)",
                (student_no, full_name, section))
            return cur.lastrowid

    def update_person(self, person_id, student_no, full_name, section=""):
        with closing(self._connect()) as conn, conn:
            conn.execute(
                "UPDATE persons SET student_no = ?, full_name = ?, section = ? WHERE id = ?",
                (student_no, full_name, section, person_id))

    def delete_person(self, person_id):
        with closing(self._connect()) as conn, conn:
            conn.execute("DELETE FROM persons WHERE id = ?", (person_id,))

    def get_person(self, person_id):
        with closing(self._connect()) as conn:
            return conn.execute("SELECT * FROM persons WHERE id = ?", (person_id,)).fetchone()

    def get_person_by_student_no(self, student_no):
        with closing(self._connect()) as conn:
            return conn.execute("SELECT * FROM persons WHERE student_no = ?",
                                (student_no,)).fetchone()

    def get_person_by_name(self, full_name):
        with closing(self._connect()) as conn:
            return conn.execute("SELECT * FROM persons WHERE lower(full_name) = lower(?)",
                                (full_name,)).fetchone()

    def next_auto_student_no(self):
        with closing(self._connect()) as conn:
            n = conn.execute("SELECT COUNT(*) FROM persons").fetchone()[0] + 1
        while self.get_person_by_student_no(f"AUTO{n:04d}") is not None:
            n += 1
        return f"AUTO{n:04d}"

    def list_persons(self):
        with closing(self._connect()) as conn:
            return conn.execute(
                """SELECT p.id, p.student_no, p.full_name, p.section, COUNT(f.id) AS photos
                   FROM persons p
                   LEFT JOIN face_samples f ON f.person_id = p.id
                   WHERE p.active = 1
                   GROUP BY p.id
                   ORDER BY p.full_name""").fetchall()

    # Face samples

    def has_sample(self, image_path):
        with closing(self._connect()) as conn:
            row = conn.execute("SELECT 1 FROM face_samples WHERE image_path = ?",
                               (image_path,)).fetchone()
        return row is not None

    def add_face_sample(self, person_id, image_path, encoding):
        blob = np.asarray(encoding, dtype=np.float64).tobytes()
        with closing(self._connect()) as conn, conn:
            conn.execute(
                "INSERT OR IGNORE INTO face_samples (person_id, image_path, encoding) VALUES (?, ?, ?)",
                (person_id, image_path, blob))

    def count_samples(self, person_id):
        with closing(self._connect()) as conn:
            return conn.execute("SELECT COUNT(*) FROM face_samples WHERE person_id = ?",
                                (person_id,)).fetchone()[0]

    def load_encodings(self):
        """Returns (person_ids, names, encodings) for every active person."""
        ids, names, encodings = [], [], []
        with closing(self._connect()) as conn:
            rows = conn.execute(
                """SELECT f.person_id, p.full_name, f.encoding
                   FROM face_samples f
                   JOIN persons p ON p.id = f.person_id
                   WHERE p.active = 1""").fetchall()
        for row in rows:
            ids.append(row["person_id"])
            names.append(row["full_name"])
            encodings.append(np.frombuffer(row["encoding"], dtype=np.float64))
        return ids, names, encodings

    # Attendance

    def _time_in_status(self, now):
        start = datetime.strptime(self.get_setting("class_start", "08:00"), "%H:%M")
        grace = int(self.get_setting("grace_minutes", "15"))
        start_dt = now.replace(hour=start.hour, minute=start.minute, second=0, microsecond=0)
        cutoff = start_dt + timedelta(minutes=grace)
        if now > cutoff:
            late_minutes = max(1, int((now - start_dt).total_seconds() // 60))
            return "Late", late_minutes
        return "Present", 0

    def _time_out_status(self, now):
        end = datetime.strptime(self.get_setting("time_out", "17:00"), "%H:%M")
        ot_grace = int(self.get_setting("overtime_grace_minutes", "0"))
        end_dt = now.replace(hour=end.hour, minute=end.minute, second=0, microsecond=0)
        ot_cutoff = end_dt + timedelta(minutes=ot_grace)
        if now > ot_cutoff:
            ot_minutes = max(1, int((now - end_dt).total_seconds() // 60))
            return "Overtime", ot_minutes
        if now < end_dt:
            return "Early Out", 0
        return "On Time", 0

    def mark_time_in(self, person_id, distance=None, now=None):
        """Record Time In for today. Returns dict with time_in/status/late_minutes,
        or None if already timed in today."""
        now = now or datetime.now()
        status, late_minutes = self._time_in_status(now)
        attend_date = now.strftime("%Y-%m-%d")
        time_in_str = now.strftime("%H:%M:%S")
        try:
            with closing(self._connect()) as conn, conn:
                conn.execute(
                    """INSERT INTO attendance
                       (person_id, attend_date, time_in, status, late_minutes, distance)
                       VALUES (?, ?, ?, ?, ?, ?)""",
                    (person_id, attend_date, time_in_str, status, late_minutes, distance),
                )
        except sqlite3.IntegrityError:
            return None
        self.sync_excel()
        return {"time_in": time_in_str, "status": status, "late_minutes": late_minutes}

    def mark_attendance(self, person_id, distance=None):
        """Backward-compatible wrapper for Time In. Returns 'Present', 'Late', or None."""
        res = self.mark_time_in(person_id, distance=distance)
        return res["status"] if res else None

    def mark_time_out(self, person_id, now=None):
        """Record Time Out for today if timed in and not yet timed out.
        Returns dict with time_out/out_status/overtime_minutes, or None."""
        now = now or datetime.now()
        attend_date = now.strftime("%Y-%m-%d")
        time_out_str = now.strftime("%H:%M:%S")
        out_status, ot_minutes = self._time_out_status(now)
        with closing(self._connect()) as conn, conn:
            cur = conn.execute(
                """UPDATE attendance
                   SET time_out = ?, out_status = ?, overtime_minutes = ?
                   WHERE person_id = ? AND attend_date = ?
                     AND (time_out IS NULL OR time_out = '')""",
                (time_out_str, out_status, ot_minutes, person_id, attend_date),
            )
            if cur.rowcount == 0:
                return None
        self.sync_excel()
        return {"time_out": time_out_str, "out_status": out_status, "overtime_minutes": ot_minutes}

    def get_today_attendance_map(self, date):
        """Return {person_id: row_dict} for people who timed in on date."""
        with closing(self._connect()) as conn:
            rows = conn.execute(
                """SELECT person_id, time_in, time_out, status, out_status,
                          late_minutes, overtime_minutes
                   FROM attendance
                   WHERE attend_date = ?""",
                (date,),
            ).fetchall()
        return {row["person_id"]: dict(row) for row in rows}

    def import_legacy_excel(self):
        """Import prior rows from an existing Excel workbook into SQLite if not yet recorded."""
        if not self.excel_path or not os.path.exists(self.excel_path):
            return 0
        wb = load_workbook(self.excel_path, read_only=True)
        imported = 0
        try:
            ws = wb.active
            header = [str(c).strip() if c is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())]
            if "Name" not in header or "Date" not in header:
                return 0
            name_idx = header.index("Name")
            date_idx = header.index("Date")
            time_idx = header.index("Time In") if "Time In" in header else (header.index("Time") if "Time" in header else None)
            time_out_idx = header.index("Time Out") if "Time Out" in header else None
            status_idx = header.index("Status") if "Status" in header else None
            out_status_idx = header.index("Out Status") if "Out Status" in header else None

            for row in ws.iter_rows(min_row=2, values_only=True):
                if len(row) <= max(name_idx, date_idx):
                    continue
                name = str(row[name_idx] or "").strip()
                date_str = str(row[date_idx] or "").strip()
                time_str = str(row[time_idx] or "").strip() if time_idx is not None and len(row) > time_idx else ""
                time_out_str = (
                    str(row[time_out_idx] or "").strip() or None
                    if time_out_idx is not None and len(row) > time_out_idx else None
                )
                if not name or not date_str:
                    continue
                person = self.get_person_by_name(name)
                if person is None:
                    continue
                status = str(row[status_idx] or "").strip() if status_idx is not None and len(row) > status_idx else ""
                late_minutes = 0
                if status not in ("Present", "Late"):
                    try:
                        dt = datetime.strptime(f"{date_str} {time_str or '00:00:00'}", "%Y-%m-%d %H:%M:%S")
                        status, late_minutes = self._time_in_status(dt)
                    except ValueError:
                        status = "Present"
                out_status = (
                    str(row[out_status_idx] or "").strip() or None
                    if out_status_idx is not None and len(row) > out_status_idx else None
                )
                if out_status not in ("On Time", "Early Out", "Overtime"):
                    out_status = None
                ot_minutes = 0
                if time_out_str and out_status is None:
                    try:
                        dt_out = datetime.strptime(f"{date_str} {time_out_str}", "%Y-%m-%d %H:%M:%S")
                        out_status, ot_minutes = self._time_out_status(dt_out)
                    except ValueError:
                        pass
                try:
                    with closing(self._connect()) as conn, conn:
                        conn.execute(
                            """INSERT INTO attendance
                               (person_id, attend_date, time_in, time_out, status,
                                out_status, late_minutes, overtime_minutes, distance)
                               VALUES (?, ?, ?, ?, ?, ?, ?, ?, NULL)""",
                            (person["id"], date_str, time_str, time_out_str, status,
                             out_status, late_minutes, ot_minutes),
                        )
                    imported += 1
                except sqlite3.IntegrityError:
                    continue
        finally:
            wb.close()
        return imported

    def sync_excel(self):
        """Sync all attendance records to the master Excel workbook."""
        if not self.excel_path:
            return True
        with closing(self._connect()) as conn:
            rows = conn.execute(
                """SELECT student_no, full_name, section, attend_date,
                          time_in, time_out, status, late_minutes,
                          out_status, overtime_minutes
                   FROM v_attendance
                   ORDER BY attend_date DESC, time_in ASC"""
            ).fetchall()
        data = [
            [
                r["student_no"],
                r["full_name"],
                r["section"],
                r["attend_date"],
                r["time_in"] or "",
                r["time_out"] or "",
                r["status"],
                format_duration(r["late_minutes"]),
                r["out_status"] or "",
                format_duration(r["overtime_minutes"]),
            ]
            for r in rows
        ]
        try:
            write_excel_table(self.excel_path, "Attendance", self.EXCEL_HEADER, data, self.EXCEL_WIDTHS)
            self.last_excel_error = ""
            return True
        except PermissionError:
            self.last_excel_error = f"Close {os.path.basename(self.excel_path)} in Excel so updates can be saved."
            print(self.last_excel_error)
            return False

    def get_daily_report(self, date):
        """Every active person for the date. Status is Present, Late, or Absent."""
        with closing(self._connect()) as conn:
            return conn.execute(
                """SELECT p.id, p.student_no, p.full_name, p.section,
                          a.time_in, a.time_out,
                          COALESCE(a.status, 'Absent') AS status,
                          COALESCE(a.out_status, '') AS out_status,
                          COALESCE(a.late_minutes, 0) AS late_minutes,
                          COALESCE(a.overtime_minutes, 0) AS overtime_minutes
                   FROM persons p
                   LEFT JOIN attendance a ON a.person_id = p.id AND a.attend_date = ?
                   WHERE p.active = 1
                   ORDER BY p.full_name""", (date,)).fetchall()

    def _report_rows_for_export(self, date):
        return [
            [
                row["student_no"],
                row["full_name"],
                row["section"],
                date,
                row["time_in"] or "",
                row["time_out"] or "",
                row["status"],
                format_duration(row["late_minutes"]),
                row["out_status"] or "",
                format_duration(row["overtime_minutes"]),
            ]
            for row in self.get_daily_report(date)
        ]

    def export_excel(self, date, path):
        """Export a formatted daily report (Present, Late, Absent, Overtime) to an Excel file."""
        rows = self._report_rows_for_export(date)
        write_excel_table(path, f"Attendance {date}", self.EXCEL_HEADER, rows, self.EXCEL_WIDTHS)

    def export_csv(self, date, path):
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(self.EXCEL_HEADER)
            for row in self._report_rows_for_export(date):
                writer.writerow(row)
