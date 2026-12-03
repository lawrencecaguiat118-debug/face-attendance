import csv
import os
import sqlite3
from contextlib import closing
from datetime import datetime, timedelta

import numpy as np
from openpyxl import load_workbook

from attendance import write_excel_table

SCHEMA_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schema.sql")


class Database:
    """SQLite + Excel attendance layer.

    Each SQLite call opens its own connection so the camera thread and GUI
    thread can access it safely, while attendance records are synced to Excel.
    """

    EXCEL_HEADER = ["Student No", "Name", "Section", "Date", "Time In", "Status"]
    EXCEL_WIDTHS = [16, 30, 18, 14, 12, 12]

    def __init__(self, path="attendance.db", excel_path=os.path.join("attendance", "attendance.xlsx")):
        self.path = path
        self.excel_path = excel_path
        self.last_excel_error = ""
        with closing(self._connect()) as conn:
            with open(SCHEMA_PATH, encoding="utf-8") as f:
                conn.executescript(f.read())

    def _connect(self):
        conn = sqlite3.connect(self.path, timeout=10)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    # Settings

    def get_setting(self, key, default=None):
        with closing(self._connect()) as conn:
            row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        return row["value"] if row else default

    def set_setting(self, key, value):
        with closing(self._connect()) as conn, conn:
            conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                         (key, str(value)))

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

    def _status_for(self, now):
        start = datetime.strptime(self.get_setting("class_start", "08:00"), "%H:%M")
        grace = int(self.get_setting("grace_minutes", "15"))
        cutoff = now.replace(hour=start.hour, minute=start.minute, second=0, microsecond=0)
        cutoff += timedelta(minutes=grace)
        return "Late" if now > cutoff else "Present"

    def mark_attendance(self, person_id, distance=None):
        """Returns "Present" or "Late" for a new entry. Returns None if the person
        is already marked today."""
        now = datetime.now()
        status = self._status_for(now)
        try:
            with closing(self._connect()) as conn, conn:
                conn.execute(
                    """INSERT INTO attendance (person_id, attend_date, time_in, status, distance)
                       VALUES (?, ?, ?, ?, ?)""",
                    (person_id, now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"),
                     status, distance))
        except sqlite3.IntegrityError:
            return None
        self.sync_excel()
        return status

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
            status_idx = header.index("Status") if "Status" in header else None

            for row in ws.iter_rows(min_row=2, values_only=True):
                if len(row) <= max(name_idx, date_idx):
                    continue
                name = str(row[name_idx] or "").strip()
                date_str = str(row[date_idx] or "").strip()
                time_str = str(row[time_idx] or "").strip() if time_idx is not None and len(row) > time_idx else ""
                if not name or not date_str:
                    continue
                person = self.get_person_by_name(name)
                if person is None:
                    continue
                status = str(row[status_idx] or "").strip() if status_idx is not None and len(row) > status_idx else ""
                if status not in ("Present", "Late"):
                    try:
                        dt = datetime.strptime(f"{date_str} {time_str or '00:00:00'}", "%Y-%m-%d %H:%M:%S")
                        status = self._status_for(dt)
                    except ValueError:
                        status = "Present"
                try:
                    with closing(self._connect()) as conn, conn:
                        conn.execute(
                            """INSERT INTO attendance (person_id, attend_date, time_in, status, distance)
                               VALUES (?, ?, ?, ?, NULL)""",
                            (person["id"], date_str, time_str, status))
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
                """SELECT student_no, full_name, section, attend_date, time_in, status
                   FROM v_attendance
                   ORDER BY attend_date DESC, time_in ASC"""
            ).fetchall()
        data = [
            [r["student_no"], r["full_name"], r["section"], r["attend_date"], r["time_in"], r["status"]]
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
                """SELECT p.id, p.student_no, p.full_name, p.section, a.time_in,
                          COALESCE(a.status, 'Absent') AS status
                   FROM persons p
                   LEFT JOIN attendance a ON a.person_id = p.id AND a.attend_date = ?
                   WHERE p.active = 1
                   ORDER BY p.full_name""", (date,)).fetchall()

    def export_excel(self, date, path):
        """Export a formatted daily report (Present, Late, Absent) to an Excel file."""
        rows = [
            [row["student_no"], row["full_name"], row["section"], date, row["time_in"] or "", row["status"]]
            for row in self.get_daily_report(date)
        ]
        write_excel_table(path, f"Attendance {date}", self.EXCEL_HEADER, rows, self.EXCEL_WIDTHS)

    def export_csv(self, date, path):
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(self.EXCEL_HEADER)
            for row in self.get_daily_report(date):
                writer.writerow([row["student_no"], row["full_name"], row["section"],
                                 date, row["time_in"] or "", row["status"]])
