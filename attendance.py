import csv
import glob
import os
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def style_excel_sheet(ws, col_widths):
    """Apply consistent header styling, auto-filter, freeze pane, and column widths."""
    ws.freeze_panes = "A2"
    last_col = get_column_letter(len(col_widths))
    ws.auto_filter.ref = f"A1:{last_col}{max(1, ws.max_row)}"
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for idx, width in enumerate(col_widths, start=1):
        cell = ws.cell(row=1, column=idx)
        cell.fill = header_fill
        cell.font = header_font
        ws.column_dimensions[get_column_letter(idx)].width = width


def write_excel_table(path, sheet_name, header, rows, col_widths):
    """Write a complete styled table to an Excel workbook."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(header)
    for row in rows:
        ws.append(list(row))
    style_excel_sheet(ws, col_widths)
    try:
        wb.save(path)
    finally:
        wb.close()


class AttendanceLog:
    """Stores attendance records in an Excel workbook (one entry per person per day)."""

    HEADER = ["Name", "Date", "Time"]
    COL_WIDTHS = [32, 14, 12]
    SHEET_NAME = "Attendance"

    def __init__(self, folder="attendance", filename="attendance.xlsx"):
        self.folder = folder
        self.filename = filename
        os.makedirs(self.folder, exist_ok=True)
        self.today = None
        self.marked = set()
        self.last_error = ""
        self._ensure_workbook()
        self._refresh()

    def _path(self):
        return os.path.join(self.folder, self.filename)

    def _ensure_workbook(self):
        path = self._path()
        if os.path.exists(path):
            return
        rows = []
        for csv_path in sorted(glob.glob(os.path.join(self.folder, "attendance_*.csv"))):
            try:
                with open(csv_path, newline="", encoding="utf-8") as f:
                    for row in csv.DictReader(f):
                        name = (row.get("Name") or "").strip()
                        date_str = (row.get("Date") or "").strip()
                        time_str = (row.get("Time") or "").strip()
                        if name and date_str:
                            rows.append([name, date_str, time_str])
            except Exception:
                continue
        write_excel_table(path, self.SHEET_NAME, self.HEADER, rows, self.COL_WIDTHS)

    def _load_sheet(self):
        self._ensure_workbook()
        wb = load_workbook(self._path())
        if self.SHEET_NAME in wb.sheetnames:
            ws = wb[self.SHEET_NAME]
        else:
            ws = wb.active
            ws.title = self.SHEET_NAME
            if ws.max_row == 0:
                ws.append(self.HEADER)
        return wb, ws

    def _refresh(self):
        """Reload today's marked names when the date changes."""
        today = datetime.now().strftime("%Y-%m-%d")
        if today == self.today:
            return
        self.today = today
        self.marked = set()
        wb, ws = self._load_sheet()
        try:
            for name, date_val, _ in ws.iter_rows(min_row=2, max_col=3, values_only=True):
                if name and str(date_val).strip() == self.today:
                    self.marked.add(str(name).strip())
        finally:
            wb.close()

    def is_marked(self, name):
        self._refresh()
        return name in self.marked

    def entries(self):
        """Return today's logged (name, time) pairs in chronological order."""
        self._refresh()
        rows = []
        wb, ws = self._load_sheet()
        try:
            for name, date_val, time_val in ws.iter_rows(min_row=2, max_col=3, values_only=True):
                if name and str(date_val).strip() == self.today:
                    rows.append((str(name).strip(), "" if time_val is None else str(time_val).strip()))
        finally:
            wb.close()
        return rows

    def mark(self, name):
        """Log the person in Excel. Returns True if this is a new entry for today."""
        self._refresh()
        if name in self.marked:
            return False
        now = datetime.now()
        wb, ws = self._load_sheet()
        try:
            ws.append([name, now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S")])
            style_excel_sheet(ws, self.COL_WIDTHS)
            wb.save(self._path())
        except PermissionError:
            self.last_error = f"Close {self.filename} in Excel so new attendance can be saved."
            print(self.last_error)
            return False
        finally:
            wb.close()
        self.last_error = ""
        self.marked.add(name)
        return True
