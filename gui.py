import os
import queue
import sqlite3
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime, timedelta
from tkinter import filedialog, messagebox, ttk

import cv2
from PIL import Image, ImageTk

from camera import list_camera_indices, open_camera
from database import Database, format_duration
from importer import add_frame, add_photos, import_reference_folder
from recognizer import FaceRecognizer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REFERENCE_DIR = os.path.join(BASE_DIR, "face_reference")
DB_PATH = os.path.join(BASE_DIR, "attendance.db")
EXCEL_PATH = os.path.join(BASE_DIR, "attendance", "attendance.xlsx")
CAMERA_INDEX = 0
PROCESS_EVERY_N_FRAMES = 2
CONFIRM_FRAMES = 3
ABSENT_FRAMES_FOR_RECHECK = 5
VIDEO_SIZE = (640, 480)

BG = "#080e1a"
PANEL = "#0f172a"
BORDER = "#1e293b"
FIELD = "#1e293b"
BTN = "#263449"
BTN_HOVER = "#334155"
ACCENT = "#0284c7"
ACCENT_HOVER = "#0369a1"
DANGER = "#dc2626"
DANGER_HOVER = "#b91c1c"
TEXT = "#f1f5f9"
MUTED = "#94a3b8"
LINK = "#38bdf8"
SUCCESS = "#4ade80"
WARN = "#fbbf24"
ERR_TEXT = "#f87171"
FONT = "Segoe UI" if sys.platform.startswith("win") else (
    "Helvetica Neue" if sys.platform == "darwin" else "Noto Sans"
)

GREEN = (0, 200, 0)
AMBER = (0, 165, 255)
CYAN = (255, 191, 0)
ORANGE = (0, 200, 255)
RED = (0, 0, 255)


def format_12h(hhmm):
    """Format 'HH:MM' into '8:00 AM' for display, or '' if invalid."""
    try:
        dt = datetime.strptime(hhmm.strip(), "%H:%M")
        return dt.strftime("%I:%M %p").lstrip("0")
    except ValueError:
        return ""


def apply_theme(root):
    root.configure(bg=BG)
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=BG, foreground=TEXT, fieldbackground=FIELD, font=(FONT, 10))

    style.configure("Panel.TFrame", background=PANEL)
    style.configure("Field.TFrame", background=FIELD)
    style.configure("TLabel", background=BG, foreground=TEXT)
    style.configure("Panel.TLabel", background=PANEL, foreground=TEXT)
    style.configure("Field.TLabel", background=FIELD, foreground=TEXT)
    style.configure("Title.TLabel", background=BG, foreground="#ffffff", font=(FONT, 19, "bold"))
    style.configure("Clock.TLabel", background=BG, foreground=LINK, font=(FONT, 11, "bold"))
    style.configure("Stat.TLabel", background=BG, foreground=MUTED, font=(FONT, 10))
    style.configure("Head.TLabel", background=PANEL, foreground="#ffffff", font=(FONT, 13, "bold"))
    style.configure("Dim.TLabel", background=BG, foreground=MUTED)
    style.configure("PanelDim.TLabel", background=PANEL, foreground=MUTED)

    style.configure("TButton", background=BTN, foreground=TEXT, borderwidth=0,
                    focuscolor=BTN, padding=(14, 9), font=(FONT, 10, "bold"))
    style.map("TButton", background=[("active", BTN_HOVER), ("pressed", BTN_HOVER)])
    style.configure("Accent.TButton", background=ACCENT, foreground="#ffffff", focuscolor=ACCENT)
    style.map("Accent.TButton", background=[("active", ACCENT_HOVER), ("pressed", ACCENT_HOVER)])
    style.configure("Danger.TButton", background=DANGER, foreground="#ffffff", focuscolor=DANGER)
    style.map("Danger.TButton", background=[("active", DANGER_HOVER), ("pressed", DANGER_HOVER)])

    style.configure("TEntry", fieldbackground=FIELD, foreground=TEXT, insertcolor=TEXT,
                    bordercolor=BTN, lightcolor=FIELD, darkcolor=FIELD, padding=7)
    style.configure("TCombobox", fieldbackground=FIELD, background=BTN, foreground=TEXT,
                    arrowcolor=TEXT, bordercolor=BTN, lightcolor=FIELD, darkcolor=FIELD, padding=5)
    style.map("TCombobox", fieldbackground=[("readonly", FIELD)],
              foreground=[("readonly", TEXT)], background=[("readonly", BTN)])
    root.option_add("*TCombobox*Listbox.background", FIELD)
    root.option_add("*TCombobox*Listbox.foreground", TEXT)
    root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)

    style.configure("Treeview", background=FIELD, fieldbackground=FIELD, foreground=TEXT,
                    rowheight=32, borderwidth=0, bordercolor=PANEL, lightcolor=PANEL,
                    darkcolor=PANEL, font=(FONT, 10))
    style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#ffffff")])
    style.configure("Treeview.Heading", background=BTN, foreground=TEXT, relief="flat",
                    padding=(8, 7), font=(FONT, 10, "bold"))
    style.map("Treeview.Heading", background=[("active", BTN_HOVER)])
    style.configure("Vertical.TScrollbar", background=BTN, troughcolor=PANEL,
                    bordercolor=PANEL, lightcolor=BTN, darkcolor=BTN, arrowcolor=TEXT)
    style.map("Vertical.TScrollbar", background=[("active", BTN_HOVER)])

    style.configure("TNotebook", background=BG, borderwidth=0, bordercolor=BG,
                    lightcolor=BG, darkcolor=BG)
    style.configure("TNotebook.Tab", background=PANEL, foreground=MUTED, padding=(22, 10),
                    bordercolor=BG, lightcolor=PANEL, darkcolor=PANEL, font=(FONT, 10, "bold"))
    style.map("TNotebook.Tab", background=[("selected", ACCENT)],
              foreground=[("selected", "#ffffff")])


def make_card(parent, padding=18):
    """Create a bordered dark card container and return (outer_frame, inner_panel)."""
    outer = tk.Frame(parent, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
    inner = ttk.Frame(outer, style="Panel.TFrame", padding=padding)
    inner.pack(fill="both", expand=True)
    return outer, inner


def make_stat_pill(parent, label, var, color):
    """Create a compact stat badge showing a metric count and label."""
    box = tk.Frame(parent, bg=FIELD, highlightbackground=BTN, highlightthickness=1, padx=12, pady=8)
    tk.Label(box, textvariable=var, bg=FIELD, fg=color, font=(FONT, 15, "bold")).pack(anchor="w")
    tk.Label(box, text=label, bg=FIELD, fg=MUTED, font=(FONT, 9)).pack(anchor="w")
    return box


def open_path(path):
    if not os.path.splitext(path)[1]:
        os.makedirs(path, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path], start_new_session=True)
    else:
        try:
            subprocess.Popen(["xdg-open", path], start_new_session=True)
        except OSError as exc:
            messagebox.showerror("Cannot open path", f"Failed to open {path}: {exc}")


class CameraWorker(threading.Thread):
    """Reads the camera, recognizes faces, and writes Time In / Time Out to SQLite + Excel."""

    def __init__(self, recognizer, db, camera_index, scan_mode="Auto"):
        super().__init__(daemon=True)
        self.recognizer = recognizer
        self.db = db
        self.camera_index = camera_index
        self._scan_mode = scan_mode
        self._mode_lock = threading.Lock()
        self._reload_marked = threading.Event()
        self.frame = None
        self.raw = None
        self.frame_no = 0
        self.events = queue.Queue()
        self.error = None
        self._halt = threading.Event()
        self._raw_lock = threading.Lock()

    def set_scan_mode(self, mode):
        with self._mode_lock:
            self._scan_mode = mode

    def get_scan_mode(self):
        with self._mode_lock:
            return self._scan_mode

    def refresh_marked(self):
        self._reload_marked.set()

    def stop(self):
        self._halt.set()

    def snapshot(self):
        with self._raw_lock:
            return None if self.raw is None else self.raw.copy()

    def run(self):
        cap = open_camera(self.camera_index)
        if cap is None:
            self.error = (
                f"Cannot open camera {self.camera_index}.\n"
                "Ensure OBS Virtual Camera or a webcam is active."
            )
            return
        try:
            self._loop(cap)
        except Exception as exc:
            self.error = f"Camera stopped: {exc}"
        finally:
            cap.release()

    def _loop(self, cap):
        streaks = {}
        results = []
        marked = {}
        marked_date = ""
        just_timed_in = set()
        left_since_time_in = {}
        absent_counts = {}
        count = 0

        while not self._halt.is_set():
            ok, frame = cap.read()
            if not ok or frame is None or frame.size == 0:
                raise RuntimeError("no frame from the camera")
            with self._raw_lock:
                self.raw = frame.copy()

            today = datetime.now().strftime("%Y-%m-%d")
            if today != marked_date or self._reload_marked.is_set():
                self._reload_marked.clear()
                marked = self.db.get_today_attendance_map(today)
                if today != marked_date:
                    just_timed_in.clear()
                    left_since_time_in.clear()
                    absent_counts.clear()
                marked_date = today

            scan_mode = self.get_scan_mode()

            if count % PROCESS_EVERY_N_FRAMES == 0:
                results = self.recognizer.identify_detailed(frame)
                seen = {r[0]: r for r in results if r[0] is not None}
                streaks = {pid: streaks.get(pid, 0) + 1 for pid in seen}

                for pid in list(just_timed_in):
                    if pid in seen:
                        absent_counts[pid] = 0
                    else:
                        absent_counts[pid] = absent_counts.get(pid, 0) + 1
                        if absent_counts[pid] >= ABSENT_FRAMES_FOR_RECHECK:
                            left_since_time_in[pid] = True

                now = datetime.now()
                try:
                    cooldown = int(self.db.get_setting("checkout_cooldown_seconds", "30"))
                except ValueError:
                    cooldown = 30

                for pid, n in streaks.items():
                    if n < CONFIRM_FRAMES:
                        continue
                    _, name, _, distance = seen[pid]
                    rec = marked.get(pid)
                    if rec is None:
                        if scan_mode in ("Auto", "Time In"):
                            res = self.db.mark_time_in(pid, distance, now=now)
                            if res:
                                marked[pid] = {
                                    "person_id": pid,
                                    "time_in": res["time_in"],
                                    "time_out": None,
                                    "status": res["status"],
                                    "out_status": None,
                                    "late_minutes": res["late_minutes"],
                                    "overtime_minutes": 0,
                                }
                                just_timed_in.add(pid)
                                left_since_time_in[pid] = False
                                absent_counts[pid] = 0
                                self.events.put((
                                    name, "Time In", res["status"],
                                    res["late_minutes"], self.db.last_excel_error,
                                ))
                            else:
                                marked = self.db.get_today_attendance_map(today)
                    elif not rec.get("time_out"):
                        can_checkout = False
                        if scan_mode == "Time Out":
                            can_checkout = True
                        elif scan_mode == "Auto" and left_since_time_in.get(pid, True):
                            try:
                                in_dt = datetime.strptime(
                                    f"{today} {rec['time_in']}", "%Y-%m-%d %H:%M:%S"
                                )
                                if (now - in_dt).total_seconds() >= cooldown:
                                    can_checkout = True
                            except ValueError:
                                can_checkout = True

                        if can_checkout:
                            res = self.db.mark_time_out(pid, now=now)
                            if res:
                                rec["time_out"] = res["time_out"]
                                rec["out_status"] = res["out_status"]
                                rec["overtime_minutes"] = res["overtime_minutes"]
                                self.events.put((
                                    name, "Time Out", res["out_status"],
                                    res["overtime_minutes"], self.db.last_excel_error,
                                ))
            count += 1

            for pid, name, box, _ in results:
                self._draw(frame, name, box, marked.get(pid), pid is None, scan_mode)

            frame = cv2.resize(frame, VIDEO_SIZE)
            self.frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            self.frame_no += 1

    @staticmethod
    def _draw(frame, name, box, rec, unknown, scan_mode):
        top, right, bottom, left = box
        if unknown:
            color, label = RED, "Unknown"
        elif rec is None:
            color = ORANGE
            label = f"{name} - No Time In" if scan_mode == "Time Out" else name
        elif rec.get("time_out"):
            ot_mins = rec.get("overtime_minutes", 0)
            if ot_mins > 0:
                color = CYAN
                label = f"{name} - Out (OT {format_duration(ot_mins)})"
            else:
                color = GREEN
                label = f"{name} - Out ({rec.get('out_status') or 'Done'})"
        else:
            status = rec.get("status", "Present")
            color = AMBER if status == "Late" else GREEN
            label = f"{name} - {status} (In)"

        cv2.rectangle(frame, (left, top), (right, bottom), color, 2)
        label_top = max(0, bottom - 28)
        cv2.rectangle(frame, (left, label_top), (right, bottom), color, cv2.FILLED)
        cv2.putText(frame, label, (left + 6, max(16, bottom - 8)),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.55, (255, 255, 255), 1)


def make_table(parent, columns):
    """columns is a list of (title, width). Returns (frame, tree)."""
    frame = ttk.Frame(parent, style="Panel.TFrame")
    tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings",
                        selectmode="browse")
    for title, width in columns:
        tree.heading(title, text=title, anchor="w")
        tree.column(title, width=width, anchor="w")
    scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")
    for tag, color in (("Present", SUCCESS), ("Late", WARN), ("Absent", ERR_TEXT),
                       ("Overtime", LINK)):
        tree.tag_configure(tag, foreground=color)
    return frame, tree


class PersonDialog(tk.Toplevel):
    def __init__(self, parent, title, student_no="", full_name="", section=""):
        super().__init__(parent, bg=BG)
        self.title(title)
        self.resizable(False, False)
        self.transient(parent)
        self.result = None
        self.vars = {}

        fields = [("student_no", "Student No.", student_no),
                  ("full_name", "Full Name", full_name),
                  ("section", "Section", section)]
        for row, (key, label, value) in enumerate(fields):
            ttk.Label(self, text=label).grid(row=row, column=0, sticky="w", padx=16, pady=8)
            var = tk.StringVar(value=value)
            self.vars[key] = var
            ttk.Entry(self, textvariable=var, width=32).grid(row=row, column=1, padx=16, pady=8)

        buttons = ttk.Frame(self)
        buttons.grid(row=3, column=0, columnspan=2, pady=16)
        ttk.Button(buttons, text="Save", style="Accent.TButton", command=self.save).pack(
            side="left", padx=6)
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        self.bind("<Return>", lambda _e: self.save())
        self.bind("<Escape>", lambda _e: self.destroy())

        self.grab_set()
        self.wait_window(self)

    def save(self):
        data = {key: var.get().strip() for key, var in self.vars.items()}
        if not data["student_no"] or not data["full_name"]:
            messagebox.showerror("Missing data", "Student No. and Full Name are required.",
                                 parent=self)
            return
        self.result = data
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Face Attendance")
        self.geometry("1320x820")
        self.minsize(1140, 720)
        apply_theme(self)

        self.db = Database(DB_PATH, excel_path=EXCEL_PATH)
        self._bootstrap_existing_data()

        tolerance = float(self.db.get_setting("tolerance", "0.5"))
        self.recognizer = FaceRecognizer(REFERENCE_DIR, tolerance=tolerance)
        self.recognizer.load_from_db(self.db)

        self.worker = None
        self.photo = None
        self.last_frame_no = -1
        self.status = tk.StringVar(value="Ready")
        self.stats = tk.StringVar()
        self.clock_var = tk.StringVar()
        self.schedule_banner = tk.StringVar()
        self.name_var = tk.StringVar()
        self.camera_var = tk.StringVar(value=str(CAMERA_INDEX))
        self.scan_mode_var = tk.StringVar(value="Auto")
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.today_title = tk.StringVar()

        self.stat_in_var = tk.StringVar(value="0")
        self.stat_late_var = tk.StringVar(value="0")
        self.stat_out_var = tk.StringVar(value="0")
        self.stat_ot_var = tk.StringVar(value="0")

        self.admin_authenticated = False
        self.admin_username = ""

        self.build_menu()
        self.build_header()
        ttk.Label(self, textvariable=self.status, style="Dim.TLabel", anchor="w",
                  padding=(20, 6)).pack(side="bottom", fill="x")
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=20, pady=(0, 4))

        self.live_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.enroll_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.people_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.records_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.admin_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.notebook.add(self.live_tab, text="Live Attendance")
        self.notebook.add(self.enroll_tab, text="Enroll Person")
        self.notebook.add(self.people_tab, text="People")
        self.notebook.add(self.records_tab, text="Records")
        self.notebook.add(self.admin_tab, text="Admin")

        self.build_live()
        self.build_enroll()
        self.build_people()
        self.build_records()
        self.build_admin()

        self.refresh_schedule_banner()
        self.refresh_people()
        self.refresh_today()
        self.refresh_records()
        self._tick_clock()

        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_changed)
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(30, self.poll)
        self.start_camera()

    def _bootstrap_existing_data(self):
        if not self.db.list_persons():
            import_reference_folder(self.db, REFERENCE_DIR)
            self.db.import_legacy_excel()
            self.db.sync_excel()

    # Layout

    def build_menu(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=False)
        file_menu.add_command(label="Import Reference Folder", command=self.import_folder)
        file_menu.add_command(label="Open Excel Database", command=self.open_excel_database)
        file_menu.add_command(label="Export Records to Excel", command=self.export_records_excel)
        file_menu.add_command(label="Export Records to CSV", command=self.export_records_csv)
        file_menu.add_separator()
        file_menu.add_command(label="Admin / Schedule Settings...", command=self.open_admin_tab)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.on_close)
        menubar.add_cascade(label="File", menu=file_menu)
        self.config(menu=menubar)

    def build_header(self):
        header = ttk.Frame(self, padding=(20, 14, 20, 10))
        header.pack(fill="x")
        ttk.Label(header, text="Face Attendance", style="Title.TLabel").pack(side="left")
        ttk.Label(header, textvariable=self.stats, style="Stat.TLabel").pack(
            side="left", padx=(20, 0))

        self.camera_button = ttk.Button(header, text="Start Camera", style="Accent.TButton",
                                        command=self.toggle_camera)
        self.camera_button.pack(side="right")
        cam_combo = ttk.Combobox(header, textvariable=self.camera_var,
                                 values=list_camera_indices(), width=3, state="readonly")
        cam_combo.bind("<<ComboboxSelected>>", lambda _e: self.restart_camera())
        cam_combo.pack(side="right", padx=(0, 12))
        ttk.Label(header, text="Camera:", style="Dim.TLabel").pack(side="right", padx=(0, 6))
        ttk.Label(header, textvariable=self.clock_var, style="Clock.TLabel").pack(
            side="right", padx=(0, 22))

    def _tick_clock(self):
        now = datetime.now()
        self.clock_var.set(now.strftime("%a, %b %d  •  %I:%M:%S %p").lstrip("0"))
        self.after(1000, self._tick_clock)

    def build_live(self):
        self.live_tab.columnconfigure(0, weight=3)
        self.live_tab.columnconfigure(1, weight=2)
        self.live_tab.rowconfigure(0, weight=1)

        left_outer, left = make_card(self.live_tab, padding=14)
        left_outer.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        mode_bar = ttk.Frame(left, style="Panel.TFrame")
        mode_bar.pack(fill="x", pady=(0, 12))
        ttk.Label(mode_bar, textvariable=self.schedule_banner, style="PanelDim.TLabel").pack(
            side="left")
        mode_combo = ttk.Combobox(
            mode_bar, textvariable=self.scan_mode_var,
            values=["Auto", "Time In", "Time Out"], width=10, state="readonly",
        )
        mode_combo.bind("<<ComboboxSelected>>", self.on_scan_mode_changed)
        mode_combo.pack(side="right")
        ttk.Label(mode_bar, text="Scan Mode:", style="Panel.TLabel").pack(
            side="right", padx=(0, 8))

        holder = tk.Frame(left, width=VIDEO_SIZE[0], height=VIDEO_SIZE[1], bg="#050a14",
                          highlightbackground=BORDER, highlightthickness=1)
        holder.pack(expand=True)
        holder.pack_propagate(False)
        self.video = tk.Label(holder, text="Camera is off", fg=MUTED, bg="#050a14",
                              font=(FONT, 11))
        self.video.pack(fill="both", expand=True)

        right_outer, card = make_card(self.live_tab, padding=18)
        right_outer.grid(row=0, column=1, sticky="nsew")

        bar = ttk.Frame(card, style="Panel.TFrame")
        bar.pack(fill="x", pady=(0, 12))
        ttk.Label(bar, textvariable=self.today_title, style="Head.TLabel").pack(side="left")
        ttk.Button(bar, text="Open Excel", command=self.open_excel_database).pack(side="right")
        ttk.Button(bar, text="Refresh", command=self.refresh_today).pack(side="right", padx=(0, 8))

        pills = ttk.Frame(card, style="Panel.TFrame")
        pills.pack(fill="x", pady=(0, 14))
        for idx, (label, var, color) in enumerate([
            ("Timed In", self.stat_in_var, SUCCESS),
            ("Late", self.stat_late_var, WARN),
            ("Timed Out", self.stat_out_var, TEXT),
            ("Overtime", self.stat_ot_var, LINK),
        ]):
            pills.columnconfigure(idx, weight=1)
            pill = make_stat_pill(pills, label, var, color)
            pill.grid(row=0, column=idx, sticky="ew", padx=(0 if idx == 0 else 6, 0))

        frame, self.today_tree = make_table(
            card,
            [("Name", 145), ("Time In", 78), ("Time Out", 78), ("Status", 88), ("Overtime", 82)],
        )
        frame.pack(fill="both", expand=True)

    def build_enroll(self):
        self.enroll_tab.columnconfigure(0, weight=3)
        self.enroll_tab.columnconfigure(1, weight=2)
        self.enroll_tab.rowconfigure(0, weight=1)

        left_outer, left = make_card(self.enroll_tab, padding=14)
        left_outer.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

        top_hint = ttk.Frame(left, style="Panel.TFrame")
        top_hint.pack(fill="x", pady=(0, 12))
        ttk.Label(top_hint, text="Enrollment Camera Preview", style="Head.TLabel").pack(side="left")
        ttk.Label(top_hint, text="Center one face in frame and capture 3–5 angles",
                  style="PanelDim.TLabel").pack(side="right")

        holder = tk.Frame(left, width=VIDEO_SIZE[0], height=VIDEO_SIZE[1], bg="#050a14",
                          highlightbackground=BORDER, highlightthickness=1)
        holder.pack(expand=True)
        holder.pack_propagate(False)
        self.enroll_video = tk.Label(holder, text="Camera is off", fg=MUTED, bg="#050a14",
                                     font=(FONT, 11))
        self.enroll_video.pack(fill="both", expand=True)

        right = ttk.Frame(self.enroll_tab)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)

        form_outer, enroll = make_card(right, padding=20)
        form_outer.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        enroll.columnconfigure(0, weight=1)
        enroll.columnconfigure(1, weight=1)

        ttk.Label(enroll, text="Enroll New Person", style="Head.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(enroll, text="Full Name", style="PanelDim.TLabel").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(10, 4))
        entry = ttk.Entry(enroll, textvariable=self.name_var, font=(FONT, 11))
        entry.grid(row=2, column=0, columnspan=2, sticky="ew", ipady=4)

        ttk.Button(enroll, text="Capture from Camera", style="Accent.TButton",
                   command=self.capture_from_camera).grid(
            row=3, column=0, sticky="ew", padx=(0, 6), pady=(14, 6))
        ttk.Button(enroll, text="Upload Photo(s)...", command=self.upload_photos).grid(
            row=3, column=1, sticky="ew", padx=(6, 0), pady=(14, 6))
        ttk.Button(enroll, text="Reload Faces", command=self.reload_references).grid(
            row=4, column=0, sticky="ew", padx=(0, 6))
        ttk.Button(enroll, text="Open Reference Folder",
                   command=lambda: open_path(REFERENCE_DIR)).grid(
            row=4, column=1, sticky="ew", padx=(6, 0))

        list_outer, list_card = make_card(right, padding=18)
        list_outer.grid(row=1, column=0, sticky="nsew")
        list_bar = ttk.Frame(list_card, style="Panel.TFrame")
        list_bar.pack(fill="x", pady=(0, 10))
        ttk.Label(list_bar, text="Enrolled Face Samples", style="Head.TLabel").pack(side="left")
        frame, self.enroll_tree = make_table(
            list_card, [("Full Name", 240), ("Student No.", 110), ("Photos", 70)])
        frame.pack(fill="both", expand=True)

    def build_people(self):
        outer, panel = make_card(self.people_tab, padding=16)
        outer.pack(fill="both", expand=True)

        bar = ttk.Frame(panel, style="Panel.TFrame")
        bar.pack(fill="x", pady=(0, 12))
        actions = [("Add Person", self.add_person, "Accent.TButton"),
                   ("Edit", self.edit_person, "TButton"),
                   ("Delete", self.delete_person, "Danger.TButton"),
                   ("Add Photos", self.add_photos_to_person, "TButton"),
                   ("Import Reference Folder", self.import_folder, "TButton")]
        for text, command, style in actions:
            ttk.Button(bar, text=text, command=command, style=style).pack(side="left", padx=(0, 8))
        frame, self.people_tree = make_table(
            panel,
            [("Student No.", 140), ("Full Name", 300), ("Section", 140), ("Photos", 80)])
        frame.pack(fill="both", expand=True)

    def build_records(self):
        outer, panel = make_card(self.records_tab, padding=16)
        outer.pack(fill="both", expand=True)

        bar = ttk.Frame(panel, style="Panel.TFrame")
        bar.pack(fill="x", pady=(0, 12))
        ttk.Label(bar, text="Date (YYYY-MM-DD)", style="Panel.TLabel").pack(side="left")
        ttk.Entry(bar, textvariable=self.date_var, width=12).pack(side="left", padx=8)
        ttk.Button(bar, text="Show", style="Accent.TButton",
                   command=self.refresh_records).pack(side="left")
        ttk.Button(bar, text="Today", command=self.show_today).pack(side="left", padx=8)
        ttk.Button(bar, text="Open Excel", command=self.open_excel_database).pack(side="left")
        ttk.Button(bar, text="Export Excel", command=self.export_records_excel).pack(side="left", padx=8)
        ttk.Button(bar, text="Export CSV", command=self.export_records_csv).pack(side="left")
        self.summary = tk.StringVar()
        ttk.Label(bar, textvariable=self.summary, style="Panel.TLabel",
                  font=(FONT, 10, "bold")).pack(side="right")

        frame, self.records_tree = make_table(
            panel,
            [("Student No.", 115), ("Full Name", 230), ("Section", 110),
             ("Time In", 90), ("Time Out", 90), ("Status", 80),
             ("Late", 75), ("Out Status", 95), ("Overtime", 85)])
        frame.pack(fill="both", expand=True)

    def build_admin(self):
        # 1) Login screen (shown when locked)
        self.admin_login_frame = ttk.Frame(self.admin_tab)
        login_outer, login_card = make_card(self.admin_login_frame, padding=32)
        login_outer.place(relx=0.5, rely=0.45, anchor="center")

        ttk.Label(login_card, text="Admin Login", style="Head.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 16))

        self.login_user_var = tk.StringVar()
        self.login_pass_var = tk.StringVar()
        self.login_show_pw = tk.BooleanVar(value=False)
        self.login_error_var = tk.StringVar()

        ttk.Label(login_card, text="Username", style="Panel.TLabel").grid(
            row=1, column=0, sticky="w", pady=(0, 10), padx=(0, 14))
        self.login_user_entry = ttk.Entry(login_card, textvariable=self.login_user_var, width=28)
        self.login_user_entry.grid(row=1, column=1, sticky="ew", pady=(0, 10))

        ttk.Label(login_card, text="Password", style="Panel.TLabel").grid(
            row=2, column=0, sticky="w", pady=(0, 10), padx=(0, 14))
        self.login_pass_entry = ttk.Entry(
            login_card, textvariable=self.login_pass_var, width=28, show="*")
        self.login_pass_entry.grid(row=2, column=1, sticky="ew", pady=(0, 10))

        tk.Checkbutton(
            login_card, text="Show password", variable=self.login_show_pw,
            command=lambda: self.login_pass_entry.configure(
                show="" if self.login_show_pw.get() else "*"),
            bg=PANEL, fg=TEXT, selectcolor=FIELD, activebackground=PANEL,
            activeforeground=TEXT, highlightthickness=0, bd=0, font=(FONT, 9),
        ).grid(row=3, column=1, sticky="w", pady=(0, 10))

        self.login_error_label = tk.Label(
            login_card, textvariable=self.login_error_var, bg=PANEL, fg=ERR_TEXT,
            font=(FONT, 9, "bold"), anchor="w",
        )
        self.login_error_label.grid(row=4, column=0, columnspan=2, sticky="w", pady=(0, 8))

        ttk.Button(login_card, text="Sign In", style="Accent.TButton",
                   command=self.admin_login).grid(row=5, column=0, columnspan=2, sticky="ew")

        self.login_user_entry.bind("<Return>", lambda _e: self.login_pass_entry.focus_set())
        self.login_pass_entry.bind("<Return>", lambda _e: self.admin_login())

        # 2) Authenticated Admin Panel
        self.admin_panel_frame = ttk.Frame(self.admin_tab)
        self.admin_panel_frame.columnconfigure(0, weight=1)
        self.admin_panel_frame.columnconfigure(1, weight=1)
        self.admin_panel_frame.rowconfigure(1, weight=1)

        top_outer, top_bar = make_card(self.admin_panel_frame, padding=(18, 12))
        top_outer.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        self.admin_header_var = tk.StringVar(value="Admin Panel")
        ttk.Label(top_bar, textvariable=self.admin_header_var, style="Head.TLabel").pack(side="left")
        ttk.Button(top_bar, text="Lock / Logout", style="Danger.TButton",
                   command=self.admin_logout).pack(side="right")

        # Left card: Schedule & Rules
        sched_outer, sched_card = make_card(self.admin_panel_frame, padding=20)
        sched_outer.grid(row=1, column=0, sticky="nsew", padx=(0, 6), pady=(0, 12))
        sched_card.columnconfigure(1, weight=1)

        ttk.Label(sched_card, text="Time In & Time Out Schedule", style="Head.TLabel").grid(
            row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(
            sched_card,
            text="Set official Time In, Time Out, Late grace period, and Overtime rules.",
            style="PanelDim.TLabel",
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 16))

        self.sched_vars = {
            "class_start": tk.StringVar(),
            "time_out": tk.StringVar(),
            "grace_minutes": tk.StringVar(),
            "overtime_grace_minutes": tk.StringVar(),
            "checkout_cooldown_seconds": tk.StringVar(),
            "tolerance": tk.StringVar(),
        }
        self.time_in_12h = tk.StringVar()
        self.time_out_12h = tk.StringVar()
        self.rule_preview_var = tk.StringVar()

        sched_fields = [
            ("class_start", "Time In (HH:MM, 24h)", self.time_in_12h),
            ("time_out", "Time Out (HH:MM, 24h)", self.time_out_12h),
            ("grace_minutes", "Late Grace (minutes)", None),
            ("overtime_grace_minutes", "Overtime Grace (minutes)", None),
            ("checkout_cooldown_seconds", "Auto Time-Out Cooldown (sec)", None),
            ("tolerance", "Match Tolerance (0.2–0.8)", None),
        ]
        for idx, (key, label, hint_var) in enumerate(sched_fields, start=2):
            ttk.Label(sched_card, text=label, style="Panel.TLabel").grid(
                row=idx, column=0, sticky="w", pady=6, padx=(0, 12))
            entry = ttk.Entry(sched_card, textvariable=self.sched_vars[key], width=16)
            entry.grid(row=idx, column=1, sticky="w", pady=6)
            if hint_var is not None:
                ttk.Label(sched_card, textvariable=hint_var, style="PanelDim.TLabel").grid(
                    row=idx, column=2, sticky="w", padx=(10, 0))
            self.sched_vars[key].trace_add("write", lambda *_a: self._update_schedule_preview())

        ttk.Label(sched_card, textvariable=self.rule_preview_var, style="PanelDim.TLabel",
                  justify="left").grid(row=8, column=0, columnspan=3, sticky="w", pady=(12, 12))

        self.sched_msg_var = tk.StringVar()
        self.sched_msg_label = tk.Label(
            sched_card, textvariable=self.sched_msg_var, bg=PANEL, fg=SUCCESS,
            font=(FONT, 9, "bold"), anchor="w",
        )
        self.sched_msg_label.grid(row=9, column=0, columnspan=3, sticky="w", pady=(0, 8))

        ttk.Button(sched_card, text="Save Schedule & Settings", style="Accent.TButton",
                   command=self.save_admin_schedule).grid(
            row=10, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # Right card: Admin Account / Change Password
        pw_outer, pw_card = make_card(self.admin_panel_frame, padding=20)
        pw_outer.grid(row=1, column=1, sticky="nsew", padx=(6, 0), pady=(0, 12))
        pw_card.columnconfigure(1, weight=1)

        ttk.Label(pw_card, text="Admin Security — Change Password", style="Head.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(
            pw_card,
            text="Update the password for the administrator account.",
            style="PanelDim.TLabel",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 16))

        ttk.Label(pw_card, text="Admin Username", style="Panel.TLabel").grid(
            row=2, column=0, sticky="w", pady=6, padx=(0, 12))
        self.admin_user_display = tk.StringVar()
        ttk.Label(pw_card, textvariable=self.admin_user_display, style="Head.TLabel").grid(
            row=2, column=1, sticky="w", pady=6)

        self.cur_pw_var = tk.StringVar()
        self.new_pw_var = tk.StringVar()
        self.confirm_pw_var = tk.StringVar()
        self.admin_show_pw = tk.BooleanVar(value=False)

        self.pw_entries = []
        pw_fields = [
            ("Current Password", self.cur_pw_var),
            ("New Password", self.new_pw_var),
            ("Confirm New Password", self.confirm_pw_var),
        ]
        for idx, (label, var) in enumerate(pw_fields, start=3):
            ttk.Label(pw_card, text=label, style="Panel.TLabel").grid(
                row=idx, column=0, sticky="w", pady=6, padx=(0, 12))
            e = ttk.Entry(pw_card, textvariable=var, width=26, show="*")
            e.grid(row=idx, column=1, sticky="w", pady=6)
            self.pw_entries.append(e)

        tk.Checkbutton(
            pw_card, text="Show passwords", variable=self.admin_show_pw,
            command=self._toggle_admin_pw_visibility,
            bg=PANEL, fg=TEXT, selectcolor=FIELD, activebackground=PANEL,
            activeforeground=TEXT, highlightthickness=0, bd=0, font=(FONT, 9),
        ).grid(row=6, column=1, sticky="w", pady=(4, 8))

        self.pw_msg_var = tk.StringVar()
        self.pw_msg_label = tk.Label(
            pw_card, textvariable=self.pw_msg_var, bg=PANEL, fg=SUCCESS,
            font=(FONT, 9, "bold"), anchor="w",
        )
        self.pw_msg_label.grid(row=7, column=0, columnspan=2, sticky="w", pady=(6, 8))

        ttk.Button(pw_card, text="Change Password", style="Accent.TButton",
                   command=self.change_admin_password).grid(
            row=8, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # Bottom card: Manual Time In / Time Out Override (Today)
        manual_outer, manual_card = make_card(self.admin_panel_frame, padding=16)
        manual_outer.grid(row=2, column=0, columnspan=2, sticky="ew")
        ttk.Label(manual_card, text="Manual Time In / Time Out (Today)", style="Head.TLabel").pack(
            side="left", padx=(0, 16))
        self.manual_person_var = tk.StringVar()
        self.manual_person_combo = ttk.Combobox(
            manual_card, textvariable=self.manual_person_var, width=30, state="readonly")
        self.manual_person_combo.pack(side="left", padx=(0, 10))
        ttk.Button(manual_card, text="Mark Time In", style="Accent.TButton",
                   command=self.manual_time_in).pack(side="left", padx=4)
        ttk.Button(manual_card, text="Mark Time Out",
                   command=self.manual_time_out).pack(side="left", padx=4)

        self._render_admin_state()

    def _toggle_admin_pw_visibility(self):
        ch = "" if self.admin_show_pw.get() else "*"
        for entry in self.pw_entries:
            entry.configure(show=ch)

    def _render_admin_state(self):
        if self.admin_authenticated:
            self.admin_login_frame.pack_forget()
            self.admin_panel_frame.pack(fill="both", expand=True)
            self.admin_header_var.set(f"Admin Panel — Signed in as {self.admin_username}")
            self.admin_user_display.set(self.admin_username)
            self._load_admin_fields()
        else:
            self.admin_panel_frame.pack_forget()
            self.admin_login_frame.pack(fill="both", expand=True)
            self.login_error_var.set("")

    def _load_admin_fields(self):
        cfg = self.db.get_schedule_settings()
        for key, var in self.sched_vars.items():
            var.set(cfg.get(key, ""))
        self.sched_msg_var.set("")
        self.pw_msg_var.set("")
        self._update_schedule_preview()
        self._refresh_manual_people_list()

    def _refresh_manual_people_list(self):
        people = self.db.list_persons()
        self._manual_people_map = {f"{p['full_name']} ({p['student_no']})": p["id"] for p in people}
        names = list(self._manual_people_map.keys())
        self.manual_person_combo["values"] = names
        if names and self.manual_person_var.get() not in self._manual_people_map:
            self.manual_person_var.set(names[0])
        elif not names:
            self.manual_person_var.set("")

    def _update_schedule_preview(self):
        start_str = self.sched_vars["class_start"].get().strip()
        end_str = self.sched_vars["time_out"].get().strip()
        self.time_in_12h.set(format_12h(start_str))
        self.time_out_12h.set(format_12h(end_str))
        try:
            start_dt = datetime.strptime(start_str, "%H:%M")
            end_dt = datetime.strptime(end_str, "%H:%M")
            grace = int(self.sched_vars["grace_minutes"].get().strip())
            ot_grace = int(self.sched_vars["overtime_grace_minutes"].get().strip())
            if grace < 0 or ot_grace < 0:
                raise ValueError
            late_after = (start_dt + timedelta(minutes=grace)).strftime("%H:%M")
            ot_after = (end_dt + timedelta(minutes=ot_grace)).strftime("%H:%M")
            self.rule_preview_var.set(
                f"Active Rules Preview:\n"
                f"• Present if Time In ≤ {late_after} ({format_12h(late_after)})  |  Late after {late_after}\n"
                f"• Early Out before {end_dt.strftime('%H:%M')}  |  Overtime after {ot_after} ({format_12h(ot_after)})"
            )
        except ValueError:
            self.rule_preview_var.set("Enter valid HH:MM times and non-negative grace minutes.")

    def open_admin_tab(self):
        self.notebook.select(self.admin_tab)
        if not self.admin_authenticated:
            self.login_user_entry.focus_set()

    def on_tab_changed(self, _event):
        selected = self.notebook.select()
        if selected == str(self.admin_tab) and not self.admin_authenticated:
            self.login_user_entry.focus_set()
        if self.photo is not None and selected in (str(self.live_tab), str(self.enroll_tab)):
            target = self.enroll_video if selected == str(self.enroll_tab) else self.video
            target.configure(image=self.photo, text="")

    def admin_login(self):
        username = self.login_user_var.get().strip()
        password = self.login_pass_var.get()
        if self.db.verify_admin(username, password):
            self.admin_authenticated = True
            self.admin_username = username
            self.login_pass_var.set("")
            self.login_error_var.set("")
            self._render_admin_state()
            self.status.set(f"Admin signed in as {username}")
        else:
            self.login_error_var.set("Invalid username or password.")
            self.login_pass_var.set("")
            self.login_pass_entry.focus_set()

    def admin_logout(self):
        self.admin_authenticated = False
        self.admin_username = ""
        self.cur_pw_var.set("")
        self.new_pw_var.set("")
        self.confirm_pw_var.set("")
        self._render_admin_state()
        self.status.set("Admin locked")

    def save_admin_schedule(self):
        if not self.admin_authenticated:
            return
        start_raw = self.sched_vars["class_start"].get().strip()
        end_raw = self.sched_vars["time_out"].get().strip()
        grace_raw = self.sched_vars["grace_minutes"].get().strip()
        ot_grace_raw = self.sched_vars["overtime_grace_minutes"].get().strip()
        cooldown_raw = self.sched_vars["checkout_cooldown_seconds"].get().strip()
        tol_raw = self.sched_vars["tolerance"].get().strip()

        try:
            start_dt = datetime.strptime(start_raw, "%H:%M")
            end_dt = datetime.strptime(end_raw, "%H:%M")
            grace_val = int(grace_raw)
            ot_grace_val = int(ot_grace_raw)
            cooldown_val = int(cooldown_raw)
            tol_val = float(tol_raw)
            if grace_val < 0 or ot_grace_val < 0 or cooldown_val < 0 or not (0.2 <= tol_val <= 0.8):
                raise ValueError("Range error")
        except ValueError:
            self.sched_msg_label.configure(fg=ERR_TEXT)
            self.sched_msg_var.set(
                "Invalid input: use HH:MM for times, integers ≥ 0 for grace/cooldown, and 0.2–0.8 for tolerance."
            )
            return

        if end_dt <= start_dt:
            self.sched_msg_label.configure(fg=ERR_TEXT)
            self.sched_msg_var.set("Time Out must be later than Time In.")
            return

        updates = {
            "class_start": start_dt.strftime("%H:%M"),
            "time_out": end_dt.strftime("%H:%M"),
            "grace_minutes": str(grace_val),
            "overtime_grace_minutes": str(ot_grace_val),
            "checkout_cooldown_seconds": str(cooldown_val),
            "tolerance": str(tol_val),
        }
        for key, value in updates.items():
            self.db.set_setting(key, value)
            self.sched_vars[key].set(value)

        self.recognizer.tolerance = tol_val
        self.refresh_schedule_banner()
        self.sched_msg_label.configure(fg=SUCCESS)
        self.sched_msg_var.set("Schedule and attendance settings saved.")
        self.status.set("Admin schedule updated")

    def change_admin_password(self):
        if not self.admin_authenticated:
            return
        cur_pw = self.cur_pw_var.get()
        new_pw = self.new_pw_var.get()
        confirm_pw = self.confirm_pw_var.get()

        if new_pw != confirm_pw:
            self.pw_msg_label.configure(fg=ERR_TEXT)
            self.pw_msg_var.set("New password and confirmation do not match.")
            return

        ok, msg = self.db.change_admin_password(self.admin_username, cur_pw, new_pw)
        if ok:
            self.cur_pw_var.set("")
            self.new_pw_var.set("")
            self.confirm_pw_var.set("")
            self.pw_msg_label.configure(fg=SUCCESS)
            self.pw_msg_var.set(msg)
            self.status.set("Admin password changed")
        else:
            self.pw_msg_label.configure(fg=ERR_TEXT)
            self.pw_msg_var.set(msg)

    def manual_time_in(self):
        if not self.admin_authenticated:
            return
        label = self.manual_person_var.get()
        pid = getattr(self, "_manual_people_map", {}).get(label)
        if not pid:
            messagebox.showinfo("Select person", "No person selected.")
            return
        res = self.db.mark_time_in(pid)
        if res is None:
            messagebox.showinfo("Already Timed In", f"{label} has already timed in today.")
            return
        if self.worker:
            self.worker.refresh_marked()
        self.refresh_today()
        self.refresh_records()
        self.status.set(f"Manual Time In recorded for {label} ({res['status']})")

    def manual_time_out(self):
        if not self.admin_authenticated:
            return
        label = self.manual_person_var.get()
        pid = getattr(self, "_manual_people_map", {}).get(label)
        if not pid:
            messagebox.showinfo("Select person", "No person selected.")
            return
        res = self.db.mark_time_out(pid)
        if res is None:
            messagebox.showinfo(
                "Cannot Time Out",
                f"{label} must have a Time In today and not already be Timed Out.",
            )
            return
        if self.worker:
            self.worker.refresh_marked()
        self.refresh_today()
        self.refresh_records()
        self.status.set(f"Manual Time Out recorded for {label} ({res['out_status']})")

    # Scan Mode & Schedule Banner

    def on_scan_mode_changed(self, _event=None):
        mode = self.scan_mode_var.get()
        if self.worker:
            self.worker.set_scan_mode(mode)
        self.status.set(f"Scan mode set to {mode}")

    def refresh_schedule_banner(self):
        cfg = self.db.get_schedule_settings()
        try:
            start_dt = datetime.strptime(cfg["class_start"], "%H:%M")
            end_dt = datetime.strptime(cfg["time_out"], "%H:%M")
            late_dt = start_dt + timedelta(minutes=int(cfg["grace_minutes"]))
            ot_dt = end_dt + timedelta(minutes=int(cfg["overtime_grace_minutes"]))
            self.schedule_banner.set(
                f"In: {cfg['class_start']} (Late > {late_dt.strftime('%H:%M')})  •  "
                f"Out: {cfg['time_out']} (OT > {ot_dt.strftime('%H:%M')})"
            )
        except ValueError:
            self.schedule_banner.set(f"In: {cfg['class_start']}  •  Out: {cfg['time_out']}")

    # Refresh

    def update_stats(self):
        people = self.db.list_persons()
        photos = sum(p["photos"] for p in people)
        report = self.db.get_daily_report(datetime.now().strftime("%Y-%m-%d"))
        timed_in = sum(1 for r in report if r["status"] != "Absent")
        late = sum(1 for r in report if r["status"] == "Late")
        timed_out = sum(1 for r in report if r["time_out"])
        overtime = sum(1 for r in report if r["overtime_minutes"] > 0)

        self.stat_in_var.set(str(timed_in))
        self.stat_late_var.set(str(late))
        self.stat_out_var.set(str(timed_out))
        self.stat_ot_var.set(str(overtime))
        self.stats.set(f"Enrolled: {len(people)} people ({photos} photos)")

    def refresh_people(self):
        self.people_tree.delete(*self.people_tree.get_children())
        if hasattr(self, "enroll_tree"):
            self.enroll_tree.delete(*self.enroll_tree.get_children())
        for row in self.db.list_persons():
            self.people_tree.insert("", "end", iid=str(row["id"]), values=(
                row["student_no"], row["full_name"], row["section"], row["photos"]))
            if hasattr(self, "enroll_tree"):
                self.enroll_tree.insert("", "end", values=(
                    row["full_name"], row["student_no"], row["photos"]))
        if hasattr(self, "manual_person_combo"):
            self._refresh_manual_people_list()
        self.update_stats()

    @staticmethod
    def _overtime_cell(row):
        if row["overtime_minutes"] > 0:
            return f"OT {format_duration(row['overtime_minutes'])}"
        if row["time_out"]:
            return row["out_status"] or "On Time"
        return ""

    @staticmethod
    def _today_status_cell(row):
        if row["late_minutes"] > 0:
            return f"Late ({format_duration(row['late_minutes'])})"
        return row["status"]

    def refresh_today(self):
        today = datetime.now().strftime("%Y-%m-%d")
        report = self.db.get_daily_report(today)
        marked = sorted((r for r in report if r["status"] != "Absent"),
                        key=lambda r: r["time_out"] or r["time_in"], reverse=True)
        self.today_tree.delete(*self.today_tree.get_children())
        for row in marked:
            tag = "Overtime" if row["overtime_minutes"] > 0 else row["status"]
            self.today_tree.insert("", "end", tags=(tag,), values=(
                row["full_name"],
                row["time_in"] or "",
                row["time_out"] or "",
                self._today_status_cell(row),
                self._overtime_cell(row),
            ))
        self.today_title.set(f"Today's Attendance ({today})")
        self.update_stats()

    def refresh_records(self):
        date = self.date_var.get().strip()
        try:
            datetime.strptime(date, "%Y-%m-%d")
        except ValueError:
            messagebox.showerror("Invalid date", "Use the format YYYY-MM-DD.")
            return
        counts = {"Present": 0, "Late": 0, "Absent": 0, "Overtime": 0}
        self.records_tree.delete(*self.records_tree.get_children())
        for row in self.db.get_daily_report(date):
            counts[row["status"]] += 1
            if row["overtime_minutes"] > 0:
                counts["Overtime"] += 1
            tag = "Overtime" if row["overtime_minutes"] > 0 else row["status"]
            self.records_tree.insert("", "end", tags=(tag,), values=(
                row["student_no"],
                row["full_name"],
                row["section"],
                row["time_in"] or "",
                row["time_out"] or "",
                row["status"],
                format_duration(row["late_minutes"]),
                row["out_status"] or "",
                format_duration(row["overtime_minutes"]),
            ))
        self.summary.set(
            f"Present {counts['Present']}   Late {counts['Late']}   "
            f"Overtime {counts['Overtime']}   Absent {counts['Absent']}"
        )

    def show_today(self):
        self.date_var.set(datetime.now().strftime("%Y-%m-%d"))
        self.refresh_records()

    def reload_references(self):
        self.recognizer.load_from_db(self.db)
        if self.worker:
            self.worker.refresh_marked()
        self.refresh_people()
        self.refresh_today()
        self.refresh_records()
        self.status.set("Faces reloaded")

    def run_busy(self, message, task):
        self.config(cursor="watch")
        self.status.set(message)
        self.update_idletasks()
        try:
            return task()
        finally:
            self.config(cursor="")

    # Enroll panel

    def enroll_name(self):
        name = self.name_var.get().strip()
        if not name:
            messagebox.showinfo("Name needed", "Type the full name first.")
            return None
        return name

    def capture_from_camera(self):
        name = self.enroll_name()
        if name is None:
            return
        worker = self.worker
        frame = None if not worker else worker.snapshot()
        if frame is None:
            messagebox.showinfo("Camera is off",
                                "Start the camera, face it, then capture.")
            return
        person_id = self.run_busy(
            "Checking the photo...",
            lambda: add_frame(self.db, name, frame, REFERENCE_DIR))
        if person_id is None:
            self.status.set("No photo saved")
            messagebox.showwarning(
                "No photo saved", "The photo needs exactly one face. Move closer and try again.")
            return
        self.reload_references()
        count = self.db.count_samples(person_id)
        self.status.set(f"Saved photo {count} for {name}. Take 3 to 5 at different angles.")

    def upload_photos(self):
        name = self.enroll_name()
        if name is None:
            return
        paths = filedialog.askopenfilenames(
            title="Select photos", filetypes=[("Images", "*.jpg *.jpeg *.png")])
        if not paths:
            return
        added, skipped = self.run_busy(
            "Encoding photos...",
            lambda: add_photos(self.db, name, paths, REFERENCE_DIR))
        self.reload_references()
        if added:
            self.name_var.set("")
        self.status.set(f"Added {added} photo(s) for {name}")
        if skipped:
            messagebox.showinfo(
                "Photos", f"Added {added}. Skipped {skipped}. Each photo needs exactly one face.")

    # People actions

    def selected_person(self):
        selection = self.people_tree.selection()
        if not selection:
            messagebox.showinfo("Select a person", "Select a person in the table first.")
            return None
        return self.db.get_person(int(selection[0]))

    def add_person(self):
        dialog = PersonDialog(self, "Add Person")
        if not dialog.result:
            return
        try:
            self.db.add_person(**dialog.result)
        except sqlite3.IntegrityError:
            messagebox.showerror("Duplicate", "That student number already exists.")
            return
        self.refresh_people()
        self.refresh_today()
        self.refresh_records()
        self.status.set("Person added. Add photos so the system can recognize them.")

    def edit_person(self):
        person = self.selected_person()
        if person is None:
            return
        dialog = PersonDialog(self, "Edit Person", person["student_no"],
                              person["full_name"], person["section"])
        if not dialog.result:
            return
        try:
            self.db.update_person(person["id"], **dialog.result)
        except sqlite3.IntegrityError:
            messagebox.showerror("Duplicate", "That student number already exists.")
            return
        self.db.sync_excel()
        self.reload_references()

    def delete_person(self):
        person = self.selected_person()
        if person is None:
            return
        if not messagebox.askyesno(
                "Delete person",
                f"Delete {person['full_name']} and all their attendance records?"):
            return
        self.db.delete_person(person["id"])
        self.db.sync_excel()
        self.reload_references()

    def add_photos_to_person(self):
        person = self.selected_person()
        if person is None:
            return
        paths = filedialog.askopenfilenames(
            title="Select photos", filetypes=[("Images", "*.jpg *.jpeg *.png")])
        if not paths:
            return
        added, skipped = self.run_busy(
            "Encoding photos...",
            lambda: add_photos(self.db, person["full_name"], paths, REFERENCE_DIR,
                               person_id=person["id"]))
        self.reload_references()
        messagebox.showinfo(
            "Photos", f"Added {added}. Skipped {skipped}. Each photo needs exactly one face.")

    def import_folder(self):
        people, photos, skipped = self.run_busy(
            "Importing the reference folder...",
            lambda: import_reference_folder(self.db, REFERENCE_DIR))
        self.reload_references()
        messagebox.showinfo(
            "Import finished",
            f"People added: {people}\nPhotos added: {photos}\nSkipped: {skipped}")

    # Excel / Export

    def open_excel_database(self):
        self.db.sync_excel()
        if os.path.exists(EXCEL_PATH):
            open_path(EXCEL_PATH)
        else:
            open_path(os.path.dirname(EXCEL_PATH))

    def _validated_date(self):
        date = self.date_var.get().strip()
        try:
            datetime.strptime(date, "%Y-%m-%d")
            return date
        except ValueError:
            messagebox.showerror("Invalid date", "Use the format YYYY-MM-DD.")
            return None

    def export_records_excel(self):
        date = self._validated_date()
        if not date:
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile=f"attendance_{date}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")])
        if not path:
            return
        try:
            self.db.export_excel(date, path)
            self.status.set(f"Exported {path}")
        except PermissionError:
            messagebox.showerror("File in use", f"Close {os.path.basename(path)} in Excel and try again.")

    def export_records_csv(self):
        date = self._validated_date()
        if not date:
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv", initialfile=f"attendance_{date}.csv",
            filetypes=[("CSV file", "*.csv")])
        if not path:
            return
        self.db.export_csv(date, path)
        self.status.set(f"Exported {path}")

    # Camera

    def set_camera_button(self, running):
        if running:
            self.camera_button.configure(text="Stop Camera", style="Danger.TButton")
        else:
            self.camera_button.configure(text="Start Camera", style="Accent.TButton")

    def toggle_camera(self):
        if self.worker:
            self.stop_camera()
        else:
            self.start_camera()

    def restart_camera(self):
        if self.worker:
            self.stop_camera()
        self.start_camera()

    def start_camera(self):
        if self.worker:
            return
        self.last_frame_no = -1
        self.worker = CameraWorker(
            self.recognizer, self.db, int(self.camera_var.get()),
            scan_mode=self.scan_mode_var.get(),
        )
        self.worker.start()
        self.video.configure(text="Starting camera...")
        self.enroll_video.configure(text="Starting camera...")
        self.set_camera_button(True)
        self.status.set("Camera on")

    def stop_camera(self):
        if self.worker:
            self.worker.stop()
            self.worker.join(timeout=3)
            self.worker = None
        self.video.configure(image="", text="Camera is off")
        self.enroll_video.configure(image="", text="Camera is off")
        self.photo = None
        self.set_camera_button(False)
        self.status.set("Camera off")

    def poll(self):
        worker = self.worker
        if worker:
            if worker.error:
                error = worker.error
                self.stop_camera()
                self.status.set(error.splitlines()[0])
            else:
                if worker.frame is not None and worker.frame_no != self.last_frame_no:
                    self.last_frame_no = worker.frame_no
                    self.photo = ImageTk.PhotoImage(Image.fromarray(worker.frame))
                    selected = self.notebook.select()
                    if selected == str(self.enroll_tab):
                        self.enroll_video.configure(image=self.photo, text="")
                    else:
                        self.video.configure(image=self.photo, text="")
                self.drain_events(worker)
        self.after(30, self.poll)

    def drain_events(self, worker):
        changed = False
        excel_err = ""
        while True:
            try:
                name, action, detail, mins, err = worker.events.get_nowait()
            except queue.Empty:
                break
            extra = ""
            if mins > 0:
                extra = f" ({format_duration(mins)} {'late' if action == 'Time In' else 'OT'})"
            self.status.set(f"{name} {action}: {detail}{extra}")
            if err:
                excel_err = err
            changed = True
        if excel_err:
            self.status.set(excel_err)
        if changed:
            self.refresh_today()
            if self.date_var.get().strip() == datetime.now().strftime("%Y-%m-%d"):
                self.refresh_records()

    def on_close(self):
        self.stop_camera()
        self.destroy()


def _set_topmost(app, value):
    try:
        app.attributes("-topmost", value)
    except tk.TclError:
        pass


def main():
    if not sys.platform.startswith("win") and sys.platform != "darwin":
        if not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"):
            print(
                "No graphical display detected (DISPLAY/WAYLAND_DISPLAY not set). "
                "Run inside a desktop session or use main.py.",
                file=sys.stderr,
            )
            sys.exit(1)
    app = App()
    app.deiconify()
    app.lift()
    _set_topmost(app, True)
    app.after(250, lambda: _set_topmost(app, False))
    app.mainloop()


if __name__ == "__main__":
    main()
