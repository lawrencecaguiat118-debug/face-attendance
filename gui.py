import os
import queue
import sqlite3
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import cv2
from PIL import Image, ImageTk

from camera import list_camera_indices, open_camera
from database import Database
from importer import add_frame, add_photos, import_reference_folder
from recognizer import FaceRecognizer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REFERENCE_DIR = os.path.join(BASE_DIR, "face_reference")
DB_PATH = os.path.join(BASE_DIR, "attendance.db")
EXCEL_PATH = os.path.join(BASE_DIR, "attendance", "attendance.xlsx")
CAMERA_INDEX = 0
PROCESS_EVERY_N_FRAMES = 2
CONFIRM_FRAMES = 3
VIDEO_SIZE = (640, 480)

BG = "#0a1120"
PANEL = "#101a2e"
FIELD = "#1e293b"
BTN = "#2b3a52"
BTN_HOVER = "#3a4d6b"
ACCENT = "#0369a1"
ACCENT_HOVER = "#075985"
DANGER = "#dc2626"
DANGER_HOVER = "#b91c1c"
TEXT = "#e5e7eb"
MUTED = "#94a3b8"
LINK = "#38bdf8"
FONT = "Segoe UI" if sys.platform.startswith("win") else (
    "Helvetica Neue" if sys.platform == "darwin" else "Noto Sans"
)

GREEN = (0, 200, 0)
ORANGE = (0, 200, 255)
RED = (0, 0, 255)


def apply_theme(root):
    root.configure(bg=BG)
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=BG, foreground=TEXT, fieldbackground=FIELD, font=(FONT, 10))

    style.configure("Panel.TFrame", background=PANEL)
    style.configure("TLabel", background=BG, foreground=TEXT)
    style.configure("Panel.TLabel", background=PANEL, foreground=TEXT)
    style.configure("Title.TLabel", background=BG, foreground="#ffffff", font=(FONT, 18, "bold"))
    style.configure("Stat.TLabel", background=BG, foreground=LINK, font=(FONT, 11, "bold"))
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
                    bordercolor=BTN, lightcolor=FIELD, darkcolor=FIELD, padding=6)
    style.configure("TCombobox", fieldbackground=FIELD, background=BTN, foreground=TEXT,
                    arrowcolor=TEXT, bordercolor=BTN, lightcolor=FIELD, darkcolor=FIELD)
    style.map("TCombobox", fieldbackground=[("readonly", FIELD)],
              foreground=[("readonly", TEXT)], background=[("readonly", BTN)])
    root.option_add("*TCombobox*Listbox.background", FIELD)
    root.option_add("*TCombobox*Listbox.foreground", TEXT)
    root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)

    style.configure("Treeview", background=FIELD, fieldbackground=FIELD, foreground=TEXT,
                    rowheight=30, borderwidth=0, bordercolor=PANEL, lightcolor=PANEL,
                    darkcolor=PANEL, font=(FONT, 10))
    style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#ffffff")])
    style.configure("Treeview.Heading", background=BTN, foreground=TEXT, relief="flat",
                    padding=6, font=(FONT, 10, "bold"))
    style.map("Treeview.Heading", background=[("active", BTN_HOVER)])
    style.configure("Vertical.TScrollbar", background=BTN, troughcolor=PANEL,
                    bordercolor=PANEL, lightcolor=BTN, darkcolor=BTN, arrowcolor=TEXT)
    style.map("Vertical.TScrollbar", background=[("active", BTN_HOVER)])

    style.configure("TNotebook", background=BG, borderwidth=0, bordercolor=BG,
                    lightcolor=BG, darkcolor=BG)
    style.configure("TNotebook.Tab", background=PANEL, foreground=MUTED, padding=(20, 9),
                    bordercolor=BG, lightcolor=PANEL, darkcolor=PANEL, font=(FONT, 10, "bold"))
    style.map("TNotebook.Tab", background=[("selected", ACCENT)],
              foreground=[("selected", "#ffffff")])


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
    """Reads the camera, recognizes faces, and writes attendance to SQLite + Excel."""

    def __init__(self, recognizer, db, camera_index):
        super().__init__(daemon=True)
        self.recognizer = recognizer
        self.db = db
        self.camera_index = camera_index
        self.frame = None
        self.raw = None
        self.frame_no = 0
        self.events = queue.Queue()
        self.error = None
        self._halt = threading.Event()
        self._raw_lock = threading.Lock()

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

    def _load_marked_for(self, date_str):
        marked = {}
        for row in self.db.get_daily_report(date_str):
            if row["status"] != "Absent":
                marked[row["id"]] = row["status"]
        return marked

    def _loop(self, cap):
        streaks = {}
        results = []
        marked = {}
        marked_date = ""
        count = 0

        while not self._halt.is_set():
            ok, frame = cap.read()
            if not ok or frame is None or frame.size == 0:
                raise RuntimeError("no frame from the camera")
            with self._raw_lock:
                self.raw = frame.copy()

            today = datetime.now().strftime("%Y-%m-%d")
            if today != marked_date:
                marked = self._load_marked_for(today)
                marked_date = today

            if count % PROCESS_EVERY_N_FRAMES == 0:
                results = self.recognizer.identify_detailed(frame)
                seen = {r[0]: r for r in results if r[0] is not None}
                streaks = {pid: streaks.get(pid, 0) + 1 for pid in seen}
                for pid, n in streaks.items():
                    if n >= CONFIRM_FRAMES and pid not in marked:
                        _, name, _, distance = seen[pid]
                        status = self.db.mark_attendance(pid, distance)
                        if status:
                            marked[pid] = status
                            self.events.put((name, status, self.db.last_excel_error))
                        else:
                            marked[pid] = "Present"
            count += 1

            for pid, name, box, _ in results:
                self._draw(frame, name, box, marked.get(pid), pid is None)

            frame = cv2.resize(frame, VIDEO_SIZE)
            self.frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            self.frame_no += 1

    @staticmethod
    def _draw(frame, name, box, marked_status, unknown):
        top, right, bottom, left = box
        if unknown:
            color, label = RED, "Unknown"
        elif marked_status:
            color, label = GREEN, f"{name} - {marked_status}"
        else:
            color, label = ORANGE, name
        cv2.rectangle(frame, (left, top), (right, bottom), color, 2)
        label_top = max(0, bottom - 28)
        cv2.rectangle(frame, (left, label_top), (right, bottom), color, cv2.FILLED)
        cv2.putText(frame, label, (left + 6, max(16, bottom - 8)),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.6, (255, 255, 255), 1)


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
    for tag, color in (("Present", "#4ade80"), ("Late", "#fbbf24"), ("Absent", "#f87171")):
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


class SettingsDialog(tk.Toplevel):
    def __init__(self, parent, db):
        super().__init__(parent, bg=BG)
        self.title("Attendance Settings")
        self.resizable(False, False)
        self.transient(parent)
        self.result = None
        self.vars = {}

        fields = [
            ("class_start", "Class Start (HH:MM)", db.get_setting("class_start", "08:00")),
            ("grace_minutes", "Grace Minutes", db.get_setting("grace_minutes", "15")),
            ("tolerance", "Match Tolerance (0.2–0.8)", db.get_setting("tolerance", "0.5")),
        ]
        for row, (key, label, value) in enumerate(fields):
            ttk.Label(self, text=label).grid(row=row, column=0, sticky="w", padx=16, pady=8)
            var = tk.StringVar(value=value)
            self.vars[key] = var
            ttk.Entry(self, textvariable=var, width=20).grid(row=row, column=1, padx=16, pady=8)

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
        start = self.vars["class_start"].get().strip()
        grace = self.vars["grace_minutes"].get().strip()
        tol = self.vars["tolerance"].get().strip()
        try:
            datetime.strptime(start, "%H:%M")
            grace_val = int(grace)
            tol_val = float(tol)
            if grace_val < 0 or not (0.2 <= tol_val <= 0.8):
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid settings",
                "Use HH:MM for Class Start, non-negative integer for Grace Minutes, and 0.2–0.8 for Tolerance.",
                parent=self,
            )
            return
        self.result = {
            "class_start": start,
            "grace_minutes": str(grace_val),
            "tolerance": str(tol_val),
        }
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Face Attendance")
        self.geometry("1280x780")
        self.minsize(1100, 700)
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
        self.name_var = tk.StringVar()
        self.camera_var = tk.StringVar(value=str(CAMERA_INDEX))
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.today_title = tk.StringVar()

        self.build_menu()
        self.build_header()
        ttk.Label(self, textvariable=self.status, style="Dim.TLabel", anchor="w",
                  padding=(20, 6)).pack(side="bottom", fill="x")
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=20, pady=(0, 4))

        self.live_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.people_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.records_tab = ttk.Frame(self.notebook, padding=(0, 12, 0, 0))
        self.notebook.add(self.live_tab, text="Live Attendance")
        self.notebook.add(self.people_tab, text="People")
        self.notebook.add(self.records_tab, text="Records")

        self.build_live()
        self.build_people()
        self.build_records()
        self.refresh_people()
        self.refresh_today()
        self.refresh_records()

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
        file_menu.add_command(label="Settings...", command=self.open_settings)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.on_close)
        menubar.add_cascade(label="File", menu=file_menu)
        self.config(menu=menubar)

    def build_header(self):
        header = ttk.Frame(self, padding=(20, 16, 20, 12))
        header.pack(fill="x")
        ttk.Label(header, text="Face Attendance", style="Title.TLabel").pack(side="left")
        ttk.Label(header, textvariable=self.stats, style="Stat.TLabel").pack(side="left", padx=24)
        self.camera_button = ttk.Button(header, text="Start Camera", style="Accent.TButton",
                                        command=self.toggle_camera)
        self.camera_button.pack(side="right")
        cam_combo = ttk.Combobox(header, textvariable=self.camera_var,
                                 values=list_camera_indices(), width=3, state="readonly")
        cam_combo.bind("<<ComboboxSelected>>", lambda _e: self.restart_camera())
        cam_combo.pack(side="right", padx=(0, 12))
        ttk.Label(header, text="Camera:", style="Dim.TLabel").pack(side="right", padx=(0, 8))

    def build_live(self):
        self.live_tab.columnconfigure(0, weight=3)
        self.live_tab.columnconfigure(1, weight=2)
        self.live_tab.rowconfigure(0, weight=1)

        left = ttk.Frame(self.live_tab, style="Panel.TFrame", padding=12)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        holder = tk.Frame(left, width=VIDEO_SIZE[0], height=VIDEO_SIZE[1], bg="#050a14")
        holder.pack(expand=True)
        holder.pack_propagate(False)
        self.video = tk.Label(holder, text="Camera is off", fg=MUTED, bg="#050a14",
                              font=(FONT, 11))
        self.video.pack(fill="both", expand=True)

        right = ttk.Frame(self.live_tab)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)

        enroll = ttk.Frame(right, style="Panel.TFrame", padding=18)
        enroll.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        enroll.columnconfigure(0, weight=1)
        enroll.columnconfigure(1, weight=1)
        ttk.Label(enroll, text="Enroll Person", style="Head.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(enroll, text="Full Name (take 3-5 photos at different angles)",
                  style="PanelDim.TLabel").grid(row=1, column=0, columnspan=2, sticky="w",
                                                pady=(8, 6))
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

        card = ttk.Frame(right, style="Panel.TFrame", padding=18)
        card.grid(row=1, column=0, sticky="nsew")
        bar = ttk.Frame(card, style="Panel.TFrame")
        bar.pack(fill="x", pady=(0, 12))
        ttk.Label(bar, textvariable=self.today_title, style="Head.TLabel").pack(side="left")
        ttk.Button(bar, text="Open Excel", command=self.open_excel_database).pack(side="right")
        ttk.Button(bar, text="Refresh", command=self.refresh_today).pack(side="right", padx=8)
        frame, self.today_tree = make_table(card, [("Name", 220), ("Time", 90), ("Status", 80)])
        frame.pack(fill="both", expand=True)

    def build_people(self):
        bar = ttk.Frame(self.people_tab)
        bar.pack(fill="x", pady=(0, 12))
        actions = [("Add Person", self.add_person, "Accent.TButton"),
                   ("Edit", self.edit_person, "TButton"),
                   ("Delete", self.delete_person, "TButton"),
                   ("Add Photos", self.add_photos_to_person, "TButton"),
                   ("Import Reference Folder", self.import_folder, "TButton")]
        for text, command, style in actions:
            ttk.Button(bar, text=text, command=command, style=style).pack(side="left", padx=(0, 8))
        frame, self.people_tree = make_table(
            self.people_tab,
            [("Student No.", 140), ("Full Name", 300), ("Section", 140), ("Photos", 80)])
        frame.pack(fill="both", expand=True)

    def build_records(self):
        bar = ttk.Frame(self.records_tab)
        bar.pack(fill="x", pady=(0, 12))
        ttk.Label(bar, text="Date (YYYY-MM-DD)").pack(side="left")
        ttk.Entry(bar, textvariable=self.date_var, width=12).pack(side="left", padx=8)
        ttk.Button(bar, text="Show", style="Accent.TButton",
                   command=self.refresh_records).pack(side="left")
        ttk.Button(bar, text="Today", command=self.show_today).pack(side="left", padx=8)
        ttk.Button(bar, text="Open Excel", command=self.open_excel_database).pack(side="left")
        ttk.Button(bar, text="Export Excel", command=self.export_records_excel).pack(side="left", padx=8)
        ttk.Button(bar, text="Export CSV", command=self.export_records_csv).pack(side="left")
        self.summary = tk.StringVar()
        ttk.Label(bar, textvariable=self.summary, style="Stat.TLabel").pack(side="right")

        frame, self.records_tree = make_table(
            self.records_tab,
            [("Student No.", 140), ("Full Name", 300), ("Section", 140),
             ("Time In", 110), ("Status", 100)])
        frame.pack(fill="both", expand=True)

    # Refresh

    def update_stats(self):
        people = self.db.list_persons()
        photos = sum(p["photos"] for p in people)
        report = self.db.get_daily_report(datetime.now().strftime("%Y-%m-%d"))
        present = sum(1 for r in report if r["status"] != "Absent")
        self.stats.set(
            f"Present today: {present}  |  Enrolled: {len(people)} people ({photos} photos)")

    def refresh_people(self):
        self.people_tree.delete(*self.people_tree.get_children())
        for row in self.db.list_persons():
            self.people_tree.insert("", "end", iid=str(row["id"]), values=(
                row["student_no"], row["full_name"], row["section"], row["photos"]))
        self.update_stats()

    def refresh_today(self):
        today = datetime.now().strftime("%Y-%m-%d")
        report = self.db.get_daily_report(today)
        marked = sorted((r for r in report if r["status"] != "Absent"),
                        key=lambda r: r["time_in"], reverse=True)
        self.today_tree.delete(*self.today_tree.get_children())
        for row in marked:
            self.today_tree.insert("", "end", tags=(row["status"],), values=(
                row["full_name"], row["time_in"], row["status"]))
        self.today_title.set(f"Today's Attendance ({today})")
        self.update_stats()

    def refresh_records(self):
        date = self.date_var.get().strip()
        try:
            datetime.strptime(date, "%Y-%m-%d")
        except ValueError:
            messagebox.showerror("Invalid date", "Use the format YYYY-MM-DD.")
            return
        counts = {"Present": 0, "Late": 0, "Absent": 0}
        self.records_tree.delete(*self.records_tree.get_children())
        for row in self.db.get_daily_report(date):
            counts[row["status"]] += 1
            self.records_tree.insert("", "end", tags=(row["status"],), values=(
                row["student_no"], row["full_name"], row["section"],
                row["time_in"] or "", row["status"]))
        self.summary.set(
            f"Present {counts['Present']}   Late {counts['Late']}   Absent {counts['Absent']}")

    def show_today(self):
        self.date_var.set(datetime.now().strftime("%Y-%m-%d"))
        self.refresh_records()

    def reload_references(self):
        self.recognizer.load_from_db(self.db)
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

    # Excel / Settings / Export

    def open_excel_database(self):
        self.db.sync_excel()
        if os.path.exists(EXCEL_PATH):
            open_path(EXCEL_PATH)
        else:
            open_path(os.path.dirname(EXCEL_PATH))

    def open_settings(self):
        dialog = SettingsDialog(self, self.db)
        if not dialog.result:
            return
        for key, value in dialog.result.items():
            self.db.set_setting(key, value)
        self.recognizer.tolerance = float(dialog.result["tolerance"])
        self.status.set("Settings saved")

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
        self.worker = CameraWorker(self.recognizer, self.db, int(self.camera_var.get()))
        self.worker.start()
        self.video.configure(text="Starting camera...")
        self.set_camera_button(True)
        self.status.set("Camera on")

    def stop_camera(self):
        if self.worker:
            self.worker.stop()
            self.worker.join(timeout=3)
            self.worker = None
        self.video.configure(image="", text="Camera is off")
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
                    self.video.configure(image=self.photo, text="")
                self.drain_events(worker)
        self.after(30, self.poll)

    def drain_events(self, worker):
        changed = False
        excel_err = ""
        while True:
            try:
                name, status, err = worker.events.get_nowait()
            except queue.Empty:
                break
            self.status.set(f"{name} marked {status}")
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
