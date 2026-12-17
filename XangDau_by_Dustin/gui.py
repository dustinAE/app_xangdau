"""Vietnamese desktop UI for xăng dầu by dustin."""
from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

from engine import InputError, LABELS, WordTemplate, app_values, export_batch, read_sheet, sheet_names, validate_row

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
RESOURCES = Path(getattr(sys, "_MEIPASS", APP_DIR))
TEMPLATES = APP_DIR / "templates" if (APP_DIR / "templates").is_dir() else RESOURCES / "templates"
GREEN = "#087F65"
DARK = "#102E2A"
INK = "#193D35"
MUTED = "#70817C"
BG = "#F3F6F4"
LINE = "#DFE8E2"


def open_path(path: str | Path):
    path = str(Path(path).resolve())
    if sys.platform == "win32":
        os.startfile(path)
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path],
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def signature(path: str):
    stat = Path(path).stat()
    return str(Path(path).resolve()), stat.st_mtime_ns, stat.st_size


class App(ctk.CTk):
    def __init__(self):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("green")
        super().__init__()
        self.title("xăng dầu by dustin | Excel → Word")
        self.geometry("1440x930")
        self.minsize(1120, 760)
        self.configure(fg_color=BG)
        self.state_dir = APP_DIR / ".state"
        self.settings = self.read_json("settings.json", {})
        self.history = self.read_json("history.json", [])
        self.events = queue.Queue()
        self.cancel_event = threading.Event()
        self.busy = False
        self.exporting = False
        self.data = None
        self.template = None
        self.errors = {}
        self.inputs = []
        self.temp_dir = tempfile.TemporaryDirectory(prefix="xangdau_preview_")
        self.last_folder = self.history[0]["folder"] if self.history else ""
        self.font_family = "Segoe UI" if sys.platform == "win32" else "DejaVu Sans"
        self.excel = tk.StringVar(value=self.saved_path("excel", TEMPLATES / "Book1.xlsx"))
        self.word = tk.StringVar(value=self.saved_path("word", TEMPLATES / "Lenh_dieu_phuong_tien_Mau06.docx"))
        self.output = tk.StringVar(value=self.saved_path("output", APP_DIR / "output", directory=True))
        self.sheet = tk.StringVar(value=self.settings.get("sheet", "Sheet1"))
        self.header = tk.StringVar(value=str(self.settings.get("header", 1)))
        self.mode = tk.StringVar(value="Tất cả dữ liệu")
        self.start = tk.StringVar(value="2")
        self.end = tk.StringVar(value="2")
        self.prefix = tk.StringVar(value=self.settings.get("prefix", "Lenh_dieu_xe"))
        self.skip_bad = tk.BooleanVar(value=False)
        # Unchecked fills @typesep with PTP (phó trưởng phòng); checked fills TP (trưởng phòng).
        self.head_of_department = tk.BooleanVar(value=False)
        self.search = tk.StringVar()
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.make_sidebar()
        self.workspace = ctk.CTkFrame(self, fg_color=BG, corner_radius=0)
        self.workspace.grid(row=0, column=1, sticky="nsew", padx=28, pady=24)
        self.workspace.grid_columnconfigure(0, weight=1)
        self.workspace.grid_rowconfigure(2, weight=1)
        self.make_header()
        self.make_stats()
        self.make_body()
        self.make_footer()
        for var in (self.start, self.end):
            var.trace_add("write", lambda *_: self.refresh_selection())
        self.search.trace_add("write", lambda *_: self.refresh_table())
        self.protocol("WM_DELETE_WINDOW", self.close_app)
        self.after(120, self.poll)
        self.after(300, self.load)

    def font(self, size=13, weight="normal"):
        return ctk.CTkFont(family=self.font_family, size=size, weight=weight)

    def read_json(self, name, default):
        try:
            value = json.loads((self.state_dir / name).read_text(encoding="utf-8"))
            return value if isinstance(value, type(default)) else default
        except (OSError, ValueError):
            return default

    def write_json(self, name, value):
        try:
            self.state_dir.mkdir(parents=True, exist_ok=True)
            target = self.state_dir / name
            temp = target.with_suffix(".tmp")
            temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
            temp.replace(target)
        except OSError:
            # Export itself still works on a read-only app installation.
            pass

    def saved_path(self, key, fallback, directory=False):
        saved = self.settings.get(key, "")
        return saved if saved and (directory or Path(saved).is_file()) else str(fallback)

    def save_settings(self):
        self.write_json("settings.json", {
            "excel": self.excel.get(), "word": self.word.get(), "output": self.output.get(),
            "sheet": self.sheet.get(), "header": self.header.get(), "prefix": self.prefix.get(),
        })

    def label(self, parent, text, size=13, color=INK, weight="normal", **kwargs):
        return ctk.CTkLabel(parent, text=text, font=self.font(size, weight), text_color=color, **kwargs)

    def button(self, parent, text, command, secondary=False, **kwargs):
        button = ctk.CTkButton(parent, text=text, command=command, font=self.font(12, "bold"),
                               fg_color="#E8F1EB" if secondary else GREEN,
                               text_color=GREEN if secondary else "white",
                               hover_color="#D5E7DC" if secondary else "#076550", corner_radius=8,
                               height=36, **kwargs)
        return button

    def register(self, widget):
        self.inputs.append(widget)
        return widget

    def make_sidebar(self):
        bar = ctk.CTkFrame(self, width=205, fg_color=DARK, corner_radius=0)
        bar.grid(row=0, column=0, sticky="nsew")
        bar.grid_propagate(False)
        bar.grid_rowconfigure(7, weight=1)
        self.label(bar, "D", size=29, color="white", weight="bold", fg_color=GREEN,
                   width=44, height=44, corner_radius=12).grid(row=0, column=0, padx=25, pady=(32, 10), sticky="w")
        self.label(bar, "xăng dầu", size=27, color="white", weight="bold").grid(row=1, column=0, padx=25, sticky="w")
        self.label(bar, "by dustin", size=14, color="#A5C8BA").grid(row=2, column=0, padx=27, pady=(0, 37), sticky="w")
        self.label(bar, "KHÔNG GIAN LÀM VIỆC", size=9, color="#89AA9F", weight="bold").grid(row=3, column=0, padx=23, pady=(0, 12), sticky="w")
        for row, text, cmd in [(4, "▤   Xuất lệnh điều xe", self.show_workspace),
                               (5, "◷   Lịch sử xuất", self.show_history),
                               (6, "?   Hướng dẫn", self.show_help)]:
            ctk.CTkButton(bar, text=text, anchor="w", width=171, height=43, corner_radius=8,
                          fg_color="#234A40" if row == 4 else "transparent", hover_color="#30594D",
                          font=self.font(12), text_color="white", command=cmd).grid(row=row, column=0, padx=16, pady=4)
        note = ctk.CTkFrame(bar, fg_color="#1C4137", corner_radius=10)
        note.grid(row=8, column=0, padx=17, pady=22, sticky="ew")
        self.label(note, "Làm việc trên máy bạn", size=11, color="#D5E8DD", weight="bold").pack(anchor="w", padx=12, pady=(13, 4))
        self.label(note, "Excel vào. Word ra.\nDữ liệu lưu trên máy.", size=10, color="#A5C8BA", justify="left").pack(anchor="w", padx=12, pady=(0, 13))
        self.label(bar, "DUSTIN STUDIO  /  v1.0", size=9, color="#89AA9F").grid(row=9, column=0, pady=(0, 20))

    def make_header(self):
        header = ctk.CTkFrame(self.workspace, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew")
        self.label(header, "TỪ BẢNG TÍNH ĐẾN VĂN BẢN", size=10, color=GREEN, weight="bold").pack(anchor="w")
        self.label(header, "Xuất lệnh điều xe", size=30, weight="bold").pack(anchor="w", pady=(4, 3))
        self.label(header, "Điền Excel một lần. Tạo hàng loạt Word theo mẫu của bạn.", size=12, color=MUTED).pack(anchor="w")

    def make_stats(self):
        row = ctk.CTkFrame(self.workspace, fg_color="transparent")
        row.grid(row=1, column=0, sticky="ew", pady=(22, 20))
        self.stats = []
        for i, (title, subtitle) in enumerate([
                ("DÒNG DỮ LIỆU", "Bỏ qua các dòng trống"), ("ĐANG CHỌN", "Theo phạm vi xuất"),
                ("SẴN SÀNG", "Đủ thông tin hợp lệ"), ("CẦN KIỂM TRA", "Xem chi tiết tại bảng")]):
            row.grid_columnconfigure(i, weight=1, uniform="stats")
            card = ctk.CTkFrame(row, fg_color="white", corner_radius=12, border_width=1, border_color=LINE)
            card.grid(row=0, column=i, padx=(0 if i == 0 else 10, 0), sticky="nsew")
            self.label(card, title, size=9, color=MUTED, weight="bold").pack(anchor="w", padx=16, pady=(13, 2))
            number = self.label(card, "—", size=29, color="#AF6C20" if i == 3 else GREEN, weight="bold")
            number.pack(anchor="w", padx=16)
            self.label(card, subtitle, size=9, color=MUTED).pack(anchor="w", padx=16, pady=(0, 13))
            self.stats.append(number)

    def make_body(self):
        body = ctk.CTkFrame(self.workspace, fg_color="transparent")
        body.grid(row=2, column=0, sticky="nsew")
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)
        self.body = body
        setup = ctk.CTkScrollableFrame(body, width=315, fg_color="white", corner_radius=12,
                                        border_width=1, border_color=LINE)
        setup.grid(row=0, column=0, sticky="nsew", padx=(0, 18))
        setup.grid_columnconfigure(0, weight=1)
        self.label(setup, "01   Thiết lập nguồn", size=16, weight="bold").grid(row=0, column=0, sticky="w", padx=14, pady=(16, 6))
        self.make_file_input(setup, 1, "Bảng dữ liệu Excel", self.excel, "excel")
        self.make_file_input(setup, 3, "Mẫu văn bản Word", self.word, "word")
        config = ctk.CTkFrame(setup, fg_color="transparent")
        config.grid(row=5, column=0, sticky="ew", padx=14, pady=(12, 5))
        config.grid_columnconfigure(0, weight=1)
        self.label(config, "Sheet dữ liệu", size=11, color=MUTED).grid(row=0, column=0, sticky="w")
        self.label(config, "Dòng tiêu đề", size=11, color=MUTED).grid(row=0, column=1, padx=(12, 0), sticky="w")
        self.sheet_menu = self.register(ctk.CTkOptionMenu(config, values=[self.sheet.get()], variable=self.sheet,
                width=160, height=34, fg_color="#E8F1EB", button_color="#DCECE2", text_color=INK,
                font=self.font(11), command=lambda _: self.load()))
        self.sheet_menu.grid(row=1, column=0, sticky="ew", pady=(5, 0))
        header_entry = self.register(ctk.CTkEntry(config, textvariable=self.header, width=90, height=34, font=self.font(12)))
        header_entry.grid(row=1, column=1, padx=(12, 0), pady=(5, 0))
        header_entry.bind("<Return>", lambda _: self.load())
        self.register(self.button(setup, "↻  Nạp lại dữ liệu", self.load, secondary=True)).grid(row=6, column=0, sticky="ew", padx=14, pady=(7, 10))
        leader = ctk.CTkFrame(setup, fg_color="transparent")
        leader.grid(row=7, column=0, sticky="ew", padx=14, pady=(0, 14))
        self.register(ctk.CTkCheckBox(leader, text="Trưởng phòng duyệt (TP)", variable=self.head_of_department,
                     font=self.font(11), fg_color=GREEN, checkbox_width=18, checkbox_height=18,
                     command=self.refresh_leader)).pack(anchor="w")
        self.leader_note = self.label(leader, "", size=10, color=MUTED, wraplength=278, justify="left")
        self.leader_note.pack(anchor="w", pady=(4, 0))
        self.refresh_leader()
        ctk.CTkFrame(setup, height=1, fg_color=LINE).grid(row=8, column=0, sticky="ew", padx=14)
        self.label(setup, "02   Phạm vi xuất", size=16, weight="bold").grid(row=9, column=0, sticky="w", padx=14, pady=(17, 12))
        self.mode_switch = self.register(ctk.CTkSegmentedButton(setup, values=["Tất cả dữ liệu", "Theo khoảng dòng"],
                variable=self.mode, font=self.font(11), selected_color=GREEN, selected_hover_color="#076550",
                command=lambda _: self.refresh_selection()))
        self.mode_switch.grid(row=10, column=0, sticky="ew", padx=14)
        ranges = ctk.CTkFrame(setup, fg_color="transparent")
        ranges.grid(row=11, column=0, sticky="ew", padx=14, pady=(10, 0))
        ranges.grid_columnconfigure((0, 1), weight=1)
        for col, text, var in [(0, "Từ dòng", self.start), (1, "Đến dòng", self.end)]:
            self.label(ranges, text, size=11, color=MUTED).grid(row=0, column=col, sticky="w", padx=(0 if col == 0 else 12, 0))
            entry = self.register(ctk.CTkEntry(ranges, textvariable=var, width=125, height=34, font=self.font(12)))
            entry.grid(row=1, column=col, sticky="ew", padx=(0 if col == 0 else 12, 0), pady=5)
            if col == 0:
                self.start_entry = entry
            else:
                self.end_entry = entry
        self.range_note = self.label(setup, "Số dòng tính theo Excel; dữ liệu bắt đầu từ dòng 2.", size=10, color=MUTED, wraplength=278, justify="left")
        self.range_note.grid(row=12, column=0, sticky="w", padx=14, pady=(3, 13))
        self.template_note = self.label(setup, "Đang đọc mẫu Word…", size=10, color=MUTED, wraplength=278, justify="left")
        self.template_note.grid(row=13, column=0, sticky="w", padx=14, pady=(0, 12))
        # Output settings live in the scrollable column so the table keeps its height on small windows.
        ctk.CTkFrame(setup, height=1, fg_color=LINE).grid(row=14, column=0, sticky="ew", padx=14)
        self.label(setup, "03   Nơi lưu kết quả", size=16, weight="bold").grid(row=15, column=0, sticky="w", padx=14, pady=(17, 0))
        self.make_file_input(setup, 16, "Thư mục xuất • mỗi lần tạo một thư mục mới", self.output, "output")
        options = ctk.CTkFrame(setup, fg_color="transparent")
        options.grid(row=18, column=0, sticky="ew", padx=14, pady=(10, 16))
        options.grid_columnconfigure(1, weight=1)
        self.label(options, "Tiền tố", size=11, color=MUTED).grid(row=0, column=0, padx=(0, 8))
        self.register(ctk.CTkEntry(options, textvariable=self.prefix, height=32, font=self.font(11))).grid(row=0, column=1, sticky="ew")
        self.register(ctk.CTkCheckBox(options, text="Bỏ qua dòng lỗi khi xuất", variable=self.skip_bad,
                     font=self.font(11), fg_color=GREEN, checkbox_width=18, checkbox_height=18)).grid(row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))
        self.make_data_panel(body)

    def leader_values(self):
        return app_values(self.head_of_department.get())

    def refresh_leader(self):
        if self.head_of_department.get():
            text = "@typesep = TP (Trưởng phòng). Bỏ chọn để điền PTP."
        else:
            text = "@typesep = PTP (Phó trưởng phòng). Tích ô để điền TP."
        self.leader_note.configure(text=text)

    def make_file_input(self, parent, row, title, variable, kind):
        self.label(parent, title, size=11, color=MUTED).grid(row=row, column=0, sticky="w", padx=14, pady=(9, 5))
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid(row=row + 1, column=0, sticky="ew", padx=14)
        frame.grid_columnconfigure(0, weight=1)
        entry = self.register(ctk.CTkEntry(frame, textvariable=variable, height=34, font=self.font(10)))
        entry.grid(row=0, column=0, sticky="ew")
        entry.bind("<Return>", lambda _: self.load() if kind != "output" else None)
        self.register(self.button(frame, "Chọn", lambda: self.choose(kind), secondary=True, width=53)).grid(row=0, column=1, padx=(7, 0))

    def make_data_panel(self, parent):
        panel = ctk.CTkFrame(parent, fg_color="white", corner_radius=12, border_width=1, border_color=LINE)
        panel.grid(row=0, column=1, sticky="nsew")
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(3, weight=1)
        head = ctk.CTkFrame(panel, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 8))
        self.label(head, "Dữ liệu trong sheet", size=17, weight="bold").pack(side="left")
        self.register(self.button(head, "Xem thử Word", self.preview, secondary=True, width=120)).pack(side="right")
        self.table_note = self.label(panel, "Chọn một dòng để xem thông tin chi tiết.", size=11, color=MUTED, anchor="w")
        self.table_note.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 12))
        search_bar = ctk.CTkFrame(panel, fg_color="transparent")
        search_bar.grid(row=2, column=0, sticky="ew", padx=20, pady=(0, 13))
        search_bar.grid_columnconfigure(1, weight=1)
        self.label(search_bar, "Tìm nhanh", size=11, color=MUTED).grid(row=0, column=0, padx=(0, 10))
        ctk.CTkEntry(search_bar, textvariable=self.search, placeholder_text="Tìm lái xe, loại xe, lý do…", height=34,
                      font=self.font(11), fg_color="#F7F9F7", border_color=LINE).grid(row=0, column=1, sticky="ew")
        self.register(self.button(search_bar, "Chi tiết dòng", self.details, secondary=True, width=103)).grid(row=0, column=2, padx=(8, 0))
        tableframe = tk.Frame(panel, bg="white", highlightthickness=0)
        tableframe.grid(row=3, column=0, sticky="nsew", padx=20)
        tableframe.grid_columnconfigure(0, weight=1)
        tableframe.grid_rowconfigure(0, weight=1)
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Data.Treeview", background="white", foreground=INK, fieldbackground="white",
                        borderwidth=0, rowheight=43, font=(self.font_family, 10))
        style.configure("Data.Treeview.Heading", background="#EDF3EE", foreground=MUTED,
                        relief="flat", font=(self.font_family, 9, "bold"), padding=(9, 12))
        style.map("Data.Treeview", background=[("selected", "#D8EBE1")], foreground=[("selected", "#124F3D")])
        columns = ["row", "status", "date", "vehicle", "plate", "driver", "km", "reason"]
        self.tree = ttk.Treeview(tableframe, columns=columns, show="headings", selectmode="browse", style="Data.Treeview")
        for key, title, width in zip(columns, ["DÒNG", "TRẠNG THÁI", "NGÀY LẬP", "LOẠI XE", "BIỂN SỐ", "LÁI XE", "KM", "LÝ DO"], [70, 115, 95, 115, 105, 160, 60, 300]):
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, minwidth=45, stretch=(key in ("driver", "reason")), anchor="w")
        self.tree.tag_configure("even", background="#F7FAF7")
        self.tree.tag_configure("bad", foreground="#AD6422")
        self.tree.tag_configure("outside", foreground="#9BA69F")
        self.tree.grid(row=0, column=0, sticky="nsew")
        sy = ttk.Scrollbar(tableframe, orient="vertical", command=self.tree.yview)
        sx = ttk.Scrollbar(tableframe, orient="horizontal", command=self.tree.xview)
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tree.bind("<Double-1>", lambda _: self.details())
        self.selection_note = self.label(panel, "Chưa có dữ liệu", size=11, color=MUTED, wraplength=570, justify="left", anchor="w")
        self.selection_note.grid(row=4, column=0, sticky="ew", padx=20, pady=(14, 18))

    def make_footer(self):
        foot = ctk.CTkFrame(self.workspace, fg_color="transparent")
        foot.grid(row=3, column=0, sticky="ew", pady=(18, 0))
        foot.grid_columnconfigure(0, weight=1)
        self.status = self.label(foot, "Đang chuẩn bị…", size=11, color=MUTED, anchor="w", wraplength=560)
        self.status.grid(row=0, column=0, sticky="w")
        self.progress = ctk.CTkProgressBar(foot, height=5, progress_color=GREEN, fg_color=LINE)
        self.progress.set(0)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(7, 0), padx=(0, 20))
        self.open_button = self.register(self.button(foot, "Mở thư mục", self.open_last, secondary=True, width=110))
        self.open_button.grid(row=0, column=1, rowspan=2, padx=(0, 10))
        self.export_button = self.register(self.button(foot, "Xuất Word  →", self.start_export, width=160))
        self.export_button.configure(height=45, font=self.font(14, "bold"))
        self.export_button.grid(row=0, column=2, rowspan=2)
        self.stop_button = self.button(foot, "Dừng xuất", self.stop, secondary=True, width=90)

    def set_busy(self, busy, exporting=False):
        self.busy, self.exporting = busy, exporting
        for widget in self.inputs:
            widget.configure(state="disabled" if busy else "normal")
        if exporting:
            self.stop_button.grid(row=0, column=3, rowspan=2, padx=(10, 0))
            self.stop_button.configure(state="normal")
        else:
            self.stop_button.grid_remove()
        if not busy:
            self.refresh_selection()

    def choose(self, kind):
        if self.busy:
            return
        if kind == "output":
            result = filedialog.askdirectory(title="Chọn thư mục lưu Word", initialdir=self.output.get() if Path(self.output.get()).is_dir() else APP_DIR)
            if result:
                self.output.set(result)
            return
        result = filedialog.askopenfilename(title="Chọn dữ liệu Excel" if kind == "excel" else "Chọn mẫu Word",
                filetypes=[("Excel", "*.xlsx")] if kind == "excel" else [("Word", "*.docx")])
        if result:
            (self.excel if kind == "excel" else self.word).set(result)
            if kind == "excel":
                self.sheet.set("")
            self.load()

    def load(self):
        if self.busy:
            return
        self.data = self.template = None
        self.errors = {}
        self.tree.delete(*self.tree.get_children())
        self.refresh_selection()
        try:
            header = int(self.header.get())
            excel, word, sheet = self.excel.get().strip(), self.word.get().strip(), self.sheet.get()
            if not Path(excel).is_file() or not Path(word).is_file():
                raise InputError("Chọn đầy đủ file Excel .xlsx và mẫu Word .docx đang tồn tại.")
            before = signature(excel), signature(word)
        except (ValueError, OSError) as exc:
            self.status.configure(text=f"Chưa nạp được: {exc}", text_color="#A35F24")
            return
        self.set_busy(True)
        self.status.configure(text="Đang đọc Excel và kiểm tra mẫu Word…", text_color=MUTED)
        def work():
            try:
                names = sheet_names(excel)
                selected = sheet if sheet in names else names[0]
                # Update menu even when the selected sheet is invalid.
                self.events.put(("sheets", names, selected))
                data = read_sheet(excel, selected, header)
                template = WordTemplate(word)
                template.check_columns(data.headers)
                errors = {row.number: validate_row(row, template) for row in data.rows}
                if before != (signature(excel), signature(word)):
                    raise InputError("File nguồn vừa thay đổi trong khi đọc. Hãy nạp lại dữ liệu.")
                self.events.put(("loaded", data, template, errors, before))
            except Exception as exc:
                self.events.put(("error", "Không thể nạp dữ liệu", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def selected_rows(self):
        if not self.data:
            return []
        if self.mode.get() == "Tất cả dữ liệu":
            return self.data.select()
        try:
            return self.data.select(int(self.start.get()), int(self.end.get()))
        except ValueError as exc:
            if isinstance(exc, InputError):
                raise
            raise InputError("Dòng bắt đầu và kết thúc phải là số nguyên.") from exc

    def refresh_selection(self):
        if not hasattr(self, "range_note"):
            return
        enabled = self.mode.get() == "Theo khoảng dòng" and not self.busy
        for widget in (self.start_entry, self.end_entry):
            widget.configure(state="normal" if enabled else "disabled")
        rows, problem = [], ""
        try:
            rows = self.selected_rows()
        except InputError as exc:
            problem = str(exc)
        good = sum(not self.errors.get(r.number) for r in rows)
        for label, value in zip(self.stats, [len(self.data.rows) if self.data else 0, len(rows), good, len(rows) - good]):
            label.configure(text=str(value))
        self.range_note.configure(text=problem or f"Số dòng theo Excel. Dữ liệu từ dòng {self.data.header_row + 1 if self.data else 2}; tính cả hai đầu.",
                                  text_color="#B36A27" if problem else MUTED)
        if self.data:
            self.selection_note.configure(text=problem or f"Đã chọn {len(rows)} dòng • {good} hợp lệ • {len(rows) - good} cần kiểm tra.\nTìm kiếm chỉ lọc bảng xem; phạm vi xuất theo thiết lập bên trái.", text_color="#A35F24" if problem else MUTED)
        else:
            self.selection_note.configure(text="Chọn nguồn và nạp dữ liệu để bắt đầu.")
        if not self.busy:
            self.export_button.configure(state="normal" if rows and not problem and self.template else "disabled")
        self.refresh_table(rows)

    def refresh_table(self, selected=None):
        if not hasattr(self, "tree"):
            return
        previous = self.tree.selection()
        top = self.tree.yview()[0]
        self.tree.delete(*self.tree.get_children())
        if not self.data:
            return
        if selected is None:
            try:
                selected = self.selected_rows()
            except InputError:
                selected = []
        chosen = {r.number for r in selected}
        query = self.search.get().casefold().strip()
        visible = 0
        for row in self.data.rows:
            v = row.values
            if query and query not in (str(row.number) + " " + " ".join(v.values())).casefold():
                continue
            tags = ["even"] if visible % 2 else []
            bad = bool(self.errors.get(row.number))
            if bad:
                tags.append("bad")
            if row.number not in chosen:
                tags.append("outside")
            self.tree.insert("", "end", iid=str(row.number), values=(row.number,
                    "Cần kiểm tra" if bad else "Sẵn sàng", f"{v.get('@ngay', '—')}/{v.get('@thang', '—')}",
                    v.get("@loaixe", ""), v.get("@bienso", ""), v.get("@laixe", ""), v.get("@km", ""), v.get("@lydo", "")), tags=tags)
            visible += 1
        self.table_note.configure(text=f"{self.data.name}  /  {len(self.data.headers)} cột  /  đang hiển thị {visible} dòng")
        if previous and self.tree.exists(previous[0]):
            self.tree.selection_set(previous[0])
        elif self.tree.get_children():
            self.tree.selection_set(self.tree.get_children()[0])
        self.tree.yview_moveto(top)

    def current_row(self):
        selected = self.tree.selection()
        if not self.data or not selected:
            messagebox.showinfo("Chọn dòng dữ liệu", "Chọn một dòng trong bảng để xem.", parent=self)
            return None
        return next(row for row in self.data.rows if row.number == int(selected[0]))

    def make_dialog(self, title, width=780, height=650):
        win = ctk.CTkToplevel(self)
        win.title(title)
        win.geometry(f"{width}x{height}")
        win.configure(fg_color=BG)
        win.transient(self)
        win.after(150, win.focus_force)
        return win

    def details(self):
        row = self.current_row()
        if row is None:
            return
        win = self.make_dialog(f"Dòng {row.number} • Thông tin & kiểm tra")
        self.label(win, f"Chi tiết dòng {row.number}", size=23, weight="bold").pack(anchor="w", padx=25, pady=(24, 9))
        issues = self.errors[row.number]
        text = "Cần sửa trong Excel:\n" + "\n".join("• " + e for e in issues) if issues else "✓ Dòng này đủ thông tin và sẵn sàng xuất Word."
        self.label(win, text, size=12, color="#A35F24" if issues else GREEN, wraplength=720, justify="left").pack(anchor="w", padx=25, pady=(0, 15))
        scroll = ctk.CTkScrollableFrame(win, fg_color="white")
        scroll.pack(fill="both", expand=True, padx=25, pady=(0, 20))
        for i, (key, value) in enumerate(row.values.items()):
            self.label(scroll, f"{LABELS.get(key, key)}\n{key}", size=11, color=MUTED, anchor="w", justify="left", width=160).grid(row=i, column=0, sticky="nw", padx=12, pady=9)
            self.label(scroll, value or "(Chưa điền)", size=12, anchor="w", wraplength=490, justify="left").grid(row=i, column=1, sticky="nw", padx=12, pady=9)

    def ensure_fresh(self):
        if self.data is None or self.template is None:
            raise InputError("Hãy nạp dữ liệu trước.")
        try:
            if self.loaded_signatures != (signature(self.excel.get().strip()), signature(self.word.get().strip())):
                raise InputError("Excel hoặc mẫu Word đã thay đổi. Bấm ‘Nạp lại dữ liệu’ trước khi xuất.")
            if self.sheet.get() != self.data.name or int(self.header.get()) != self.data.header_row:
                raise InputError("Thiết lập nguồn đã thay đổi. Hãy nạp lại dữ liệu.")
        except (OSError, ValueError) as exc:
            if isinstance(exc, InputError):
                raise
            raise InputError("Không đọc được file nguồn. Kiểm tra đường dẫn và nạp lại dữ liệu.") from exc

    def preview(self):
        row = self.current_row()
        if row is None:
            return
        try:
            self.ensure_fresh()
            issues = self.errors[row.number]
            if issues:
                raise InputError("Dòng này cần kiểm tra:\n" + "\n".join(issues))
            values = row.values | self.leader_values()
            content = self.template.render(values)
            text = self.template.preview_text(values)
        except Exception as exc:
            messagebox.showerror("Chưa thể xem thử", str(exc), parent=self)
            return
        win = self.make_dialog(f"Xem thử • Dòng {row.number}", 880, 740)
        self.label(win, f"Xem trước dòng {row.number}", size=24, weight="bold").pack(anchor="w", padx=25, pady=(22, 4))
        self.label(win, "Bên dưới là nội dung đã điền. Mở bản Word để kiểm tra bố cục in thực tế.", size=11, color=MUTED).pack(anchor="w", padx=25, pady=(0, 15))
        textbox = ctk.CTkTextbox(win, font=("Times New Roman", 16), fg_color="white", text_color=INK, wrap="word", corner_radius=10)
        textbox.pack(fill="both", expand=True, padx=25, pady=(0, 15))
        textbox.insert("1.0", text)
        textbox.configure(state="disabled")
        def launch():
            try:
                path = Path(self.temp_dir.name) / f"Xem_thu_dong_{row.number}_{datetime.now():%H%M%S%f}.docx"
                path.write_bytes(content)
                open_path(path)
            except Exception as exc:
                messagebox.showerror("Không mở được Word", str(exc), parent=win)
        self.button(win, "Mở bản Word thử", launch, width=180).pack(anchor="e", padx=25, pady=(0, 22))

    def start_export(self):
        if self.busy:
            return
        try:
            self.ensure_fresh()
            rows = self.selected_rows()
            if not rows:
                raise InputError("Không có dữ liệu trong phạm vi đã chọn.")
            if not self.output.get().strip():
                raise InputError("Chọn thư mục lưu kết quả.")
            invalid = [r for r in rows if self.errors[r.number]]
            if invalid and not self.skip_bad.get():
                row = invalid[0]
                raise InputError(f"Có {len(invalid)} dòng cần sửa. Dòng {row.number}:\n" + "\n".join(self.errors[row.number])
                                 + "\n\nSửa Excel và nạp lại, hoặc bật ‘Bỏ qua dòng lỗi khi xuất’.")
            if len(invalid) == len(rows):
                raise InputError("Tất cả dòng đã chọn đều có lỗi. Hãy sửa Excel trước khi xuất.")
        except Exception as exc:
            messagebox.showerror("Chưa thể xuất Word", str(exc), parent=self)
            return
        data, template = self.data, self.template
        output, prefix, skip = self.output.get().strip(), self.prefix.get().strip(), self.skip_bad.get()
        extra = self.leader_values()
        self.save_settings()
        self.cancel_event.clear()
        self.progress.set(0)
        self.set_busy(True, exporting=True)
        self.status.configure(text=f"Đang xuất {len(rows)} dòng…", text_color=GREEN)
        def work():
            try:
                result = export_batch(data, template, output, rows, prefix, skip, self.cancel_event,
                                      lambda done, total, row: self.events.put(("progress", done, total, row)), extra)
                self.events.put(("exported", result))
            except Exception as exc:
                self.events.put(("error", "Xuất Word thất bại", str(exc)))
        threading.Thread(target=work, daemon=True).start()

    def stop(self):
        self.cancel_event.set()
        self.stop_button.configure(state="disabled")
        self.status.configure(text="Đang dừng sau file hiện tại và lưu báo cáo…")

    def poll(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind, *args = event
                if kind == "sheets":
                    names, selected = args
                    self.sheet_menu.configure(values=names)
                    self.sheet.set(selected)
                elif kind == "loaded":
                    self.data, self.template, self.errors, self.loaded_signatures = args
                    self.start.set(str(self.data.header_row + 1))
                    self.end.set(str(max(self.data.header_row + 1, self.data.last_row)))
                    note = f"Đã khớp {len(self.template.required)} trường từ mẫu Word."
                    if self.template.fixed_years:
                        note += " Năm cố định trong mẫu: " + ", ".join(sorted(self.template.fixed_years)) + "."
                    if "@litf" in self.template.tokens:
                        note += " @litf dùng cùng giá trị với @lit."
                    if "@truban" in self.template.tokens:
                        note += " @truban dùng cùng giá trị với @trucban."
                    self.template_note.configure(text=note, text_color=GREEN)
                    self.set_busy(False)
                    self.progress.set(0)
                    self.status.configure(text=f"Đã nạp {len(self.data.rows)} dòng dữ liệu từ {self.data.name}.", text_color=GREEN)
                    self.save_settings()
                elif kind == "progress":
                    done, total, row = args
                    self.progress.set(done / total)
                    self.status.configure(text=f"Đã xử lý {done}/{total} • Dòng Excel {row}")
                elif kind == "exported":
                    result = args[0]
                    self.last_folder = result["folder"]
                    self.history.insert(0, {k: v for k, v in result.items() if k != "records"})
                    self.history = self.history[:30]
                    self.write_json("history.json", self.history)
                    self.set_busy(False)
                    text = f"{'Đã dừng' if result['cancelled'] else 'Hoàn tất'} • {result['success']} Word • {result['skipped']} bỏ qua • {result['failed']} lỗi"
                    self.status.configure(text=text, text_color=GREEN if not result["failed"] else "#A35F24")
                    if not result["cancelled"]:
                        self.progress.set(1)
                    messagebox.showinfo("Kết quả xuất Word", text + "\n\nLưu tại:\n" + result["folder"]
                                        + "\n\nBáo cáo chi tiết: Bao_cao.csv", parent=self)
                elif kind == "error":
                    title, text = args
                    self.set_busy(False)
                    self.status.configure(text=title + ": " + text[:180], text_color="#A35F24")
                    if self.data is None:
                        self.template_note.configure(text="Chưa khớp được nguồn Excel và mẫu Word.", text_color="#A35F24")
                    messagebox.showerror(title, text, parent=self)
        except queue.Empty:
            pass
        self.after(120, self.poll)

    def open_last(self):
        if not self.last_folder or not Path(self.last_folder).is_dir():
            messagebox.showinfo("Thư mục kết quả", "Chưa có thư mục kết quả, hoặc thư mục đã được di chuyển.", parent=self)
            return
        try:
            open_path(self.last_folder)
        except Exception as exc:
            messagebox.showerror("Không mở được thư mục", str(exc), parent=self)

    def show_workspace(self):
        self.focus_force()

    def show_history(self):
        win = self.make_dialog("Lịch sử xuất Word", 850, 650)
        self.label(win, "Lịch sử xuất", size=25, weight="bold").pack(anchor="w", padx=25, pady=(25, 4))
        self.label(win, "30 lần xuất gần nhất trên máy này", size=12, color=MUTED).pack(anchor="w", padx=25, pady=(0, 17))
        frame = ctk.CTkScrollableFrame(win, fg_color="transparent")
        frame.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        if not self.history:
            self.label(frame, "Chưa có lần xuất nào. Hãy bắt đầu từ bảng dữ liệu của bạn.", color=MUTED).pack(pady=40)
        for item in self.history:
            card = ctk.CTkFrame(frame, fg_color="white", corner_radius=10)
            card.pack(fill="x", pady=5)
            self.label(card, f"{item['created_at'].replace('T', '  •  ')}   |   {item['success']} Word", size=14, weight="bold").pack(anchor="w", padx=15, pady=(13, 4))
            self.label(card, f"Sheet: {item['sheet']} • Bỏ qua: {item['skipped']} • Lỗi: {item['failed']}" + (" • Đã dừng" if item.get("cancelled") else ""), size=11, color=MUTED).pack(anchor="w", padx=15)
            self.label(card, item["folder"], size=10, color=MUTED, wraplength=720, justify="left").pack(anchor="w", padx=15, pady=(4, 9))
            def launch(folder=item["folder"]):
                if Path(folder).is_dir():
                    try:
                        open_path(folder)
                    except Exception as exc:
                        messagebox.showerror("Không mở được thư mục", str(exc), parent=win)
                else:
                    messagebox.showinfo("Không tìm thấy", "Thư mục đã được di chuyển hoặc xóa.", parent=win)
            self.button(card, "Mở thư mục", launch, secondary=True, width=110).pack(anchor="e", padx=15, pady=(0, 12))

    def show_help(self):
        win = self.make_dialog("Hướng dẫn • xăng dầu by dustin", 830, 710)
        self.label(win, "Từ Excel đến hàng loạt Word", size=25, weight="bold").pack(anchor="w", padx=25, pady=(25, 15))
        box = ctk.CTkTextbox(win, font=self.font(14), fg_color="white", text_color=INK, wrap="word")
        box.pack(fill="both", expand=True, padx=25, pady=(0, 25))
        box.insert("1.0", "1. ĐIỀN BẢNG EXCEL\nMở templates/Book1.xlsx, điền từ dòng 2 trong Sheet1. Mỗi dòng là một lệnh điều xe. Giữ nguyên tên cột. Sheet ‘Huong dan’ giải thích từng trường. Lưu file sau khi sửa.\n\n"
                   "2. CHỌN NGUỒN\nChọn file Excel và mẫu Word. Chọn sheet, dòng tiêu đề rồi bấm ‘Nạp lại dữ liệu’. Bạn có thể mở mẫu Word để đổi năm, tên đơn vị hoặc nội dung cố định.\n\n"
                   "3. KIỂM TRA & XEM THỬ\nBảng ghi đúng số dòng trong Excel. Bấm đúp để xem chi tiết dòng và lỗi cần sửa. Chọn ‘Xem thử Word’ để đọc nội dung hoặc mở bản Word thử theo bố cục gốc.\n\n"
                   "4. CHỌN PHẠM VI\nChọn tất cả hoặc nhập từ dòng đến dòng, tính cả hai đầu. Ví dụ 2–10 xuất các dòng có dữ liệu từ dòng 2 đến dòng 10. Dòng trống được bỏ qua. Tìm kiếm chỉ lọc bảng xem, không đổi phạm vi xuất.\n\n"
                   "5. XUẤT WORD\nChọn nơi lưu và bấm ‘Xuất Word’. Mỗi dòng tạo một .docx riêng. Mỗi lần xuất tạo thư mục XangDau_ngày_giờ, có báo cáo CSV và JSON. Nếu bật ‘Bỏ qua dòng lỗi’, chỉ các dòng hợp lệ được xuất.\n\n"
                   "LƯU Ý VỀ MẪU\nCác trường @ten_cot trong Word khớp với cột Excel. Có thể thêm trường và cột mới; trường lặp dùng cùng giá trị. @litf được hiểu là @lit, @truban được hiểu là @trucban. @phophong là lãnh đạo duyệt, điền một lần dùng cho cả ba vị trí trong mẫu (Kính gửi, Lãnh đạo, ký tên). @typesep không cần cột Excel: mặc định điền PTP (Phó trưởng phòng); tích ô ‘Trưởng phòng duyệt (TP)’ ở mục 01 để điền TP cho cả lần xuất. Ứng dụng giữ nội dung cố định (ví dụ năm 2026) theo mẫu; đổi trực tiếp trong mẫu Word khi cần. Không tự tính định mức nhiên liệu hay sửa nội dung bạn nhập.\n\n"
                   "DỮ LIỆU & CÔNG THỨC\nCác cột bắt buộc theo mẫu không được để trống. Giờ, phút, ngày, tháng, km và lít được kiểm tra. Công thức Excel phải có kết quả đã lưu: mở Excel, tính lại và lưu trước khi nạp. Không đổi file nguồn trong khi ứng dụng đang xuất.\n\n"
                   "Ứng dụng xử lý trên máy tính, không cần Microsoft Word để tạo file. Để mở bản Word thử cần một ứng dụng đọc .docx. Có thể dừng xuất; các file đã hoàn tất được giữ lại kèm báo cáo.")
        box.configure(state="disabled")

    def close_app(self):
        if self.busy:
            self.status.configure(text="Đang xử lý. " + ("Bấm Dừng xuất rồi chờ hoàn tất trước khi đóng." if self.exporting else "Vui lòng chờ nạp xong trước khi đóng."))
            return
        self.save_settings()
        try:
            self.temp_dir.cleanup()
        except OSError:
            pass
        self.destroy()


def main():
    App().mainloop()
