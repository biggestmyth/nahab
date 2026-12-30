from __future__ import annotations

import json
import logging
import os
import queue
import shutil
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable

from death_proccer.core import (
    OperationCancelled,
    RequestConfig,
    RequestResult,
    ResponseResult,
    UifConfig,
    UifResult,
    create_output_file_name,
    create_uif_output_file_name,
    default_file_date,
    default_reference_prefix,
    default_uif_create_datetime,
    default_uif_file_date,
    generate_uif_file,
    generate_request_files,
    inspect_csv_header,
    inspect_shahab_xlsx,
    process_response_directory,
    validate_request_config,
    validate_uif_config,
)


APP_NAME = "Death Opreator"
APP_VERSION = "1.3.0"

COLORS = {
    "background": "#F4F7FB",
    "surface": "#FFFFFF",
    "surface_alt": "#F8FAFC",
    "primary": "#1E3A5F",
    "primary_dark": "#162C49",
    "text": "#0F172A",
    "secondary": "#475569",
    "muted_text": "#64748B",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "focus": "#60A5FA",
    "border": "#DCE3ED",
    "muted": "#EEF3F8",
    "success": "#047857",
    "success_bg": "#ECFDF5",
    "warning": "#B45309",
    "warning_bg": "#FFF7ED",
    "error": "#B91C1C",
    "error_bg": "#FEF2F2",
    "white": "#FFFFFF",
}


def resource_path(relative: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base / relative


def config_directory() -> Path:
    if os.name == "nt":
        root = Path(os.environ.get("APPDATA", Path.home()))
        path = root / APP_NAME
        legacy_path = root / "Death Proccer"
    else:
        path = Path.home() / ".config" / "death-opreator"
        legacy_path = Path.home() / ".config" / "death-proccer"
    path.mkdir(parents=True, exist_ok=True)
    legacy_settings = legacy_path / "settings.json"
    current_settings = path / "settings.json"
    if not current_settings.exists() and legacy_settings.is_file():
        try:
            shutil.copy2(legacy_settings, current_settings)
        except OSError:
            pass
    return path


def format_number(value: Any) -> str:
    try:
        return f"{int(value):,}"
    except (TypeError, ValueError):
        return str(value)


def open_in_file_manager(path: Path) -> None:
    target = path if path.is_dir() else path.parent
    try:
        if os.name == "nt":
            os.startfile(str(target))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(target)])
        else:
            subprocess.Popen(["xdg-open", str(target)])
    except Exception as error:
        messagebox.showerror("خطا", f"باز کردن پوشه ممکن نبود:\n{error}")


def friendly_error(error: Exception) -> str:
    message = str(error)
    translations = (
        ("CSV file not found:", "فایل CSV پیدا نشد:"),
        ("CSV file is empty.", "فایل CSV خالی است."),
        ("CSV must be UTF-8 encoded.", "Encoding فایل CSV باید UTF-8 باشد."),
        ("Missing CSV columns:", "ستون‌های ضروری CSV پیدا نشدند:"),
        ("Duplicate CSV headers:", "ستون تکراری در CSV وجود دارد:"),
        ("Chunk size must be a positive number.", "اندازه Chunk باید بیشتر از صفر باشد."),
        ("Start file number cannot be negative.", "شماره شروع نمی‌تواند منفی باشد."),
        ("Reference prefix cannot be empty.", "Reference Prefix نمی‌تواند خالی باشد."),
        ("No .res files found inside:", "هیچ فایل RES در این پوشه پیدا نشد:"),
        ("Response directory not found:", "پوشه پاسخ‌ها پیدا نشد:"),
        ("No valid records were found", "هیچ رکورد معتبری در CSV پیدا نشد"),
        ("Excel file not found:", "فایل Excel پیدا نشد:"),
        ("Input file must have the .xlsx extension.", "فایل ورودی باید پسوند xlsx داشته باشد."),
        ("Excel must contain a 'SHAHAB_CODE' column", "ستون SHAHAB_CODE در اولین Sheet پیدا نشد"),
        ("No SHAHAB_CODE values were found", "هیچ کد شهابی زیر Header پیدا نشد"),
    )
    for source, target in translations:
        if message.startswith(source):
            return message.replace(source, target, 1)
    return message


class DeathOpreatorApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION}")
        self.geometry("1080x760")
        self.minsize(900, 700)
        self.configure(bg=COLORS["background"])
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        self.settings_path = config_directory() / "settings.json"
        self.settings = self._load_settings()
        self.event_queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.cancel_event: threading.Event | None = None
        self.worker: threading.Thread | None = None
        self.active_operation: str | None = None
        self.closing = False

        self._configure_logging()
        self._configure_styles()
        self._load_logo()
        self._build_ui()
        self._configure_shortcuts()
        self.after(100, self._drain_events)

    def _configure_logging(self) -> None:
        logging.basicConfig(
            filename=config_directory() / "death-opreator.log",
            level=logging.INFO,
            format="%(asctime)s %(levelname)s %(message)s",
            encoding="utf-8",
        )

    def _load_settings(self) -> dict[str, Any]:
        defaults: dict[str, Any] = {
            "csv_path": "",
            "request_output_dir": "",
            "chunk_size": "100000",
            "file_name_prefix": "samanL",
            "start_file_number": "2001",
            "response_input_dir": "",
            "response_output_path": "",
            "shahab_xlsx_path": "",
            "uif_output_dir": "",
            "uif_file_number": "10009",
        }
        try:
            loaded = json.loads(self.settings_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                defaults.update(loaded)
        except (FileNotFoundError, json.JSONDecodeError, OSError):
            pass
        return defaults

    def _save_settings(self) -> None:
        values = {
            "csv_path": self.csv_path_var.get().strip(),
            "request_output_dir": self.request_output_var.get().strip(),
            "chunk_size": self.chunk_size_var.get().strip(),
            "file_name_prefix": self.file_prefix_var.get().strip(),
            "start_file_number": self.start_number_var.get().strip(),
            "response_input_dir": self.response_input_var.get().strip(),
            "response_output_path": self.response_output_var.get().strip(),
            "shahab_xlsx_path": self.shahab_xlsx_var.get().strip(),
            "uif_output_dir": self.uif_output_var.get().strip(),
            "uif_file_number": self.uif_file_number_var.get().strip(),
        }
        try:
            self.settings_path.write_text(
                json.dumps(values, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError:
            logging.exception("Could not save settings")

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            ".",
            font=("Segoe UI", 10),
            background=COLORS["background"],
            foreground=COLORS["text"],
        )
        style.configure("TNotebook", background=COLORS["background"], borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            padding=(26, 12),
            font=("Segoe UI", 10, "bold"),
            background=COLORS["muted"],
            foreground=COLORS["secondary"],
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", COLORS["surface"])],
            foreground=[("selected", COLORS["accent"]), ("active", COLORS["text"])],
        )
        style.configure(
            "TEntry",
            fieldbackground=COLORS["surface"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            padding=(10, 7),
        )
        style.map(
            "TEntry",
            bordercolor=[("focus", COLORS["focus"])],
            lightcolor=[("focus", COLORS["focus"])],
            darkcolor=[("focus", COLORS["focus"])],
        )
        style.configure(
            "TCombobox",
            fieldbackground=COLORS["surface"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            padding=(9, 7),
        )
        style.map(
            "TCombobox",
            bordercolor=[("focus", COLORS["focus"])],
            lightcolor=[("focus", COLORS["focus"])],
            darkcolor=[("focus", COLORS["focus"])],
        )
        style.configure(
            "Primary.TButton",
            background=COLORS["accent"],
            foreground=COLORS["white"],
            borderwidth=0,
            padding=(24, 12),
            font=("Segoe UI", 10, "bold"),
            focusthickness=2,
            focuscolor=COLORS["focus"],
        )
        style.map(
            "Primary.TButton",
            background=[
                ("pressed", COLORS["primary_dark"]),
                ("active", COLORS["accent_hover"]),
                ("disabled", "#94A3B8"),
            ],
            foreground=[("disabled", "#F8FAFC")],
        )
        style.configure(
            "Secondary.TButton",
            background=COLORS["muted"],
            foreground=COLORS["text"],
            bordercolor=COLORS["border"],
            borderwidth=1,
            padding=(14, 8),
            font=("Segoe UI", 9, "bold"),
            focusthickness=2,
            focuscolor=COLORS["focus"],
        )
        style.map(
            "Secondary.TButton",
            background=[("pressed", "#D9E2EC"), ("active", "#E2E8F0")],
        )
        style.configure(
            "Inline.TButton",
            background=COLORS["surface_alt"],
            foreground=COLORS["accent"],
            bordercolor=COLORS["border"],
            borderwidth=1,
            padding=(10, 7),
            font=("Segoe UI", 9, "bold"),
        )
        style.map("Inline.TButton", background=[("active", COLORS["muted"])])
        style.configure(
            "Danger.TButton",
            background=COLORS["error_bg"],
            foreground=COLORS["error"],
            bordercolor="#FECACA",
            borderwidth=1,
            padding=(16, 11),
            font=("Segoe UI", 9, "bold"),
        )
        style.map(
            "Danger.TButton",
            background=[("active", "#FEE2E2"), ("disabled", COLORS["muted"])],
            foreground=[("disabled", "#94A3B8")],
        )
        style.configure(
            "Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=COLORS["accent"],
            bordercolor="#E2E8F0",
            lightcolor=COLORS["accent"],
            darkcolor=COLORS["accent"],
            thickness=9,
        )

    def _load_logo(self) -> None:
        logo_path = resource_path("death_proccer/assets/logo.png")
        self.logo_image: tk.PhotoImage | None = None
        self.logo_header: tk.PhotoImage | None = None
        self.logo_icon: tk.PhotoImage | None = None
        try:
            self.logo_image = tk.PhotoImage(file=logo_path)
            header_factor = max(1, self.logo_image.width() // 60)
            icon_factor = max(1, self.logo_image.width() // 128)
            self.logo_header = self.logo_image.subsample(header_factor, header_factor)
            self.logo_icon = self.logo_image.subsample(icon_factor, icon_factor)
            self.iconphoto(True, self.logo_icon)
        except tk.TclError:
            logging.exception("Could not load application logo")

    def _build_ui(self) -> None:
        header = tk.Frame(self, bg=COLORS["primary"], height=84)
        header.pack(fill="x")
        header.pack_propagate(False)

        header_content = tk.Frame(header, bg=COLORS["primary"])
        header_content.pack(fill="both", expand=True, padx=24, pady=10)
        if self.logo_header is not None:
            tk.Label(
                header_content,
                image=self.logo_header,
                bg=COLORS["white"],
                bd=0,
                padx=6,
                pady=4,
            ).pack(side="left", padx=(0, 12))

        title_frame = tk.Frame(header_content, bg=COLORS["primary"])
        title_frame.pack(side="left", fill="y")
        tk.Label(
            title_frame,
            text=APP_NAME,
            bg=COLORS["primary"],
            fg=COLORS["white"],
            font=("Segoe UI", 18, "bold"),
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            title_frame,
            text="ساخت درخواست و استخراج نتیجه‌های سامانه نهاب",
            bg=COLORS["primary"],
            fg="#D6E2F0",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(anchor="w", pady=(1, 0))

        tk.Label(
            header_content,
            text=f"نسخه {APP_VERSION}",
            bg=COLORS["primary"],
            fg="#D6E2F0",
            font=("Segoe UI", 9),
        ).pack(side="right", anchor="n", pady=7)

        content = tk.Frame(self, bg=COLORS["background"])
        content.pack(fill="both", expand=True, padx=18, pady=(10, 14))

        self.notebook = ttk.Notebook(content)
        self.notebook.pack(fill="both", expand=True)

        self.request_tab = tk.Frame(self.notebook, bg=COLORS["background"])
        self.response_tab = tk.Frame(self.notebook, bg=COLORS["background"])
        self.uif_tab = tk.Frame(self.notebook, bg=COLORS["background"])
        self.notebook.add(self.request_tab, text="۱  ساخت فایل‌های درخواست")
        self.notebook.add(self.response_tab, text="۲  پردازش پاسخ‌ها و ساخت اکسل")
        self.notebook.add(self.uif_tab, text="۳  ساخت فایل UIF از کد شهاب")

        self._build_request_tab()
        self._build_response_tab()
        self._build_uif_tab()

    def _configure_shortcuts(self) -> None:
        self.bind_all("<Control-o>", self._browse_active_input)
        self.bind_all("<Control-Return>", self._start_active_operation)
        self.bind_all("<Escape>", self._escape_pressed)

    def _start_active_operation(self, _event: tk.Event[Any] | None = None) -> str:
        if self.notebook.select() == str(self.request_tab):
            self._start_request()
        elif self.notebook.select() == str(self.response_tab):
            self._start_response()
        else:
            self._start_uif()
        return "break"

    def _browse_active_input(self, _event: tk.Event[Any] | None = None) -> str:
        if self.notebook.select() == str(self.request_tab):
            self._browse_csv()
        elif self.notebook.select() == str(self.response_tab):
            self._browse_response_input()
        else:
            self._browse_shahab_xlsx()
        return "break"

    def _escape_pressed(self, _event: tk.Event[Any] | None = None) -> str:
        if self.worker and self.worker.is_alive():
            self._cancel_operation()
        return "break"

    def _card(
        self,
        parent: tk.Widget,
        title: str,
        description: str = "",
        step: str = "",
    ) -> tk.Frame:
        outer = tk.Frame(
            parent,
            bg=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            bd=0,
        )
        title_row = tk.Frame(outer, bg=COLORS["surface"])
        title_row.pack(fill="x", padx=16, pady=(12, 3 if description else 9))
        tk.Label(
            title_row,
            text=title,
            bg=COLORS["surface"],
            fg=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="e",
            justify="right",
        ).pack(side="right")
        if step:
            tk.Label(
                title_row,
                text=step,
                bg=COLORS["muted"],
                fg=COLORS["accent"],
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=3,
            ).pack(side="left")
        if description:
            tk.Label(
                outer,
                text=description,
                bg=COLORS["surface"],
                fg=COLORS["muted_text"],
                font=("Segoe UI", 8),
                anchor="e",
                justify="right",
            ).pack(fill="x", padx=16, pady=(0, 8))
        body = tk.Frame(outer, bg=COLORS["surface"])
        body.pack(fill="both", expand=True, padx=16, pady=(0, 13))
        outer.body = body  # type: ignore[attr-defined]
        return outer

    @staticmethod
    def _field_label(parent: tk.Widget, text: str) -> tk.Label:
        label = tk.Label(
            parent,
            text=text,
            bg=COLORS["surface"],
            fg=COLORS["secondary"],
            font=("Segoe UI", 8, "bold"),
            anchor="e",
            justify="right",
        )
        label.pack(fill="x", pady=(0, 4))
        return label

    def _path_field(
        self,
        parent: tk.Widget,
        label: str,
        variable: tk.StringVar,
        button_text: str,
        command: Callable[[], None],
    ) -> ttk.Entry:
        field = tk.Frame(parent, bg=COLORS["surface"])
        field.pack(fill="x", pady=(0, 5))
        self._field_label(field, label)
        row = tk.Frame(field, bg=COLORS["surface"])
        row.pack(fill="x")
        button = ttk.Button(
            row,
            text=button_text,
            style="Secondary.TButton",
            command=command,
        )
        button.pack(side="left", padx=(0, 8))
        entry = ttk.Entry(row, textvariable=variable, justify="right")
        entry.pack(side="left", fill="x", expand=True)
        return entry

    def _setting_field(
        self,
        parent: tk.Widget,
        label: str,
        row: int,
        column: int,
        columnspan: int = 1,
    ) -> tk.Frame:
        field = tk.Frame(parent, bg=COLORS["surface"])
        field.grid(
            row=row,
            column=column,
            columnspan=columnspan,
            sticky="ew",
            padx=(0, 6) if column == 0 else (6, 0),
            pady=(0, 8),
        )
        self._field_label(field, label)
        control = tk.Frame(field, bg=COLORS["surface"])
        control.pack(fill="x")
        return control

    def _build_request_tab(self) -> None:
        tab = self.request_tab
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)

        self.csv_path_var = tk.StringVar(value=self.settings["csv_path"])
        self.request_output_var = tk.StringVar(value=self.settings["request_output_dir"])
        self.chunk_size_var = tk.StringVar(value=self.settings["chunk_size"])
        self.reference_prefix_var = tk.StringVar(value=default_reference_prefix())
        self.file_date_var = tk.StringVar(value=default_file_date())
        self.file_prefix_var = tk.StringVar(value=self.settings["file_name_prefix"])
        self.start_number_var = tk.StringVar(value=self.settings["start_file_number"])
        self.request_preview_file_var = tk.StringVar()
        self.request_preview_reference_var = tk.StringVar()
        self.csv_validation_var = tk.StringVar(value="فایل CSV را انتخاب کنید.")

        main = tk.Frame(tab, bg=COLORS["background"])
        main.grid(row=0, column=0, sticky="nsew", padx=14, pady=(12, 8))
        main.columnconfigure(0, weight=11, uniform="request-columns")
        main.columnconfigure(1, weight=9, uniform="request-columns")
        main.rowconfigure(0, weight=1)

        left = tk.Frame(main, bg=COLORS["background"])
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        right = tk.Frame(main, bg=COLORS["background"])
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        source_card = self._card(
            left,
            "فایل ورودی و مقصد",
            "",
            "گام ۱",
        )
        source_card.pack(fill="x", pady=(0, 8))
        source = source_card.body  # type: ignore[attr-defined]
        self.csv_entry = self._path_field(
            source,
            "فایل CSV ورودی *",
            self.csv_path_var,
            "انتخاب CSV",
            self._browse_csv,
        )
        self.request_output_entry = self._path_field(
            source,
            "پوشه خروجی درخواست *",
            self.request_output_var,
            "انتخاب پوشه",
            self._browse_request_output,
        )
        self.csv_validation_label = tk.Label(
            source,
            textvariable=self.csv_validation_var,
            bg=COLORS["surface_alt"],
            fg=COLORS["muted_text"],
            anchor="e",
            justify="right",
            font=("Segoe UI", 8),
            padx=9,
            pady=6,
        )
        self.csv_validation_label.pack(fill="x")

        settings_card = self._card(left, "تنظیمات ساخت فایل", step="گام ۲")
        settings_card.pack(fill="both", expand=True)
        settings = settings_card.body  # type: ignore[attr-defined]
        settings.columnconfigure(0, weight=1)
        settings.columnconfigure(1, weight=1)
        settings.columnconfigure(2, weight=1)

        chunk_control = self._setting_field(
            settings, "تعداد رکورد در هر Chunk *", 0, 0
        )
        self.chunk_box = ttk.Combobox(
            chunk_control,
            textvariable=self.chunk_size_var,
            values=("100000", "500000", "1000000"),
            justify="right",
        )
        self.chunk_box.pack(fill="x")

        reference_row = self._setting_field(
            settings, "Reference Prefix *", 0, 1, columnspan=2
        )
        self.reference_entry = ttk.Entry(
            reference_row,
            textvariable=self.reference_prefix_var,
            justify="right",
        )
        self.reference_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(
            reference_row,
            text="امروز",
            style="Inline.TButton",
            command=lambda: self.reference_prefix_var.set(default_reference_prefix()),
        ).pack(side="left", padx=(0, 6))

        file_date_control = self._setting_field(
            settings, "تاریخ فایل (YYYYMMDD) *", 1, 0
        )
        self.file_date_entry = ttk.Entry(
            file_date_control,
            textvariable=self.file_date_var,
            justify="right",
        )
        self.file_date_entry.pack(fill="x")

        file_prefix_control = self._setting_field(
            settings, "پیشوند نام فایل *", 1, 1
        )
        self.file_prefix_entry = ttk.Entry(
            file_prefix_control,
            textvariable=self.file_prefix_var,
            justify="right",
        )
        self.file_prefix_entry.pack(fill="x")

        start_number_control = self._setting_field(
            settings, "شماره شروع فایل *", 1, 2
        )
        self.start_number_entry = ttk.Entry(
            start_number_control,
            textvariable=self.start_number_var,
            justify="right",
        )
        self.start_number_entry.pack(fill="x")

        helper = tk.Label(
            settings,
            text="نمونه اندازه‌ها: 100,000 / 500,000 / 1,000,000",
            bg=COLORS["surface"],
            fg=COLORS["muted_text"],
            font=("Segoe UI", 8),
            anchor="e",
        )
        helper.grid(
            row=2,
            column=0,
            columnspan=3,
            sticky="sew",
            padx=(0, 0),
            pady=(0, 4),
        )

        preview_card = self._card(
            right,
            "پیش‌نمایش خروجی",
            "مقادیر زیر هم‌زمان با تغییر تنظیمات به‌روزرسانی می‌شوند.",
            "گام ۳",
        )
        preview_card.pack(fill="x", pady=(0, 8))
        preview = preview_card.body  # type: ignore[attr-defined]
        for label, variable in (
            ("نام اولین فایل", self.request_preview_file_var),
            ("اولین Reference ID", self.request_preview_reference_var),
        ):
            tk.Label(
                preview,
                text=label,
                bg=COLORS["surface"],
                fg=COLORS["secondary"],
                font=("Segoe UI", 8, "bold"),
                anchor="e",
            ).pack(fill="x", pady=(0, 3))
            tk.Label(
                preview,
                textvariable=variable,
                bg=COLORS["surface_alt"],
                fg=COLORS["text"],
                font=("Consolas", 9),
                anchor="w",
                justify="left",
                padx=10,
                pady=8,
            ).pack(fill="x", pady=(0, 9))

        contract_card = self._card(
            right,
            "قرارداد فایل CSV",
            "قبل از شروع، Headerها بدون حساسیت به حروف بزرگ و کوچک بررسی می‌شوند.",
        )
        contract_card.pack(fill="both", expand=True)
        contract = contract_card.body  # type: ignore[attr-defined]
        tk.Label(
            contract,
            text="UTF-8  |  جداکننده: کاما  |  ردیف اول: Header",
            bg=COLORS["success_bg"],
            fg=COLORS["success"],
            font=("Segoe UI", 8, "bold"),
            anchor="e",
            padx=10,
            pady=7,
        ).pack(fill="x", pady=(0, 8))
        columns = (
            "FIRST_NAME",
            "LAST_NAME",
            "NATIONAL_ID",
            "CIVIL_ID_CERT_NO",
            "BIRTH_DATE",
        )
        tk.Label(
            contract,
            text="\n".join(columns),
            bg=COLORS["surface"],
            fg=COLORS["secondary"],
            font=("Consolas", 9),
            anchor="w",
            justify="left",
        ).pack(fill="x")

        self._build_request_action_bar(tab)

        for variable in (
            self.chunk_size_var,
            self.reference_prefix_var,
            self.file_date_var,
            self.file_prefix_var,
            self.start_number_var,
        ):
            variable.trace_add("write", lambda *_: self._update_request_preview())
        self._update_request_preview()

    def _build_request_action_bar(self, tab: tk.Widget) -> None:
        action = tk.Frame(
            tab,
            bg=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        action.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 12))
        action.columnconfigure(0, weight=1)

        self.request_progress = ttk.Progressbar(action, maximum=100, mode="determinate")
        self.request_progress.grid(row=0, column=0, columnspan=2, sticky="ew")

        status = tk.Frame(action, bg=COLORS["surface"])
        status.grid(row=1, column=0, sticky="nsew", padx=(16, 8), pady=12)
        self.request_status_var = tk.StringVar(value="آماده برای ساخت فایل‌های درخواست")
        self.request_detail_var = tk.StringVar(value="ابتدا CSV و پوشه خروجی را انتخاب کنید.")
        self.request_status_label = tk.Label(
            status,
            textvariable=self.request_status_var,
            bg=COLORS["surface"],
            fg=COLORS["text"],
            font=("Segoe UI", 9, "bold"),
            anchor="e",
        )
        self.request_status_label.pack(fill="x")
        tk.Label(
            status,
            textvariable=self.request_detail_var,
            bg=COLORS["surface"],
            fg=COLORS["muted_text"],
            font=("Segoe UI", 8),
            anchor="e",
        ).pack(fill="x", pady=(3, 0))

        buttons = tk.Frame(action, bg=COLORS["surface"])
        buttons.grid(row=1, column=1, sticky="e", padx=(8, 16), pady=10)
        self.request_cancel_button = ttk.Button(
            buttons,
            text="توقف امن",
            style="Danger.TButton",
            command=self._cancel_operation,
            state="disabled",
        )
        self.request_cancel_button.pack(side="left", padx=(0, 8))
        self.request_start_button = ttk.Button(
            buttons,
            text="شروع ساخت فایل‌های درخواست",
            style="Primary.TButton",
            command=self._start_request,
        )
        self.request_start_button.pack(side="left")

    def _build_response_tab(self) -> None:
        tab = self.response_tab
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)

        self.response_input_var = tk.StringVar(value=self.settings["response_input_dir"])
        self.response_output_var = tk.StringVar(value=self.settings["response_output_path"])

        main = tk.Frame(tab, bg=COLORS["background"])
        main.grid(row=0, column=0, sticky="nsew", padx=14, pady=(12, 8))
        main.columnconfigure(0, weight=11, uniform="response-columns")
        main.columnconfigure(1, weight=9, uniform="response-columns")
        main.rowconfigure(0, weight=1)

        source_card = self._card(
            main,
            "پوشه پاسخ‌ها و خروجی اکسل",
            "تمام فایل‌های RES داخل پوشه و زیرپوشه‌ها به‌صورت بازگشتی بررسی می‌شوند.",
            "گام ۱",
        )
        source_card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        source = source_card.body  # type: ignore[attr-defined]
        self.response_input_entry = self._path_field(
            source,
            "پوشه فایل‌های RES *",
            self.response_input_var,
            "انتخاب پوشه",
            self._browse_response_input,
        )
        self.response_output_entry = self._path_field(
            source,
            "فایل خروجی اکسل *",
            self.response_output_var,
            "انتخاب فایل",
            self._browse_response_output,
        )
        tk.Label(
            source,
            text="خروجی شامل برگه‌های خلاصه، افراد فوت‌شده و فایل‌های ناموفق است.",
            bg=COLORS["success_bg"],
            fg=COLORS["success"],
            font=("Segoe UI", 8, "bold"),
            anchor="e",
            padx=10,
            pady=8,
        ).pack(fill="x", pady=(3, 0))

        guide_card = self._card(
            main,
            "نحوه پردازش",
            "هر فایل مستقل پردازش می‌شود تا خرابی یک فایل مانع گزارش سایر فایل‌ها نشود.",
            "گام ۲",
        )
        guide_card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        guide = guide_card.body  # type: ignore[attr-defined]
        for number, title, description in (
            ("۱", "پیدا کردن پاسخ‌ها", "فایل‌های RES در تمام زیرپوشه‌ها شناسایی می‌شوند."),
            ("۲", "تشخیص افراد فوت‌شده", "Status=INVALID، ErrorCode=206 و person is dead"),
            ("۳", "ساخت گزارش", "کد ملی به‌صورت Text ذخیره می‌شود تا صفر ابتدا حفظ شود."),
        ):
            row = tk.Frame(guide, bg=COLORS["surface"])
            row.pack(fill="x", pady=(0, 12))
            tk.Label(
                row,
                text=number,
                bg=COLORS["muted"],
                fg=COLORS["accent"],
                font=("Segoe UI", 9, "bold"),
                width=3,
                pady=5,
            ).pack(side="right", padx=(9, 0))
            text = tk.Frame(row, bg=COLORS["surface"])
            text.pack(side="right", fill="x", expand=True)
            tk.Label(
                text,
                text=title,
                bg=COLORS["surface"],
                fg=COLORS["text"],
                font=("Segoe UI", 9, "bold"),
                anchor="e",
            ).pack(fill="x")
            tk.Label(
                text,
                text=description,
                bg=COLORS["surface"],
                fg=COLORS["muted_text"],
                font=("Segoe UI", 8),
                anchor="e",
                justify="right",
                wraplength=330,
            ).pack(fill="x", pady=(2, 0))

        self._build_response_action_bar(tab)

    def _build_response_action_bar(self, tab: tk.Widget) -> None:
        action = tk.Frame(
            tab,
            bg=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        action.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 12))
        action.columnconfigure(0, weight=1)

        self.response_progress = ttk.Progressbar(action, maximum=100, mode="determinate")
        self.response_progress.grid(row=0, column=0, columnspan=2, sticky="ew")

        status = tk.Frame(action, bg=COLORS["surface"])
        status.grid(row=1, column=0, sticky="nsew", padx=(16, 8), pady=12)
        self.response_status_var = tk.StringVar(value="آماده برای پردازش پاسخ‌ها")
        self.response_detail_var = tk.StringVar(value="پوشه RES و مسیر فایل Excel را انتخاب کنید.")
        self.response_status_label = tk.Label(
            status,
            textvariable=self.response_status_var,
            bg=COLORS["surface"],
            fg=COLORS["text"],
            font=("Segoe UI", 9, "bold"),
            anchor="e",
        )
        self.response_status_label.pack(fill="x")
        tk.Label(
            status,
            textvariable=self.response_detail_var,
            bg=COLORS["surface"],
            fg=COLORS["muted_text"],
            font=("Segoe UI", 8),
            anchor="e",
        ).pack(fill="x", pady=(3, 0))

        buttons = tk.Frame(action, bg=COLORS["surface"])
        buttons.grid(row=1, column=1, sticky="e", padx=(8, 16), pady=10)
        self.response_cancel_button = ttk.Button(
            buttons,
            text="توقف امن",
            style="Danger.TButton",
            command=self._cancel_operation,
            state="disabled",
        )
        self.response_cancel_button.pack(side="left", padx=(0, 8))
        self.response_start_button = ttk.Button(
            buttons,
            text="شروع پردازش و ساخت اکسل",
            style="Primary.TButton",
            command=self._start_response,
        )
        self.response_start_button.pack(side="left")

    def _build_uif_tab(self) -> None:
        tab = self.uif_tab
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)

        self.shahab_xlsx_var = tk.StringVar(value=self.settings["shahab_xlsx_path"])
        self.uif_output_var = tk.StringVar(value=self.settings["uif_output_dir"])
        self.uif_create_datetime_var = tk.StringVar(value=default_uif_create_datetime())
        self.uif_file_date_var = tk.StringVar(value=default_uif_file_date())
        self.uif_file_number_var = tk.StringVar(value=self.settings["uif_file_number"])
        self.uif_preview_var = tk.StringVar()
        self.uif_validation_var = tk.StringVar(value="فایل Excel دارای ستون SHAHAB_CODE را انتخاب کنید.")

        main = tk.Frame(tab, bg=COLORS["background"])
        main.grid(row=0, column=0, sticky="nsew", padx=14, pady=(12, 8))
        main.columnconfigure(0, weight=11, uniform="uif-columns")
        main.columnconfigure(1, weight=9, uniform="uif-columns")
        main.rowconfigure(0, weight=1)

        left = tk.Frame(main, bg=COLORS["background"])
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        right = tk.Frame(main, bg=COLORS["background"])
        right.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        source_card = self._card(left, "فایل اکسل و مقصد", step="گام ۱")
        source_card.pack(fill="x", pady=(0, 8))
        source = source_card.body  # type: ignore[attr-defined]
        self.shahab_xlsx_entry = self._path_field(
            source,
            "فایل Excel ورودی *",
            self.shahab_xlsx_var,
            "انتخاب Excel",
            self._browse_shahab_xlsx,
        )
        self.uif_output_entry = self._path_field(
            source,
            "پوشه خروجی UIF *",
            self.uif_output_var,
            "انتخاب پوشه",
            self._browse_uif_output,
        )
        self.uif_validation_label = tk.Label(
            source,
            textvariable=self.uif_validation_var,
            bg=COLORS["surface_alt"],
            fg=COLORS["muted_text"],
            anchor="e",
            justify="right",
            font=("Segoe UI", 8),
            padx=9,
            pady=6,
        )
        self.uif_validation_label.pack(fill="x")

        settings_card = self._card(left, "تنظیمات XML و نام فایل", step="گام ۲")
        settings_card.pack(fill="both", expand=True)
        settings = settings_card.body  # type: ignore[attr-defined]
        settings.columnconfigure(0, weight=1)
        settings.columnconfigure(1, weight=1)

        create_datetime = self._setting_field(
            settings, "CreateDateTime (شمسی) *", 0, 0, columnspan=2
        )
        self.uif_create_datetime_entry = ttk.Entry(
            create_datetime,
            textvariable=self.uif_create_datetime_var,
            justify="right",
        )
        self.uif_create_datetime_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(
            create_datetime,
            text="اکنون",
            style="Inline.TButton",
            command=lambda: self.uif_create_datetime_var.set(default_uif_create_datetime()),
        ).pack(side="left", padx=(0, 6))

        date_control = self._setting_field(
            settings, "تاریخ نام فایل (YYYY-MM-DD) *", 1, 0
        )
        self.uif_file_date_entry = ttk.Entry(
            date_control,
            textvariable=self.uif_file_date_var,
            justify="right",
        )
        self.uif_file_date_entry.pack(fill="x")

        number_control = self._setting_field(settings, "شماره پنج‌رقمی فایل *", 1, 1)
        self.uif_file_number_entry = ttk.Entry(
            number_control,
            textvariable=self.uif_file_number_var,
            justify="right",
        )
        self.uif_file_number_entry.pack(fill="x")

        preview_card = self._card(
            right,
            "پیش‌نمایش فایل UIF",
            "نام خروجی هم‌زمان با تغییر تاریخ و شماره به‌روزرسانی می‌شود.",
            "گام ۳",
        )
        preview_card.pack(fill="x", pady=(0, 8))
        preview = preview_card.body  # type: ignore[attr-defined]
        tk.Label(
            preview,
            text="نام فایل خروجی",
            bg=COLORS["surface"],
            fg=COLORS["secondary"],
            font=("Segoe UI", 8, "bold"),
            anchor="e",
        ).pack(fill="x", pady=(0, 3))
        tk.Label(
            preview,
            textvariable=self.uif_preview_var,
            bg=COLORS["surface_alt"],
            fg=COLORS["text"],
            font=("Consolas", 10),
            anchor="w",
            justify="left",
            padx=10,
            pady=10,
        ).pack(fill="x")

        contract_card = self._card(
            right,
            "قرارداد تبدیل",
            "فقط اولین Sheet خوانده می‌شود و Header می‌تواند در هر ردیفی باشد.",
        )
        contract_card.pack(fill="both", expand=True)
        contract = contract_card.body  # type: ignore[attr-defined]
        tk.Label(
            contract,
            text="ستون ضروری: SHAHAB_CODE",
            bg=COLORS["success_bg"],
            fg=COLORS["success"],
            font=("Segoe UI", 8, "bold"),
            anchor="e",
            padx=10,
            pady=7,
        ).pack(fill="x", pady=(0, 10))
        for number, title, description in (
            ("۱", "خواندن کدهای شهاب", "سلول خالی رد می‌شود و ترتیب سطرها حفظ می‌شود."),
            ("۲", "ساخت OfflineNahab", "BIC برابر SABCIRTHXXX و RecordCount واقعی ثبت می‌شود."),
            ("۳", "ثبت وضعیت فوت", "همه کدها با INVALID، 206 و person is dead نوشته می‌شوند."),
        ):
            row = tk.Frame(contract, bg=COLORS["surface"])
            row.pack(fill="x", pady=(0, 10))
            tk.Label(
                row,
                text=number,
                bg=COLORS["muted"],
                fg=COLORS["accent"],
                font=("Segoe UI", 9, "bold"),
                width=3,
                pady=4,
            ).pack(side="right", padx=(9, 0))
            text_frame = tk.Frame(row, bg=COLORS["surface"])
            text_frame.pack(side="right", fill="x", expand=True)
            tk.Label(
                text_frame,
                text=title,
                bg=COLORS["surface"],
                fg=COLORS["text"],
                font=("Segoe UI", 9, "bold"),
                anchor="e",
            ).pack(fill="x")
            tk.Label(
                text_frame,
                text=description,
                bg=COLORS["surface"],
                fg=COLORS["muted_text"],
                font=("Segoe UI", 8),
                anchor="e",
                justify="right",
                wraplength=330,
            ).pack(fill="x", pady=(2, 0))

        self._build_uif_action_bar(tab)
        self.uif_file_date_var.trace_add("write", lambda *_: self._update_uif_preview())
        self.uif_file_number_var.trace_add("write", lambda *_: self._update_uif_preview())
        self._update_uif_preview()

    def _build_uif_action_bar(self, tab: tk.Widget) -> None:
        action = tk.Frame(
            tab,
            bg=COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        action.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 12))
        action.columnconfigure(0, weight=1)

        self.uif_progress = ttk.Progressbar(action, maximum=100, mode="determinate")
        self.uif_progress.grid(row=0, column=0, columnspan=2, sticky="ew")
        status = tk.Frame(action, bg=COLORS["surface"])
        status.grid(row=1, column=0, sticky="nsew", padx=(16, 8), pady=12)
        self.uif_status_var = tk.StringVar(value="آماده برای ساخت فایل UIF")
        self.uif_detail_var = tk.StringVar(value="Excel و پوشه خروجی را انتخاب کنید.")
        self.uif_status_label = tk.Label(
            status,
            textvariable=self.uif_status_var,
            bg=COLORS["surface"],
            fg=COLORS["text"],
            font=("Segoe UI", 9, "bold"),
            anchor="e",
        )
        self.uif_status_label.pack(fill="x")
        tk.Label(
            status,
            textvariable=self.uif_detail_var,
            bg=COLORS["surface"],
            fg=COLORS["muted_text"],
            font=("Segoe UI", 8),
            anchor="e",
        ).pack(fill="x", pady=(3, 0))

        buttons = tk.Frame(action, bg=COLORS["surface"])
        buttons.grid(row=1, column=1, sticky="e", padx=(8, 16), pady=10)
        self.uif_cancel_button = ttk.Button(
            buttons,
            text="توقف امن",
            style="Danger.TButton",
            command=self._cancel_operation,
            state="disabled",
        )
        self.uif_cancel_button.pack(side="left", padx=(0, 8))
        self.uif_start_button = ttk.Button(
            buttons,
            text="شروع ساخت فایل UIF",
            style="Primary.TButton",
            command=self._start_uif,
        )
        self.uif_start_button.pack(side="left")

    def _browse_csv(self) -> None:
        selected = filedialog.askopenfilename(
            title="انتخاب فایل خروجی دیتابیس",
            filetypes=(("CSV files", "*.csv"), ("All files", "*.*")),
            initialdir=str(Path(self.csv_path_var.get()).parent)
            if self.csv_path_var.get()
            else None,
        )
        if not selected:
            return
        self.csv_path_var.set(selected)
        if not self.request_output_var.get().strip():
            self.request_output_var.set(str(Path(selected).parent / "req_output"))
        try:
            headers = inspect_csv_header(selected)
            self.csv_validation_var.set(
                f"فایل معتبر است؛ {len(headers)} ستون شناسایی شد و پنج ستون ضروری موجودند."
            )
            self.csv_validation_label.configure(
                fg=COLORS["success"], bg=COLORS["success_bg"]
            )
        except Exception as error:
            self.csv_validation_var.set(f"نیاز به اصلاح: {friendly_error(error)}")
            self.csv_validation_label.configure(
                fg=COLORS["error"], bg=COLORS["error_bg"]
            )

    def _browse_request_output(self) -> None:
        selected = filedialog.askdirectory(
            title="انتخاب پوشه خروجی Request",
            initialdir=self.request_output_var.get() or None,
        )
        if selected:
            self.request_output_var.set(selected)

    def _browse_response_input(self) -> None:
        selected = filedialog.askdirectory(
            title="انتخاب پوشه فایل‌های RES",
            initialdir=self.response_input_var.get() or None,
        )
        if not selected:
            return
        self.response_input_var.set(selected)
        if not self.response_output_var.get().strip():
            self.response_output_var.set(
                str(
                    Path(selected).parent
                    / f"dead_persons_{datetime.now():%Y%m%d_%H%M}.xlsx"
                )
            )

    def _browse_response_output(self) -> None:
        selected = filedialog.asksaveasfilename(
            title="انتخاب فایل Excel خروجی",
            defaultextension=".xlsx",
            filetypes=(("Excel workbook", "*.xlsx"),),
            initialfile=f"dead_persons_{datetime.now():%Y%m%d_%H%M}.xlsx",
            initialdir=str(Path(self.response_output_var.get()).parent)
            if self.response_output_var.get()
            else None,
        )
        if selected:
            self.response_output_var.set(selected)

    def _browse_shahab_xlsx(self) -> None:
        selected = filedialog.askopenfilename(
            title="انتخاب فایل Excel کدهای شهاب",
            filetypes=(("Excel workbook", "*.xlsx"), ("All files", "*.*")),
            initialdir=str(Path(self.shahab_xlsx_var.get()).parent)
            if self.shahab_xlsx_var.get()
            else None,
        )
        if not selected:
            return
        self.shahab_xlsx_var.set(selected)
        if not self.uif_output_var.get().strip():
            self.uif_output_var.set(str(Path(selected).parent / "uif_output"))
        try:
            info = inspect_shahab_xlsx(selected)
            self.uif_validation_var.set(
                f"فایل معتبر است؛ ستون SHAHAB_CODE در Sheet «{info.sheet_title}»، "
                f"ردیف {format_number(info.header_row)} پیدا شد."
            )
            self.uif_validation_label.configure(
                fg=COLORS["success"], bg=COLORS["success_bg"]
            )
        except Exception as error:
            self.uif_validation_var.set(f"نیاز به اصلاح: {friendly_error(error)}")
            self.uif_validation_label.configure(
                fg=COLORS["error"], bg=COLORS["error_bg"]
            )

    def _browse_uif_output(self) -> None:
        selected = filedialog.askdirectory(
            title="انتخاب پوشه خروجی UIF",
            initialdir=self.uif_output_var.get() or None,
        )
        if selected:
            self.uif_output_var.set(selected)

    def _update_uif_preview(self) -> None:
        try:
            number = int(self.uif_file_number_var.get().replace(",", "").strip())
            self.uif_preview_var.set(
                create_uif_output_file_name(self.uif_file_date_var.get().strip(), number)
            )
        except (TypeError, ValueError):
            self.uif_preview_var.set("تاریخ و شماره فایل را تکمیل کنید")

    def _update_request_preview(self) -> None:
        try:
            start = int(self.start_number_var.get().replace(",", "").strip())
            filename = create_output_file_name(
                self.file_date_var.get().strip(),
                self.file_prefix_var.get().strip(),
                start,
            )
            reference = f"{self.reference_prefix_var.get().strip()}00000001"
            self.request_preview_file_var.set(filename)
            self.request_preview_reference_var.set(reference)
        except (TypeError, ValueError):
            self.request_preview_file_var.set("تنظیمات نام‌گذاری را تکمیل کنید")
            self.request_preview_reference_var.set("—")

    def _request_config(self) -> RequestConfig:
        csv_value = self.csv_path_var.get().strip()
        output_value = self.request_output_var.get().strip()
        if not csv_value:
            self.csv_entry.focus_set()
            raise ValueError("فایل CSV را انتخاب کنید.")
        if not output_value:
            self.request_output_entry.focus_set()
            raise ValueError("پوشه خروجی را انتخاب کنید.")
        try:
            chunk_size = int(self.chunk_size_var.get().replace(",", "").strip())
        except ValueError as error:
            self.chunk_box.focus_set()
            raise ValueError("اندازه Chunk باید عدد صحیح باشد.") from error
        try:
            start_number = int(self.start_number_var.get().replace(",", "").strip())
        except ValueError as error:
            self.start_number_entry.focus_set()
            raise ValueError("شماره شروع باید عدد صحیح باشد.") from error
        return RequestConfig(
            csv_path=Path(csv_value),
            output_dir=Path(output_value),
            chunk_size=chunk_size,
            reference_prefix=self.reference_prefix_var.get(),
            file_date=self.file_date_var.get(),
            file_name_prefix=self.file_prefix_var.get(),
            start_file_number=start_number,
        )

    def _show_request_error(self, error: Exception) -> None:
        message = friendly_error(error)
        self.request_status_var.set("ورودی‌ها نیاز به اصلاح دارند")
        self.request_detail_var.set(message)
        self.request_status_label.configure(fg=COLORS["error"])
        self.bell()
        messagebox.showerror("ورودی نامعتبر", message)

    def _start_request(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        try:
            config = validate_request_config(self._request_config())
        except Exception as error:
            self._show_request_error(error)
            return

        first_output = config.output_dir / create_output_file_name(
            config.file_date,
            config.file_name_prefix,
            config.start_file_number,
        )
        if first_output.exists():
            self._show_request_error(
                FileExistsError(
                    "اولین فایل خروجی از قبل وجود دارد؛ پوشه، تاریخ یا شماره شروع را تغییر دهید."
                )
            )
            return

        self._save_settings()
        self.request_progress["value"] = 0
        self.request_status_var.set("در حال آماده‌سازی فایل‌های درخواست...")
        self.request_detail_var.set("لطفاً برنامه را نبندید؛ می‌توانید از توقف امن استفاده کنید.")
        self.request_status_label.configure(fg=COLORS["accent"])
        self._run_worker(
            "request",
            lambda progress, cancel: generate_request_files(
                config,
                progress=progress,
                cancel_event=cancel,
            ),
        )

    def _show_response_error(self, message: str, widget: tk.Widget | None = None) -> None:
        self.response_status_var.set("ورودی‌ها نیاز به اصلاح دارند")
        self.response_detail_var.set(message)
        self.response_status_label.configure(fg=COLORS["error"])
        if widget is not None:
            widget.focus_set()
        self.bell()
        messagebox.showerror("ورودی نامعتبر", message)

    def _start_response(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        input_value = self.response_input_var.get().strip()
        output_value = self.response_output_var.get().strip()
        if not input_value or not Path(input_value).is_dir():
            self._show_response_error(
                "پوشه معتبر فایل‌های RES را انتخاب کنید.", self.response_input_entry
            )
            return
        if not output_value:
            self._show_response_error(
                "مسیر فایل Excel را انتخاب کنید.", self.response_output_entry
            )
            return
        output_path = Path(output_value)
        if output_path.suffix.lower() != ".xlsx":
            output_path = output_path.with_suffix(".xlsx")
            self.response_output_var.set(str(output_path))
        if output_path.exists() and not messagebox.askyesno(
            "جایگزینی فایل",
            "فایل Excel انتخاب‌شده وجود دارد. آیا با خروجی جدید جایگزین شود؟",
        ):
            return

        self._save_settings()
        self.response_progress["value"] = 0
        self.response_status_var.set("در حال آماده‌سازی پردازش پاسخ‌ها...")
        self.response_detail_var.set("فایل‌ها به‌ترتیب پردازش و سپس Excel ساخته می‌شود.")
        self.response_status_label.configure(fg=COLORS["accent"])
        self._run_worker(
            "response",
            lambda progress, cancel: process_response_directory(
                input_value,
                output_path,
                progress=progress,
                cancel_event=cancel,
            ),
        )

    def _show_uif_error(self, error: Exception, widget: tk.Widget | None = None) -> None:
        message = friendly_error(error)
        self.uif_status_var.set("ورودی‌ها نیاز به اصلاح دارند")
        self.uif_detail_var.set(message)
        self.uif_status_label.configure(fg=COLORS["error"])
        if widget is not None:
            widget.focus_set()
        self.bell()
        messagebox.showerror("ورودی نامعتبر", message)

    def _uif_config(self) -> UifConfig:
        xlsx_value = self.shahab_xlsx_var.get().strip()
        output_value = self.uif_output_var.get().strip()
        if not xlsx_value:
            self.shahab_xlsx_entry.focus_set()
            raise ValueError("فایل Excel کدهای شهاب را انتخاب کنید.")
        if not output_value:
            self.uif_output_entry.focus_set()
            raise ValueError("پوشه خروجی UIF را انتخاب کنید.")
        try:
            file_number = int(
                self.uif_file_number_var.get().replace(",", "").strip()
            )
        except ValueError as error:
            self.uif_file_number_entry.focus_set()
            raise ValueError("شماره فایل UIF باید عدد صحیح باشد.") from error
        return UifConfig(
            xlsx_path=Path(xlsx_value),
            output_dir=Path(output_value),
            create_date_time=self.uif_create_datetime_var.get(),
            file_date=self.uif_file_date_var.get(),
            file_number=file_number,
        )

    def _start_uif(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        try:
            config = validate_uif_config(self._uif_config())
            inspect_shahab_xlsx(config.xlsx_path)
        except Exception as error:
            self._show_uif_error(error)
            return

        output_path = config.output_dir / create_uif_output_file_name(
            config.file_date,
            config.file_number,
        )
        if output_path.exists():
            self._show_uif_error(
                FileExistsError(
                    "فایل UIF با این نام وجود دارد؛ تاریخ، شماره یا پوشه خروجی را تغییر دهید."
                ),
                self.uif_file_number_entry,
            )
            return

        self._save_settings()
        self.uif_progress["value"] = 0
        self.uif_status_var.set("در حال آماده‌سازی فایل UIF...")
        self.uif_detail_var.set("کدهای شهاب از اولین Sheet خوانده می‌شوند.")
        self.uif_status_label.configure(fg=COLORS["accent"])
        self._run_worker(
            "uif",
            lambda progress, cancel: generate_uif_file(
                config,
                progress=progress,
                cancel_event=cancel,
            ),
        )

    def _run_worker(
        self,
        operation: str,
        target: Callable[[Callable[..., None], threading.Event], Any],
    ) -> None:
        self.active_operation = operation
        self.cancel_event = threading.Event()
        self._set_busy(True)

        def progress(percent: float, message: str, details: dict[str, Any]) -> None:
            self.event_queue.put(("progress", (operation, percent, message, details)))

        def run() -> None:
            try:
                assert self.cancel_event is not None
                result = target(progress, self.cancel_event)
                self.event_queue.put(("done", (operation, result)))
            except OperationCancelled:
                self.event_queue.put(("cancelled", operation))
            except Exception as error:
                logging.error("Operation failed\n%s", traceback.format_exc())
                self.event_queue.put(("error", (operation, error)))

        self.worker = threading.Thread(target=run, daemon=False)
        self.worker.start()

    def _set_busy(self, busy: bool) -> None:
        start_state = "disabled" if busy else "normal"
        cancel_state = "normal" if busy else "disabled"
        self.request_start_button.configure(state=start_state)
        self.response_start_button.configure(state=start_state)
        self.uif_start_button.configure(state=start_state)
        self.request_cancel_button.configure(
            state=cancel_state if self.active_operation == "request" else "disabled"
        )
        self.response_cancel_button.configure(
            state=cancel_state if self.active_operation == "response" else "disabled"
        )
        self.uif_cancel_button.configure(
            state=cancel_state if self.active_operation == "uif" else "disabled"
        )

    def _cancel_operation(self) -> None:
        if self.cancel_event is None or self.cancel_event.is_set():
            return
        if not messagebox.askyesno(
            "توقف عملیات",
            "عملیات متوقف شود؟ فایل ناقص فعلی حذف خواهد شد.",
        ):
            return
        self.cancel_event.set()
        if self.active_operation == "request":
            self.request_status_var.set("در حال توقف امن...")
            self.request_cancel_button.configure(state="disabled")
        elif self.active_operation == "response":
            self.response_status_var.set("در حال توقف امن...")
            self.response_cancel_button.configure(state="disabled")
        else:
            self.uif_status_var.set("در حال توقف امن...")
            self.uif_cancel_button.configure(state="disabled")

    def _drain_events(self) -> None:
        try:
            while True:
                event, payload = self.event_queue.get_nowait()
                if event == "progress":
                    self._handle_progress(*payload)
                elif event == "done":
                    self._handle_done(*payload)
                elif event == "cancelled":
                    self._handle_cancelled(payload)
                elif event == "error":
                    self._handle_error(*payload)
        except queue.Empty:
            pass

        if self.closing and (self.worker is None or not self.worker.is_alive()):
            self.destroy()
            return
        self.after(100, self._drain_events)

    def _handle_progress(
        self,
        operation: str,
        percent: float,
        _message: str,
        details: dict[str, Any],
    ) -> None:
        if operation == "request":
            self.request_progress["value"] = percent
            self.request_status_var.set("در حال ساخت فایل‌های درخواست...")
            self.request_detail_var.set(
                "خوانده‌شده: {read}  |  معتبر: {valid}  |  ردشده: {skipped}  |  فایل: {files}".format(
                    read=format_number(details.get("records_read", 0)),
                    valid=format_number(details.get("valid_records", 0)),
                    skipped=format_number(details.get("skipped_records", 0)),
                    files=format_number(details.get("files", 0)),
                )
            )
        elif operation == "response":
            self.response_progress["value"] = percent
            self.response_status_var.set("در حال پردازش پاسخ‌های نهاب...")
            self.response_detail_var.set(
                "فایل: {current}/{total}  |  پاسخ: {responses}  |  فوت‌شده: {dead}  |  خطا: {failed}".format(
                    current=format_number(details.get("current_file", 0)),
                    total=format_number(details.get("total_files", 0)),
                    responses=format_number(details.get("responses", 0)),
                    dead=format_number(details.get("dead", 0)),
                    failed=format_number(details.get("failed", 0)),
                )
            )
        else:
            self.uif_progress["value"] = percent
            self.uif_status_var.set("در حال ساخت فایل UIF...")
            self.uif_detail_var.set(
                "ردیف خوانده‌شده: {rows}  |  کد شهاب: {records}".format(
                    rows=format_number(details.get("rows_read", 0)),
                    records=format_number(details.get("records", 0)),
                )
            )

    def _handle_done(self, operation: str, result: Any) -> None:
        self._finish_operation()
        if operation == "request" and isinstance(result, RequestResult):
            self.request_progress["value"] = 100
            self.request_status_var.set("فایل‌های درخواست با موفقیت ساخته شدند")
            self.request_status_label.configure(fg=COLORS["success"])
            self.request_detail_var.set(
                f"معتبر: {format_number(result.valid_records)}  |  "
                f"ردشده: {format_number(result.skipped_records)}  |  "
                f"فایل خروجی: {format_number(len(result.created_files))}"
            )
            report_text = (
                f"تعداد فایل‌ها: {format_number(len(result.created_files))}\n"
                f"رکورد معتبر: {format_number(result.valid_records)}\n"
                f"رکورد ردشده: {format_number(result.skipped_records)}"
            )
            if result.skipped_report:
                report_text += f"\nگزارش رکوردهای ردشده:\n{result.skipped_report}"
            if messagebox.askyesno(
                "عملیات موفق",
                report_text + "\n\nپوشه خروجی باز شود؟",
            ):
                open_in_file_manager(Path(self.request_output_var.get()))
        elif operation == "response" and isinstance(result, ResponseResult):
            self.response_progress["value"] = 100
            status = (
                "پردازش با هشدار تکمیل شد"
                if result.failed
                else "فایل Excel با موفقیت ساخته شد"
            )
            self.response_status_var.set(status)
            self.response_status_label.configure(
                fg=COLORS["warning"] if result.failed else COLORS["success"]
            )
            self.response_detail_var.set(
                f"پاسخ: {format_number(result.responses)}  |  "
                f"فوت‌شده: {format_number(result.dead)}  |  "
                f"فایل ناموفق: {format_number(result.failed)}"
            )
            if messagebox.askyesno(
                "پایان پردازش",
                f"فایل‌های RES: {format_number(result.files)}\n"
                f"PersonResponse: {format_number(result.responses)}\n"
                f"افراد فوت‌شده: {format_number(result.dead)}\n"
                f"فایل ناموفق: {format_number(result.failed)}\n\n"
                f"خروجی:\n{result.output_path}\n\nپوشه خروجی باز شود؟",
            ):
                open_in_file_manager(result.output_path)
        elif operation == "uif" and isinstance(result, UifResult):
            self.uif_progress["value"] = 100
            self.uif_status_var.set("فایل UIF با موفقیت ساخته شد")
            self.uif_status_label.configure(fg=COLORS["success"])
            self.uif_detail_var.set(
                f"کد شهاب: {format_number(result.records)}  |  "
                f"Sheet: {result.source_sheet}"
            )
            if messagebox.askyesno(
                "عملیات موفق",
                f"تعداد کد شهاب: {format_number(result.records)}\n"
                f"خروجی:\n{result.output_path}\n\nپوشه خروجی باز شود؟",
            ):
                open_in_file_manager(result.output_path)

    def _handle_cancelled(self, operation: str) -> None:
        self._finish_operation()
        if operation == "request":
            self.request_status_var.set("عملیات ساخت فایل‌ها متوقف شد")
            self.request_status_label.configure(fg=COLORS["warning"])
            self.request_detail_var.set(
                "فایل ناقص حذف شد؛ فایل‌های کامل قبلی باقی مانده‌اند."
            )
        elif operation == "response":
            self.response_status_var.set("پردازش پاسخ‌ها متوقف شد")
            self.response_status_label.configure(fg=COLORS["warning"])
            self.response_detail_var.set("فایل Excel ناقص حذف شد.")
        else:
            self.uif_status_var.set("ساخت فایل UIF متوقف شد")
            self.uif_status_label.configure(fg=COLORS["warning"])
            self.uif_detail_var.set("فایل UIF ناقص حذف شد.")
        messagebox.showinfo("توقف عملیات", "عملیات با موفقیت متوقف شد.")

    def _handle_error(self, operation: str, error: Exception) -> None:
        self._finish_operation()
        message = friendly_error(error)
        if operation == "request":
            self.request_status_var.set("ساخت فایل‌های درخواست ناموفق بود")
            self.request_detail_var.set(message)
            self.request_status_label.configure(fg=COLORS["error"])
        elif operation == "response":
            self.response_status_var.set("پردازش پاسخ‌ها ناموفق بود")
            self.response_detail_var.set(message)
            self.response_status_label.configure(fg=COLORS["error"])
        else:
            self.uif_status_var.set("ساخت فایل UIF ناموفق بود")
            self.uif_detail_var.set(message)
            self.uif_status_label.configure(fg=COLORS["error"])
        messagebox.showerror(
            "خطای پردازش",
            f"{message}\n\nجزئیات فنی در فایل log برنامه ذخیره شد.",
        )

    def _finish_operation(self) -> None:
        self.active_operation = None
        self.cancel_event = None
        self.worker = None
        self._set_busy(False)

    def _on_close(self) -> None:
        self._save_settings()
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(
                "بستن برنامه",
                "عملیات در حال اجراست. عملیات متوقف و سپس برنامه بسته شود؟",
            ):
                return
            self.closing = True
            if self.cancel_event:
                self.cancel_event.set()
            self.request_start_button.configure(state="disabled")
            self.response_start_button.configure(state="disabled")
            self.uif_start_button.configure(state="disabled")
            self.request_cancel_button.configure(state="disabled")
            self.response_cancel_button.configure(state="disabled")
            self.uif_cancel_button.configure(state="disabled")
            return
        self.destroy()


def main() -> None:
    app = DeathOpreatorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
