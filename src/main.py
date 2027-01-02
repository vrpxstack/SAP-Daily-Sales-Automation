import logging
import os
import re
import sqlite3
import threading
import tkinter as tk
from datetime import date, datetime, timedelta
from logging.handlers import RotatingFileHandler
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from config import (
    CONFIG_FILE,
    PROJECT_ROOT,
    ReportDefinition,
    discover_reports,
    get_batch_size,
    get_cleaner_rules,
    get_primary_sales_report_name,
    get_project_path,
    load_config,
    load_sql,  # noqa: F401 - retained for callers importing from main
    prepare_sql,  # noqa: F401 - retained for tests importing from main
    run_reports,
    save_config,
    set_report_scheduled,
)
from migrations import get_schema_version
from sqlite_store import (
    clean_database_runs,
    database_path,
    export_consolidated_fy_to_excel,
    export_run_to_excel,
    export_runs_to_csv,
    export_runs_to_excel,
    get_latest_completed_run,
    list_completed_runs,
    list_fy_labels,
    list_report_names,
)

logger = logging.getLogger(__name__)
APP_LOG_FILE = PROJECT_ROOT / "logs" / "app.log"
EXPORT_FORMAT_EXCEL = "Excel (.xlsx)"
EXPORT_FORMAT_CSV = "CSV (.csv)"


def configure_logging() -> None:
    APP_LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    root_logger = logging.getLogger()
    if root_logger.handlers:
        return
    handler = RotatingFileHandler(
        APP_LOG_FILE,
        maxBytes=2 * 1024 * 1024,
        backupCount=3,
        encoding="utf-8",
    )
    handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s")
    )
    root_logger.setLevel(logging.INFO)
    root_logger.addHandler(handler)


def parse_date_range(from_text: str, to_text: str) -> tuple[date, date]:
    try:
        from_date = datetime.strptime(from_text.strip(), "%Y-%m-%d").date()
        to_date = datetime.strptime(to_text.strip(), "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError("Please enter valid dates in YYYY-MM-DD format.") from exc
    if from_date > to_date:
        raise ValueError("From Date cannot be later than To Date.")
    return from_date, to_date


def _safe_filename_stem(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", name.strip()).strip("_")
    return cleaned or "Report"


class SAPDailySalesApp(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("SAP Daily Sales Automation")
        self.geometry("860x720")
        self.minsize(680, 560)

        self.config_data = None
        self.is_running = False
        self.last_run_result = None
        self._closing = False

        self.discovered_reports: list[ReportDefinition] = []
        self.report_run_vars: dict[str, tk.BooleanVar] = {}
        self.report_sched_vars: dict[str, tk.BooleanVar] = {}
        self._report_row_widgets: list[tk.Widget] = []

        self.from_date_var = tk.StringVar()
        self.to_date_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready")

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.create_widgets()
        self.set_default_dates()
        self.refresh_reports_list()
        self.refresh_export_reports()

    # -----------------------------------------------------
    # GUI
    # -----------------------------------------------------

    def create_widgets(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        run_tab = ttk.Frame(self.notebook, padding=16)
        export_tab = ttk.Frame(self.notebook, padding=16)
        database_tab = ttk.Frame(self.notebook, padding=16)
        self.notebook.add(run_tab, text="SAP Extraction")
        self.notebook.add(export_tab, text="Data Export")
        self.notebook.add(database_tab, text="Database Location")
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        self._build_extraction_tab(run_tab)
        self._build_export_tab(export_tab)
        self._build_database_tab(database_tab)

        # Shared status/progress bar visible across all tabs.
        status_bar = ttk.Frame(self, padding=(12, 4, 12, 10))
        status_bar.pack(fill="x")
        self.progress = ttk.Progressbar(status_bar, mode="indeterminate")
        self.progress.pack(fill="x", pady=(0, 4))
        ttk.Label(status_bar, textvariable=self.status_var).pack(anchor="w")

        self._action_buttons = [
            self.run_button,
            self.export_button,
            self.select_all_button,
            self.clear_all_button,
            self.refresh_reports_button,
            self.refresh_export_button,
            self.use_latest_dates_button,
            self.clean_button,
            self.export_selected_button,
            self.export_fy_button,
            self.save_db_button,
        ]

    def _build_extraction_tab(self, main_frame):
        ttk.Label(
            main_frame, text="SAP Daily Sales Automation", font=("Segoe UI", 18, "bold")
        ).pack(anchor="w", pady=(0, 4))
        ttk.Label(
            main_frame, text="SAP HANA Report Extraction (sql/ auto-discovery)", font=("Segoe UI", 10)
        ).pack(anchor="w", pady=(0, 12))

        date_frame = ttk.LabelFrame(main_frame, text="Report Date Range", padding=12)
        date_frame.pack(fill="x", pady=(0, 10))
        ttk.Label(date_frame, text="From Date (YYYY-MM-DD)").grid(row=0, column=0, sticky="w", padx=5, pady=5)
        ttk.Entry(date_frame, textvariable=self.from_date_var, width=20).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        ttk.Label(date_frame, text="To Date (YYYY-MM-DD)").grid(row=1, column=0, sticky="w", padx=5, pady=5)
        ttk.Entry(date_frame, textvariable=self.to_date_var, width=20).grid(row=1, column=1, sticky="w", padx=5, pady=5)
        ttk.Button(date_frame, text="Previous Day", command=self.set_default_dates).grid(
            row=0, column=2, rowspan=2, padx=15
        )

        reports_frame = ttk.LabelFrame(main_frame, text="SQL Queries to Run (from sql/)", padding=10)
        reports_frame.pack(fill="x", pady=(0, 10))

        toolbar = ttk.Frame(reports_frame)
        toolbar.pack(fill="x", pady=(0, 6))
        self.select_all_button = ttk.Button(toolbar, text="Select All", command=lambda: self._set_all_run_checks(True))
        self.select_all_button.pack(side="left", padx=(0, 6))
        self.clear_all_button = ttk.Button(toolbar, text="Clear", command=lambda: self._set_all_run_checks(False))
        self.clear_all_button.pack(side="left", padx=(0, 6))
        self.refresh_reports_button = ttk.Button(toolbar, text="Refresh sql/", command=self.refresh_reports_list)
        self.refresh_reports_button.pack(side="left", padx=(0, 12))
        ttk.Label(
            toolbar,
            text="Ticked run sequentially; 'Daily' toggles scheduled runs.",
            foreground="#555555",
        ).pack(side="left")

        list_container = ttk.Frame(reports_frame)
        list_container.pack(fill="x")
        self.reports_canvas = tk.Canvas(list_container, height=120, highlightthickness=0, borderwidth=0)
        reports_scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=self.reports_canvas.yview)
        self.reports_inner = ttk.Frame(self.reports_canvas)
        self.reports_inner.bind(
            "<Configure>",
            lambda _e: self.reports_canvas.configure(scrollregion=self.reports_canvas.bbox("all")),
        )
        self._reports_window_id = self.reports_canvas.create_window((0, 0), window=self.reports_inner, anchor="nw")
        self.reports_canvas.bind(
            "<Configure>",
            lambda event: self.reports_canvas.itemconfigure(self._reports_window_id, width=event.width),
        )
        self.reports_canvas.configure(yscrollcommand=reports_scrollbar.set)
        self.reports_canvas.pack(side="left", fill="both", expand=True)
        reports_scrollbar.pack(side="right", fill="y")

        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill="x", pady=8)
        self.run_button = ttk.Button(action_frame, text="Run Selected Reports", command=self.start_report)
        self.run_button.pack(side="left", padx=(0, 10))
        self.export_button = ttk.Button(action_frame, text="Quick Export Last Run", command=self.export_last_run)
        self.export_button.pack(side="left", padx=(0, 10))
        ttk.Button(action_frame, text="Exit", command=self._on_close).pack(side="left")

        log_frame = ttk.LabelFrame(main_frame, text="Activity Log", padding=10)
        log_frame.pack(fill="both", expand=True, pady=(6, 0))
        self.log_text = tk.Text(log_frame, height=9, wrap="word", state="disabled", font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)
        scrollbar = ttk.Scrollbar(self.log_text, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)

    def _build_export_tab(self, parent):
        yesterday = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")
        ttk.Label(parent, text="Export data stored in SQLite", font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(0, 6))
        ttk.Label(
            parent,
            text="Choose a SQL report, date range, data type, and export format (Excel or CSV). Files are only created when you export.",
            wraplength=760,
        ).pack(anchor="w", pady=(0, 14))

        form = ttk.LabelFrame(parent, text="Export Selection", padding=15)
        form.pack(fill="x")
        self.export_report_var = tk.StringVar()
        self.export_latest_var = tk.StringVar(value="No completed runs yet")
        self.export_from_var = tk.StringVar(value=yesterday)
        self.export_to_var = tk.StringVar(value=yesterday)
        self.export_type_var = tk.StringVar(value="RAW")
        self.export_format_var = tk.StringVar(value=EXPORT_FORMAT_EXCEL)

        ttk.Label(form, text="Report").grid(row=0, column=0, sticky="w", padx=5, pady=7)
        self.export_report_combo = ttk.Combobox(
            form, textvariable=self.export_report_var, values=(), state="readonly", width=34
        )
        self.export_report_combo.grid(row=0, column=1, sticky="w", padx=5, pady=7)
        self.export_report_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_export_report_changed())
        self.refresh_export_button = ttk.Button(form, text="Refresh", command=self.refresh_export_reports)
        self.refresh_export_button.grid(row=0, column=2, sticky="w", padx=5, pady=7)

        ttk.Label(form, text="Latest Run").grid(row=1, column=0, sticky="w", padx=5, pady=7)
        ttk.Label(form, textvariable=self.export_latest_var, foreground="#444444").grid(
            row=1, column=1, sticky="w", padx=5, pady=7
        )
        self.use_latest_dates_button = ttk.Button(
            form, text="Use Latest Dates", command=self.apply_latest_run_dates
        )
        self.use_latest_dates_button.grid(row=1, column=2, sticky="w", padx=5, pady=7)

        ttk.Label(form, text="From Date (YYYY-MM-DD)").grid(row=2, column=0, sticky="w", padx=5, pady=7)
        ttk.Entry(form, textvariable=self.export_from_var, width=18).grid(row=2, column=1, sticky="w", padx=5, pady=7)
        ttk.Label(form, text="To Date (YYYY-MM-DD)").grid(row=3, column=0, sticky="w", padx=5, pady=7)
        ttk.Entry(form, textvariable=self.export_to_var, width=18).grid(row=3, column=1, sticky="w", padx=5, pady=7)

        ttk.Label(form, text="Data Type").grid(row=4, column=0, sticky="w", padx=5, pady=7)
        self.export_type_combo = ttk.Combobox(
            form, textvariable=self.export_type_var, values=("RAW", "CLEANED"), state="readonly", width=15
        )
        self.export_type_combo.grid(row=4, column=1, sticky="w", padx=5, pady=7)

        ttk.Label(form, text="Export Format").grid(row=5, column=0, sticky="w", padx=5, pady=7)
        self.export_format_combo = ttk.Combobox(
            form,
            textvariable=self.export_format_var,
            values=(EXPORT_FORMAT_EXCEL, EXPORT_FORMAT_CSV),
            state="readonly",
            width=18,
        )
        self.export_format_combo.grid(row=5, column=1, sticky="w", padx=5, pady=7)

        button_row = ttk.Frame(form)
        button_row.grid(row=6, column=0, columnspan=3, sticky="w", padx=5, pady=(14, 5))
        self.clean_button = ttk.Button(button_row, text="Run Cleaner for Selected Dates", command=self.start_cleaner)
        self.clean_button.pack(side="left", padx=(0, 10))
        self.export_selected_button = ttk.Button(button_row, text="Export to File", command=self.export_selected_data)
        self.export_selected_button.pack(side="left", padx=(0, 10))
        self.export_fy_button = ttk.Button(button_row, text="Export Consolidated FY", command=self.export_consolidated_fy)
        self.export_fy_button.pack(side="left")

        ttk.Label(
            parent,
            text=(
                "All SQL reports store RAW records in SQLite. Cleaning and Consolidated FY export apply to the "
                "primary Item-wise Sales report; other report types export directly from RAW history as Excel (.xlsx) or CSV (.csv)."
            ),
            foreground="#666666",
            wraplength=760,
        ).pack(anchor="w", pady=16)

    def _build_database_tab(self, parent):
        ttk.Label(parent, text="SQLite Database Management", font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(0, 8))
        ttk.Label(
            parent,
            text="Choose where the application's SQLite database is stored. The database is kept outside the source/tools folders.",
        ).pack(anchor="w", pady=(0, 18))
        frame = ttk.LabelFrame(parent, text="Active Database File", padding=15)
        frame.pack(fill="x")
        self.database_location_var = tk.StringVar()
        self.database_new_location_var = tk.StringVar()
        ttk.Label(frame, text="Current location").grid(row=0, column=0, sticky="w", padx=5, pady=6)
        ttk.Label(frame, textvariable=self.database_location_var, wraplength=650).grid(
            row=1, column=0, columnspan=3, sticky="w", padx=5, pady=6
        )
        ttk.Label(frame, text="New database location").grid(row=2, column=0, sticky="w", padx=5, pady=(14, 6))
        ttk.Entry(frame, textvariable=self.database_new_location_var, width=72).grid(
            row=3, column=0, sticky="ew", padx=5, pady=6
        )
        ttk.Button(frame, text="Browse...", command=self.browse_database_location).grid(row=3, column=1, padx=5, pady=6)
        self.save_db_button = ttk.Button(
            frame, text="Save Database Location", command=self.save_database_location
        )
        self.save_db_button.grid(row=4, column=0, sticky="w", padx=5, pady=(12, 5))
        frame.columnconfigure(0, weight=1)
        ttk.Label(
            parent,
            text=(
                "If the selected file does not exist, the current database will be safely copied to the new location. "
                "If the selected file already exists, the application will switch to it without overwriting either database. "
                "Close other instances of this application before changing the database location."
            ),
            foreground="#666666",
            wraplength=700,
            justify="left",
        ).pack(anchor="w", pady=18)
        self.refresh_database_location()

    # -----------------------------------------------------
    # STATE & HELPERS
    # -----------------------------------------------------

    def _on_close(self):
        if self.is_running and not messagebox.askyesno(
            "Operation in Progress",
            "An operation is currently running. Closing now may interrupt it. Exit anyway?",
        ):
            return
        self._closing = True
        self.destroy()

    def _schedule_ui(self, callback):
        if self._closing:
            return
        try:
            self.after(0, callback)
        except (tk.TclError, RuntimeError):
            pass

    def _set_busy(self, busy: bool):
        self.is_running = busy
        state = "disabled" if busy else "normal"
        for button in self._action_buttons:
            button.configure(state=state)
        for widget in self._report_row_widgets:
            widget.configure(state=state)
        if not busy:
            self._update_export_controls_for_report()
        if busy:
            self.progress.start(10)
        else:
            self.progress.stop()

    def _on_tab_changed(self, _event=None):
        if self.is_running:
            return
        try:
            current = self.notebook.tab(self.notebook.select(), "text")
        except tk.TclError:
            return
        if current == "Data Export":
            self.refresh_export_reports()

    def _output_dir(self, config) -> Path:
        configured = config.get("output", {}).get("base_directory", "output")
        return get_project_path(configured)

    def _format_error(self, exc: Exception) -> str:
        return f"{type(exc).__name__}: {exc}\n\nDetails were logged to:\n{APP_LOG_FILE}"

    def current_config(self):
        return self.config_data if self.config_data is not None else load_config(CONFIG_FILE)

    def _load_optional_config(self) -> dict:
        if self.config_data is not None:
            return self.config_data
        if CONFIG_FILE.exists():
            return load_config(CONFIG_FILE)
        return {}

    def set_default_dates(self):
        yesterday = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")
        self.from_date_var.set(yesterday)
        self.to_date_var.set(yesterday)

    def validate_dates(self):
        return parse_date_range(self.from_date_var.get(), self.to_date_var.get())

    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{timestamp}] {message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def update_status(self, message):
        self.status_var.set(message)
        self.log(message)

    # -----------------------------------------------------
    # REPORT DISCOVERY & SELECTION
    # -----------------------------------------------------

    def refresh_reports_list(self):
        previous_checks = {key: var.get() for key, var in self.report_run_vars.items()}
        for child in self.reports_inner.winfo_children():
            child.destroy()
        self._report_row_widgets.clear()
        self.report_run_vars.clear()
        self.report_sched_vars.clear()

        try:
            config = self._load_optional_config()
            self.discovered_reports = discover_reports(config, project_root=PROJECT_ROOT)
        except Exception as exc:
            self.discovered_reports = []
            ttk.Label(
                self.reports_inner,
                text=f"Could not scan sql/ folder: {exc}",
                foreground="#a00000",
            ).pack(anchor="w", padx=4, pady=4)
            return

        if not self.discovered_reports:
            ttk.Label(
                self.reports_inner,
                text="No runnable .sql files found in sql/ (files ending in .example.sql are skipped).",
                foreground="#666666",
            ).pack(anchor="w", padx=4, pady=4)
            return

        for row_idx, report in enumerate(self.discovered_reports):
            row = ttk.Frame(self.reports_inner)
            row.pack(fill="x", padx=2, pady=2)

            run_default = previous_checks.get(
                report.key,
                report.has_date_tokens or (not report.require_date_tokens),
            )
            run_var = tk.BooleanVar(value=run_default)
            sched_var = tk.BooleanVar(value=report.scheduled)
            self.report_run_vars[report.key] = run_var
            self.report_sched_vars[report.key] = sched_var

            if report.is_sales:
                kind_tag = "Sales + Reconcile"
            elif not report.require_date_tokens:
                kind_tag = "Raw SQL - No Date"
            else:
                kind_tag = "Raw SQL"
            if report.require_date_tokens and not report.has_date_tokens:
                kind_tag = f"{kind_tag} - Missing @@FROM_DATE@@/@@TO_DATE@@"
            display_path = (
                report.sql_path.name
                if report.require_date_tokens
                else f"{report.sql_path.parent.name}/{report.sql_path.name}"
            )
            label_text = f"{report.name}  ({display_path})  [{kind_tag}]"
            run_cb = ttk.Checkbutton(row, text=label_text, variable=run_var)
            run_cb.pack(side="left", anchor="w")

            sched_cb = ttk.Checkbutton(
                row,
                text="Daily",
                variable=sched_var,
                command=lambda k=report.key: self.on_toggle_schedule(k),
            )
            sched_cb.pack(side="right", padx=(8, 4))

            widget_state = "disabled" if self.is_running else "normal"
            run_cb.configure(state=widget_state)
            sched_cb.configure(state=widget_state)
            self._report_row_widgets.extend((run_cb, sched_cb))

    def _set_all_run_checks(self, checked: bool):
        for var in self.report_run_vars.values():
            var.set(checked)

    def on_toggle_schedule(self, report_key: str):
        if self.is_running:
            return
        var = self.report_sched_vars.get(report_key)
        if var is None:
            return
        desired = bool(var.get())
        try:
            config = load_config(CONFIG_FILE)
            updated = set_report_scheduled(
                config, report_key, desired, config_file=CONFIG_FILE, project_root=PROJECT_ROOT
            )
            self.config_data = updated
            state_label = "enabled in" if desired else "excluded from"
            self.update_status(f"Report '{report_key}' {state_label} daily schedule.")
        except Exception as exc:
            var.set(not desired)
            messagebox.showerror("Daily Schedule", f"Could not update daily schedule setting.\n\n{exc}")

    # -----------------------------------------------------
    # EXPORT REPORT SELECTION
    # -----------------------------------------------------

    def _sales_report_names(self, config: dict) -> set[str]:
        names = {get_primary_sales_report_name(config, project_root=PROJECT_ROOT)}
        for report in discover_reports(config, project_root=PROJECT_ROOT):
            if report.is_sales:
                names.add(report.name)
        return names

    def refresh_export_reports(self):
        if not hasattr(self, "export_report_combo"):
            return
        try:
            config = self._load_optional_config()
            discovered = discover_reports(config, project_root=PROJECT_ROOT)
            db_path = database_path(config, PROJECT_ROOT)
            db_names = list_report_names(db_path)
        except Exception:
            discovered = []
            db_names = []

        ordered: list[str] = []
        seen: set[str] = set()
        for report in discovered:
            if report.name not in seen:
                seen.add(report.name)
                ordered.append(report.name)
        for name in db_names:
            if name not in seen:
                seen.add(name)
                ordered.append(name)

        self.export_report_combo.configure(values=tuple(ordered))
        current = self.export_report_var.get()
        if current in ordered:
            selected = current
        elif ordered:
            selected = ordered[0]
        else:
            selected = ""
        self.export_report_var.set(selected)
        self._on_export_report_changed()

    def _on_export_report_changed(self):
        self._update_export_controls_for_report()
        self._refresh_latest_run_label()

    def _update_export_controls_for_report(self):
        if not hasattr(self, "export_type_combo"):
            return
        selected = self.export_report_var.get().strip()
        try:
            config = self._load_optional_config()
            is_sales = (not selected) or (selected in self._sales_report_names(config))
        except Exception:
            is_sales = True

        if is_sales:
            self.export_type_combo.configure(values=("RAW", "CLEANED"))
            if not self.is_running:
                self.clean_button.configure(state="normal")
        else:
            self.export_type_combo.configure(values=("RAW",))
            if self.export_type_var.get() != "RAW":
                self.export_type_var.set("RAW")
            self.clean_button.configure(state="disabled")

    def _refresh_latest_run_label(self):
        if not hasattr(self, "export_latest_var"):
            return
        selected = self.export_report_var.get().strip() or None
        try:
            config = self._load_optional_config()
            db_path = database_path(config, PROJECT_ROOT)
            latest = get_latest_completed_run(db_path, report_name=selected)
        except Exception:
            latest = None
        self._latest_export_run = latest
        if latest:
            self.export_latest_var.set(
                f"{latest['from_date']} to {latest['to_date']} ({latest['row_count']:,} rows)"
            )
        else:
            self.export_latest_var.set("No completed runs yet")

    def apply_latest_run_dates(self):
        self._refresh_latest_run_label()
        latest = getattr(self, "_latest_export_run", None)
        if not latest:
            messagebox.showinfo("Latest Run", "No completed extraction runs exist yet for the selected report.")
            return
        self.export_from_var.set(latest["from_date"])
        self.export_to_var.set(latest["to_date"])

    # -----------------------------------------------------
    # DATABASE LOCATION
    # -----------------------------------------------------

    def refresh_database_location(self):
        try:
            config = self.current_config()
            path = database_path(config, PROJECT_ROOT)
            schema_info = ""
            if path.is_file():
                conn = sqlite3.connect(str(path), timeout=5)
                try:
                    ver = get_schema_version(conn)
                    schema_info = f" (schema v{ver})"
                finally:
                    conn.close()
            self.database_location_var.set(f"{path}{schema_info}")
            self.database_new_location_var.set(str(path))
        except Exception as exc:
            self.database_location_var.set(f"Unable to read configuration: {exc}")

    def browse_database_location(self):
        current = self.database_new_location_var.get().strip()
        initial_dir = str(Path(current).expanduser().parent) if current else str(PROJECT_ROOT)
        selected = filedialog.asksaveasfilename(
            title="Select SQLite database location",
            initialdir=initial_dir,
            initialfile="sap_daily_sales.sqlite3",
            defaultextension=".sqlite3",
            filetypes=[("SQLite database", "*.sqlite *.sqlite3 *.db"), ("All files", "*.*")],
        )
        if selected:
            self.database_new_location_var.set(selected)

    def save_database_location(self):
        if self.is_running:
            messagebox.showwarning("Busy", "Wait for the current operation to finish before changing the database location.")
            return
        try:
            config = dict(self.current_config())
            old_path = database_path(config, PROJECT_ROOT).resolve()
            new_text = self.database_new_location_var.get().strip()
            if not new_text:
                raise ValueError("Select a database file location.")
            new_path = Path(new_text).expanduser().resolve()
            if new_path.suffix.lower() not in {".sqlite", ".sqlite3", ".db"}:
                raise ValueError("Database filename must end in .sqlite, .sqlite3, or .db.")
            if new_path == old_path:
                messagebox.showinfo("Database Location", "This is already the active database location.")
                self.refresh_database_location()
                return

            copy_needed = False
            if new_path.exists():
                if not messagebox.askyesno(
                    "Use Existing Database?",
                    f"A database file already exists here:\n{new_path}\n\n"
                    "The current database will NOT be copied or merged. Switch to this existing database?",
                ):
                    return
            elif old_path.exists():
                if not messagebox.askyesno(
                    "Copy Existing Database?",
                    f"Copy the current database and its stored sales history to:\n{new_path}?\n\n"
                    "The original database will be kept unchanged.",
                ):
                    return
                copy_needed = True

            new_path.parent.mkdir(parents=True, exist_ok=True)
            if copy_needed:
                self._set_busy(True)
                self.update_status(f"Copying SQLite database to {new_path}...")
                threading.Thread(
                    target=self._backup_database_worker,
                    args=(config, old_path, new_path),
                    daemon=True,
                ).start()
            else:
                self._commit_database_location(config, new_path)
        except Exception as exc:
            logger.exception("Database location update failed.")
            messagebox.showerror("Database Location", f"Could not update database location.\n\n{self._format_error(exc)}")

    def _backup_database_worker(self, config, old_path: Path, new_path: Path):
        tmp_path = new_path.with_name(f".{new_path.name}.backup.tmp")
        try:
            if tmp_path.exists():
                tmp_path.unlink()
            source = sqlite3.connect(str(old_path), timeout=60)
            destination = sqlite3.connect(str(tmp_path), timeout=60)
            try:
                source.backup(destination)
            finally:
                destination.close()
                source.close()
            os.replace(tmp_path, new_path)
            self._schedule_ui(lambda: self._finish_database_backup(config, new_path))
        except Exception as exc:
            try:
                if tmp_path.exists():
                    tmp_path.unlink()
            except OSError:
                pass
            logger.exception("SQLite backup failed.")
            msg = self._format_error(exc)
            self._schedule_ui(lambda m=msg: self._finish_error("Database Backup Failed", "Database backup failed.", m))

    def _finish_database_backup(self, config, new_path: Path):
        try:
            self._commit_database_location(config, new_path)
        except Exception as exc:
            logger.exception("Saving config after database backup failed.")
            self._finish_error("Database Location", "Could not update configuration.", self._format_error(exc))
        else:
            self._set_busy(False)

    def _commit_database_location(self, config, new_path: Path):
        updated = {**config, "database": {**config.get("database", {}), "path": str(new_path)}}
        save_config(updated, CONFIG_FILE)
        self.config_data = updated
        self.refresh_database_location()
        self.refresh_export_reports()
        self.update_status(f"SQLite database location set to: {new_path}")
        messagebox.showinfo("Database Location Updated", f"Active SQLite database:\n{new_path}")

    # -----------------------------------------------------
    # EXTRACTION
    # -----------------------------------------------------

    def start_report(self):
        if self.is_running:
            return
        try:
            from_date, to_date = self.validate_dates()
        except ValueError as error:
            messagebox.showerror("Invalid Date", str(error))
            return

        selected_reports = [
            report
            for report in self.discovered_reports
            if self.report_run_vars.get(report.key) and self.report_run_vars[report.key].get()
        ]
        if not selected_reports:
            messagebox.showwarning("No Reports Selected", "Tick at least one SQL report to run.")
            return

        missing_tokens = [
            r.sql_path.name
            for r in selected_reports
            if r.require_date_tokens and not r.has_date_tokens
        ]
        if missing_tokens:
            messagebox.showerror(
                "Missing Date Placeholders",
                "Queries in sql/ must include both @@FROM_DATE@@ and @@TO_DATE@@ placeholders so tables are never exported without a date filter.\n"
                "(Move intentional date-less snapshot queries into sql/no_date/.)\n\n"
                "Missing placeholders in:\n• " + "\n• ".join(missing_tokens),
            )
            return

        self._set_busy(True)
        self.update_status(f"Starting extraction for {len(selected_reports)} selected report(s)...")
        threading.Thread(
            target=self.run_report_worker,
            args=(from_date, to_date, selected_reports),
            daemon=True,
        ).start()

    def run_report_worker(self, from_date, to_date, selected_reports):
        try:
            self._schedule_ui(lambda: self.update_status("Loading configuration..."))
            config = load_config(CONFIG_FILE)
            summary = run_reports(
                from_date,
                to_date,
                status_callback=lambda msg: self._schedule_ui(lambda m=msg: self.update_status(m)),
                config=config,
                project_root=PROJECT_ROOT,
                reports=selected_reports,
                clean_sales=False,
            )

            succeeded = summary["succeeded"]
            failed = summary["failed"]
            if not succeeded:
                err_lines = "\n".join(f"- {f['report_name']}: {f['error']}" for f in failed)
                raise RuntimeError(f"All selected reports failed:\n{err_lines}")

            last_ext = succeeded[-1]["extraction"]
            result_payload = {**last_ext, "from_date": from_date, "to_date": to_date}

            lines = [
                f"From Date: {from_date}",
                f"To Date: {to_date}",
                f"Succeeded: {len(succeeded)} | Failed: {len(failed)}",
                "",
            ]
            for item in succeeded:
                ext = item["extraction"]
                lines.append(f"• {item['report_name']}: {ext['row_count']:,} rows (Run ID: {ext['run_id']})")
                recon = ext.get("reconciliation") or {}
                if recon:
                    lines.append(
                        f"  Reconciliation ({recon.get('mode')}, FY: {recon.get('fy_label') or 'Mixed'}): "
                        f"New {recon.get('new_count', 0):,} | Updated {recon.get('updated_count', 0):,} | "
                        f"Unchanged {recon.get('unchanged_count', 0):,} | Cancelled {recon.get('cancelled_count', 0):,}"
                    )
            if failed:
                lines.append("")
                lines.append("Failed reports:")
                for item in failed:
                    lines.append(f"• {item['report_name']}: {item['error']}")

            lines.extend([
                "",
                f"SQLite Database:\n{last_ext['database_path']}",
                "",
                "No export file was created automatically. Use the 'Data Export' tab to export Excel or CSV files.",
            ])
            message = "\n".join(lines)
            self._schedule_ui(
                lambda r=result_payload, c=config, m=message, has_err=bool(failed):
                self._finish_report_success(r, c, m, has_failures=has_err)
            )
        except Exception as error:
            logger.exception("Report execution failed.")
            msg = self._format_error(error)
            self._schedule_ui(lambda m=msg: self._finish_error("Run Failed", "Report execution failed.", m))

    def _finish_report_success(self, run_result, config, message, *, has_failures: bool = False):
        self.last_run_result = run_result
        self.config_data = config
        self._set_busy(False)
        self.refresh_export_reports()
        if has_failures:
            self.update_status("Report extraction completed with some failures.")
            messagebox.showwarning("Reports Completed with Errors", message)
        else:
            self.update_status("Report extraction completed successfully.")
            messagebox.showinfo("Report Completed", message)

    # -----------------------------------------------------
    # CLEANER
    # -----------------------------------------------------

    def start_cleaner(self):
        if self.is_running:
            messagebox.showwarning("Busy", "Another operation is already running.")
            return
        try:
            from_date, to_date = parse_date_range(self.export_from_var.get(), self.export_to_var.get())
            config = self.current_config()
            batch_size = get_batch_size(config)
            db_path = database_path(config, PROJECT_ROOT)
            cleaner_rules = get_cleaner_rules(config, db_path=db_path, project_root=PROJECT_ROOT)
            sales_report_name = get_primary_sales_report_name(config, project_root=PROJECT_ROOT)
            runs = list_completed_runs(db_path, from_date, to_date, report_name=sales_report_name)
            if not runs:
                messagebox.showwarning(
                    "No data",
                    f"No completed '{sales_report_name}' extraction runs overlap the selected dates.",
                )
                return
        except Exception as exc:
            messagebox.showerror("Cleaner", str(exc))
            return

        if not messagebox.askyesno(
            "Run SAP Sales Cleaner v7",
            f"Clean {len(runs)} completed '{sales_report_name}' run(s) using the existing v7 rules?\n\n"
            "RAW data will remain unchanged. Existing cleaned data for these runs will be replaced only after cleaning succeeds.",
        ):
            return

        self._set_busy(True)
        self.update_status("Starting SAP Sales Cleaner v7...")
        threading.Thread(
            target=self.cleaner_worker,
            args=(config, db_path, [r[0] for r in runs], batch_size, cleaner_rules),
            daemon=True,
        ).start()

    def cleaner_worker(self, config, db_path, run_ids, batch_size, cleaner_rules):
        try:
            result = clean_database_runs(
                db_path,
                run_ids,
                batch_size=batch_size,
                cleaner_rules=cleaner_rules,
                progress_callback=lambda _run_id, totals: self._schedule_ui(
                    lambda t=totals: self.status_var.set(
                        f"Cleaning: {t['source_rows']:,} rows processed | "
                        f"{t['cleaned_rows']:,} cleaned | {t['review_rows']:,} review rows"
                    )
                ),
            )
            message = (
                "Cleaner integration completed.\n\n"
                f"Runs processed: {result['runs']:,}\n"
                f"RAW rows processed: {result['source_rows']:,}\n"
                f"Cleaned rows stored: {result['cleaned_rows']:,}\n"
                f"Rows requiring review: {result['review_rows']:,}\n\n"
                "You can now select CLEANED in the Data Export tab."
            )
            self._schedule_ui(lambda c=config, m=message: self._finish_cleaner(c, m))
        except Exception as exc:
            logger.exception("Cleaner failed.")
            msg = self._format_error(exc)
            self._schedule_ui(lambda m=msg: self._finish_error("Cleaner Failed", "Cleaner failed.", m))

    def _finish_cleaner(self, config, message):
        self.config_data = config
        self._set_busy(False)
        self.update_status("Cleaner completed successfully.")
        messagebox.showinfo("Cleaner Completed", message)

    # -----------------------------------------------------
    # EXPORTS
    # -----------------------------------------------------

    def export_last_run(self):
        if self.is_running:
            messagebox.showwarning("Busy", "Another operation is already running.")
            return
        if not self.last_run_result:
            messagebox.showwarning(
                "No completed extraction",
                "Run an extraction first. The data will be stored in SQLite.",
            )
            return
        try:
            config = self.current_config()
            batch_size = get_batch_size(config)
            initial_dir = self._output_dir(config)
        except Exception as exc:
            messagebox.showerror("Export Failed", str(exc))
            return

        run_result = self.last_run_result
        report_stem = _safe_filename_stem(run_result.get("report_name") or "Daily_Sales")
        suggested = f"{report_stem}_{run_result['from_date']:%Y%m%d}_to_{run_result['to_date']:%Y%m%d}.xlsx"
        output_file = filedialog.asksaveasfilename(
            title="Export SQLite extraction to Excel or CSV",
            initialdir=str(initial_dir),
            initialfile=suggested,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx"), ("CSV file", "*.csv")],
        )
        if not output_file:
            return

        is_csv = Path(output_file).suffix.lower() == ".csv"
        exporter = (
            (lambda: export_runs_to_csv(run_result["database_path"], [run_result["run_id"]], output_file, "RAW", batch_size))
            if is_csv
            else (lambda: export_run_to_excel(run_result["database_path"], run_result["run_id"], output_file, batch_size))
        )
        self._set_busy(True)
        self.update_status("Exporting last SQLite run...")
        threading.Thread(
            target=self._export_worker,
            args=(
                exporter,
                lambda path, count: f"Rows exported: {count:,}\n\nFile:\n{path}",
            ),
            daemon=True,
        ).start()

    def export_selected_data(self):
        if self.is_running:
            messagebox.showwarning("Busy", "Another operation is already running.")
            return
        try:
            from_date, to_date = parse_date_range(self.export_from_var.get(), self.export_to_var.get())
            config = self.current_config()
            batch_size = get_batch_size(config)
            db_path = database_path(config, PROJECT_ROOT)
            selected_report = self.export_report_var.get().strip() or None
            runs = list_completed_runs(db_path, from_date, to_date, report_name=selected_report)
            if not runs:
                label = selected_report or "the selected report"
                messagebox.showwarning("No data", f"No completed '{label}' extraction runs overlap the selected dates.")
                return
            run_ids = [r[0] for r in runs]
            data_type = self.export_type_var.get()
            export_format = self.export_format_var.get()
            initial_dir = self._output_dir(config)
        except Exception as exc:
            messagebox.showerror("Export Failed", str(exc))
            return

        is_csv = export_format == EXPORT_FORMAT_CSV
        ext = ".csv" if is_csv else ".xlsx"
        filetypes = [("CSV file", "*.csv")] if is_csv else [("Excel workbook", "*.xlsx")]
        prefix = _safe_filename_stem(selected_report or "Sales")
        suggested = f"{prefix}_{data_type}_{from_date:%Y%m%d}_to_{to_date:%Y%m%d}{ext}"
        output_file = filedialog.asksaveasfilename(
            title=f"Export {selected_report or 'Sales'} ({data_type})",
            initialdir=str(initial_dir),
            initialfile=suggested,
            defaultextension=ext,
            filetypes=filetypes,
        )
        if not output_file:
            return

        exporter = (
            (lambda: export_runs_to_csv(db_path, run_ids, output_file, data_type, batch_size))
            if is_csv
            else (lambda: export_runs_to_excel(db_path, run_ids, output_file, data_type, batch_size))
        )
        self._set_busy(True)
        self.update_status(f"Exporting {selected_report or 'Sales'} ({data_type}) to {ext}...")
        threading.Thread(
            target=self._export_worker,
            args=(
                exporter,
                lambda path, count: (
                    f"Report: {selected_report or 'All'}\nType: {data_type}\nRows exported: {count:,}\n"
                    f"Runs included: {len(run_ids)}\n\nFile:\n{path}"
                ),
            ),
            daemon=True,
        ).start()

    def export_consolidated_fy(self):
        if self.is_running:
            messagebox.showwarning("Busy", "Another operation is already running.")
            return
        try:
            config = self.current_config()
            batch_size = get_batch_size(config)
            db_path = database_path(config, PROJECT_ROOT)
            fy_labels = list_fy_labels(db_path)
            if not fy_labels:
                messagebox.showwarning("No consolidated data", "No reconciled financial-year data exists yet. Run an extraction first.")
                return
            fy_label = fy_labels[0]
            initial_dir = self._output_dir(config)
        except Exception as exc:
            messagebox.showerror("Excel Export Failed", str(exc))
            return

        suggested = f"Sales_Consolidated_{fy_label}.xlsx"
        output_file = filedialog.asksaveasfilename(
            title=f"Export Consolidated {fy_label} Sales",
            initialdir=str(initial_dir),
            initialfile=suggested,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output_file:
            return

        self._set_busy(True)
        self.update_status(f"Exporting consolidated active records for {fy_label}...")
        threading.Thread(
            target=self._export_worker,
            args=(
                lambda: export_consolidated_fy_to_excel(db_path, fy_label, output_file, batch_size),
                lambda path, count: f"Financial Year: {fy_label}\nActive rows exported: {count:,}\n\nFile:\n{path}",
            ),
            daemon=True,
        ).start()

    def _export_worker(self, task, format_message):
        try:
            output_path, row_count = task()
            message = format_message(output_path, row_count)
            self._schedule_ui(lambda c=row_count, m=message: self._finish_export(c, m))
        except Exception as exc:
            logger.exception("Export failed.")
            msg = self._format_error(exc)
            self._schedule_ui(lambda m=msg: self._finish_error("Export Failed", "Export failed.", m))

    def _finish_export(self, row_count, message):
        self._set_busy(False)
        self.update_status(f"Export completed: {row_count:,} rows")
        messagebox.showinfo("Export Completed", message)

    def _finish_error(self, title: str, status_message: str, details: str):
        self._set_busy(False)
        self.update_status(status_message)
        self.log(details)
        messagebox.showerror(title, details)


def main():
    configure_logging()
    app = SAPDailySalesApp()
    app.mainloop()


if __name__ == "__main__":
    main()
