import logging
import os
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
    get_batch_size,
    get_cleaner_rules,
    get_project_path,
    get_reconciliation_config,
    load_config,
    load_sql,
    prepare_sql,
    save_config,
)
from migrations import get_schema_version
from sqlite_store import (
    SalesDatabase,
    clean_database_runs,
    database_path,
    export_consolidated_fy_to_excel,
    export_run_to_excel,
    export_runs_to_excel,
    extract_query_to_database,
    list_completed_runs,
    list_fy_labels,
)

logger = logging.getLogger(__name__)
APP_LOG_FILE = PROJECT_ROOT / "logs" / "app.log"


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


class SAPDailySalesApp(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("SAP Daily Sales Automation")
        self.geometry("820x660")
        self.minsize(650, 500)

        self.config_data = None
        self.is_running = False
        self.last_run_result = None
        self._closing = False

        self.from_date_var = tk.StringVar()
        self.to_date_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready")

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.create_widgets()
        self.set_default_dates()

    # -----------------------------------------------------
    # GUI
    # -----------------------------------------------------

    def create_widgets(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        run_tab = ttk.Frame(notebook, padding=20)
        export_tab = ttk.Frame(notebook, padding=20)
        database_tab = ttk.Frame(notebook, padding=20)
        notebook.add(run_tab, text="SAP Extraction")
        notebook.add(export_tab, text="Excel Export")
        notebook.add(database_tab, text="Database Location")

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
            self.clean_button,
            self.export_selected_button,
            self.export_fy_button,
            self.save_db_button,
        ]

    def _build_extraction_tab(self, main_frame):
        ttk.Label(
            main_frame, text="SAP Daily Sales Automation", font=("Segoe UI", 18, "bold")
        ).pack(anchor="w", pady=(0, 5))
        ttk.Label(
            main_frame, text="SAP HANA Report Extraction", font=("Segoe UI", 10)
        ).pack(anchor="w", pady=(0, 18))

        date_frame = ttk.LabelFrame(main_frame, text="Report Date Range", padding=15)
        date_frame.pack(fill="x", pady=(0, 15))
        ttk.Label(date_frame, text="From Date (YYYY-MM-DD)").grid(row=0, column=0, sticky="w", padx=5, pady=8)
        ttk.Entry(date_frame, textvariable=self.from_date_var, width=20).grid(row=0, column=1, sticky="w", padx=5, pady=8)
        ttk.Label(date_frame, text="To Date (YYYY-MM-DD)").grid(row=1, column=0, sticky="w", padx=5, pady=8)
        ttk.Entry(date_frame, textvariable=self.to_date_var, width=20).grid(row=1, column=1, sticky="w", padx=5, pady=8)
        ttk.Button(date_frame, text="Previous Day", command=self.set_default_dates).grid(
            row=0, column=2, rowspan=2, padx=15
        )

        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill="x", pady=10)
        self.run_button = ttk.Button(action_frame, text="Run Report", command=self.start_report)
        self.run_button.pack(side="left", padx=(0, 10))
        self.export_button = ttk.Button(action_frame, text="Quick Export Last Run", command=self.export_last_run)
        self.export_button.pack(side="left", padx=(0, 10))
        ttk.Button(action_frame, text="Exit", command=self._on_close).pack(side="left")

        log_frame = ttk.LabelFrame(main_frame, text="Activity Log", padding=10)
        log_frame.pack(fill="both", expand=True, pady=(10, 0))
        self.log_text = tk.Text(log_frame, height=10, wrap="word", state="disabled", font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)
        scrollbar = ttk.Scrollbar(self.log_text, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)

    def _build_export_tab(self, parent):
        yesterday = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")
        ttk.Label(parent, text="Export data stored in SQLite", font=("Segoe UI", 16, "bold")).pack(anchor="w", pady=(0, 8))
        ttk.Label(
            parent, text="Choose the extraction date range and whether RAW or Cleaned records are required."
        ).pack(anchor="w", pady=(0, 18))
        form = ttk.LabelFrame(parent, text="Export Selection", padding=15)
        form.pack(fill="x")
        self.export_from_var = tk.StringVar(value=yesterday)
        self.export_to_var = tk.StringVar(value=yesterday)
        self.export_type_var = tk.StringVar(value="RAW")
        ttk.Label(form, text="From Date (YYYY-MM-DD)").grid(row=0, column=0, sticky="w", padx=5, pady=8)
        ttk.Entry(form, textvariable=self.export_from_var, width=18).grid(row=0, column=1, padx=5, pady=8)
        ttk.Label(form, text="To Date (YYYY-MM-DD)").grid(row=1, column=0, sticky="w", padx=5, pady=8)
        ttk.Entry(form, textvariable=self.export_to_var, width=18).grid(row=1, column=1, padx=5, pady=8)
        ttk.Label(form, text="Data Type").grid(row=2, column=0, sticky="w", padx=5, pady=8)
        ttk.Combobox(
            form, textvariable=self.export_type_var, values=("RAW", "CLEANED"), state="readonly", width=15
        ).grid(row=2, column=1, sticky="w", padx=5, pady=8)
        button_row = ttk.Frame(form)
        button_row.grid(row=3, column=0, columnspan=3, sticky="w", padx=5, pady=(12, 5))
        self.clean_button = ttk.Button(button_row, text="Run Cleaner for Selected Dates", command=self.start_cleaner)
        self.clean_button.pack(side="left", padx=(0, 10))
        self.export_selected_button = ttk.Button(button_row, text="Export to Excel", command=self.export_selected_data)
        self.export_selected_button.pack(side="left", padx=(0, 10))
        self.export_fy_button = ttk.Button(button_row, text="Export Consolidated FY", command=self.export_consolidated_fy)
        self.export_fy_button.pack(side="left")
        ttk.Label(
            parent,
            text=(
                "Cleaner processes completed extraction runs in configured batches (default 25,000 rows), "
                "stores cleaned data and validation exceptions in SQLite, and retains RAW records unchanged."
            ),
            foreground="#666666",
            wraplength=700,
        ).pack(anchor="w", pady=18)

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
        if busy:
            self.progress.start(10)
        else:
            self.progress.stop()

    def _output_dir(self, config) -> Path:
        configured = config.get("output", {}).get("base_directory", "output")
        return get_project_path(configured)

    def _format_error(self, exc: Exception) -> str:
        return f"{type(exc).__name__}: {exc}\n\nDetails were logged to:\n{APP_LOG_FILE}"

    def current_config(self):
        return self.config_data if self.config_data is not None else load_config()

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

        self._set_busy(True)
        self.update_status("Starting report extraction...")
        threading.Thread(target=self.run_report_worker, args=(from_date, to_date), daemon=True).start()

    def run_report_worker(self, from_date, to_date):
        try:
            self._schedule_ui(lambda: self.update_status("Loading configuration..."))
            config = load_config()
            batch_size = get_batch_size(config)
            recon_config = get_reconciliation_config(config)
            self._schedule_ui(lambda: self.update_status("Loading SQL report..."))
            sql = prepare_sql(load_sql(config), from_date, to_date)
            self._schedule_ui(lambda: self.update_status("Connecting to SAP HANA..."))
            self._schedule_ui(
                lambda b=batch_size: self.update_status(
                    f"Extracting SAP HANA data into SQLite in {b:,}-row batches..."
                )
            )
            run_result = extract_query_to_database(
                config,
                sql,
                from_date,
                to_date,
                PROJECT_ROOT,
                batch_size=batch_size,
                reconciliation_config=recon_config,
                progress_callback=lambda count: self._schedule_ui(
                    lambda n=count: self.update_status(f"Stored {n:,} raw records in SQLite...")
                ),
            )
            result_payload = {**run_result, "from_date": from_date, "to_date": to_date}
            recon = run_result.get("reconciliation") or {}
            recon_text = ""
            if recon:
                recon_text = (
                    f"\nReconciliation ({recon.get('mode')}, FY: {recon.get('fy_label') or 'Mixed'}):\n"
                    f"  New: {recon.get('new_count', 0):,} | Updated: {recon.get('updated_count', 0):,} | "
                    f"Unchanged: {recon.get('unchanged_count', 0):,} | Cancelled: {recon.get('cancelled_count', 0):,}\n"
                )
            message = (
                "Report extraction completed successfully.\n\n"
                f"From Date: {from_date}\n"
                f"To Date: {to_date}\n"
                f"Records Stored: {run_result['row_count']:,}\n"
                f"{recon_text}"
                f"SQLite Database:\n{run_result['database_path']}\n"
                f"Run ID: {run_result['run_id']}\n\n"
                "No Excel file was created. Use 'Quick Export Last Run' "
                "when you need a workbook."
            )
            self._schedule_ui(lambda r=result_payload, c=config, m=message: self._finish_report_success(r, c, m))
        except Exception as error:
            logger.exception("Report execution failed.")
            msg = self._format_error(error)
            self._schedule_ui(lambda m=msg: self._finish_error("Run Failed", "Report execution failed.", m))

    def _finish_report_success(self, run_result, config, message):
        self.last_run_result = run_result
        self.config_data = config
        self._set_busy(False)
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
            cleaner_rules = get_cleaner_rules(config)
            db_path = database_path(config, PROJECT_ROOT)
            runs = list_completed_runs(db_path, from_date, to_date)
            if not runs:
                messagebox.showwarning("No data", "No completed extraction runs overlap the selected dates.")
                return
        except Exception as exc:
            messagebox.showerror("Cleaner", str(exc))
            return

        if not messagebox.askyesno(
            "Run SAP Sales Cleaner v7",
            f"Clean {len(runs)} completed extraction run(s) using the existing v7 rules?\n\n"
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
                "You can now select CLEANED in the Excel Export tab."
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
            messagebox.showerror("Excel Export Failed", str(exc))
            return

        run_result = self.last_run_result
        suggested = f"Daily_Sales_{run_result['from_date']:%Y%m%d}_to_{run_result['to_date']:%Y%m%d}.xlsx"
        output_file = filedialog.asksaveasfilename(
            title="Export SQLite extraction to Excel",
            initialdir=str(initial_dir),
            initialfile=suggested,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output_file:
            return

        self._set_busy(True)
        self.update_status("Exporting last SQLite run to Excel...")
        threading.Thread(
            target=self._export_worker,
            args=(
                lambda: export_run_to_excel(
                    run_result["database_path"], run_result["run_id"], output_file, batch_size
                ),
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
            runs = list_completed_runs(db_path, from_date, to_date)
            if not runs:
                messagebox.showwarning("No data", "No completed extraction runs overlap the selected dates.")
                return
            run_ids = [r[0] for r in runs]
            data_type = self.export_type_var.get()
            initial_dir = self._output_dir(config)
        except Exception as exc:
            messagebox.showerror("Excel Export Failed", str(exc))
            return

        suggested = f"Sales_{data_type}_{from_date:%Y%m%d}_to_{to_date:%Y%m%d}.xlsx"
        output_file = filedialog.asksaveasfilename(
            title=f"Export {data_type.title()} sales",
            initialdir=str(initial_dir),
            initialfile=suggested,
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output_file:
            return

        self._set_busy(True)
        self.update_status(f"Exporting {data_type} records to Excel...")
        threading.Thread(
            target=self._export_worker,
            args=(
                lambda: export_runs_to_excel(db_path, run_ids, output_file, data_type, batch_size),
                lambda path, count: (
                    f"Type: {data_type}\nRows exported: {count:,}\n"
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
            logger.exception("Excel export failed.")
            msg = self._format_error(exc)
            self._schedule_ui(lambda m=msg: self._finish_error("Excel Export Failed", "Excel export failed.", m))

    def _finish_export(self, row_count, message):
        self._set_busy(False)
        self.update_status(f"Excel export completed: {row_count:,} rows")
        messagebox.showinfo("Excel Export Completed", message)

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
