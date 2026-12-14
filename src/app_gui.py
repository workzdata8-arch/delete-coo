from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import time
from datetime import datetime
from tkinter import filedialog, messagebox
from typing import Callable, Optional

import customtkinter as ctk

from excel_io import ExcelProcessingError
from processors import (
    TASK1_OUTPUT_FILENAMES,
    Task1Result,
    Task2Result,
    run_task1_pipeline,
    run_task2_pipeline,
)

EXCEL_FILETYPES = [
    ("Excel Workbooks", "*.xlsx *.xlsb *.xls"),
    ("All Files", "*.*"),
]


class DeleteCooApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.title("Delete Coo — Excel Pipeline Automation")
        self.geometry("940x740")
        self.minsize(840, 660)

        self._event_queue: queue.Queue[tuple] = queue.Queue()
        self._is_running = False
        self._task_start_time: Optional[float] = None
        self._task1_output_dir: Optional[str] = None
        self._task2_output_dir: Optional[str] = None

        self._delete_coo_var = ctk.StringVar()
        self._file1_var = ctk.StringVar()
        self._file2_var = ctk.StringVar()
        self._file3_var = ctk.StringVar()
        self._status_var = ctk.StringVar(value="Ready")
        self._elapsed_var = ctk.StringVar(value="Elapsed: 0.00s")

        self._build_ui()
        self.after(50, self._poll_event_queue)

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=0)
        self.grid_rowconfigure(2, weight=1)

        header = ctk.CTkFrame(self, corner_radius=0, fg_color=("#1F4E78", "#163856"))
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="Delete Coo — Excel Data Processing Automation",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color="#FFFFFF",
        ).grid(row=0, column=0, padx=24, pady=(14, 2), sticky="w")

        ctk.CTkLabel(
            header,
            text="Non-Destructive Multi-Sheet Consolidation, Portal Output Filtering & Key Generation",
            font=ctk.CTkFont(size=12),
            text_color="#DCE6F1",
        ).grid(row=1, column=0, padx=24, pady=(0, 14), sticky="w")

        self.tabview = ctk.CTkTabview(self, height=315)
        self.tabview.grid(row=1, column=0, padx=20, pady=(12, 8), sticky="ew")

        tab1 = self.tabview.add("Task 1: Portal Input Generation")
        tab2 = self.tabview.add("Task 2: Portal Output Filtering & Keys")

        self._build_task1_tab(tab1)
        self._build_task2_tab(tab2)

        bottom_frame = ctk.CTkFrame(self)
        bottom_frame.grid(row=2, column=0, padx=20, pady=(4, 18), sticky="nsew")
        bottom_frame.grid_columnconfigure(0, weight=1)
        bottom_frame.grid_rowconfigure(2, weight=1)

        status_row = ctk.CTkFrame(bottom_frame, fg_color="transparent")
        status_row.grid(row=0, column=0, padx=14, pady=(10, 4), sticky="ew")
        status_row.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            status_row,
            textvariable=self._status_var,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            status_row,
            textvariable=self._elapsed_var,
            font=ctk.CTkFont(size=12),
        ).grid(row=0, column=1, padx=(12, 12), sticky="e")

        self.clear_log_btn = ctk.CTkButton(
            status_row,
            text="Clear Log",
            width=85,
            height=26,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray85"),
            command=self._clear_log,
        )
        self.clear_log_btn.grid(row=0, column=2, sticky="e")

        self.progress_bar = ctk.CTkProgressBar(bottom_frame)
        self.progress_bar.grid(row=1, column=0, padx=14, pady=(2, 8), sticky="ew")
        self.progress_bar.set(0.0)

        self.log_textbox = ctk.CTkTextbox(
            bottom_frame,
            font=ctk.CTkFont(family="Consolas", size=12),
            wrap="word",
            state="disabled",
        )
        self.log_textbox.grid(row=2, column=0, padx=14, pady=(0, 12), sticky="nsew")

    def _build_task1_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            parent,
            text="Select Source Workbook (Delete Coo):",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=0, column=0, padx=14, pady=(12, 4), sticky="w")

        picker_row = ctk.CTkFrame(parent, fg_color="transparent")
        picker_row.grid(row=1, column=0, padx=14, pady=(0, 10), sticky="ew")
        picker_row.grid_columnconfigure(0, weight=1)

        entry = ctk.CTkEntry(
            picker_row,
            textvariable=self._delete_coo_var,
            placeholder_text="Browse for Delete Coo (.xlsx / .xlsb / .xls)...",
            state="readonly",
        )
        entry.grid(row=0, column=0, padx=(0, 10), sticky="ew")

        self.t1_browse_btn = ctk.CTkButton(
            picker_row,
            text="Browse...",
            width=110,
            command=lambda: self._browse_file(
                self._delete_coo_var, "Select Delete Coo Workbook"
            ),
        )
        self.t1_browse_btn.grid(row=0, column=1)

        info_box = ctk.CTkFrame(parent)
        info_box.grid(row=2, column=0, padx=14, pady=(2, 12), sticky="ew")
        info_box.grid_columnconfigure(0, weight=1)

        files_preview = "\n".join(f"    • {name}" for name in TASK1_OUTPUT_FILENAMES)
        info_text = (
            "Pipeline Summary:\n"
            "  1. Reads all worksheets in read-only mode and extracts 'PartNumber' and 'CompanyName'.\n"
            "  2. Removes completely blank rows and deduplicates exact (PartNumber, CompanyName) pairs.\n"
            f"  3. Exports 3 formatted .xlsx files into a 'Portals' subfolder:\n{files_preview}"
        )
        ctk.CTkLabel(
            info_box,
            text=info_text,
            justify="left",
            font=ctk.CTkFont(size=12),
        ).grid(row=0, column=0, padx=12, pady=10, sticky="w")

        btn_row = ctk.CTkFrame(parent, fg_color="transparent")
        btn_row.grid(row=3, column=0, padx=14, pady=(4, 8), sticky="ew")

        self.t1_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 1: Generate Portal Input Files",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=36,
            width=290,
            command=self._start_task1,
        )
        self.t1_run_btn.grid(row=0, column=0, padx=(0, 12))

        self.t1_open_btn = ctk.CTkButton(
            btn_row,
            text="Open Portals Folder",
            height=36,
            width=165,
            state="disabled",
            command=lambda: self._open_directory(self._task1_output_dir),
        )
        self.t1_open_btn.grid(row=0, column=1)

    def _build_task2_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_columnconfigure(0, weight=1)

        selectors = [
            (
                "1. Location Controller Parts Export By Part Man(Output):",
                self._file1_var,
                "Select File 1 (Parts Export By Part Man Output)...",
            ),
            (
                "2. Location Controller Portal Sources Export By Part Man (Output):",
                self._file2_var,
                "Select File 2 (Portal Sources Export By Part Man Output)...",
            ),
            (
                "3. Location Controller Parts Portal Export By Part And Man (Output):",
                self._file3_var,
                "Select File 3 (Parts Portal Export By Part And Man Output)...",
            ),
        ]

        self._t2_browse_buttons: list[ctk.CTkButton] = []

        for idx, (label_text, var, placeholder) in enumerate(selectors):
            row_base = idx * 2
            ctk.CTkLabel(
                parent,
                text=label_text,
                font=ctk.CTkFont(size=12, weight="bold"),
            ).grid(row=row_base, column=0, padx=14, pady=(8 if idx == 0 else 4, 2), sticky="w")

            row_frame = ctk.CTkFrame(parent, fg_color="transparent")
            row_frame.grid(row=row_base + 1, column=0, padx=14, pady=(0, 4), sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            entry = ctk.CTkEntry(
                row_frame,
                textvariable=var,
                placeholder_text=placeholder,
                state="readonly",
            )
            entry.grid(row=0, column=0, padx=(0, 10), sticky="ew")

            btn = ctk.CTkButton(
                row_frame,
                text="Browse...",
                width=110,
                command=lambda v=var, t=label_text: self._browse_file(v, t.rstrip(":")),
            )
            btn.grid(row=0, column=1)
            self._t2_browse_buttons.append(btn)

        btn_row = ctk.CTkFrame(parent, fg_color="transparent")
        btn_row.grid(row=6, column=0, padx=14, pady=(12, 8), sticky="ew")

        self.t2_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 2: Filter & Generate Keys",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=36,
            width=290,
            command=self._start_task2,
        )
        self.t2_run_btn.grid(row=0, column=0, padx=(0, 12))

        self.t2_open_btn = ctk.CTkButton(
            btn_row,
            text="Open Processed_Outputs Folder",
            height=36,
            width=215,
            state="disabled",
            command=lambda: self._open_directory(self._task2_output_dir),
        )
        self.t2_open_btn.grid(row=0, column=1)

    def _browse_file(self, target_var: ctk.StringVar, dialog_title: str) -> None:
        selected = filedialog.askopenfilename(
            title=dialog_title,
            filetypes=EXCEL_FILETYPES,
        )
        if selected:
            target_var.set(selected)

    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self.t1_browse_btn.configure(state=state)
        self.t1_run_btn.configure(state=state)
        self.t2_run_btn.configure(state=state)
        for btn in self._t2_browse_buttons:
            btn.configure(state=state)

    def _append_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_textbox.configure(state="normal")
        self.log_textbox.insert("end", f"[{timestamp}] {message}\n")
        self.log_textbox.see("end")
        self.log_textbox.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_textbox.configure(state="normal")
        self.log_textbox.delete("1.0", "end")
        self.log_textbox.configure(state="disabled")

    def _open_directory(self, folder_path: Optional[str]) -> None:
        if not folder_path or not os.path.isdir(folder_path):
            messagebox.showwarning("Folder Not Found", "Output directory does not exist yet.")
            return
        if sys.platform == "win32":
            os.startfile(folder_path)
        elif sys.platform == "darwin":
            subprocess.run(["open", folder_path], check=False)
        else:
            subprocess.run(["xdg-open", folder_path], check=False)

    def _start_worker(self, target: Callable[[], None], status_label: str) -> None:
        self._is_running = True
        self._task_start_time = time.perf_counter()
        self._set_controls_enabled(False)
        self.progress_bar.set(0.0)
        self._status_var.set(status_label)
        self._elapsed_var.set("Elapsed: 0.00s")

        worker = threading.Thread(target=target, daemon=True)
        worker.start()

    def _start_task1(self) -> None:
        source_path = self._delete_coo_var.get().strip()
        if not source_path:
            messagebox.showwarning(
                "Missing Input File",
                "Please select the 'Delete Coo' Excel workbook before running Task 1.",
            )
            return

        self._append_log("=" * 68)
        self._append_log("Starting Task 1: Portal Input Files Generation...")

        def worker() -> None:
            try:
                result = run_task1_pipeline(
                    source_path=source_path,
                    log_fn=lambda msg: self._event_queue.put(("log", msg)),
                    progress_fn=lambda val: self._event_queue.put(("progress", val)),
                )
                self._event_queue.put(("task1_done", result))
            except Exception as exc:
                self._event_queue.put(("error", exc))

        self._start_worker(worker, "Running Task 1...")

    def _start_task2(self) -> None:
        f1 = self._file1_var.get().strip()
        f2 = self._file2_var.get().strip()
        f3 = self._file3_var.get().strip()

        if not f1 or not f2 or not f3:
            messagebox.showwarning(
                "Missing Input Files",
                "Please select all three Portal Output Excel files before running Task 2.",
            )
            return

        self._append_log("=" * 68)
        self._append_log("Starting Task 2: Portal Output Filtering & Key Generation...")

        def worker() -> None:
            try:
                result = run_task2_pipeline(
                    file1_path=f1,
                    file2_path=f2,
                    file3_path=f3,
                    log_fn=lambda msg: self._event_queue.put(("log", msg)),
                    progress_fn=lambda val: self._event_queue.put(("progress", val)),
                )
                self._event_queue.put(("task2_done", result))
            except Exception as exc:
                self._event_queue.put(("error", exc))

        self._start_worker(worker, "Running Task 2...")

    def _poll_event_queue(self) -> None:
        if self._is_running and self._task_start_time is not None:
            elapsed = time.perf_counter() - self._task_start_time
            self._elapsed_var.set(f"Elapsed: {elapsed:.2f}s")

        try:
            while True:
                event_type, payload = self._event_queue.get_nowait()

                if event_type == "log":
                    self._append_log(str(payload))

                elif event_type == "progress":
                    self.progress_bar.set(float(payload))

                elif event_type == "task1_done":
                    result: Task1Result = payload
                    elapsed = self._finalize_run("Task 1 Completed")
                    self._task1_output_dir = result.output_dir
                    self.t1_open_btn.configure(state="normal")
                    self._append_log(
                        f"Task 1 finished in {elapsed:.2f}s — {result.final_unique_rows:,} unique rows written to 3 files."
                    )
                    messagebox.showinfo(
                        "Task 1 Complete",
                        f"Generated 3 Portal Input files in:\n{result.output_dir}\n\n"
                        f"Sheets Processed: {result.sheets_processed}\n"
                        f"Total Extracted Rows: {result.total_extracted_rows:,}\n"
                        f"Blank Rows Removed: {result.blank_rows_removed:,}\n"
                        f"Duplicates Removed: {result.duplicate_rows_removed:,}\n"
                        f"Final Unique Rows: {result.final_unique_rows:,}\n"
                        f"Elapsed Time: {elapsed:.2f}s",
                    )

                elif event_type == "task2_done":
                    result2: Task2Result = payload
                    elapsed = self._finalize_run("Task 2 Completed")
                    self._task2_output_dir = result2.output_dirs[0]
                    self.t2_open_btn.configure(state="normal")
                    self._append_log(f"Task 2 finished in {elapsed:.2f}s.")
                    messagebox.showinfo(
                        "Task 2 Complete",
                        f"Portal output processing completed in {elapsed:.2f}s.\n\n"
                        f"File 1 ({result2.file1_name}): {result2.file1_rows:,} rows verified (untouched)\n"
                        f"File 2 Final Rows: {result2.file2_stats.final_rows:,} "
                        f"(from {result2.file2_stats.initial_rows:,})\n"
                        f"File 3 Final Rows: {result2.file3_stats.final_rows:,} "
                        f"(from {result2.file3_stats.initial_rows:,})\n\n"
                        f"Output Folder:\n{self._task2_output_dir}",
                    )

                elif event_type == "error":
                    exc: Exception = payload
                    elapsed = self._finalize_run("Error")
                    self._append_log(f"ERROR ({elapsed:.2f}s): {exc}")
                    title = (
                        "Data / File Error"
                        if isinstance(exc, ExcelProcessingError)
                        else "Unexpected Error"
                    )
                    messagebox.showerror(title, str(exc))

        except queue.Empty:
            pass

        self.after(50, self._poll_event_queue)

    def _finalize_run(self, final_status: str) -> float:
        elapsed = (
            time.perf_counter() - self._task_start_time
            if self._task_start_time is not None
            else 0.0
        )
        self._is_running = False
        self._task_start_time = None
        self._set_controls_enabled(True)
        self._status_var.set(final_status)
        self._elapsed_var.set(f"Elapsed: {elapsed:.2f}s")
        return elapsed
