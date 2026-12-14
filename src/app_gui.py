from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable, Dict, List, Optional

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

PALETTE = {
    "app_bg": ("#F1F5F9", "#0B1120"),
    "sidebar_bg": ("#FFFFFF", "#111827"),
    "card_bg": ("#FFFFFF", "#162032"),
    "subcard_bg": ("#F8FAFC", "#1E293B"),
    "border": ("#E2E8F0", "#263449"),
    "text_primary": ("#0F172A", "#F8FAFC"),
    "text_secondary": ("#475569", "#94A3B8"),
    "text_muted": ("#64748B", "#64748B"),
    "accent": ("#2563EB", "#3B82F6"),
    "accent_hover": ("#1D4ED8", "#2563EB"),
    "nav_active_bg": ("#EFF6FF", "#1E3A5F"),
    "nav_active_text": ("#1D4ED8", "#93C5FD"),
    "nav_hover": ("#F1F5F9", "#1E293B"),
    "secondary_btn": ("#E2E8F0", "#1E293B"),
    "secondary_hover": ("#CBD5E1", "#334155"),
    "console_bg": ("#F8FAFC", "#0A0F1C"),
    "console_text": ("#0F172A", "#E2E8F0"),
    "status_ready_bg": ("#E2E8F0", "#1E293B"),
    "status_ready_fg": ("#334155", "#CBD5E1"),
    "status_run_bg": ("#DBEAFE", "#1E3A8A"),
    "status_run_fg": ("#1D4ED8", "#93C5FD"),
    "status_ok_bg": ("#DCFCE7", "#064E3B"),
    "status_ok_fg": ("#15803D", "#6EE7B7"),
    "status_err_bg": ("#FEE2E2", "#7F1D1D"),
    "status_err_fg": ("#B91C1C", "#FCA5A5"),
}


class DeleteCooApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        self.title("Delete Coo Suite — Enterprise Excel Pipeline")
        self.geometry("1120x780")
        self.minsize(980, 700)
        self.configure(fg_color=PALETTE["app_bg"])

        self._event_queue: queue.Queue[tuple] = queue.Queue()
        self._is_running = False
        self._task_start_time: Optional[float] = None
        self._active_page = "task1"

        self._portals_root_dir: Optional[str] = None
        self._portals_input_dir: Optional[str] = None
        self._portals_output_dir: Optional[str] = None

        self._delete_coo_var = ctk.StringVar()
        self._file1_var = ctk.StringVar()
        self._file2_var = ctk.StringVar()
        self._file3_var = ctk.StringVar()
        self._status_var = ctk.StringVar(value="READY")
        self._elapsed_var = ctk.StringVar(value="0.00s")
        self._progress_pct_var = ctk.StringVar(value="0%")
        self._workspace_path_var = ctk.StringVar(value="Select Delete Coo workbook to initialize")

        self._t1_kpi_vars: Dict[str, ctk.StringVar] = {
            "sheets": ctk.StringVar(value="—"),
            "extracted": ctk.StringVar(value="—"),
            "removed": ctk.StringVar(value="—"),
            "unique": ctk.StringVar(value="—"),
        }
        self._t2_kpi_vars: Dict[str, ctk.StringVar] = {
            "file1": ctk.StringVar(value="—"),
            "file2": ctk.StringVar(value="—"),
            "file3": ctk.StringVar(value="—"),
            "filtered": ctk.StringVar(value="—"),
        }

        self._all_action_buttons: List[ctk.CTkButton] = []
        self._build_ui()
        self._switch_page("task1")
        self.after(50, self._poll_event_queue)

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main_area()

    def _build_sidebar(self) -> None:
        sidebar = ctk.CTkFrame(
            self,
            width=255,
            corner_radius=0,
            fg_color=PALETTE["sidebar_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        sidebar.grid(row=0, column=0, sticky="nsew")
        sidebar.grid_propagate(False)
        sidebar.grid_columnconfigure(0, weight=1)
        sidebar.grid_rowconfigure(4, weight=1)

        brand_frame = ctk.CTkFrame(sidebar, fg_color="transparent")
        brand_frame.grid(row=0, column=0, padx=20, pady=(24, 18), sticky="ew")

        badge = ctk.CTkLabel(
            brand_frame,
            text="ENTERPRISE EDITION  •  v2.0",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=PALETTE["accent"],
        )
        badge.pack(anchor="w")

        ctk.CTkLabel(
            brand_frame,
            text="Delete Coo Suite",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color=PALETTE["text_primary"],
        ).pack(anchor="w", pady=(2, 0))

        ctk.CTkLabel(
            brand_frame,
            text="Supply Chain & Portal Automation",
            font=ctk.CTkFont(size=12),
            text_color=PALETTE["text_secondary"],
        ).pack(anchor="w", pady=(2, 0))

        ctk.CTkFrame(sidebar, height=1, fg_color=PALETTE["border"]).grid(
            row=1, column=0, padx=20, pady=(0, 16), sticky="ew"
        )

        nav_section = ctk.CTkFrame(sidebar, fg_color="transparent")
        nav_section.grid(row=2, column=0, padx=14, sticky="ew")
        nav_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            nav_section,
            text="WORKFLOW STAGES",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).grid(row=0, column=0, padx=8, pady=(0, 8), sticky="w")

        self.nav_t1_btn = ctk.CTkButton(
            nav_section,
            text="01   Portal Input Generation",
            anchor="w",
            height=42,
            corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=lambda: self._switch_page("task1"),
        )
        self.nav_t1_btn.grid(row=1, column=0, pady=(0, 6), sticky="ew")

        self.nav_t2_btn = ctk.CTkButton(
            nav_section,
            text="02   Portal Output Filtering",
            anchor="w",
            height=42,
            corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=lambda: self._switch_page("task2"),
        )
        self.nav_t2_btn.grid(row=2, column=0, pady=(0, 6), sticky="ew")

        workspace_card = ctk.CTkFrame(
            sidebar,
            corner_radius=10,
            fg_color=PALETTE["subcard_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        workspace_card.grid(row=3, column=0, padx=16, pady=(18, 0), sticky="ew")
        workspace_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            workspace_card,
            text="PORTALS WORKSPACE",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).grid(row=0, column=0, padx=12, pady=(10, 4), sticky="w")

        ctk.CTkLabel(
            workspace_card,
            textvariable=self._workspace_path_var,
            font=ctk.CTkFont(size=11),
            text_color=PALETTE["text_secondary"],
            wraplength=195,
            justify="left",
        ).grid(row=1, column=0, padx=12, pady=(0, 8), sticky="w")

        self.open_root_btn = ctk.CTkButton(
            workspace_card,
            text="Open Portals Folder",
            height=30,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            state="disabled",
            command=lambda: self._open_directory(self._portals_root_dir),
        )
        self.open_root_btn.grid(row=2, column=0, padx=12, pady=(0, 12), sticky="ew")

        footer = ctk.CTkFrame(sidebar, fg_color="transparent")
        footer.grid(row=5, column=0, padx=16, pady=(10, 18), sticky="ew")
        footer.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            footer,
            text="APPEARANCE MODE",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).grid(row=0, column=0, pady=(0, 6), sticky="w")

        self.theme_switch = ctk.CTkSegmentedButton(
            footer,
            values=["Dark", "Light", "System"],
            height=32,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            selected_color=PALETTE["accent"],
            selected_hover_color=PALETTE["accent_hover"],
            command=self._change_theme,
        )
        self.theme_switch.set("Dark")
        self.theme_switch.grid(row=1, column=0, pady=(0, 10), sticky="ew")

        self.reset_btn = ctk.CTkButton(
            footer,
            text="Reset Selections",
            height=32,
            corner_radius=8,
            font=ctk.CTkFont(size=12),
            fg_color="transparent",
            border_width=1,
            border_color=PALETTE["border"],
            text_color=PALETTE["text_secondary"],
            hover_color=PALETTE["nav_hover"],
            command=self._reset_workspace,
        )
        self.reset_btn.grid(row=2, column=0, sticky="ew")
        self._all_action_buttons.append(self.reset_btn)

    def _build_main_area(self) -> None:
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=1, padx=22, pady=18, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=0)
        main.grid_rowconfigure(2, weight=1)

        top_bar = ctk.CTkFrame(main, fg_color="transparent")
        top_bar.grid(row=0, column=0, pady=(0, 14), sticky="ew")
        top_bar.grid_columnconfigure(0, weight=1)

        title_col = ctk.CTkFrame(top_bar, fg_color="transparent")
        title_col.grid(row=0, column=0, sticky="w")

        self.page_title_lbl = ctk.CTkLabel(
            title_col,
            text="",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color=PALETTE["text_primary"],
        )
        self.page_title_lbl.pack(anchor="w")

        self.page_subtitle_lbl = ctk.CTkLabel(
            title_col,
            text="",
            font=ctk.CTkFont(size=12),
            text_color=PALETTE["text_secondary"],
        )
        self.page_subtitle_lbl.pack(anchor="w", pady=(2, 0))

        status_col = ctk.CTkFrame(top_bar, fg_color="transparent")
        status_col.grid(row=0, column=1, sticky="e")

        self.status_badge = ctk.CTkLabel(
            status_col,
            textvariable=self._status_var,
            font=ctk.CTkFont(size=11, weight="bold"),
            corner_radius=12,
            padx=12,
            pady=4,
            fg_color=PALETTE["status_ready_bg"],
            text_color=PALETTE["status_ready_fg"],
        )
        self.status_badge.pack(side="right", padx=(10, 0))

        ctk.CTkLabel(
            status_col,
            textvariable=self._elapsed_var,
            font=ctk.CTkFont(family="Consolas", size=12, weight="bold"),
            text_color=PALETTE["text_secondary"],
        ).pack(side="right")

        self.content_container = ctk.CTkFrame(main, fg_color="transparent")
        self.content_container.grid(row=1, column=0, sticky="ew")
        self.content_container.grid_columnconfigure(0, weight=1)

        self.task1_page = self._create_task1_page(self.content_container)
        self.task2_page = self._create_task2_page(self.content_container)

        console_card = ctk.CTkFrame(
            main,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        console_card.grid(row=2, column=0, pady=(14, 0), sticky="nsew")
        console_card.grid_columnconfigure(0, weight=1)
        console_card.grid_rowconfigure(2, weight=1)

        console_hdr = ctk.CTkFrame(console_card, fg_color="transparent")
        console_hdr.grid(row=0, column=0, padx=16, pady=(12, 6), sticky="ew")
        console_hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            console_hdr,
            text="EXECUTION LOG & AUDIT TRAIL",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            console_hdr,
            textvariable=self._progress_pct_var,
            font=ctk.CTkFont(family="Consolas", size=11, weight="bold"),
            text_color=PALETTE["accent"],
        ).grid(row=0, column=1, padx=(0, 12), sticky="e")

        self.clear_log_btn = ctk.CTkButton(
            console_hdr,
            text="Clear",
            width=64,
            height=24,
            corner_radius=6,
            font=ctk.CTkFont(size=11),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            command=self._clear_log,
        )
        self.clear_log_btn.grid(row=0, column=2, sticky="e")

        self.progress_bar = ctk.CTkProgressBar(
            console_card,
            height=6,
            corner_radius=3,
            progress_color=PALETTE["accent"],
            fg_color=PALETTE["subcard_bg"],
        )
        self.progress_bar.grid(row=1, column=0, padx=16, pady=(0, 10), sticky="ew")
        self.progress_bar.set(0.0)

        self.log_textbox = ctk.CTkTextbox(
            console_card,
            font=ctk.CTkFont(family="Consolas", size=12),
            fg_color=PALETTE["console_bg"],
            text_color=PALETTE["console_text"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=8,
            wrap="word",
            state="disabled",
        )
        self.log_textbox.grid(row=2, column=0, padx=16, pady=(0, 14), sticky="nsew")

    def _create_kpi_strip(
        self,
        parent: ctk.CTkFrame,
        items: List[tuple[str, ctk.StringVar]],
    ) -> ctk.CTkFrame:
        strip = ctk.CTkFrame(parent, fg_color="transparent")
        for idx, (label, var) in enumerate(items):
            strip.grid_columnconfigure(idx, weight=1)
            card = ctk.CTkFrame(
                strip,
                corner_radius=10,
                fg_color=PALETTE["card_bg"],
                border_width=1,
                border_color=PALETTE["border"],
            )
            pad_r = 0 if idx == len(items) - 1 else 10
            card.grid(row=0, column=idx, padx=(0, pad_r), sticky="ew")

            ctk.CTkLabel(
                card,
                text=label.upper(),
                font=ctk.CTkFont(size=10, weight="bold"),
                text_color=PALETTE["text_muted"],
            ).pack(anchor="w", padx=14, pady=(10, 2))

            ctk.CTkLabel(
                card,
                textvariable=var,
                font=ctk.CTkFont(size=20, weight="bold"),
                text_color=PALETTE["text_primary"],
            ).pack(anchor="w", padx=14, pady=(0, 10))
        return strip

    def _create_task1_page(self, parent: ctk.CTkFrame) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)

        kpi_strip = self._create_kpi_strip(
            page,
            [
                ("Sheets Processed", self._t1_kpi_vars["sheets"]),
                ("Rows Extracted", self._t1_kpi_vars["extracted"]),
                ("Blank / Dupes Removed", self._t1_kpi_vars["removed"]),
                ("Final Unique Rows", self._t1_kpi_vars["unique"]),
            ],
        )
        kpi_strip.grid(row=0, column=0, pady=(0, 12), sticky="ew")

        card = ctk.CTkFrame(
            page,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        card.grid(row=1, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            card,
            text="SOURCE WORKBOOK  (DELETE COO)",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).grid(row=0, column=0, padx=18, pady=(16, 6), sticky="w")

        picker_row = ctk.CTkFrame(card, fg_color="transparent")
        picker_row.grid(row=1, column=0, padx=18, pady=(0, 12), sticky="ew")
        picker_row.grid_columnconfigure(0, weight=1)

        entry = ctk.CTkEntry(
            picker_row,
            textvariable=self._delete_coo_var,
            placeholder_text="Select Delete Coo Excel workbook (.xlsx / .xlsb / .xls)...",
            height=38,
            corner_radius=8,
            fg_color=PALETTE["subcard_bg"],
            border_color=PALETTE["border"],
            text_color=PALETTE["text_primary"],
            state="readonly",
        )
        entry.grid(row=0, column=0, padx=(0, 10), sticky="ew")

        self.t1_browse_btn = ctk.CTkButton(
            picker_row,
            text="Browse File",
            width=120,
            height=38,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            command=self._browse_delete_coo,
        )
        self.t1_browse_btn.grid(row=0, column=1)
        self._all_action_buttons.append(self.t1_browse_btn)

        info_box = ctk.CTkFrame(
            card,
            corner_radius=8,
            fg_color=PALETTE["subcard_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        info_box.grid(row=2, column=0, padx=18, pady=(0, 14), sticky="ew")

        files_preview = "\n".join(f"  •  {name}" for name in TASK1_OUTPUT_FILENAMES)
        info_text = (
            "Creates  Portals/Input  &  Portals/Output  in the same directory as your source workbook.\n"
            f"Generates 3 deduplicated Portal Input files inside  Portals/Input:\n{files_preview}"
        )
        ctk.CTkLabel(
            info_box,
            text=info_text,
            justify="left",
            font=ctk.CTkFont(size=12),
            text_color=PALETTE["text_secondary"],
        ).pack(anchor="w", padx=14, pady=10)

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=3, column=0, padx=18, pady=(0, 16), sticky="ew")

        self.t1_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 1  —  Generate Portal Inputs",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=40,
            width=285,
            corner_radius=8,
            fg_color=PALETTE["accent"],
            hover_color=PALETTE["accent_hover"],
            command=self._start_task1,
        )
        self.t1_run_btn.grid(row=0, column=0, padx=(0, 10))
        self._all_action_buttons.append(self.t1_run_btn)

        self.t1_open_btn = ctk.CTkButton(
            btn_row,
            text="Open Portals / Input",
            height=40,
            width=175,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            state="disabled",
            command=lambda: self._open_directory(self._portals_input_dir),
        )
        self.t1_open_btn.grid(row=0, column=1)

        return page

    def _create_task2_page(self, parent: ctk.CTkFrame) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)

        kpi_strip = self._create_kpi_strip(
            page,
            [
                ("File 1 Verified Rows", self._t2_kpi_vars["file1"]),
                ("File 2 Final Rows", self._t2_kpi_vars["file2"]),
                ("File 3 Final Rows", self._t2_kpi_vars["file3"]),
                ("Total Rows Filtered", self._t2_kpi_vars["filtered"]),
            ],
        )
        kpi_strip.grid(row=0, column=0, pady=(0, 12), sticky="ew")

        card = ctk.CTkFrame(
            page,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        card.grid(row=1, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        selectors = [
            (
                "FILE 1  •  Location Controller Parts Export By Part Man(Output)",
                self._file1_var,
                "Select File 1 (Validated & kept untouched)...",
            ),
            (
                "FILE 2  •  Location Controller Portal Sources Export By Part Man (Output)",
                self._file2_var,
                "Select File 2 (Filtered + New Facility & Key added)...",
            ),
            (
                "FILE 3  •  Location Controller Parts Portal Export By Part And Man (Output)",
                self._file3_var,
                "Select File 3 (Filtered + New Facility & Key added)...",
            ),
        ]

        for idx, (label_text, var, placeholder) in enumerate(selectors):
            row_base = idx * 2
            top_pad = 14 if idx == 0 else 8
            ctk.CTkLabel(
                card,
                text=label_text,
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color=PALETTE["text_muted"],
            ).grid(row=row_base, column=0, padx=18, pady=(top_pad, 4), sticky="w")

            row_frame = ctk.CTkFrame(card, fg_color="transparent")
            row_frame.grid(row=row_base + 1, column=0, padx=18, pady=(0, 2), sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            entry = ctk.CTkEntry(
                row_frame,
                textvariable=var,
                placeholder_text=placeholder,
                height=34,
                corner_radius=8,
                fg_color=PALETTE["subcard_bg"],
                border_color=PALETTE["border"],
                text_color=PALETTE["text_primary"],
                state="readonly",
            )
            entry.grid(row=0, column=0, padx=(0, 10), sticky="ew")

            btn = ctk.CTkButton(
                row_frame,
                text="Browse",
                width=110,
                height=34,
                corner_radius=8,
                font=ctk.CTkFont(size=12, weight="bold"),
                fg_color=PALETTE["secondary_btn"],
                hover_color=PALETTE["secondary_hover"],
                text_color=PALETTE["text_primary"],
                command=lambda v=var, t=label_text: self._browse_file(v, t),
            )
            btn.grid(row=0, column=1)
            self._all_action_buttons.append(btn)

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=6, column=0, padx=18, pady=(14, 16), sticky="ew")

        self.t2_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 2  —  Filter & Export to Portals/Output",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=40,
            width=335,
            corner_radius=8,
            fg_color=PALETTE["accent"],
            hover_color=PALETTE["accent_hover"],
            command=self._start_task2,
        )
        self.t2_run_btn.grid(row=0, column=0, padx=(0, 10))
        self._all_action_buttons.append(self.t2_run_btn)

        self.t2_open_btn = ctk.CTkButton(
            btn_row,
            text="Open Portals / Output",
            height=40,
            width=185,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            state="disabled",
            command=lambda: self._open_directory(self._portals_output_dir),
        )
        self.t2_open_btn.grid(row=0, column=1)

        return page

    def _switch_page(self, page_key: str) -> None:
        self._active_page = page_key
        self.task1_page.grid_forget()
        self.task2_page.grid_forget()

        if page_key == "task1":
            self.task1_page.grid(row=0, column=0, sticky="ew")
            self.page_title_lbl.configure(text="Task 1: Portal Input Generation")
            self.page_subtitle_lbl.configure(
                text="Consolidate multi-sheet Delete Coo data, deduplicate pairs, and export to Portals/Input"
            )
            self.nav_t1_btn.configure(
                fg_color=PALETTE["nav_active_bg"],
                text_color=PALETTE["nav_active_text"],
                hover_color=PALETTE["nav_active_bg"],
            )
            self.nav_t2_btn.configure(
                fg_color="transparent",
                text_color=PALETTE["text_secondary"],
                hover_color=PALETTE["nav_hover"],
            )
        else:
            self.task2_page.grid(row=0, column=0, sticky="ew")
            self.page_title_lbl.configure(text="Task 2: Portal Output Filtering & Keys")
            self.page_subtitle_lbl.configure(
                text="Validate outputs, apply facility/status filters, generate composite keys, and export to Portals/Output"
            )
            self.nav_t2_btn.configure(
                fg_color=PALETTE["nav_active_bg"],
                text_color=PALETTE["nav_active_text"],
                hover_color=PALETTE["nav_active_bg"],
            )
            self.nav_t1_btn.configure(
                fg_color="transparent",
                text_color=PALETTE["text_secondary"],
                hover_color=PALETTE["nav_hover"],
            )

    def _change_theme(self, mode: str) -> None:
        ctk.set_appearance_mode(mode)

    def _set_status_badge(self, text: str, state: str) -> None:
        self._status_var.set(text)
        colors = {
            "ready": (PALETTE["status_ready_bg"], PALETTE["status_ready_fg"]),
            "running": (PALETTE["status_run_bg"], PALETTE["status_run_fg"]),
            "ok": (PALETTE["status_ok_bg"], PALETTE["status_ok_fg"]),
            "error": (PALETTE["status_err_bg"], PALETTE["status_err_fg"]),
        }
        bg, fg = colors.get(state, colors["ready"])
        self.status_badge.configure(fg_color=bg, text_color=fg)

    def _browse_delete_coo(self) -> None:
        selected = filedialog.askopenfilename(
            title="Select Delete Coo Workbook",
            filetypes=EXCEL_FILETYPES,
        )
        if selected:
            self._delete_coo_var.set(selected)
            portals_preview = Path(selected).resolve().parent / "Portals"
            self._workspace_path_var.set(str(portals_preview))

    def _browse_file(self, target_var: ctk.StringVar, dialog_title: str) -> None:
        selected = filedialog.askopenfilename(
            title=dialog_title,
            filetypes=EXCEL_FILETYPES,
        )
        if selected:
            target_var.set(selected)

    def _reset_workspace(self) -> None:
        if self._is_running:
            return
        self._delete_coo_var.set("")
        self._file1_var.set("")
        self._file2_var.set("")
        self._file3_var.set("")
        self._portals_root_dir = None
        self._portals_input_dir = None
        self._portals_output_dir = None
        self._workspace_path_var.set("Select Delete Coo workbook to initialize")
        self.open_root_btn.configure(state="disabled")
        self.t1_open_btn.configure(state="disabled")
        self.t2_open_btn.configure(state="disabled")
        for var in list(self._t1_kpi_vars.values()) + list(self._t2_kpi_vars.values()):
            var.set("—")
        self.progress_bar.set(0.0)
        self._progress_pct_var.set("0%")
        self._elapsed_var.set("0.00s")
        self._set_status_badge("READY", "ready")
        self._append_log("Workspace selections reset.")

    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        for btn in self._all_action_buttons:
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
        self._progress_pct_var.set("0%")
        self._set_status_badge(status_label, "running")
        self._elapsed_var.set("0.00s")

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

        self._append_log("=" * 72)
        self._append_log("Starting Task 1: Portal Input Generation...")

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

        self._start_worker(worker, "RUNNING TASK 1")

    def _start_task2(self) -> None:
        f1 = self._file1_var.get().strip()
        f2 = self._file2_var.get().strip()
        f3 = self._file3_var.get().strip()
        base_source = self._delete_coo_var.get().strip() or None

        if not f1 or not f2 or not f3:
            messagebox.showwarning(
                "Missing Input Files",
                "Please select all three Portal Output Excel files before running Task 2.",
            )
            return

        self._append_log("=" * 72)
        self._append_log("Starting Task 2: Portal Output Filtering & Key Generation...")

        def worker() -> None:
            try:
                result = run_task2_pipeline(
                    file1_path=f1,
                    file2_path=f2,
                    file3_path=f3,
                    log_fn=lambda msg: self._event_queue.put(("log", msg)),
                    progress_fn=lambda val: self._event_queue.put(("progress", val)),
                    base_source_path=base_source,
                )
                self._event_queue.put(("task2_done", result))
            except Exception as exc:
                self._event_queue.put(("error", exc))

        self._start_worker(worker, "RUNNING TASK 2")

    def _poll_event_queue(self) -> None:
        if self._is_running and self._task_start_time is not None:
            elapsed = time.perf_counter() - self._task_start_time
            self._elapsed_var.set(f"{elapsed:.2f}s")

        try:
            while True:
                event_type, payload = self._event_queue.get_nowait()

                if event_type == "log":
                    self._append_log(str(payload))

                elif event_type == "progress":
                    val = max(0.0, min(1.0, float(payload)))
                    self.progress_bar.set(val)
                    self._progress_pct_var.set(f"{int(val * 100)}%")

                elif event_type == "task1_done":
                    result: Task1Result = payload
                    elapsed = self._finalize_run("COMPLETED", "ok")
                    self._portals_root_dir = result.portals_root_dir
                    self._portals_input_dir = result.input_dir
                    self._portals_output_dir = result.output_dir
                    self._workspace_path_var.set(result.portals_root_dir)
                    self.open_root_btn.configure(state="normal")
                    self.t1_open_btn.configure(state="normal")
                    self.t2_open_btn.configure(state="normal")

                    self._t1_kpi_vars["sheets"].set(f"{result.sheets_processed:,}")
                    self._t1_kpi_vars["extracted"].set(f"{result.total_extracted_rows:,}")
                    self._t1_kpi_vars["removed"].set(
                        f"{(result.blank_rows_removed + result.duplicate_rows_removed):,}"
                    )
                    self._t1_kpi_vars["unique"].set(f"{result.final_unique_rows:,}")

                    self._append_log(
                        f"Task 1 finished in {elapsed:.2f}s — {result.final_unique_rows:,} unique rows saved to Portals/Input."
                    )
                    messagebox.showinfo(
                        "Task 1 Complete",
                        f"Generated 3 Portal Input files in:\n{result.input_dir}\n\n"
                        f"Portal Output folder initialized at:\n{result.output_dir}\n\n"
                        f"Sheets Processed: {result.sheets_processed}\n"
                        f"Total Extracted Rows: {result.total_extracted_rows:,}\n"
                        f"Blank Rows Removed: {result.blank_rows_removed:,}\n"
                        f"Duplicates Removed: {result.duplicate_rows_removed:,}\n"
                        f"Final Unique Rows: {result.final_unique_rows:,}\n"
                        f"Elapsed Time: {elapsed:.2f}s",
                    )

                elif event_type == "task2_done":
                    result2: Task2Result = payload
                    elapsed = self._finalize_run("COMPLETED", "ok")
                    self._portals_root_dir = result2.portals_root_dir
                    self._portals_output_dir = result2.output_dir
                    self._workspace_path_var.set(result2.portals_root_dir)
                    self.open_root_btn.configure(state="normal")
                    self.t2_open_btn.configure(state="normal")

                    total_filtered = (
                        (result2.file2_stats.initial_rows - result2.file2_stats.final_rows)
                        + (result2.file3_stats.initial_rows - result2.file3_stats.final_rows)
                    )
                    self._t2_kpi_vars["file1"].set(f"{result2.file1_rows:,}")
                    self._t2_kpi_vars["file2"].set(f"{result2.file2_stats.final_rows:,}")
                    self._t2_kpi_vars["file3"].set(f"{result2.file3_stats.final_rows:,}")
                    self._t2_kpi_vars["filtered"].set(f"{total_filtered:,}")

                    self._append_log(f"Task 2 finished in {elapsed:.2f}s.")
                    messagebox.showinfo(
                        "Task 2 Complete",
                        f"Portal output processing completed in {elapsed:.2f}s.\n\n"
                        f"File 1 ({result2.file1_name}): {result2.file1_rows:,} rows verified (untouched)\n"
                        f"File 2 Final Rows: {result2.file2_stats.final_rows:,} "
                        f"(from {result2.file2_stats.initial_rows:,})\n"
                        f"File 3 Final Rows: {result2.file3_stats.final_rows:,} "
                        f"(from {result2.file3_stats.initial_rows:,})\n\n"
                        f"Saved inside Portals/Output:\n{result2.output_dir}",
                    )

                elif event_type == "error":
                    exc: Exception = payload
                    elapsed = self._finalize_run("ERROR", "error")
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

    def _finalize_run(self, final_status: str, badge_state: str) -> float:
        elapsed = (
            time.perf_counter() - self._task_start_time
            if self._task_start_time is not None
            else 0.0
        )
        self._is_running = False
        self._task_start_time = None
        self._set_controls_enabled(True)
        self._set_status_badge(final_status, badge_state)
        self._elapsed_var.set(f"{elapsed:.2f}s")
        return elapsed
