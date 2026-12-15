from __future__ import annotations

import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable, Dict, List, Optional

import customtkinter as ctk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    class _BaseWindow(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *args, **kwargs) -> None:
            super().__init__(*args, **kwargs)
            self.TkdndVersion = TkinterDnD._require(self)

    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False

    class _BaseWindow(ctk.CTk):  # type: ignore[no-redef]
        pass


from excel_io import ExcelProcessingError
from file_classifier import (
    FileClassification,
    ROLE_COO_TARIFF,
    ROLE_DISPLAY_NAMES,
    ROLE_PROCESSED_FILE2,
    ROLE_PROCESSED_FILE3,
    ROLE_TASK1_DELETE_COO,
    ROLE_TASK2_FILE1,
    ROLE_TASK2_FILE2,
    ROLE_TASK2_FILE3,
    classify_excel_file,
    get_downloads_directory,
    scan_downloads_for_roles,
    scan_folder_for_roles,
)
from processors import (
    TASK1_OUTPUT_FILENAMES,
    Task1Result,
    Task2Result,
    Task3Result,
    run_task1_pipeline,
    run_task2_pipeline,
    run_task3_pipeline,
)

EXCEL_FILETYPES = [
    ("Excel Workbooks", "*.xlsx *.xlsb *.xls"),
    ("All Files", "*.*"),
]

PALETTE = {
    "app_bg": ("#F1F5F9", "#090E1A"),
    "sidebar_bg": ("#FFFFFF", "#0F172A"),
    "card_bg": ("#FFFFFF", "#131C31"),
    "subcard_bg": ("#F8FAFC", "#1B263B"),
    "dropzone_bg": ("#F8FAFC", "#0D1526"),
    "dropzone_border": ("#93C5FD", "#3B82F6"),
    "border": ("#E2E8F0", "#24324D"),
    "text_primary": ("#0F172A", "#F8FAFC"),
    "text_secondary": ("#475569", "#94A3B8"),
    "text_muted": ("#64748B", "#64748B"),
    "accent": ("#2563EB", "#3B82F6"),
    "accent_hover": ("#1D4ED8", "#2563EB"),
    "smart_btn": ("#0F766E", "#0D9488"),
    "smart_hover": ("#115E59", "#0F766E"),
    "nav_active_bg": ("#EFF6FF", "#1E3A5F"),
    "nav_active_text": ("#1D4ED8", "#93C5FD"),
    "nav_hover": ("#F1F5F9", "#1E293B"),
    "secondary_btn": ("#E2E8F0", "#1E293B"),
    "secondary_hover": ("#CBD5E1", "#334155"),
    "console_bg": ("#F8FAFC", "#070B14"),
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


def resolve_asset_path(relative_path: str) -> Optional[Path]:
    candidates: List[Path] = []
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.append(Path(meipass) / relative_path)
        candidates.append(Path(sys.executable).resolve().parent / relative_path)
    src_dir = Path(__file__).resolve().parent
    candidates.append(src_dir.parent / relative_path)
    candidates.append(src_dir / relative_path)
    for p in candidates:
        if p.is_file():
            return p
    return None


def parse_tkdnd_paths(raw_data: str) -> List[str]:
    if not raw_data:
        return []
    tokens = re.findall(r"\{([^}]*)\}|(\S+)", raw_data)
    paths: List[str] = []
    for braced, plain in tokens:
        candidate = (braced or plain).strip()
        if candidate:
            paths.append(candidate)
    return paths


class DeleteCooApp(_BaseWindow):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        self.title("Delete Coo Suite — Enterprise Excel Pipeline")
        self.geometry("1200x865")
        self.minsize(1060, 775)
        self.configure(fg_color=PALETTE["app_bg"])
        self._apply_window_icon()

        self._event_queue: queue.Queue[tuple] = queue.Queue()
        self._is_running = False
        self._task_start_time: Optional[float] = None
        self._active_page = "task1"
        self._stage_done: Dict[str, bool] = {"task1": False, "task2": False, "task3": False}

        self._portals_root_dir: Optional[str] = None
        self._portals_input_dir: Optional[str] = None
        self._portals_output_dir: Optional[str] = None
        self._done_file_path: Optional[str] = None

        self._delete_coo_var = ctk.StringVar()
        self._file1_var = ctk.StringVar()
        self._file2_var = ctk.StringVar()
        self._file3_var = ctk.StringVar()

        self._t3_data_var = ctk.StringVar()
        self._t3_tariff_var = ctk.StringVar()
        self._t3_sources_var = ctk.StringVar()
        self._t3_parts_var = ctk.StringVar()

        self._slot_badges: List[tuple[ctk.StringVar, ctk.CTkLabel]] = []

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
            "tariff": ctk.StringVar(value="—"),
            "file2": ctk.StringVar(value="—"),
            "file3": ctk.StringVar(value="—"),
            "filtered": ctk.StringVar(value="—"),
        }
        self._t3_kpi_vars: Dict[str, ctk.StringVar] = {
            "total": ctk.StringVar(value="—"),
            "keep": ctk.StringVar(value="—"),
            "delete": ctk.StringVar(value="—"),
            "found": ctk.StringVar(value="—"),
        }

        self._all_action_buttons: List[ctk.CTkButton] = []
        self._build_ui()
        self._bind_slot_badge_updates()
        self._switch_page("task1")
        self.after(50, self._poll_event_queue)

    def _apply_window_icon(self) -> None:
        ico_path = resolve_asset_path("assets/app_icon.ico")
        if ico_path and sys.platform == "win32":
            try:
                self.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        png_path = resolve_asset_path("assets/app_icon.png")
        if png_path:
            try:
                self._icon_photo = tk.PhotoImage(file=str(png_path))
                self.iconphoto(True, self._icon_photo)
            except Exception:
                pass

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main_area()

    def _build_sidebar(self) -> None:
        sidebar = ctk.CTkFrame(
            self,
            width=278,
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
        brand_frame.grid(row=0, column=0, padx=20, pady=(20, 14), sticky="ew")

        ctk.CTkLabel(
            brand_frame,
            text="ENTERPRISE EDITION  •  v4.2",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=PALETTE["accent"],
        ).pack(anchor="w")

        ctk.CTkLabel(
            brand_frame,
            text="Delete Coo Suite",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color=PALETTE["text_primary"],
        ).pack(anchor="w", pady=(2, 0))

        ctk.CTkLabel(
            brand_frame,
            text="End-to-End CoO & Portal Pipeline",
            font=ctk.CTkFont(size=12),
            text_color=PALETTE["text_secondary"],
        ).pack(anchor="w", pady=(2, 0))

        ctk.CTkFrame(sidebar, height=1, fg_color=PALETTE["border"]).grid(
            row=1, column=0, padx=20, pady=(0, 12), sticky="ew"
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
            height=40,
            corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=lambda: self._switch_page("task1"),
        )
        self.nav_t1_btn.grid(row=1, column=0, pady=(0, 6), sticky="ew")

        self.nav_t2_btn = ctk.CTkButton(
            nav_section,
            text="02   Outputs & CoO Tariff",
            anchor="w",
            height=40,
            corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=lambda: self._switch_page("task2"),
        )
        self.nav_t2_btn.grid(row=2, column=0, pady=(0, 6), sticky="ew")

        self.nav_t3_btn = ctk.CTkButton(
            nav_section,
            text="03   Final Reconciliation (_Done)",
            anchor="w",
            height=40,
            corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=lambda: self._switch_page("task3"),
        )
        self.nav_t3_btn.grid(row=3, column=0, pady=(0, 6), sticky="ew")

        workspace_card = ctk.CTkFrame(
            sidebar,
            corner_radius=10,
            fg_color=PALETTE["subcard_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        workspace_card.grid(row=3, column=0, padx=16, pady=(12, 0), sticky="ew")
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
            wraplength=215,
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
        footer.grid(row=5, column=0, padx=16, pady=(8, 16), sticky="ew")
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
            height=30,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            selected_color=PALETTE["accent"],
            selected_hover_color=PALETTE["accent_hover"],
            command=self._change_theme,
        )
        self.theme_switch.set("Dark")
        self.theme_switch.grid(row=1, column=0, pady=(0, 8), sticky="ew")

        self.reset_btn = ctk.CTkButton(
            footer,
            text="Reset Selections",
            height=30,
            corner_radius=8,
            font=ctk.CTkFont(size=12),
            fg_color="transparent",
            border_width=1,
            border_color=PALETTE["border"],
            text_color=PALETTE["text_secondary"],
            hover_color=PALETTE["nav_hover"],
            command=self._reset_workspace,
        )
        self.reset_btn.grid(row=2, column=0, pady=(0, 10), sticky="ew")
        self._all_action_buttons.append(self.reset_btn)

        credit_card = ctk.CTkFrame(
            footer,
            corner_radius=8,
            fg_color=PALETTE["subcard_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        credit_card.grid(row=3, column=0, sticky="ew")
        credit_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            credit_card,
            text="Architecture & Design by",
            font=ctk.CTkFont(size=10),
            text_color=PALETTE["text_muted"],
        ).grid(row=0, column=0, padx=10, pady=(6, 0), sticky="w")

        ctk.CTkLabel(
            credit_card,
            text="Eng. Mohamed Serag",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=PALETTE["accent"],
        ).grid(row=1, column=0, padx=10, pady=(0, 6), sticky="w")

    def _build_main_area(self) -> None:
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=1, padx=22, pady=16, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=0)
        main.grid_rowconfigure(2, weight=1)

        top_bar = ctk.CTkFrame(main, fg_color="transparent")
        top_bar.grid(row=0, column=0, pady=(0, 12), sticky="ew")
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

        badge_row = ctk.CTkFrame(status_col, fg_color="transparent")
        badge_row.pack(anchor="e")

        ctk.CTkLabel(
            badge_row,
            textvariable=self._elapsed_var,
            font=ctk.CTkFont(family="Consolas", size=12, weight="bold"),
            text_color=PALETTE["text_secondary"],
        ).pack(side="left", padx=(0, 10))

        self.status_badge = ctk.CTkLabel(
            badge_row,
            textvariable=self._status_var,
            font=ctk.CTkFont(size=11, weight="bold"),
            corner_radius=12,
            padx=12,
            pady=4,
            fg_color=PALETTE["status_ready_bg"],
            text_color=PALETTE["status_ready_fg"],
        )
        self.status_badge.pack(side="left")

        ctk.CTkLabel(
            status_col,
            text="Architecture & Design by Eng. Mohamed Serag",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).pack(anchor="e", pady=(4, 0))

        self.content_container = ctk.CTkFrame(main, fg_color="transparent")
        self.content_container.grid(row=1, column=0, sticky="ew")
        self.content_container.grid_columnconfigure(0, weight=1)

        self.task1_page = self._create_task1_page(self.content_container)
        self.task2_page = self._create_task2_page(self.content_container)
        self.task3_page = self._create_task3_page(self.content_container)

        console_card = ctk.CTkFrame(
            main,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        console_card.grid(row=2, column=0, pady=(12, 0), sticky="nsew")
        console_card.grid_columnconfigure(0, weight=1)
        console_card.grid_rowconfigure(2, weight=1)

        console_hdr = ctk.CTkFrame(console_card, fg_color="transparent")
        console_hdr.grid(row=0, column=0, padx=16, pady=(10, 6), sticky="ew")
        console_hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            console_hdr,
            text="EXECUTION LOG & SCHEMA AUDIT TRAIL",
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
        self.progress_bar.grid(row=1, column=0, padx=16, pady=(0, 8), sticky="ew")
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
        self.log_textbox.grid(row=2, column=0, padx=16, pady=(0, 12), sticky="nsew")

    def _register_drop_target(self, widget, handler: Callable[[List[str]], None]) -> None:
        if not DND_AVAILABLE:
            return
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", lambda event: handler(parse_tkdnd_paths(event.data)))
        except Exception:
            pass

    def _create_slot_badge(self, parent: ctk.CTkFrame, var: ctk.StringVar) -> ctk.CTkLabel:
        badge = ctk.CTkLabel(
            parent,
            text="EMPTY",
            font=ctk.CTkFont(size=9, weight="bold"),
            corner_radius=6,
            padx=7,
            pady=1,
            fg_color=PALETTE["status_ready_bg"],
            text_color=PALETTE["status_ready_fg"],
        )
        self._slot_badges.append((var, badge))
        return badge

    def _bind_slot_badge_updates(self) -> None:
        for var, badge in self._slot_badges:
            def _on_change(*_args, v=var, b=badge) -> None:
                if v.get().strip():
                    b.configure(
                        text="LOADED",
                        fg_color=PALETTE["status_ok_bg"],
                        text_color=PALETTE["status_ok_fg"],
                    )
                else:
                    b.configure(
                        text="EMPTY",
                        fg_color=PALETTE["status_ready_bg"],
                        text_color=PALETTE["status_ready_fg"],
                    )
            var.trace_add("write", _on_change)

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
            ).pack(anchor="w", padx=14, pady=(8, 2))

            ctk.CTkLabel(
                card,
                textvariable=var,
                font=ctk.CTkFont(size=19, weight="bold"),
                text_color=PALETTE["text_primary"],
            ).pack(anchor="w", padx=14, pady=(0, 8))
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
        kpi_strip.grid(row=0, column=0, pady=(0, 10), sticky="ew")

        card = ctk.CTkFrame(
            page,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        card.grid(row=1, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        drop_zone = ctk.CTkFrame(
            card,
            corner_radius=10,
            fg_color=PALETTE["dropzone_bg"],
            border_width=1,
            border_color=PALETTE["dropzone_border"],
        )
        drop_zone.grid(row=0, column=0, padx=18, pady=(14, 10), sticky="ew")
        drop_zone.grid_columnconfigure(0, weight=1)

        dnd_hint = (
            "Drag & Drop 'Delete Coo' Excel file here — or click Browse / Auto-Detect"
            if DND_AVAILABLE
            else "Select 'Delete Coo' Excel file via Browse or Auto-Detect"
        )
        ctk.CTkLabel(
            drop_zone,
            text=dnd_hint,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=PALETTE["accent"],
        ).grid(row=0, column=0, padx=14, pady=(10, 2), sticky="w")

        ctk.CTkLabel(
            drop_zone,
            text="Instant Schema Guard verifies 'PartNumber' and 'CompanyName' across all worksheets.",
            font=ctk.CTkFont(size=11),
            text_color=PALETTE["text_secondary"],
        ).grid(row=1, column=0, padx=14, pady=(0, 10), sticky="w")

        self._register_drop_target(drop_zone, self._handle_task1_drop)

        lbl_row = ctk.CTkFrame(card, fg_color="transparent")
        lbl_row.grid(row=1, column=0, padx=18, pady=(0, 3), sticky="ew")
        ctk.CTkLabel(
            lbl_row,
            text="SOURCE WORKBOOK  •  DELETE COO MASTER",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=PALETTE["text_muted"],
        ).pack(side="left")
        self._create_slot_badge(lbl_row, self._delete_coo_var).pack(side="right")

        picker_row = ctk.CTkFrame(card, fg_color="transparent")
        picker_row.grid(row=2, column=0, padx=18, pady=(0, 10), sticky="ew")
        picker_row.grid_columnconfigure(0, weight=1)

        entry = ctk.CTkEntry(
            picker_row,
            textvariable=self._delete_coo_var,
            placeholder_text="Delete Coo workbook path (.xlsx / .xlsb / .xls)...",
            height=36,
            corner_radius=8,
            fg_color=PALETTE["subcard_bg"],
            border_color=PALETTE["border"],
            text_color=PALETTE["text_primary"],
            state="readonly",
        )
        entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
        self._register_drop_target(entry, self._handle_task1_drop)

        self.t1_browse_btn = ctk.CTkButton(
            picker_row,
            text="Browse File",
            width=110,
            height=36,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            command=self._browse_delete_coo,
        )
        self.t1_browse_btn.grid(row=0, column=1, padx=(0, 8))
        self._all_action_buttons.append(self.t1_browse_btn)

        self.t1_auto_btn = ctk.CTkButton(
            picker_row,
            text="Auto-Detect Downloads",
            width=165,
            height=36,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["smart_btn"],
            hover_color=PALETTE["smart_hover"],
            command=self._auto_detect_task1,
        )
        self.t1_auto_btn.grid(row=0, column=2)
        self._all_action_buttons.append(self.t1_auto_btn)

        info_box = ctk.CTkFrame(
            card,
            corner_radius=8,
            fg_color=PALETTE["subcard_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        info_box.grid(row=3, column=0, padx=18, pady=(0, 12), sticky="ew")

        files_preview = "\n".join(f"  •  {name}" for name in TASK1_OUTPUT_FILENAMES)
        info_text = (
            "Exports 3 Sheet1-schema Portal Input files into  Portals/Input  and initializes  Portals/Output:\n"
            f"{files_preview}"
        )
        ctk.CTkLabel(
            info_box,
            text=info_text,
            justify="left",
            font=ctk.CTkFont(size=11),
            text_color=PALETTE["text_secondary"],
        ).pack(anchor="w", padx=14, pady=8)

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=4, column=0, padx=18, pady=(0, 14), sticky="ew")

        self.t1_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 1  —  Generate Portal Inputs",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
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
            height=38,
            width=170,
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
                ("CoO Tariff Unique Parts", self._t2_kpi_vars["tariff"]),
                ("File 2 Final Rows", self._t2_kpi_vars["file2"]),
                ("File 3 Final Rows", self._t2_kpi_vars["file3"]),
                ("Total Rows Filtered", self._t2_kpi_vars["filtered"]),
            ],
        )
        kpi_strip.grid(row=0, column=0, pady=(0, 10), sticky="ew")

        card = ctk.CTkFrame(
            page,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        card.grid(row=1, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        drop_zone = ctk.CTkFrame(
            card,
            corner_radius=10,
            fg_color=PALETTE["dropzone_bg"],
            border_width=1,
            border_color=PALETTE["dropzone_border"],
        )
        drop_zone.grid(row=0, column=0, padx=18, pady=(12, 8), sticky="ew")
        drop_zone.grid_columnconfigure(0, weight=1)

        dnd_title = (
            "Smart Drop Zone — Drag & Drop 1, 2, or all 3 Portal Output files here at once"
            if DND_AVAILABLE
            else "Smart Schema Auto-Routing — Auto-Detect from Downloads or Browse below"
        )
        ctk.CTkLabel(
            drop_zone,
            text=dnd_title,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=PALETTE["accent"],
        ).grid(row=0, column=0, padx=14, pady=(8, 2), sticky="w")

        ctk.CTkLabel(
            drop_zone,
            text="Instant background XML header scanner auto-routes each file to its exact slot without freezing.",
            font=ctk.CTkFont(size=11),
            text_color=PALETTE["text_secondary"],
        ).grid(row=1, column=0, padx=14, pady=(0, 8), sticky="w")

        self.t2_auto_btn = ctk.CTkButton(
            drop_zone,
            text="Auto-Fetch from Downloads",
            width=195,
            height=34,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["smart_btn"],
            hover_color=PALETTE["smart_hover"],
            command=self._auto_detect_task2,
        )
        self.t2_auto_btn.grid(row=0, column=1, rowspan=2, padx=14, pady=8, sticky="e")
        self._all_action_buttons.append(self.t2_auto_btn)

        self._register_drop_target(drop_zone, self._handle_task2_drop)

        selectors = [
            (
                "FILE 1  •  Parts Export By Part Man (Output)  →  Generates CoO Tariff.xlsx (Partlocations)",
                self._file1_var,
                ROLE_TASK2_FILE1,
                "Select or drop File 1 (32-column Parts Export Output)...",
            ),
            (
                "FILE 2  •  Portal Sources Export By Part Man (Output)  →  Filters & Key[P+M+C+New Facility]",
                self._file2_var,
                ROLE_TASK2_FILE2,
                "Select or drop File 2 (Portal Sources Output)...",
            ),
            (
                "FILE 3  •  Parts Portal Export By Part And Man (Output)  →  Filters & Key[P+M+C+New Facility]",
                self._file3_var,
                ROLE_TASK2_FILE3,
                "Select or drop File 3 (Parts Portal Output)...",
            ),
        ]

        for idx, (label_text, var, expected_role, placeholder) in enumerate(selectors):
            row_base = (idx * 2) + 1
            lbl_bar = ctk.CTkFrame(card, fg_color="transparent")
            lbl_bar.grid(row=row_base, column=0, padx=18, pady=(6, 3), sticky="ew")

            ctk.CTkLabel(
                lbl_bar,
                text=label_text,
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color=PALETTE["text_muted"],
            ).pack(side="left")
            self._create_slot_badge(lbl_bar, var).pack(side="right")

            row_frame = ctk.CTkFrame(card, fg_color="transparent")
            row_frame.grid(row=row_base + 1, column=0, padx=18, pady=(0, 2), sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            entry = ctk.CTkEntry(
                row_frame,
                textvariable=var,
                placeholder_text=placeholder,
                height=32,
                corner_radius=8,
                fg_color=PALETTE["subcard_bg"],
                border_color=PALETTE["border"],
                text_color=PALETTE["text_primary"],
                state="readonly",
            )
            entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
            self._register_drop_target(entry, self._handle_task2_drop)

            btn = ctk.CTkButton(
                row_frame,
                text="Browse",
                width=100,
                height=32,
                corner_radius=8,
                font=ctk.CTkFont(size=12, weight="bold"),
                fg_color=PALETTE["secondary_btn"],
                hover_color=PALETTE["secondary_hover"],
                text_color=PALETTE["text_primary"],
                command=lambda r=expected_role, t=label_text: self._browse_task2_slot(r, t),
            )
            btn.grid(row=0, column=1)
            self._all_action_buttons.append(btn)

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=7, column=0, padx=18, pady=(12, 14), sticky="ew")

        self.t2_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 2  —  Process Outputs & CoO Tariff",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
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
            height=38,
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

    def _create_task3_page(self, parent: ctk.CTkFrame) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)

        kpi_strip = self._create_kpi_strip(
            page,
            [
                ("Total _Done Rows", self._t3_kpi_vars["total"]),
                ("Flag: Keep", self._t3_kpi_vars["keep"]),
                ("Flag: Delete", self._t3_kpi_vars["delete"]),
                ("Portal Matches (Src / Prt)", self._t3_kpi_vars["found"]),
            ],
        )
        kpi_strip.grid(row=0, column=0, pady=(0, 10), sticky="ew")

        card = ctk.CTkFrame(
            page,
            corner_radius=12,
            fg_color=PALETTE["card_bg"],
            border_width=1,
            border_color=PALETTE["border"],
        )
        card.grid(row=1, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        drop_zone = ctk.CTkFrame(
            card,
            corner_radius=10,
            fg_color=PALETTE["dropzone_bg"],
            border_width=1,
            border_color=PALETTE["dropzone_border"],
        )
        drop_zone.grid(row=0, column=0, padx=18, pady=(12, 6), sticky="ew")
        drop_zone.grid_columnconfigure(0, weight=1)

        dnd_title = (
            "Smart Reconciliation Drop Zone — Drop Delete Coo + Portals/Output files or Auto-Load"
            if DND_AVAILABLE
            else "One-Click Workspace Auto-Load or Browse individual files below"
        )
        ctk.CTkLabel(
            drop_zone,
            text=dnd_title,
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=PALETTE["accent"],
        ).grid(row=0, column=0, padx=14, pady=(8, 2), sticky="w")

        ctk.CTkLabel(
            drop_zone,
            text="Updates CoO Tariff with Key(P+M) and exports <Delete Coo>_Done.xlsx with color-coded headers & borders.",
            font=ctk.CTkFont(size=11),
            text_color=PALETTE["text_secondary"],
        ).grid(row=1, column=0, padx=14, pady=(0, 8), sticky="w")

        self.t3_auto_btn = ctk.CTkButton(
            drop_zone,
            text="Auto-Load from Workspace",
            width=195,
            height=34,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["smart_btn"],
            hover_color=PALETTE["smart_hover"],
            command=self._auto_load_task3,
        )
        self.t3_auto_btn.grid(row=0, column=1, rowspan=2, padx=14, pady=8, sticky="e")
        self._all_action_buttons.append(self.t3_auto_btn)

        self._register_drop_target(drop_zone, self._handle_task3_drop)

        selectors = [
            (
                "1. Delete Coo Master Workbook (All Sheets)  →  Target for _Done.xlsx",
                self._t3_data_var,
                ROLE_TASK1_DELETE_COO,
                "Select or drop Delete Coo workbook...",
            ),
            (
                "2. CoO Tariff.xlsx (Partlocations)  →  Adds Key(P+M) & populates CoO-US / CoO-EU",
                self._t3_tariff_var,
                ROLE_COO_TARIFF,
                "Select or drop CoO Tariff.xlsx from Portals/Output...",
            ),
            (
                "3. Processed Portal Sources Output  →  Populates Portal Sources Status (Found / Not Found)",
                self._t3_sources_var,
                ROLE_PROCESSED_FILE2,
                "Select or drop processed Portal Sources file from Portals/Output...",
            ),
            (
                "4. Processed Parts Portal Output  →  Populates Parts Portal Status (Found / Not Found)",
                self._t3_parts_var,
                ROLE_PROCESSED_FILE3,
                "Select or drop processed Parts Portal file from Portals/Output...",
            ),
        ]

        for idx, (label_text, var, expected_role, placeholder) in enumerate(selectors):
            row_base = (idx * 2) + 1
            lbl_bar = ctk.CTkFrame(card, fg_color="transparent")
            lbl_bar.grid(row=row_base, column=0, padx=18, pady=(5, 2), sticky="ew")

            ctk.CTkLabel(
                lbl_bar,
                text=label_text,
                font=ctk.CTkFont(size=10, weight="bold"),
                text_color=PALETTE["text_muted"],
            ).pack(side="left")
            self._create_slot_badge(lbl_bar, var).pack(side="right")

            row_frame = ctk.CTkFrame(card, fg_color="transparent")
            row_frame.grid(row=row_base + 1, column=0, padx=18, pady=(0, 1), sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            entry = ctk.CTkEntry(
                row_frame,
                textvariable=var,
                placeholder_text=placeholder,
                height=29,
                corner_radius=7,
                fg_color=PALETTE["subcard_bg"],
                border_color=PALETTE["border"],
                text_color=PALETTE["text_primary"],
                state="readonly",
            )
            entry.grid(row=0, column=0, padx=(0, 8), sticky="ew")
            self._register_drop_target(entry, self._handle_task3_drop)

            btn = ctk.CTkButton(
                row_frame,
                text="Browse",
                width=95,
                height=29,
                corner_radius=7,
                font=ctk.CTkFont(size=11, weight="bold"),
                fg_color=PALETTE["secondary_btn"],
                hover_color=PALETTE["secondary_hover"],
                text_color=PALETTE["text_primary"],
                command=lambda r=expected_role, t=label_text: self._browse_task3_slot(r, t),
            )
            btn.grid(row=0, column=1)
            self._all_action_buttons.append(btn)

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.grid(row=9, column=0, padx=18, pady=(10, 12), sticky="ew")

        self.t3_run_btn = ctk.CTkButton(
            btn_row,
            text="Run Task 3  —  Generate Final _Done Workbook",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
            width=335,
            corner_radius=8,
            fg_color=PALETTE["accent"],
            hover_color=PALETTE["accent_hover"],
            command=self._start_task3,
        )
        self.t3_run_btn.grid(row=0, column=0, padx=(0, 10))
        self._all_action_buttons.append(self.t3_run_btn)

        self.t3_open_btn = ctk.CTkButton(
            btn_row,
            text="Open _Done File",
            height=38,
            width=155,
            corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=PALETTE["secondary_btn"],
            hover_color=PALETTE["secondary_hover"],
            text_color=PALETTE["text_primary"],
            state="disabled",
            command=self._open_done_file,
        )
        self.t3_open_btn.grid(row=0, column=1)

        return page

    def _refresh_nav_labels(self) -> None:
        labels = {
            "task1": "01   Portal Input Generation" + ("   ✓" if self._stage_done["task1"] else ""),
            "task2": "02   Outputs & CoO Tariff" + ("   ✓" if self._stage_done["task2"] else ""),
            "task3": "03   Final Reconciliation (_Done)" + ("   ✓" if self._stage_done["task3"] else ""),
        }
        self.nav_t1_btn.configure(text=labels["task1"])
        self.nav_t2_btn.configure(text=labels["task2"])
        self.nav_t3_btn.configure(text=labels["task3"])

    def _switch_page(self, page_key: str) -> None:
        self._active_page = page_key
        self.task1_page.grid_forget()
        self.task2_page.grid_forget()
        self.task3_page.grid_forget()

        nav_buttons = {
            "task1": self.nav_t1_btn,
            "task2": self.nav_t2_btn,
            "task3": self.nav_t3_btn,
        }
        for key, btn in nav_buttons.items():
            if key == page_key:
                btn.configure(
                    fg_color=PALETTE["nav_active_bg"],
                    text_color=PALETTE["nav_active_text"],
                    hover_color=PALETTE["nav_active_bg"],
                )
            else:
                btn.configure(
                    fg_color="transparent",
                    text_color=PALETTE["text_secondary"],
                    hover_color=PALETTE["nav_hover"],
                )

        if page_key == "task1":
            self.task1_page.grid(row=0, column=0, sticky="ew")
            self.page_title_lbl.configure(text="Task 1: Portal Input Generation")
            self.page_subtitle_lbl.configure(
                text="Consolidate multi-sheet Delete Coo data, deduplicate pairs, and export to Portals/Input"
            )
        elif page_key == "task2":
            self.task2_page.grid(row=0, column=0, sticky="ew")
            self.page_title_lbl.configure(text="Task 2: Portal Outputs & CoO Tariff")
            self.page_subtitle_lbl.configure(
                text="Generate CoO Tariff (Partlocations) from File 1 and filter/enrich Files 2 & 3 into Portals/Output"
            )
        else:
            self.task3_page.grid(row=0, column=0, sticky="ew")
            self.page_title_lbl.configure(text="Task 3: Final Reconciliation & _Done Export")
            self.page_subtitle_lbl.configure(
                text="Enrich all Delete Coo sheets with CoO-US/EU, Keep/Delete Flags, and Portal Statuses"
            )
            self._sync_task3_defaults_async()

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

    # --- Asynchronous Background Classification & Auto-Fetch Helpers ---

    def _run_background_classify(
        self,
        paths: List[str],
        callback_event: str,
        strict_role: Optional[str] = None,
    ) -> None:
        if self._is_running or not paths:
            return
        self._set_status_badge("CLASSIFYING...", "running")

        def worker() -> None:
            results: List[FileClassification] = []
            for p in paths:
                results.append(classify_excel_file(p))
            self._event_queue.put((callback_event, (results, strict_role)))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_task1_classification(self, info: FileClassification) -> None:
        self._set_status_badge("READY", "ready")
        if info.role != ROLE_TASK1_DELETE_COO:
            self._append_log(
                f"REJECTED for Task 1: {Path(info.path).name} -> {info.role_label} ({info.reason})"
            )
            messagebox.showerror(
                "Wrong File Schema for Task 1",
                f"The selected file does not match a 'Delete Coo' workbook.\n\n"
                f"Detected Type: {info.role_label}\n"
                f"Details: {info.reason}",
            )
            return

        self._delete_coo_var.set(info.path)
        if not self._t3_data_var.get().strip():
            self._t3_data_var.set(info.path)
        portals_preview = Path(info.path).parent / "Portals"
        self._workspace_path_var.set(str(portals_preview))
        self._append_log(f"Loaded Task 1 Source: {Path(info.path).name} ({info.reason})")

    def _browse_delete_coo(self) -> None:
        selected = filedialog.askopenfilename(
            title="Select Delete Coo Workbook",
            filetypes=EXCEL_FILETYPES,
        )
        if selected:
            self._run_background_classify([selected], "classified_t1")

    def _handle_task1_drop(self, paths: List[str]) -> None:
        if self._is_running or not paths:
            return
        self._run_background_classify([paths[0]], "classified_t1")

    def _auto_detect_task1(self) -> None:
        if self._is_running:
            return
        downloads = get_downloads_directory()
        self._append_log(f"Scanning Downloads for Delete Coo workbook: {downloads}")
        self._set_status_badge("SCANNING...", "running")

        def worker() -> None:
            found = scan_downloads_for_roles([ROLE_TASK1_DELETE_COO], downloads)
            self._event_queue.put(("autofetch_t1_done", (found, downloads)))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_task2_classifications(
        self,
        classifications: List[FileClassification],
        strict_expected_role: Optional[str],
    ) -> None:
        self._set_status_badge("READY", "ready")
        slot_vars = {
            ROLE_TASK2_FILE1: self._file1_var,
            ROLE_TASK2_FILE2: self._file2_var,
            ROLE_TASK2_FILE3: self._file3_var,
        }

        routed: List[str] = []
        rejected: List[str] = []

        for info in classifications:
            fname = Path(info.path).name
            if strict_expected_role and info.role != strict_expected_role:
                rejected.append(
                    f"• {fname}: Expected {ROLE_DISPLAY_NAMES[strict_expected_role]}, "
                    f"but detected {info.role_label}."
                )
                self._append_log(
                    f"SCHEMA MISMATCH: {fname} rejected for {ROLE_DISPLAY_NAMES[strict_expected_role]} "
                    f"(detected {info.role_label})."
                )
                continue

            if info.role in slot_vars:
                slot_vars[info.role].set(info.path)
                routed.append(f"• {ROLE_DISPLAY_NAMES[info.role]} <- {fname}")
                self._append_log(f"Routed {fname} -> {ROLE_DISPLAY_NAMES[info.role]}")
            else:
                rejected.append(f"• {fname}: {info.role_label} ({info.reason})")
                self._append_log(f"REJECTED {fname}: {info.reason}")

        if rejected:
            messagebox.showwarning(
                "Schema Validation Warning",
                "Some files were blocked to prevent wrong-file errors:\n\n"
                + "\n".join(rejected)
                + (
                    "\n\nSuccessfully routed:\n" + "\n".join(routed)
                    if routed
                    else ""
                ),
            )

    def _browse_task2_slot(self, expected_role: str, dialog_title: str) -> None:
        selected = filedialog.askopenfilename(
            title=dialog_title,
            filetypes=EXCEL_FILETYPES,
        )
        if selected:
            self._run_background_classify([selected], "classified_t2", strict_role=expected_role)

    def _handle_task2_drop(self, paths: List[str]) -> None:
        if self._is_running or not paths:
            return
        self._run_background_classify(paths, "classified_t2", strict_role=None)

    def _auto_detect_task2(self) -> None:
        if self._is_running:
            return
        downloads = get_downloads_directory()
        self._append_log(f"Scanning Downloads for Portal Output files: {downloads}")
        self._set_status_badge("SCANNING...", "running")
        target_roles = [ROLE_TASK2_FILE1, ROLE_TASK2_FILE2, ROLE_TASK2_FILE3]

        def worker() -> None:
            found = scan_downloads_for_roles(target_roles, downloads)
            self._event_queue.put(("autofetch_t2_done", (found, downloads, target_roles)))

        threading.Thread(target=worker, daemon=True).start()

    def _sync_task3_defaults_async(self) -> None:
        if self._is_running:
            return
        t1_src = self._delete_coo_var.get().strip()
        if t1_src and not self._t3_data_var.get().strip():
            self._t3_data_var.set(t1_src)

        out_dir = self._portals_output_dir
        if not out_dir and t1_src:
            candidate = Path(t1_src).resolve().parent / "Portals" / "Output"
            if candidate.is_dir():
                out_dir = str(candidate)

        if out_dir and os.path.isdir(out_dir):
            def worker() -> None:
                found = scan_folder_for_roles(
                    [ROLE_COO_TARIFF, ROLE_PROCESSED_FILE2, ROLE_PROCESSED_FILE3],
                    Path(out_dir),
                )
                self._event_queue.put(("sync_t3_done", found))

            threading.Thread(target=worker, daemon=True).start()

    def _apply_task3_classifications(
        self,
        classifications: List[FileClassification],
        strict_expected_role: Optional[str],
    ) -> None:
        self._set_status_badge("READY", "ready")
        slot_vars = {
            ROLE_TASK1_DELETE_COO: self._t3_data_var,
            ROLE_COO_TARIFF: self._t3_tariff_var,
            ROLE_PROCESSED_FILE2: self._t3_sources_var,
            ROLE_PROCESSED_FILE3: self._t3_parts_var,
        }

        routed: List[str] = []
        rejected: List[str] = []

        for info in classifications:
            fname = Path(info.path).name
            if strict_expected_role and info.role != strict_expected_role:
                rejected.append(
                    f"• {fname}: Expected {ROLE_DISPLAY_NAMES[strict_expected_role]}, "
                    f"but detected {info.role_label}."
                )
                self._append_log(
                    f"SCHEMA MISMATCH: {fname} rejected for {ROLE_DISPLAY_NAMES[strict_expected_role]} "
                    f"(detected {info.role_label})."
                )
                continue

            if info.role in slot_vars:
                slot_vars[info.role].set(info.path)
                routed.append(f"• {ROLE_DISPLAY_NAMES[info.role]} <- {fname}")
                self._append_log(f"Routed {fname} -> {ROLE_DISPLAY_NAMES[info.role]}")
            else:
                rejected.append(f"• {fname}: {info.role_label} ({info.reason})")
                self._append_log(f"REJECTED {fname}: {info.reason}")

        if rejected:
            messagebox.showwarning(
                "Schema Validation Warning",
                "Some files were blocked to prevent wrong-file errors:\n\n"
                + "\n".join(rejected)
                + (
                    "\n\nSuccessfully routed:\n" + "\n".join(routed)
                    if routed
                    else ""
                ),
            )

    def _browse_task3_slot(self, expected_role: str, dialog_title: str) -> None:
        initial_dir = None
        if expected_role != ROLE_TASK1_DELETE_COO and self._portals_output_dir:
            if os.path.isdir(self._portals_output_dir):
                initial_dir = self._portals_output_dir

        selected = filedialog.askopenfilename(
            title=dialog_title,
            initialdir=initial_dir,
            filetypes=EXCEL_FILETYPES,
        )
        if selected:
            self._run_background_classify([selected], "classified_t3", strict_role=expected_role)

    def _handle_task3_drop(self, paths: List[str]) -> None:
        if self._is_running or not paths:
            return
        self._run_background_classify(paths, "classified_t3", strict_role=None)

    def _auto_load_task3(self) -> None:
        if self._is_running:
            return
        self._set_status_badge("SCANNING...", "running")
        t1_src = self._delete_coo_var.get().strip() or self._t3_data_var.get().strip()
        portals_out = self._portals_output_dir

        def worker() -> None:
            resolved_data = ""
            if t1_src and Path(t1_src).is_file():
                resolved_data = str(Path(t1_src).resolve())
            else:
                found_dc = scan_downloads_for_roles([ROLE_TASK1_DELETE_COO])
                if ROLE_TASK1_DELETE_COO in found_dc:
                    resolved_data = found_dc[ROLE_TASK1_DELETE_COO].path

            search_folders: List[Path] = []
            if portals_out and os.path.isdir(portals_out):
                search_folders.append(Path(portals_out))
            if resolved_data and Path(resolved_data).is_file():
                candidate_out = Path(resolved_data).resolve().parent / "Portals" / "Output"
                if candidate_out.is_dir() and candidate_out not in search_folders:
                    search_folders.append(candidate_out)
            downloads = get_downloads_directory()
            if downloads.is_dir() and downloads not in search_folders:
                search_folders.append(downloads)

            needed_roles = [ROLE_COO_TARIFF, ROLE_PROCESSED_FILE2, ROLE_PROCESSED_FILE3]
            resolved: Dict[str, str] = {}

            for folder in search_folders:
                remaining = [r for r in needed_roles if r not in resolved]
                if not remaining:
                    break
                found = scan_folder_for_roles(remaining, folder)
                for role, item in found.items():
                    resolved[role] = item.path

            self._event_queue.put(("autoload_t3_done", (resolved_data, resolved)))

        threading.Thread(target=worker, daemon=True).start()

    def _open_done_file(self) -> None:
        if not self._done_file_path or not os.path.isfile(self._done_file_path):
            messagebox.showwarning("File Not Found", "_Done workbook has not been generated yet.")
            return
        if sys.platform == "win32":
            os.startfile(self._done_file_path)
        elif sys.platform == "darwin":
            subprocess.run(["open", self._done_file_path], check=False)
        else:
            subprocess.run(["xdg-open", self._done_file_path], check=False)

    def _reset_workspace(self) -> None:
        if self._is_running:
            return
        self._delete_coo_var.set("")
        self._file1_var.set("")
        self._file2_var.set("")
        self._file3_var.set("")
        self._t3_data_var.set("")
        self._t3_tariff_var.set("")
        self._t3_sources_var.set("")
        self._t3_parts_var.set("")
        self._portals_root_dir = None
        self._portals_input_dir = None
        self._portals_output_dir = None
        self._done_file_path = None
        self._stage_done = {"task1": False, "task2": False, "task3": False}
        self._refresh_nav_labels()
        self._workspace_path_var.set("Select Delete Coo workbook to initialize")
        self.open_root_btn.configure(state="disabled")
        self.t1_open_btn.configure(state="disabled")
        self.t2_open_btn.configure(state="disabled")
        self.t3_open_btn.configure(state="disabled")
        for var in (
            list(self._t1_kpi_vars.values())
            + list(self._t2_kpi_vars.values())
            + list(self._t3_kpi_vars.values())
        ):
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
                "Please select, drop, or auto-detect the 'Delete Coo' Excel workbook first.",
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

        selected_count = sum(bool(x) for x in (f1, f2, f3))
        if selected_count == 0:
            messagebox.showwarning(
                "Missing Input Files",
                "Please select, drop, or auto-fetch at least one Portal Output file.",
            )
            return

        if selected_count < 3:
            missing_names = []
            if not f1:
                missing_names.append("• File 1 (CoO Tariff)")
            if not f2:
                missing_names.append("• File 2 (Portal Sources)")
            if not f3:
                missing_names.append("• File 3 (Parts Portal)")
            proceed = messagebox.askyesno(
                "Partial File Selection",
                "The following files are not selected:\n"
                + "\n".join(missing_names)
                + "\n\nDo you want to proceed with only the selected file(s)?",
            )
            if not proceed:
                return

        self._append_log("=" * 72)
        self._append_log("Starting Task 2: Portal Outputs & CoO Tariff Processing...")

        def worker() -> None:
            try:
                result = run_task2_pipeline(
                    file1_path=f1 or None,
                    file2_path=f2 or None,
                    file3_path=f3 or None,
                    log_fn=lambda msg: self._event_queue.put(("log", msg)),
                    progress_fn=lambda val: self._event_queue.put(("progress", val)),
                    base_source_path=base_source,
                )
                self._event_queue.put(("task2_done", result))
            except Exception as exc:
                self._event_queue.put(("error", exc))

        self._start_worker(worker, "RUNNING TASK 2")

    def _start_task3(self) -> None:
        d_path = self._t3_data_var.get().strip()
        t_path = self._t3_tariff_var.get().strip()
        s_path = self._t3_sources_var.get().strip()
        p_path = self._t3_parts_var.get().strip()

        if not all([d_path, t_path, s_path, p_path]):
            messagebox.showwarning(
                "Missing Required Files",
                "Task 3 requires all 4 files:\n"
                "1. Delete Coo Master Workbook\n"
                "2. CoO Tariff.xlsx\n"
                "3. Processed Portal Sources Output\n"
                "4. Processed Parts Portal Output\n\n"
                "Click 'Auto-Load from Workspace' or select/drop each file.",
            )
            return

        self._append_log("=" * 72)
        self._append_log("Starting Task 3: Final Reconciliation & _Done Workbook Generation...")

        def worker() -> None:
            try:
                result = run_task3_pipeline(
                    delete_coo_path=d_path,
                    coo_tariff_path=t_path,
                    portal_sources_path=s_path,
                    parts_portal_path=p_path,
                    log_fn=lambda msg: self._event_queue.put(("log", msg)),
                    progress_fn=lambda val: self._event_queue.put(("progress", val)),
                )
                self._event_queue.put(("task3_done", result))
            except Exception as exc:
                self._event_queue.put(("error", exc))

        self._start_worker(worker, "RUNNING TASK 3")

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

                elif event_type == "classified_t1":
                    results, _ = payload
                    if results:
                        self._apply_task1_classification(results[0])

                elif event_type == "autofetch_t1_done":
                    found, downloads = payload
                    self._set_status_badge("READY", "ready")
                    match = found.get(ROLE_TASK1_DELETE_COO)
                    if not match:
                        self._append_log("No matching 'Delete Coo' workbook found in Downloads.")
                        messagebox.showinfo(
                            "Not Found in Downloads",
                            f"No valid 'Delete Coo' Excel workbook was found in:\n{downloads}",
                        )
                    else:
                        self._apply_task1_classification(match)

                elif event_type == "classified_t2":
                    results, strict_role = payload
                    self._apply_task2_classifications(results, strict_role)

                elif event_type == "autofetch_t2_done":
                    found, downloads, target_roles = payload
                    self._set_status_badge("READY", "ready")
                    slot_vars = {
                        ROLE_TASK2_FILE1: self._file1_var,
                        ROLE_TASK2_FILE2: self._file2_var,
                        ROLE_TASK2_FILE3: self._file3_var,
                    }
                    matched_lines: List[str] = []
                    missing_lines: List[str] = []
                    for role in target_roles:
                        if role in found:
                            item = found[role]
                            slot_vars[role].set(item.path)
                            fname = Path(item.path).name
                            matched_lines.append(f"✓ {ROLE_DISPLAY_NAMES[role]}:\n    {fname}")
                            self._append_log(f"Auto-matched {ROLE_DISPLAY_NAMES[role]} -> {fname}")
                        else:
                            missing_lines.append(f"✗ {ROLE_DISPLAY_NAMES[role]} (not found in Downloads)")
                            self._append_log(f"Missing in Downloads: {ROLE_DISPLAY_NAMES[role]}")

                    if not matched_lines:
                        messagebox.showinfo(
                            "No Portal Outputs Found",
                            f"No matching Portal Output Excel files were found in:\n{downloads}",
                        )
                    else:
                        summary_msg = "Auto-matched newest files from Downloads:\n\n" + "\n".join(matched_lines)
                        if missing_lines:
                            summary_msg += "\n\nNot found:\n" + "\n".join(missing_lines)
                        messagebox.showinfo("Downloads Auto-Fetch Complete", summary_msg)

                elif event_type == "classified_t3":
                    results, strict_role = payload
                    self._apply_task3_classifications(results, strict_role)

                elif event_type == "sync_t3_done":
                    found = payload
                    if ROLE_COO_TARIFF in found and not self._t3_tariff_var.get().strip():
                        self._t3_tariff_var.set(found[ROLE_COO_TARIFF].path)
                    if ROLE_PROCESSED_FILE2 in found and not self._t3_sources_var.get().strip():
                        self._t3_sources_var.set(found[ROLE_PROCESSED_FILE2].path)
                    if ROLE_PROCESSED_FILE3 in found and not self._t3_parts_var.get().strip():
                        self._t3_parts_var.set(found[ROLE_PROCESSED_FILE3].path)

                elif event_type == "autoload_t3_done":
                    resolved_data, resolved = payload
                    self._set_status_badge("READY", "ready")
                    if resolved_data:
                        self._t3_data_var.set(resolved_data)
                    if ROLE_COO_TARIFF in resolved:
                        self._t3_tariff_var.set(resolved[ROLE_COO_TARIFF])
                    if ROLE_PROCESSED_FILE2 in resolved:
                        self._t3_sources_var.set(resolved[ROLE_PROCESSED_FILE2])
                    if ROLE_PROCESSED_FILE3 in resolved:
                        self._t3_parts_var.set(resolved[ROLE_PROCESSED_FILE3])

                    summary = []
                    for label, var in [
                        ("Delete Coo Master", self._t3_data_var),
                        ("CoO Tariff", self._t3_tariff_var),
                        ("Portal Sources (Processed)", self._t3_sources_var),
                        ("Parts Portal (Processed)", self._t3_parts_var),
                    ]:
                        val = var.get().strip()
                        if val:
                            summary.append(f"✓ {label}: {Path(val).name}")
                            self._append_log(f"Task 3 Auto-Loaded {label} -> {Path(val).name}")
                        else:
                            summary.append(f"✗ {label}: Not found")

                    messagebox.showinfo("Workspace Auto-Load Summary", "\n".join(summary))

                elif event_type == "task1_done":
                    result: Task1Result = payload
                    elapsed = self._finalize_run("COMPLETED", "ok")
                    self._stage_done["task1"] = True
                    self._refresh_nav_labels()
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
                    self._stage_done["task2"] = True
                    self._refresh_nav_labels()
                    self._portals_root_dir = result2.portals_root_dir
                    self._portals_output_dir = result2.output_dir
                    self._workspace_path_var.set(result2.portals_root_dir)
                    self.open_root_btn.configure(state="normal")
                    self.t2_open_btn.configure(state="normal")

                    if result2.coo_tariff_stats is not None:
                        self._t3_tariff_var.set(result2.coo_tariff_stats.output_path)
                    if result2.file2_stats is not None:
                        self._t3_sources_var.set(result2.file2_stats.output_path)
                    if result2.file3_stats is not None:
                        self._t3_parts_var.set(result2.file3_stats.output_path)

                    total_filtered = 0
                    summary_lines: List[str] = []

                    if result2.coo_tariff_stats is not None:
                        ts = result2.coo_tariff_stats
                        self._t2_kpi_vars["tariff"].set(f"{ts.final_unique_parts:,}")
                        total_filtered += ts.initial_rows - ts.final_unique_parts
                        summary_lines.append(
                            f"• CoO Tariff.xlsx (Partlocations): {ts.final_unique_parts:,} unique Part/Company rows "
                            f"(from {ts.initial_rows:,})"
                        )
                    else:
                        self._t2_kpi_vars["tariff"].set("Skipped")

                    if result2.file2_stats is not None:
                        s2 = result2.file2_stats
                        self._t2_kpi_vars["file2"].set(f"{s2.final_rows:,}")
                        total_filtered += s2.initial_rows - s2.final_rows
                        summary_lines.append(
                            f"• File 2 Final Rows: {s2.final_rows:,} (from {s2.initial_rows:,})"
                        )
                    else:
                        self._t2_kpi_vars["file2"].set("Skipped")

                    if result2.file3_stats is not None:
                        s3 = result2.file3_stats
                        self._t2_kpi_vars["file3"].set(f"{s3.final_rows:,}")
                        total_filtered += s3.initial_rows - s3.final_rows
                        summary_lines.append(
                            f"• File 3 Final Rows: {s3.final_rows:,} (from {s3.initial_rows:,})"
                        )
                    else:
                        self._t2_kpi_vars["file3"].set("Skipped")

                    self._t2_kpi_vars["filtered"].set(f"{total_filtered:,}")

                    self._append_log(f"Task 2 finished in {elapsed:.2f}s.")
                    messagebox.showinfo(
                        "Task 2 Complete",
                        f"Completed in {elapsed:.2f}s:\n\n"
                        + "\n".join(summary_lines)
                        + f"\n\nSaved inside Portals/Output:\n{result2.output_dir}",
                    )

                elif event_type == "task3_done":
                    result3: Task3Result = payload
                    elapsed = self._finalize_run("COMPLETED", "ok")
                    self._stage_done["task3"] = True
                    self._refresh_nav_labels()
                    self._done_file_path = result3.done_output_path
                    self.t3_open_btn.configure(state="normal")

                    self._t3_kpi_vars["total"].set(f"{result3.total_rows:,}")
                    self._t3_kpi_vars["keep"].set(f"{result3.total_keep:,}")
                    self._t3_kpi_vars["delete"].set(f"{result3.total_delete:,}")
                    self._t3_kpi_vars["found"].set(
                        f"{result3.total_portal_sources_found:,} / {result3.total_parts_portal_found:,}"
                    )

                    sheet_lines = [
                        f"• {s.sheet_name}: {s.total_rows:,} rows "
                        f"(Keep: {s.keep_count:,} | Delete: {s.delete_count:,})"
                        for s in result3.sheets_stats
                    ]

                    self._append_log(
                        f"Task 3 finished in {elapsed:.2f}s — Exported: {result3.done_output_path}"
                    )
                    messagebox.showinfo(
                        "Task 3 Complete — _Done Workbook Ready",
                        f"Final reconciliation completed in {elapsed:.2f}s.\n\n"
                        + "\n".join(sheet_lines)
                        + f"\n\nPortal Sources Found: {result3.total_portal_sources_found:,}"
                        + f"\nParts Portal Found: {result3.total_parts_portal_found:,}"
                        + f"\n\nFinal File Saved To:\n{result3.done_output_path}",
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
