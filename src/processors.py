from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable, List, Optional, Tuple

import pandas as pd

from excel_io import (
    ExcelProcessingError,
    MissingColumnsError,
    read_all_sheets_as_strings,
    read_first_sheet_as_strings,
    write_formatted_excel,
    write_portal_input_excel,
)

TASK1_REQUIRED_COLUMNS: List[str] = ["PartNumber", "CompanyName"]

TASK1_OUTPUT_SPECS: List[Tuple[str, bool]] = [
    ("Location Controller Parts Export By Part Man(Input).xlsx", True),
    ("Location Controller Portal Sources Export By Part Man (Input).xlsx", False),
    ("Location Controller Parts Portal Export By Part And Man (Input).xlsx", False),
]

TASK1_OUTPUT_FILENAMES: List[str] = [name for name, _ in TASK1_OUTPUT_SPECS]

ALLOWED_FACILITY_TYPES = {"Assembly", "Fabrication", "Factory", "IC Assembly"}

FILE2_REQUIRED_COLUMNS: List[str] = [
    "CountryName",
    "Facility Type",
    "HistoryFlag",
    "IsDeleted",
    "ZPart",
    "ZCompany",
]

FILE3_REQUIRED_COLUMNS: List[str] = [
    "countryname",
    "FacilityType",
    "HistoryFlag",
    "IsDeleted",
    "partnumber",
    "companyname",
]


@dataclass
class Task1Result:
    sheets_processed: int
    total_extracted_rows: int
    blank_rows_removed: int
    duplicate_rows_removed: int
    final_unique_rows: int
    portals_root_dir: str
    input_dir: str
    output_dir: str
    output_files: List[str]


@dataclass
class FilterStats:
    file_label: str
    source_name: str
    initial_rows: int
    removed_empty_country: int
    removed_facility_type: int
    removed_history_remove: int
    removed_is_deleted_yes: int
    final_rows: int
    output_path: str


@dataclass
class Task2Result:
    file1_name: str
    file1_rows: int
    file2_stats: FilterStats
    file3_stats: FilterStats
    portals_root_dir: str
    output_dir: str


def ensure_portals_structure(base_dir: Path) -> Tuple[Path, Path, Path]:
    if base_dir.name.lower() in {"input", "output"} and base_dir.parent.name.lower() == "portals":
        portals_root = base_dir.parent
    elif base_dir.name.lower() == "portals":
        portals_root = base_dir
    else:
        portals_root = base_dir / "Portals"

    input_dir = portals_root / "Input"
    output_dir = portals_root / "Output"
    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    return portals_root, input_dir, output_dir


def _resolve_safe_output_path(output_dir: Path, source_file: Path) -> Path:
    candidate = output_dir / f"{source_file.stem}.xlsx"
    if candidate.resolve() == source_file.resolve():
        candidate = output_dir / f"{source_file.stem}_Processed.xlsx"
    return candidate


def _validate_columns(df: pd.DataFrame, required_columns: List[str], context_label: str) -> None:
    missing = [col for col in required_columns if col not in df.columns]
    if missing:
        available = ", ".join(df.columns) if len(df.columns) > 0 else "(none)"
        raise MissingColumnsError(
            f"Missing required column(s) in {context_label}: {', '.join(missing)}.\n"
            f"Available columns: {available}"
        )


def run_task1_pipeline(
    source_path: str,
    log_fn: Callable[[str], None],
    progress_fn: Callable[[float], None],
) -> Task1Result:
    source = Path(source_path).resolve()
    log_fn(f"Reading workbook (read-only): {source.name}")
    progress_fn(0.08)

    sheets = read_all_sheets_as_strings(str(source))
    total_sheets = len(sheets)
    log_fn(f"Detected {total_sheets} worksheet(s).")

    extracted_frames: List[pd.DataFrame] = []
    sheets_processed = 0

    for idx, (sheet_name, df) in enumerate(sheets.items(), start=1):
        if df.empty and len(df.columns) == 0:
            log_fn(f"  - Worksheet '{sheet_name}': empty sheet skipped.")
            continue

        _validate_columns(df, TASK1_REQUIRED_COLUMNS, f"worksheet '{sheet_name}'")
        subset = df[TASK1_REQUIRED_COLUMNS].copy()
        extracted_frames.append(subset)
        sheets_processed += 1
        log_fn(f"  - Worksheet '{sheet_name}': extracted {len(subset):,} row(s).")
        progress_fn(0.10 + (0.45 * (idx / max(total_sheets, 1))))

    if not extracted_frames:
        raise ExcelProcessingError(
            "No valid data rows or headers found across any worksheet in the selected workbook."
        )

    consolidated = pd.concat(extracted_frames, ignore_index=True)
    total_extracted = len(consolidated)
    log_fn(f"Consolidated total rows across {sheets_processed} sheet(s): {total_extracted:,}")

    non_blank_mask = (
        (consolidated["PartNumber"].str.strip() != "")
        | (consolidated["CompanyName"].str.strip() != "")
    )
    non_blank_df = consolidated[non_blank_mask].copy()
    blank_removed = total_extracted - len(non_blank_df)
    log_fn(f"Removed completely blank rows: {blank_removed:,}")

    deduped_df = non_blank_df.drop_duplicates(
        subset=TASK1_REQUIRED_COLUMNS, keep="first"
    ).reset_index(drop=True)
    duplicates_removed = len(non_blank_df) - len(deduped_df)
    final_rows = len(deduped_df)
    log_fn(f"Removed duplicate (PartNumber, CompanyName) rows: {duplicates_removed:,}")
    log_fn(f"Final unique rows to export: {final_rows:,}")
    progress_fn(0.65)

    portals_root, input_dir, output_dir = ensure_portals_structure(source.parent)
    log_fn(f"Workspace folders ready: {portals_root}")
    log_fn(f"  - Input folder:  {input_dir}")
    log_fn(f"  - Output folder: {output_dir}")

    output_paths: List[str] = []
    for idx, (filename, styled_header) in enumerate(TASK1_OUTPUT_SPECS, start=1):
        target_file = input_dir / filename
        write_portal_input_excel(
            deduped_df,
            str(target_file),
            styled_header=styled_header,
        )
        output_paths.append(str(target_file))
        log_fn(f"  [{idx}/3] Exported (Sheet1 schema): {target_file}")
        progress_fn(0.65 + (0.35 * (idx / len(TASK1_OUTPUT_SPECS))))

    return Task1Result(
        sheets_processed=sheets_processed,
        total_extracted_rows=total_extracted,
        blank_rows_removed=blank_removed,
        duplicate_rows_removed=duplicates_removed,
        final_unique_rows=final_rows,
        portals_root_dir=str(portals_root),
        input_dir=str(input_dir),
        output_dir=str(output_dir),
        output_files=output_paths,
    )


def _filter_and_enrich_portal_df(
    df: pd.DataFrame,
    country_col: str,
    facility_col: str,
    part_col: str,
    company_col: str,
    file_label: str,
    source_name: str,
    output_path: str,
) -> Tuple[pd.DataFrame, FilterStats]:
    initial_rows = len(df)

    df_step1 = df[df[country_col].str.strip() != ""].copy()
    removed_country = initial_rows - len(df_step1)

    df_step2 = df_step1[df_step1[facility_col].str.strip().isin(ALLOWED_FACILITY_TYPES)].copy()
    removed_facility = len(df_step1) - len(df_step2)

    df_step3 = df_step2[df_step2["HistoryFlag"].str.strip() != "Remove"].copy()
    removed_history = len(df_step2) - len(df_step3)

    df_step4 = df_step3[df_step3["IsDeleted"].str.strip() != "Yes"].copy()
    removed_deleted = len(df_step3) - len(df_step4)

    result_df = df_step4.reset_index(drop=True)

    for derived_col in ("New Facility", "Key[P+M+C+New Facility]"):
        if derived_col in result_df.columns:
            result_df = result_df.drop(columns=[derived_col])

    result_df["New Facility"] = result_df[facility_col].str.strip().map(
        lambda val: "Fabrication" if val == "Fabrication" else "COO"
    )

    result_df["Key[P+M+C+New Facility]"] = (
        result_df[part_col]
        + result_df[company_col]
        + result_df[country_col]
        + result_df["New Facility"]
    )

    stats = FilterStats(
        file_label=file_label,
        source_name=source_name,
        initial_rows=initial_rows,
        removed_empty_country=removed_country,
        removed_facility_type=removed_facility,
        removed_history_remove=removed_history,
        removed_is_deleted_yes=removed_deleted,
        final_rows=len(result_df),
        output_path=output_path,
    )
    return result_df, stats


def run_task2_pipeline(
    file1_path: str,
    file2_path: str,
    file3_path: str,
    log_fn: Callable[[str], None],
    progress_fn: Callable[[float], None],
    base_source_path: Optional[str] = None,
) -> Task2Result:
    p1 = Path(file1_path).resolve()
    p2 = Path(file2_path).resolve()
    p3 = Path(file3_path).resolve()

    if len({p1, p2, p3}) < 3:
        raise ExcelProcessingError(
            "Please select three distinct Excel files for File 1, File 2, and File 3."
        )

    if base_source_path and Path(base_source_path).is_file():
        anchor_dir = Path(base_source_path).resolve().parent
    else:
        anchor_dir = p2.parent

    portals_root, _, output_dir = ensure_portals_structure(anchor_dir)
    log_fn(f"Target Portal Output folder: {output_dir}")

    log_fn(f"Validating File 1 (read-only): {p1.name}")
    progress_fn(0.10)
    sheet1_name, df1 = read_first_sheet_as_strings(str(p1))
    log_fn(
        f"  - File 1 verified ('{sheet1_name}', {len(df1):,} rows). Original file untouched."
    )
    progress_fn(0.25)

    log_fn(f"Processing File 2: {p2.name}")
    sheet2_name, df2 = read_first_sheet_as_strings(str(p2))
    _validate_columns(df2, FILE2_REQUIRED_COLUMNS, f"File 2 ('{p2.name}')")
    out2_path = _resolve_safe_output_path(output_dir, p2)

    processed_df2, stats2 = _filter_and_enrich_portal_df(
        df=df2,
        country_col="CountryName",
        facility_col="Facility Type",
        part_col="ZPart",
        company_col="ZCompany",
        file_label="File 2 — Portal Sources Export By Part Man",
        source_name=p2.name,
        output_path=str(out2_path),
    )
    progress_fn(0.50)
    write_formatted_excel(processed_df2, str(out2_path), sheet_name=sheet2_name)
    _log_filter_summary(stats2, "CountryName", "Facility Type", log_fn)
    progress_fn(0.65)

    log_fn(f"Processing File 3: {p3.name}")
    sheet3_name, df3 = read_first_sheet_as_strings(str(p3))
    _validate_columns(df3, FILE3_REQUIRED_COLUMNS, f"File 3 ('{p3.name}')")
    out3_path = _resolve_safe_output_path(output_dir, p3)

    processed_df3, stats3 = _filter_and_enrich_portal_df(
        df=df3,
        country_col="countryname",
        facility_col="FacilityType",
        part_col="partnumber",
        company_col="companyname",
        file_label="File 3 — Parts Portal Export By Part And Man",
        source_name=p3.name,
        output_path=str(out3_path),
    )
    progress_fn(0.85)
    write_formatted_excel(processed_df3, str(out3_path), sheet_name=sheet3_name)
    _log_filter_summary(stats3, "countryname", "FacilityType", log_fn)
    progress_fn(1.0)

    return Task2Result(
        file1_name=p1.name,
        file1_rows=len(df1),
        file2_stats=stats2,
        file3_stats=stats3,
        portals_root_dir=str(portals_root),
        output_dir=str(output_dir),
    )


def _log_filter_summary(
    stats: FilterStats,
    country_col: str,
    facility_col: str,
    log_fn: Callable[[str], None],
) -> None:
    log_fn(f"  Summary for {stats.file_label} ({stats.source_name}):")
    log_fn(f"    • Initial rows:                         {stats.initial_rows:,}")
    log_fn(f"    • Removed (empty/blank {country_col}):   -{stats.removed_empty_country:,}")
    log_fn(f"    • Removed (excluded {facility_col}):    -{stats.removed_facility_type:,}")
    log_fn(f"    • Removed (HistoryFlag == 'Remove'):    -{stats.removed_history_remove:,}")
    log_fn(f"    • Removed (IsDeleted == 'Yes'):         -{stats.removed_is_deleted_yes:,}")
    log_fn(f"    • Final rows exported:                  {stats.final_rows:,}")
    log_fn(f"    • Saved to: {stats.output_path}")
