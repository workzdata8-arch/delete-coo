from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

from excel_io import (
    ExcelProcessingError,
    MissingColumnsError,
    read_all_sheets_as_strings,
    read_first_sheet_as_strings,
    write_done_multisheet_excel,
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

FILE1_REQUIRED_COLUMNS: List[str] = [
    "PartNumber",
    "CompanyName",
    "Country",
    "FacilityType",
    "SiteLevel",
    "IsLatest",
    "IsDeleted",
    "TrustLevel",
]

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

TASK3_REQUIRED_COLUMNS: List[str] = [
    "PartNumber",
    "CompanyName",
    "CountryName",
    "Main",
]

COO_TARIFF_REQUIRED_COLUMNS: List[str] = [
    "PartNumber",
    "CompanyName",
    "CoO-US",
    "CoO-EU",
]

DONE_CUSTOM_HEADER_STYLES: Dict[str, Tuple[str, str]] = {
    "Key(P+M)": ("#C6E0B4", "#000000"),
    "CoO-US": ("#C6E0B4", "#000000"),
    "CoO-EU": ("#C6E0B4", "#000000"),
    "Flag": ("#C6E0B4", "#000000"),
    "New_Facility": ("#F4B084", "#000000"),
    "Key[P+M+C+New Facility]": ("#BDD7EE", "#000000"),
    "Portal Sources Status": ("#BDD7EE", "#000000"),
    "Parts Portal Status": ("#BDD7EE", "#000000"),
}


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
class CooTariffStats:
    source_name: str
    initial_rows: int
    after_filter_rows: int
    after_trust_rank_rows: int
    final_unique_parts: int
    coo_us_populated: int
    coo_eu_populated: int
    output_path: str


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
    coo_tariff_stats: Optional[CooTariffStats]
    file2_stats: Optional[FilterStats]
    file3_stats: Optional[FilterStats]
    portals_root_dir: str
    output_dir: str


@dataclass
class SheetDoneStats:
    sheet_name: str
    total_rows: int
    keep_count: int
    delete_count: int
    portal_sources_found: int
    parts_portal_found: int


@dataclass
class Task3Result:
    sheets_stats: List[SheetDoneStats]
    total_rows: int
    total_keep: int
    total_delete: int
    total_portal_sources_found: int
    total_parts_portal_found: int
    updated_tariff_path: str
    done_output_path: str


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


def generate_coo_tariff_df(
    df: pd.DataFrame,
    source_name: str,
    output_path: str,
) -> Tuple[pd.DataFrame, CooTariffStats]:
    initial_rows = len(df)

    mask = (
        (df["IsDeleted"].str.strip() == "No")
        & (df["IsLatest"].str.strip() == "Latest")
        & (df["FacilityType"].str.strip().isin(ALLOWED_FACILITY_TYPES))
        & (df["SiteLevel"].str.strip() != "Manufacturer Level")
        & (df["Country"].str.strip() != "")
    )

    filtered = df.loc[
        mask, ["PartNumber", "CompanyName", "Country", "FacilityType", "TrustLevel"]
    ].copy()
    filtered["FacilityType"] = filtered["FacilityType"].str.strip()
    filtered["TrustLevel"] = filtered["TrustLevel"].str.strip()
    filtered = filtered.drop_duplicates()
    after_filter_rows = len(filtered)

    if filtered.empty:
        empty_result = pd.DataFrame(columns=["PartNumber", "CompanyName", "CoO-US", "CoO-EU"])
        stats = CooTariffStats(
            source_name=source_name,
            initial_rows=initial_rows,
            after_filter_rows=0,
            after_trust_rank_rows=0,
            final_unique_parts=0,
            coo_us_populated=0,
            coo_eu_populated=0,
            output_path=output_path,
        )
        return empty_result, stats

    rank_map = {
        "Data on Part Level": 1,
        "One of Multiple Sites": 2,
    }
    filtered["_rank"] = filtered["TrustLevel"].map(rank_map).fillna(3).astype(int)
    min_rank = filtered.groupby(["PartNumber", "CompanyName", "FacilityType"])["_rank"].transform("min")
    ranked = filtered[filtered["_rank"] == min_rank][
        ["PartNumber", "CompanyName", "FacilityType", "Country"]
    ].drop_duplicates()
    after_trust_rank_rows = len(ranked)

    coo_us_src = ranked[ranked["FacilityType"] != "IC Assembly"][
        ["PartNumber", "CompanyName", "Country"]
    ].drop_duplicates()
    coo_eu_src = ranked[ranked["FacilityType"] != "Fabrication"][
        ["PartNumber", "CompanyName", "Country"]
    ].drop_duplicates()

    coo_us_grp = (
        coo_us_src.sort_values("Country")
        .groupby(["PartNumber", "CompanyName"], sort=False)["Country"]
        .agg(",".join)
        .rename("CoO-US")
    )

    coo_eu_grp = (
        coo_eu_src.sort_values("Country")
        .groupby(["PartNumber", "CompanyName"], sort=False)["Country"]
        .agg(",".join)
        .rename("CoO-EU")
    )

    base_pairs = ranked[["PartNumber", "CompanyName"]].drop_duplicates()
    merged = (
        base_pairs.merge(coo_us_grp, on=["PartNumber", "CompanyName"], how="left")
        .merge(coo_eu_grp, on=["PartNumber", "CompanyName"], how="left")
        .fillna("")
    )
    merged = merged[["PartNumber", "CompanyName", "CoO-US", "CoO-EU"]].reset_index(drop=True)

    stats = CooTariffStats(
        source_name=source_name,
        initial_rows=initial_rows,
        after_filter_rows=after_filter_rows,
        after_trust_rank_rows=after_trust_rank_rows,
        final_unique_parts=len(merged),
        coo_us_populated=int((merged["CoO-US"] != "").sum()),
        coo_eu_populated=int((merged["CoO-EU"] != "").sum()),
        output_path=output_path,
    )
    return merged, stats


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
    file1_path: Optional[str],
    file2_path: Optional[str],
    file3_path: Optional[str],
    log_fn: Callable[[str], None],
    progress_fn: Callable[[float], None],
    base_source_path: Optional[str] = None,
) -> Task2Result:
    selected_paths = [
        Path(p).resolve()
        for p in (file1_path, file2_path, file3_path)
        if p and p.strip()
    ]
    if not selected_paths:
        raise ExcelProcessingError("Please select at least one Portal Output file to process.")

    if len(set(selected_paths)) < len(selected_paths):
        raise ExcelProcessingError(
            "Duplicate file paths detected. Each slot must reference a distinct Excel file."
        )

    if base_source_path and Path(base_source_path).is_file():
        anchor_dir = Path(base_source_path).resolve().parent
    else:
        anchor_dir = selected_paths[0].parent

    portals_root, _, output_dir = ensure_portals_structure(anchor_dir)
    log_fn(f"Target Portal Output folder: {output_dir}")

    total_steps = len(selected_paths)
    completed_steps = 0

    coo_stats: Optional[CooTariffStats] = None
    stats2: Optional[FilterStats] = None
    stats3: Optional[FilterStats] = None

    if file1_path and file1_path.strip():
        p1 = Path(file1_path).resolve()
        log_fn(f"Processing File 1 -> CoO Tariff (Partlocations): {p1.name}")
        sheet1_name, df1 = read_first_sheet_as_strings(str(p1))
        _validate_columns(df1, FILE1_REQUIRED_COLUMNS, f"File 1 ('{p1.name}')")
        tariff_out_path = output_dir / "CoO Tariff.xlsx"
        if tariff_out_path.resolve() == p1.resolve():
            tariff_out_path = output_dir / "CoO Tariff_Processed.xlsx"

        tariff_df, coo_stats = generate_coo_tariff_df(
            df=df1,
            source_name=p1.name,
            output_path=str(tariff_out_path),
        )
        write_formatted_excel(tariff_df, str(tariff_out_path), sheet_name="Partlocations")
        log_fn(f"  Summary for CoO Tariff ({p1.name}):")
        log_fn(f"    • Initial rows ({sheet1_name}):        {coo_stats.initial_rows:,}")
        log_fn(f"    • After status/facility filter:         {coo_stats.after_filter_rows:,}")
        log_fn(f"    • After TrustLevel priority ranking:    {coo_stats.after_trust_rank_rows:,}")
        log_fn(f"    • Final unique Part/Company rows:       {coo_stats.final_unique_parts:,}")
        log_fn(f"    • CoO-US populated / CoO-EU populated:  {coo_stats.coo_us_populated:,} / {coo_stats.coo_eu_populated:,}")
        log_fn(f"    • Saved to: {coo_stats.output_path}")
        completed_steps += 1
        progress_fn(completed_steps / total_steps)

    if file2_path and file2_path.strip():
        p2 = Path(file2_path).resolve()
        log_fn(f"Processing File 2 -> Portal Sources Filter: {p2.name}")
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
        write_formatted_excel(processed_df2, str(out2_path), sheet_name=sheet2_name)
        _log_filter_summary(stats2, "CountryName", "Facility Type", log_fn)
        completed_steps += 1
        progress_fn(completed_steps / total_steps)

    if file3_path and file3_path.strip():
        p3 = Path(file3_path).resolve()
        log_fn(f"Processing File 3 -> Parts Portal Filter: {p3.name}")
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
        write_formatted_excel(processed_df3, str(out3_path), sheet_name=sheet3_name)
        _log_filter_summary(stats3, "countryname", "FacilityType", log_fn)
        completed_steps += 1
        progress_fn(completed_steps / total_steps)

    return Task2Result(
        coo_tariff_stats=coo_stats,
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


def _strip_trailing_blank_columns(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()
    while len(cleaned.columns) > 0:
        last_col = str(cleaned.columns[-1])
        is_unnamed = last_col.strip() == "" or last_col.startswith("Unnamed:")
        is_all_empty = (cleaned.iloc[:, -1].astype(str).str.strip() == "").all()
        if is_unnamed and is_all_empty:
            cleaned = cleaned.iloc[:, :-1]
        else:
            break
    return cleaned


def _compute_flag_series(
    country_series: pd.Series,
    target_coo_series: pd.Series,
) -> pd.Series:
    countries = country_series.astype(str).str.strip().str.lower().tolist()
    targets = target_coo_series.astype(str).str.lower().tolist()
    flags = [
        "Keep" if (c != "" and c in t) else "Delete"
        for c, t in zip(countries, targets)
    ]
    return pd.Series(flags, index=country_series.index, dtype="object")


def run_task3_pipeline(
    delete_coo_path: str,
    coo_tariff_path: str,
    portal_sources_path: str,
    parts_portal_path: str,
    log_fn: Callable[[str], None],
    progress_fn: Callable[[float], None],
) -> Task3Result:
    p_data = Path(delete_coo_path).resolve()
    p_tariff = Path(coo_tariff_path).resolve()
    p_sources = Path(portal_sources_path).resolve()
    p_parts = Path(parts_portal_path).resolve()

    if len({p_data, p_tariff, p_sources, p_parts}) < 4:
        raise ExcelProcessingError(
            "All four inputs must be distinct Excel workbooks."
        )

    log_fn(f"Loading CoO Tariff lookup: {p_tariff.name}")
    progress_fn(0.06)
    tariff_sheets = read_all_sheets_as_strings(str(p_tariff))
    tariff_sheet_name = (
        "Partlocations" if "Partlocations" in tariff_sheets else next(iter(tariff_sheets))
    )
    tariff_df = tariff_sheets[tariff_sheet_name].copy()
    _validate_columns(
        tariff_df,
        COO_TARIFF_REQUIRED_COLUMNS,
        f"CoO Tariff ('{p_tariff.name}' -> '{tariff_sheet_name}')",
    )

    if "Key(P+M)" in tariff_df.columns:
        tariff_df = tariff_df.drop(columns=["Key(P+M)"])
    tariff_df["Key(P+M)"] = tariff_df["PartNumber"] + tariff_df["CompanyName"]

    write_formatted_excel(tariff_df, str(p_tariff), sheet_name=tariff_sheet_name)
    log_fn(
        f"  - Added 'Key(P+M)' column and updated CoO Tariff ({len(tariff_df):,} rows): {p_tariff}"
    )

    dedup_tariff = tariff_df.drop_duplicates(subset=["Key(P+M)"], keep="first")
    coo_us_lookup: Dict[str, str] = dict(zip(dedup_tariff["Key(P+M)"], dedup_tariff["CoO-US"]))
    coo_eu_lookup: Dict[str, str] = dict(zip(dedup_tariff["Key(P+M)"], dedup_tariff["CoO-EU"]))
    progress_fn(0.18)

    log_fn(f"Loading Portal Sources keys: {p_sources.name}")
    _, df_sources = read_first_sheet_as_strings(str(p_sources))
    _validate_columns(
        df_sources,
        ["Key[P+M+C+New Facility]"],
        f"Portal Sources ('{p_sources.name}')",
    )
    portal_sources_keys = set(df_sources["Key[P+M+C+New Facility]"].tolist())
    portal_sources_keys.discard("")
    log_fn(f"  - Indexed {len(portal_sources_keys):,} unique Portal Sources keys.")
    progress_fn(0.28)

    log_fn(f"Loading Parts Portal keys: {p_parts.name}")
    _, df_parts = read_first_sheet_as_strings(str(p_parts))
    _validate_columns(
        df_parts,
        ["Key[P+M+C+New Facility]"],
        f"Parts Portal ('{p_parts.name}')",
    )
    parts_portal_keys = set(df_parts["Key[P+M+C+New Facility]"].tolist())
    parts_portal_keys.discard("")
    log_fn(f"  - Indexed {len(parts_portal_keys):,} unique Parts Portal keys.")
    progress_fn(0.38)

    log_fn(f"Reading multi-sheet source data (read-only): {p_data.name}")
    raw_data_sheets = read_all_sheets_as_strings(str(p_data))
    total_sheets = len(raw_data_sheets)
    log_fn(f"Detected {total_sheets} worksheet(s) in '{p_data.name}'.")

    enriched_sheets: List[Tuple[str, pd.DataFrame]] = []
    sheets_stats: List[SheetDoneStats] = []

    derived_cols_to_replace = list(DONE_CUSTOM_HEADER_STYLES.keys())

    for idx, (sheet_name, raw_df) in enumerate(raw_data_sheets.items(), start=1):
        if raw_df.empty and len(raw_df.columns) == 0:
            log_fn(f"  - Worksheet '{sheet_name}': empty sheet preserved.")
            enriched_sheets.append((sheet_name, raw_df))
            continue

        df = _strip_trailing_blank_columns(raw_df)
        _validate_columns(df, TASK3_REQUIRED_COLUMNS, f"worksheet '{sheet_name}'")

        existing_drop = [c for c in derived_cols_to_replace if c in df.columns]
        if existing_drop:
            df = df.drop(columns=existing_drop)

        main_clean = df["Main"].str.strip()
        is_fab = main_clean == "Fabrication"
        is_eu_group = main_clean == "IC Assembly|Assembly|Factory"

        key_pm = df["PartNumber"] + df["CompanyName"]

        coo_us_mapped = key_pm.map(coo_us_lookup).fillna("")
        coo_us_col = np.where(is_fab, coo_us_mapped, "")

        coo_eu_mapped = key_pm.map(coo_eu_lookup).fillna("")
        coo_eu_col = np.where(is_eu_group, coo_eu_mapped, "")

        target_coo_for_flag = pd.Series(
            np.where(is_fab, coo_us_col, np.where(is_eu_group, coo_eu_col, "")),
            index=df.index,
            dtype="object",
        )
        flag_col = _compute_flag_series(df["CountryName"], target_coo_for_flag)

        new_facility_col = np.where(
            is_fab,
            "Fabrication",
            np.where(is_eu_group, "COO", ""),
        )

        key_pmcf = (
            df["PartNumber"]
            + df["CompanyName"]
            + df["CountryName"]
            + pd.Series(new_facility_col, index=df.index, dtype="object")
        )

        portal_sources_status = np.where(
            key_pmcf.isin(portal_sources_keys), "Found", "Not Found"
        )
        parts_portal_status = np.where(
            key_pmcf.isin(parts_portal_keys), "Found", "Not Found"
        )

        df["Key(P+M)"] = key_pm
        df["CoO-US"] = coo_us_col
        df["CoO-EU"] = coo_eu_col
        df["Flag"] = flag_col
        df["New_Facility"] = new_facility_col
        df["Key[P+M+C+New Facility]"] = key_pmcf
        df["Portal Sources Status"] = portal_sources_status
        df["Parts Portal Status"] = parts_portal_status

        keep_cnt = int((df["Flag"] == "Keep").sum())
        del_cnt = int((df["Flag"] == "Delete").sum())
        src_found_cnt = int((df["Portal Sources Status"] == "Found").sum())
        prt_found_cnt = int((df["Parts Portal Status"] == "Found").sum())

        sheets_stats.append(
            SheetDoneStats(
                sheet_name=sheet_name,
                total_rows=len(df),
                keep_count=keep_cnt,
                delete_count=del_cnt,
                portal_sources_found=src_found_cnt,
                parts_portal_found=prt_found_cnt,
            )
        )
        enriched_sheets.append((sheet_name, df))

        log_fn(
            f"  - Worksheet '{sheet_name}' ({len(df):,} rows): "
            f"Keep={keep_cnt:,} | Delete={del_cnt:,} | "
            f"Portal Sources Found={src_found_cnt:,} | Parts Portal Found={prt_found_cnt:,}"
        )
        progress_fn(0.40 + (0.40 * (idx / max(total_sheets, 1))))

    done_output_path = p_data.parent / f"{p_data.stem}_Done.xlsx"
    log_fn(f"Writing formatted _Done workbook (All Borders, Frozen Header, Filter): {done_output_path}")
    write_done_multisheet_excel(
        sheets_data=enriched_sheets,
        output_path=str(done_output_path),
        custom_header_styles=DONE_CUSTOM_HEADER_STYLES,
    )
    progress_fn(1.0)

    return Task3Result(
        sheets_stats=sheets_stats,
        total_rows=sum(s.total_rows for s in sheets_stats),
        total_keep=sum(s.keep_count for s in sheets_stats),
        total_delete=sum(s.delete_count for s in sheets_stats),
        total_portal_sources_found=sum(s.portal_sources_found for s in sheets_stats),
        total_parts_portal_found=sum(s.parts_portal_found for s in sheets_stats),
        updated_tariff_path=str(p_tariff),
        done_output_path=str(done_output_path),
    )
