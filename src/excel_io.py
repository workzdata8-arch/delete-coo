from __future__ import annotations

import os
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import xlsxwriter
from xlsxwriter.exceptions import FileCreateError


class ExcelProcessingError(Exception):
    """Base exception for Excel ingestion, validation, and export errors."""


class MissingColumnsError(ExcelProcessingError):
    """Raised when required columns are missing from a worksheet."""


class LockedFileError(ExcelProcessingError):
    """Raised when an output workbook is open or locked by another process."""


def _col_letters_to_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters:
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(idx - 1, 0)


def _read_shared_strings_prefix(zf: zipfile.ZipFile, max_needed_index: int) -> List[str]:
    if max_needed_index < 0 or "xl/sharedStrings.xml" not in zf.namelist():
        return []
    strings: List[str] = []
    with zf.open("xl/sharedStrings.xml") as f:
        for _, elem in ET.iterparse(f, events=("end",)):
            if elem.tag.endswith("}si") or elem.tag == "si":
                text_parts = [
                    t.text or ""
                    for t in elem.iter()
                    if t.tag.endswith("}t") or t.tag == "t"
                ]
                strings.append("".join(text_parts))
                elem.clear()
                if len(strings) > max_needed_index:
                    break
    return strings


def _inspect_xlsx_headers_fast(path: Path) -> Dict[str, List[str]]:
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
            raise ValueError("Missing workbook XML parts")

        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rid_to_target: Dict[str, str] = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id", "")
            target = rel.attrib.get("Target", "")
            if rid and target:
                clean_target = target.lstrip("/")
                if not clean_target.startswith("xl/"):
                    clean_target = f"xl/{clean_target}"
                rid_to_target[rid] = clean_target

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheet_entries: List[Tuple[str, str]] = []
        for elem in wb_root.iter():
            if elem.tag.endswith("}sheet") or elem.tag == "sheet":
                s_name = elem.attrib.get("name", "")
                rid = ""
                for k, v in elem.attrib.items():
                    if k.endswith("}id") or k == "r:id":
                        rid = v
                        break
                xml_path = rid_to_target.get(rid, "")
                if s_name and xml_path in names:
                    sheet_entries.append((s_name, xml_path))

        raw_rows: Dict[str, List[Tuple[int, str, str]]] = {}
        max_ss_idx = -1

        for s_name, xml_path in sheet_entries:
            cells_in_row1: List[Tuple[int, str, str]] = []
            with zf.open(xml_path) as sf:
                for _, elem in ET.iterparse(sf, events=("end",)):
                    tag = elem.tag
                    if tag.endswith("}row") or tag == "row":
                        r_attr = elem.attrib.get("r", "")
                        if r_attr == "1" or not r_attr:
                            col_cursor = 0
                            for c_elem in elem:
                                if not (c_elem.tag.endswith("}c") or c_elem.tag == "c"):
                                    continue
                                ref = c_elem.attrib.get("r", "")
                                letters = "".join(ch for ch in ref if ch.isalpha())
                                col_idx = _col_letters_to_index(letters) if letters else col_cursor
                                col_cursor = col_idx + 1
                                c_type = c_elem.attrib.get("t", "")

                                val_str = ""
                                if c_type == "inlineStr":
                                    parts = [
                                        t.text or ""
                                        for t in c_elem.iter()
                                        if t.tag.endswith("}t") or t.tag == "t"
                                    ]
                                    val_str = "".join(parts)
                                else:
                                    for child in c_elem:
                                        if child.tag.endswith("}v") or child.tag == "v":
                                            val_str = child.text or ""
                                            break
                                if c_type == "s" and val_str.isdigit():
                                    ss_i = int(val_str)
                                    if ss_i > max_ss_idx:
                                        max_ss_idx = ss_i
                                cells_in_row1.append((col_idx, c_type, val_str))
                        elem.clear()
                        break
            raw_rows[s_name] = cells_in_row1

        shared_strings = _read_shared_strings_prefix(zf, max_ss_idx)

        result: Dict[str, List[str]] = {}
        for s_name, cells in raw_rows.items():
            if not cells:
                result[s_name] = []
                continue
            max_col = max(c[0] for c in cells)
            headers = [""] * (max_col + 1)
            for col_idx, c_type, val_str in cells:
                if c_type == "s" and val_str.isdigit():
                    ss_i = int(val_str)
                    headers[col_idx] = shared_strings[ss_i] if ss_i < len(shared_strings) else ""
                else:
                    headers[col_idx] = val_str
            for i in range(len(headers)):
                if headers[i] == "":
                    headers[i] = f"Unnamed: {i}"
            result[s_name] = headers

        return result


def _read_excel_compat(path: Path, sheet_name=None, nrows: Optional[int] = None):
    kwargs = {
        "sheet_name": sheet_name,
        "dtype": str,
        "keep_default_na": False,
        "na_filter": False,
    }
    if nrows is not None:
        kwargs["nrows"] = nrows
    try:
        return pd.read_excel(path, engine="calamine", **kwargs)
    except ValueError:
        return pd.read_excel(path, **kwargs)


def inspect_workbook_headers(file_path: str) -> Dict[str, List[str]]:
    path = Path(file_path)
    if not path.is_file():
        raise ExcelProcessingError(f"Input file not found: {file_path}")

    if path.suffix.lower() == ".xlsx":
        try:
            return _inspect_xlsx_headers_fast(path)
        except Exception:
            pass

    try:
        raw_sheets = _read_excel_compat(path, sheet_name=None, nrows=0)
    except Exception as exc:
        raise ExcelProcessingError(
            f"Unable to inspect workbook '{path.name}': {exc}"
        ) from exc

    return {
        str(sheet_name): [str(col) for col in df.columns]
        for sheet_name, df in raw_sheets.items()
    }


def read_all_sheets_as_strings(file_path: str) -> Dict[str, pd.DataFrame]:
    path = Path(file_path)
    if not path.is_file():
        raise ExcelProcessingError(f"Input file not found: {file_path}")

    try:
        raw_sheets = _read_excel_compat(path, sheet_name=None)
    except Exception as exc:
        raise ExcelProcessingError(
            f"Unable to read workbook '{path.name}'. Ensure it is a valid, uncorrupted Excel file.\nDetails: {exc}"
        ) from exc

    sheets: Dict[str, pd.DataFrame] = {}
    for sheet_name, df in raw_sheets.items():
        cleaned_df = df.copy()
        cleaned_df.columns = [str(col) for col in cleaned_df.columns]
        cleaned_df = cleaned_df.fillna("")
        for col in cleaned_df.columns:
            cleaned_df[col] = cleaned_df[col].astype(str)
        sheets[str(sheet_name)] = cleaned_df

    return sheets


def read_first_sheet_as_strings(file_path: str) -> Tuple[str, pd.DataFrame]:
    sheets = read_all_sheets_as_strings(file_path)
    if not sheets:
        raise ExcelProcessingError(f"Workbook contains no worksheets: {file_path}")
    first_sheet_name = next(iter(sheets))
    return first_sheet_name, sheets[first_sheet_name]


def _sanitize_sheet_name(name: str) -> str:
    sanitized = re.sub(r"[\\/*?:\[\]]", "_", name).strip()
    if not sanitized:
        return "Sheet1"
    return sanitized[:31]


def write_portal_input_excel(
    df: pd.DataFrame,
    output_path: str,
    styled_header: bool = False,
) -> None:
    target_path = Path(output_path)
    os.makedirs(target_path.parent, exist_ok=True)

    workbook = xlsxwriter.Workbook(
        str(target_path),
        {
            "strings_to_urls": False,
            "strings_to_formulas": False,
            "strings_to_numbers": False,
        },
    )

    try:
        worksheet = workbook.add_worksheet("Sheet1")

        header_format = None
        if styled_header:
            header_format = workbook.add_format(
                {
                    "font_name": "Arial",
                    "font_size": 11,
                    "bold": False,
                    "font_color": "#FFFFFF",
                    "bg_color": "#1F4E78",
                }
            )

        columns = [str(col) for col in df.columns]
        for col_idx, col_name in enumerate(columns):
            if header_format is not None:
                worksheet.write_string(0, col_idx, col_name, header_format)
            else:
                worksheet.write_string(0, col_idx, col_name)

        for row_idx, row_values in enumerate(df.itertuples(index=False, name=None), start=1):
            for col_idx, value in enumerate(row_values):
                cell_str = "" if value is None else str(value)
                worksheet.write_string(row_idx, col_idx, cell_str)

        workbook.close()
    except (FileCreateError, PermissionError) as exc:
        raise LockedFileError(
            f"Cannot write to '{target_path}'. Close the file if it is open in Excel and try again."
        ) from exc
    except Exception as exc:
        raise ExcelProcessingError(
            f"Failed while writing '{target_path}': {exc}"
        ) from exc


def write_formatted_excel(df: pd.DataFrame, output_path: str, sheet_name: str = "Sheet1") -> None:
    target_path = Path(output_path)
    os.makedirs(target_path.parent, exist_ok=True)
    safe_sheet_name = _sanitize_sheet_name(sheet_name)

    workbook = xlsxwriter.Workbook(
        str(target_path),
        {
            "strings_to_urls": False,
            "strings_to_formulas": False,
            "strings_to_numbers": False,
        },
    )

    try:
        worksheet = workbook.add_worksheet(safe_sheet_name)

        header_format = workbook.add_format(
            {
                "bold": True,
                "font_name": "Calibri",
                "font_size": 11,
                "font_color": "#FFFFFF",
                "bg_color": "#1F4E78",
                "border": 1,
                "border_color": "#D9D9D9",
                "align": "left",
                "valign": "vcenter",
            }
        )

        text_format = workbook.add_format(
            {
                "font_name": "Calibri",
                "font_size": 11,
                "num_format": "@",
            }
        )

        columns = [str(col) for col in df.columns]
        worksheet.set_row(0, 24)

        for col_idx, col_name in enumerate(columns):
            worksheet.write_string(0, col_idx, col_name, header_format)

        for row_idx, row_values in enumerate(df.itertuples(index=False, name=None), start=1):
            for col_idx, value in enumerate(row_values):
                cell_str = "" if value is None else str(value)
                worksheet.write_string(row_idx, col_idx, cell_str, text_format)

        worksheet.freeze_panes(1, 0)

        if columns:
            worksheet.autofilter(0, 0, len(df), len(columns) - 1)

        row_count = len(df)
        for col_idx, col_name in enumerate(columns):
            header_len = len(col_name)
            max_cell_len = int(df.iloc[:, col_idx].str.len().max()) if row_count > 0 else 0
            col_width = min(max(header_len, max_cell_len) + 5, 65)
            worksheet.set_column(col_idx, col_idx, max(col_width, 12))

        workbook.close()
    except (FileCreateError, PermissionError) as exc:
        raise LockedFileError(
            f"Cannot write to '{target_path}'. Close the file if it is open in Excel and try again."
        ) from exc
    except Exception as exc:
        raise ExcelProcessingError(
            f"Failed while writing '{target_path}': {exc}"
        ) from exc


def write_done_multisheet_excel(
    sheets_data: List[Tuple[str, pd.DataFrame]],
    output_path: str,
    custom_header_styles: Dict[str, Tuple[str, str]],
) -> None:
    target_path = Path(output_path)
    os.makedirs(target_path.parent, exist_ok=True)

    workbook = xlsxwriter.Workbook(
        str(target_path),
        {
            "strings_to_urls": False,
            "strings_to_formulas": False,
            "strings_to_numbers": False,
        },
    )

    try:
        base_header_fmt = workbook.add_format(
            {
                "bold": True,
                "font_name": "Calibri",
                "font_size": 11,
                "font_color": "#FFFFFF",
                "bg_color": "#002060",
                "border": 1,
                "border_color": "#000000",
                "align": "left",
                "valign": "vcenter",
            }
        )

        custom_fmt_cache: Dict[str, xlsxwriter.format.Format] = {}
        for col_name, (bg_hex, fg_hex) in custom_header_styles.items():
            custom_fmt_cache[col_name] = workbook.add_format(
                {
                    "bold": False,
                    "font_name": "Calibri",
                    "font_size": 11,
                    "font_color": fg_hex,
                    "bg_color": bg_hex,
                    "border": 1,
                    "border_color": "#000000",
                    "align": "left",
                    "valign": "vcenter",
                }
            )

        data_cell_fmt = workbook.add_format(
            {
                "font_name": "Calibri",
                "font_size": 11,
                "num_format": "@",
                "border": 1,
                "border_color": "#000000",
            }
        )

        used_names: set[str] = set()
        for raw_sheet_name, df in sheets_data:
            base_name = _sanitize_sheet_name(raw_sheet_name)
            sheet_name = base_name
            counter = 2
            while sheet_name.lower() in used_names:
                suffix = f"_{counter}"
                sheet_name = f"{base_name[:31 - len(suffix)]}{suffix}"
                counter += 1
            used_names.add(sheet_name.lower())

            worksheet = workbook.add_worksheet(sheet_name)
            columns = [str(col) for col in df.columns]
            worksheet.set_row(0, 22)

            for col_idx, col_name in enumerate(columns):
                hdr_fmt = custom_fmt_cache.get(col_name, base_header_fmt)
                worksheet.write_string(0, col_idx, col_name, hdr_fmt)

            for row_idx, row_values in enumerate(df.itertuples(index=False, name=None), start=1):
                for col_idx, value in enumerate(row_values):
                    cell_str = "" if value is None else str(value)
                    worksheet.write_string(row_idx, col_idx, cell_str, data_cell_fmt)

            worksheet.freeze_panes(1, 0)

            if columns:
                worksheet.autofilter(0, 0, len(df), len(columns) - 1)

            for col_idx, col_name in enumerate(columns):
                header_only_width = max(len(col_name) + 5, 10)
                worksheet.set_column(col_idx, col_idx, header_only_width)

        workbook.close()
    except (FileCreateError, PermissionError) as exc:
        raise LockedFileError(
            f"Cannot write to '{target_path}'. Close the file if it is open in Excel and try again."
        ) from exc
    except Exception as exc:
        raise ExcelProcessingError(
            f"Failed while writing '{target_path}': {exc}"
        ) from exc
