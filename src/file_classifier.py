from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

from excel_io import inspect_workbook_headers

ROLE_TASK1_DELETE_COO = "task1_delete_coo"
ROLE_TASK2_FILE1 = "task2_file1"
ROLE_TASK2_FILE2 = "task2_file2"
ROLE_TASK2_FILE3 = "task2_file3"
ROLE_COO_TARIFF = "coo_tariff"
ROLE_PROCESSED_FILE2 = "processed_file2"
ROLE_PROCESSED_FILE3 = "processed_file3"
ROLE_UNKNOWN = "unknown"

ROLE_DISPLAY_NAMES: Dict[str, str] = {
    ROLE_TASK1_DELETE_COO: "Delete Coo Source Workbook",
    ROLE_TASK2_FILE1: "File 1: Parts Export By Part Man (Output)",
    ROLE_TASK2_FILE2: "File 2: Portal Sources Export By Part Man (Output)",
    ROLE_TASK2_FILE3: "File 3: Parts Portal Export By Part And Man (Output)",
    ROLE_COO_TARIFF: "CoO Tariff Workbook (Partlocations)",
    ROLE_PROCESSED_FILE2: "Processed Portal Sources Output (with Key)",
    ROLE_PROCESSED_FILE3: "Processed Parts Portal Output (with Key)",
    ROLE_UNKNOWN: "Unrecognized Excel Schema",
}

FILE1_SIGNATURE = {
    "ControllerID",
    "PartNumber",
    "CompanyName",
    "Country",
    "FacilityType",
    "SiteLevel",
    "IsLatest",
    "IsDeleted",
    "TrustLevel",
}

FILE2_SIGNATURE = {
    "ZPart",
    "ZCompany",
    "CountryName",
    "Facility Type",
    "HistoryFlag",
    "IsDeleted",
}

FILE3_SIGNATURE = {
    "partnumber",
    "companyname",
    "countryname",
    "FacilityType",
    "HistoryFlag",
    "IsDeleted",
}

COO_TARIFF_SIGNATURE = {
    "PartNumber",
    "CompanyName",
    "CoO-US",
    "CoO-EU",
}

EXCEL_EXTENSIONS = {".xlsx", ".xlsb", ".xls"}


@dataclass
class FileClassification:
    path: str
    role: str
    role_label: str
    reason: str


def classify_excel_file(file_path: str) -> FileClassification:
    path = Path(file_path).resolve()
    if not path.is_file() or path.suffix.lower() not in EXCEL_EXTENSIONS:
        return FileClassification(
            path=str(path),
            role=ROLE_UNKNOWN,
            role_label=ROLE_DISPLAY_NAMES[ROLE_UNKNOWN],
            reason="Not a supported Excel file (.xlsx / .xlsb / .xls).",
        )

    try:
        sheets_headers = inspect_workbook_headers(str(path))
    except Exception as exc:
        return FileClassification(
            path=str(path),
            role=ROLE_UNKNOWN,
            role_label=ROLE_DISPLAY_NAMES[ROLE_UNKNOWN],
            reason=f"Cannot read headers: {exc}",
        )

    if not sheets_headers:
        return FileClassification(
            path=str(path),
            role=ROLE_UNKNOWN,
            role_label=ROLE_DISPLAY_NAMES[ROLE_UNKNOWN],
            reason="Workbook contains no worksheets.",
        )

    if "Partlocations" in sheets_headers:
        pl_cols = set(sheets_headers["Partlocations"])
        if COO_TARIFF_SIGNATURE.issubset(pl_cols):
            return FileClassification(
                path=str(path),
                role=ROLE_COO_TARIFF,
                role_label=ROLE_DISPLAY_NAMES[ROLE_COO_TARIFF],
                reason="Matched CoO Tariff schema on 'Partlocations'.",
            )

    first_sheet = next(iter(sheets_headers))
    first_cols = set(sheets_headers[first_sheet])

    if COO_TARIFF_SIGNATURE.issubset(first_cols) and len(first_cols) <= 6:
        return FileClassification(
            path=str(path),
            role=ROLE_COO_TARIFF,
            role_label=ROLE_DISPLAY_NAMES[ROLE_COO_TARIFF],
            reason=f"Matched CoO Tariff schema on '{first_sheet}'.",
        )

    if FILE1_SIGNATURE.issubset(first_cols):
        return FileClassification(
            path=str(path),
            role=ROLE_TASK2_FILE1,
            role_label=ROLE_DISPLAY_NAMES[ROLE_TASK2_FILE1],
            reason=f"Matched 32-column Parts Export Output schema on '{first_sheet}'.",
        )

    if FILE2_SIGNATURE.issubset(first_cols):
        if "Key[P+M+C+New Facility]" in first_cols:
            return FileClassification(
                path=str(path),
                role=ROLE_PROCESSED_FILE2,
                role_label=ROLE_DISPLAY_NAMES[ROLE_PROCESSED_FILE2],
                reason=f"Matched Processed Portal Sources schema (with Key) on '{first_sheet}'.",
            )
        return FileClassification(
            path=str(path),
            role=ROLE_TASK2_FILE2,
            role_label=ROLE_DISPLAY_NAMES[ROLE_TASK2_FILE2],
            reason=f"Matched Portal Sources Output schema on '{first_sheet}'.",
        )

    if FILE3_SIGNATURE.issubset(first_cols):
        if "Key[P+M+C+New Facility]" in first_cols:
            return FileClassification(
                path=str(path),
                role=ROLE_PROCESSED_FILE3,
                role_label=ROLE_DISPLAY_NAMES[ROLE_PROCESSED_FILE3],
                reason=f"Matched Processed Parts Portal schema (with Key) on '{first_sheet}'.",
            )
        return FileClassification(
            path=str(path),
            role=ROLE_TASK2_FILE3,
            role_label=ROLE_DISPLAY_NAMES[ROLE_TASK2_FILE3],
            reason=f"Matched Parts Portal Output schema on '{first_sheet}'.",
        )

    non_empty_sheets = [
        (s, cols) for s, cols in sheets_headers.items() if len(cols) > 0
    ]
    if non_empty_sheets and all(
        {"PartNumber", "CompanyName"}.issubset(set(cols))
        for _, cols in non_empty_sheets
    ):
        slug = re.sub(r"[^a-z0-9]", "", path.stem.lower())
        is_portal_input_name = (
            slug.startswith("locationcontroller")
            or slug.endswith("input")
        )
        if is_portal_input_name and len(non_empty_sheets) == 1 and len(non_empty_sheets[0][1]) == 2:
            return FileClassification(
                path=str(path),
                role=ROLE_UNKNOWN,
                role_label="Generated Portal Input File",
                reason="This is a 2-column Portal Input file, not a Delete Coo workbook or Portal Output.",
            )
        if slug.endswith("done"):
            return FileClassification(
                path=str(path),
                role=ROLE_UNKNOWN,
                role_label="Already Processed _Done Workbook",
                reason="This file already has the _Done output suffix.",
            )
        return FileClassification(
            path=str(path),
            role=ROLE_TASK1_DELETE_COO,
            role_label=ROLE_DISPLAY_NAMES[ROLE_TASK1_DELETE_COO],
            reason=f"Verified PartNumber & CompanyName across {len(non_empty_sheets)} worksheet(s).",
        )

    return FileClassification(
        path=str(path),
        role=ROLE_UNKNOWN,
        role_label=ROLE_DISPLAY_NAMES[ROLE_UNKNOWN],
        reason=f"Columns on '{first_sheet}' do not match any expected workflow schema.",
    )


def get_downloads_directory() -> Path:
    return Path.home() / "Downloads"


def scan_folder_for_roles(
    target_roles: List[str],
    folder: Path,
    max_files_to_inspect: int = 80,
) -> Dict[str, FileClassification]:
    found: Dict[str, FileClassification] = {}
    if not folder.is_dir():
        return found

    candidates = [
        p
        for p in folder.iterdir()
        if p.is_file()
        and p.suffix.lower() in EXCEL_EXTENSIONS
        and not p.name.startswith("~$")
    ]
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)

    needed = set(target_roles)
    for file_path in candidates[:max_files_to_inspect]:
        if not needed:
            break
        classification = classify_excel_file(str(file_path))
        if classification.role in needed:
            found[classification.role] = classification
            needed.remove(classification.role)

    return found


def scan_downloads_for_roles(
    target_roles: List[str],
    downloads_dir: Optional[Path] = None,
    max_files_to_inspect: int = 80,
) -> Dict[str, FileClassification]:
    return scan_folder_for_roles(
        target_roles=target_roles,
        folder=downloads_dir or get_downloads_directory(),
        max_files_to_inspect=max_files_to_inspect,
    )
