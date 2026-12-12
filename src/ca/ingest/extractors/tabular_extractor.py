"""Spreadsheet (.xlsx/.csv) extractor preserving sheets, headers, and exact numeric tables."""

from __future__ import annotations

import csv
from pathlib import Path

import openpyxl

from ca.ingest.evidence_store import EvidenceItem


def _row_to_strings(row: tuple) -> list[str]:
    return ["" if cell is None else str(cell).strip() for cell in row]


def extract_tabular(file_path: Path) -> list[EvidenceItem]:
    """Extract .xlsx (via openpyxl data_only=True) or .csv into structured EvidenceItems."""
    suffix = file_path.suffix.lower()
    items: list[EvidenceItem] = []

    if suffix == ".csv":
        with file_path.open("r", encoding="utf-8-sig", newline="") as fh:
            rows = [[col.strip() for col in row] for row in csv.reader(fh) if any(c.strip() for c in row)]
        if rows:
            items.append(
                EvidenceItem(
                    evidence_id="PENDING",
                    source_file=str(file_path),
                    source_type="csv",
                    location=f"CSV '{file_path.name}' (Rows 1-{len(rows)})",
                    content="\n".join(" | ".join(r) for r in rows),
                    structured_table=rows,
                )
            )
        return items

    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows: list[list[str]] = []
            for raw_row in ws.iter_rows(values_only=True):
                str_row = _row_to_strings(raw_row)
                if any(cell != "" for cell in str_row):
                    # Trim trailing empty cells
                    while str_row and str_row[-1] == "":
                        str_row.pop()
                    rows.append(str_row)
            if rows:
                items.append(
                    EvidenceItem(
                        evidence_id="PENDING",
                        source_file=str(file_path),
                        source_type="xlsx",
                        location=f"Sheet '{sheet_name}' (Rows 1-{len(rows)})",
                        content="\n".join(" | ".join(r) for r in rows),
                        structured_table=rows,
                    )
                )
    finally:
        wb.close()

    return items
