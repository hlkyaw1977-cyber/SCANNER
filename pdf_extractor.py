"""Extract tabular data from PDF files using pdfplumber."""

from __future__ import annotations

import io
from typing import Any

import pdfplumber


def extract_rows_from_pdf(file_bytes: bytes) -> list[list[Any]]:
    """
    Extract tables from all pages. If no tables found, fall back to line-based text per page.
    Returns a list of rows (each row is a list of string cells).
    """
    rows: list[list[Any]] = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables() or []
            for table in tables:
                for raw_row in table:
                    if raw_row is None:
                        continue
                    row = [_cell_str(c) for c in raw_row]
                    if any(cell.strip() for cell in row):
                        rows.append(row)
            if not tables:
                text = page.extract_text() or ""
                for line in text.splitlines():
                    line = line.strip()
                    if line:
                        rows.append([line])
    return rows


def _cell_str(cell: Any) -> str:
    if cell is None:
        return ""
    return str(cell).strip()
