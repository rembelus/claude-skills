#!/usr/bin/env python3
"""Export product data from Tubes International catalogue PDF to Excel.

The catalogue pages may contain either one full-width product card or two stacked
product cards.  This script uses the technical table(s) on a page as anchors:
each table usually belongs to one product, so one table means one product and two
tables mean two products.

Usage on Windows PowerShell:
    py -m pip install -r requirements.txt
    py tools/export_catalog_pdf_to_excel.py \
      --pdf "D:\\!!!Marketing\\!Katalog_dane\\Zbiorczy-PDF-15-11-2024_Część1.pdf"

By default the Excel file is saved next to the PDF as
``Zbiorczy-PDF-15-11-2024_Część1.xlsx``.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pandas as pd
import pdfplumber

# Labels from the marked-up catalogue schema.
SCHEMA_COLUMNS = {
    "A": "category_header",
    "B": "product_name_and_short_description",
    "C": "construction_parameters",
    "D": "long_description",
    "E": "technical_table",
    "F": "additional_notes_or_application",
}

PARAMETER_LABELS = [
    "Materiał węża",
    "Materiał",
    "Warstwa wewnętrzna",
    "Wzmocnienie",
    "Warstwa zewnętrzna",
    "Temperatura pracy",
    "Zakres temperatur",
    "Ciśnienie robocze",
    "Podciśnienie",
    "Kolor",
    "Norma",
]

FOOTER_RE = re.compile(r"(?:www\.tubes-international\.com|^\d{2,4}$|^1111_|TUBES\s+International)", re.I)
HEADER_NOISE_RE = re.compile(r"^(?:WĘŻE PRZEMYSŁOWE|/|TUBES\s+International)", re.I)
PRODUCT_NAME_RE = re.compile(r"^[A-ZĄĆĘŁŃÓŚŹŻ0-9][A-ZĄĆĘŁŃÓŚŹŻ0-9\-/ .]{2,}$")


@dataclass
class ProductRegion:
    page_number: int
    product_no_on_page: int
    bbox: tuple[float, float, float, float]
    table_bbox: tuple[float, float, float, float] | None
    text: str
    table: list[list[str]]


def clean_cell(value: object) -> str:
    """Normalize text extracted from PDF table cells."""
    if value is None:
        return ""
    text = str(value).replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s*\n\s*", " ", text)
    return text.strip()


def clean_lines(text: str) -> list[str]:
    """Return useful, de-duplicated lines from a PDF text block."""
    seen: set[str] = set()
    lines: list[str] = []
    for raw_line in text.splitlines():
        line = re.sub(r"\s+", " ", raw_line).strip()
        if not line or line in seen:
            continue
        if FOOTER_RE.search(line) or HEADER_NOISE_RE.search(line):
            continue
        seen.add(line)
        lines.append(line)
    return lines


def normalize_table(table: list[list[object]]) -> list[list[str]]:
    """Clean empty rows/columns from a pdfplumber table."""
    rows = [[clean_cell(cell) for cell in row] for row in table]
    rows = [row for row in rows if any(row)]
    if not rows:
        return []

    max_cols = max(len(row) for row in rows)
    rows = [row + [""] * (max_cols - len(row)) for row in rows]

    non_empty_cols = [idx for idx in range(max_cols) if any(row[idx] for row in rows)]
    return [[row[idx] for idx in non_empty_cols] for row in rows]


def find_table_objects(page: pdfplumber.page.Page) -> list[pdfplumber.table.Table]:
    """Find technical data tables on a page.

    The catalogue tables have visible grid lines, so line-based detection is the
    most stable strategy.  The thresholds are intentionally permissive because
    scanned/optimized PDFs often contain slightly fragmented lines.
    """
    settings = {
        "vertical_strategy": "lines",
        "horizontal_strategy": "lines",
        "snap_tolerance": 4,
        "join_tolerance": 4,
        "edge_min_length": 12,
        "min_words_vertical": 2,
        "min_words_horizontal": 1,
        "intersection_tolerance": 6,
        "text_tolerance": 3,
    }
    tables = page.find_tables(table_settings=settings)
    useful: list[pdfplumber.table.Table] = []
    for table in tables:
        extracted = normalize_table(table.extract() or [])
        if len(extracted) < 2:
            continue
        # Ignore tiny pressure/temperature correction tables unless there is no
        # larger table nearby. Product tables usually contain an index column.
        flattened = " ".join(" ".join(row) for row in extracted[:3]).lower()
        has_index = "indeks" in flattened or "index" in flattened
        has_dimensions = any(token in flattened for token in ["średnica", "grubość", "ciśnienie", "masa"])
        if has_index or (has_dimensions and len(extracted) >= 4):
            useful.append(table)
    return sorted(useful, key=lambda t: (t.bbox[1], t.bbox[0]))


def product_regions_for_page(page: pdfplumber.page.Page, page_number: int) -> list[ProductRegion]:
    """Split a page into one or more product regions and extract text/tables."""
    tables = find_table_objects(page)

    if not tables:
        text = page.extract_text(x_tolerance=1.5, y_tolerance=3) or ""
        return [
            ProductRegion(
                page_number=page_number,
                product_no_on_page=1,
                bbox=(0, 0, page.width, page.height),
                table_bbox=None,
                text=text,
                table=[],
            )
        ]

    regions: list[ProductRegion] = []
    for idx, table_obj in enumerate(tables, start=1):
        _x0, top, _x1, bottom = table_obj.bbox

        previous_bottom = tables[idx - 2].bbox[3] if idx > 1 else 0
        next_top = tables[idx].bbox[1] if idx < len(tables) else page.height

        # Start above the product title and image, but below the previous product
        # table. End just before the next product starts. These margins work for
        # both one-card and two-card pages in the supplied schema.
        if idx == 1:
            region_top = max(0, top - 260)
        else:
            region_top = max(previous_bottom + 10, top - 220)
        region_bottom = min(page.height, max(bottom + 180, next_top - 10))
        if idx < len(tables):
            region_bottom = min(region_bottom, next_top - 10)

        bbox = (0, region_top, page.width, region_bottom)
        cropped = page.crop(bbox)
        text = cropped.extract_text(x_tolerance=1.5, y_tolerance=3) or ""
        table = normalize_table(table_obj.extract() or [])
        regions.append(
            ProductRegion(
                page_number=page_number,
                product_no_on_page=idx,
                bbox=bbox,
                table_bbox=table_obj.bbox,
                text=text,
                table=table,
            )
        )
    return regions


def extract_product_name(lines: list[str]) -> str:
    """Find the most likely product name from text lines."""
    for line in lines:
        if PRODUCT_NAME_RE.match(line) and not any(label.lower() in line.lower() for label in PARAMETER_LABELS):
            return line
    return lines[0] if lines else ""


def extract_category(lines: list[str]) -> str:
    """Find the category line, e.g. 'Węże uniwersalne z PVC'."""
    for line in lines:
        if line.lower().startswith("węże") or line.lower().startswith("weze"):
            return line
    return ""


def extract_parameters(lines: list[str]) -> dict[str, str]:
    """Extract labelled construction/material parameters from product text."""
    joined = "\n".join(lines)
    params: dict[str, str] = {}
    escaped = "|".join(re.escape(label) for label in PARAMETER_LABELS)
    pattern = re.compile(rf"(?P<label>{escaped})\s*:?\s*(?P<value>.*?)(?=\n(?:{escaped})\s*:|$)", re.I | re.S)
    for match in pattern.finditer(joined):
        label = match.group("label").strip()
        value = re.sub(r"\s+", " ", match.group("value")).strip(" :;-")
        if value:
            params[label] = value
    return params


def extract_description(lines: list[str], product_name: str, category: str, params: dict[str, str]) -> str:
    """Build a long-description field without table rows and labels."""
    skipped_prefixes = tuple(label.lower() for label in PARAMETER_LABELS)
    description_lines: list[str] = []
    for line in lines:
        lowered = line.lower()
        if line in {product_name, category}:
            continue
        if lowered.startswith(skipped_prefixes):
            continue
        if lowered.startswith("indeks") or re.match(r"^[A-Z0-9-]+\s+\d", line):
            continue
        if "temperatura" in lowered and "%" in line and any(char.isdigit() for char in line):
            continue
        description_lines.append(line)

    # Remove parameter values accidentally captured as standalone lines.
    parameter_values = {value for value in params.values() if value}
    description_lines = [line for line in description_lines if line not in parameter_values]
    return " ".join(description_lines).strip()


def rows_to_records(table: list[list[str]], product_id: str) -> list[dict[str, str]]:
    """Convert one product technical table to row records for Excel."""
    if not table:
        return []

    header = table[0]
    data_rows = table[1:]
    records: list[dict[str, str]] = []
    for row_index, row in enumerate(data_rows, start=1):
        if not any(row):
            continue
        row_dict = {header[col] or f"kolumna_{col + 1}": row[col] for col in range(len(header))}
        row_dict = {"product_id": product_id, "row_no": row_index, **row_dict}
        records.append(row_dict)
    return records


def iter_products(pdf_path: Path) -> tuple[list[dict[str, object]], list[dict[str, str]], list[dict[str, str]], list[dict[str, object]]]:
    """Extract product summaries, parameters, table rows, and debug regions."""
    products: list[dict[str, object]] = []
    parameters: list[dict[str, str]] = []
    table_rows: list[dict[str, str]] = []
    debug_regions: list[dict[str, object]] = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages, start=1):
            for region in product_regions_for_page(page, page_idx):
                lines = clean_lines(region.text)
                category = extract_category(lines)
                product_name = extract_product_name(lines)
                params = extract_parameters(lines)
                description = extract_description(lines, product_name, category, params)
                product_id = f"p{page_idx:04d}_{region.product_no_on_page}"

                product = {
                    "product_id": product_id,
                    "pdf_file": pdf_path.name,
                    "page": page_idx,
                    "product_no_on_page": region.product_no_on_page,
                    "kolumna_A_kategoria": category,
                    "kolumna_B_nazwa": product_name,
                    "kolumna_B_skrot_opisu": " ".join(lines[1:3]) if len(lines) > 1 else "",
                    "kolumna_C_parametry": " | ".join(f"{k}: {v}" for k, v in params.items()),
                    "kolumna_D_opis": description,
                    "kolumna_E_liczba_wierszy_tabeli": max(0, len(region.table) - 1),
                    "kolumna_F_uwagi": "",
                    "raw_text": "\n".join(lines),
                }
                products.append(product)

                for key, value in params.items():
                    parameters.append({"product_id": product_id, "parametr": key, "wartosc": value})

                table_rows.extend(rows_to_records(region.table, product_id))
                debug_regions.append(
                    {
                        "product_id": product_id,
                        "page": page_idx,
                        "region_bbox": str(tuple(round(v, 2) for v in region.bbox)),
                        "table_bbox": str(tuple(round(v, 2) for v in region.table_bbox)) if region.table_bbox else "",
                        "lines_detected": len(lines),
                        "table_rows_detected": max(0, len(region.table) - 1),
                    }
                )
    return products, parameters, table_rows, debug_regions


def autosize_columns(writer: pd.ExcelWriter, sheet_names: Iterable[str]) -> None:
    """Set readable column widths in the generated workbook."""
    for sheet_name in sheet_names:
        worksheet = writer.sheets[sheet_name]
        for column_cells in worksheet.columns:
            values = [str(cell.value) if cell.value is not None else "" for cell in column_cells]
            width = min(max(len(value) for value in values) + 2, 80)
            worksheet.column_dimensions[column_cells[0].column_letter].width = width


def export_to_excel(pdf_path: Path, output_path: Path) -> None:
    products, parameters, table_rows, debug_regions = iter_products(pdf_path)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        pd.DataFrame(products).to_excel(writer, sheet_name="produkty", index=False)
        pd.DataFrame(parameters).to_excel(writer, sheet_name="parametry", index=False)
        pd.DataFrame(table_rows).to_excel(writer, sheet_name="tabele_techniczne", index=False)
        pd.DataFrame(debug_regions).to_excel(writer, sheet_name="debug_regiony", index=False)
        schema = pd.DataFrame(
            [{"kolumna": key, "pole_excel": value} for key, value in SCHEMA_COLUMNS.items()]
        )
        schema.to_excel(writer, sheet_name="schemat", index=False)
        autosize_columns(writer, writer.sheets.keys())


def parse_args() -> argparse.Namespace:
    default_pdf = r"D:\!!!Marketing\!Katalog_dane\Zbiorczy-PDF-15-11-2024_Część1.pdf"
    parser = argparse.ArgumentParser(description="Eksport kart katalogowych z PDF do Excel.")
    parser.add_argument("--pdf", default=default_pdf, help="Ścieżka do wejściowego pliku PDF.")
    parser.add_argument(
        "--output",
        default=None,
        help="Ścieżka do wynikowego pliku XLSX. Domyślnie obok PDF z rozszerzeniem .xlsx.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    pdf_path = Path(args.pdf)
    if not pdf_path.exists():
        raise FileNotFoundError(f"Nie znaleziono pliku PDF: {pdf_path}")

    output_path = Path(args.output) if args.output else pdf_path.with_suffix(".xlsx")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    export_to_excel(pdf_path, output_path)
    print(f"Zapisano: {output_path}")


if __name__ == "__main__":
    main()
