"""
Ekstrakcja tabel produktowych z katalogu PDF (Tubes International)
i eksport do pliku Excel.

Wymagane biblioteki:
    pip install pdfplumber pandas openpyxl
"""

import sys
import re
import pdfplumber
import pandas as pd
from pathlib import Path


# ── konfiguracja ──────────────────────────────────────────────────────────────

PDF_PATH = r"D:\!!!Marketing\!Katalog_dane\Zbiorczy-PDF-15-11-2024_Część1.pdf"

# Kolumny których nazwy będą szukane (dopasowanie częściowe, bez wielkości liter)
EXPECTED_COLUMNS = [
    "indeks",
    "średnica wewn",
    "średnica zewn",
    "grubość",
    "masa",
    "długość",
    "ciśn",
]

# Minimalna liczba kolumn, żeby wiersz był uznany za dane (a nie śmieć)
MIN_COLS = 4

# ── helpers ───────────────────────────────────────────────────────────────────

def _looks_like_header(row: list[str | None]) -> bool:
    """Zwraca True jeśli wiersz wygląda jak nagłówek tabeli."""
    text = " ".join(c or "" for c in row).lower()
    hits = sum(1 for kw in EXPECTED_COLUMNS if kw.lower() in text)
    return hits >= 2


def _clean_cell(val) -> str:
    if val is None:
        return ""
    return str(val).strip().replace("\n", " ")


def extract_tables_from_pdf(pdf_path: str) -> list[pd.DataFrame]:
    """Przechodzi przez wszystkie strony PDF i zbiera tabele z danymi."""
    frames: list[pd.DataFrame] = []

    with pdfplumber.open(pdf_path) as pdf:
        print(f"Liczba stron: {len(pdf.pages)}")

        for page_num, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()
            if not tables:
                continue

            for table in tables:
                if not table or len(table) < 2:
                    continue

                # Sprawdź czy pierwsza lub druga linia to nagłówek
                header_row_idx = None
                for i, row in enumerate(table[:3]):
                    if _looks_like_header(row):
                        header_row_idx = i
                        break

                if header_row_idx is None:
                    # Brak rozpoznanego nagłówka – spróbuj mimo to, jeśli jest
                    # wystarczająco dużo kolumn (mogą to być dane bez nagłówka)
                    num_cols = max(len(r) for r in table)
                    if num_cols < MIN_COLS:
                        continue
                    header_row_idx = 0

                raw_header = [_clean_cell(c) for c in table[header_row_idx]]
                data_rows = table[header_row_idx + 1 :]

                # Filtruj puste wiersze i wiersze z za mało danych
                cleaned_rows = []
                for row in data_rows:
                    cleaned = [_clean_cell(c) for c in row]
                    non_empty = sum(1 for c in cleaned if c)
                    if non_empty >= MIN_COLS:
                        cleaned_rows.append(cleaned)

                if not cleaned_rows:
                    continue

                # Wyrównaj długość wierszy do nagłówka
                n_cols = len(raw_header)
                aligned = []
                for row in cleaned_rows:
                    if len(row) < n_cols:
                        row += [""] * (n_cols - len(row))
                    aligned.append(row[:n_cols])

                df = pd.DataFrame(aligned, columns=raw_header)
                df.insert(0, "strona_PDF", page_num)
                frames.append(df)
                print(f"  Strona {page_num}: znaleziono tabelę "
                      f"({len(df)} wierszy, {len(df.columns)} kolumn)")

    return frames


def merge_and_clean(frames: list[pd.DataFrame]) -> pd.DataFrame:
    """Łączy ramki i usuwa duplikaty nagłówków wewnątrz danych."""
    if not frames:
        return pd.DataFrame()

    combined = pd.concat(frames, ignore_index=True)

    # Usuń wiersze, które są powtórzeniem nagłówka (zdarza się w pdfplumber)
    mask = combined.apply(
        lambda row: _looks_like_header(row.tolist()), axis=1
    )
    combined = combined[~mask].reset_index(drop=True)

    return combined


def save_to_excel(df: pd.DataFrame, output_path: str) -> None:
    """Zapisuje DataFrame do Excela z podstawowym formatowaniem."""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Dane")

        ws = writer.sheets["Dane"]

        # Nagłówek – pogrubiony, tło czerwone (kolory Tubes International)
        from openpyxl.styles import Font, PatternFill, Alignment
        header_fill = PatternFill("solid", fgColor="C00000")
        header_font = Font(bold=True, color="FFFFFF")

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", wrap_text=True)

        # Auto-szerokość kolumn (z limitem)
        for col in ws.columns:
            max_len = max(
                len(str(cell.value or "")) for cell in col
            )
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 40)

        # Zamroź pierwszy wiersz
        ws.freeze_panes = "A2"

    print(f"\nZapisano: {output_path}")


# ── main ──────────────────────────────────────────────────────────────────────

def main():
    pdf_path = sys.argv[1] if len(sys.argv) > 1 else PDF_PATH

    if not Path(pdf_path).exists():
        print(f"[BŁĄD] Nie znaleziono pliku: {pdf_path}")
        sys.exit(1)

    print(f"Przetwarzam: {pdf_path}\n")

    frames = extract_tables_from_pdf(pdf_path)

    if not frames:
        print("[OSTRZEŻENIE] Nie znaleziono żadnych tabel w pliku PDF.")
        sys.exit(0)

    df = merge_and_clean(frames)
    print(f"\nŁącznie wierszy danych: {len(df)}")

    output_path = str(Path(pdf_path).with_suffix(".xlsx"))
    save_to_excel(df, output_path)


if __name__ == "__main__":
    main()
