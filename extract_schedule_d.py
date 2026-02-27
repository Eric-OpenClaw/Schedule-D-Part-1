#!/usr/bin/env python3
"""
Schedule D Part 1 Extractor
============================
Extracts bond data from NAIC Schedule D Part 1 PDF filings into CSV and Excel.

Usage:
    Interactive:  python extract_schedule_d.py
    CLI:          python extract_schedule_d.py <input_pdf_or_dir> [output_dir]

Supports:
    - Single PDF file processing
    - Batch processing of a directory of PDFs
    - CSV and Excel (.xlsx) output
    - Windows and macOS/Linux
"""

import csv
import os
import re
import sys
import time
import logging
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    print("\nERROR: 'pdfplumber' is not installed.")
    print("Please install dependencies first:")
    print("  pip install -r requirements.txt")
    print("\nSee README.md for full setup instructions.")
    sys.exit(1)

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

VERSION = "1.0.0"

# Schedule D Part 1 has 22 columns
COLUMN_MAP = {
    0:  "CUSIP",
    1:  "Description",
    2:  "Code",
    3:  "Foreign",
    4:  "NAIC_Modifier_SVO_Symbol",
    5:  "NAIC_Designation",
    6:  "Actual_Cost",
    7:  "Rate_Fair_Value",
    8:  "Fair_Value",
    9:  "Par_Value",
    10: "Book_Adjusted_Carrying_Value",
    11: "Unrealized_Valuation_Inc_Dec",
    12: "Change_Book_Value",
    13: "Amortization_Accretion",
    14: "Other_Impairment_Recognized",
    15: "Interest_Rate",
    16: "Effective_Rate",
    17: "When_Paid",
    18: "Admitted_Due_Accrued",
    19: "Amount_Received_During_Year",
    20: "Date_Acquired",
    21: "Maturity_Date",
}

CSV_HEADERS = list(COLUMN_MAP.values())

# ---------------------------------------------------------------------------
# Logging Setup
# ---------------------------------------------------------------------------

def setup_logging(output_dir):
    """Configure logging to file and console."""
    log_path = Path(output_dir) / "extraction.log"
    logger = logging.getLogger("schedule_d")
    logger.setLevel(logging.DEBUG)

    if logger.hasHandlers():
        logger.handlers.clear()

    # File handler (detailed)
    fh = logging.FileHandler(str(log_path), mode="w", encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    logger.addHandler(fh)

    # Console handler (info+)
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(logging.Formatter("%(message)s"))
    logger.addHandler(ch)

    return logger

# ---------------------------------------------------------------------------
# PDF Extraction
# ---------------------------------------------------------------------------

def clean_value(raw):
    """Remove dot fillers and whitespace from extracted PDF text."""
    if raw is None:
        return ""
    # Remove runs of 2+ dots (PDF filler characters)
    cleaned = re.sub(r"\.{2,}", "", raw)
    cleaned = cleaned.strip()
    if cleaned == ".":
        return ""
    return cleaned


def extract_page(page, page_num, logger):
    """
    Extract bond data rows from a single PDF page.

    Returns a list of dicts, one per bond record.
    """
    rows = []

    try:
        tables = page.find_tables()
        if not tables:
            return rows

        for table_obj in tables:
            table = table_obj.extract()
            if not table:
                continue

            for row in table:
                if row is None or len(row) < 22:
                    continue

                first_col = row[0] if row[0] else ""
                if not re.search(r"\d{5,6}", first_col):
                    continue

                # Split newline-separated values within each column
                col_lines = []
                max_rows = 0
                for col_idx in range(min(len(row), 22)):
                    cell = row[col_idx] if row[col_idx] else ""
                    lines = cell.split("\n")
                    col_lines.append(lines)
                    max_rows = max(max_rows, len(lines))

                # Pad shorter columns
                for col in col_lines:
                    while len(col) < max_rows:
                        col.append("")

                # Build a record for each bond entry
                for i in range(max_rows):
                    data_row = {}
                    has_cusip = False

                    for col_idx in range(min(len(col_lines), 22)):
                        col_name = COLUMN_MAP.get(col_idx, "Col_{}".format(col_idx))
                        raw_val = (
                            col_lines[col_idx][i]
                            if i < len(col_lines[col_idx])
                            else ""
                        )
                        cleaned = clean_value(raw_val)

                        if col_idx == 0 and re.match(
                            r"\d{6}-[A-Z]{1,2}-\d", cleaned
                        ):
                            has_cusip = True

                        data_row[col_name] = cleaned

                    if has_cusip:
                        data_row["Page"] = page_num + 1
                        rows.append(data_row)

    except Exception as exc:
        logger.warning("Page %d: extraction error — %s", page_num + 1, exc)

    return rows


def process_pdf(pdf_path, output_dir, logger):
    """
    Process a single Schedule D Part 1 PDF and write CSV + optional Excel.

    Returns (record_count, error_count).
    """
    pdf_path = Path(pdf_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    stem = pdf_path.stem
    csv_path = output_dir / "{}.csv".format(stem)
    xlsx_path = output_dir / "{}.xlsx".format(stem)

    logger.info("Processing: %s", pdf_path.name)

    all_rows = []
    error_pages = []

    try:
        with pdfplumber.open(str(pdf_path)) as pdf:
            total_pages = len(pdf.pages)
            logger.info("  Pages: %d", total_pages)

            for page_num, page in enumerate(pdf.pages):
                if (page_num + 1) % 25 == 0 or page_num == 0:
                    logger.info(
                        "  Processing page %d/%d ...", page_num + 1, total_pages
                    )

                try:
                    page_rows = extract_page(page, page_num, logger)
                    all_rows.extend(page_rows)
                except Exception as exc:
                    error_pages.append((page_num + 1, str(exc)))
                    logger.error("  Page %d FAILED: %s", page_num + 1, exc)

    except Exception as exc:
        logger.error("Failed to open PDF '%s': %s", pdf_path, exc)
        return 0, 1

    # --- Write CSV ---
    output_headers = CSV_HEADERS + ["Page"]
    try:
        with open(str(csv_path), "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f, fieldnames=output_headers, extrasaction="ignore"
            )
            writer.writeheader()
            writer.writerows(all_rows)
        logger.info("  CSV: %s (%d records)", csv_path.name, len(all_rows))
    except Exception as exc:
        logger.error("  Failed to write CSV: %s", exc)

    # --- Write Excel (optional) ---
    if HAS_OPENPYXL:
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Schedule D Part 1"
            ws.append(output_headers)
            for row in all_rows:
                ws.append([row.get(h, "") for h in output_headers])
            # Auto-width columns
            for col_cells in ws.columns:
                max_len = 0
                col_letter = col_cells[0].column_letter
                for cell in col_cells[:50]:  # Sample first 50 rows
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                ws.column_dimensions[col_letter].width = min(max_len + 2, 30)
            wb.save(str(xlsx_path))
            logger.info("  Excel: %s", xlsx_path.name)
        except Exception as exc:
            logger.warning("  Excel write failed (CSV still saved): %s", exc)
    else:
        logger.info(
            "  (Install openpyxl for Excel output: pip install openpyxl)"
        )

    # --- Summary for this file ---
    if error_pages:
        logger.warning(
            "  Pages with errors: %s",
            ", ".join(str(p) for p, _ in error_pages),
        )

    return len(all_rows), len(error_pages)

# ---------------------------------------------------------------------------
# Interactive Mode
# ---------------------------------------------------------------------------

def try_file_dialog():
    """
    Attempt to open a native file dialog using tkinter.
    Returns the selected path, or None if unavailable/cancelled.
    """
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)

        path = filedialog.askopenfilename(
            title="Select Schedule D Part 1 PDF",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        root.destroy()
        return path if path else None
    except Exception:
        return None


def try_dir_dialog():
    """
    Attempt to open a native directory dialog using tkinter.
    Returns the selected path, or None if unavailable/cancelled.
    """
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)

        path = filedialog.askdirectory(title="Select Output Directory")
        root.destroy()
        return path if path else None
    except Exception:
        return None


def interactive_mode():
    """Run the extractor in interactive mode with prompts."""
    print()
    print("=" * 60)
    print("  Schedule D Part 1 Extractor  v{}".format(VERSION))
    print("=" * 60)
    print()

    # --- Get input path ---
    print("Select input (PDF file or directory of PDFs):")
    print("  [1] Browse for a PDF file")
    print("  [2] Browse for a directory of PDFs")
    print("  [3] Type/paste the path manually")
    print()

    choice = input("Your choice (1/2/3): ").strip()

    input_path = None
    if choice == "1":
        input_path = try_file_dialog()
        if not input_path:
            print("No file selected. Please type the path:")
            input_path = input("  PDF path: ").strip().strip('"').strip("'")
    elif choice == "2":
        input_path = try_dir_dialog()
        if not input_path:
            print("No directory selected. Please type the path:")
            input_path = input("  Directory path: ").strip().strip('"').strip("'")
    else:
        input_path = input("  Path to PDF or directory: ").strip().strip('"').strip("'")

    if not input_path:
        print("ERROR: No input provided. Exiting.")
        sys.exit(1)

    input_path = Path(input_path)
    if not input_path.exists():
        print("ERROR: Path does not exist: {}".format(input_path))
        sys.exit(1)

    # --- Get output directory ---
    print()
    default_output = str(Path.cwd() / "output")
    print("Output directory (press Enter for default: {})".format(default_output))
    output_str = input("  Output dir: ").strip().strip('"').strip("'")
    output_dir = Path(output_str) if output_str else Path(default_output)

    return input_path, output_dir

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    """Entry point — handles both CLI and interactive modes."""
    start_time = time.time()

    # --- Parse arguments ---
    if len(sys.argv) >= 2:
        # CLI mode
        input_path = Path(sys.argv[1])
        output_dir = Path(sys.argv[2]) if len(sys.argv) >= 3 else Path.cwd() / "output"
    else:
        # Interactive mode
        input_path, output_dir = interactive_mode()

    output_dir.mkdir(parents=True, exist_ok=True)
    logger = setup_logging(output_dir)

    logger.info("Schedule D Part 1 Extractor v%s", VERSION)
    logger.info("Input:  %s", input_path)
    logger.info("Output: %s", output_dir)
    logger.info("")

    # --- Validate input ---
    if not input_path.exists():
        logger.error("ERROR: Input path does not exist: %s", input_path)
        sys.exit(1)

    # --- Determine files to process ---
    pdf_files = []
    if input_path.is_file():
        if input_path.suffix.lower() != ".pdf":
            logger.error("ERROR: Input file is not a PDF: %s", input_path)
            sys.exit(1)
        pdf_files = [input_path]
    elif input_path.is_dir():
        pdf_files = sorted(input_path.glob("*.pdf"))
        if not pdf_files:
            # Also check case-insensitive
            pdf_files = sorted(
                p for p in input_path.iterdir()
                if p.suffix.lower() == ".pdf"
            )
        if not pdf_files:
            logger.error("ERROR: No PDF files found in: %s", input_path)
            sys.exit(1)
        logger.info("Found %d PDF file(s) in directory", len(pdf_files))
    else:
        logger.error("ERROR: Input is neither a file nor a directory: %s", input_path)
        sys.exit(1)

    # --- Process each PDF ---
    total_records = 0
    total_errors = 0
    results = []

    for pdf_path in pdf_files:
        records, errors = process_pdf(pdf_path, output_dir, logger)
        total_records += records
        total_errors += errors
        results.append((pdf_path.name, records, errors))

    elapsed = time.time() - start_time

    # --- Final Summary ---
    logger.info("")
    logger.info("=" * 60)
    logger.info("  EXTRACTION SUMMARY")
    logger.info("=" * 60)
    logger.info("  Files processed:     %d", len(pdf_files))
    logger.info("  Total bond records:  %d", total_records)
    logger.info("  Total page errors:   %d", total_errors)
    logger.info("  Time elapsed:        %.1f seconds", elapsed)
    logger.info("  Output directory:    %s", output_dir)
    logger.info("=" * 60)

    if len(pdf_files) > 1:
        logger.info("")
        logger.info("Per-file breakdown:")
        for name, records, errors in results:
            status = "OK" if errors == 0 else "({} page errors)".format(errors)
            logger.info("  %-50s  %5d records  %s", name, records, status)

    logger.info("")
    logger.info("Done! Output files are in: %s", output_dir)

    return 0 if total_errors == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
