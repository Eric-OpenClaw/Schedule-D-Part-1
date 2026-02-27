# Schedule D Part 1 Extractor

Extracts bond data from **NAIC Schedule D Part 1** PDF filings into **CSV** and **Excel (.xlsx)** files.

Processes all pages of a Schedule D Part 1 PDF (typically 50–250+ pages) and outputs a structured table with all 22 standard columns. Supports batch processing of multiple PDFs at once.

## Performance

| PDF Size | Records | Time |
|----------|---------|------|
| 1 page   | ~45     | < 1 second |
| 251 pages | ~2,400 | ~3 minutes |

## Quick Start

### 1. Install Python

You need **Python 3.8 or higher**. Check your version:

```bash
python --version
```

If you don't have Python or it's too old:

- **Windows**: Download from [python.org/downloads](https://www.python.org/downloads/). During installation, **check "Add Python to PATH"**.
- **macOS**: `brew install python` or download from [python.org/downloads](https://www.python.org/downloads/)
- **Linux**: `sudo apt install python3 python3-venv python3-pip`

### 2. Clone This Repository

```bash
git clone https://github.com/Eric-OpenClaw/Schedule-D-Part-1.git
cd Schedule-D-Part-1
```

### 3. Create a Virtual Environment

**Windows (Command Prompt):**
```cmd
python -m venv .venv
.venv\Scripts\activate
```

**Windows (PowerShell):**
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

> **PowerShell note:** If you get an "execution policy" error, run:
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
> ```
> Then try again.

**macOS / Linux:**
```bash
python3 -m venv .venv
source .venv/bin/activate
```

You should see `(.venv)` at the beginning of your terminal prompt.

### 4. Install Dependencies

```bash
pip install -r requirements.txt
```

This installs only two lightweight packages:
- `pdfplumber` — PDF table extraction
- `openpyxl` — Excel file writing

### 5. Run the Extractor

#### Interactive Mode (Recommended)

Just run:

```bash
python extract_schedule_d.py
```

You'll be prompted to:
1. **Select your PDF** (file browser or type the path)
2. **Choose an output directory** (or press Enter for `./output/`)

#### Command Line Mode

For a single PDF:
```bash
python extract_schedule_d.py "C:\Users\Brett\Documents\Schedule D Part 1.pdf"
```

For a directory of PDFs:
```bash
python extract_schedule_d.py "C:\Users\Brett\Documents\schedule_d_pdfs\" "C:\Users\Brett\Documents\output\"
```

With custom output directory:
```bash
python extract_schedule_d.py "Schedule D Part 1.pdf" "./my_output/"
```

## Output

For each PDF processed, the script creates:

| File | Format | Description |
|------|--------|-------------|
| `<filename>.csv` | CSV | Comma-separated values, opens in Excel/Sheets |
| `<filename>.xlsx` | Excel | Native Excel workbook with auto-sized columns |
| `extraction.log` | Log | Detailed processing log for troubleshooting |

### Output Columns (22 Standard Schedule D Part 1 Columns)

| # | Column | Description |
|---|--------|-------------|
| 1 | `CUSIP` | CUSIP identification number |
| 2 | `Description` | Bond/security description |
| 3 | `Code` | Investment code |
| 4 | `Foreign` | Foreign indicator |
| 5 | `NAIC_Modifier_SVO_Symbol` | NAIC designation modifier / SVO bond char symbol |
| 6 | `NAIC_Designation` | NAIC designation (e.g., 1.A, 2.B) |
| 7 | `Actual_Cost` | Actual cost |
| 8 | `Rate_Fair_Value` | Rate used to obtain fair value |
| 9 | `Fair_Value` | Fair value |
| 10 | `Par_Value` | Par value |
| 11 | `Book_Adjusted_Carrying_Value` | Book/adjusted carrying value |
| 12 | `Unrealized_Valuation_Inc_Dec` | Unrealized valuation increase/(decrease) |
| 13 | `Change_Book_Value` | Change in book/adjusted carrying value |
| 14 | `Amortization_Accretion` | Current year's (amortization)/accretion |
| 15 | `Other_Impairment_Recognized` | Other-than-temporary impairment recognized |
| 16 | `Interest_Rate` | Interest rate |
| 17 | `Effective_Rate` | Effective rate |
| 18 | `When_Paid` | When paid (FA, MN, JD, N/A, etc.) |
| 19 | `Admitted_Due_Accrued` | Admitted amount due and accrued |
| 20 | `Amount_Received_During_Year` | Amount received during year |
| 21 | `Date_Acquired` | Date acquired |
| 22 | `Maturity_Date` | Stated contractual maturity date |
| — | `Page` | Source page number in the PDF |

## Batch Processing

To process multiple Schedule D PDFs at once, put them all in one directory:

```
my_pdfs/
├── Company_A_Schedule_D_Part1.pdf
├── Company_B_Schedule_D_Part1.pdf
└── Company_C_Schedule_D_Part1.pdf
```

Then run:
```bash
python extract_schedule_d.py my_pdfs/ output/
```

Each PDF will produce its own CSV and Excel file in the output directory.

## Troubleshooting

### "python is not recognized" (Windows)

Python isn't in your PATH. Either:
- Reinstall Python and check **"Add Python to PATH"**
- Or use the full path: `C:\Users\YourName\AppData\Local\Programs\Python\Python311\python.exe`

### "pip is not recognized"

Try `python -m pip install -r requirements.txt` instead.

### "No PDF files found"

- Check that your path is correct
- Make sure the file ends in `.pdf`
- On Windows, you may need to wrap the path in quotes if it has spaces

### Script extracts 0 records from a PDF

The PDF may not be a standard NAIC Schedule D Part 1 format. This tool is specifically designed for the standard Schedule D Part 1 table layout. Check the log file (`extraction.log`) in the output directory for details.

### Excel file not generated

Install the optional Excel dependency:
```bash
pip install openpyxl
```

## Deactivating the Virtual Environment

When you're done, deactivate the virtual environment:

```bash
deactivate
```

## Running Again Later

Each time you want to run the script after closing your terminal:

**Windows:**
```cmd
cd Schedule-D-Part-1
.venv\Scripts\activate
python extract_schedule_d.py
```

**macOS/Linux:**
```bash
cd Schedule-D-Part-1
source .venv/bin/activate
python extract_schedule_d.py
```

## License

MIT License — free to use, modify, and distribute.
