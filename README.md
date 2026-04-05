# FAISH — Financial Statement Extractor

Extracts IS, BS, CFS from Indian annual report PDFs into a clean Excel file.
Supports multi-year reconciliation, currency normalization, and sanity checks.

---

## Project Structure

```
faish/
├── main.py                    ← Entry point — run this
├── requirements.txt           ← Python dependencies
├── reports/                   ← PUT YOUR PDFs HERE
│   ├── Apollo_FY2024.pdf
│   ├── Apollo_FY2023.pdf
│   └── ...
├── output/                    ← Excel output goes here (auto-created)
└── tools/
    ├── page_finder.py         ← Finds correct pages locally (0 API calls)
    ├── extractor.py           ← Sends clean pages to LLM, extracts data
    ├── line_item_reconciler.py← Reconciles line items across years
    ├── excel_writer.py        ← Writes formatted Excel with sanity checks
    └── checkpoint.py         ← Saves progress so crashes don't lose work
```

---

## Step-by-Step Setup

### Step 1 — Clone / Download

**Option A: GitHub**
```bash
git clone https://github.com/YOUR_USERNAME/faish.git
cd faish
```

**Option B: Download ZIP from GitHub**
- Go to your repo → Code → Download ZIP
- Unzip it
- `cd faish`

---

### Step 2 — Python Setup

Make sure Python 3.10+ is installed:
```bash
python3 --version
```

Create a virtual environment (recommended):
```bash
python3 -m venv venv

# Mac/Linux:
source venv/bin/activate

# Windows:
venv\Scripts\activate
```

Install dependencies:
```bash
pip install -r requirements.txt
```

---

### Step 3 — API Key

**Option A: Gemini (free tier — recommended for testing)**
1. Go to https://aistudio.google.com/app/apikey
2. Create a free API key
3. Set it:
```bash
# Mac/Linux:
export GEMINI_API_KEY="AIzaSy..."

# Windows CMD:
set GEMINI_API_KEY=AIzaSy...

# Windows PowerShell:
$env:GEMINI_API_KEY="AIzaSy..."
```

**Option B: Claude (paid)**
```bash
export ANTHROPIC_API_KEY="sk-ant-..."
```

---

### Step 4 — Add PDFs

Create a `reports/` folder and add your annual report PDFs.
**Name them with the year in the filename:**
```
reports/
├── Apollo_FY2024.pdf
├── Apollo_FY2023.pdf
├── Apollo_FY2022.pdf
└── Apollo_FY2021.pdf
```

The year is auto-detected from the filename (looks for `20XX`).

---

### Step 5 — Run

```bash
# Auto-discover all PDFs in reports/ folder:
python main.py --company "Apollo Hospitals"

# Or specify PDFs explicitly:
python main.py --company "Apollo Hospitals" \
  --pdfs FY2024=reports/Apollo_FY2024.pdf \
         FY2023=reports/Apollo_FY2023.pdf

# Custom output path:
python main.py --company "Apollo Hospitals" --output output/Apollo.xlsx

# Force re-extract a specific year (e.g. if it failed last time):
python main.py --company "Apollo Hospitals" --rerun FY2023

# Start completely fresh (clear all saved progress):
python main.py --company "Apollo Hospitals" --fresh
```

Output file: `output/Apollo_Hospitals_Financials.xlsx`

---

## Output File Structure

```
Excel Tabs:
├── Consolidated Income Statement     ← All years, INR Cr normalized
├── Consolidated Balance Sheet        ← All years, INR Cr normalized
├── Consolidated Cash Flow Statement  ← All years, INR Cr normalized
├── Sanity Checks                     ← Green/Yellow/Red validation
│   ├── Assets = Equity + Liabilities
│   ├── CFO + CFI + CFF = Net Change in Cash
│   └── Opening + Net = Closing Cash
├── Raw_FY2024                        ← Verbatim extraction (for verification)
├── Raw_FY2023
└── Raw_FY2022
```

---

## Currency Handling

All values are automatically normalized to **INR Crores**.

| Reported in | Auto-converted? |
|---|---|
| INR Crores | ✓ (no change) |
| INR Millions | ✓ (÷ 10) |
| INR Lakhs | ✓ (÷ 100) |
| INR Thousands | ✓ (÷ 10,000) |

---

## Crash Recovery

Progress is saved after every PDF. If the run fails midway:
- Already-processed years are safe in `output/checkpoints/`
- Just re-run the same command — it skips completed years automatically

---

## Common Issues

**"Cannot locate consolidated financial statements"**
→ The PDF may be scanned (image-based). pdfplumber cannot read image PDFs.
→ Try opening the PDF and selecting text — if you can't, it's a scanned PDF.

**FY20XX column is all blank**
→ The PDF for that year may use a different filename format.
→ Check: does the filename contain the year? (e.g. `Apollo2024.pdf` ✓, `ApolloAR.pdf` ✗)

**Values look wrong / 10x too large**
→ Currency mismatch. Check the Raw_FXXX sheet — it shows the unit detected.
→ Open an issue with the company name and we'll add it to the detection list.
