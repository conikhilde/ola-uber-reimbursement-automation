# 🚗 OLA/Uber Travel Reimbursement Automation

Automates the monthly pain of corporate cab reimbursement — rename scattered invoice screenshots and UPI payment proofs into a structured naming convention, then generate a ready-to-submit `Summary.xlsx` mapping every ride to its payment.

Built for Indian corporate employees who commute via OLA/Uber and pay via PhonePe/GPay.

---

## The Problem

Every month, you're left with:
- 60–80 OLA app screenshots (PNG) and Uber PDF receipts with random filenames like `WhatsApp Image 2026-02-25 at 12.05.58 PM.jpeg` or `Receipt_28Jan2026_105130.pdf`
- 60–80 PhonePe/GPay payment screenshots with similarly random names
- Hours of manual work to match each ride to its UPI payment and fill an expense report

This tool handles all of it automatically using **OCR + PDF text extraction + Excel generation**.

---

## What It Does

### Step 1 — Rename Invoice Files
Scans your `Invoices/` folder and renames files to a standard format:

| Invoice type | Naming format | Example |
|---|---|---|
| OLA app screenshot (PNG/JPG) | `CRN{number}_{DDMMYY}.png` | `CRN10411553335_300126.jpeg` |
| Uber PDF receipt | `{LicensePlate}_{DDMMYY}.pdf` | `KA02AD0073_020226.pdf` |

Files already in the correct format are skipped automatically.

### Step 2 — Rename Payment Files
Scans your `UPI_Payments/` folder and renames each PhonePe/GPay screenshot to:

```
{UTR}_{DDMMYY}.jpeg    →    052152658938_130126.jpeg
```

### Step 3 — Generate Summary.xlsx
Produces a formatted Excel file with:

| Invoice Date | Invoice Filename | Invoice Amount (₹) | Payment File Name |
|---|---|---|---|
| 15 Oct 2025 | CRN9958628215_151025.png | ₹380.00 | 017787099414_151025.png |
| 16 Jan 2026 | KA51AL8969_160126.pdf | ₹412.00 | 749573463916_160126.jpeg |

- Invoices with no matching payment are highlighted **red**
- Auto-totals the full month's spend
- Matching logic: date-first, then closest-amount (handles slight overpayments)

---

## Folder Structure

Your reimbursement folder should look like this **before** running:

```
OLA_Commute/
├── Invoices/
│   ├── WhatsApp Image 2026-02-25 at 12.05.58 PM.jpeg   ← will be renamed
│   ├── Receipt_28Jan2026_105130.pdf                      ← will be renamed
│   └── CRN9958628215_151025.png                          ← already named, skipped
└── UPI_Payments/
    ├── WhatsApp Image 2026-02-25 at 11.41.17 AM.jpeg   ← will be renamed
    └── 017787099414_151025.png                           ← already named, skipped
```

After running, `Summary.xlsx` is created in `OLA_Commute/`.

---

## Installation

### Prerequisites

- Python 3.8+
- [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) installed on your system
  - macOS: `brew install tesseract`
  - Ubuntu/Debian: `sudo apt install tesseract-ocr`
  - Windows: [installer here](https://github.com/UB-Mannheim/tesseract/wiki)

### Install Python dependencies

```bash
pip install -r requirements.txt
```

---

## Usage

### Run all three steps

```bash
# Step 1: Rename invoices
python scripts/rename_invoices.py "/path/to/OLA_Commute/Invoices"

# Step 2: Rename payments
python scripts/rename_payments.py "/path/to/OLA_Commute/UPI_Payments"

# Step 3: Generate summary
python scripts/create_summary.py "/path/to/OLA_Commute"
```

### Or run just the summary (if files are already renamed)

```bash
python scripts/create_summary.py "/path/to/OLA_Commute"
```

---

## Claude Cowork Plugin

If you use [Claude Cowork](https://claude.ai), you can install `travel-reimbursement.skill` directly — then just tell Claude:

> "Process this month's reimbursement folder"

Claude will run the full workflow automatically, handle OCR failures by reading files visually, and ask you before overwriting any existing Summary.xlsx.

**To install:** Open Claude Cowork → Plugins → Install from file → select `travel-reimbursement.skill`

---

## Technical Details

| Component | Library | Used for |
|---|---|---|
| PDF text extraction | `pdfplumber` | Uber receipts — extracts license plate, date, fare |
| Image OCR | `pytesseract` + `Pillow` | OLA screenshots and PhonePe payment images |
| Excel generation | `openpyxl` | Formatted Summary.xlsx with formulas and styling |

### OCR Handling

The ₹ rupee symbol is notoriously difficult for OCR engines — it often renders as `%`, `&`, `CY)`, or `7`. The scripts use a multi-pattern regex approach to handle these artifacts and validate amounts against a plausible fare range (₹50–₹2000).

### Matching Algorithm

Invoices and payments are matched greedily:
1. Group by date (from filename `DDMMYY` suffix)
2. Within the same date, pair by closest amount
3. Unmatched invoices get an empty payment cell, highlighted red

---

## Limitations

- Designed for **Indian** UPI payments (PhonePe, GPay) and **OLA/Uber** ride receipts
- OCR accuracy depends on image quality — very blurry screenshots may require manual renaming
- Currently handles up to ~2 rides/day (single-day edge cases with 3+ rides may need manual review)

---

## Contributing

PRs welcome! Especially interested in:
- Support for other cab apps (Rapido, Namma Yatri)
- Support for other UPI apps (Paytm, BHIM)
- A simple GUI wrapper

---

## License

MIT License — free to use, modify, and distribute.
