#!/usr/bin/env python3
"""
Create Summary.xlsx mapping OLA/Uber invoices to UPI payments.

Steps:
1. Scan Invoices/ folder — extract filename, date, and amount from each invoice
2. Scan UPI_Payments/ folder — read payment filenames and extract amounts
3. Match invoices to payments: date-first, then amount-proximity
4. Write Summary.xlsx with columns: Invoice Date, Invoice Filename, Invoice Amount (₹), Payment File Name

Usage: python create_summary.py <base_folder>
  where base_folder contains Invoices/ and UPI_Payments/ subfolders
  Output: <base_folder>/Summary.xlsx
"""

import os
import re
import sys
from datetime import datetime

import pdfplumber
import pytesseract
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────────────────────
# Amount extraction
# ─────────────────────────────────────────────────────────────────────────────

def _parse_amount(text):
    """Find the largest plausible ride fare in OCR/PDF text (₹50–₹2000)."""
    # Look for "Total Payable", "Total Amount", "Total" near a number
    for pattern in [
        r'Total\s+Payable[^\d]*?([\d,]+\.?\d*)',
        r'Total\s+Amount[^\d]*?([\d,]+\.?\d*)',
        r'Total[^\d\n]*?([\d,]+\.\d{2})',
        r'(?:₹|Rs\.?|INR)\s*([\d,]+\.?\d*)',
        r'(?:CY\)|%|&|7)\s*([\d]{3,4}[\.,]\d{2})',   # OCR artifacts for ₹
    ]:
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            raw = m.group(1).replace(',', '')
            try:
                val = float(raw)
                if 50 <= val <= 2000:
                    return val
            except ValueError:
                pass

    # Fallback: pick any 3–4 digit number with 2 decimal places
    candidates = re.findall(r'\b(\d{3,4}\.\d{2})\b', text)
    for c in candidates:
        val = float(c)
        if 50 <= val <= 2000:
            return val
    return None


def extract_invoice_amount(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext == '.pdf':
        try:
            with pdfplumber.open(filepath) as pdf:
                text = "\n".join(p.extract_text() or "" for p in pdf.pages)
            return _parse_amount(text)
        except Exception:
            return None
    elif ext in ('.png', '.jpg', '.jpeg', '.webp'):
        try:
            img = Image.open(filepath)
            for psm in [6, 3, 11]:
                text = pytesseract.image_to_string(img, config=f'--psm {psm}')
                amt = _parse_amount(text)
                if amt:
                    return amt
            return None
        except Exception:
            return None
    return None


def extract_payment_amount(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext not in ('.png', '.jpg', '.jpeg', '.webp'):
        return None
    try:
        img = Image.open(filepath)
        text = pytesseract.image_to_string(img, config='--psm 6')
        # Payment screenshots show "₹XXX" prominently
        for pattern in [
            r'(?:₹|Rs\.?|INR)\s*([\d,]+\.?\d*)',
            r'(?:CY\)|%|&|7)\s*([\d]{2,4})',
            r'\b([\d]{3,4})\b',
        ]:
            m = re.search(pattern, text)
            if m:
                raw = m.group(1).replace(',', '')
                try:
                    val = float(raw)
                    if 50 <= val <= 2000:
                        return val
                except ValueError:
                    pass
        return None
    except Exception:
        return None


# ─────────────────────────────────────────────────────────────────────────────
# Filename parsing
# ─────────────────────────────────────────────────────────────────────────────

def parse_date_from_filename(filename):
    """Extract date from DDMMYY suffix in filenames like CRN123_151025.png"""
    m = re.search(r'_(\d{6})\.', filename)
    if m:
        ddmmyy = m.group(1)
        dd, mm, yy = int(ddmmyy[:2]), int(ddmmyy[2:4]), int(ddmmyy[4:])
        return datetime(2000 + yy, mm, dd)
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Matching
# ─────────────────────────────────────────────────────────────────────────────

def match_invoices_to_payments(invoices, payments):
    """
    Greedy matching: for each invoice, find best payment on same date by amount proximity.
    invoices: list of (date, filename, amount)
    payments: list of (date, filename, amount)
    Returns: dict {invoice_filename: payment_filename or ""}
    """
    payment_pool = list(payments)  # mutable copy
    result = {}

    for inv_date, inv_file, inv_amount in sorted(invoices, key=lambda x: x[0]):
        same_day = [(d, f, a) for d, f, a in payment_pool if d == inv_date]

        if not same_day:
            result[inv_file] = ""
            continue

        # Pick closest amount
        best = min(same_day, key=lambda p: abs((p[2] or 0) - (inv_amount or 0)))
        result[inv_file] = best[1]
        payment_pool.remove(best)

    return result


# ─────────────────────────────────────────────────────────────────────────────
# Excel output
# ─────────────────────────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", start_color="1F4E79")
ALT_FILL    = PatternFill("solid", start_color="D6E4F0")
RED_FILL    = PatternFill("solid", start_color="FFD7D7")
THIN        = Side(style='thin', color='BBBBBB')
BORDER      = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
COL_WIDTHS  = [14, 45, 22, 45]


def write_summary(output_path, rows, invoice_to_payment):
    """
    rows: list of (date_obj, invoice_filename, amount)
    invoice_to_payment: dict {invoice_filename: payment_filename}
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"

    headers = ["Invoice Date", "Invoice Filename", "Invoice Amount (₹)", "Payment File Name"]
    for col, (h, w) in enumerate(zip(headers, COL_WIDTHS), start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    for r_idx, (date_obj, inv_file, amount) in enumerate(rows, start=2):
        payment_file = invoice_to_payment.get(inv_file, "")
        is_unmatched = not payment_file

        row_data = [
            date_obj.strftime("%d %b %Y") if date_obj else "",
            inv_file,
            amount,
            payment_file,
        ]
        fill = RED_FILL if is_unmatched else (ALT_FILL if r_idx % 2 == 0 else PatternFill())

        for col, val in enumerate(row_data, start=1):
            cell = ws.cell(row=r_idx, column=col, value=val)
            cell.font = Font(name="Arial", size=10)
            cell.border = BORDER
            cell.fill = fill
            if col == 1:
                cell.alignment = Alignment(horizontal="center")
            elif col == 3:
                cell.number_format = '₹#,##0.00'
                cell.alignment = Alignment(horizontal="right")

    # Total row
    total_row = len(rows) + 2
    ws.cell(row=total_row, column=2, value="TOTAL").font = Font(bold=True, name="Arial")
    total_cell = ws.cell(row=total_row, column=3, value=f"=SUM(C2:C{total_row-1})")
    total_cell.font = Font(bold=True, name="Arial")
    total_cell.number_format = '₹#,##0.00'
    total_cell.alignment = Alignment(horizontal="right")
    total_cell.fill = PatternFill("solid", start_color="E2EFDA")
    total_cell.border = BORDER

    wb.save(output_path)
    print(f"Saved: {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────

def create_summary(base_folder):
    inv_folder = os.path.join(base_folder, "Invoices")
    pay_folder = os.path.join(base_folder, "UPI_Payments")
    output_path = os.path.join(base_folder, "Summary.xlsx")

    if not os.path.isdir(inv_folder):
        print(f"Error: Invoices folder not found at {inv_folder}")
        sys.exit(1)
    if not os.path.isdir(pay_folder):
        print(f"Error: UPI_Payments folder not found at {pay_folder}")
        sys.exit(1)

    # ── Read invoices ──────────────────────────────────────────────────────────
    print("Reading invoices...")
    invoice_data = []  # (date, filename, amount)
    for fname in sorted(os.listdir(inv_folder)):
        fpath = os.path.join(inv_folder, fname)
        if not os.path.isfile(fpath):
            continue
        ext = os.path.splitext(fname)[1].lower()
        if ext not in ('.pdf', '.png', '.jpg', '.jpeg', '.webp'):
            continue

        date_obj = parse_date_from_filename(fname)
        amount = extract_invoice_amount(fpath)
        invoice_data.append((date_obj, fname, amount))
        status = f"₹{amount:.2f}" if amount else "NO AMOUNT"
        print(f"  {fname}: date={date_obj.strftime('%d%m%y') if date_obj else 'N/A'}, {status}")

    invoice_data.sort(key=lambda x: x[0] or datetime.min)

    # ── Read payments ──────────────────────────────────────────────────────────
    print("\nReading payments...")
    payment_data = []  # (date, filename, amount)
    for fname in sorted(os.listdir(pay_folder)):
        fpath = os.path.join(pay_folder, fname)
        if not os.path.isfile(fpath):
            continue
        ext = os.path.splitext(fname)[1].lower()
        if ext not in ('.png', '.jpg', '.jpeg', '.webp'):
            continue

        date_obj = parse_date_from_filename(fname)
        amount = extract_payment_amount(fpath)
        payment_data.append((date_obj, fname, amount))
        status = f"₹{amount:.2f}" if amount else "NO AMOUNT"
        print(f"  {fname}: date={date_obj.strftime('%d%m%y') if date_obj else 'N/A'}, {status}")

    # ── Match ──────────────────────────────────────────────────────────────────
    print("\nMatching invoices to payments...")
    mapping = match_invoices_to_payments(invoice_data, payment_data)
    unmatched = [inv for inv, pay in mapping.items() if not pay]
    print(f"  Matched: {len(mapping) - len(unmatched)}/{len(mapping)}")
    if unmatched:
        print(f"  Unmatched invoices (highlighted red in output):")
        for inv in unmatched:
            print(f"    {inv}")

    # ── Write Excel ────────────────────────────────────────────────────────────
    print("\nWriting Summary.xlsx...")
    write_summary(output_path, invoice_data, mapping)
    print(f"\nDone! Summary saved to: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python create_summary.py <base_folder>")
        sys.exit(1)
    create_summary(sys.argv[1])
