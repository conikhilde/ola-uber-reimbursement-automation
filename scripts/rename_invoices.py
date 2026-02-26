#!/usr/bin/env python3
"""
Rename invoice files in the Invoices folder to standardized names.

OLA screenshots (PNG/JPEG): Extract CRN number + date -> CRN{number}_{DDMMYY}.ext
Uber PDFs:                   Extract License Plate + date -> {LicensePlate}_{DDMMYY}.ext
Already-named files:         Skip (already match CRN*.* or license plate pattern)

Usage: python rename_invoices.py <invoices_folder>
"""

import os
import re
import sys
import pdfplumber
import pytesseract
from PIL import Image

# Patterns to detect already-renamed files (skip these)
ALREADY_RENAMED_PATTERNS = [
    re.compile(r'^CRN\d+_\d{6}\.\w+$', re.IGNORECASE),          # CRN10012345_151025.png
    re.compile(r'^[A-Z]{2}\d{2}[A-Z]{1,2}\d{4}_\d{6}\.\w+$'),  # KA01AB1234_150125.pdf
    re.compile(r'^\d{12}_\d{6}\.\w+$'),                           # UTR format (payments)
]

def is_already_renamed(filename):
    for pat in ALREADY_RENAMED_PATTERNS:
        if pat.match(filename):
            return True
    return False


def extract_from_pdf(filepath):
    """Extract license plate + date from Uber PDF invoice."""
    try:
        with pdfplumber.open(filepath) as pdf:
            text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    except Exception as e:
        return None, None, f"PDF read error: {e}"

    # Extract license plate (format: KA01AB1234 or similar state code patterns)
    plate_match = re.search(r'\b([A-Z]{2}\d{2}[A-Z]{1,2}\d{4})\b', text)
    plate = plate_match.group(1) if plate_match else None

    # Extract date — try multiple formats
    date_str = None
    # "15 Oct 2025", "Oct 15, 2025", "15-10-2025", "2025-10-15", etc.
    month_names = {
        'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
        'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
        'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12'
    }

    # Pattern: "15 Oct 2025" or "Oct 15, 2025"
    m = re.search(r'(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+(\d{4})', text, re.IGNORECASE)
    if m:
        day = m.group(1).zfill(2)
        mon = month_names[m.group(2)[:3].lower()]
        yr = m.group(3)[2:]
        date_str = f"{day}{mon}{yr}"
    else:
        m = re.search(r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+(\d{1,2}),?\s+(\d{4})', text, re.IGNORECASE)
        if m:
            mon = month_names[m.group(1)[:3].lower()]
            day = m.group(2).zfill(2)
            yr = m.group(3)[2:]
            date_str = f"{day}{mon}{yr}"
        else:
            # Try DD/MM/YYYY or DD-MM-YYYY
            m = re.search(r'(\d{2})[/\-](\d{2})[/\-](\d{4})', text)
            if m:
                date_str = f"{m.group(1)}{m.group(2)}{m.group(3)[2:]}"

    if not plate:
        return None, None, f"No license plate found in PDF. Text snippet: {text[:300]}"
    if not date_str:
        return plate, None, f"No date found for plate {plate}. Text snippet: {text[:300]}"

    return plate, date_str, None


def extract_from_image(filepath):
    """Extract CRN number + date from OLA app screenshot via OCR."""
    try:
        img = Image.open(filepath)
        # Try multiple PSM modes for best OCR
        for psm in [6, 3, 11]:
            text = pytesseract.image_to_string(img, config=f'--psm {psm}')
            crn = re.search(r'CRN\s*:?\s*(\d{10,15})', text, re.IGNORECASE)
            if crn:
                break
        else:
            crn = None
    except Exception as e:
        return None, None, f"Image read error: {e}"

    crn_num = crn.group(1) if crn else None

    # Extract date from image OCR text
    date_str = None
    month_names = {
        'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
        'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
        'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12'
    }

    m = re.search(r'(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+(\d{4})', text, re.IGNORECASE)
    if m:
        day = m.group(1).zfill(2)
        mon = month_names[m.group(2)[:3].lower()]
        yr = m.group(3)[2:]
        date_str = f"{day}{mon}{yr}"
    else:
        m = re.search(r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+(\d{1,2}),?\s+(\d{4})', text, re.IGNORECASE)
        if m:
            mon = month_names[m.group(1)[:3].lower()]
            day = m.group(2).zfill(2)
            yr = m.group(3)[2:]
            date_str = f"{day}{mon}{yr}"

    if not crn_num:
        return None, None, f"No CRN found in image OCR. Text snippet: {text[:300]}"
    if not date_str:
        return f"CRN{crn_num}", None, f"No date found for CRN{crn_num}. Text snippet: {text[:300]}"

    return f"CRN{crn_num}", date_str, None


def rename_invoices(folder):
    files = os.listdir(folder)
    renamed, skipped, failed = [], [], []

    for fname in sorted(files):
        if is_already_renamed(fname):
            skipped.append(fname)
            continue

        fpath = os.path.join(folder, fname)
        if not os.path.isfile(fpath):
            continue

        ext = os.path.splitext(fname)[1].lower()

        if ext == '.pdf':
            identifier, date_str, err = extract_from_pdf(fpath)
        elif ext in ('.png', '.jpg', '.jpeg', '.webp'):
            identifier, date_str, err = extract_from_image(fpath)
        else:
            skipped.append(fname)
            continue

        if err or not identifier or not date_str:
            print(f"  FAILED: {fname} — {err or 'missing identifier or date'}")
            failed.append((fname, err or "missing data"))
            continue

        new_name = f"{identifier}_{date_str}{ext}"
        new_path = os.path.join(folder, new_name)

        if os.path.exists(new_path) and new_path != fpath:
            print(f"  CONFLICT: {fname} -> {new_name} already exists, skipping")
            failed.append((fname, f"target {new_name} already exists"))
            continue

        os.rename(fpath, new_path)
        print(f"  RENAMED: {fname} -> {new_name}")
        renamed.append((fname, new_name))

    print(f"\nSummary: {len(renamed)} renamed, {len(skipped)} already correct, {len(failed)} failed")
    if failed:
        print("\nFailed files (need manual attention):")
        for fname, reason in failed:
            print(f"  {fname}: {reason}")
    return renamed, skipped, failed


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python rename_invoices.py <invoices_folder>")
        sys.exit(1)
    folder = sys.argv[1]
    if not os.path.isdir(folder):
        print(f"Error: {folder} is not a directory")
        sys.exit(1)
    rename_invoices(folder)
