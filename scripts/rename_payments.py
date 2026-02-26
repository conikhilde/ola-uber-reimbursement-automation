#!/usr/bin/env python3
"""
Rename UPI payment screenshot files to standardized names.

PhonePe/GPay screenshots: Extract UTR number + date -> {UTR}_{DDMMYY}.ext
Already-named files: Skip (already match 12-digit UTR pattern)

Usage: python rename_payments.py <payments_folder>
"""

import os
import re
import sys
import pytesseract
from PIL import Image

# Already-renamed: 12-digit UTR + 6-digit date
ALREADY_RENAMED = re.compile(r'^\d{12}_\d{6}\.\w+$')


def is_already_renamed(filename):
    return bool(ALREADY_RENAMED.match(filename))


def extract_from_payment_image(filepath):
    """Extract UTR number and date from PhonePe/GPay payment screenshot via OCR."""
    try:
        img = Image.open(filepath)
    except Exception as e:
        return None, None, f"Image read error: {e}"

    text = pytesseract.image_to_string(img, config='--psm 6')

    # Extract UTR (12-digit number, often labeled "UTR" or "Ref No" or "Transaction ID")
    utr = None
    # Look for explicit UTR label first
    m = re.search(r'(?:UTR|Ref(?:erence)?\.?\s*(?:No|#|ID)?)\s*[:\-]?\s*(\d{10,15})', text, re.IGNORECASE)
    if m:
        utr = m.group(1).zfill(12)[:12]
    else:
        # Look for standalone 12-digit number (typical UTR length)
        candidates = re.findall(r'\b(\d{12})\b', text)
        if candidates:
            utr = candidates[0]

    # Extract date
    date_str = None
    month_names = {
        'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
        'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
        'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12'
    }

    # "15 Oct 2025" or "Oct 15, 2025"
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

    if not utr:
        return None, None, f"No UTR found. OCR text snippet: {text[:300]}"
    if not date_str:
        return utr, None, f"No date found for UTR {utr}. OCR text snippet: {text[:300]}"

    return utr, date_str, None


def rename_payments(folder):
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
        if ext not in ('.png', '.jpg', '.jpeg', '.webp'):
            skipped.append(fname)
            continue

        utr, date_str, err = extract_from_payment_image(fpath)

        if err or not utr or not date_str:
            print(f"  FAILED: {fname} — {err or 'missing UTR or date'}")
            failed.append((fname, err or "missing data"))
            continue

        new_name = f"{utr}_{date_str}{ext}"
        new_path = os.path.join(folder, new_name)

        if os.path.exists(new_path) and new_path != fpath:
            print(f"  CONFLICT: {fname} -> {new_name} already exists")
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
        print("Usage: python rename_payments.py <payments_folder>")
        sys.exit(1)
    folder = sys.argv[1]
    if not os.path.isdir(folder):
        print(f"Error: {folder} is not a directory")
        sys.exit(1)
    rename_payments(folder)
