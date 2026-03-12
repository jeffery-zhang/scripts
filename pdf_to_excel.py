#!/usr/bin/env python3
import os
import sys
from pathlib import Path

try:
    from openpyxl import Workbook
except ImportError:
    sys.stderr.write("Missing dependency: openpyxl. Install with `pip install openpyxl`\n")
    sys.exit(1)


def main():
    # Current directory
    cwd = Path.cwd()
    pdf_files = sorted([p.name for p in cwd.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"])

    # Sort by name ascending ("从小到大")
    pdf_files.sort()

    wb = Workbook()
    ws = wb.active
    ws.title = "PDF Files"

    # Write all filenames into the first column
    for idx, name in enumerate(pdf_files, start=1):
        ws.cell(row=idx, column=1, value=name)

    out_path = cwd / "pdf_filenames.xlsx"
    wb.save(out_path)
    print(f"Wrote {len(pdf_files)} filenames to {out_path}")


if __name__ == "__main__":
    main()
