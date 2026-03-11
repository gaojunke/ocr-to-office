---
name: ocr-to-office
description: OCR images, screenshots, and scanned documents into editable Word and Excel files. Use when a user wants to convert a JPG/PNG/WebP scan, photo, table screenshot, statement, form, or report image into `.docx` and/or `.xlsx`, especially for Chinese tabular documents that need to stay editable.
---

# Ocr To Office

## Overview

Use the bundled Python script to extract text with RapidOCR and export editable `.docx` and `.xlsx` files.
Prefer `--mode table` or `--mode auto` for tables, bills, forms, and settlement sheets. Prefer `--mode text` for letters, notices, and paragraph-heavy scans.

## Quick Start

Run the script directly:

```bash
python "C:/Users/hebei/Desktop/新建文件夹 (5)/ocr-to-office/scripts/ocr_to_office.py" image.jpg --mode auto --json
python "C:/Users/hebei/Desktop/新建文件夹 (5)/ocr-to-office/scripts/ocr_to_office.py" table.png --mode table --title "OCR Result"
python "C:/Users/hebei/Desktop/新建文件夹 (5)/ocr-to-office/scripts/ocr_to_office.py" notice.jpg --mode text --no-xlsx
```

Arguments:

- `image`: source image path.
- `--mode auto|table|text`: OCR layout mode. Start with `auto`.
- `--title`: optional title written into the exported files.
- `--out-dir`: output directory.
- `--stem`: override output filename stem.
- `--json`: also write raw OCR coordinates to `*.ocr.json`.
- `--no-docx` or `--no-xlsx`: export only one format.

## Workflow

1. Inspect the image first.
2. Decide whether the layout is mostly text or mostly table.
3. Run `scripts/ocr_to_office.py`.
4. Open the generated `.docx` and `.xlsx` and spot-check headers, totals, dates, and merged-looking cells.
5. If the table alignment is off, rerun with `--mode table` and manually patch the exported file instead of trying to perfect OCR from scratch.

## Mode Selection

- Use `auto` for most cases.
- Use `table` when the image is a spreadsheet, invoice, statement, settlement sheet, roster, or multi-column form.
- Use `text` when the image is paragraph-heavy and Excel only needs a one-line-per-row text dump.

## Output Notes

- `docx` output is meant to be editable, not pixel-perfect.
- `xlsx` output preserves OCR row order and approximate columns. Complex merged cells usually need minor cleanup.
- `*.ocr.json` is the debugging artifact to inspect when rows or columns are assigned incorrectly.
- This script expects `rapidocr_onnxruntime`, `python-docx`, and `openpyxl` to be available in the local Python environment.

## Script

- `scripts/ocr_to_office.py`: OCR an image and export editable `.docx` and `.xlsx` files.
