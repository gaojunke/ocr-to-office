from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path
from statistics import median

from docx import Document
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from rapidocr_onnxruntime import RapidOCR


@dataclass
class OcrItem:
    text: str
    left: float
    top: float
    right: float
    bottom: float

    @property
    def cy(self) -> float:
        return (self.top + self.bottom) / 2

    @property
    def height(self) -> float:
        return self.bottom - self.top


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="OCR an image and export editable DOCX/XLSX files."
    )
    parser.add_argument("image", help="Path to the source image")
    parser.add_argument("--mode", choices=["auto", "text", "table"], default="auto")
    parser.add_argument("--title", help="Optional title for exported files")
    parser.add_argument("--out-dir", default=".", help="Output directory")
    parser.add_argument("--stem", help="Base output filename without extension")
    parser.add_argument("--no-docx", action="store_true", help="Skip DOCX export")
    parser.add_argument("--no-xlsx", action="store_true", help="Skip XLSX export")
    parser.add_argument("--json", action="store_true", help="Write OCR JSON output")
    return parser.parse_args()


def run_ocr(image_path: Path) -> list[OcrItem]:
    ocr = RapidOCR()
    result, _ = ocr(str(image_path))
    if not result:
        return []
    items: list[OcrItem] = []
    for box, text, _score in result:
        xs = [pt[0] for pt in box]
        ys = [pt[1] for pt in box]
        items.append(
            OcrItem(
                text=text.strip(),
                left=min(xs),
                top=min(ys),
                right=max(xs),
                bottom=max(ys),
            )
        )
    return [item for item in items if item.text]


def group_lines(items: list[OcrItem]) -> list[list[OcrItem]]:
    items = sorted(items, key=lambda item: (item.cy, item.left))
    if not items:
        return []
    tol = max(10, int(median(item.height for item in items) * 0.7))
    lines: list[list[OcrItem]] = []
    for item in items:
        if not lines:
            lines.append([item])
            continue
        line = lines[-1]
        line_y = sum(part.cy for part in line) / len(line)
        if abs(item.cy - line_y) <= tol:
            line.append(item)
        else:
            lines.append([item])
    for line in lines:
        line.sort(key=lambda item: item.left)
    return lines


def cluster_columns(lines: list[list[OcrItem]]) -> list[float]:
    xs = sorted(item.left for line in lines for item in line)
    if not xs:
        return []
    tol = 36
    cols: list[list[float]] = [[xs[0]]]
    for x in xs[1:]:
        if abs(x - sum(cols[-1]) / len(cols[-1])) <= tol:
            cols[-1].append(x)
        else:
            cols.append([x])
    return [sum(group) / len(group) for group in cols]


def is_probably_table(lines: list[list[OcrItem]]) -> bool:
    populated = [line for line in lines if len(line) >= 3]
    if len(populated) < 3:
        return False
    cols = cluster_columns(populated)
    return 3 <= len(cols) <= 12


def lines_to_text(lines: list[list[OcrItem]]) -> list[str]:
    return [" ".join(item.text for item in line) for line in lines]


def lines_to_grid(lines: list[list[OcrItem]]) -> list[list[str]]:
    cols = cluster_columns(lines)
    if not cols:
        return []
    grid: list[list[str]] = []
    for line in lines:
        row = [""] * len(cols)
        for item in line:
            idx = min(range(len(cols)), key=lambda i: abs(item.left - cols[i]))
            row[idx] = f"{row[idx]} {item.text}".strip() if row[idx] else item.text
        while row and row[-1] == "":
            row.pop()
        grid.append(row)
    width = max((len(row) for row in grid), default=0)
    return [row + [""] * (width - len(row)) for row in grid]


def export_docx_text(lines: list[str], path: Path, title: str | None) -> None:
    doc = Document()
    if title:
        p = doc.add_paragraph()
        run = p.add_run(title)
        run.bold = True
        run.font.name = "Arial"
        p.alignment = 1
    for line in lines:
        doc.add_paragraph(line)
    doc.save(path)


def export_docx_table(grid: list[list[str]], path: Path, title: str | None) -> None:
    doc = Document()
    if title:
        p = doc.add_paragraph()
        run = p.add_run(title)
        run.bold = True
        run.font.name = "Arial"
        p.alignment = 1
    rows = len(grid)
    cols = max((len(row) for row in grid), default=0)
    table = doc.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"
    for r, row in enumerate(grid):
        for c, value in enumerate(row):
            table.cell(r, c).text = value
    doc.save(path)


def export_xlsx_text(lines: list[str], path: Path, title: str | None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "OCR"
    row = 1
    if title:
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=14)
        row = 3
    for idx, line in enumerate(lines, start=row):
        ws.cell(row=idx, column=1, value=line)
        ws.cell(row=idx, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 80
    wb.save(path)


def export_xlsx_table(grid: list[list[str]], path: Path, title: str | None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "OCR"
    start_row = 1
    if title:
        end_col = max(1, max((len(row) for row in grid), default=1))
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=14)
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        start_row = 3
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    for r, row in enumerate(grid, start=start_row):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = border
            if r == start_row:
                cell.font = Font(bold=True)
                cell.fill = header_fill
    for col_idx in range(1, max((len(row) for row in grid), default=0) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 24
    wb.save(path)


def write_json(items: list[OcrItem], path: Path) -> None:
    data = [
        {
            "text": item.text,
            "left": item.left,
            "top": item.top,
            "right": item.right,
            "bottom": item.bottom,
        }
        for item in items
    ]
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    args = parse_args()
    image_path = Path(args.image).resolve()
    out_dir = Path(args.out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = args.stem or image_path.stem
    items = run_ocr(image_path)
    if not items:
        raise SystemExit("No OCR text detected.")

    lines = group_lines(items)
    mode = args.mode
    if mode == "auto":
        mode = "table" if is_probably_table(lines) else "text"

    title = args.title
    if mode == "table":
        grid = lines_to_grid(lines)
        if not args.no_docx:
            export_docx_table(grid, out_dir / f"{stem}.docx", title)
        if not args.no_xlsx:
            export_xlsx_table(grid, out_dir / f"{stem}.xlsx", title)
    else:
        text_lines = lines_to_text(lines)
        if not args.no_docx:
            export_docx_text(text_lines, out_dir / f"{stem}.docx", title)
        if not args.no_xlsx:
            export_xlsx_text(text_lines, out_dir / f"{stem}.xlsx", title)

    if args.json:
        write_json(items, out_dir / f"{stem}.ocr.json")

    print(
        json.dumps(
            {
                "mode": mode,
                "docx": None if args.no_docx else str(out_dir / f"{stem}.docx"),
                "xlsx": None if args.no_xlsx else str(out_dir / f"{stem}.xlsx"),
                "json": str(out_dir / f"{stem}.ocr.json") if args.json else None,
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
