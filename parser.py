"""
parser.py — Load a supplier workbook and return raw cell rows per supplier sheet.

Handles both .xls (xlrd) and .xlsx (openpyxl). Strips =DISPIMG(...) cells.
Skips sheets that don't follow the supplier template (no 公司名字：).
"""
import io
from typing import Union


def _is_dispimg(val) -> bool:
    return isinstance(val, str) and val.strip().startswith("=DISPIMG(")


def _clean_cell(val) -> str:
    if val is None:
        return ""
    if _is_dispimg(val):
        return ""
    if isinstance(val, float) and val == int(val):
        return str(int(val))
    return str(val).strip()


def _is_supplier_sheet(rows: list[list]) -> bool:
    """Return True if the first 5 rows contain 公司名字： in col 0."""
    for row in rows[:5]:
        if row and "公司名字" in str(row[0]):
            return True
    return False


def _load_xlsx(file_bytes: bytes) -> dict[str, list[list]]:
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheets = {}
    for name in wb.sheetnames:
        ws = wb[name]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append([_clean_cell(c) for c in row])
        sheets[name] = rows
    return sheets


def _load_xls(file_bytes: bytes) -> dict[str, list[list]]:
    import xlrd
    wb = xlrd.open_workbook(file_contents=file_bytes)
    sheets = {}
    for name in wb.sheet_names():
        ws = wb.sheet_by_name(name)
        rows = []
        for r in range(ws.nrows):
            row = []
            for c in range(ws.ncols):
                val = ws.cell_value(r, c)
                row.append(_clean_cell(val))
            rows.append(row)
        sheets[name] = rows
    return sheets


def load_sheet_images(file_bytes: bytes, filename: str) -> dict[str, list]:
    """
    Extract embedded images from each supplier sheet, sorted by anchor row.
    Returns {sheet_name: [img_bytes_or_None, ...]}. .xls returns {}.
    """
    if filename.lower().endswith(".xls"):
        return {}
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    result = {}
    for name in wb.sheetnames:
        ws = wb[name]
        imgs = []
        for img in sorted(
            ws._images,
            key=lambda i: getattr(getattr(i.anchor, "_from", None), "row", 999),
        ):
            try:
                data = img._data()
                imgs.append(bytes(data) if data else None)
            except Exception:
                imgs.append(None)
        result[name] = imgs
    return result


def load_sheets(file_bytes: bytes, filename: str) -> dict[str, list[list]]:
    """
    Load a workbook and return supplier sheets only.

    Returns:
        {sheet_name: [[cell_str, ...], ...]} — only non-empty rows, DISPIMG stripped.
    """
    if filename.lower().endswith(".xls"):
        all_sheets = _load_xls(file_bytes)
    else:
        all_sheets = _load_xlsx(file_bytes)

    supplier_sheets = {}
    for name, rows in all_sheets.items():
        # Drop fully-empty rows
        nonempty = [r for r in rows if any(c for c in r)]
        if _is_supplier_sheet(nonempty):
            supplier_sheets[name] = nonempty

    return supplier_sheets


# ── CLI test ──────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import os

    path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(__file__),
        "sample_files", "可调节悬挂花盆.xls"
    )

    with open(path, "rb") as f:
        data = f.read()

    sheets = load_sheets(data, os.path.basename(path))
    print(f"Supplier sheets found: {list(sheets.keys())}\n")
    for name, rows in sheets.items():
        print(f"{'='*60}")
        print(f"Sheet: {name}  ({len(rows)} non-empty rows)")
        print(f"{'='*60}")
        for i, row in enumerate(rows):
            print(f"  row{i}: {row}")
        print()
