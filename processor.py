"""
processor.py — Explode Claude's structured JSON into a flat list of rows,
then combine all sheets from a workbook into a single pandas DataFrame.
"""
import re
import sys
import pandas as pd
from pathlib import Path
from anthropic import Anthropic

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

_STEM_CLEANUP_RE = re.compile(
    r'[\s_\-]*(供应商报价单|供应商报价|供应商|报价单|报价)[\s_\-]*$'
)

def _clean_stem(stem: str) -> str:
    return _STEM_CLEANUP_RE.sub('', stem).strip()

from parser import load_sheets, load_sheet_images
from claude_extractor import extract_sheet

# All columns in the final DataFrame (both zh and en stored)
COLUMNS = [
    "source_file",
    "supplier",
    "location",
    "url_1688",
    "product_zh", "product_en",         # overall product description from supplier notes
    "size",
    "color_zh", "color_en",
    "material_zh", "material_en",
    "moq",
    "price",                             # numeric float, sortable
    "price_raw",
    "conditions_zh", "conditions_en",
    "box_spec_zh", "box_spec_en",
    "notes_zh", "notes_en",
    "inner_packaging_zh", "inner_packaging_en",
    "outer_box_zh", "outer_box_en",
    "supplier_notes_zh", "supplier_notes_en",  # general supplier-level notes
    "amazon_experience_zh", "amazon_experience_en",
    "maker_or_trader_zh", "maker_or_trader_en",
    "sample_fee_zh", "sample_fee_en",
    "sample_lead_time_zh", "sample_lead_time_en",
    "delivery_time_zh", "delivery_time_en",
    "can_label_zh", "can_label_en",
    "uncertain_fields",
    "extraction_error",
    "photo_bytes",
]


def _safe_float(val) -> float | None:
    if val is None:
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def explode_product(
    product: dict,
    supplier_info: dict,
    qa: dict,
    sheet_name: str,
    photo=None,
) -> list[dict]:
    """
    Turn one Claude product dict into one or more flat row dicts.

    If size_price_variants is non-empty, emit one row per variant.
    Otherwise emit one row.
    """
    base = {
        "supplier": supplier_info.get("name") or sheet_name,
        "location": supplier_info.get("address", ""),
        "url_1688": supplier_info.get("url_1688", ""),
        "product_zh": supplier_info.get("product_name_zh", ""),
        "product_en": supplier_info.get("product_name_en", ""),
        "color_zh": product.get("color_zh", ""),
        "color_en": product.get("color_en", ""),
        "material_zh": product.get("material_zh", ""),
        "material_en": product.get("material_en", ""),
        "moq": product.get("moq", ""),
        "price_raw": product.get("price_raw", ""),
        "box_spec_zh": product.get("box_spec_zh", ""),
        "box_spec_en": product.get("box_spec_en", ""),
        "notes_zh": product.get("notes_zh", ""),
        "notes_en": product.get("notes_en", ""),
        "inner_packaging_zh": supplier_info.get("inner_packaging_zh", ""),
        "inner_packaging_en": supplier_info.get("inner_packaging_en", ""),
        "outer_box_zh": supplier_info.get("outer_box_zh", ""),
        "outer_box_en": supplier_info.get("outer_box_en", ""),
        "supplier_notes_zh": supplier_info.get("notes_zh", ""),
        "supplier_notes_en": supplier_info.get("notes_en", ""),
        "amazon_experience_zh": qa.get("amazon_experience_zh", ""),
        "amazon_experience_en": qa.get("amazon_experience_en", ""),
        "maker_or_trader_zh": qa.get("maker_or_trader_zh", ""),
        "maker_or_trader_en": qa.get("maker_or_trader_en", ""),
        "sample_fee_zh": qa.get("sample_fee_zh", ""),
        "sample_fee_en": qa.get("sample_fee_en", ""),
        "sample_lead_time_zh": qa.get("sample_lead_time_zh", ""),
        "sample_lead_time_en": qa.get("sample_lead_time_en", ""),
        "delivery_time_zh": qa.get("delivery_time_zh", ""),
        "delivery_time_en": qa.get("delivery_time_en", ""),
        "can_label_zh": qa.get("can_label_zh", ""),
        "can_label_en": qa.get("can_label_en", ""),
        "uncertain_fields": ", ".join(product.get("uncertain_fields") or []),
        "extraction_error": "",
        "photo_bytes": photo,
    }

    variants = product.get("size_price_variants", [])

    if variants:
        rows = []
        for v in variants:
            row = dict(base)
            row["size"] = v.get("size", "")
            row["price"] = _safe_float(v.get("price"))
            row["conditions_zh"] = v.get("conditions_zh", "")
            row["conditions_en"] = v.get("conditions_en", "")
            rows.append(row)
        return rows
    else:
        base["size"] = product.get("size", "")
        base["price"] = _safe_float(product.get("price"))
        base["conditions_zh"] = product.get("conditions_zh", "")
        base["conditions_en"] = product.get("conditions_en", "")
        return [base]


def build_dataframe(
    file_bytes: bytes,
    filename: str,
    client: Anthropic,
) -> pd.DataFrame:
    """
    Full pipeline: load workbook → extract each sheet via Claude → explode → DataFrame.
    """
    sheets = load_sheets(file_bytes, filename)
    filename_stem = _clean_stem(Path(filename).stem)
    sheet_images = load_sheet_images(file_bytes, filename)
    all_rows = []

    for sheet_name, raw_rows in sheets.items():
        print(f"  Extracting sheet: {sheet_name}")
        result = extract_sheet(raw_rows, sheet_name, client)

        if "error" in result:
            all_rows.append({
                "source_file": filename_stem,
                "supplier": sheet_name,
                "extraction_error": result["error"],
                "uncertain_fields": "extraction error",
                **{c: "" for c in COLUMNS if c not in ("source_file", "supplier", "extraction_error", "uncertain_fields", "photo_bytes")},
                "photo_bytes": None,
            })
            continue

        supplier_info = result.get("supplier_info", {})
        qa = result.get("qa", {})
        products = result.get("products", [])
        images_for_sheet = sheet_images.get(sheet_name, [])

        for prod_idx, product in enumerate(products):
            photo = images_for_sheet[prod_idx] if prod_idx < len(images_for_sheet) else None
            for row in explode_product(product, supplier_info, qa, sheet_name, photo=photo):
                row["source_file"] = filename_stem
                all_rows.append(row)

    if not all_rows:
        return pd.DataFrame(columns=COLUMNS)

    df = pd.DataFrame(all_rows, columns=COLUMNS)
    # Ensure price is numeric
    df["price"] = pd.to_numeric(df["price"], errors="coerce")
    return df


# ── CLI test ──────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import os
    import json

    # Default: process all sample files
    sample_dir = os.path.join(os.path.dirname(__file__), "sample_files")
    paths = sys.argv[1:] if len(sys.argv) > 1 else [
        os.path.join(sample_dir, f)
        for f in os.listdir(sample_dir)
        if f.endswith((".xlsx", ".xls"))
    ]

    from secrets_reader import get_api_key
    api_key = get_api_key()
    if not api_key:
        print("ERROR: Set ANTHROPIC_API_KEY env var or fill in .streamlit/secrets.toml")
        sys.exit(1)

    client = Anthropic(api_key=api_key)

    for path in paths:
        fname = os.path.basename(path)
        print(f"\n{'='*60}")
        print(f"Processing: {fname}")
        with open(path, "rb") as f:
            data = f.read()
        df = build_dataframe(data, fname, client)
        print(f"  → {len(df)} rows, {(df['uncertain_fields'].str.strip() != '').sum()} need check")
        print(df[["supplier", "size", "price", "conditions_zh"]].to_string(index=False))
