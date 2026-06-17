"""
exporter.py — Export the flat comparison DataFrame to a styled Excel file.
"""
import io
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# Human-readable header labels for the Excel output
COLUMN_LABELS = {
    "supplier": "Supplier / 供应商",
    "location": "Location / 地址",
    "url_1688": "1688 Link",
    "product_zh": "Product (ZH)",
    "product_en": "Product (EN)",
    "size": "Size / 尺寸",
    "color_zh": "Color (ZH)",
    "color_en": "Color (EN)",
    "material_zh": "Material (ZH)",
    "material_en": "Material (EN)",
    "moq": "MOQ",
    "price": "Price ¥",
    "price_raw": "Price (raw)",
    "conditions_zh": "Conditions/Tiers (ZH)",
    "conditions_en": "Conditions/Tiers (EN)",
    "box_spec_zh": "Box Spec (ZH)",
    "box_spec_en": "Box Spec (EN)",
    "notes_zh": "Notes (ZH)",
    "notes_en": "Notes (EN)",
    "inner_packaging_zh": "Inner Packaging (ZH)",
    "inner_packaging_en": "Inner Packaging (EN)",
    "outer_box_zh": "Outer Box (ZH)",
    "outer_box_en": "Outer Box (EN)",
    "supplier_notes_zh": "Supplier Notes (ZH)",
    "supplier_notes_en": "Supplier Notes (EN)",
    "amazon_experience_zh": "Amazon Exp. (ZH)",
    "amazon_experience_en": "Amazon Exp. (EN)",
    "maker_or_trader_zh": "Maker/Trader (ZH)",
    "maker_or_trader_en": "Maker/Trader (EN)",
    "sample_fee_zh": "Sample Fee (ZH)",
    "sample_fee_en": "Sample Fee (EN)",
    "sample_lead_time_zh": "Sample Lead Time (ZH)",
    "sample_lead_time_en": "Sample Lead Time (EN)",
    "delivery_time_zh": "Delivery Time (ZH)",
    "delivery_time_en": "Delivery Time (EN)",
    "can_label_zh": "Can Label (ZH)",
    "can_label_en": "Can Label (EN)",
    "uncertain_fields": "Uncertain Fields",
    "extraction_error": "Extraction Error",
}

# Approximate column widths (characters)
COLUMN_WIDTHS = {
    "supplier": 30,
    "location": 20,
    "url_1688": 50,
    "product_zh": 25, "product_en": 25,
    "size": 20,
    "color_zh": 20, "color_en": 20,
    "material_zh": 18, "material_en": 18,
    "moq": 15,
    "price": 10,
    "price_raw": 25,
    "conditions_zh": 40, "conditions_en": 40,
    "box_spec_zh": 30, "box_spec_en": 30,
    "notes_zh": 35, "notes_en": 35,
    "inner_packaging_zh": 25, "inner_packaging_en": 25,
    "outer_box_zh": 25, "outer_box_en": 25,
    "supplier_notes_zh": 40, "supplier_notes_en": 40,
    "amazon_experience_zh": 18, "amazon_experience_en": 18,
    "maker_or_trader_zh": 15, "maker_or_trader_en": 15,
    "sample_fee_zh": 20, "sample_fee_en": 20,
    "sample_lead_time_zh": 20, "sample_lead_time_en": 20,
    "delivery_time_zh": 18, "delivery_time_en": 18,
    "can_label_zh": 12, "can_label_en": 12,
    "uncertain_fields": 30,
    "extraction_error": 30,
}

HEADER_FILL = PatternFill("solid", fgColor="2C3E50")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
CHECK_FILL = PatternFill("solid", fgColor="FFF3CD")  # soft amber for needs_check rows
THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(bottom=THIN)


def export_to_excel(df: pd.DataFrame) -> bytes:
    """
    Convert the comparison DataFrame to a styled Excel workbook.
    Returns raw bytes suitable for st.download_button or file write.
    """
    buf = io.BytesIO()

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        # Rename columns to human-readable labels
        export_df = df.copy()
        export_df = export_df.rename(columns=COLUMN_LABELS)
        export_df.to_excel(writer, index=False, sheet_name="Comparison")

        ws = writer.sheets["Comparison"]

        # Style header row
        for cell in ws[1]:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(wrap_text=True, vertical="center")

        # Freeze top row
        ws.freeze_panes = "A2"

        # Apply column widths and row styles
        col_keys = list(df.columns)
        for col_idx, col_key in enumerate(col_keys, start=1):
            col_letter = get_column_letter(col_idx)
            width = COLUMN_WIDTHS.get(col_key, 18)
            ws.column_dimensions[col_letter].width = width

        # Style data rows: wrap text on long columns, highlight needs_check
        needs_check_col = col_keys.index("uncertain_fields") + 1 if "uncertain_fields" in col_keys else None
        wrap_cols = {col_keys.index(c) + 1 for c in [
            "conditions_zh", "conditions_en", "notes_zh", "notes_en",
            "supplier_notes_zh", "supplier_notes_en", "color_zh", "color_en",
        ] if c in col_keys}

        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            # Determine if this row needs a check highlight
            flag = False
            if needs_check_col:
                val = ws.cell(row=row_idx, column=needs_check_col).value
                flag = bool(val and str(val).strip())

            for cell in row:
                cell.alignment = Alignment(
                    wrap_text=(cell.column in wrap_cols),
                    vertical="top",
                )
                cell.border = BORDER
                if flag:
                    cell.fill = CHECK_FILL

        # Auto row height hint (openpyxl doesn't auto-calculate; set a reasonable default)
        for row_idx in range(2, ws.max_row + 1):
            ws.row_dimensions[row_idx].height = 45

    return buf.getvalue()


# ── CLI test ──────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import os
    from anthropic import Anthropic
    from processor import build_dataframe

    sample_dir = os.path.join(os.path.dirname(__file__), "sample_files")
    paths = sys.argv[1:] if len(sys.argv) > 1 else [
        os.path.join(sample_dir, "可调节悬挂花盆.xls"),
    ]

    from secrets_reader import get_api_key
    api_key = get_api_key()
    if not api_key:
        print("ERROR: Set ANTHROPIC_API_KEY env var or fill in .streamlit/secrets.toml")
        sys.exit(1)

    client = Anthropic(api_key=api_key)
    all_dfs = []

    for path in paths:
        fname = os.path.basename(path)
        print(f"Processing: {fname}")
        with open(path, "rb") as f:
            data = f.read()
        df = build_dataframe(data, fname, client)
        all_dfs.append(df)

    if all_dfs:
        combined = pd.concat(all_dfs, ignore_index=True)
        out_path = os.path.join(os.path.dirname(__file__), "comparison_output.xlsx")
        with open(out_path, "wb") as f:
            f.write(export_to_excel(combined))
        print(f"\nSaved {len(combined)} rows to {out_path}")
