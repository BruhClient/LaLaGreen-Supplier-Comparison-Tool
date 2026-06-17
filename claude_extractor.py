"""
claude_extractor.py — Send a raw supplier sheet to Claude and get back structured JSON.

Claude handles: Chinese text, finding the table header, untangling multi-size prices,
translating every text field to English, and flagging uncertain rows.
"""
import json
import os
from anthropic import Anthropic

SCHEMA_DESCRIPTION = """{
  "supplier_info": {
    "name": "string — company name (from sheet or label)",
    "address": "string",
    "url_1688": "string",
    "product_name_zh": "string — short canonical product category name, e.g. '三层货架', '悬挂花盆'. Use the most generic, standardized name for what is being quoted. Different suppliers may call the same product by different names — normalize to a concise, consistent category name so files about the same product can be grouped together.",
    "product_name_en": "string — short canonical English product category name, e.g. 'Three-tier shelf', 'Hanging planter'. Same normalization rule: be consistent across suppliers.",
    "inner_packaging_zh": "string",
    "inner_packaging_en": "string",
    "outer_box_zh": "string",
    "outer_box_en": "string",
    "notes_zh": "string — any general notes about this supplier",
    "notes_en": "string"
  },
  "qa": {
    "amazon_experience_zh": "string",
    "amazon_experience_en": "string",
    "maker_or_trader_zh": "string",
    "maker_or_trader_en": "string",
    "sample_fee_zh": "string — concise format: amount + refundability, e.g. '200元（可退还）', '免费', '200元（不退还）'",
    "sample_fee_en": "string — concise format: e.g. '¥200 (refundable)', 'Free', '¥200 (non-refundable)'",
    "sample_lead_time_zh": "string",
    "sample_lead_time_en": "string",
    "delivery_time_zh": "string",
    "delivery_time_en": "string",
    "can_label_zh": "string",
    "can_label_en": "string"
  },
  "products": [
    {
      "size": "string — dimension(s) as written, e.g. '70*27.5cm'",
      "color_zh": "string",
      "color_en": "string",
      "material_zh": "string",
      "material_en": "string",
      "moq": "string — numeric quantity only, e.g. '100', '200'. Strip all Chinese units/characters (so '200个起订' → '200', '300支' → '300'). Exception: if the value is '现货' (in stock/ready stock), keep it as-is.",
      "price": "number or null — the primary numeric price extracted; null if genuinely unclear",
      "price_raw": "string — exact original price text",
      "conditions_zh": "string — pricing conditions/tiers/notes (e.g. '不含运费', '大于30套49元')",
      "conditions_en": "string",
      "box_spec_zh": "string",
      "box_spec_en": "string",
      "notes_zh": "string — any per-product notes",
      "notes_en": "string",
      "uncertain_fields": "[string] — list of field names that are ambiguous or unclear, e.g. [\"price\", \"moq\"]. Empty list [] if everything is clear.",
      "size_price_variants": [
        {
          "size": "string — one specific size",
          "price": "number — the price for this size",
          "conditions_zh": "string — any condition specific to this size/price",
          "conditions_en": "string"
        }
      ]
    }
  ]
}"""

_SYSTEM_PROMPT = """You are a data extraction assistant for a Chinese supplier comparison tool.
You receive raw Excel cell data from a supplier's sheet and must extract it into clean, structured JSON.

Extraction rules:
1. The sheet has two zones side by side:
   - LEFT (cols 0-1): company info — name (公司名字), address (公司地址), 1688 link (公司网站), packaging, notes
   - RIGHT (cols 7-9): numbered Q&A block — 6 questions about Amazon experience, maker/trader type, sample fee, sample lead time, delivery time, and labeling capability
2. Find the product table header row — it contains '照片' in one of its cells. All rows BELOW that header are product rows.
3. For each product row extract: size (尺寸), color (颜色), material (材质), MOQ, price (价格), box spec (箱规), and any notes.
4. MULTI-SIZE PRICES — critical: some cells pack multiple sizes and prices together. Two patterns:
   - Labeled: "25cm-2元30cm-2.3元35cm-2.8元" → extract as size_price_variants list
   - Positional: size="27x15x9  37x15x9  45x15x9" and price="15  18  23" → split by whitespace alignment, match positionally, extract as size_price_variants list
   When size_price_variants is used, the top-level 'price' field should be null and 'size' should be empty.
5. CONDITIONS: any text in the price cell that isn't the number itself (e.g. "不含运费", "包含挂钩", "大于30套49元一套", "一条", "每束") goes into conditions_zh/en.
6. '现货' means 'in stock / ready stock' — leave it as-is in the moq field, do not treat it as a number.
7. Translate EVERY _zh text field into natural English for the corresponding _en field. Keep translations accurate and concise. All _en fields MUST contain English only — zero Chinese characters allowed in any _en field.
8. If any field is ambiguous, incomplete, or you're unsure: add that field's exact name to uncertain_fields (e.g. ["price", "moq"]). Leave it as [] if all fields are clear.
9. Do NOT invent data. If a field is missing or blank, return "".
10. Return ONLY valid JSON — no markdown, no explanation, no code fences.
11. For product_name_zh / product_name_en: use a SHORT, GENERIC category name (e.g. '三层货架', not '可定制北欧风三层实木货架'). Different suppliers may spell the same product differently — normalize to the most common, generic term so that files about the same product produce the same product_name.

Return JSON matching this schema:
""" + SCHEMA_DESCRIPTION

# Prompt-cached system block — static content sent once, re-used at ~10% cost for subsequent calls
CACHED_SYSTEM = [
    {
        "type": "text",
        "text": _SYSTEM_PROMPT,
        "cache_control": {"type": "ephemeral"},
    }
]

_MAX_CELL = 300  # truncate cells longer than this before sending to Claude


def _format_rows(rows: list[list]) -> str:
    """Format raw rows as a readable table for the prompt. Truncates long cells."""
    lines = []
    for i, row in enumerate(rows):
        if any(c for c in row):
            cells = "\t".join(
                str(c)[:_MAX_CELL] if c and len(str(c)) > _MAX_CELL else (str(c) if c else "")
                for c in row
            )
            lines.append(f"row{i}: {cells}")
    return "\n".join(lines)


def extract_sheet(
    raw_rows: list[list],
    sheet_name: str,
    client: Anthropic,
) -> dict:
    """
    Send raw sheet rows to Claude and return structured JSON dict.

    On parse failure, returns {"error": "...", "raw": response_text, "products": []}.
    """
    sheet_text = _format_rows(raw_rows)

    user_message = f"""Extract this Chinese supplier sheet into structured JSON.
Sheet name (= supplier name): {sheet_name}

Raw sheet data (tab-separated cells, row by row):
{sheet_text}"""

    try:
        response = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=4096,
            system=CACHED_SYSTEM,
            messages=[{"role": "user", "content": user_message}],
            extra_headers={"anthropic-beta": "prompt-caching-2024-07-31"},
        )
        text = response.content[0].text.strip()

        # Strip accidental markdown code fences if present
        if text.startswith("```"):
            lines = text.split("\n")
            # Remove first and last fence lines
            lines = [l for l in lines if not l.strip().startswith("```")]
            text = "\n".join(lines).strip()

        return json.loads(text)

    except json.JSONDecodeError as e:
        return {
            "error": f"JSON parse error: {e}",
            "raw": text if "text" in dir() else "",
            "supplier_info": {"name": sheet_name},
            "qa": {},
            "products": [],
        }
    except Exception as e:
        return {
            "error": str(e),
            "supplier_info": {"name": sheet_name},
            "qa": {},
            "products": [],
        }


# ── CLI test ──────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import os
    from parser import load_sheets

    path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(__file__),
        "sample_files", "可调节悬挂花盆.xls"
    )

    from secrets_reader import get_api_key
    api_key = get_api_key()
    if not api_key:
        print("ERROR: Set ANTHROPIC_API_KEY env var or fill in .streamlit/secrets.toml")
        sys.exit(1)

    client = Anthropic(api_key=api_key)

    with open(path, "rb") as f:
        data = f.read()

    sheets = load_sheets(data, os.path.basename(path))
    print(f"Processing {len(sheets)} supplier sheet(s) from {os.path.basename(path)}\n")

    # Test on first sheet only for quick verification
    sheet_name, rows = next(iter(sheets.items()))
    print(f"Testing sheet: {sheet_name}\n")
    result = extract_sheet(rows, sheet_name, client)
    print(json.dumps(result, ensure_ascii=False, indent=2))
