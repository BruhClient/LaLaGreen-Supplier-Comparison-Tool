"""
app.py — Two-phase Streamlit UI with sidebar control panel.
Phase 1: Upload workbooks via sidebar, press Process.
Phase 2: Analytics — top recommendation cards, inline tabs, per-tab selectbox.
Secrets: .streamlit/secrets.toml (anthropic_api_key, app_password)
"""
import base64
import streamlit as st
import pandas as pd
from anthropic import Anthropic

from processor import build_dataframe
from exporter import export_to_excel

# ── UI strings ────────────────────────────────────────────────────────────────

STRINGS = {
    "zh": {
        "title": "供应商比较工具",
        "lang_toggle": "Switch to English",
        "password_label": "请输入密码",
        "password_button": "进入",
        "password_error": "密码错误",
        # Upload phase
        "upload_label": "上传供应商工作簿（可多选）",
        "upload_help": "支持 .xlsx 和 .xls，每个文件代表一家公司的报价单",
        "process_btn": "处理 {n} 个文件",
        "process_no_files": "请先上传文件",
        "processing": "正在处理 {name}… ({i}/{n})",
        "processing_status": "正在处理文件…",
        "processing_done": "处理完成",
        "welcome_title": "欢迎使用供应商比较工具",
        "welcome_body": "上传各供应商发来的报价 Excel 文件。\n每个文件对应一家公司，可包含一个或多个 Sheet，Claude 将自动读取，无需整理格式。",
        # Analytics phase
        "start_over": "重新上传",
        "view_products": "按产品筛选",
        "view_suppliers": "按供应商筛选",
        "no_rows": "未提取到产品数据，请检查文件格式。",
        "needs_check_note": "⚠️ 标注行数据不确定，请人工核查",
        "download": "下载 Excel",
        "download_filename": "供应商对比.xlsx",
        # Slicers
        "filter_products": "选择产品",
        "filter_suppliers": "选择供应商",
        # Recommendation section
        "best_reco_header": "最优供应商推荐",
        "best_reco_go_with": "推荐：**{supplier}** — ¥{price:.2f}（MOQ: {moq}）",
        "best_reco_runnerup": "次优：{supplier} — ¥{price:.2f}（+{pct:.0f}%）",
        "best_reco_sole": "唯一有报价的供应商",
        # Recommendation section details
        "best_reco_details": "MOQ: {moq} · 交期: {delivery} · 样本: {sample}",
        # Price analysis
        "price_summary": "价格汇总",
        "col_min_price": "最低价",
        "col_price_range": "价格区间",
        "col_vs_cheapest": "vs 最低价",
        "badge_cheapest": "最低价",
        "supplier_rank": "第 {rank}/{total} 便宜  (+{pct:.0f}% vs 最低价)",
        # Comparison table
        "comparison_header": "供应商对比",
        "attr_col": "属性",
        # Column labels
        "col_supplier": "供应商",
        "col_size": "尺寸",
        "col_price": "价格 (¥)",
        "col_price_raw": "价格原文",
        "col_moq": "MOQ",
        "col_conditions": "条件/阶梯",
        "col_color": "颜色",
        "col_material": "材质",
        "col_box_spec": "箱规",
        "col_notes": "备注",
        "col_1688": "1688 链接",
        # Supplier info labels
        "info_location": "地址",
        "info_amazon": "亚马逊经验",
        "info_maker": "生产商/贸易商",
        "info_sample_fee": "样本费",
        "info_sample_lead": "样本交期",
        "info_delivery": "交货时间",
        "info_label": "可贴标",
        "info_notes": "供应商备注",
        "no_photo": "无图片",
        "variants": "{n} 个款式",
        "col_photo": "图片",
    },
    "en": {
        "title": "Supplier Comparison Tool",
        "lang_toggle": "切换到中文",
        "password_label": "Enter password",
        "password_button": "Enter",
        "password_error": "Incorrect password",
        # Upload phase
        "upload_label": "Upload supplier workbooks (multiple allowed)",
        "upload_help": "Supports .xlsx and .xls — each file is one company's quotation",
        "process_btn": "Process {n} file(s)",
        "process_no_files": "Upload files first",
        "processing": "Processing {name}… ({i}/{n})",
        "processing_status": "Processing files…",
        "processing_done": "Done",
        "welcome_title": "Supplier Comparison Tool",
        "welcome_body": "Upload each supplier's Excel quotation file.\nEach file is from one company and can contain one or more sheets — Claude will read them automatically, no matter how the data is laid out.",
        # Analytics phase
        "start_over": "Start Over",
        "view_products": "Filter by Products",
        "view_suppliers": "Filter by Supplier",
        "no_rows": "No product rows extracted. Check the file format.",
        "needs_check_note": "⚠️ Flagged rows have uncertain data — please review manually",
        "download": "Download Excel",
        "download_filename": "supplier_comparison.xlsx",
        # Slicers
        "filter_products": "Select product",
        "filter_suppliers": "Select supplier",
        # Recommendation section
        "best_reco_header": "Best Supplier Recommendations",
        "best_reco_go_with": "Go with: **{supplier}** — ¥{price:.2f} (MOQ: {moq})",
        "best_reco_runnerup": "Runner-up: {supplier} — ¥{price:.2f} (+{pct:.0f}%)",
        "best_reco_sole": "Only supplier with pricing data",
        # Recommendation section details
        "best_reco_details": "MOQ: {moq} · Lead: {delivery} · Sample: {sample}",
        # Price analysis
        "price_summary": "Price Summary",
        "col_min_price": "Min Price",
        "col_price_range": "Price Range",
        "col_vs_cheapest": "vs Cheapest",
        "badge_cheapest": "Best Price",
        "supplier_rank": "#{rank} of {total} suppliers  (+{pct:.0f}% vs cheapest)",
        # Comparison table
        "comparison_header": "Supplier Comparison",
        "attr_col": "Attribute",
        # Column labels
        "col_supplier": "Supplier",
        "col_size": "Size",
        "col_price": "Price (¥)",
        "col_price_raw": "Price (raw)",
        "col_moq": "MOQ",
        "col_conditions": "Conditions/Tiers",
        "col_color": "Color",
        "col_material": "Material",
        "col_box_spec": "Box Spec",
        "col_notes": "Notes",
        "col_1688": "1688 Link",
        # Supplier info labels
        "info_location": "Location",
        "info_amazon": "Amazon Exp.",
        "info_maker": "Maker/Trader",
        "info_sample_fee": "Sample Fee",
        "info_sample_lead": "Sample Lead Time",
        "info_delivery": "Delivery Time",
        "info_label": "Can Label",
        "info_notes": "Supplier Notes",
        "no_photo": "No photo",
        "variants": "{n} variants",
        "col_photo": "Photo",
    },
}

PRODUCT_TAB_COLUMNS_NO_SUPPLIER = [
    ("col_photo",      "photo_uri",       "photo_uri"),
    ("col_size",       "size",            "size"),
    ("col_price",      "price",           "price"),
    ("col_price_raw",  "price_raw",       "price_raw"),
    ("col_moq",        "moq",             "moq"),
    ("col_conditions", "conditions_zh",   "conditions_en"),
    ("col_color",      "color_zh",        "color_en"),
    ("col_material",   "material_zh",     "material_en"),
    ("col_box_spec",   "box_spec_zh",     "box_spec_en"),
    ("col_notes",      "notes_zh",        "notes_en"),
]

SUPPLIER_PRODUCT_COLUMNS = [
    ("col_photo",      "photo_uri",       "photo_uri"),
    ("col_supplier",   "supplier",        "supplier"),
    ("col_size",       "size",            "size"),
    ("col_price",      "price",           "price"),
    ("col_price_raw",  "price_raw",       "price_raw"),
    ("col_moq",        "moq",             "moq"),
    ("col_conditions", "conditions_zh",   "conditions_en"),
    ("col_box_spec",   "box_spec_zh",     "box_spec_en"),
    ("col_notes",      "notes_zh",        "notes_en"),
]


def _bytes_to_data_uri(b) -> str | None:
    if not b:
        return None
    raw = bytes(b)
    mime = "image/png" if raw[:4] == b'\x89PNG' else "image/jpeg"
    return f"data:{mime};base64,{base64.b64encode(raw).decode()}"


def _field_is_uncertain(field: str, uncertain_str: str) -> bool:
    if not uncertain_str or not str(uncertain_str).strip():
        return False
    def _base(f):
        return f.removesuffix("_zh").removesuffix("_en")
    parts = [u.strip() for u in str(uncertain_str).split(",")]
    if field == "price_raw":
        bases = {_base(u) for u in parts}
        return "price" in bases or "price_raw" in bases
    b = _base(field)
    return any(_base(u) == b for u in parts)


_SKIP_MARKER = {"photo_uri", "price", "supplier"}
_XIANHUO_LABEL = {"zh": "现货（无最低起订）", "en": "In stock (no MOQ)"}


def _build_display(df: pd.DataFrame, col_defs: list, lang: str, s: dict) -> pd.DataFrame:
    result = {}
    uncertain_col = df["uncertain_fields"].tolist() if "uncertain_fields" in df.columns else None
    for label_key, zh_field, en_field in col_defs:
        field = zh_field if lang == "zh" else en_field
        label = s[label_key]
        if field not in df.columns:
            result[label] = [""] * len(df)
            continue
        values = df[field].tolist()
        if field == "moq":
            values = [_XIANHUO_LABEL[lang] if str(v).strip() == "现货" else v for v in values]
        if uncertain_col and field not in _SKIP_MARKER:
            values = [
                f"{v} ⚠️" if (_field_is_uncertain(field, u) and v is not None and str(v).strip())
                else v
                for v, u in zip(values, uncertain_col)
            ]
        result[label] = values
    return pd.DataFrame(result)


def _get_client() -> Anthropic:
    return Anthropic(api_key=st.secrets["anthropic_api_key"])


# ── Page config ───────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Supplier Comparison",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
.block-container {padding-top: 2rem; padding-bottom: 10rem;}
div[data-testid="stDataFrame"] {border: 1px solid #e0e0e0; border-radius: 6px;}
</style>
""", unsafe_allow_html=True)

# ── Password gate ─────────────────────────────────────────────────────────────

if not st.session_state.get("authenticated"):
    st.markdown("## Supplier Comparison Tool / 供应商比较工具")
    pwd = st.text_input("Password / 密码", type="password", key="pwd_input")
    if st.button("Enter / 进入"):
        if pwd == st.secrets["app_password"]:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("Incorrect password / 密码错误")
    st.stop()

# ── Session state init ────────────────────────────────────────────────────────

if "lang" not in st.session_state:
    st.session_state.lang = "zh"
if "phase" not in st.session_state:
    st.session_state.phase = "upload"

lang = st.session_state.lang
s = STRINGS[lang]

# ══════════════════════════════════════════════════════════════════════════════
# MAIN AREA — UPLOAD PHASE
# ══════════════════════════════════════════════════════════════════════════════

if st.session_state.phase == "upload":
    c_title, c_lang = st.columns([5, 1])
    with c_title:
        st.markdown(f"## {s['welcome_title']}")
    with c_lang:
        if st.button(s["lang_toggle"], key="lang_btn", use_container_width=True):
            st.session_state.lang = "en" if lang == "zh" else "zh"
            st.rerun()

    _, center, _ = st.columns([1, 2, 1])
    with center:
        uploaded_files = st.file_uploader(
            s["upload_label"],
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            help=s["upload_help"],
        )
        st.caption(s["upload_help"])
        n = len(uploaded_files) if uploaded_files else 0
        process_label = s["process_btn"].format(n=n) if n else s["process_no_files"]
        if st.button(
            process_label,
            disabled=(n == 0),
            type="primary",
            key="process_btn",
            use_container_width=True,
        ):
            seen = set()
            deduped = []
            for f in uploaded_files:
                if f.name not in seen:
                    seen.add(f.name)
                    deduped.append((f.name, f.read()))
            st.session_state.pending_files = deduped
            st.session_state.phase = "processing"
            st.rerun()
    st.stop()

# ══════════════════════════════════════════════════════════════════════════════
# MAIN AREA — PROCESSING PHASE
# ══════════════════════════════════════════════════════════════════════════════

if st.session_state.phase == "processing":
    pending = st.session_state.get("pending_files", [])
    client = _get_client()
    all_dfs = []

    with st.status(s["processing_status"], expanded=True) as status:
        for i, (name, data) in enumerate(pending):
            st.write(s["processing"].format(name=name, i=i + 1, n=len(pending)))
            df_part = build_dataframe(data, name, client)
            all_dfs.append(df_part)
        status.update(label=s["processing_done"], state="complete")

    combined = pd.concat(all_dfs, ignore_index=True) if all_dfs else pd.DataFrame()
    st.session_state.df = combined
    st.session_state.pop("pending_files", None)
    st.session_state.phase = "analytics"
    st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# MAIN AREA — ANALYTICS PHASE
# ══════════════════════════════════════════════════════════════════════════════

df: pd.DataFrame = st.session_state.get("df", pd.DataFrame()).copy()

if df.empty:
    st.warning(s["no_rows"])
    st.stop()

lang_sfx = "_zh" if lang == "zh" else "_en"

# Canonical product key: use Claude-extracted name if available, else fallback to filename
_prod_col = f"product{lang_sfx}"
if _prod_col in df.columns and "source_file" in df.columns:
    df["_prod_key"] = df[_prod_col].where(
        df[_prod_col].fillna("").str.strip() != "",
        df["source_file"],
    )
else:
    df["_prod_key"] = df.get("source_file", pd.Series(dtype=str))

all_products = sorted(df["_prod_key"].dropna().unique().tolist())
all_suppliers = sorted(df["supplier"].dropna().unique().tolist()) if "supplier" in df.columns else []

# ── Analytics top bar ─────────────────────────────────────────────────────────

c_atitle, _, c_dl, c_reset, c_lang = st.columns([3, 2, 1, 1, 1])
with c_atitle:
    st.markdown(f"### {s['title']}")
with c_dl:
    st.download_button(
        label=s["download"],
        data=export_to_excel(df),
        file_name=s["download_filename"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_top",
        use_container_width=True,
    )
with c_reset:
    if st.button(s["start_over"], key="reset_btn", use_container_width=True):
        st.session_state.phase = "upload"
        st.session_state.pop("df", None)
        st.rerun()
with c_lang:
    if st.button(s["lang_toggle"], key="lang_btn", use_container_width=True):
        st.session_state.lang = "en" if lang == "zh" else "zh"
        st.rerun()

st.divider()

# ── Recommendation section ────────────────────────────────────────────────────

st.markdown(f"### {s['best_reco_header']}")

COLS_PER_ROW = 3
if all_products:
    card_cols = st.columns(min(len(all_products), COLS_PER_ROW))
    for i, prod in enumerate(all_products):
        prod_df = df[df["_prod_key"] == prod]
        sup_mins = prod_df.groupby("supplier")["price"].min().dropna().sort_values()
        with card_cols[i % COLS_PER_ROW]:
            with st.container(border=True):
                st.markdown(f"**{prod}**")
                if sup_mins.empty:
                    st.caption("—")
                else:
                    best_sup = sup_mins.index[0]
                    best_price = float(sup_mins.iloc[0])
                    best_moq_series = prod_df[prod_df["supplier"] == best_sup]["moq"]
                    best_moq = best_moq_series.iloc[0] if not best_moq_series.empty else "—"
                    st.markdown(s["best_reco_go_with"].format(
                        supplier=best_sup, price=best_price, moq=best_moq or "—"
                    ))
                    best_row = prod_df[prod_df["supplier"] == best_sup].iloc[0]
                    delivery = best_row.get(f"delivery_time{lang_sfx}") or "—"
                    sample = best_row.get(f"sample_fee{lang_sfx}") or "—"
                    st.caption(s["best_reco_details"].format(moq=best_moq or "—", delivery=delivery, sample=sample))
                    notes = best_row.get(f"supplier_notes{lang_sfx}") or ""
                    if notes:
                        st.caption(f"📝 {notes}")
                    if len(sup_mins) > 1:
                        runner_sup = sup_mins.index[1]
                        runner_price = float(sup_mins.iloc[1])
                        pct = (runner_price / best_price - 1) * 100
                        st.caption(s["best_reco_runnerup"].format(
                            supplier=runner_sup, price=runner_price, pct=pct
                        ))
                    else:
                        st.caption(s["best_reco_sole"])

st.divider()

# ── Inline tabs ───────────────────────────────────────────────────────────────

tab_products, tab_suppliers = st.tabs([s["view_products"], s["view_suppliers"]])

# ── Products tab ──────────────────────────────────────────────────────────────

with tab_products:
    if not all_products:
        st.warning(s["no_rows"])
    else:
        sel_product = st.selectbox(s["filter_products"], all_products, key="slicer_products")
        filtered = df[df["_prod_key"] == sel_product].copy()
        filtered["photo_uri"] = filtered["photo_bytes"].apply(_bytes_to_data_uri)

        # Per-supplier price stats
        sup_stats = {}
        for _sup, _grp in filtered.groupby("supplier"):
            _prices = _grp["price"].dropna()
            sup_stats[_sup] = {
                "min": float(_prices.min()) if not _prices.empty else None,
                "max": float(_prices.max()) if not _prices.empty else None,
                "moq": _grp["moq"].iloc[0] if not _grp.empty else "",
            }
        _valid_mins = [v["min"] for v in sup_stats.values() if v["min"] is not None]
        overall_min = min(_valid_mins) if _valid_mins else None

        # Metric cards per supplier
        sorted_sups = sorted(sup_stats.items(), key=lambda x: (x[1]["min"] is None, x[1]["min"]))
        if sorted_sups:
            metric_cols = st.columns(min(len(sorted_sups), 4))
            for i, (sup, stats) in enumerate(sorted_sups):
                with metric_cols[i % len(metric_cols)]:
                    if stats["min"] is not None:
                        if overall_min and stats["min"] == overall_min:
                            delta = None
                        elif overall_min and overall_min > 0:
                            delta = f"+{(stats['min'] / overall_min - 1) * 100:.0f}%"
                        else:
                            delta = None
                        st.metric(label=sup, value=f"¥{stats['min']:.2f}", delta=delta, delta_color="inverse")
                    else:
                        st.metric(label=sup, value="—")

        # Multi-attribute comparison table (suppliers as columns, attributes as rows)
        if sup_stats:
            st.markdown(f"#### {s['comparison_header']}")
            suppliers_sorted = sorted(filtered["supplier"].dropna().unique().tolist())

            def _sup_val(grp, field):
                v = grp[field].iloc[0] if field in grp.columns and not grp.empty else ""
                return str(v) if v else "—"

            attr_rows = [
                (s["col_min_price"],    lambda g: f"¥{g['price'].min():.2f}" if not g["price"].dropna().empty else "—"),
                (s["col_moq"],          lambda g: str(g["moq"].iloc[0]) if not g.empty and g["moq"].iloc[0] else "—"),
                (s["info_delivery"],    lambda g: _sup_val(g, f"delivery_time{lang_sfx}")),
                (s["info_sample_fee"],  lambda g: _sup_val(g, f"sample_fee{lang_sfx}")),
                (s["info_sample_lead"], lambda g: _sup_val(g, f"sample_lead_time{lang_sfx}")),
                (s["info_maker"],       lambda g: _sup_val(g, f"maker_or_trader{lang_sfx}")),
                (s["info_label"],       lambda g: _sup_val(g, f"can_label{lang_sfx}")),
                (s["info_notes"],       lambda g: _sup_val(g, f"supplier_notes{lang_sfx}")[:80]),
            ]

            cmp_rows = []
            for attr_label, extractor in attr_rows:
                row = {s["attr_col"]: attr_label}
                for sup in suppliers_sorted:
                    grp = filtered[filtered["supplier"] == sup]
                    row[sup] = extractor(grp)
                cmp_rows.append(row)

            st.dataframe(pd.DataFrame(cmp_rows), use_container_width=True, hide_index=True)
            st.divider()

        # Expanders per supplier
        groups = list(filtered.groupby("supplier", sort=True))
        expand_all = len(groups) <= 3
        for supplier_name, group in groups:
            group = group.sort_values("price", ascending=True, na_position="last")
            _min_p = sup_stats.get(supplier_name, {}).get("min")
            _is_cheapest = _min_p is not None and overall_min is not None and _min_p == overall_min
            _prefix = "🏆 " if _is_cheapest else ""
            _price_hint = f" — ¥{_min_p:.2f}" if _min_p is not None else ""
            label = f"{_prefix}{supplier_name}{_price_hint}  ({len(group)} {'行' if lang == 'zh' else 'rows'})"
            with st.expander(label, expanded=expand_all):
                disp = _build_display(group, PRODUCT_TAB_COLUMNS_NO_SUPPLIER, lang, s)
                st.dataframe(
                    disp,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        s["col_photo"]: st.column_config.ImageColumn(width="small"),
                        s["col_price"]: st.column_config.NumberColumn(format="¥%.2f"),
                    },
                )

# ── Suppliers tab ─────────────────────────────────────────────────────────────

with tab_suppliers:
    if not all_suppliers:
        st.warning(s["no_rows"])
    else:
        sel_supplier = st.selectbox(s["filter_suppliers"], all_suppliers, key="slicer_suppliers")
        sup_rows = df[df["supplier"] == sel_supplier].copy()
        sup_rows["photo_uri"] = sup_rows["photo_bytes"].apply(_bytes_to_data_uri)

        # Info card
        if not sup_rows.empty:
            info = sup_rows.iloc[0]
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                st.markdown(f"**{s['info_location']}**")
                st.write(info.get("location") or "—")
                url = info.get("url_1688") or ""
                st.markdown(f"**{s['col_1688']}**")
                st.markdown(f"[1688]({url})" if url else "—")
            with c2:
                st.markdown(f"**{s['info_amazon']}**")
                st.write(info.get(f"amazon_experience{lang_sfx}") or "—")
                st.markdown(f"**{s['info_maker']}**")
                st.write(info.get(f"maker_or_trader{lang_sfx}") or "—")
            with c3:
                st.markdown(f"**{s['info_sample_fee']}**")
                st.write(info.get(f"sample_fee{lang_sfx}") or "—")
                st.markdown(f"**{s['info_sample_lead']}**")
                st.write(info.get(f"sample_lead_time{lang_sfx}") or "—")
            with c4:
                st.markdown(f"**{s['info_delivery']}**")
                st.write(info.get(f"delivery_time{lang_sfx}") or "—")
                st.markdown(f"**{s['info_label']}**")
                st.write(info.get(f"can_label{lang_sfx}") or "—")
            notes_val = info.get(f"supplier_notes{lang_sfx}") or ""
            if notes_val:
                st.markdown(f"**{s['info_notes']}:** {notes_val}")
            st.divider()

        # Metric cards per product
        if not sup_rows.empty:
            sup_price_rows = sorted(
                [
                    (pname, float(grp["price"].min()))
                    for pname, grp in sup_rows.groupby("source_file")
                    if not grp["price"].dropna().empty
                ],
                key=lambda x: x[1],
            )
            if len(sup_price_rows) >= 2:
                metric_cols = st.columns(min(len(sup_price_rows), 4))
                for i, (pname, price) in enumerate(sup_price_rows):
                    with metric_cols[i % len(metric_cols)]:
                        st.metric(label=pname, value=f"¥{price:.2f}")

        # Expanders per product
        if not sup_rows.empty:
            prod_groups = list(sup_rows.groupby("_prod_key", sort=True))
            expand_all_sup = len(prod_groups) <= 3
            for product_name, group in prod_groups:
                label = f"{product_name}  ({len(group)} {'行' if lang == 'zh' else 'rows'})"
                with st.expander(label, expanded=expand_all_sup):
                    # Cross-supplier rank caption
                    _all_for_product = df[df["_prod_key"] == product_name]
                    _sup_mins = _all_for_product.groupby("supplier")["price"].min().dropna().sort_values()
                    if sel_supplier in _sup_mins.index and len(_sup_mins) > 1:
                        _rank = list(_sup_mins.index).index(sel_supplier) + 1
                        _total = len(_sup_mins)
                        _cheapest_p = float(_sup_mins.iloc[0])
                        _this_p = float(_sup_mins[sel_supplier])
                        if _rank == 1:
                            st.caption(s["badge_cheapest"])
                        else:
                            _pct = (_this_p / _cheapest_p - 1) * 100
                            st.caption(s["supplier_rank"].format(rank=_rank, total=_total, pct=_pct))
                    sup_display = _build_display(group, SUPPLIER_PRODUCT_COLUMNS, lang, s)
                    st.dataframe(
                        sup_display,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            s["col_photo"]: st.column_config.ImageColumn(width="small"),
                            s["col_price"]: st.column_config.NumberColumn(format="¥%.2f"),
                        },
                    )
