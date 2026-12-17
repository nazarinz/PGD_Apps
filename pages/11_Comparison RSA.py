from utils.auth import require_login

require_login()

# app_streamlit_merged_simple.py
# -*- coding: utf-8 -*-
"""
RSA - PGD Comparison — Simple (only Comparison + Export)
Updates:
- Compare SAP 'Ship-to-Sort1' with Infor 'Customer Number'
- Styled export visibility improvements
- Normalize 'Segment Attribute Desc' using mapping table
- Add combined 'Infor Customer PO item' column (Line Aggregator + SC Segmentation + normalized Segment Attribute Desc)
- Add compare: 'Segment Attribute' vs normalized 'Segment Attribute Desc'
- Delay comparison normalizes both SAP (XX-XXXX) and Infor (XXXX) to canonical form
- 'Sales Channel' and 'Storage Location' columns from Infor added to output
- FIX: Infor is grouped per line item, then matched 1-to-1 with SAP rows
- FIX: delay codes read as float (90.0) are no longer lost
"""

import re
import io
import sys
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st

# timezone
try:
    from zoneinfo import ZoneInfo
    _tz = ZoneInfo("Asia/Jakarta")
except Exception:
    _tz = None

# Attempt import openpyxl styling and capture availability/errors
EXCEL_STYLED_AVAILABLE = False
_OPENPYXL_ERROR = None
try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    EXCEL_STYLED_AVAILABLE = True
except Exception as imp_e:
    _OPENPYXL_ERROR = imp_e

# -------------------
# Config / constants
# -------------------
JOIN_KEYS = ["PO No.(Full)", "CRD_key", "PD_key"]
DATE_COLS_INFOR = ["Issue Date","FPD","LPD","PSDD","PODD","CRD","PD"]
DATE_COLS_SAP   = ["Document Date","FPD","LPD","PSDD","PODD","FCR Date","PO Date","CRD","PD","Actual PGI"]

# True = jika Customer Number Infor '--', pakai 'VAS/SHAS G01 – Service Identifier'
USE_SERVICE_ID_FALLBACK = False
SERVICE_ID_COL = "VAS/SHAS G01 – Service Identifier"

DESIRED_ORDER = [
    "Client No","Site","Brand FTY Name","SO","Order Type","Order Type Description",
    "PO No.(Full)","infor Order Status","Customer PO item","Infor Customer PO item","Result_Customer PO item",
    "Line Aggregator","Cust Ord No","infor Market PO Number","Result_Cust Ord No","PO No.(Short)",
    "Merchandise Category 2","Quanity","infor Quantity","Result_Quantity",
    "Model Name","Article No","infor Article No","Result Article No","SAP Material",
    "Pattern Code(Up.No.)","Model No","Outsole Mold","Gender","Category 1","Category 2","Category 3",
    "Unit Price","Classification Code","DRC",
    "Delay/Early - Confirmation PD","infor Delay/Early - Confirmation PD","Result Delay/Early - Confirmation PD",
    "Delay/Early - Confirmation CRD","infor Delay/Early - Confirmation CRD","Result Delay/Early - Confirmation CRD",
    "MDP","PDP","SDP","Article Lead time",
    "Ship-to-Sort1","infor Customer Number","Result_Ship-to-Sort1",
    "Ship-to Country","Ship to Name","Shipment Method","infor Shipment Method","Result Shipment Method",
    "Delay - PO PSDD Update","infor Delay - PO PSDD Update","Result Delay - PO PSDD Update",
    "Delay - PO PD Update","infor Delay - PO PD Update","Result Delay - PO PD Update",
    "Document Date","PODD","infor PODD","Result PODD",
    "LPD","infor LPD","Result LPD",
    "PSDD","infor PSDD","Result PSDD",
    "FPD","infor FPD","Result FPD",
    "CRD","infor CRD","Result CRD",
    "PD","infor PD","Result PD",
    "FCR Date","PO Date","Actual PGI",
    "infor Segment Attribute","infor Segment Attribute Desc","Result_Segment Attribute Desc",
    "infor SC Segmentation",
    "infor Sales Channel","infor Storage Location",
    "Segment","S&P LPD","Currency"
]

INFOR_COLOR  = "FFF9F16D"
RESULT_COLOR = "FFC6EFCE"
OTHER_COLOR  = "FFD9D9D9"
DATE_FMT_OPENPYXL = "m/d/yyyy"

BLANKS = {"(blank)", "blank", "", "--", " -- ", " --"}

# -------------------
# Segment Attribute Desc normalization mapping
# -------------------
SEGMENT_ATTR_DESC_MAP = {
    "Launch": "10",
    "Launch - Soft Launch": "13",
    "Launch - Brand Priority": "11",
    "Launch - Hard Launch": "12",
    "Flex Track": "20",
    "Flex Track - LockerRoom": "21",
    "Responsiveness": "30",
    "Responsiveness - PR": "31",
    "Responsiveness - NOS": "32",
    "Responsiveness - ISC": "33",
    "Core": "40",
    "Core - Control": "41",
}

def normalize_segment_attr_desc(series: pd.Series) -> pd.Series:
    """Map Segment Attribute Desc to its numeric code; keep original if not found."""
    def _map(val):
        if pd.isna(val):
            return np.nan
        cleaned = str(val).strip().rstrip(":")
        return SEGMENT_ATTR_DESC_MAP.get(cleaned, cleaned)
    return series.apply(_map)

# -------------------
# Delay code mapping
# -------------------
DELAY_CODES = [
    "01-0001","01-0002","01-0061","01-0161",
    "02-0007","02-0008","02-0062","02-0068",
    "03-0003","03-0046","03-0049","03-0051","03-0063","03-0084",
    "04-0004","04-0010","04-0027","04-0064","04-0090",
]
# '161', '0161' dan '01-0161' semuanya -> '01-0161'
DELAY_CODE_MAPPING = {}
for _code in DELAY_CODES:
    _suffix = _code.split("-")[1]
    for _key in (_code, _suffix, str(int(_suffix))):
        DELAY_CODE_MAPPING[_key] = _code


def _extract_delay_lookup_key(val):
    """Lookup key for DELAY_CODE_MAPPING; blank / NaN -> None."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None
    s = re.sub(r"\.0+$", "", str(val).strip())   # 90.0 -> 90
    if not s or s.lower() in {b.lower() for b in BLANKS}:
        return None
    if re.match(r"^\d{2}-\d{4}$", s):
        return s
    digits_only = re.sub(r"\D", "", s)
    return digits_only if digits_only else None


def normalize_delay_to_canonical(series: pd.Series) -> pd.Series:
    """Map any delay value to 'XX-XXXX'. Blank, zero or unmapped -> NaN."""
    def _norm(val):
        key = _extract_delay_lookup_key(val)
        if key is None:
            return np.nan
        result = DELAY_CODE_MAPPING.get(key)
        return np.nan if result is None else result
    return series.apply(_norm)

# -------------------
# Helpers
# -------------------
def to_dt_series(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s, errors="coerce").dt.normalize()

def to_dt_scalar(x):
    ts = pd.to_datetime(x, errors="coerce")
    if pd.isna(ts):
        return pd.NaT
    return ts.normalize()

def fmt_dt(dt) -> str:
    if pd.isna(dt):
        return ""
    return dt.strftime("%m/%d/%Y")

def date_concat(series: pd.Series):
    dts = to_dt_series(series).dropna()
    if dts.empty:
        return np.nan
    return " | ".join(fmt_dt(x) for x in sorted(set(dts)))

def date_to_text_cell(val) -> str:
    return fmt_dt(to_dt_scalar(val))

def sum_keep_nan(s: pd.Series):
    return s.sum(min_count=1)

def keep_or_join(s: pd.Series):
    vals = pd.unique(s.dropna())
    if len(vals) == 0:
        return np.nan
    if len(vals) == 1:
        return vals[0]
    return " | ".join(map(str, vals))

def split_date_set(x):
    if pd.isna(x):
        return set()
    out = set()
    for p in str(x).split("|"):
        dt = pd.to_datetime(p.strip(), errors="coerce")
        if not pd.isna(dt):
            out.add(dt.normalize())
    return out

def to_excel_col(n):
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(r + 65) + s
    return s

# -------------------
# File readers (cached)
# -------------------
@st.cache_data(show_spinner=False)
def read_excel_file_bytes(uploaded):
    if hasattr(uploaded, "read"):
        uploaded.seek(0)
        return pd.read_excel(uploaded, engine="openpyxl")
    return pd.read_excel(str(uploaded), engine="openpyxl")

@st.cache_data(show_spinner=False)
def read_csv_file_bytes(uploaded):
    if hasattr(uploaded, "read"):
        for enc in ("utf-8", "utf-8-sig", "latin1"):
            try:
                uploaded.seek(0)
                return pd.read_csv(uploaded, encoding=enc)
            except Exception:
                continue
        uploaded.seek(0)
        return pd.read_csv(uploaded)
    return pd.read_csv(str(uploaded))

# -------------------
# Matching SAP <-> Infor
# -------------------
def _gabung(s: pd.Series):
    """Gabungkan nilai unik; string yang sudah 'a | b' dipecah dulu."""
    vals = []
    for v in s.dropna():
        for p in (v.split(" | ") if isinstance(v, str) else [v]):
            if p not in vals:
                vals.append(p)
    if not vals:
        return np.nan
    return vals[0] if len(vals) == 1 else " | ".join(map(str, vals))

def match_sap_infor(df_sap, inf):
    """Pasangkan tiap baris SAP dengan line Infor pada PO + CRD + PD yang sama."""
    sap = df_sap.reset_index(drop=True)
    inf = inf.reset_index(drop=True)
    qty_col = "Quanity" if "Quanity" in sap.columns else "Quantity"
    key = lambda d: d[JOIN_KEYS].astype(str).agg("|".join, axis=1)
    item = lambda v: str(v).strip().removesuffix(".0")
    inf_groups = dict(tuple(inf.groupby(key(inf))))
    hasil = {}

    for k, s in sap.groupby(key(sap)):
        g = inf_groups.get(k)
        if g is None:
            continue
        # SAP cuma 1 baris: semua line Infor dijumlah
        if len(s) == 1:
            hasil[s.index[0]] = pd.Series({
                c: g[c].sum(min_count=1) if c == "infor Quantity" else _gabung(g[c])
                for c in g.columns})
            continue
        # SAP >1 baris: pasangkan 1-1 (qty sama, lalu item sama, lalu qty terdekat)
        pairs = []
        for i, sr in s.iterrows():
            for j, ir in g.iterrows():
                diff = abs(pd.to_numeric(sr.get(qty_col), errors="coerce")
                           - pd.to_numeric(ir.get("infor Quantity"), errors="coerce"))
                diff = np.inf if pd.isna(diff) else diff
                beda_item = item(sr.get("Customer PO item")) != item(ir.get("Infor Customer PO item"))
                pairs.append((diff != 0, beda_item, diff, i, j))
        used = set()
        for *_, i, j in sorted(pairs):
            if i not in hasil and j not in used:
                hasil[i] = g.loc[j]
                used.add(j)

    matched = pd.DataFrame.from_dict(hasil, orient="index")
    matched = matched.reindex(columns=[c for c in inf.columns if c not in JOIN_KEYS])
    return sap.join(matched)

def match_qty_nearest(df_sap, df_infor, key="PO No.(Full)", qty_col="Quanity", infor_qty_col="infor Quantity"):
    """Fallback bila tidak ada satu pun baris yang cocok di PO + CRD + PD."""
    df_sap = df_sap.copy()
    df_sap["___sap_row_id"] = np.arange(len(df_sap))
    merged = df_sap.merge(df_infor, how="left", on=key)
    if merged.empty:
        return merged
    out_rows = []
    for po, group in merged.groupby(key, sort=False):
        if group["___sap_row_id"].nunique() > 1:
            out_rows.extend(group.drop(columns=["___sap_row_id"]).to_dict("records"))
            continue
        if len(group) == 1:
            out_rows.append(group.drop(columns=["___sap_row_id"]).iloc[0].to_dict())
            continue
        sap_qty = pd.to_numeric(group.iloc[0].get(qty_col, 0), errors="coerce")
        diffs = (pd.to_numeric(group.get(infor_qty_col, 0), errors="coerce") - sap_qty).abs()
        idx_min = diffs.idxmin() if diffs.notna().any() else group.index[0]
        for idx, row in group.iterrows():
            row = row.copy()
            if idx != idx_min and qty_col in row.index:
                row[qty_col] = np.nan
            out_rows.append(row.drop(labels=["___sap_row_id"]).to_dict())
    return pd.DataFrame(out_rows)

# -------------------
# Core pipeline
# -------------------
def run_core_pipeline(df_sap_raw, df_infor_raw_all, *,
                      prefer_strict_join=True,
                      fallback_match_qty=True,
                      export_filename_prefix=None):
    df_sap = df_sap_raw.copy()
    df_infor = df_infor_raw_all.copy()

    _today = datetime.now(_tz) if _tz else datetime.now()
    OUT_JOINED = export_filename_prefix or f"RSA - PGD Comparison Tracking Report - {_today:%Y%m%d}.xlsx"

    # normalize infor columns
    rename_cols = {
        'Order #': 'PO No.(Full)',
        'Line Aggregator': 'Customer PO item',
        'Article Number': 'Article No',
        'Country/Region': 'Ship-to Country',
        'Customer Request Date (CRD)': 'CRD',
        'Plan Date': 'PD',
        'PO Statistical Delivery Date (PSDD)': 'PSDD',
        'First Production Date': 'FPD',
        'Last Production Date': 'LPD',
        'Production Lead Time': 'Lead time',
        'Class Code': 'Classification Code',
        'Delay - Confirmation': 'Delay/Early - Confirmation CRD',
        'Delay - PO Del Update': 'Delay - PO PSDD Update',
        'Grand Total': 'Quantity',
        'Delivery Delay Pd': 'Delay - PO PD Update',
    }
    df_infor = df_infor.rename(columns=rename_cols)

    if "Segment Attribute Desc" in df_infor.columns:
        df_infor["Segment Attribute Desc"] = normalize_segment_attr_desc(df_infor["Segment Attribute Desc"])

    if "Confirmation Delay Pd" in df_infor.columns and "Delay/Early - Confirmation PD" not in df_infor.columns:
        df_infor = df_infor.rename(columns={"Confirmation Delay Pd": "Delay/Early - Confirmation PD"})

    if "Quantity" in df_infor.columns:
        df_infor = df_infor[df_infor["Quantity"].fillna(0) != 0].copy()

    if USE_SERVICE_ID_FALLBACK and {"Customer Number", SERVICE_ID_COL} <= set(df_infor.columns):
        m = df_infor["Customer Number"].astype(str).str.strip().eq("--")
        df_infor.loc[m, "Customer Number"] = df_infor.loc[m, SERVICE_ID_COL]

    # --- Build 'Infor Customer PO item' per row BEFORE groupby ---
    def _build_infor_po_item_pre(row):
        parts = []
        for col in ["Customer PO item", "SC Segmentation", "Segment Attribute Desc"]:
            val = row.get(col, np.nan)
            s = "" if pd.isna(val) else str(val).strip()
            if s in BLANKS:
                s = ""
            try:
                f = float(s)
                if f == int(f):
                    s = str(int(f))
            except (ValueError, TypeError):
                pass
            parts.append(s)
        return "".join(parts)

    if any(c in df_infor.columns for c in ["Customer PO item", "SC Segmentation", "Segment Attribute Desc"]):
        df_infor["Infor Customer PO item"] = df_infor.apply(_build_infor_po_item_pre, axis=1)

    # detect size columns
    size_pat  = re.compile(r'^(?:[1-9]|1[0-8])(?:K|-K|-)?$')
    size_cols = [c for c in df_infor.columns if size_pat.match(str(c))]
    sum_cols  = size_cols + (["Quantity"] if "Quantity" in df_infor.columns else [])

    # Kunci per line item (Customer PO item = Line Aggregator Infor)
    meta_cols = ["Issue Date", "PO No.(Full)", "Model Name", "Article No", "Ship-to Country", "CRD", "PD", "Customer PO item"]
    missing = [c for c in meta_cols if c not in df_infor.columns]
    if missing:
        raise ValueError(f"Kolom meta tidak ditemukan di Infor: {missing}")

    other_cols = [c for c in df_infor.columns if c not in meta_cols + sum_cols]
    agg_infor = {col: sum_keep_nan for col in sum_cols}
    for col in other_cols:
        agg_infor[col] = date_concat if col in DATE_COLS_INFOR else keep_or_join

    df_inf_num = df_infor.copy()
    if sum_cols:
        df_inf_num[sum_cols] = df_inf_num[sum_cols].apply(pd.to_numeric, errors="coerce")
    df_infor_grouped = df_inf_num.groupby(meta_cols, dropna=False).agg(agg_infor).reset_index()
    if "Line Aggregator" not in df_infor_grouped.columns:
        df_infor_grouped["Line Aggregator"] = df_infor_grouped["Customer PO item"]

    # make keys
    df_infor_grouped["CRD_key"] = to_dt_series(df_infor_grouped["CRD"])
    df_infor_grouped["PD_key"] = to_dt_series(df_infor_grouped["PD"])

    # SAP: render display dates as text
    for col in DATE_COLS_SAP:
        if col in df_sap.columns:
            df_sap[col] = df_sap[col].map(date_to_text_cell)
    df_sap["CRD_key"] = to_dt_series(df_sap["CRD"]) if "CRD" in df_sap.columns else pd.NaT
    df_sap["PD_key"]  = to_dt_series(df_sap["PD"]) if "PD" in df_sap.columns else pd.NaT

    # prepare infor pick
    infor_cols_for_merge = [
        "Delay/Early - Confirmation PD",
        "Order Status","Article No","LPD","PODD","PSDD","FPD","CRD","PD",
        "Delay/Early - Confirmation CRD","Delay - PO PSDD Update","Delay - PO PD Update",
        "Quantity","Shipment Method","Issue Date",
        "Customer PO item","Line Aggregator","Infor Customer PO item","Market PO Number",
        "Sales Channel","Storage Location","Customer Number",
        "SC Segmentation","Segment Attribute","Segment Attribute Desc",
    ]
    inf_pick_cols = [c for c in infor_cols_for_merge if c in df_infor_grouped.columns]
    inf_pick = df_infor_grouped[JOIN_KEYS + inf_pick_cols].copy()
    pref_map = {c: f"infor {c}" for c in inf_pick_cols if c != "Infor Customer PO item"}
    inf_pick = inf_pick.rename(columns=pref_map)

    df_join = None
    if prefer_strict_join:
        df_join = match_sap_infor(df_sap, inf_pick)

    if df_join is None or df_join.shape[0] == 0 or ("infor Quantity" in df_join.columns and df_join["infor Quantity"].isna().all()):
        if fallback_match_qty:
            df_infor_for_match = df_infor_grouped.rename(columns={"Quantity": "infor Quantity"})
            if "Quanity" not in df_sap.columns and "Quantity" in df_sap.columns:
                df_sap = df_sap.rename(columns={"Quantity": "Quanity"})
            df_join = match_qty_nearest(df_sap, df_infor_for_match)
        else:
            df_join = df_sap.merge(inf_pick, on=["PO No.(Full)"], how="left")

    # Infor delay columns -> canonical XX-XXXX
    for col in [
        "infor Delay/Early - Confirmation PD",
        "infor Delay/Early - Confirmation CRD",
        "infor Delay - PO PSDD Update",
        "infor Delay - PO PD Update",
    ]:
        if col in df_join.columns:
            df_join[col] = normalize_delay_to_canonical(df_join[col]).fillna("")

    # ----------------------------------------------------------------
    # compare logic
    # ----------------------------------------------------------------
    def norm_num(s): return pd.to_numeric(s, errors="coerce")
    def norm_str(s):
        return s.astype(str).str.strip().replace(list(BLANKS) + ["nan"], np.nan)
    def equal_series(a, b): return a.eq(b) | (a.isna() & b.isna())
    def compare_dates_as_sets(s_left, s_right):
        return s_left.apply(split_date_set) == s_right.apply(split_date_set)

    df = df_join.copy()

    if "Quanity" in df.columns and "infor Quantity" in df.columns:
        df["Result_Quantity"] = equal_series(norm_num(df["Quanity"]), norm_num(df["infor Quantity"]))

    if "Article No" in df.columns and "infor Article No" in df.columns:
        df["Result Article No"] = equal_series(norm_str(df["Article No"]), norm_str(df["infor Article No"]))

    for name in ["Delay/Early - Confirmation PD", "Delay/Early - Confirmation CRD",
                 "Delay - PO PSDD Update", "Delay - PO PD Update"]:
        if name in df.columns and f"infor {name}" in df.columns:
            df[f"Result {name}"] = equal_series(normalize_delay_to_canonical(df[name]),
                                                normalize_delay_to_canonical(df[f"infor {name}"]))

    for name in ["FPD","LPD","CRD","PSDD","PODD","PD"]:
        if name in df.columns and f"infor {name}" in df.columns:
            df[f"Result {name}"] = compare_dates_as_sets(df[name], df[f"infor {name}"])

    if "Shipment Method" in df.columns and "infor Shipment Method" in df.columns:
        df["Result Shipment Method"] = equal_series(norm_str(df["Shipment Method"]), norm_str(df["infor Shipment Method"]))

    if "Ship-to-Sort1" in df.columns and "infor Customer Number" in df.columns:
        df["Result_Ship-to-Sort1"] = equal_series(norm_str(df["Ship-to-Sort1"]), norm_str(df["infor Customer Number"]))

    if "Cust Ord No" in df.columns and "infor Market PO Number" in df.columns:
        df["Result_Cust Ord No"] = equal_series(norm_str(df["Cust Ord No"]), norm_str(df["infor Market PO Number"]))

    if "Line Aggregator" not in df.columns and "infor Line Aggregator" in df.columns:
        df["Line Aggregator"] = df["infor Line Aggregator"]

    # Drop prefixed column to avoid duplicate with the combined column
    if "infor Customer PO item" in df.columns:
        df = df.drop(columns=["infor Customer PO item"])

    def _norm_single(val):
        if pd.isna(val):
            return ""
        s = str(val).strip()
        return "" if s in BLANKS else s.removesuffix(".0")

    for left, right, outcol in [
        ("Customer PO item", "Infor Customer PO item", "Result_Customer PO item"),
        ("infor Segment Attribute", "infor Segment Attribute Desc", "Result_Segment Attribute Desc"),
    ]:
        if left in df.columns and right in df.columns:
            df[outcol] = df[left].map(_norm_single) == df[right].map(_norm_single)

    if "Shipment Method" not in df.columns:
        df["Shipment Method"] = np.nan
    if "Result Shipment Method" not in df.columns:
        df["Result Shipment Method"] = np.nan

    present = [c for c in DESIRED_ORDER if c in df.columns]
    rest    = [c for c in df.columns if c not in present]
    df_final = df[present + rest]

    # Primary export (xlsxwriter) with per-cell date handling
    DATE_FMT = "mm/dd/yyyy"
    date_display_cols = [
        "Document Date","FPD","LPD","PSDD","PODD","FCR Date","PD","PO Date","Actual PGI",
        "infor FPD","infor LPD","infor CRD","infor PSDD","infor PODD","infor PD",
        "CRD"
    ]
    date_display_cols = [c for c in date_display_cols if c in df_final.columns]

    def is_single_date_text(s: str) -> bool:
        if " | " in s:
            return False
        return not pd.isna(pd.to_datetime(s, errors="coerce"))

    def is_result(col):
        return col.startswith("Result ") or col.startswith("Result_")

    def is_infor(col):
        return col.lower().startswith("infor ")

    out = io.BytesIO()
    try:
        import xlsxwriter
        with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
            df_final.to_excel(writer, index=False, sheet_name="Data")
            wb = writer.book
            ws = writer.sheets["Data"]

            fmt_bool_T = wb.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})
            fmt_bool_F = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
            fmt_date   = wb.add_format({"num_format": DATE_FMT})

            base = {"bold": True, "font_name": "Calibri", "font_size": 9, "align": "center", "valign": "vcenter", "border": 1}
            fmt_hdr_infor  = wb.add_format({**base, "bg_color": "#F9F16D"})
            fmt_hdr_result = wb.add_format({**base, "bg_color": "#C6EFCE"})
            fmt_hdr_other  = wb.add_format({**base, "bg_color": "#D9D9D9"})

            for cidx, col in enumerate(df_final.columns):
                fmt = fmt_hdr_infor if is_infor(col) else fmt_hdr_result if is_result(col) else fmt_hdr_other
                ws.write(0, cidx, col, fmt)

            nrows, ncols = df_final.shape
            for cidx, col in enumerate(df_final.columns):
                if col in date_display_cols:
                    for ridx, val in enumerate(df_final[col].tolist(), start=1):
                        s = "" if pd.isna(val) else str(val).strip()
                        if s and is_single_date_text(s):
                            ws.write_datetime(ridx, cidx, pd.to_datetime(s).to_pydatetime(), fmt_date)
                        else:
                            ws.write_string(ridx, cidx, s)

                if is_result(col):
                    rng = f"{to_excel_col(cidx)}2:{to_excel_col(cidx)}{nrows+1}"
                    ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": "TRUE", "format": fmt_bool_T})
                    ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": "FALSE", "format": fmt_bool_F})
                    ws.set_column(cidx, cidx, 16)
                elif col in date_display_cols:
                    ws.set_column(cidx, cidx, 12)
                else:
                    ws.set_column(cidx, cidx, 18)

            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, nrows, ncols - 1)
        out.seek(0)
    except Exception:
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            df_final.to_excel(writer, index=False, sheet_name="Data")
        out.seek(0)

    # Styled export using openpyxl
    styled_bytes = None
    if EXCEL_STYLED_AVAILABLE:
        try:
            bio = io.BytesIO()
            with pd.ExcelWriter(bio, engine="openpyxl") as writer:
                df_final.to_excel(writer, index=False, sheet_name="Report")
                ws = writer.sheets["Report"]

                header_cells = list(ws.iter_rows(min_row=1, max_row=1))[0]
                idx_by_name = {c.value: i + 1 for i, c in enumerate(header_cells)}
                for cell in header_cells:
                    col_name = str(cell.value) if cell.value is not None else ""
                    color = INFOR_COLOR if is_infor(col_name) else RESULT_COLOR if is_result(col_name) else OTHER_COLOR
                    cell.fill = PatternFill("solid", fgColor=color)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.font = Font(name="Calibri", size=9, bold=True)

                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                        cell.font = Font(name="Calibri", size=9)

                for date_col in date_display_cols:
                    cidx = idx_by_name[date_col]
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(row=r, column=cidx)
                        if cell.value not in ("", None):
                            if isinstance(cell.value, str) and is_single_date_text(cell.value):
                                cell.value = pd.to_datetime(cell.value).to_pydatetime()
                            cell.number_format = DATE_FMT_OPENPYXL

                for col_idx in range(1, ws.max_column + 1):
                    col_letter = get_column_letter(col_idx)
                    maxlen = max(len("" if c.value is None else str(c.value)) for c in ws[col_letter])
                    ws.column_dimensions[col_letter].width = min(max(9, maxlen + 2), 60)

                ws.freeze_panes = "A2"
                ws.auto_filter.ref = ws.dimensions

            bio.seek(0)
            styled_bytes = bio
        except Exception as e:
            styled_bytes = None
            print("Styled export error:", e, file=sys.stderr)

    return df_final, out, styled_bytes, OUT_JOINED

# -------------------
# Streamlit UI
# -------------------
st.set_page_config(page_title="RSA - PGD Comparison (Simple)", layout="wide")
st.title("RSA - PGD Comparison — Simple (only Comparison + Export)")

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

with st.sidebar:
    st.header("Upload files")
    sap_file = st.file_uploader("Upload SAP Excel (.xlsx/.xls/.csv)", type=["xlsx","xls","csv"], key="sap_file")
    infor_files = st.file_uploader("Upload Infor files (CSV/XLSX) - multiple allowed", type=["csv","xlsx","xls"], accept_multiple_files=True, key="infor_files")
    st.markdown("---")
    st.header("Options")
    prefer_strict = st.checkbox("Prefer strict join (PO + CRD_key + PD_key)", value=True)
    fallback_match = st.checkbox("Enable fallback tolerant matching (match_qty_nearest)", value=True)
    st.markdown("---")
    if EXCEL_STYLED_AVAILABLE:
        st.success("openpyxl available — styled export enabled")
    else:
        st.warning("openpyxl NOT available — styled export disabled")
        if _OPENPYXL_ERROR is not None:
            st.caption(f"Import error: {_OPENPYXL_ERROR}")

st.markdown("### Upload & Run Pipeline")
if sap_file and infor_files:
    try:
        if sap_file.name.lower().endswith((".xls",".xlsx")):
            sap_df_load = read_excel_file_bytes(sap_file)
        else:
            sap_df_load = read_csv_file_bytes(sap_file)
        st.write("SAP preview:")
        st.dataframe(sap_df_load.head(20))
    except Exception as e:
        st.error("Gagal membaca SAP file.")
        st.exception(e)

    try:
        infor_dfs = []
        for f in infor_files:
            if f.name.lower().endswith((".xls",".xlsx")):
                infor_dfs.append(read_excel_file_bytes(f))
            else:
                infor_dfs.append(read_csv_file_bytes(f))
        df_infor_all = pd.concat(infor_dfs, ignore_index=True)
        st.write("Infor combined preview:")
        st.dataframe(df_infor_all.head(20))
    except Exception as e:
        st.error("Gagal membaca Infor files.")
        st.exception(e)

    if st.button("Run pipeline"):
        try:
            with st.spinner("Running pipeline..."):
                df_final, bytes_xlsx, styled_bytes, out_name = run_core_pipeline(
                    sap_df_load, df_infor_all,
                    prefer_strict_join=prefer_strict,
                    fallback_match_qty=fallback_match
                )
            st.success("Pipeline selesai.")
            st.subheader("Preview result (top 200 rows)")
            st.dataframe(df_final.head(200), use_container_width=True)

            st.download_button("⬇️ Download Excel (xlsxwriter, per-cell dates)", data=bytes_xlsx.getvalue(),
                               file_name=out_name, mime=XLSX_MIME)

            if styled_bytes is not None:
                st.download_button("⬇️ Download Excel (styled, openpyxl)", data=styled_bytes.getvalue(),
                                   file_name=out_name.replace(".xlsx","_styled.xlsx"), mime=XLSX_MIME)
                st.success("Styled export created successfully (openpyxl). Open in Microsoft Excel (desktop) to view colors.")
            elif EXCEL_STYLED_AVAILABLE:
                st.error("Styled export attempted but failed during creation. Check server logs.")
            else:
                st.info("Styled export unavailable (openpyxl not installed).")

            st.download_button("⬇️ Download CSV (basic)", data=df_final.to_csv(index=False).encode("utf-8"),
                               file_name=out_name.replace(".xlsx", ".csv"), mime="text/csv")

            st.markdown("### Summary Result*")
            res_bool_cols = [c for c in df_final.columns if c.startswith("Result ") or c.startswith("Result_")]
            if res_bool_cols:
                st.json({c: {"TRUE": int(df_final[c].eq(True).sum()), "FALSE": int(df_final[c].eq(False).sum())}
                         for c in res_bool_cols})
            else:
                st.info("Tidak ditemukan kolom Result* di hasil.")
        except Exception as e:
            st.error("Pipeline gagal.")
            st.exception(e)
else:
    st.info("Unggah SAP file dan minimal 1 Infor file di sidebar untuk mulai.")

with st.expander("🛠 Debug info"):
    try:
        import platform
        st.write("Python:", sys.version)
        st.write("Platform:", platform.platform())
        st.write("Streamlit:", st.__version__)
        st.write("Pandas:", pd.__version__)
        st.write("NumPy:", np.__version__)
        st.write("openpyxl available:", EXCEL_STYLED_AVAILABLE)
        if _OPENPYXL_ERROR is not None:
            st.write("openpyxl import error:", _OPENPYXL_ERROR)
    except Exception as e:
        st.write("Failed to fetch debug info:", e)
