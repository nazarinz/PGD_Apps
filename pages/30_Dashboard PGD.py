import io
import re
import zipfile
import zlib
import itertools
import datetime

import numpy as np
import pandas as pd
import streamlit as st

# =========================================================
# HELPER
# =========================================================
def safe_parse_date(val):
    """Parse tanggal dari Timestamp / serial Excel / string M/D/YYYY."""
    if pd.isna(val):
        return pd.NaT

    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return pd.Timestamp(val)

    if isinstance(val, (int, float, np.integer, np.floating)):
        try:
            return pd.to_datetime(val, unit="D", origin="1899-12-30")
        except Exception:
            return pd.NaT

    s = str(val).strip()
    try:
        return pd.to_datetime(s, format="%m/%d/%Y", errors="raise")
    except (ValueError, TypeError):
        pass
    try:
        return pd.to_datetime(s, errors="coerce", dayfirst=False)
    except Exception:
        return pd.NaT


def is_empty_val(val):
    """Nilai dianggap kosong: NaN, string kosong, atau 'nan'."""
    if pd.isna(val):
        return True
    if str(val).strip() == "" or str(val).strip().lower() == "nan":
        return True
    return False


def get_day(date_val):
    parsed = safe_parse_date(date_val)
    if pd.isna(parsed):
        return np.nan
    return parsed.day


def get_month_period(day_value):
    if pd.isna(day_value):
        return np.nan
    return "1st" if day_value <= 15 else "2nd"


def move_columns_after(df, target_col, cols_to_insert, warn):
    cols = list(df.columns)
    for c in cols_to_insert:
        if c in cols:
            cols.remove(c)
    if target_col in cols:
        idx = cols.index(target_col)
        for i, c in enumerate(cols_to_insert):
            cols.insert(idx + 1 + i, c)
    else:
        warn(f"Kolom '{target_col}' tidak ditemukan untuk penyusunan ulang.")
    return df[cols]


def get_date_diff(podd_val, compare_val):
    if is_empty_val(compare_val):
        return "Not Yet Exported"
    podd_parsed = safe_parse_date(podd_val)
    compare_parsed = safe_parse_date(compare_val)
    if pd.isna(podd_parsed) or pd.isna(compare_parsed):
        return np.nan
    return (podd_parsed - compare_parsed).days


def get_dol(podd_val, crd_val):
    podd_parsed = safe_parse_date(podd_val)
    crd_parsed = safe_parse_date(crd_val)
    if pd.isna(podd_parsed) or pd.isna(crd_parsed):
        return np.nan
    diff = (podd_parsed - crd_parsed).days
    if diff <= 0:
        return np.nan
    elif diff <= 7:
        return "DOL7"
    elif diff <= 15:
        return "DOL15"
    elif diff <= 30:
        return "DOL30"
    else:
        return "DOL45"


def combine_unique_values(series):
    """Gabungkan nilai unik yang terisi, dipisah ' | '."""
    seen = []
    for v in series:
        if is_empty_val(v) or str(v).strip().lower() == "null":
            continue
        v_str = str(v).strip()
        if v_str not in seen:
            seen.append(v_str)
    if not seen:
        return np.nan
    return " | ".join(seen)


MAX_SUBSET_SIZE = 4
TOL = 1e-9


def crd_gap_days(sap_crd, dash_crds):
    """Total selisih hari (absolut) antara CRD SAP dan CRD Dashboard terpilih."""
    if pd.isna(sap_crd):
        return 0
    total = 0
    for d in dash_crds:
        total += 9999 if pd.isna(d) else abs((pd.Timestamp(sap_crd) - d).days)
    return total


def best_matching_subset(remaining_idx, qty_map, target, sap_crd=None, crd_map=None):
    """Cari kombinasi baris Dashboard yang paling mirip dengan baris SAP.
    Prioritas: (1) selisih qty terkecil, (2) selisih CRD terkecil, (3) jumlah baris paling sedikit.
    Return (subset terbaik, selisih qty)."""
    best_subset, best_key = None, None
    max_size = min(MAX_SUBSET_SIZE, len(remaining_idx))
    for size in range(1, max_size + 1):
        for combo in itertools.combinations(remaining_idx, size):
            total = sum(qty_map[i] for i in combo)
            diff = abs(total - target)
            gap = (
                crd_gap_days(sap_crd, [crd_map.get(i, pd.NaT) for i in combo])
                if crd_map else 0
            )
            key = (diff, gap)
            if best_key is None or key < best_key:
                best_subset, best_key = combo, key
        if best_key is not None and best_key[0] <= TOL:
            break

    # Kalau belum ada yang pas, tapi gabungan SEMUA sisa baris Dashboard = qty SAP
    if (best_key is None or best_key[0] > TOL) and len(remaining_idx) > max_size:
        if abs(sum(qty_map[i] for i in remaining_idx) - target) <= TOL:
            return tuple(remaining_idx), 0

    return best_subset, (best_key[0] if best_key else None)


TRUE_FLAGS = {"TRUE", "1", "1.0", "Y", "YES"}
FALSE_FLAGS = {"FALSE", "0", "0.0", "N", "NO"}


def true_false_to_y(val):
    """Flag Dashboard -> "Y" (TRUE / 1 / Y) atau kosong (FALSE / 0 / N).
    Nilai gabungan dari beberapa baris Dashboard ("FALSE | TRUE") jadi "Y" kalau ada yang TRUE.
    Nilai lain dibiarkan apa adanya."""
    if is_empty_val(val):
        return np.nan
    mapped = []
    for p in str(val).split(" | "):
        pu = p.strip().upper()
        if pu in TRUE_FLAGS:
            out = "Y"
        elif pu in FALSE_FLAGS:
            out = ""
        else:
            out = p.strip()
        if out and out not in mapped:
            mapped.append(out)
    return " | ".join(mapped)


def norm_po(s):
    """Kunci pencocokan nomor PO: teks, tanpa spasi, tanpa akhiran '.0', huruf besar,
    tanpa nol di depan (supaya '0903449667' = '903449667' = 903449667.0)."""
    out = (
        s.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
        .str.upper().str.lstrip("0")
    )
    return out.where(s.notna(), np.nan)


def norm_key(s):
    """Samakan format kunci (mis. SO): teks, tanpa spasi, tanpa akhiran '.0'."""
    out = s.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    return out.where(s.notna(), np.nan)


# ---------- DRC Production (Delay - PO PSDD Update vs Dashboard) ----------
def _drc_part(v, width):
    """Rapikan satu bagian kode DRC: teks, tanpa '.0', nol di depan dipertahankan."""
    if is_empty_val(v) or str(v).strip().lower() == "null":
        return ""
    s = re.sub(r"\.0$", "", str(v).strip())
    return s.zfill(width) if s.isdigit() else s


def build_drc_prd(main, pid):
    """Gabungkan DRC Main Prd + Delay Reason Code Production ID -> 'MM-IIII' (contoh 04-0027)."""
    m, p = _drc_part(main, 2), _drc_part(pid, 4)
    if not m and not p:
        return np.nan
    return f"{m}-{p}" if (m and p) else (m or p)


def _drc_tokens(val):
    """Ubah nilai DRC (bisa gabungan 'a | b') jadi set token ber-format MM-IIII."""
    out = set()
    for tok in str(val).split(" | "):
        tok = tok.strip().upper()
        if not tok or tok == "NAN" or tok == "NULL":
            continue
        if "-" in tok:
            a, b = tok.split("-", 1)
            tok = f"{_drc_part(a, 2)}-{_drc_part(b, 4)}"
        out.add(tok)
    return out


def drc_compare(sap_val, dash_val, in_dash):
    if not in_dash:
        return "Not in Dashboard"
    s_empty, d_empty = is_empty_val(sap_val), is_empty_val(dash_val)
    if s_empty and d_empty:
        return "Match"
    if s_empty:
        return "SAP Empty"
    if d_empty:
        return "Dashboard Empty"
    return "Match" if _drc_tokens(sap_val) <= _drc_tokens(dash_val) else "Mismatch"


def parse_model_list(text):
    """Ubah teks paste jadi list Model No unik (huruf besar).
    Pemisah: baris baru, spasi, tab, koma, titik koma - bisa campuran."""
    if not text:
        return []
    parts = re.split(r"[\s,;|]+", text)
    seen, out = set(), []
    for p in parts:
        m = p.strip().upper()
        if m and m not in seen:
            seen.add(m)
            out.append(m)
    return out


def read_excel_file(uploaded):
    """Baca file upload (.xlsx / .xlsb / .xls) ke DataFrame (sheet pertama).
    File .xlsx/.xlsb/.xlsm adalah ZIP: diverifikasi dulu supaya file rusak / tidak lengkap
    memberi pesan yang jelas (bukan traceback BadZipFile)."""
    name = uploaded.name
    lower = name.lower()
    data = uploaded.getvalue()

    if lower.endswith((".xlsx", ".xlsb", ".xlsm")):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                bad_member = zf.testzip()
        except (zipfile.BadZipFile, zlib.error, EOFError):
            raise ValueError(
                f"File '{name}' ({len(data):,} byte) rusak, bukan file Excel yang valid, atau tidak lengkap. "
                "Unduh / export ulang file-nya, lalu upload lagi."
            )
        if bad_member:
            raise ValueError(
                f"File '{name}' rusak: bagian '{bad_member}' gagal verifikasi (CRC). "
                "Biasanya karena file belum selesai disimpan / disinkronkan atau unduhan terputus. "
                "Buka file di Excel lalu Save As ulang (.xlsx), atau unduh ulang, lalu upload lagi."
            )

    buf = io.BytesIO(data)
    if lower.endswith(".xlsb"):
        return pd.read_excel(buf, engine="pyxlsb")
    return pd.read_excel(buf)


# Header export lama dan baru diseragamkan ke nama kolom ZRSD1013 terbaru.
# Quantity mengikuti nama yang sudah digunakan oleh pipeline existing.
ZRSD_CANONICAL_HEADERS = [
    "Client No", "Order Plant", "Brand Plant Name", "SO", "Order Type",
    "Order Type Description", "PO No.(Full)", "Customer PO item", "PO No.(Short)",
    "Merchandise Category 2", "Quantity", "Model Name", "Article No", "SAP Material",
    "Pattern Code(Up.No.)", "Model No", "Outsole Mold", "Gender", "Category 1",
    "Category 2", "Category 3", "Unit Price", "Classification Code", "DRC",
    "Delay/Early - Confirmation PD", "Delay/Early - Confirmation CRD",
    "Delay - PO PSDD Update", "Delay - PO PD Update", "MDP", "PDP", "SDP",
    "Article Lead time", "Cust Ord No", "Ship-to-Sort1", "Ship-to Country",
    "Ship to Name", "Document Date", "FPD", "LPD", "CRD", "PSDD", "FCR Date",
    "PODD", "PD", "PO Date", "Actual PGI", "Segment", "S&P LPD", "Currency",
]
ZRSD_HEADER_MAP = {col.casefold(): col for col in ZRSD_CANONICAL_HEADERS}
ZRSD_HEADER_MAP.update({
    "site": "Order Plant",
    "brand fty name": "Brand Plant Name",
    "quanity": "Quantity",
})


def normalize_zrsd_headers(df, label="ZRSD1013", log=None):
    """Normalisasi spasi, kapitalisasi dan alias header (tanpa mengubah isi kolom)."""
    original = list(df.columns)
    cleaned = [re.sub(r"\s+", " ", str(col)).strip() for col in original]
    headers = pd.Index([
        ZRSD_HEADER_MAP.get(col.casefold(), col.replace("Quanity", "Quantity"))
        for col in cleaned
    ])
    if headers.has_duplicates:
        duplicates = headers[headers.duplicated(keep=False)].unique().tolist()
        raise ValueError(
            f"File '{label}' memiliki header duplikat setelah normalisasi: {', '.join(duplicates)}. "
            "Periksa kolom yang memiliki arti sama."
        )
    df.columns = headers
    changes = [f"{old} → {new}" for old, new in zip(original, headers) if str(old) != new]
    if changes and log is not None:
        log.append(f"Mapping header ZRSD1013 ({label}): " + "; ".join(changes))
    return df


ZRSD_OVERLAP_KEYS = ["SO", "PO No.(Full)", "Customer PO item"]


def normalize_overlap_key(series):
    """Kunci order lintas export: samakan string/angka, spasi dan leading zero."""
    key = (
        series.astype("string").str.strip().str.upper()
        .str.replace(r"(?<=\d)\.0+$", "", regex=True)
        .str.replace(r"^0+(?=\d+$)", "", regex=True)
    )
    return key.mask(key.isin(["", "NAN", "NONE", "NULL", "NAT", "<NA>"]))


def read_zrsd_files(files, log):
    """Baca 1-2 export; jika dua file, urutan wajib Old lalu New."""
    if not 1 <= len(files) <= 2:
        raise ValueError("Upload minimal 1 dan maksimal 2 file ZRSD1013.")

    frames = []
    for uploaded in files:
        frame = normalize_zrsd_headers(read_excel_file(uploaded), uploaded.name, log)
        log.append(f"ZRSD1013: {uploaded.name} — {len(frame):,} baris.")
        frames.append(frame)

    if len(frames) == 1:
        return frames[0]

    # Alias telah dipetakan sebelum pemeriksaan; perbedaan kolom yang benar-benar
    # berbeda tetap dilaporkan agar field yang diperlukan KPI tidak hilang.
    cols_first, cols_second = set(frames[0].columns), set(frames[1].columns)
    if cols_first != cols_second:
        only_first = ", ".join(sorted(cols_first - cols_second)) or "—"
        only_second = ", ".join(sorted(cols_second - cols_first)) or "—"
        raise ValueError(
            "Header kedua file ZRSD1013 masih berbeda setelah mapping. "
            f"Hanya di '{files[0].name}': {only_first}. "
            f"Hanya di '{files[1].name}': {only_second}."
        )

    # Prioritaskan semua baris New untuk line order yang sama. Jangan dedupe
    # berdasarkan SO atau PO saja: satu order dapat memiliki beberapa item/line.
    missing = [c for c in ZRSD_OVERLAP_KEYS if c not in frames[0].columns]
    if missing:
        raise ValueError(
            "Tidak bisa memeriksa overlap Old/New. Kolom identitas yang diperlukan: "
            + ", ".join(missing)
        )
    old, new = frames
    old_keys, new_keys = (
        frame[ZRSD_OVERLAP_KEYS].apply(normalize_overlap_key) for frame in (old, new)
    )
    old_valid, new_valid = old_keys.notna().all(axis=1), new_keys.notna().all(axis=1)
    new_index = pd.MultiIndex.from_frame(new_keys.loc[new_valid]).unique()
    # Hapus hanya baris Old yang memiliki identitas lengkap dan juga ada di New.
    overlap = pd.Series(False, index=old.index)
    overlap.loc[old_valid] = pd.MultiIndex.from_frame(old_keys.loc[old_valid]).isin(new_index)
    old_keep = old.loc[~overlap]
    missing_old, missing_new = int((~old_valid).sum()), int((~new_valid).sum())
    if missing_old or missing_new:
        log.append(
            f"PERINGATAN: {missing_old:,} baris Old dan {missing_new:,} baris New "
            "memiliki SO/PO/item kosong. Baris tersebut dipertahankan; overlap tidak dapat dipastikan."
        )
    overlap_keys = len(pd.MultiIndex.from_frame(old_keys.loc[overlap]).unique())
    log.append(
        f"Overlap ZRSD1013: {overlap_keys:,} line order cocok; "
        f"{int(overlap.sum()):,} baris Old digantikan data New. "
        f"Old dipertahankan: {len(old_keep):,} baris; New: {len(new):,} baris."
    )
    combined = pd.concat([old_keep, new], ignore_index=True, sort=False)
    log.append(f"Total gabungan ZRSD1013: {len(combined):,} baris dari 2 file setelah overlap.")
    return combined


# =========================================================
# PIPELINE UTAMA
# =========================================================
def clean_data(df, df_dash, cpr_models, remark_df, so_attr_df, log, include_booking=False):
    warn = log.append

    dropped_pos = set()  # PO yang barisnya dihapus (Pending Cancel)
    qty_mismatch_report = []
    dash_num_map = {}
    dash_date_map = {}
    df_dash_only = pd.DataFrame()
    available_dash_cols = []
    qty_col_dash = None

    # ---------- 2. Rapikan nama kolom ----------
    df = normalize_zrsd_headers(df.copy())
    orig_cols = list(df.columns)  # kolom asli dari ZRSD1013 (untuk pewarnaan header)

    # ---------- 3. Bersihkan spasi pada data teks ----------
    text_cols = df.select_dtypes(include=["object", "string"]).columns
    for col in text_cols:
        df[col] = df[col].astype(str).str.strip()
        df[col] = df[col].replace({"nan": np.nan, "None": np.nan, "": np.nan})

    # ---------- 4. Quantity & Unit Price -> numerik ----------
    for col in ["Quantity", "Unit Price"]:
        if col in df.columns:
            df[col] = (
                df[col].astype(str).str.replace(",", "", regex=False).str.strip()
            )
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # ---------- 5. Kolom tanggal -> tipe date asli ----------
    date_cols = [
        "Document Date", "FPD", "LPD", "CRD", "PSDD",
        "FCR Date", "PODD", "PD", "PO Date", "Actual PGI", "S&P LPD",
    ]
    for col in date_cols:
        if col in df.columns:
            df[col] = df[col].apply(safe_parse_date)

    # ---------- 6. Remark (sebelum diisi) ----------
    check_cols = ["FPD", "LPD", "PSDD", "PODD"]
    existing_check_cols = [c for c in check_cols if c in df.columns]
    unconfirmed = df[existing_check_cols].isna().any(axis=1)
    df["Remark"] = np.where(unconfirmed, "Unconfirmed Order", "")
    df["Remark"] = df["Remark"].replace("", np.nan)

    # Penanda unconfirmed (tidak terpengaruh Remark tambahan) - dipakai pivot capacity
    df["Unconfirmed Flag"] = np.where(unconfirmed, "Y", "")
    df["Unconfirmed Flag"] = df["Unconfirmed Flag"].replace("", np.nan)

    # ---------- 6a. Remark tambahan dari file (berdasarkan SO) ----------
    #     Remark dari file menggantikan "Unconfirmed Order" kalau SO-nya ada di file.
    if remark_df is not None:
        rd = remark_df.copy()
        rd.columns = rd.columns.astype(str).str.strip()
        col_map = {c.lower(): c for c in rd.columns}
        if "remark" not in col_map or "so" not in col_map:
            warn("File Remark tambahan harus punya kolom 'Remark' dan 'SO'. Dilewati.")
        elif "SO" not in df.columns:
            warn("Kolom 'SO' tidak ditemukan di ZRSD1013, Remark tambahan dilewati.")
        else:
            rd = rd.rename(columns={col_map["remark"]: "Remark_ext", col_map["so"]: "SO_key"})
            rd = rd[["SO_key", "Remark_ext"]]
            rd["SO_key"] = norm_key(rd["SO_key"])
            rd["Remark_ext"] = rd["Remark_ext"].astype(str).str.strip().replace({"nan": np.nan, "": np.nan})
            rd = rd.dropna(subset=["SO_key", "Remark_ext"])

            ext = rd.groupby("SO_key")["Remark_ext"].agg(combine_unique_values)
            so_key = norm_key(df["SO"])
            ext_remark = so_key.map(ext)
            df["Remark"] = ext_remark.combine_first(df["Remark"])

            not_found = sorted(set(ext.index) - set(so_key.dropna()))
            warn(
                f"Remark tambahan: {len(ext)} SO di file, "
                f"{int(ext_remark.notna().sum())} baris di data terisi."
            )
            if not_found:
                shown = ", ".join(not_found[:30])
                more = f" (+{len(not_found) - 30} lainnya)" if len(not_found) > 30 else ""
                warn(f"Remark tambahan: {len(not_found)} SO di file tidak ada di data: {shown}{more}")

            # Remark "Pending Cancel" -> baris dihapus dari data
            is_cancel = df["Remark"].astype(str).str.contains("pending cancel", case=False, na=False)
            n_cancel = int(is_cancel.sum())
            if n_cancel:
                if "PO No.(Full)" in df.columns:
                    dropped_pos = set(df.loc[is_cancel, "PO No.(Full)"].astype(str).str.strip())
                df = df.loc[~is_cancel].reset_index(drop=True)
            warn(f"Pending Cancel: {n_cancel} baris dihapus dari data.")

    if "SO" in df.columns:
        cols = list(df.columns)
        cols.remove("Remark")
        cols.insert(cols.index("SO"), "Remark")
        df = df[cols]
    else:
        warn("Kolom 'SO' tidak ditemukan, 'Remark' ditambahkan di akhir.")

    # ---------- 6a2. Kolom tambahan dari file (berdasarkan SO) ----------
    #     RFID, Dev. Type, Season, Shipment Method, Packing Type
    SO_ATTR_COLS = ["RFID", "Dev. Type", "Season", "Shipment Method", "Packing Type"]
    if so_attr_df is not None:
        ad = so_attr_df.copy()
        ad.columns = ad.columns.astype(str).str.strip()
        col_map = {c.lower(): c for c in ad.columns}
        if "so" not in col_map:
            warn("File Master data SAP harus punya kolom 'SO'. Dilewati.")
        elif "SO" not in df.columns:
            warn("Kolom 'SO' tidak ditemukan di ZRSD1013, Master data SAP dilewati.")
        else:
            ad = ad.rename(columns={col_map["so"]: "SO_key"})
            ad["SO_key"] = norm_key(ad["SO_key"])
            ad = ad.dropna(subset=["SO_key"])
            so_key = norm_key(df["SO"])
            filled_rows = pd.Series(False, index=df.index)

            for attr in SO_ATTR_COLS:
                src_col = col_map.get(attr.lower())
                if src_col is None:
                    warn(f"Kolom '{attr}' tidak ditemukan di file Master data SAP, dilewati.")
                    continue
                lk = ad[["SO_key", src_col]].copy()
                lk[src_col] = lk[src_col].astype(str).str.strip().replace({"nan": np.nan, "": np.nan})
                lk = lk.groupby("SO_key")[src_col].agg(combine_unique_values)
                mapped = so_key.map(lk)
                if attr in df.columns:  # kolom sudah ada di data -> nilai dari file diutamakan
                    df[attr] = mapped.combine_first(df[attr])
                else:
                    df[attr] = mapped
                filled_rows |= mapped.notna()

            n_file_so = ad["SO_key"].nunique()
            n_unused = len(set(ad["SO_key"]) - set(so_key.dropna()))
            warn(
                f"Master data SAP: {n_file_so} SO di file, {int(filled_rows.sum())} baris di data terisi, "
                f"{n_unused} SO di file tidak ada di data."
            )

    # Capture SAP booking inputs before the existing CRD fallback.
    booking_rows = None
    booking_row_id = "_pgd_booking_row_id"
    if include_booking:
        if booking_row_id in df.columns:
            raise ValueError(f"Kolom internal '{booking_row_id}' sudah ada di ZRSD1013.")
        booking_cols = ["PO No.(Full)", "SO", "Customer PO item", "Article No",
                        "Quantity", "CRD", "PSDD", "PODD"]
        booking_rows = df[[c for c in booking_cols if c in df.columns]].reset_index(drop=True).copy()
        df[booking_row_id] = np.arange(len(df))

    # ---------- 6b. Isi kosong FPD/LPD/PSDD/PODD dengan CRD ----------
    if "CRD" in df.columns:
        for c in ["FPD", "LPD", "PSDD", "PODD"]:
            if c in df.columns:
                df[c] = df[c].fillna(df["CRD"])
    else:
        warn("Kolom 'CRD' tidak ditemukan, FPD/LPD/PSDD/PODD tidak bisa diisi.")

    # ---------- 6c. Day - X & Month - X ----------
    for col in ["LPD", "CRD", "PODD"]:
        if col in df.columns:
            df[f"Day - {col}"] = df[col].apply(get_day)
            df[f"Month - {col}"] = df[f"Day - {col}"].apply(get_month_period)
        else:
            warn(f"Kolom '{col}' tidak ditemukan, Day/Month tidak dibuat.")

    # ---------- 6c1. LPD Key (YYYYMM + 01/02) untuk pivot capacity ----------
    #     01 = tanggal 1-15 (Mid), 02 = tanggal 16-akhir (End)
    if "LPD" in df.columns:
        lpd = pd.to_datetime(df["LPD"], errors="coerce")
        bucket = np.where(lpd.dt.day <= 15, 1, 2)
        df["LPD Key"] = (lpd.dt.year * 10000 + lpd.dt.month * 100 + bucket).astype("Int64")
    else:
        warn("Kolom 'LPD' tidak ditemukan, 'LPD Key' tidak dibuat.")

    # ---------- 6c2. CRD Monthly & 6c3. Triggering ----------
    if "CRD" in df.columns:
        df["CRD Monthly"] = df["CRD"].dt.strftime("%Y%m")
        df["Triggering"] = np.where(
            df["CRD"].dt.month <= 6,
            df["CRD"].dt.year.astype("Int64").astype(str) + "-H1",
            df["CRD"].dt.year.astype("Int64").astype(str) + "-H2",
        )
    else:
        warn("Kolom 'CRD' tidak ditemukan, CRD Monthly/Triggering tidak dibuat.")

    # ---------- 6d. Posisi Day/Month setelah kolom tanggal ----------
    if "LPD" in df.columns:
        df = move_columns_after(df, "LPD", ["Day - LPD", "Month - LPD"], warn)
    if "CRD" in df.columns:
        df = move_columns_after(df, "CRD", ["Day - CRD", "Month - CRD"], warn)
    if "PODD" in df.columns:
        df = move_columns_after(df, "PODD", ["Day - PODD", "Month - PODD"], warn)

    # ---------- 6e. PODD vs FCR / Actual PGI ----------
    if "PODD" in df.columns and "FCR Date" in df.columns:
        df["PODD vs FCR"] = df.apply(
            lambda r: get_date_diff(r["PODD"], r["FCR Date"]), axis=1
        )
    else:
        warn("Kolom 'PODD' dan/atau 'FCR Date' tidak ditemukan.")

    if "PODD" in df.columns and "Actual PGI" in df.columns:
        df["PODD vs Actual PGI"] = df.apply(
            lambda r: get_date_diff(r["PODD"], r["Actual PGI"]), axis=1
        )
    else:
        warn("Kolom 'PODD' dan/atau 'Actual PGI' tidak ditemukan.")

    # =====================================================
    # 6f. LOOKUP DASHBOARD (berdasarkan PO)
    # =====================================================
    if df_dash is None:
        warn("File Dashboard tidak diupload. Lookup Dashboard dilewati.")
    else:
        df_dash = df_dash.copy()
        df_dash_raw = df_dash.copy()  # header & nilai asli, untuk sheet "Dashboard Not in SAP"
        df_dash.columns = (
            df_dash.columns.astype(str)
            .str.replace(r"\s+", " ", regex=True)
            .str.strip()
        )

        # DRC Production Dashboard = DRC Main Prd + "-" + Delay Reason Code Production ID
        if "DRC Main Prd" in df_dash.columns and "Delay Reason Code Production ID" in df_dash.columns:
            df_dash["Dashboard DRC Prd"] = [
                build_drc_prd(m, p)
                for m, p in zip(df_dash["DRC Main Prd"], df_dash["Delay Reason Code Production ID"])
            ]
        else:
            warn("Kolom 'DRC Main Prd' / 'Delay Reason Code Production ID' tidak ada di Dashboard, compare DRC dilewati.")

        dash_cols_to_pull = [
            "is_SPOMA", "is_Product Prio", "ReAct", "Chase", "is_Key Franchise",
            "Elevated Check", "Campaign Name", "Bran Partner Description",
            "Responsiveness", "Purchase Order Status Desc",
            "MDP Status Adjusted", "SDP Status Adjusted", "Dashboard DRC Prd",
        ]
        missing_dash_cols = [c for c in dash_cols_to_pull if c not in df_dash.columns]
        if missing_dash_cols:
            warn(f"Kolom berikut tidak ditemukan di Dashboard: {missing_dash_cols}")
        available_dash_cols = [c for c in dash_cols_to_pull if c in df_dash.columns]

        if "PO" not in df_dash.columns:
            warn("Kolom 'PO' tidak ditemukan di Dashboard, lookup dilewati.")
        elif "PO No.(Full)" not in df.columns:
            warn("Kolom 'PO No.(Full)' tidak ditemukan di ZRSD1013, lookup dilewati.")
        else:
            df["PO No.(Full)"] = df["PO No.(Full)"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
            df_dash["PO"] = df_dash["PO"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)

            # Anomali: PO Dashboard berawalan "M" seharusnya "0"
            anomaly_mask = df_dash["PO"].str.startswith("M")
            n_anomaly = int(anomaly_mask.sum())
            if n_anomaly > 0:
                warn(f"{n_anomaly} PO di Dashboard berawalan 'M' dikoreksi jadi '0'.")
                df_dash.loc[anomaly_mask, "PO"] = "0" + df_dash.loc[anomaly_mask, "PO"].str[1:]

            # Kunci pencocokan PO (format disamakan di kedua sisi); kolom aslinya tidak diubah
            df["_PO_KEY"] = norm_po(df["PO No.(Full)"])
            df_dash["_PO_KEY"] = norm_po(df_dash["PO"])

            df_dash_dedup = (
                df_dash.groupby("_PO_KEY", as_index=False)[available_dash_cols]
                .agg(combine_unique_values)
            )
            lookup_table = df_dash_dedup

            # --- Kolom numerik Dashboard (dijumlah per PO) ---
            qty_col_candidates = ["PORD Order Qty.Key Date 1", "GR Qty", "PORD Open Qty.Key Date 1"]
            qty_col_dash = next((c for c in qty_col_candidates if c in df_dash.columns), None)

            if qty_col_dash:
                dash_num_map[qty_col_dash] = "Dashboard Quantity"
            dash_num_map["MDP Delay Adjusted"] = "Dashboard MDP Delay"
            dash_num_map["SDP Delay Adjusted"] = "Dashboard SDP Delay"
            dash_num_map["Shipped Qty"] = "Dashboard Shipped Qty"
            dash_num_map["Shipped Rspsv Qty"] = "Dashboard Shipped Rspsv Qty"
            dash_num_map["Elevated Qty"] = "Dashboard Elevated Qty"
            dash_num_map["Elevated Delay Qty"] = "Dashboard Elevated Delay Qty"
            dash_num_map["Sample GR Qty"] = "Dashboard Sample Qty"
            dash_num_map["Sample Delay Qty"] = "Dashboard Sample Delay Qty"

            missing_num = [c for c in dash_num_map if c not in df_dash.columns]
            if missing_num:
                warn(f"Kolom numerik berikut tidak ditemukan di Dashboard: {missing_num}")
            dash_num_map = {k: v for k, v in dash_num_map.items() if k in df_dash.columns}

            for c in dash_num_map:
                df_dash[c] = pd.to_numeric(
                    df_dash[c].astype(str).str.replace(",", "", regex=False),
                    errors="coerce",
                )

            if dash_num_map:
                dash_num_sum = (
                    df_dash.groupby("_PO_KEY", as_index=False)[list(dash_num_map.keys())]
                    .sum(min_count=1)
                    .rename(columns=dash_num_map)
                )
                lookup_table = lookup_table.merge(dash_num_sum, on="_PO_KEY", how="left")

            # --- Dashboard CRD (kolom CRD_) -> tanggal paling awal per PO ---
            if "CRD_" in df_dash.columns:
                dash_date_map["CRD_"] = "Dashboard CRD"
            else:
                warn("Kolom 'CRD_' tidak ditemukan di Dashboard, 'Dashboard CRD' dilewati.")

            # --- Dashboard PODD (kolom PODD_) -> tanggal paling awal per PO ---
            if "PODD_" in df_dash.columns:
                dash_date_map["PODD_"] = "Dashboard PODD"
            else:
                warn("Kolom 'PODD_' tidak ditemukan di Dashboard, 'Dashboard PODD' dilewati.")

            for c in dash_date_map:
                df_dash[c] = pd.to_datetime(df_dash[c].apply(safe_parse_date), errors="coerce")

            if dash_date_map:
                dash_date_min = (
                    df_dash.groupby("_PO_KEY", as_index=False)[list(dash_date_map.keys())]
                    .min()
                    .rename(columns=dash_date_map)
                )
                lookup_table = lookup_table.merge(dash_date_min, on="_PO_KEY", how="left")

            df = df.merge(lookup_table, on="_PO_KEY", how="left")

            # --- Ringkasan pencocokan PO SAP <-> Dashboard (untuk diagnosa) ---
            sap_keys = set(df["_PO_KEY"].dropna())
            dash_keys = set(df_dash["_PO_KEY"].dropna())
            has_pair = df["_PO_KEY"].isin(dash_keys)
            n_sap_po, n_pair_po = len(sap_keys), len(sap_keys & dash_keys)
            qty_all = pd.to_numeric(df["Quantity"], errors="coerce").sum() if "Quantity" in df.columns else np.nan
            qty_pair = pd.to_numeric(df.loc[has_pair, "Quantity"], errors="coerce").sum() if "Quantity" in df.columns else np.nan
            warn(
                f"Pencocokan PO: {n_pair_po:,} dari {n_sap_po:,} PO SAP "
                f"({(n_pair_po / n_sap_po if n_sap_po else 0):.1%}) ada di Dashboard; "
                f"baris SAP yang punya pasangan: {int(has_pair.sum()):,} dari {len(df):,}."
            )
            if pd.notna(qty_all) and qty_all:
                warn(f"Qty SAP yang punya pasangan di Dashboard: {qty_pair:,.0f} dari {qty_all:,.0f} ({qty_pair / qty_all:.1%}).")
            unmatched = df.loc[~has_pair, "PO No.(Full)"].drop_duplicates().head(10).tolist()
            if unmatched:
                warn("Contoh PO SAP yang tidak ada di Dashboard: " + ", ".join(unmatched))
                warn("Contoh PO di Dashboard: " + ", ".join(df_dash["PO"].drop_duplicates().head(10).tolist()))

            # --- PO ada di Dashboard tapi tidak ada di SAP ---
            dropped_keys = set(norm_po(pd.Series(sorted(dropped_pos), dtype=object))) if dropped_pos else set()
            not_in_sap_mask = ~df_dash["_PO_KEY"].isin(sap_keys | dropped_keys)
            df_dash_only = df_dash_raw.loc[not_in_sap_mask].copy()
            po_pos = df_dash.columns.get_loc("PO")
            df_dash_only.iloc[:, po_pos] = df_dash.loc[not_in_sap_mask, "PO"].values  # PO yang sudah dikoreksi (M -> 0)
            warn(
                f"PO di Dashboard yang tidak ada di SAP: "
                f"{df_dash_only['PO'].nunique()} PO ({len(df_dash_only)} baris)."
            )

            # =================================================
            # 6f2. PO multi-baris di SAP & Dashboard (subset-sum)
            # =================================================
            if qty_col_dash and "Quantity" in df.columns:
                dash_po_counts_map = df_dash.groupby("_PO_KEY").size()
                sap_po_counts_map = df.groupby("_PO_KEY").size()

                multi_pos = [
                    po for po, cnt in dash_po_counts_map.items()
                    if cnt > 1 and sap_po_counts_map.get(po, 0) >= 1
                ]

                for po in multi_pos:
                    sap_idx_qty = [
                        (si, df.at[si, "Quantity"])
                        for si in df.index[df["_PO_KEY"] == po]
                    ]

                    dash_sub = df_dash[df_dash["_PO_KEY"] == po].copy()
                    dash_sub[qty_col_dash] = pd.to_numeric(dash_sub[qty_col_dash], errors="coerce")
                    qty_map = dash_sub[qty_col_dash].dropna().to_dict()
                    crd_map = dash_sub["CRD_"].to_dict() if "CRD_" in dash_sub.columns else {}
                    remaining_idx = list(qty_map.keys())
                    all_dash_qtys = list(qty_map.values())

                    assigned = {}  # index SAP -> (baris Dashboard terpilih, selisih qty)

                    # Pass 1: qty SAMA PERSIS dan CRD SAMA PERSIS -> pasangkan dulu
                    for si, sap_qty in sap_idx_qty:
                        sap_crd = df.at[si, "CRD"] if "CRD" in df.columns else pd.NaT
                        if pd.isna(sap_qty) or pd.isna(sap_crd):
                            continue
                        sap_crd_day = pd.Timestamp(sap_crd).normalize()
                        for di in remaining_idx:
                            d_crd = crd_map.get(di, pd.NaT)
                            if (
                                abs(qty_map[di] - sap_qty) <= TOL
                                and pd.notna(d_crd)
                                and pd.Timestamp(d_crd).normalize() == sap_crd_day
                            ):
                                assigned[si] = ([di], 0)
                                remaining_idx.remove(di)
                                break

                    # Pass 2: sisanya (qty terbesar dulu) -> kombinasi paling mirip (qty lalu CRD)
                    pending = [(si, q) for si, q in sap_idx_qty if si not in assigned]
                    pending.sort(key=lambda x: (pd.isna(x[1]), -(x[1] if pd.notna(x[1]) else 0)))
                    for si, sap_qty in pending:
                        if pd.isna(sap_qty) or not remaining_idx:
                            assigned[si] = ([], None)
                            continue
                        sap_crd = df.at[si, "CRD"] if "CRD" in df.columns else pd.NaT
                        chosen, diff = best_matching_subset(
                            remaining_idx, qty_map, sap_qty, sap_crd, crd_map
                        )
                        chosen = list(chosen) if chosen else []
                        for di in chosen:
                            if di in remaining_idx:
                                remaining_idx.remove(di)
                        assigned[si] = (chosen, diff)

                    # Terapkan hasil ke tiap baris SAP
                    for si, sap_qty in sap_idx_qty:
                        chosen, diff = assigned.get(si, ([], None))

                        if diff is None or abs(diff) > TOL:
                            chosen_qtys = [qty_map[i] for i in chosen] if chosen else []
                            qty_mismatch_report.append({
                                "PO": dash_sub["PO"].iloc[0],
                                "SAP Quantity": sap_qty,
                                "Kombinasi Dashboard Qty Dicoba": (
                                    " + ".join(str(q) for q in chosen_qtys)
                                    if chosen_qtys else "(tidak ada kombinasi ditemukan)"
                                ),
                                "Total Kombinasi Terpilih": sum(chosen_qtys) if chosen_qtys else np.nan,
                                "Selisih": diff if diff is not None else np.nan,
                                "Semua Qty Dashboard di PO ini": " , ".join(str(q) for q in all_dash_qtys),
                            })

                        if not chosen:
                            for new_col in dash_num_map.values():
                                df.at[si, new_col] = np.nan
                            for new_col in dash_date_map.values():
                                df.at[si, new_col] = pd.NaT
                            continue

                        for old_col, new_col in dash_num_map.items():
                            df.at[si, new_col] = dash_sub.loc[chosen, old_col].sum(min_count=1)

                        for old_col, new_col in dash_date_map.items():
                            df.at[si, new_col] = dash_sub.loc[chosen, old_col].min()

                        for col in available_dash_cols:
                            df.at[si, col] = combine_unique_values(dash_sub.loc[chosen, col])

                # =============================================
                # 6f2b. PO 1 baris Dashboard, banyak baris SAP
                # =============================================
                single_dash_multi_sap = [
                    po for po, cnt in dash_po_counts_map.items()
                    if cnt == 1 and sap_po_counts_map.get(po, 0) > 1
                ]

                n_split_applied = 0
                for po in single_dash_multi_sap:
                    sap_mask = df["_PO_KEY"] == po
                    sap_total = df.loc[sap_mask, "Quantity"].sum()
                    dash_total = df.loc[sap_mask, "Dashboard Quantity"].iloc[0]

                    if pd.isna(dash_total) or abs(sap_total - dash_total) > 1e-9:
                        continue

                    ratio_base = dash_total if dash_total != 0 else 1
                    for new_col in dash_num_map.values():
                        if new_col == "Dashboard Quantity":
                            continue
                        dash_val = df.loc[sap_mask, new_col].iloc[0]
                        if pd.isna(dash_val):
                            continue
                        df.loc[sap_mask, new_col] = df.loc[sap_mask, "Quantity"] * (dash_val / ratio_base)

                    df.loc[sap_mask, "Dashboard Quantity"] = df.loc[sap_mask, "Quantity"]
                    n_split_applied += 1

                if single_dash_multi_sap:
                    warn(
                        f"1 baris Dashboard -> banyak baris SAP: "
                        f"{n_split_applied} dari {len(single_dash_multi_sap)} PO diterapkan."
                    )
                if multi_pos:
                    warn(f"Qty-matching (subset-sum) selesai untuk {len(multi_pos)} PO.")
                    if qty_mismatch_report:
                        warn(
                            f"{len(qty_mismatch_report)} baris qty tidak match persis "
                            f"-> lihat tab 'Qty Mismatch Report'."
                        )
            else:
                warn("Kolom qty pembanding di Dashboard tidak ditemukan, qty-matching dilewati.")

            df = df.drop(columns=["_PO_KEY"], errors="ignore")

    # ---------- 6f3. Compare Quantity ----------
    if "Dashboard Quantity" in df.columns and "Quantity" in df.columns:
        df["Qty Diff"] = df["Quantity"] - df["Dashboard Quantity"]
        df["Qty Compare"] = np.select(
            [df["Dashboard Quantity"].isna(), df["Qty Diff"].abs() < 1e-9],
            ["Not in Dashboard", "Match"],
            default="Mismatch",
        )

    # ---------- 6f4. Compare CRD ----------
    if "Dashboard CRD" in df.columns and "CRD" in df.columns:
        df["Dashboard CRD"] = pd.to_datetime(df["Dashboard CRD"], errors="coerce")
        df["CRD Diff"] = (
            df["CRD"].dt.normalize() - df["Dashboard CRD"].dt.normalize()
        ).dt.days
        df["CRD Compare"] = np.select(
            [df["Dashboard CRD"].isna(), df["CRD"].isna(), df["CRD Diff"] == 0],
            ["Not in Dashboard", "CRD Empty", "Match"],
            default="Mismatch",
        )

    # ---------- 6f5. Compare PODD ----------
    if "Dashboard PODD" in df.columns and "PODD" in df.columns:
        df["Dashboard PODD"] = pd.to_datetime(df["Dashboard PODD"], errors="coerce")
        df["PODD Diff"] = (
            df["PODD"].dt.normalize() - df["Dashboard PODD"].dt.normalize()
        ).dt.days
        df["PODD Compare"] = np.select(
            [df["Dashboard PODD"].isna(), df["PODD"].isna(), df["PODD Diff"] == 0],
            ["Not in Dashboard", "PODD Empty", "Match"],
            default="Mismatch",
        )

    # ---------- 6f6. Compare DRC Production (Delay - PO PSDD Update vs Dashboard) ----------
    if "Dashboard DRC Prd" in df.columns and "Delay - PO PSDD Update" in df.columns:
        if "Dashboard Quantity" in df.columns:
            in_dash = df["Dashboard Quantity"].notna()
        elif "Dashboard CRD" in df.columns:
            in_dash = df["Dashboard CRD"].notna()
        else:
            in_dash = pd.Series(True, index=df.index)
        df["DRC Prd Compare"] = [
            drc_compare(s, d, i)
            for s, d, i in zip(df["Delay - PO PSDD Update"], df["Dashboard DRC Prd"], in_dash)
        ]

    # ---------- 6h. Normalisasi MDP, PDP, SDP ----------
    for col in ["MDP", "PDP", "SDP"]:
        if col in df.columns:
            status = df[col].astype(str).str.strip().str.upper()
            is_fail = status == "FAIL"
            df.loc[is_fail, col] = "FAIL"
            df.loc[~is_fail, col] = "ON TIME"
        else:
            warn(f"Kolom '{col}' tidak ditemukan, dilewati.")

    # ---------- 6h2. DOL ----------
    if "PODD" in df.columns and "CRD" in df.columns:
        df["DOL"] = df.apply(lambda r: get_dol(r["PODD"], r["CRD"]), axis=1)
    else:
        warn("Kolom 'PODD' dan/atau 'CRD' tidak ditemukan, 'DOL' dilewati.")

    # ---------- 6h3. MDP/SDP Ontime & Delay ----------
    for status_col in ["MDP", "SDP"]:
        if status_col in df.columns and "Quantity" in df.columns:
            st_up = df[status_col].astype(str).str.strip().str.upper()
            df[f"{status_col} Ontime"] = np.where(st_up == "ON TIME", df["Quantity"], 0)
            df[f"{status_col} Delay"] = np.where(st_up == "FAIL", df["Quantity"], 0)
        else:
            warn(f"Kolom '{status_col}' dan/atau 'Quantity' tidak ditemukan, Ontime/Delay dilewati.")

    # ---------- 6h4. GAP MDP & SDP ----------
    for prefix in ["MDP", "SDP"]:
        dash_delay = f"Dashboard {prefix} Delay"
        sap_delay = f"{prefix} Delay"
        if dash_delay in df.columns and sap_delay in df.columns:
            df[f"GAP {prefix}"] = df[dash_delay] - df[sap_delay]
            df[f"Has GAP {prefix}"] = df[f"GAP {prefix}"].notna() & (df[f"GAP {prefix}"].abs() > 1e-9)
        else:
            warn(f"Kolom '{dash_delay}' dan/atau '{sap_delay}' tidak ditemukan, GAP {prefix} dilewati.")

    # ---------- 6i. DRC MDP/SDP ----------
    a, b = "Delay - PO PSDD Update", "Delay/Early - Confirmation CRD"
    if a in df.columns and b in df.columns:
        df["DRC MDP/SDP"] = df[a].fillna(df[b])
    elif a in df.columns:
        df["DRC MDP/SDP"] = df[a]
    elif b in df.columns:
        df["DRC MDP/SDP"] = df[b]
    else:
        warn("Kolom DRC sumber tidak ditemukan, 'DRC MDP/SDP' dilewati.")

    # ---------- 6g. CPR (Y jika Model No ada di daftar yang di-paste) ----------
    if "Model No" not in df.columns:
        warn("Kolom 'Model No' tidak ditemukan di ZRSD1013, kolom CPR dilewati.")
    elif not cpr_models:
        warn("Daftar Model No CPR kosong. Kolom CPR dibiarkan kosong.")
        df["CPR"] = np.nan
    else:
        model_norm = df["Model No"].astype(str).str.strip().str.upper()
        is_cpr = model_norm.isin(set(cpr_models))
        df["CPR"] = np.where(is_cpr, "Y", "")
        df["CPR"] = df["CPR"].replace("", np.nan)
        not_found = [m for m in cpr_models if m not in set(model_norm)]
        warn(
            f"CPR: {len(cpr_models)} Model No di daftar, "
            f"{int(is_cpr.sum())} baris ditandai 'Y'."
        )
        if not_found:
            shown = ", ".join(not_found[:30])
            more = f" (+{len(not_found) - 30} lainnya)" if len(not_found) > 30 else ""
            warn(f"CPR: {len(not_found)} Model No di daftar tidak ada di data: {shown}{more}")

    # ---------- 6j. Shipped Qty & Unshipped Qty ----------
    #     FCR Date ada    -> Shipped = Quantity, Unshipped = 0
    #     FCR Date kosong -> Shipped = 0,        Unshipped = Quantity
    if "FCR Date" in df.columns and "Quantity" in df.columns:
        df["Shipped Qty"] = np.where(df["FCR Date"].notna(), df["Quantity"], 0)
        df["Unshipped Qty"] = df["Quantity"] - df["Shipped Qty"]
    else:
        warn("Kolom 'FCR Date' dan/atau 'Quantity' tidak ditemukan, Shipped Qty/Unshipped Qty tidak dibuat.")

    # ---------- 6k. Shipped Rspsv Qty ----------
    if all(c in df.columns for c in ["Responsiveness", "FCR Date", "Quantity"]):
        responsiveness_filled = (
            df["Responsiveness"].notna()
            & df["Responsiveness"].astype(str).str.strip().ne("")
        )
        df["Shipped Rspsv Qty"] = np.where(
            responsiveness_filled & df["FCR Date"].notna(), df["Quantity"], 0
        )
    else:
        warn("Kolom 'Responsiveness', 'FCR Date', dan/atau 'Quantity' tidak ditemukan, Shipped Rspsv Qty tidak dibuat.")

    # ---------- 7. Order Type (Domestic/Export) ----------
    if "Ship-to Country" in df.columns:
        df["Order Type (Domestic/Export)"] = np.where(
            df["Ship-to Country"].str.upper() == "INDONESIA", "Domestic", "Export"
        )
    else:
        warn("Kolom 'Ship-to Country' tidak ditemukan.")
        df["Order Type (Domestic/Export)"] = np.nan

    if "Order Type" in df.columns:
        cols = list(df.columns)
        cols.remove("Order Type (Domestic/Export)")
        cols.insert(cols.index("Order Type") + 1, "Order Type (Domestic/Export)")
        df = df[cols]
    else:
        warn("Kolom 'Order Type' tidak ditemukan, kolom baru ditambahkan di akhir.")

    # ---------- 7b. Rename kolom hasil lookup ----------
    rename_map = {
        "is_SPOMA": "Spoma",
        "is_Product Prio": "Priority Product",
        "is_Key Franchise": "Key Franchaise",
        "Bran Partner Description": "Brand Partner",
        "Purchase Order Status Desc": "PO Status",
        "MDP Status Adjusted": "Dashboard MDP",
        "SDP Status Adjusted": "Dashboard SDP",
    }
    df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})

    # ---------- 7c. TRUE/FALSE -> Y/blank ----------
    for col in ["Spoma", "Priority Product", "ReAct", "Chase", "Key Franchaise", "Elevated Check"]:
        if col in df.columns:
            df[col] = df[col].apply(true_false_to_y)
        else:
            warn(f"Kolom '{col}' tidak ditemukan, dilewati.")

    # ---------- 7d. Elevated Qty / Elevated Delay Qty ----------
    #     Elevated Qty       = Quantity jika Elevated Check = "Y" (ontime maupun fail)
    #     Elevated Delay Qty = Quantity jika Elevated Check = "Y" dan MDP = "FAIL"
    if "Elevated Check" in df.columns and "Quantity" in df.columns:
        is_elevated = df["Elevated Check"].astype(str).str.strip().str.upper() == "Y"
        df["Elevated Qty"] = np.where(is_elevated, df["Quantity"], 0)
        if "MDP" in df.columns:
            mdp_up = df["MDP"].astype(str).str.strip().str.upper()
            df["Elevated Delay Qty"] = np.where(is_elevated & (mdp_up == "FAIL"), df["Quantity"], 0)
        else:
            warn("Kolom 'MDP' tidak ditemukan, Elevated Delay Qty dilewati.")
    else:
        warn("Kolom 'Elevated Check' dan/atau 'Quantity' tidak ditemukan, Elevated Qty/Elevated Delay Qty dilewati.")

    # ---------- 7e. Sample Qty / Sample Delay Qty ----------
    required_cols = ["Client No", "Order Type Description", "MDP", "Quantity"]
    if all(c in df.columns for c in required_cols):
        is_sample_order = (
            (df["Client No"].astype(str).str.strip().str.upper() == "ZSAS")
            & (df["Order Type Description"].astype(str).str.strip().str.upper() == "SALES SAMPLE ORDER")
        )
        mdp_sample = df["MDP"].astype(str).str.strip().str.upper()
        is_ontime_sample = is_sample_order & (mdp_sample == "ON TIME")
        is_fail_sample = is_sample_order & (mdp_sample == "FAIL")
        df["Sample Qty"] = np.where(is_sample_order, df["Quantity"], 0)
        df["Sample Ontime Qty"] = np.where(is_ontime_sample, df["Quantity"], 0)
        df["Sample Delay Qty"] = np.where(is_fail_sample, df["Quantity"], 0)
    else:
        missing = [c for c in required_cols if c not in df.columns]
        warn(f"Kolom {missing} tidak ditemukan, Sample Qty/Sample Ontime Qty/Sample Delay Qty dilewati.")

    # ---------- 7f. GAP Dashboard vs SAP: Shipped / Elevated / Sample ----------
    #     GAP = Dashboard - SAP (arah sama seperti GAP MDP / GAP SDP)
    gap_pairs = [
        ("Shipped Qty", "Dashboard Shipped Qty", "GAP Shipped Qty"),
        ("Shipped Rspsv Qty", "Dashboard Shipped Rspsv Qty", "GAP Shipped Rspsv Qty"),
        ("Elevated Qty", "Dashboard Elevated Qty", "GAP Elevated Qty"),
        ("Elevated Delay Qty", "Dashboard Elevated Delay Qty", "GAP Elevated Delay Qty"),
        ("Sample Qty", "Dashboard Sample Qty", "GAP Sample Qty"),
        ("Sample Delay Qty", "Dashboard Sample Delay Qty", "GAP Sample Delay Qty"),
    ]
    skipped_gap = []
    for sap_col, dash_col, gap_col in gap_pairs:
        if sap_col in df.columns and dash_col in df.columns:
            df[gap_col] = df[dash_col] - df[sap_col]
        else:
            skipped_gap.append(gap_col)
    if skipped_gap and df_dash is not None:
        warn(f"GAP dilewati karena kolom SAP/Dashboard tidak lengkap: {skipped_gap}")

    # ---------- 8. Urutan kolom final ----------
    desired_order = [
        "Triggering", "Client No", "Order Plant", "Brand Plant Name", "Remark", "SO", "RFID", "Dev. Type", "Season", "Shipment Method",
        "Order Type", "Order Type (Domestic/Export)", "Order Type Description",
        "PO No.(Full)", "Customer PO item", "PO No.(Short)",
        "Merchandise Category 2", "Shipped Qty", "Dashboard Shipped Qty", "GAP Shipped Qty", "Unshipped Qty",
        "Shipped Rspsv Qty", "Dashboard Shipped Rspsv Qty", "GAP Shipped Rspsv Qty",
        "Quantity", "Dashboard Quantity", "Qty Diff", "Qty Compare",
        "Sample Qty", "Dashboard Sample Qty", "GAP Sample Qty", "Sample Ontime Qty",
        "Sample Delay Qty", "Dashboard Sample Delay Qty", "GAP Sample Delay Qty",
        "Model Name", "Article No",
        "SAP Material", "Pattern Code(Up.No.)", "Model No", "Outsole Mold",
        "Gender", "Category 1", "Category 2", "Category 3", "Unit Price",
        "Classification Code", "DRC",
        "Delay/Early - Confirmation PD", "Delay/Early - Confirmation CRD",
        "Delay - PO PSDD Update", "Dashboard DRC Prd", "DRC Prd Compare",
        "Delay - PO PD Update", "DRC MDP/SDP",
        "MDP", "MDP Ontime", "MDP Delay",
        "Dashboard MDP", "Dashboard MDP Delay", "GAP MDP", "Has GAP MDP",
        "PDP",
        "SDP", "SDP Ontime", "SDP Delay",
        "Dashboard SDP", "Dashboard SDP Delay", "GAP SDP", "Has GAP SDP",
        "DOL", "Article Lead time", "Cust Ord No",
        "Ship-to-Sort1", "Ship-to Country", "Ship to Name", "Packing Type",
        "Document Date", "FPD",
        "LPD", "Day - LPD", "Month - LPD", "LPD Key", "Unconfirmed Flag",
        "CRD", "Day - CRD", "Month - CRD", "CRD Monthly",
        "Dashboard CRD", "CRD Diff", "CRD Compare",
        "PSDD",
        "PODD", "Day - PODD", "Month - PODD",
        "Dashboard PODD", "PODD Diff", "PODD Compare",
        "FCR Date", "Actual PGI", "PODD vs FCR", "PODD vs Actual PGI",
        "PD", "PO Date", "Segment", "S&P LPD", "Currency",
        "Spoma", "Priority Product", "CPR", "ReAct", "Chase",
        "Key Franchaise", "Elevated Check",
        "Elevated Qty", "Dashboard Elevated Qty", "GAP Elevated Qty",
        "Elevated Delay Qty", "Dashboard Elevated Delay Qty", "GAP Elevated Delay Qty",
        "Campaign Name",
        "Brand Partner", "Responsiveness", "PO Status",
    ]
    existing_desired = [c for c in desired_order if c in df.columns]
    missing_from_source = [c for c in desired_order if c not in df.columns]
    if missing_from_source:
        warn(f"Kolom berikut tidak ditemukan di data (dilewati): {missing_from_source}")
    remaining_cols = [c for c in df.columns if c not in existing_desired]
    df = df[existing_desired + remaining_cols]

    if booking_rows is not None:
        row_ids = df.pop(booking_row_id)
        if len(row_ids) != len(booking_rows) or row_ids.duplicated().any():
            raise ValueError("Vendor Booking KPI: jumlah baris SAP berubah saat cleaning.")
        booking_rows = booking_rows.iloc[row_ids.to_numpy(dtype=int)].reset_index(drop=True)

    # ---------- 9. Cek missing & duplicate ----------
    missing_summary = df.isna().sum()
    missing_summary = missing_summary[missing_summary > 0]
    dup_count = int(df.duplicated().sum())

    df_qty_report = pd.DataFrame(qty_mismatch_report) if qty_mismatch_report else pd.DataFrame(
        columns=["PO", "SAP Quantity", "Kombinasi Dashboard Qty Dicoba",
                 "Total Kombinasi Terpilih", "Selisih", "Semua Qty Dashboard di PO ini"]
    )

    return {
        "df": df,
        "qty_report": df_qty_report,
        "dash_only": df_dash_only,
        "missing_summary": missing_summary,
        "dup_count": dup_count,
        "orig_cols": orig_cols,
        **({"booking_rows": booking_rows} if include_booking else {}),
    }


GRAY_HEADER = "#D9D9D9"   # kolom asli dari ZRSD1013
BLUE_HEADER = "#9DC3E6"   # kolom baru


# Nama kolom yang dianggap tanggal (untuk sheet salinan Dashboard): mengandung kata "date"
# (Release Date_, FGR Document Date_, ...) atau berakhiran "_" (CRD_, PSDD_, FPD_, LPD_, PODD_)
DATE_NAME_RE = re.compile(r"(?<![a-z])date(?![a-z])|_$", re.IGNORECASE)
MAX_EXCEL_SERIAL = 2958465


def _write_styled_sheet(workbook, name, d, header_colors, formats, date_like=False):
    """Tulis DataFrame ke sheet baru dengan style: font 9, center/middle, header bold wrap.
    date_like=True: kolom bernama tanggal diberi format tanggal walau isinya angka serial Excel."""
    ws = workbook.add_worksheet(name)
    if d.shape[1] == 0:
        return

    for c, col in enumerate(d.columns):
        ws.write_string(0, c, str(col), formats["header"][header_colors.get(col, GRAY_HEADER)])
    ws.set_row(0, 42.75)  # 42.75 pt = 57 px
    ws.set_column(0, d.shape[1] - 1, 13)

    def is_dt_value(v):
        return isinstance(v, (datetime.datetime, datetime.date, pd.Timestamp))

    for c, col in enumerate(d.columns):
        s = d[col]
        is_dt = pd.api.types.is_datetime64_any_dtype(s)
        if pd.api.types.is_float_dtype(s):
            s = s.replace([np.inf, -np.inf], np.nan)
        vals = s.astype(object).where(s.notna(), None).tolist()
        if s.dtype == object:
            vals = [v.item() if isinstance(v, np.generic) else v for v in vals]

        name_is_date = date_like and bool(DATE_NAME_RE.search(str(col)))
        has_dt_obj = (s.dtype == object) and any(is_dt_value(v) for v in vals)

        if is_dt or not (name_is_date or has_dt_obj):
            ws.write_column(1, c, vals, formats["date"] if is_dt else formats["body"])
            continue

        # Kolom tanggal campuran / angka serial: tentukan format per sel
        for r, v in enumerate(vals, start=1):
            if v is None:
                ws.write_blank(r, c, None, formats["date"])
            elif is_dt_value(v):
                ws.write_datetime(r, c, pd.Timestamp(v).to_pydatetime(), formats["date"])
            elif isinstance(v, (int, float)) and not isinstance(v, bool) and 0 <= v < MAX_EXCEL_SERIAL:
                ws.write_number(r, c, v, formats["date"])
            else:
                ws.write(r, c, v, formats["body"])


CAP_CATEGORY = "Finished Goods"
CAP_LABEL = "Non-Component"
COMPONENT_TYPE = "Component Order"
EXCLUDED_TYPES = ["Free Of Charge Order", "Sales Sample Order", "Replenishment Order"]
MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# Remark yang dikenali (regex untuk pandas, pola wildcard untuk SUMIFS Excel)
WC_REGEX = r"wc.26 orders"          # titik = tanda kutip lurus/miring
WC_PATTERN = "*WC?26 Orders*"
BIS_REGEX = r"p(?:ci|gs) bis"
BIS_PATTERNS = ["*PCI BIS*", "*PGS BIS*"]


def build_capacity_pivot(df, cap_df, warn):
    """Hitung pivot capacity (nilai) dari hasil cleaning + master capacity.

    Non-Component = Merchandise Category 2 'Finished Goods', Order Type Description bukan
    Component Order dan bukan FOC / Sales Sample / Replenishment.
    CKD-LPD       = Order Type Description 'Component Order'.
    FOC / Sales Sample / Replenishment tidak dihitung sama sekali.
    """
    if cap_df is None:
        return None

    cd = cap_df.copy()
    cd.columns = cd.columns.astype(str).str.strip()
    cmap = {c.lower(): c for c in cd.columns}

    def pick(*names):
        for n in names:
            if n in cmap:
                return cmap[n]
        return None

    c_key = pick("period key", "key")
    c_wd = pick("working days", "working day")
    c_cap = pick("capacity", "offered capacity")
    if not (c_key and c_wd and c_cap):
        warn("Master Capacity harus punya kolom 'Period Key', 'Working Days', dan 'Capacity'. Capacity Pivot dilewati.")
        return None

    needed = ["Merchandise Category 2", "Order Type Description", "LPD Key",
              "Unconfirmed Flag", "Quantity", "Remark"]
    missing = [c for c in needed if c not in df.columns]
    if missing:
        warn(f"Kolom {missing} tidak ditemukan di data, Capacity Pivot dilewati.")
        return None

    m = pd.DataFrame({
        "key": pd.to_numeric(norm_key(cd[c_key]), errors="coerce"),
        "wd": pd.to_numeric(cd[c_wd], errors="coerce"),
        "cap": pd.to_numeric(cd[c_cap], errors="coerce"),
    })
    m = m.dropna(subset=["key"])
    n_dup = int(m["key"].duplicated().sum())
    if n_dup:
        warn(f"Master Capacity: {n_dup} Period Key ganda, dipakai yang pertama.")
        m = m.drop_duplicates(subset="key", keep="first")
    if m.empty:
        warn("Master Capacity tidak punya Period Key yang valid. Capacity Pivot dilewati.")
        return None
    m["key"] = m["key"].astype("int64")
    m = m.reset_index(drop=True)

    # Bulan, tahun, dan Mid/End diturunkan dari Period Key (YYYYMM01 / YYYYMM02)
    m["year"] = m["key"] // 10000
    m["month"] = (m["key"] // 100) % 100
    m["bucket"] = np.where(m["key"] % 100 == 1, "Mid", "End")
    m["month_abbr"] = m["month"].map(lambda x: MONTH_ABBR[x - 1] if 1 <= x <= 12 else str(x))
    m["label_month"] = m["month_abbr"] + " " + (m["year"] % 100).astype(str).str.zfill(2) + "'"
    m["label_half"] = m["bucket"] + " " + m["month_abbr"]
    chg = (m[["year", "month"]] != m[["year", "month"]].shift()).any(axis=1)
    m["grp"] = chg.cumsum()

    # ---- Pilih baris ----
    typ = df["Order Type Description"].astype(str).str.strip().str.lower()
    is_excl = typ.isin([t.lower() for t in EXCLUDED_TYPES])
    is_comp = typ == COMPONENT_TYPE.lower()
    is_fg = df["Merchandise Category 2"].astype(str).str.strip().str.lower() == CAP_CATEGORY.lower()

    nc = df[is_fg & ~is_excl & ~is_comp]          # Non-Component
    ckd_df = df[is_comp]                          # CKD-LPD

    def sum_by_key(frame, mask=None):
        qq = pd.to_numeric(frame["Quantity"], errors="coerce")
        kk = pd.to_numeric(frame["LPD Key"], errors="coerce")
        if mask is not None:
            qq, kk = qq[mask], kk[mask]
        out = qq.groupby(kk).sum()
        out.index = out.index.astype("int64")
        return out

    # Kategori Non-Component saling lepas: WC'26 > PCI/PGS BIS > Unconfirmed > Actual
    flag_y = nc["Unconfirmed Flag"].astype(str).str.strip().str.upper() == "Y"
    rem = nc["Remark"].astype(str)
    is_wc = rem.str.contains(WC_REGEX, case=False, regex=True, na=False)
    is_bis = rem.str.contains(BIS_REGEX, case=False, regex=True, na=False) & ~is_wc
    other = ~is_wc & ~is_bis

    m["actual"] = m["key"].map(sum_by_key(nc, ~flag_y & other)).fillna(0)
    m["uncon"] = m["key"].map(sum_by_key(nc, flag_y & other)).fillna(0)
    m["ckd"] = m["key"].map(sum_by_key(ckd_df)).fillna(0)
    m["wc"] = m["key"].map(sum_by_key(nc, is_wc)).fillna(0)
    m["bis"] = m["key"].map(sum_by_key(nc, is_bis)).fillna(0)
    m["total"] = m[["actual", "uncon", "ckd", "wc", "bis"]].sum(axis=1)

    m["fr"] = np.where(m["cap"].fillna(0) > 0, m["total"] / m["cap"].replace(0, np.nan), np.nan)
    m["g_total"] = m.groupby("grp")["total"].transform("sum")
    m["g_cap"] = m.groupby("grp")["cap"].transform("sum")
    m["first_in_grp"] = ~m["grp"].duplicated()
    m["g_fr"] = np.where(m["g_cap"].fillna(0) > 0, m["g_total"] / m["g_cap"].replace(0, np.nan), np.nan)

    tot = {k: m[k].sum() for k in ["cap", "actual", "uncon", "ckd", "wc", "bis", "total"]}
    tot["fr"] = tot["total"] / tot["cap"] if tot["cap"] else np.nan

    # Tampilan untuk UI (teks)
    def i_(v):
        return "" if pd.isna(v) else f"{v:,.0f}"

    def p_(v):
        return "" if pd.isna(v) else f"{v:.2%}"

    display = pd.DataFrame(
        {
            "Bulan": list(m["label_month"]) + [""],
            "Periode": list(m["label_half"]) + ["Total"],
            "Working Days": [("" if pd.isna(v) else f"{v:.1f}") for v in m["wd"]] + [""],
            "Offered Capacity": [i_(v) for v in m["cap"]] + [i_(tot["cap"])],
            "Actual Orders On-Hand (by LPD)": [i_(v) for v in m["actual"]] + [i_(tot["actual"])],
            "Unconfirmed Order": [i_(v) for v in m["uncon"]] + [i_(tot["uncon"])],
            "CKD-LPD": [i_(v) for v in m["ckd"]] + [i_(tot["ckd"])],
            "WC'26 Order": [i_(v) for v in m["wc"]] + [i_(tot["wc"])],
            "PCI/PGS BIS": [i_(v) for v in m["bis"]] + [i_(tot["bis"])],
            "Total Actual Qty Mid/Month": [i_(v) for v in m["total"]] + [i_(tot["total"])],
            "Total Actual Qty per Month": [
                (i_(g) if f else "") for g, f in zip(m["g_total"], m["first_in_grp"])
            ] + [i_(tot["total"])],
            "Actual FR": [p_(v) for v in m["fr"]] + [p_(tot["fr"])],
            "Actual FR per Month": [
                (p_(g) if f else "") for g, f in zip(m["g_fr"], m["first_in_grp"])
            ] + [""],
        },
        index=[str(k) for k in m["key"]] + ["Total"],
    ).T

    warn(
        f"Capacity Pivot: {len(m)} periode dari master. {CAP_LABEL}: {len(nc):,} baris, "
        f"CKD-LPD: {len(ckd_df):,} baris, {int(is_excl.sum()):,} baris "
        f"(FOC / Sales Sample / Replenishment) tidak dihitung."
    )
    return {"m": m, "tot": tot, "display": display}


def _write_pivot_sheet(workbook, pv, df):
    """Sheet 'Capacity Pivot': tampilan pivot dengan rumus SUMIFS ke Sheet1."""
    from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

    m, tot = pv["m"], pv["tot"]
    n = len(m)
    ws = workbook.add_worksheet("Capacity Pivot")

    base = {"font_size": 9, "align": "center", "valign": "vcenter", "border": 1}
    f_lbl = workbook.add_format({**base, "align": "left", "bold": True})
    f_hdr = workbook.add_format({**base, "bold": True, "text_wrap": True, "bg_color": GRAY_HEADER})
    f_key = workbook.add_format({**base, "bold": True, "bg_color": GRAY_HEADER, "num_format": "0"})
    f_wd = workbook.add_format({**base, "num_format": "0.0"})
    f_int = workbook.add_format({**base, "num_format": "#,##0"})
    f_int_b = workbook.add_format({**base, "num_format": "#,##0", "bold": True})
    f_pct = workbook.add_format({**base, "num_format": "0.00%"})
    f_pct_b = workbook.add_format({**base, "num_format": "0.00%", "bold": True})
    f_blank = workbook.add_format(base)

    letters = {c: xl_col_to_name(i) for i, c in enumerate(df.columns)}
    last = len(df) + 1

    def rng(col):
        L = letters[col]
        return f"Sheet1!${L}$2:${L}${last}"

    (R_WD, R_MONTH, R_HALF, R_KEY, R_CAP, R_ACT, R_UNC, R_CKD, R_WC, R_BIS,
     R_TOT, R_MTOT, R_FR, R_MFR) = range(14)
    tc = n + 1  # kolom Total

    labels = {
        R_WD: "Working Days",
        R_MONTH: "PGD",
        R_HALF: "",
        R_KEY: CAP_LABEL,
        R_CAP: "Offered Capacity in BP (Portal)",
        R_ACT: "Actual Orders On-Hand (by LPD)",
        R_UNC: "Unconfirmed Order",
        R_CKD: "CKD-LPD",
        R_WC: "WC'26 Order",
        R_BIS: "PCI/PGS BIS",
        R_TOT: "Total Actual Qty Mid/Month",
        R_MTOT: "Total Actual Qty per Month",
        R_FR: "Actual FR",
        R_MFR: "Actual FR per Month",
    }
    for r, text in labels.items():
        ws.write_string(r, 0, text, f_hdr if r in (R_MONTH, R_HALF, R_KEY) else f_lbl)

    def num_or_blank(r, c, v, fmt):
        if pd.isna(v):
            ws.write_blank(r, c, None, fmt)
        else:
            ws.write_number(r, c, float(v), fmt)

    def ref(r, c):
        return xl_rowcol_to_cell(r, c)

    def fr_formula(tot_cell, cap_expr):
        return f'=IF(N({cap_expr})=0,"",{tot_cell}/{cap_expr})'

    # Potongan kriteria SUMIFS (dipakai ulang di semua kolom)
    q_rng, cat_rng, key_rng = rng("Quantity"), rng("Merchandise Category 2"), rng("LPD Key")
    typ_rng, flag_rng, rem_rng = rng("Order Type Description"), rng("Unconfirmed Flag"), rng("Remark")
    excl = ",".join(f'{typ_rng},"<>{t}"' for t in EXCLUDED_TYPES)
    not_wc = f'{rem_rng},"<>{WC_PATTERN}"'
    not_bis = ",".join(f'{rem_rng},"<>{p}"' for p in BIS_PATTERNS)

    for i, row in m.iterrows():
        c = i + 1
        num_or_blank(R_WD, c, row["wd"], f_wd)
        ws.write_string(R_HALF, c, row["label_half"], f_hdr)
        ws.write_number(R_KEY, c, int(row["key"]), f_key)
        num_or_blank(R_CAP, c, row["cap"], f_int)

        keycell = xl_rowcol_to_cell(R_KEY, c, row_abs=True)
        nc_f = (
            f'SUMIFS({q_rng},{cat_rng},"{CAP_CATEGORY}",{key_rng},{keycell},'
            f'{excl},{typ_rng},"<>{COMPONENT_TYPE}"'
        )
        ws.write_formula(R_ACT, c, f'={nc_f},{flag_rng},"<>Y",{not_wc},{not_bis})', f_int, row["actual"])
        ws.write_formula(R_UNC, c, f'={nc_f},{flag_rng},"Y",{not_wc},{not_bis})', f_int, row["uncon"])
        ws.write_formula(
            R_CKD, c, f'=SUMIFS({q_rng},{key_rng},{keycell},{typ_rng},"{COMPONENT_TYPE}")', f_int, row["ckd"]
        )
        ws.write_formula(R_WC, c, f'={nc_f},{rem_rng},"{WC_PATTERN}")', f_int, row["wc"])
        bis_f = "+".join(f'{nc_f},{rem_rng},"{p}",{not_wc})' for p in BIS_PATTERNS)
        ws.write_formula(R_BIS, c, f"={bis_f}", f_int, row["bis"])

        parts = "+".join(ref(r, c) for r in (R_ACT, R_UNC, R_CKD, R_WC, R_BIS))
        ws.write_formula(R_TOT, c, f"={parts}", f_int_b, row["total"])
        ws.write_formula(
            R_FR, c, fr_formula(ref(R_TOT, c), ref(R_CAP, c)), f_pct,
            "" if pd.isna(row["fr"]) else float(row["fr"]),
        )

    # Header bulan + total/FR per bulan (digabung per grup bulan)
    for _, g in m.groupby("grp", sort=False):
        c1, c2 = g.index[0] + 1, g.index[-1] + 1
        label = g["label_month"].iloc[0]
        tot_rng = f"{ref(R_TOT, c1)}:{ref(R_TOT, c2)}"
        cap_rng = f"{ref(R_CAP, c1)}:{ref(R_CAP, c2)}"
        mtot_val = float(g["total"].sum())
        gcap = g["cap"].sum()
        mfr_val = "" if not gcap else mtot_val / float(gcap)

        if c1 == c2:
            ws.write_string(R_MONTH, c1, label, f_hdr)
            ws.write_formula(R_MTOT, c1, f"=SUM({tot_rng})", f_int_b, mtot_val)
            ws.write_formula(R_MFR, c1, f'=IF(SUM({cap_rng})=0,"",{ref(R_MTOT, c1)}/SUM({cap_rng}))', f_pct_b, mfr_val)
        else:
            ws.merge_range(R_MONTH, c1, R_MONTH, c2, label, f_hdr)
            ws.merge_range(R_MTOT, c1, R_MTOT, c2, "", f_int_b)
            ws.write_formula(R_MTOT, c1, f"=SUM({tot_rng})", f_int_b, mtot_val)
            ws.merge_range(R_MFR, c1, R_MFR, c2, "", f_pct_b)
            ws.write_formula(R_MFR, c1, f'=IF(SUM({cap_rng})=0,"",{ref(R_MTOT, c1)}/SUM({cap_rng}))', f_pct_b, mfr_val)

    # Kolom Total
    ws.merge_range(R_MONTH, tc, R_KEY, tc, "Total", f_hdr)
    ws.write_blank(R_WD, tc, None, f_blank)
    for r, key in [(R_CAP, "cap"), (R_ACT, "actual"), (R_UNC, "uncon"), (R_CKD, "ckd"),
                   (R_WC, "wc"), (R_BIS, "bis"), (R_TOT, "total")]:
        ws.write_formula(r, tc, f"=SUM({ref(r, 1)}:{ref(r, n)})", f_int_b, float(tot[key]))
    ws.write_formula(R_MTOT, tc, f"={ref(R_TOT, tc)}", f_int_b, float(tot["total"]))
    ws.write_formula(
        R_FR, tc, fr_formula(ref(R_TOT, tc), ref(R_CAP, tc)), f_pct_b,
        "" if pd.isna(tot["fr"]) else float(tot["fr"]),
    )
    ws.write_blank(R_MFR, tc, None, f_blank)

    ws.set_column(0, 0, 32)
    ws.set_column(1, tc, 11.5)
    ws.freeze_panes(R_CAP, 1)


def to_excel_bytes(df, df_qty_report, df_dash_only, orig_cols=None, pivot=None):
    import xlsxwriter

    orig = set(orig_cols or [])
    buf = io.BytesIO()
    workbook = xlsxwriter.Workbook(
        buf,
        {"in_memory": True, "strings_to_formulas": False, "strings_to_urls": False},
    )

    base = {"font_size": 9, "align": "center", "valign": "vcenter"}
    formats = {
        "body": workbook.add_format(base),
        "date": workbook.add_format({**base, "num_format": "m/d/yyyy"}),
        "header": {
            color: workbook.add_format({**base, "bold": True, "text_wrap": True, "bg_color": color})
            for color in (GRAY_HEADER, BLUE_HEADER)
        },
    }

    # Sheet utama: abu-abu = kolom asli ZRSD1013, biru = kolom baru
    main_colors = {c: (GRAY_HEADER if c in orig else BLUE_HEADER) for c in df.columns}
    _write_styled_sheet(workbook, "Sheet1", df, main_colors, formats)
    if pivot is not None:
        _write_pivot_sheet(workbook, pivot, df)
    _write_styled_sheet(workbook, "Qty Mismatch Report", df_qty_report, {}, formats)
    _write_styled_sheet(workbook, "Dashboard Not in SAP", df_dash_only, {}, formats, date_like=True)

    workbook.close()
    return buf.getvalue()


def for_display(d, n=500):
    """Siapkan DataFrame untuk st.dataframe (hindari error tipe campuran)."""
    out = d.head(n).copy()
    for c in out.select_dtypes(include=["object", "string"]).columns:
        out[c] = out[c].map(lambda v: "" if pd.isna(v) else str(v))
    return out


# =========================================================
# UI STREAMLIT
# =========================================================
st.set_page_config(page_title="ZRSD1013 Cleaner", page_icon="📦", layout="wide")
st.title("📦 ZRSD1013 Cleaner")
st.caption("Bersihkan export ZRSD1013, lookup Dashboard & CPR, bandingkan Qty / CRD / PODD / DRC / MDP / SDP.")

with st.sidebar:
    st.header("Upload file")
    sap_new = st.file_uploader(
        "ZRSD1013 New (utama)", type=["xlsx", "xlsb", "xls"], key="pgd_zrsd_new",
        help="File terbaru. Jika line order yang sama ada di Old, data New diprioritaskan.",
    )
    sap_old = st.file_uploader(
        "ZRSD1013 Old (opsional)", type=["xlsx", "xlsb", "xls"], key="pgd_zrsd_old",
        help="Data historis. Header lama otomatis disamakan; line yang hanya ada di Old tetap dipertahankan.",
    )
    # Urutan ini eksplisit, bukan berdasarkan nama file atau urutan upload.
    sap_files = [f for f in (sap_old, sap_new) if f is not None]
    st.caption(f"{len(sap_files)}/2 file ZRSD1013 dipilih (minimal 1 file).")
    dash_file = st.file_uploader("Dashboard (opsional)", type=["xlsx", "xlsb", "xls"])
    remark_file = st.file_uploader("Remark tambahan (opsional, kolom: Remark, SO)", type=["xlsx", "xls"])
    so_attr_file = st.file_uploader(
        "Upload Master data SAP",
        type=["xlsx", "xls"],
        help="Kolom: SO, RFID, Shipment Method, Dev. Type, Season, Packing Type (opsional).",
    )
    cap_file = st.file_uploader(
        "Upload Master Capacity",
        type=["xlsx", "xls"],
        help="Kolom: Period Key, Month, Year, Bucket, Working Days, Capacity. Dipakai untuk sheet 'Capacity Pivot' (Finished Goods saja).",
    )
    cpr_text = st.text_area(
        "Model No CPR (paste: satu per baris atau menyamping)",
        height=180,
        placeholder="GWD59\nOQI15\n\natau: GWD59, OQI15",
    )
    st.divider()
    include_booking = st.checkbox("Tambahkan Vendor Booking KPI (opsional)", value=False)
    booking_ready = True
    if include_booking:
        from utils import vendor_booking_kpi as booking_kpi

        pts_files = st.file_uploader(
            "FlexView_PTS / PTS hasil pivot (wajib)",
            type=booking_kpi.UPLOAD_TYPES, accept_multiple_files=True,
            key="pgd_booking_pts", help="File mentah atau hasil Pivot FlexView_PTS.",
        )
        plan_files = st.file_uploader(
            "Export Plan (wajib)", type=booking_kpi.UPLOAD_TYPES,
            accept_multiple_files=True, key="pgd_booking_plan",
        )
        fv_files = st.file_uploader(
            "FlexView_PGDVendorBooking (wajib)", type=booking_kpi.UPLOAD_TYPES,
            accept_multiple_files=True, key="pgd_booking_fv",
        )
        with st.expander("Pengaturan Vendor Booking KPI"):
            booking_today = pd.Timestamp(st.date_input("Tanggal acuan", value=datetime.date.today(), key="pgd_booking_today"))
            booking_lead = st.number_input(
                "Max Booking = ECRD minus (hari)", min_value=0,
                value=booking_kpi.DEFAULT_LEAD_DAYS, key="pgd_booking_lead",
            )
            booking_keys = st.text_area(
                "Kata kunci LSP 3PL (satu per baris)",
                value="\n".join(booking_kpi.DEFAULT_3PL_KEYS), key="pgd_booking_keys",
            )
            booking_excluded = st.multiselect(
                "Status PTS yang dikeluarkan", ["Rejected", "Active", "Accepted"],
                default=booking_kpi.DEFAULT_EXCLUDED_STATUS, key="pgd_booking_excluded",
            )
        booking_ready = all((pts_files, plan_files, fv_files))
        if not booking_ready:
            st.info("Upload ketiga jenis file untuk mengaktifkan proses Vendor Booking KPI.")
    run = st.button(
        "Proses", type="primary",
        disabled=not (1 <= len(sap_files) <= 2 and booking_ready),
        use_container_width=True,
    )
    st.caption("Sheet pertama dari tiap file yang dibaca. Kolom CPR = Y jika Model No ada di daftar.")

if run and 1 <= len(sap_files) <= 2 and booking_ready:
    log = []
    try:
        with st.spinner("Memproses data..."):
            df_raw = read_zrsd_files(sap_files, log)
            df_dash_in = read_excel_file(dash_file) if dash_file else None
            cpr_models = parse_model_list(cpr_text)
            remark_in = read_excel_file(remark_file) if remark_file else None
            so_attr_in = read_excel_file(so_attr_file) if so_attr_file else None

            result = clean_data(
                df_raw, df_dash_in, cpr_models, remark_in, so_attr_in, log,
                include_booking=include_booking,
            )
            if include_booking:
                cfg = booking_kpi.KpiConfig(
                    lead_days=int(booking_lead),
                    keys_3pl=tuple(k.strip() for k in booking_keys.splitlines() if k.strip()),
                    excluded_status=tuple(booking_excluded),
                    today=booking_today,
                )
                summary, detail, report = booking_kpi.enrich_cleaner(
                    result.pop("booking_rows"), plan_files, fv_files, pts_files, cfg,
                )
                booking_cols = [
                    "Ex-Plan", "PTS", "Issue Date", "Estimated Cargo Ready Date",
                    "PTS Status", "Max Booking", "Vendor's Booking KPI",
                    "Vendor's Booking Ontime Qty", "LSP Remark", "LSP", "Mode", "Match Status",
                ]
                main = result["df"].drop(columns=booking_cols, errors="ignore").copy()
                for col in booking_cols:
                    main[col] = summary[col].to_numpy()
                result["df"] = main
                result["orig_cols"] = [c for c in result["orig_cols"] if c not in booking_cols]
                missing = main.isna().sum()
                result["missing_summary"] = missing[missing > 0]
                parts = booking_kpi.split_by_remark(detail)
                # Reports remain available for review in Streamlit, not in the Excel output.
                reports = {}
                for name, part in parts.items():
                    reports[f"Booking Detail {name}"] = part
                    reports[f"Booking Daily {name}"] = booking_kpi.daily_kpi(part, cfg.today)
                reports["PTS Match"] = report
                result["booking_reports"] = reports
                result["booking_daily"] = booking_kpi.daily_kpi(parts[booking_kpi.REMARK_3PL], cfg.today)
                result["booking_today"] = cfg.today
                result["booking_lead"] = cfg.lead_days
                log.append(
                    f"Vendor Booking KPI: {len(detail):,} baris detail PTS, "
                    f"{len(main):,} baris Sheet1 (jumlah baris dan Quantity SAP tetap); "
                    f"{int(summary['LSP Remark'].eq(booking_kpi.REMARK_3PL).sum()):,} baris dengan data Booking 3PL."
                )
                if len(summary[summary["Vendor's Booking KPI"] == "MIXED"]):
                    log.append("Vendor Booking KPI: MIXED = satu line memiliki status booking berbeda; lihat Booking Detail di tab Vendor Booking KPI.")
                n_check = int((report["Match Status"] != booking_kpi.R_OK).sum())
                if n_check:
                    log.append(f"PERINGATAN: {n_check:,} PTS perlu diperiksa di laporan PTS Match pada tab Vendor Booking KPI.")
            cap_in = read_excel_file(cap_file) if cap_file else None
            result["pivot"] = build_capacity_pivot(result["df"], cap_in, log.append)
            result["excel"] = to_excel_bytes(
                result["df"], result["qty_report"], result["dash_only"], result["orig_cols"], result["pivot"],
            )
            result["log"] = log
            result["shape_awal"] = df_raw.shape
            result["sap_files"] = [f"{role}: {uploaded.name}" for role, uploaded in (("Old", sap_old), ("New", sap_new)) if uploaded is not None]
            result["stamp"] = datetime.datetime.now().strftime("%Y%m%d_%H%M")
            st.session_state["pgd_cleaner_result"] = result
    except ValueError as e:
        st.error(str(e))
        st.session_state.pop("pgd_cleaner_result", None)
    except Exception as e:
        st.error("Terjadi error saat memproses data.")
        st.exception(e)
        st.session_state.pop("pgd_cleaner_result", None)

if "pgd_cleaner_result" in st.session_state:
    res = st.session_state["pgd_cleaner_result"]
    df = res["df"]

    if res.get("sap_files"):
        st.caption("Sumber ZRSD1013: " + " + ".join(res["sap_files"]))
    for msg in res.get("log", []):
        if msg.startswith("PERINGATAN:"):
            st.warning(msg)
        elif msg.startswith("Overlap ZRSD1013:"):
            st.info(msg)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Baris awal", f"{res['shape_awal'][0]:,}")
    c2.metric("Baris final", f"{df.shape[0]:,}")
    c3.metric("Kolom final", f"{df.shape[1]:,}")
    c4.metric("Baris duplikat", f"{res['dup_count']:,}")

    st.download_button(
        "⬇️ Download hasil (Excel)",
        data=res["excel"],
        file_name=f"ZRSD1013_cleaned_{res['stamp']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    tab_names = ["Hasil", "Ringkasan Compare", "Capacity Pivot", "Qty Mismatch Report", "Dashboard Not in SAP", "Log"]
    if res.get("booking_reports"):
        tab_names.append("Vendor Booking KPI")
    tabs = st.tabs(tab_names)
    tab_data, tab_sum, tab_cap, tab_qty, tab_dash, tab_log = tabs[:6]

    if res.get("booking_reports"):
        with tabs[6]:
            st.caption(
                f"Tanggal acuan {res['booking_today']:%m/%d/%Y}; "
                f"Max Booking = ECRD / Ex-Plan / PODD - {res['booking_lead']} hari. "
                "KPI harian dan 12 kolom booking di Sheet1 hanya untuk 3PL. Preview detail semua LSP tersedia untuk pengecekan."
            )
            daily = res["booking_daily"]
            due_qty = daily["Total_Qty"].sum()
            ontime_qty = daily["Ontime_Qty"].sum()
            m1, m2, m3 = st.columns(3)
            m1.metric("Total Qty jatuh tempo", f"{due_qty:,.0f}")
            m2.metric("Ontime Qty", f"{ontime_qty:,.0f}")
            m3.metric("Booking KPI", f"{ontime_qty / due_qty:.1%}" if due_qty else "—")
            st.dataframe(for_display(daily), use_container_width=True, hide_index=True)
            report_name = st.selectbox("Laporan Booking (preview saja)", list(res["booking_reports"]), key="pgd_booking_report")
            st.dataframe(for_display(res["booking_reports"][report_name]), use_container_width=True, hide_index=True)
            st.caption("Baris SAP Non 3PL dan Unknown tetap ada, tetapi kolom booking kosong. Jika satu line memiliki PTS 3PL dan Non 3PL, hanya bagian 3PL yang masuk ke Sheet1.")

    with tab_data:
        view = df
        f1, f2, f3 = st.columns(3)
        f4, f5, _ = st.columns(3)
        if "Qty Compare" in df.columns:
            sel = f1.multiselect("Qty Compare", sorted(df["Qty Compare"].dropna().unique()))
            if sel:
                view = view[view["Qty Compare"].isin(sel)]
        if "CRD Compare" in df.columns:
            sel = f2.multiselect("CRD Compare", sorted(df["CRD Compare"].dropna().unique()))
            if sel:
                view = view[view["CRD Compare"].isin(sel)]
        gap_cols = [c for c in ["Has GAP MDP", "Has GAP SDP"] if c in df.columns]
        if gap_cols:
            sel = f3.multiselect("Punya GAP (MDP/SDP)", gap_cols)
            if sel:
                mask = view[sel].any(axis=1)
                view = view[mask]
        if "PODD Compare" in df.columns:
            sel = f4.multiselect("PODD Compare", sorted(df["PODD Compare"].dropna().unique()))
            if sel:
                view = view[view["PODD Compare"].isin(sel)]
        if "DRC Prd Compare" in df.columns:
            sel = f5.multiselect("DRC Prd Compare", sorted(df["DRC Prd Compare"].dropna().unique()))
            if sel:
                view = view[view["DRC Prd Compare"].isin(sel)]
        st.write(f"Menampilkan {min(len(view), 500):,} dari {len(view):,} baris (preview maks 500; file Excel berisi semua).")
        st.dataframe(for_display(view), use_container_width=True, height=500)

    with tab_sum:
        s1, s2 = st.columns(2)
        if "Qty Compare" in df.columns:
            s1.subheader("Qty Compare")
            s1.dataframe(df["Qty Compare"].value_counts().rename("Jumlah").to_frame(), use_container_width=True)
        if "CRD Compare" in df.columns:
            s2.subheader("CRD Compare")
            s2.dataframe(df["CRD Compare"].value_counts().rename("Jumlah").to_frame(), use_container_width=True)
        h1, h2 = st.columns(2)
        for col_ui, name in [(h1, "PODD Compare"), (h2, "DRC Prd Compare")]:
            if name in df.columns:
                col_ui.subheader(name)
                col_ui.dataframe(df[name].value_counts().rename("Jumlah").to_frame(), use_container_width=True)
        g1, g2 = st.columns(2)
        for col_ui, name in [(g1, "Has GAP MDP"), (g2, "Has GAP SDP")]:
            if name in df.columns:
                col_ui.subheader(name)
                col_ui.dataframe(df[name].value_counts().rename("Jumlah").to_frame(), use_container_width=True)
        st.subheader("Kolom dengan missing value")
        ms = res["missing_summary"]
        if ms.empty:
            st.write("Tidak ada missing value.")
        else:
            st.dataframe(ms.rename("Jumlah kosong").to_frame(), use_container_width=True)

    with tab_cap:
        if res.get("pivot") is None:
            st.info("Upload Master Capacity (Period Key, Working Days, Capacity) di sidebar, lalu klik **Proses**.")
        else:
            st.caption(
                f"{CAP_LABEL}: Merchandise Category 2 = {CAP_CATEGORY}, Order Type bukan {COMPONENT_TYPE}. "
                f"CKD-LPD: {COMPONENT_TYPE}. FOC / Sales Sample / Replenishment tidak dihitung. "
                "Di Excel, sheet 'Capacity Pivot' berisi rumus SUMIFS ke Sheet1."
            )
            st.dataframe(res["pivot"]["display"], use_container_width=True)

    with tab_qty:
        st.write(f"{len(res['qty_report']):,} baris")
        st.dataframe(for_display(res["qty_report"]), use_container_width=True)

    with tab_dash:
        st.write(f"{len(res['dash_only']):,} baris")
        st.dataframe(for_display(res["dash_only"]), use_container_width=True)

    with tab_log:
        if res["log"]:
            for msg in res["log"]:
                st.write(f"- {msg}")
        else:
            st.write("Tidak ada peringatan.")
else:
    st.info("Upload ZRSD1013 New dan/atau Old di sidebar, lalu klik **Proses**.")
