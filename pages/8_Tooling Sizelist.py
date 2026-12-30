from utils.auth import require_login

require_login()

# ==========================================
# 8_Tooling Sizelist.py — PGD Apps (v16)
# CHANGELOG v16:
#   - FIX: Prioritas warna Cancel (purple) > New (red) > cfm (black)
#     sama untuk Data dan ketiga sheet subtotal. Grouping, Remark,
#     tanggal, dan penjumlahan quantity tetap seperti v15.
#   - PERF: Format Excel dipakai ulang per warna/tipe dan setiap
#     sheet detail/subtotal ditulis sekali (tanpa to_excel berulang).
#   - FIX: Empat metric SO di Summary menghitung SO unik yang valid
#     setelah normalisasi; jumlah baris ditampilkan terpisah.
#     New (Forced) tetap hanya SO yang New karena override manual.
#   - NEW: Deteksi kolom Article (prioritas) atau Material sebagai
#     alternatif; filter prefix FG/HS tetap sama.
#   - NEW: Nama file output mengikuti nama upload dengan prefix Tooling_.
#   - NEW: Header semua sheet abu-abu, bold, dan wrap text.
# CHANGELOG v15:
#   - NEW: Input "Force New" — daftar Sales Order yang dipaksa jadi
#     Remark "New" walau tidak memenuhi aturan normal
#     (Document Date >= NEW_ORDER_DATE, LPD kosong, Working Status == 10).
#     Hanya Remark yang berubah; CRD/PD/LPD dari file TIDAK diubah.
#     Karena Remark menentukan suffix _new/_cfm, sheet Sizes,
#     CRD_Mth_Sizes dan CRDPD_Mth_Sizes otomatis konsisten.
#   - NEW: Validasi SO yang ada di Cancel DAN Force New sekaligus.
#   - NEW: Debug & Summary menampilkan jumlah New dari aturan vs dipaksa,
#     plus peringatan jika SO Force New tidak ada di data.
#   - CHG: normalize_so() dipindah ke atas; kolom _SO_str dibuat sebelum
#     Remark.
# CHANGELOG v14:
#   - FIX: write_sheet sekarang cek np.isfinite() sebelum write_number.
#     Sebelumnya hanya cek pd.isna(val), yang TIDAK menangkap nilai
#     inf / -inf. Kalau ada inf di kolom numerik (Order Quantity /
#     UK_*), xlsxwriter melempar TypeError saat export ("Number is
#     NaN or Inf which is not supported in Excel"). Sekarang nilai
#     inf/-inf ditulis sebagai cell kosong, bukan bikin crash.
#   - NEW: Blok DEBUG 4 (find_bad_values) — mendeteksi & menampilkan
#     semua cell inf/-inf sebelum proses export, lengkap dengan
#     sheet, baris, kolom, dan nilai aslinya, supaya sumber masalah
#     bisa dilacak dari datanya, bukan cuma ditutupi saat export.
# CHANGELOG v13:
#   - FIX: Sheet "Sizes" sekarang di-group berdasarkan
#     ["Document Date", "Remark"], bukan "Document Date" saja.
#     Sebelumnya baris "New" dan "cfm" dengan Document Date yang
#     sama bisa tercampur dalam 1 subtotal, sehingga hasil New/cfm
#     dan pewarnaan di sheet "Sizes" bisa berbeda dari
#     "CRD_Mth_Sizes" / "CRDPD_Mth_Sizes" (yang key-nya sudah
#     otomatis memisah Remark lewat suffix "_new"/"_cfm").
#     Sekarang ketiga sheet subtotal memakai aturan yang sama:
#     grup tidak pernah mencampur baris New dan cfm.
# ==========================================
import re
import pandas as pd
import numpy as np
import streamlit as st
from io import BytesIO
from pathlib import Path

# ================= Config =================
REQUIRED_COLS = ["Sales Order", "Document Date", "Order Quantity",
                 "CRD", "PD", "LPD", "Working Status"]
ARTICLE_COLS = ("Article", "Material")
ARTICLE_PREFIXES = ("FG", "HS")
WS_NEW_VALUE = 10
DATE_COLS = ["Document Date", "LPD", "CRD", "PD"]

# ==========================================
st.set_page_config(page_title="PGD Apps — Tooling Sizelist", page_icon="📊", layout="wide")
st.title("📊 PGD Tooling Sizelist — Subtotal Generator (v16)")


# ================= Helpers (global) =================
def normalize_so(val) -> str:
    """Normalize SO ke string bersih — handle float artifact '11184283.0' → '11184283'."""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


def parse_so_list(text: str) -> list[str]:
    """Pecah input SO (koma ATAU baris baru), bersihkan, dan buang duplikat (urutan dijaga)."""
    items = [normalize_so(s) for s in re.split(r"[,\n\r]+", text) if s.strip()]
    return list(dict.fromkeys(items))


# ================= Upload & Input =================
uploaded = st.file_uploader("📤 Upload file Excel (SAP/In-house Sizelist)", type=["xlsx", "xls"])
if uploaded is None:
    st.info("⬆️ Silakan upload file Excel terlebih dahulu sebelum melanjutkan.")
    st.stop()

st.markdown("""
### 📘 Format File Excel Wajib
Pastikan file memiliki kolom berikut:

| Kolom Wajib        | Keterangan                                                   |
|--------------------|--------------------------------------------------------------|
| **Sales Order**     | Nomor SO unik                                                |
| **Document Date**   | Tanggal dokumen order                                       |
| **Article / Material** | Kode artikel dengan prefix **FG** atau **HS** (salah satu kolom wajib) |
| **Order Quantity**  | Jumlah order                                                |
| **CRD**             | Customer Request Date                                       |
| **PD**              | Planned Date                                                |
| **LPD**             | Latest Planned Date                                         |
| **Working Status**  | Status pengerjaan (wajib untuk deteksi "New")               |
| **UK_***            | Kolom ukuran (size breakdown)                               |
""")

# ================= Baca & Validasi =================
df_raw = pd.read_excel(uploaded)

article_col = next((c for c in ARTICLE_COLS if c in df_raw.columns), None)
missing_cols = [c for c in REQUIRED_COLS if c not in df_raw.columns]
if article_col is None:
    missing_cols.append("Article atau Material")
if missing_cols:
    st.error(f"❌ Kolom berikut tidak ditemukan di file: **{', '.join(missing_cols)}**")
    st.stop()

with st.expander("🔍 DEBUG 1: Info Data Mentah (sebelum filter)", expanded=False):
    st.write(f"**Total rows awal:** {len(df_raw)}")
    st.write(f"**Kolom:** {list(df_raw.columns)}")
    st.write(f"**Sample {article_col}:**", df_raw[article_col].head(10).tolist())
    st.write("**Working Status (value counts):**")
    st.write(df_raw["Working Status"].value_counts())
    st.write("**Document Date sample:**")
    st.write(df_raw["Document Date"].head(10))

# Filter kode Article/Material FG / HS (Article diprioritaskan)
before = len(df_raw)
df = df_raw[df_raw[article_col].astype(str).str.startswith(ARTICLE_PREFIXES)].copy()
st.info(f"✅ Filter {article_col} {'/'.join(ARTICLE_PREFIXES)}: {before} rows → {len(df)} rows")

if df.empty:
    st.error(f"❌ Tidak ada data setelah filter {article_col}. Periksa kolom {article_col} di file kamu.")
    st.stop()

# ================= Input Eksekusi =================
st.subheader("⚙️ Pengaturan Eksekusi")
new_order_date = st.date_input("Tanggal New Order terakhir *wajib diisi*", value=None)

cancel_sos_input = st.text_area(
    "Daftar Sales Order Cancel (pisahkan dengan koma ATAU baris baru):",
    placeholder="contoh:\n11184283\n11185888\n11327194\natau: 11184283, 11185888, 11327194"
)

# ✅ NEW v15: paksa SO tertentu jadi "New" walau tidak sesuai aturan
force_new_input = st.text_area(
    "Daftar Sales Order yang dipaksa jadi NEW (pisahkan dengan koma ATAU baris baru):",
    placeholder="contoh:\n11190001\n11190002\natau: 11190001, 11190002",
    help="SO di daftar ini akan selalu diberi Remark 'New', meskipun Document Date / "
         "LPD / Working Status tidak memenuhi aturan. CRD, PD, dan LPD tetap dari file."
)

if not st.button("🚀 Execute Generate"):
    st.stop()

if not new_order_date:
    st.error("❌ Silakan isi tanggal New Order terlebih dahulu.")
    st.stop()

NEW_ORDER_DATE = pd.to_datetime(new_order_date)

# Split koma DAN newline — support paste multi-baris
cancel_sos: list[str] = parse_so_list(cancel_sos_input)
force_new_sos: list[str] = parse_so_list(force_new_input)  # ✅ NEW v15
cancel_set = set(cancel_sos)
force_new_set = set(force_new_sos)

# ✅ NEW v15: SO tidak boleh ada di Cancel dan Force New sekaligus
overlap = cancel_set & force_new_set
if overlap:
    st.error(f"❌ SO ada di daftar Cancel DAN Force New sekaligus: {', '.join(sorted(overlap))}. "
             f"Hapus dari salah satu daftar lalu jalankan ulang.")
    st.stop()

st.success(f"✅ NEW_ORDER_DATE: **{NEW_ORDER_DATE.strftime('%Y-%m-%d')}**")
if cancel_sos:
    st.warning(f"⚠️ Cancel SO yang akan ditandai ({len(cancel_sos)} SO): {', '.join(cancel_sos)}")
else:
    st.info("ℹ️ Tidak ada SO Cancel yang dimasukkan.")

if force_new_sos:
    st.warning(f"🔴 SO yang dipaksa jadi New ({len(force_new_sos)} SO): {', '.join(force_new_sos)}")
else:
    st.info("ℹ️ Tidak ada SO Force New yang dimasukkan.")

# ================= Normalisasi Tanggal =================
for col in DATE_COLS:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")

# ================= Normalisasi Kolom Numerik (Order Quantity & UK_*) =================
# String/simbol aneh (mis. "#DIV/0!", teks, dsb.) akan berubah jadi NaN
# lewat errors="coerce", lalu di-isi 0. Ini mencegah nilai non-numerik
# ikut ke perhitungan sum() di make_subtotal() dan berujung jadi inf.
size_cols_raw = [c for c in df.columns if re.match(r'(?i)^UK_', str(c))]
numeric_candidates = ["Order Quantity"] + size_cols_raw
for col in numeric_candidates:
    df[col] = pd.to_numeric(df[col], errors="coerce")
    # tandai apakah ada nilai non-finite (inf/-inf) sebelum di-fillna
    non_finite_mask = ~np.isfinite(df[col].fillna(0))
    if non_finite_mask.any():
        st.warning(f"⚠️ Kolom '{col}': {non_finite_mask.sum()} nilai tidak wajar (inf/-inf) ditemukan & dinolkan.")
        df.loc[non_finite_mask, col] = 0
    df[col] = df[col].fillna(0)

# Normalisasi kolom SO di dataframe agar cocok saat compare
# (✅ v15: dibuat lebih awal karena dipakai untuk Force New)
df["_SO_str"] = df["Sales Order"].apply(normalize_so)

# ================= DEBUG 2 =================
with st.expander("🔍 DEBUG 2: Kondisi Sebelum Remark Dibuat", expanded=True):
    st.write(f"**NEW_ORDER_DATE:** {NEW_ORDER_DATE}")

    ws_numeric_debug = pd.to_numeric(df["Working Status"], errors="coerce").fillna(-1)
    lpd_null = df["LPD"].isna()
    cond1 = df["Document Date"] >= NEW_ORDER_DATE
    cond2 = lpd_null
    cond3 = ws_numeric_debug == WS_NEW_VALUE

    st.write("### 🎯 Ringkasan Kondisi:")
    st.write(f"- Cond 1 (Doc Date >= NEW): **{cond1.sum()}** rows")
    st.write(f"- Cond 2 (LPD null): **{cond2.sum()}** rows")
    st.write(f"- Cond 3 (WS == {WS_NEW_VALUE}): **{cond3.sum()}** rows")
    st.write(f"- **Akan jadi 'New' dari aturan: {(cond1 & cond2 & cond3).sum()} rows**")
    st.write(f"- **Force New (manual): {df['_SO_str'].isin(force_new_set).sum()} rows**")

    debug_df = pd.DataFrame({
        "Sales Order": df["Sales Order"],
        "Doc Date": df["Document Date"],
        "Doc >= NEW?": cond1,
        "LPD": df["LPD"],
        "LPD null?": cond2,
        "WS (raw)": df["Working Status"],
        "WS numeric": ws_numeric_debug,
        f"WS == {WS_NEW_VALUE}?": cond3,
    })
    st.dataframe(debug_df.head(20), use_container_width=True)

# ================= Remark =================
if "Remark" in df.columns:
    df.drop(columns=["Remark"], inplace=True)

ws_numeric = pd.to_numeric(df["Working Status"], errors="coerce").fillna(-1)
rule_new = (
    (df["Document Date"] >= NEW_ORDER_DATE)
    & (df["LPD"].isna())
    & (ws_numeric == WS_NEW_VALUE)
)
# ✅ NEW v15: SO yang dipaksa New (mengabaikan aturan di atas)
forced_new = df["_SO_str"].isin(force_new_set)

remark_values = np.where(rule_new | forced_new, "New", "cfm")
ins_pos = df.columns.get_loc("Document Date") + 1
df.insert(ins_pos, "Remark", remark_values)

with st.expander("🔍 DEBUG 3: Hasil Remark", expanded=True):
    st.write("**Distribusi Remark:**")
    st.write(pd.Series(remark_values).value_counts())
    st.write(f"- New dari aturan: **{int(rule_new.sum())}** rows")
    st.write(f"- New karena dipaksa (tidak memenuhi aturan): **{int((forced_new & ~rule_new).sum())}** rows")
    not_found = sorted(force_new_set - set(df["_SO_str"]))
    if not_found:
        st.warning(f"⚠️ SO Force New tidak ditemukan di data (setelah filter {article_col}): {', '.join(not_found)}")
    st.dataframe(df[["Sales Order", "Document Date", "LPD", "Working Status", "Remark"]].head(20))

# ================= Isi LPD Kosong =================
# Catatan: Remark sudah ditetapkan di atas, jadi pengisian LPD tidak
# mengubah status New/cfm. LPD yang sudah terisi di file tidak diubah.
if {"CRD", "PD", "LPD"}.issubset(df.columns):
    mask_lpd_null = df["LPD"].isna()
    row_min = pd.concat([df["CRD"], df["PD"]], axis=1).min(axis=1, skipna=True)
    df.loc[mask_lpd_null, "LPD"] = row_min[mask_lpd_null]
    st.info(f"✅ LPD kosong diisi dengan min(CRD, PD): {mask_lpd_null.sum()} rows")

# ================= Helpers =================
def insert_after(df: pd.DataFrame, after_col: str, new_col: str, values) -> None:
    pos = df.columns.get_loc(after_col) + 1
    df.insert(pos, new_col, values)

def bucket_day(day_series: pd.Series) -> np.ndarray:
    day = day_series.values
    return np.where(day >= 24, "30",
           np.where(day >= 16, "23",
           np.where(day >= 8,  "15",
           np.where(day >= 1,  "07", None))))

# ================= CRD_Mth & CRDPD_Mth =================
if "CRD" in df.columns:
    YM_CRD   = df["CRD"].dt.strftime("%Y%m")
    Day_CRD  = df["CRD"].dt.day
    Cls_CRD  = pd.Series(bucket_day(Day_CRD), index=df.index)
    Rem      = df["Remark"].str.lower().fillna("cfm")
    CRD_Mth  = YM_CRD.fillna("") + Cls_CRD.fillna("") + "_" + Rem
    insert_after(df, "CRD",       "YM_CRD",    YM_CRD)
    insert_after(df, "YM_CRD",    "Day_CRD",   Day_CRD)
    insert_after(df, "Day_CRD",   "Class_CRD", Cls_CRD)
    insert_after(df, "Class_CRD", "CRD_Mth",   CRD_Mth)

if "LPD" in df.columns:
    YM_LPD    = df["LPD"].dt.strftime("%Y%m")
    Day_LPD   = df["LPD"].dt.day
    Cls_LPD   = pd.Series(bucket_day(Day_LPD), index=df.index)
    Rem       = df["Remark"].str.lower().fillna("cfm")
    CRDPD_Mth = YM_LPD.fillna("") + Cls_LPD.fillna("") + "_" + Rem
    insert_after(df, "LPD",        "YM_CRDPD",   YM_LPD)
    insert_after(df, "YM_CRDPD",   "Day_CRDPD",  Day_LPD)
    insert_after(df, "Day_CRDPD",  "Class_CRDPD", Cls_LPD)
    insert_after(df, "Class_CRDPD","CRDPD_Mth",  CRDPD_Mth)

# ================= Subtotal Builder =================
size_cols  = [c for c in df.columns if re.match(r'(?i)^UK_', str(c))]
order_cols = ["Order Quantity"] + size_cols

def status_color(has_new: bool, has_cancel: bool) -> str:
    """Prioritas warna yang sama untuk detail dan subtotal."""
    return "purple" if has_cancel else ("red" if has_new else "black")


def make_subtotal(df: pd.DataFrame, group_cols) -> tuple[pd.DataFrame, list[str]]:
    """
    Bangun subtotal per grup.

    group_cols bisa berupa 1 kolom (str) atau beberapa kolom (list).
    PENTING: agar aturan New/cfm & pewarnaan konsisten antar sheet,
    "Remark" HARUS selalu ikut jadi bagian dari group key (baik secara
    eksplisit lewat group_cols, maupun implisit lewat key gabungan
    seperti CRD_Mth/CRDPD_Mth yang sudah menempelkan "_new"/"_cfm").
    Dengan begitu satu grup tidak akan pernah mencampur baris New
    dengan baris cfm.
    """
    if isinstance(group_cols, str):
        group_cols = [group_cols]

    pieces, color_tags = [], []
    for key, grp in df.groupby(group_cols, dropna=False):
        key_tuple = key if isinstance(key, tuple) else (key,)

        has_new    = (grp["Remark"].str.lower() == "new").any()
        has_cancel = grp["_SO_str"].isin(cancel_set).any()
        color      = status_color(has_new, has_cancel)

        row = dict(zip(group_cols, key_tuple))
        row["Remark"] = "New" if has_new else "cfm"
        for col in order_cols:
            row[col] = grp[col].sum(skipna=True)

        pieces.append(row)
        color_tags.append(color)

    out = pd.DataFrame(pieces)
    return out, color_tags

# "Sizes" group by Document Date + Remark (v13)
sizes_df,  color_sizes  = make_subtotal(df, ["Document Date", "Remark"])
crd_df,    color_crd    = make_subtotal(df, "CRD_Mth")
crdpd_df,  color_crdpd  = make_subtotal(df, "CRDPD_Mth")

# ================= DEBUG 4: Cari nilai inf/-inf sebelum export =================
def find_bad_values(data: pd.DataFrame, label: str):
    bad_rows = []
    for col in data.columns:
        for i, val in enumerate(data[col]):
            if pd.isna(val):
                continue
            if isinstance(val, (pd.Timestamp, np.datetime64)):
                continue
            if isinstance(val, (int, float, np.number)) and not isinstance(val, bool):
                fval = float(val)
                if not np.isfinite(fval):
                    bad_rows.append({"Sheet": label, "Row": i, "Kolom": col, "Nilai": val})
    return bad_rows

all_bad = []
for _name, _data in [
    ("Data", df.drop(columns=["_SO_str"], errors="ignore")),
    ("Sizes", sizes_df),
    ("CRD_Mth_Sizes", crd_df),
    ("CRDPD_Mth_Sizes", crdpd_df),
]:
    all_bad += find_bad_values(_data, _name)

with st.expander(f"🔍 DEBUG 4: Cell inf/-inf terdeteksi ({len(all_bad)})", expanded=bool(all_bad)):
    if all_bad:
        st.error(f"❌ Ditemukan {len(all_bad)} cell dengan nilai inf/-inf — ini yang bikin export Excel gagal.")
        st.dataframe(pd.DataFrame(all_bad), use_container_width=True)
    else:
        st.success("✅ Tidak ada nilai inf/-inf terdeteksi. Data aman untuk export.")

# ================= Warna Per Row Data Utama =================
def row_colors(df: pd.DataFrame, cancel_set: set[str]) -> list[str]:
    colors = []
    for _, row in df.iterrows():
        so = str(row.get("_SO_str", row.get("Sales Order", "")))
        colors.append(status_color(
            has_new=str(row.get("Remark", "")).lower() == "new",
            has_cancel=so in cancel_set,
        ))
    return colors

color_main = row_colors(df, cancel_set)

# ================= Preview =================
st.subheader("📑 Data (preview 20 rows)")
st.dataframe(df.head(20), use_container_width=True)

# ================= Excel Export =================
def build_excel() -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter", datetime_format="m/d/yyyy") as writer:
        wb = writer.book
        header_format = wb.add_format({
            "font_name": "Calibri", "font_size": 9,
            "font_color": "black", "bold": True, "text_wrap": True,
            "bg_color": "#D9D9D9", "align": "center", "valign": "vcenter",
        })

        # Buat 9 format sekali: 3 warna x 3 tipe cell.
        formats = {}
        for color in ("black", "red", "purple"):
            base = {"font_name": "Calibri", "font_size": 9,
                    "align": "center", "valign": "vcenter", "font_color": color}
            formats[color] = {
                "text": wb.add_format(base),
                "date": wb.add_format({**base, "num_format": "m/d/yyyy"}),
                "num": wb.add_format({**base, "num_format": "0"}),
            }

        def write_sheet(ws, data: pd.DataFrame, colors: list[str]) -> None:
            for j, col in enumerate(data.columns):
                ws.write(0, j, col, header_format)
            for i, (_, row) in enumerate(data.iterrows()):
                fmt = formats[colors[i]]
                for j, val in enumerate(row):
                    if pd.isna(val):
                        ws.write(i + 1, j, "", fmt["text"])
                    elif isinstance(val, (pd.Timestamp, np.datetime64)):
                        ws.write_datetime(i + 1, j, pd.to_datetime(val), fmt["date"])
                    elif isinstance(val, (int, float, np.number)) and not isinstance(val, bool):
                        fval = float(val)
                        # xlsxwriter menolak inf/-inf; pd.isna() tidak menangkapnya.
                        if np.isfinite(fval):
                            ws.write_number(i + 1, j, fval, fmt["num"])
                        else:
                            ws.write(i + 1, j, "", fmt["text"])
                    else:
                        ws.write(i + 1, j, str(val), fmt["text"])
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, len(data), len(data.columns) - 1)

        sheets = [
            ("Data",           df.drop(columns=["_SO_str"], errors="ignore"),         color_main),
            ("Sizes",          sizes_df,   color_sizes),
            ("CRD_Mth_Sizes",  crd_df,     color_crd),
            ("CRDPD_Mth_Sizes",crdpd_df,   color_crdpd),
        ]
        for sheet_name, data, colors in sheets:
            ws = wb.add_worksheet(sheet_name)
            write_sheet(ws, data, colors)

        # Summary: metric utama menghitung SO unik; breakdown baris
        # dipisah agar SO multiline tidak terhitung sebagai beberapa SO.
        valid_so = df["Sales Order"].notna() & df["_SO_str"].ne("")
        new_mask = df["Remark"].str.lower().eq("new")
        cancel_mask = df["_SO_str"].isin(cancel_set)
        forced_mask = forced_new & ~rule_new

        def count_so(mask):
            return int(df.loc[valid_so & mask, "_SO_str"].nunique())

        summary = pd.DataFrame({
            "Metric": [
                "Total SO", "Total New", "Total Cancel", "New (Forced)",
                "Total Rows", "New Rows", "Cancel Rows", "New Rows (Forced)",
            ],
            "Value": [
                int(df.loc[valid_so, "_SO_str"].nunique()),
                count_so(new_mask), count_so(cancel_mask), count_so(forced_mask),
                len(df), int(new_mask.sum()), int(cancel_mask.sum()), int(forced_mask.sum()),
            ],
        })
        summary.to_excel(writer, sheet_name="Summary", index=False)
        ws_sum = writer.sheets["Summary"]
        for j, col in enumerate(summary.columns):
            ws_sum.write(0, j, col, header_format)
        ws_sum.set_column(0, 0, 24)
        ws_sum.set_column(1, 1, 12)

    return output.getvalue()

excel_bytes = build_excel()
# Output selalu berformat .xlsx, termasuk jika input berupa .xls.
output_filename = f"Tooling_{Path(uploaded.name).stem}.xlsx"

st.download_button(
    "⬇️ Download Excel",
    data=excel_bytes,
    file_name=output_filename,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.success("✅ Processing selesai! Rules New/cfm & pewarnaan sudah konsisten di semua sheet subtotal.")
