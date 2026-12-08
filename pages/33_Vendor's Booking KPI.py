"""Vendor Booking KPI - Streamlit app.

Menu 1: Pivot FlexView_PTS - ringkas file PTS besar (kolom perlu saja, Quantity dijumlah), download.
Menu 2: Hitung KPI
Input : ZRSD013, Export Plan, FlexView_PGDVendorBooking, FlexView_PTS (mentah atau hasil pivot)
Output: KPI detail per baris ZRSD013 + KPI harian, dipisah sheet 3PL / Non 3PL.

Aturan:
  Matching PTS -> ZRSD013 : FlexView_PTS (Order # + Article + Quantity -> Plan to Ship Numbers),
                            dicocokkan ke baris ZRSD013 lewat PO + Article No + Qty.
  Data PTS                : FlexView_PGDVendorBooking (Issue Date, ECRD, LSP, Mode)
  Ex-Plan                 : vlookup by SO ke export plan (kolom Ex-Factory); tidak ada -> PODD
  Tanggal acuan           : Estimated Cargo Ready Date (ECRD) -> Ex-Plan -> PODD
  Max Booking             : tanggal acuan - 14 hari
  KPI                     : ONTIME bila Issue Date <= Max Booking, selain itu FAIL
                            (belum ada PTS: FAIL bila hari ini > Max Booking, else PENDING)
"""
from __future__ import annotations

import io
import logging
import re
import warnings
from dataclasses import dataclass
from datetime import date

import numpy as np
import pandas as pd
import streamlit as st

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
)
log = logging.getLogger("booking_kpi")
# tanggal teks berformat campuran (mm-dd-yy dst.) diparse satu per satu; peringatan pandas tidak perlu ditampilkan
warnings.filterwarnings("ignore", message="Could not infer format")

# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
DEFAULT_LEAD_DAYS = 14
PLAN_DATE_COL = "Ex-Factory"
DEFAULT_3PL_KEYS = ["maersk", "dsv air & sea", "kuehne"]
DEFAULT_EXCLUDED_STATUS: list[str] = []   # Canceled selalu dibuang; Rejected tetap dihitung kecuali dipilih di sidebar
ALWAYS_DROP_STATUS = {"canceled", "cancelled"}  # duplikat -> selalu dibuang
YEAR_ROLLOVER_DAYS = 180   # koreksi tahun untuk tanggal plan tanpa tahun

REMARK_3PL = "3PL"
REMARK_NON = "Non 3PL"
REMARK_UNKNOWN = "Unknown"

# status per baris ZRSD013
M_MATCHED = "MATCHED"
M_PO_ART_DATE = "PO+ART+DATE ONLY"        # PO + artikel + PSDD + PODD cocok, qty beda (mis. line dipecah)
M_QTY_ONLY = "QTY ONLY (TANGGAL BEDA)"   # PO + artikel + qty cocok, PSDD/PODD berbeda
M_PO_EF = "PO ONLY (EX-FACTORY)"         # PO tercantum di FlexView_PGDVendorBooking, dipilih lewat Ex-Factory Date ~ PODD
M_PO_ONLY = "PO ONLY"                # PO tercantum di FlexView_PGDVendorBooking tanpa pembeda
M_CHECK = "MATCHED - CHECK"   # kunci kembar beda PTS / jumlah baris tidak sama -> pasangan dipilih by urutan PSDD
M_NOT_BOOKED = "NOT BOOKED"                # baris FlexView_PTS yang cocok tidak punya PTS (belum diplan/booking)
M_NO_ROW = "NO ROW IN FLEXVIEW_PTS"       # PO ada di FlexView_PTS tapi baris ini tidak ditemukan -> dianggap belum booking
M_PTS_UNKNOWN = "PTS NOT IN BOOKING FILE" # PTS ada di FlexView_PTS tapi tidak ada di FlexView_PGDVendorBooking
M_SPLIT = "SPLIT PTS"                      # 1 line dipecah ke beberapa PTS, qty per PTS dari Total Line Quantity booking
M_SPLIT_EST = "SPLIT PTS (QTY ESTIMASI)"   # idem, tapi ada PTS multi-PO sehingga qty-nya diperkirakan (sisa dibagi rata)
M_SPLIT_REST = "SPLIT PTS - SISA BELUM BOOKING"  # qty line yang tidak tertampung di PTS manapun
SCI_RE = r"\d+(\.\d+)?[eE][+-]?\d+"        # PTS berformat ilmiah (presisi hilang)
# status per PTS (sheet PTS Match)
R_OK = "OK"
R_CHECK = "CHECK"
R_PARTIAL = "PARTIAL"
R_NONE = "NOT MATCHED"
R_NO_LINES = "NO LINES IN FLEXVIEW_PTS"

ZR_PO, ZR_QTY, ZR_PODD = "PO No.(Full)", "Quanity", "PODD"
ZR_SO, ZR_ITEM = "SO", "Customer PO item"
PLAN_SO, PLAN_FORWARDER = "SO", "Forwarder"
FV_RENAME = {
    "Plan To Ship ID": "PTS",
    "Status": "PTS Status",
    "Consolidator": "LSP",
}
BOOKING_COLS = ["PTS", "Issue Date", "Estimated Cargo Ready Date", "PTS Status", "LSP", "Mode"]
FV_REQUIRED = [
    "Plan To Ship ID",
    "Status",
    "Issue Date",
    "Estimated Cargo Ready Date",
    "Consolidator",
]
# FlexView_PTS (level baris order)
PTSF_PO, PTSF_ART, PTSF_QTY = "Order #", "Article Number", "Quantity"
PTSF_ITEM = "Item Line Number"  # dipakai membuang baris duplikat (PO + item + PTS), tidak ikut hasil pivot
PTSF_PTS, PTSF_STATUS = "Plan to Ship Numbers", "Plan to ShipStatus"
PTSF_CRD = "Customer Request Date (CRD)"
PTSF_PSDD = "PO Statistical Delivery Date (PSDD)"
PTSF_PODD = "PODD"
# kolom kunci hasil pivot; Quantity dijumlah per kombinasi kunci (baris per size -> 1 baris per line)
PTSF_KEYS = [PTSF_PO, PTSF_ART, PTSF_PTS, PTSF_STATUS, PTSF_CRD, PTSF_PSDD, PTSF_PODD]
PTSF_REQUIRED = [PTSF_PO, PTSF_QTY, PTSF_PTS]
PTSF_WANTED = set(PTSF_KEYS + [PTSF_QTY, PTSF_ITEM])
UPLOAD_TYPES = ["xlsx", "xlsm", "xlsb", "xls", "csv"]
SENTINEL_DATE = pd.Timestamp("1900-01-01")  # pengganti tanggal kosong pada kunci matching
CHUNK_ROWS = 200_000
ZR_ART, ZR_PSDD, ZR_CRD = "Article No", "PSDD", "CRD"
ZR_DATE_COLS = {"Document Date", "FPD", "LPD", "CRD", "PSDD", "FCR Date", "PODD", "PD", "PO Date", "Actual PGI", "S&P LPD"}

# kolom hasil hitung, ditaruh setelah semua kolom asli ZRSD013 (urutan sesuai permintaan)
COMPUTED_COLS = [
    "Ex-Plan",
    "PTS",
    "Issue Date",
    "Estimated Cargo Ready Date",
    "PTS Status",
    "Max Booking",
    "Vendor's Booking KPI",
    "Vendor's Booking Ontime Qty",
    "LSP Remark",
    "LSP",
    "Mode",          # tambahan dari FlexView
    "Match Status",  # tambahan: status matching PTS -> ZRSD013
    "Line Qty ZRSD013",  # tambahan: qty line asli (Quanity = bagian per PTS bila line dipecah)
]
KPI_ONTIME = "ONTIME"


@dataclass(frozen=True)
class KpiConfig:
    lead_days: int
    keys_3pl: tuple[str, ...]
    excluded_status: tuple[str, ...]
    today: pd.Timestamp


# --------------------------------------------------------------------------- #
# Processing layer (tanpa kode streamlit)
# --------------------------------------------------------------------------- #
def sniff_csv(file) -> tuple[str, str]:
    """Deteksi encoding dan delimiter csv dari 64KB pertama."""
    file.seek(0)
    head = file.read(65536)
    file.seek(0)
    try:
        head[:-4].decode("utf-8-sig")
        enc = "utf-8-sig"
    except UnicodeDecodeError:
        enc = "latin-1"
    lines = head.decode(enc, errors="ignore").splitlines()
    first = lines[0] if lines else ""
    sep = max([",", ";", "\t", "|"], key=first.count)
    return enc, sep


def read_excel_any(file, **kwargs) -> pd.DataFrame:
    """Baca Excel: xlsx, xlsm, xls, dan xlsb (butuh pyxlsb)."""
    file.seek(0)
    if getattr(file, "name", "").lower().endswith(".xlsb"):
        kwargs["engine"] = "pyxlsb"
    return pd.read_excel(file, **kwargs)


def read_table(file, dtype: dict | None = None) -> pd.DataFrame:
    """Baca xlsx/xlsb/csv dari file upload, rapikan nama kolom."""
    name = getattr(file, "name", "").lower()
    if name.endswith(".csv"):
        enc, sep = sniff_csv(file)
        df = pd.read_csv(file, dtype=dtype, encoding=enc, sep=sep)
    else:
        df = read_excel_any(file, dtype=dtype)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def read_tables(files, dtype: dict | None, label: str) -> pd.DataFrame:
    """Satu atau banyak file dengan kolom sejenis -> satu tabel."""
    files = list(files) if isinstance(files, (list, tuple)) else [files]
    frames = []
    for f in files:
        df = read_table(f, dtype)
        log.info("%s %s: %d baris", label, getattr(f, "name", "?"), len(df))
        frames.append(df)
    return pd.concat(frames, ignore_index=True) if len(frames) > 1 else frames[0]


def to_date(s: pd.Series) -> pd.Series:
    """Parse tanggal: teks (m/d/yyyy, yyyy-mm-dd, mm-dd-yy), datetime, atau serial Excel (hasil baca xlsb)."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    num = pd.to_numeric(s, errors="coerce")
    serial = num.notna() & (num > 20000) & (num < 80000)   # kira-kira tahun 1954-2119
    out = pd.to_datetime(s.where(~serial), errors="coerce")
    bad = out.isna() & s.notna() & ~serial   # kolom berformat campuran: parse ulang satu per satu
    if bad.any():
        out = out.copy()
        out[bad] = pd.to_datetime(s[bad], format="mixed", errors="coerce")
    if serial.any():
        out = out.copy()
        out[serial] = pd.Timestamp("1899-12-30") + pd.to_timedelta(num[serial], unit="D")
    return out.dt.normalize()


def require_columns(df: pd.DataFrame, cols: list[str], label: str) -> None:
    missing = [c for c in cols if c not in df.columns]
    if missing:
        raise ValueError(f"File {label}: kolom tidak ditemukan -> {', '.join(missing)}")
    if df.empty:
        raise ValueError(f"File {label}: tidak ada data.")


def normalize_po(s: pd.Series) -> pd.Series:
    """Samakan format PO/SO: trim, buang '.0' hasil numerik dan leading zero."""
    return (
        s.astype(str)
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
        .str.lstrip("0")
    )


def valid_key(s: pd.Series) -> pd.Series:
    return ~s.isin(["", "nan", "None", "NaT"])


def clean_text(s: pd.Series) -> pd.Series:
    """Teks bersih: buang '.0' hasil float dan nilai kosong (1.0 -> 1)."""
    out = s.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    return out.where(~out.isin(["nan", "None", "NaT"]), "")


def clean_key(s: pd.Series) -> pd.Series:
    """Normalisasi + kosongkan nilai tidak valid."""
    out = normalize_po(s)
    return out.where(valid_key(out), "")


def prepare_zrsd013(zr: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (lines, raw). raw = kolom asli ZRSD013; lines = kolom kerja, line_id = indeks raw."""
    if "Quantity" in zr.columns and ZR_QTY not in zr.columns:
        zr = zr.rename(columns={"Quantity": ZR_QTY})
    require_columns(zr, [ZR_PO, ZR_QTY, ZR_PODD], "ZRSD013")

    lines = pd.DataFrame(
        {
            "PO_key": clean_key(zr[ZR_PO]),
            "SO_key": clean_key(zr[ZR_SO]) if ZR_SO in zr.columns else "",
            "Item": clean_text(zr[ZR_ITEM]) if ZR_ITEM in zr.columns else "",
            "Qty": pd.to_numeric(zr[ZR_QTY], errors="coerce").fillna(0).astype(int),
            "PODD": to_date(zr[ZR_PODD]),
            "Art": clean_text(zr[ZR_ART]).str.upper() if ZR_ART in zr.columns else "",
            "PSDD": to_date(zr[ZR_PSDD]) if ZR_PSDD in zr.columns else pd.NaT,
            "CRD": to_date(zr[ZR_CRD]) if ZR_CRD in zr.columns else pd.NaT,
        }
    )
    keep = (lines["PO_key"] != "").to_numpy()
    lines = lines[keep].reset_index(drop=True)
    lines.insert(0, "line_id", np.arange(len(lines)))

    raw = zr[keep].reset_index(drop=True).copy()
    for c in ZR_DATE_COLS & set(raw.columns):   # xlsb menyimpan tanggal sebagai angka serial -> kembalikan jadi tanggal
        if pd.api.types.is_numeric_dtype(raw[c]):
            raw[c] = to_date(raw[c])
    raw[ZR_QTY] = lines["Qty"]   # qty numerik, kolom lain apa adanya
    log.info("ZRSD013: %d baris, %d PO", len(lines), lines["PO_key"].nunique())
    return lines, raw


def parse_plan_dates(values: pd.Series, podd: pd.Series) -> pd.Series:
    """Parse tanggal plan. Format 'm/d' (tanpa tahun) memakai tahun PODD."""
    text = values.astype(str).str.strip()
    md = text.str.extract(r"^(\d{1,2})/(\d{1,2})$").astype(float)

    year = podd.dt.year.fillna(pd.Timestamp.today().year).astype(int)
    parts = pd.DataFrame(
        {"year": year, "month": md[0].fillna(0), "day": md[1].fillna(0)}
    ).astype(int)
    built = pd.to_datetime(parts, errors="coerce")

    full = to_date(values.where(md[0].isna()))
    result = built.fillna(full)

    # koreksi lintas tahun (mis. plan Jan untuk PODD Des)
    delta = (result - podd).dt.days
    result = result.mask(delta > YEAR_ROLLOVER_DAYS, result - pd.DateOffset(years=1))
    result = result.mask(delta < -YEAR_ROLLOVER_DAYS, result + pd.DateOffset(years=1))
    return result


def prepare_plan(plan: pd.DataFrame, lines: pd.DataFrame) -> pd.DataFrame:
    """Ex-Plan per SO (vlookup by SO) dari kolom Ex-Factory export plan."""
    require_columns(plan, [PLAN_SO, PLAN_DATE_COL], "Export Plan")

    plan = plan.copy()
    if PLAN_FORWARDER not in plan.columns:
        plan[PLAN_FORWARDER] = pd.NA
        log.warning("Export Plan tidak punya kolom %s", PLAN_FORWARDER)

    plan["SO_key"] = clean_key(plan[PLAN_SO])
    plan = plan[plan["SO_key"] != ""]

    # PODD dari ZRSD013 (export plan sendiri punya kolom PODD, jadi jangan di-merge)
    podd_by_so = lines[lines["SO_key"] != ""].groupby("SO_key")["PODD"].min()
    plan["_podd"] = plan["SO_key"].map(podd_by_so)
    plan["Ex-Plan"] = parse_plan_dates(plan[PLAN_DATE_COL], plan["_podd"])

    # bila SO muncul di beberapa line plan, ambil Ex-Factory paling awal
    ex = (
        plan.sort_values("Ex-Plan")
        .drop_duplicates("SO_key")[["SO_key", "Ex-Plan", PLAN_FORWARDER]]
        .rename(columns={PLAN_FORWARDER: "Plan LSP"})
    )
    log.info("Export Plan: %d SO", len(ex))
    return ex


def _dead_status(status: pd.Series, cfg: KpiConfig) -> pd.Series:
    """Status yang dibuang: Canceled (duplikat) + status pilihan user (mis. Rejected)."""
    dead = ALWAYS_DROP_STATUS | {x.strip().lower() for x in cfg.excluded_status}
    return status.astype(str).str.strip().str.lower().isin(dead)


def prepare_flexview(fv: pd.DataFrame, cfg: KpiConfig) -> tuple[pd.DataFrame, set[str]]:
    """Data booking per PTS (Issue Date, ECRD, status, LSP, Mode) + himpunan PTS yang Canceled/excluded."""
    require_columns(fv, FV_REQUIRED, "FlexView_PGDVendorBooking")

    fv = fv.rename(columns=FV_RENAME).copy()
    if "Mode" not in fv.columns:
        fv["Mode"] = pd.NA
        log.warning("FlexView_PGDVendorBooking tidak punya kolom Mode")

    # banyak file / versi: ambil versi terbaru tiap PTS (Modify Date), baru buang yang Canceled/excluded
    fv["PTS"] = clean_text(fv["PTS"])
    if "Modify Date" in fv.columns:
        fv = fv.assign(_mod=to_date(fv["Modify Date"])).sort_values("_mod", kind="stable", na_position="first")
    fv = fv.drop_duplicates("PTS", keep="last")
    dead = _dead_status(fv["PTS Status"], cfg)
    log.info("FlexView_PGDVendorBooking: %d PTS Canceled/excluded dibuang", int(dead.sum()))
    dead_pts = set(fv.loc[dead, "PTS"])
    fv = fv[~dead].copy()

    fv["Issue Date"] = to_date(fv["Issue Date"])
    fv["Estimated Cargo Ready Date"] = to_date(fv["Estimated Cargo Ready Date"])
    fv["PO_list_raw"] = fv["Po Number(s)"] if "Po Number(s)" in fv.columns else ""
    # Ex-Factory Date = padanan CRD di file booking (fallback: ECRD)
    ef_src = "Ex-Factory Date" if "Ex-Factory Date" in fv.columns else "Estimated Cargo Ready Date"
    fv["EF"] = to_date(fv[ef_src])
    fv["TLQ"] = (
        pd.to_numeric(fv["Total Line Quantity"], errors="coerce")
        if "Total Line Quantity" in fv.columns
        else np.nan
    )

    # prioritas bila satu PO ada di >1 PTS: 0 = Accepted & Is Active Y, 1 = Is Active Y, 2 = sisanya
    accepted = fv["PTS Status"].astype(str).str.strip().str.lower() == "accepted"
    if "Is Active" in fv.columns:
        active = fv["Is Active"].astype(str).str.strip().str.upper() == "Y"
    else:
        active = pd.Series(True, index=fv.index)
    fv["prio"] = np.select([accepted & active, active], [0, 1], default=2)

    pts = fv.drop_duplicates("PTS", keep="last")[BOOKING_COLS + ["prio", "EF", "TLQ", "PO_list_raw"]]
    log.info("FlexView_PGDVendorBooking: %d PTS", len(pts))
    return pts.reset_index(drop=True), dead_pts


def prepare_pts_rows(
    src: pd.DataFrame, booking: pd.DataFrame, dead_pts: set[str], cfg: KpiConfig
) -> pd.DataFrame:
    """Baris FlexView_PTS (sudah dijumlah): 1 baris = 1 line PO + artikel + tanggal.

    FlexView_PTS adalah daftar lengkap line PO beserta PTS-nya. Baris yang PTS-nya kosong, atau PTS-nya
    Canceled/Rejected, tetap disimpan dengan PTS = '' : artinya line itu SAAT INI belum ter-booking.
    """
    require_columns(src, PTSF_REQUIRED, "FlexView_PTS")

    rows = pd.DataFrame(
        {
            "PO_key": clean_key(src[PTSF_PO]),
            "Art": clean_text(src[PTSF_ART]).str.upper() if PTSF_ART in src.columns else "",
            "Qty": pd.to_numeric(src[PTSF_QTY], errors="coerce").fillna(0).round().astype(int),
            "PTS": clean_text(src[PTSF_PTS]),
            "PSDD": to_date(src[PTSF_PSDD])
            if PTSF_PSDD in src.columns
            else pd.NaT,
            "PODD": to_date(src[PTSF_PODD])
            if PTSF_PODD in src.columns
            else pd.NaT,
        }
    )
    dead_row = _dead_status(src[PTSF_STATUS], cfg) if PTSF_STATUS in src.columns else pd.Series(False, index=src.index)
    rows = rows[rows["PO_key"] != ""].copy()
    dead_row = dead_row.reindex(rows.index).fillna(False)

    # satu line bisa dipecah ke beberapa PTS: "617462465373, 619463736425" -> daftar PTS
    def pts_elements(text: str) -> list[str]:
        els = [e.strip() for e in str(text).split(",")]
        els = [e for e in els if e and not re.fullmatch(SCI_RE, e)]
        return [] if all(e in dead_pts for e in els) else els   # PTS Canceled tetap dicatat sbg bagian tak terbooking

    rows["pts_list"] = [[] if d else pts_elements(t) for t, d in zip(rows["PTS"], dead_row)]
    rows["PTS"] = rows["pts_list"].map(", ".join)   # kosong = belum booking / Canceled

    # Issue Date & prioritas baris = yang terbaik dari PTS-nya
    ex = rows["pts_list"].explode().dropna().rename("el").rename_axis("rid").reset_index()
    ex = ex.merge(booking[["PTS", "Issue Date", "prio"]], left_on="el", right_on="PTS", how="left")
    agg = ex.groupby("rid").agg(**{"Issue Date": ("Issue Date", "min"), "prio": ("prio", "min")})
    rows = rows.join(agg)
    # prioritas pemilihan: 0-2 dari booking, 2 = PTS tidak ada di file booking, 3 = belum ada PTS
    rows["prio"] = rows["prio"].fillna(2).astype(int)
    rows.loc[rows["PTS"] == "", "prio"] = 3

    # Satu line ZRSD013 = PO + artikel + PSDD + PODD. File PTS memecahnya per size, dan tiap size bisa punya
    # daftar PTS sendiri, jadi baris digabung per line: Qty dijumlah, PTS = gabungan semua PTS-nya.
    prio_of = booking.set_index("PTS")["prio"].to_dict()
    date_of = booking.set_index("PTS")["Issue Date"].fillna(pd.Timestamp.max).to_dict()

    def ordered(lists) -> list[str]:
        els = list(dict.fromkeys(e for lst in lists for e in lst))
        return sorted(els, key=lambda e: (prio_of.get(e, 2), date_of.get(e, pd.Timestamp.max), e))

    gkeys = ["PO_key", "Art", "PSDD", "PODD"]
    rows["gid"] = rows.groupby(gkeys, dropna=False, sort=False).ngroup()
    rows["booked_qty"] = rows["Qty"].where(rows["PTS"] != "", 0)
    hard: dict[int, dict[str, int]] = {}    # qty pasti per PTS: dari baris yang hanya berisi 1 PTS
    multi: dict[int, set[str]] = {}         # PTS yang muncul di baris berdaftar banyak PTS (qty-nya tak pasti)
    for gid, els, q in zip(rows["gid"], rows["pts_list"], rows["Qty"]):
        if len(els) == 1:
            hard.setdefault(gid, {})[els[0]] = hard.get(gid, {}).get(els[0], 0) + int(q)
        elif len(els) > 1:
            multi.setdefault(gid, set()).update(els)
    groups = rows.groupby("gid", sort=True).agg(
        PO_key=("PO_key", "first"),
        Art=("Art", "first"),
        PSDD=("PSDD", "first"),
        PODD=("PODD", "first"),
        Qty=("Qty", "sum"),
        Qty_booked=("booked_qty", "sum"),
        pts_list=("pts_list", ordered),
        **{"Issue Date": ("Issue Date", "min"), "prio": ("prio", "min")},
    ).reset_index()
    groups["PTS"] = groups["pts_list"].map(", ".join)
    groups["hard"] = groups["gid"].map(lambda g: hard.get(g, {}))
    groups["multi"] = groups["gid"].map(lambda g: multi.get(g, set()))
    log.info(
        "FlexView_PTS: %d baris -> %d line; %d baris belum ada PTS/Canceled, %d PTS tidak ada di booking",
        len(rows),
        len(groups),
        int((rows["PTS"] == "").sum()),
        int(((rows["PTS"] != "") & rows["Issue Date"].isna()).sum()),
    )
    groups.insert(0, "row_id", np.arange(len(groups)))
    return groups


def booking_info(booking: pd.DataFrame) -> dict[str, tuple[float, set[str]]]:
    """PTS -> (Total Line Quantity, himpunan PO di PTS itu)."""
    info = {}
    for pts, tlq, pos in zip(booking["PTS"], booking["TLQ"], booking["PO_list_raw"]):
        po_set = {clean_key(pd.Series([p])).iloc[0] for p in str(pos).split(",")} - {""}
        info[pts] = (tlq, po_set)
    return info


def allocate_split(
    po_key: str,
    qty: int,
    elements: list[str],
    info: dict[str, tuple[float, set[str]]],
    dead: set[str],
) -> tuple[list[tuple[str, int, bool]], int]:
    """Bagi qty satu line ke beberapa PTS.

    PTS yang hanya berisi PO ini: bagiannya = Total Line Quantity booking (maks. sisa qty).
    PTS multi-PO (bagiannya tidak diketahui): sisa qty dibagi rata. Return (bagian, qty tak tertampung).
    """
    remaining, parts = int(qty), []
    for el in elements:
        tlq, pos = info.get(el, (np.nan, set()))
        if el in dead:   # PTS Canceled/Rejected: bagiannya tidak terbooking, ikut dibagi dari sisa
            parts.append([el, None, False])
        elif pos == {po_key} and pd.notna(tlq):
            take = int(min(tlq, remaining))
            parts.append([el, take, False])
            remaining -= take
        else:
            parts.append([el, None, True])
    unknown = [p for p in parts if p[1] is None]
    if unknown:
        share, extra = divmod(remaining, len(unknown))
        for i, p in enumerate(unknown):
            p[1] = share + (1 if i < extra else 0)
        remaining = 0
    return [(el, q, est) for el, q, est in parts], remaining


def expand_split(
    amap: pd.DataFrame, lines: pd.DataFrame, info: dict[str, tuple[float, set[str]]], dead: set[str]
) -> pd.DataFrame:
    """Pecah baris yang PTS-nya lebih dari satu menjadi satu baris per PTS (kolom Alloc = qty bagian itu)."""
    qty = lines.set_index("line_id")["Qty"]
    po = lines.set_index("line_id")["PO_key"]
    out = []
    for lid, pts, status in zip(amap["line_id"], amap["PTS"], amap["Match Status"]):
        if not isinstance(pts, str) or "," not in pts:
            out.append((lid, pts, status, int(qty[lid])))
            continue
        parts, rest = allocate_split(po[lid], int(qty[lid]), [e.strip() for e in pts.split(",")], info, dead)
        split_status = M_SPLIT_EST if any(p[2] for p in parts) else M_SPLIT
        for el, q, _ in parts:
            if q <= 0:
                continue
            if el in dead:
                out.append((lid, "", M_SPLIT_REST, q))
            else:
                out.append((lid, el, split_status, q))
        if rest > 0:
            out.append((lid, "", M_SPLIT_REST, rest))
    return pd.DataFrame(out, columns=["line_id", "PTS", "Match Status", "Alloc"])


def regroup(groups: pd.DataFrame, keys: list[str]) -> pd.DataFrame:
    """Gabungkan line yang kuncinya bertabrakan (mis. artikel/tanggal tidak tersedia di salah satu file)."""
    if not groups.duplicated(keys).any():
        return groups

    def merge_dicts(ds):
        out: dict[str, int] = {}
        for d in ds:
            for k, v in d.items():
                out[k] = out.get(k, 0) + v
        return out

    return groups.groupby(keys, as_index=False, sort=False).agg(
        row_id=("row_id", "first"),
        PSDD=("PSDD", "first"),
        PODD=("PODD", "first"),
        Qty=("Qty", "sum"),
        Qty_booked=("Qty_booked", "sum"),
        pts_list=("pts_list", lambda s: list(dict.fromkeys(e for lst in s for e in lst))),
        PTS=("PTS", lambda s: ", ".join(dict.fromkeys(e for t in s for e in t.split(", ") if e))),
        hard=("hard", merge_dicts),
        multi=("multi", lambda s: set().union(*s)),
        **{"Issue Date": ("Issue Date", "min"), "prio": ("prio", "min")},
    )


def group_queue(
    g: pd.Series, info: dict[str, tuple[float, set[str]]], cap: dict[str, float], dead: set[str]
) -> list[list]:
    """Bagi qty satu line (hasil gabungan baris FlexView_PTS) ke PTS-nya. Return antrian [jenis, PTS, qty, estimasi].

    jenis: PTS = bagian ter-booking di PTS itu; BLANK = bagian tanpa PTS (belum booking); REST = tak tertampung.
    Qty per PTS: (1) PTS yang hanya muncul di baris 1-PTS -> jumlah baris itu (pasti);
    (2) PTS yang muncul di baris multi-PTS dan hanya berisi PO ini -> Total Line Quantity booking (sisa kapasitas);
    (3) sisanya (PTS multi-PO / Canceled) -> sisa qty dibagi rata (estimasi).
    """
    po = g["PO_key"]
    remaining = int(g["Qty_booked"])
    portions: dict[str, int | None] = {}
    for el in g["pts_list"]:
        if el in dead:
            portions[el] = None
        elif el not in g["multi"]:
            take = min(int(g["hard"].get(el, 0)), remaining)
            portions[el] = take
            remaining -= take
            if el in cap:
                cap[el] = max(cap[el] - take, 0)
    for el in g["pts_list"]:
        if el in dead or portions.get(el) is not None:
            continue
        tlq, pos = info.get(el, (np.nan, set()))
        if el in cap and pos == {po}:
            take = int(min(cap[el], remaining))
            portions[el] = take
            remaining -= take
            cap[el] -= take
        else:
            portions[el] = None
    for el in g["pts_list"]:   # elemen yang belum punya bagian (multi-PO / dead)
        if el not in portions:
            portions[el] = None
    unknown = [el for el, q in portions.items() if q is None]
    estimated = {el for el in unknown if el not in dead}
    if unknown:
        share, extra = divmod(remaining, len(unknown))
        for i, el in enumerate(unknown):
            portions[el] = share + (1 if i < extra else 0)
        remaining = 0

    queue: list[list] = []
    for el in g["pts_list"]:
        q = int(portions[el])
        if q > 0:
            queue.append(["REST", "", q, False] if el in dead else ["PTS", el, q, el in estimated])
    if remaining > 0:
        queue.append(["REST", "", remaining, False])
    unbooked = int(g["Qty"]) - int(g["Qty_booked"])
    if unbooked > 0:
        queue.append(["BLANK", "", unbooked, False])
    return queue


def group_stage(
    lines_left: pd.DataFrame,
    groups: pd.DataFrame,
    keys: list[str],
    queues: dict[int, list[list]],
) -> tuple[list[tuple[int, str, str, int]], list[int]]:
    """Tahap 1: line ZRSD013 dipasangkan ke line FlexView_PTS (PO + Article + PSDD + PODD), qty dibagi per PTS."""
    out: list[tuple[int, str, str, int]] = []
    used: list[int] = []
    gmap = {k: g for k, g in groups.groupby(keys, sort=False)}
    for key, lg in lines_left.groupby(keys, sort=False):
        g = gmap.get(key)
        if g is None:
            continue
        g = g.iloc[0]
        queue = [list(item) for item in queues[int(g["row_id"])]]
        lg = lg.sort_values(["item_num", "line_id"])
        any_est = any(k == "PTS" and est for k, _, _, est in queue)

        entries: dict[int, list[tuple[str, str, int]]] = {int(lid): [] for lid in lg["line_id"]}
        pending = []
        for lid, lq in zip(lg["line_id"], lg["Qty"]):   # 1) qty persis sama dengan satu bagian antrian
            hit = next((it for it in queue if it[2] == int(lq)), None)
            if hit is not None:
                entries[int(lid)].append((hit[0], hit[1], int(lq)))
                queue.remove(hit)
            else:
                pending.append((int(lid), int(lq)))
        # pasti bila total qty sama dan tiap line mendapat bagian persis (atau hanya 1 line di kelompok ini)
        clean = int(g["Qty"]) == int(lg["Qty"].sum()) and (len(lg) == 1 or not pending)
        for lid, need in pending:                        # 2) sisanya mengalir berurutan
            while need > 0 and queue:
                item = queue[0]
                take = min(need, item[2])
                entries[lid].append((item[0], item[1], take))
                item[2] -= take
                need -= take
                if item[2] == 0:
                    queue.pop(0)
            if need > 0:
                entries[lid].append(("REST", "", need))

        for lid, ent in entries.items():
            for kind, pts, q in ent:
                if kind == "PTS":
                    if clean:
                        status = M_MATCHED if len(ent) == 1 else (M_SPLIT_EST if any_est else M_SPLIT)
                    else:
                        status = M_CHECK
                elif kind == "BLANK":
                    status = M_NOT_BOOKED
                else:
                    status = M_SPLIT_REST
                out.append((lid, pts, status, q))
        used.append(int(g["row_id"]))
    return out, used


def pair_stage(
    lines_left: pd.DataFrame,
    rows_left: pd.DataFrame,
    keys: list[str],
    status_clean: str,
    status_check: str,
    by_qty: bool = False,
) -> tuple[list[tuple[int, str, str]], list[int]]:
    """Pasangkan baris ZRSD013 dengan baris FlexView_PTS per grup kunci (1 baris PTS dipakai 1 kali)."""
    out: list[tuple[int, str, str]] = []
    used: list[int] = []
    if lines_left.empty or rows_left.empty:
        return out, used
    pts_groups = {k: g for k, g in rows_left.groupby(keys, sort=False)}
    for key, lg in lines_left.groupby(keys, sort=False):
        pg = pts_groups.get(key)
        if pg is None:
            continue
        if len(pg) > len(lg):  # PTS kembar (mis. rebooking): pilih yang Accepted & Active dulu
            pg = pg.sort_values(["prio", "Issue Date", "PTS"]).head(len(lg))
        if by_qty:  # qty tidak sama persis: pasangkan yang terbesar dengan yang terbesar
            lg = lg.sort_values(["Qty", "item_num", "line_id"], ascending=[False, True, True])
            pg = pg.sort_values(["Qty", "Issue Date", "PTS"], ascending=[False, True, True])
        else:
            lg = lg.sort_values(["PSDD", "item_num", "line_id"])
            pg = pg.sort_values(["PSDD", "Issue Date", "PTS"])
        n = min(len(lg), len(pg))
        clean = len(lg) == len(pg) and pg["PTS"].nunique() == 1
        status = status_clean if clean else status_check
        for lid, pts_id, rid in zip(lg["line_id"].iloc[:n], pg["PTS"].iloc[:n], pg["row_id"].iloc[:n]):
            out.append((int(lid), pts_id, status))
            used.append(int(rid))
    return out, used


def match_pts_to_lines(
    lines: pd.DataFrame, groups: pd.DataFrame, booking: pd.DataFrame, dead_pts: set[str]
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Cocokkan baris ZRSD013 ke PTS lewat FlexView_PTS.

    Satu line = PO + Article + PSDD + PODD (PSDD/PODD sama persis di ZRSD013 dan FlexView_PTS; 'Customer Request
    Date (CRD)' di PTS mengikuti PSDD, bukan CRD ZRSD013). File PTS memecah line per size dan tiap size bisa punya
    daftar PTS sendiri, jadi baris digabung per line: Qty dijumlah, PTS = gabungan semua PTS-nya.
    Urutan (baris yang sudah dapat PTS tidak diproses lagi):
      1. PO+Article+PSDD+PODD -> MATCHED / SPLIT PTS / MATCHED - CHECK; qty line dibagi ke PTS-nya
      2. PO+Article+Qty       -> QTY ONLY (TANGGAL BEDA)
    Bagian yang tanpa PTS (belum diplan) / PTS Canceled -> NOT BOOKED / SPLIT PTS - SISA BELUM BOOKING.
    PO yang ada di FlexView_PTS tetapi barisnya tidak ketemu -> NO ROW IN FLEXVIEW_PTS (dianggap belum booking).
    Cadangan hanya untuk PO yang sama sekali tidak ada di FlexView_PTS (mis. periode tarikan tidak mencakup):
      3. PO di Po Number(s) booking, PTS dengan Ex-Factory Date terdekat <= PODD -> PO ONLY (EX-FACTORY)
      4. PO di Po Number(s) booking tanpa pembeda -> PO ONLY
    Bila PO ada di >1 PTS: dipilih Accepted & Is Active = Y, lalu Issue Date paling awal.
    """
    lines = lines.assign(item_num=pd.to_numeric(lines["Item"], errors="coerce"))
    groups = groups.copy()
    for df_ in (lines, groups):
        for c in ("PSDD", "PODD"):
            df_[c] = df_[c].astype("datetime64[ns]")

    # artikel / tanggal dipakai hanya bila ada di kedua sisi
    if (groups["Art"] == "").all() or (lines["Art"] == "").all():
        lines = lines.assign(Art="")
        groups = groups.assign(Art="")
    for c in ("PSDD", "PODD"):
        if groups[c].isna().all() or lines[c].isna().all():
            lines[f"{c}_k"], groups[f"{c}_k"] = SENTINEL_DATE, SENTINEL_DATE
        else:
            lines[f"{c}_k"] = lines[c].fillna(SENTINEL_DATE)
            groups[f"{c}_k"] = groups[c].fillna(SENTINEL_DATE)
    keys = ["PO_key", "Art", "PSDD_k", "PODD_k"]
    groups = regroup(groups, keys)

    info = booking_info(booking)
    cap = {p: float(t) for p, (t, pos) in info.items() if len(pos) == 1 and pd.notna(t)}
    queues = {int(g["row_id"]): group_queue(g, info, cap, dead_pts) for _, g in groups.iterrows()}

    # tahap 1: per line (PO + Article + PSDD + PODD)
    a1, u1 = group_stage(lines, groups, keys, queues)
    a1_df = pd.DataFrame(a1, columns=["line_id", "PTS", "Match Status", "Alloc"])
    todo = lines[~lines["line_id"].isin(a1_df["line_id"])]
    # tahap 2: PO + Article + Qty (tanggal beda)
    left_groups = groups[~groups["row_id"].isin(u1)]
    pairs, _ = pair_stage(todo, left_groups, ["PO_key", "Art", "Qty"], M_QTY_ONLY, M_QTY_ONLY)
    a2_df = expand_split(
        pd.DataFrame(pairs, columns=["line_id", "PTS", "Match Status"]), lines, info, dead_pts
    )
    amap = pd.concat([a1_df, a2_df], ignore_index=True)
    exact = amap.copy()   # laporan per PTS hanya dari pasangan line-ke-line

    # PO yang ada di FlexView_PTS tapi barisnya tidak ketemu: dianggap belum booking (tidak ditebak)
    covered = set(groups["PO_key"])
    no_row = lines[lines["PO_key"].isin(covered) & ~lines["line_id"].isin(amap["line_id"])]
    amap = pd.concat(
        [amap, pd.DataFrame({"line_id": no_row["line_id"], "PTS": "", "Match Status": M_NO_ROW})],
        ignore_index=True,
    )

    def add_fallback(done: pd.DataFrame, cand: pd.DataFrame, on: list[str], status: str) -> pd.DataFrame:
        left = lines.loc[~lines["line_id"].isin(done["line_id"]), ["line_id"] + on]
        hit = left.merge(cand, on=on, how="inner")[["line_id", "PTS"]].assign(**{"Match Status": status})
        return pd.concat([done, hit], ignore_index=True)

    # tahap 3-4: PO yang tidak ada di FlexView_PTS -> daftar PO di FlexView_PGDVendorBooking
    po_all = (
        booking.assign(PO_key=booking["PO_list_raw"].astype(str).str.split(","))
        .explode("PO_key")
        .assign(PO_key=lambda d: clean_key(d["PO_key"]))
        .query("PO_key != ''")[["PO_key", "PTS", "EF", "prio", "Issue Date"]]
    )
    left = lines.loc[~lines["line_id"].isin(amap["line_id"]), ["line_id", "PO_key", "PODD", "PSDD"]]
    left = left.assign(REF=left["PODD"].fillna(left["PSDD"]))
    cand = po_all[po_all["EF"].notna()].astype({"EF": "datetime64[ns]"}).sort_values(
        ["EF", "prio", "Issue Date", "PTS"], ascending=[True, False, False, False]
    )
    with_ref = left[left["REF"].notna()].sort_values("REF")
    if not with_ref.empty and not cand.empty:
        asof = pd.merge_asof(
            with_ref, cand[["PO_key", "PTS", "EF"]], left_on="REF", right_on="EF",
            by="PO_key", direction="backward",
        ).dropna(subset=["PTS"])
        amap = pd.concat(
            [amap, asof[["line_id", "PTS"]].assign(**{"Match Status": M_PO_EF})], ignore_index=True
        )
    po_best = po_all.sort_values(["prio", "Issue Date", "PTS"]).drop_duplicates("PO_key")[["PO_key", "PTS"]]
    amap = add_fallback(amap, po_best, ["PO_key"], M_PO_ONLY)

    qty = lines.set_index("line_id")["Qty"]
    amap["Alloc"] = amap["Alloc"].fillna(amap["line_id"].map(qty)).astype(int)
    # baris yang cocok dengan baris tanpa PTS = belum booking
    blank = amap["PTS"] == ""
    amap.loc[blank & ~amap["Match Status"].isin([M_NO_ROW, M_SPLIT_REST, M_NOT_BOOKED]), "Match Status"] = M_NOT_BOOKED
    amap["PTS"] = amap["PTS"].where(~blank, np.nan)
    line_map = amap.merge(booking[BOOKING_COLS], on="PTS", how="left")

    # laporan per PTS: Qty di FlexView_PTS (hasil pembagian per line) vs yang berhasil dicocokkan ke ZRSD013
    src_rows = [
        (item[1], item[2])
        for q in queues.values()
        for item in q
        if item[0] == "PTS"
    ]
    src = pd.DataFrame(src_rows, columns=["PTS", "Qty"]).groupby("PTS").agg(
        PTS_Lines=("Qty", "size"), PTS_Qty=("Qty", "sum")
    )
    exact = exact[exact["PTS"] != ""]
    got = exact.groupby("PTS").agg(
        Matched_Lines=("line_id", "size"),
        Matched_Qty=("Alloc", "sum"),
        has_check=("Match Status", lambda x: (~x.isin([M_MATCHED, M_SPLIT])).any()),
    )
    report = (
        booking[BOOKING_COLS + ["TLQ"]].set_index("PTS")
        .join(src)
        .join(got)
        .fillna({"PTS_Lines": 0, "PTS_Qty": 0, "Matched_Lines": 0, "Matched_Qty": 0})
        .fillna({"has_check": False})
        .reset_index()
    )
    for c in ("PTS_Lines", "PTS_Qty", "Matched_Lines", "Matched_Qty"):
        report[c] = report[c].astype(int)
    report["Qty Diff"] = report["Matched_Qty"] - report["PTS_Qty"]
    # Qty PTS vs Total Line Quantity booking: selisih besar (mis. 2x) = data PTS terduplikasi
    report["Qty vs Booking TLQ"] = report["PTS_Qty"] - report["TLQ"]
    report["Match Status"] = np.select(
        [
            report["PTS_Qty"] == 0,
            report["Matched_Qty"] == 0,
            report["Matched_Qty"] < report["PTS_Qty"],
            report["has_check"].astype(bool),
        ],
        [R_NO_LINES, R_NONE, R_PARTIAL, R_CHECK],
        default=R_OK,
    )
    report = report.rename(
        columns={
            "PTS_Lines": "Lines in FlexView_PTS",
            "PTS_Qty": "FlexView_PTS Qty",
            "Matched_Lines": "Matched Lines",
            "Matched_Qty": "Matched Qty",
            "TLQ": "Booking Total Line Qty",
        }
    ).drop(columns=["has_check", "Estimated Cargo Ready Date"])
    log.info("Match baris: %s", amap["Match Status"].value_counts().to_dict())
    return line_map, report


# ---- Pivot FlexView_PTS ----------------------------------------------------
def aggregate_pts(df: pd.DataFrame, dedupe: bool = True) -> pd.DataFrame:
    """Ambil kolom kunci + Quantity.

    dedupe=True : baris dengan PO + Item Line Number + PTS (dan kunci lain) sama dianggap duplikat -> diambil 1
                  (max); hasilnya masih per item. Dijumlahkan di finalize_pts().
    dedupe=False: Quantity langsung dijumlah per kunci.
    """
    keys = [k for k in PTSF_KEYS if k in df.columns]
    use_item = dedupe and PTSF_ITEM in df.columns
    cols = keys + ([PTSF_ITEM] if use_item else [])
    out = df[cols].copy()
    for c in cols:
        out[c] = out[c].fillna("").astype(str).str.strip()
    out[PTSF_QTY] = pd.to_numeric(df[PTSF_QTY], errors="coerce").fillna(0)
    grouped = out.groupby(cols, as_index=False, sort=False)[PTSF_QTY]
    return grouped.max() if use_item else grouped.sum()


def read_pts_compact(file, dedupe: bool = True) -> tuple[pd.DataFrame, dict]:
    """Baca 1 file FlexView_PTS (mentah atau hasil pivot) -> data ringkas + statistik.

    CSV dibaca per potongan dan hanya kolom yang diperlukan, jadi file besar tetap ringan.
    """
    name = getattr(file, "name", "?")
    wanted = lambda c: str(c).strip() in PTSF_WANTED  # noqa: E731
    if name.lower().endswith(".csv"):
        enc, sep = sniff_csv(file)
        chunks = pd.read_csv(
            file, sep=sep, encoding=enc, dtype=str, usecols=wanted, chunksize=CHUNK_ROWS
        )
    else:
        chunks = [read_excel_any(file, dtype=str, usecols=wanted)]

    parts, rows_in, qty_in, rows_sci = [], 0, 0.0, 0
    for chunk in chunks:
        chunk.columns = [str(c).strip() for c in chunk.columns]
        missing = [c for c in PTSF_REQUIRED if c not in chunk.columns]
        if missing:
            raise ValueError(f"File FlexView_PTS ({name}): kolom tidak ditemukan -> {', '.join(missing)}")
        rows_in += len(chunk)
        qty_in += float(pd.to_numeric(chunk[PTSF_QTY], errors="coerce").fillna(0).sum())
        # PTS berformat ilmiah (6.15005E+11) = file pernah dibuka/disimpan Excel, presisi hilang -> tidak bisa dipakai
        sci = chunk[PTSF_PTS].astype(str).str.strip().str.fullmatch(SCI_RE).fillna(False)
        rows_sci += int(sci.sum())
        parts.append(aggregate_pts(chunk[~sci], dedupe))
    if not parts:
        raise ValueError(f"File FlexView_PTS ({name}): tidak ada data.")

    item_level = PTSF_ITEM in parts[0].columns
    agg = parts[0] if len(parts) == 1 else combine_pts(parts, "max" if item_level else "sum")
    stats = {
        "File": name,
        "Baris asli": rows_in,
        "Baris hasil": len(agg),
        "Qty asli": qty_in,
        "Qty setelah buang duplikat": float(agg[PTSF_QTY].sum()),
        "Baris PTS format ilmiah (E+) dibuang": rows_sci,
    }
    log.info("FlexView_PTS %s: %d -> %d baris", name, rows_in, len(agg))
    return agg, stats


def combine_pts(frames: list[pd.DataFrame], how: str = "max") -> pd.DataFrame:
    """Gabung beberapa data ringkas. Baris kembar: 'max' (periode tumpang tindih) atau 'sum'."""
    df = pd.concat(frames, ignore_index=True)
    cols = [k for k in PTSF_KEYS + [PTSF_ITEM] if k in df.columns]
    df[cols] = df[cols].fillna("")
    grouped = df.groupby(cols, as_index=False, sort=False)[PTSF_QTY]
    return grouped.max() if how == "max" else grouped.sum()


def finalize_pts(df: pd.DataFrame) -> pd.DataFrame:
    """Jumlahkan per kunci (membuang kolom item), urutkan, Quantity jadi bilangan bulat bila utuh."""
    keys = [k for k in PTSF_KEYS if k in df.columns]
    out = df.groupby(keys, as_index=False, sort=False)[PTSF_QTY].sum()
    out = out.sort_values(keys[:3]).reset_index(drop=True)
    if (out[PTSF_QTY] % 1 == 0).all():
        out[PTSF_QTY] = out[PTSF_QTY].astype("int64")
    return out


def pts_to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name="FlexView_PTS", index=False)
        ws, text = writer.sheets["FlexView_PTS"], writer.book.add_format({"num_format": "@"})
        for i, col in enumerate(df.columns):
            ws.set_column(i, i, max(12, min(40, len(col) + 2)), text if col in PTSF_KEYS else None)
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(len(df), 1), len(df.columns) - 1)
    return buf.getvalue()


def read_pts_files(files) -> pd.DataFrame:
    """Satu atau banyak file FlexView_PTS (mentah/hasil pivot) -> data ringkas gabungan."""
    files = list(files) if isinstance(files, (list, tuple)) else [files]
    frames = [read_pts_compact(f)[0] for f in files]
    merged = finalize_pts(frames[0] if len(frames) == 1 else combine_pts(frames, "max"))
    log.info("FlexView_PTS: %d file, %d baris", len(files), len(merged))
    return merged


def classify_lsp(lsp: pd.Series, keys: tuple[str, ...]) -> pd.Series:
    remark = pd.Series(REMARK_NON, index=lsp.index)
    if keys:
        pattern = "|".join(re.escape(k.lower()) for k in keys)
        is_3pl = lsp.fillna("").str.lower().str.contains(pattern, regex=True)
        remark[is_3pl] = REMARK_3PL
    remark[lsp.isna() | (lsp.astype(str).str.strip() == "")] = REMARK_UNKNOWN
    return remark


def build_kpi(
    lines: pd.DataFrame,
    raw: pd.DataFrame,
    ex: pd.DataFrame,
    line_map: pd.DataFrame,
    cfg: KpiConfig,
) -> pd.DataFrame:
    df = lines.merge(line_map, on="line_id", how="left")
    df["Line Qty ZRSD013"] = df["Qty"]
    df["Qty"] = df["Alloc"].fillna(df["Qty"]).astype(int)   # line yang dipecah: qty bagian per PTS
    df = df.merge(
        ex.rename(columns={"Ex-Plan": "Ex-Plan SO", "Plan LSP": "Plan LSP SO"}),
        on="SO_key",
        how="left",
    )

    # Ex-Plan: by SO -> PODD
    df["Ex-Plan"] = df["Ex-Plan SO"].fillna(df["PODD"])
    # LSP: FlexView dulu, jika belum booking pakai Forwarder export plan
    df["LSP"] = df["LSP"].fillna(df["Plan LSP SO"])
    df["LSP Remark"] = classify_lsp(df["LSP"], cfg.keys_3pl)
    df["Match Status"] = df["Match Status"].fillna(M_NOT_BOOKED)
    df.loc[df["PTS"].notna() & df["Issue Date"].isna(), "Match Status"] = M_PTS_UNKNOWN

    # Max Booking = (ECRD -> Ex-Plan) - lead days
    ref_date = df["Estimated Cargo Ready Date"].fillna(df["Ex-Plan"])
    df["Max Booking"] = ref_date - pd.Timedelta(days=cfg.lead_days)

    booked = df["Issue Date"].notna()
    has_deadline = df["Max Booking"].notna()
    on_time = df["Issue Date"] <= df["Max Booking"]
    overdue = df["Max Booking"] < cfg.today
    df["Vendor's Booking KPI"] = np.select(
        [~has_deadline, booked & on_time, booked & ~on_time, ~booked & overdue],
        ["NO DATE", KPI_ONTIME, "FAIL", "FAIL"],
        default="PENDING",
    )
    df["Vendor's Booking Ontime Qty"] = df["Qty"].where(
        df["Vendor's Booking KPI"] == KPI_ONTIME, 0
    )

    # semua kolom asli ZRSD013 (urutan asli) + kolom hasil hitung
    raw_part = raw.loc[df["line_id"].to_numpy()].reset_index(drop=True)
    raw_part[ZR_QTY] = df["Qty"].to_numpy()
    return pd.concat([raw_part, df[COMPUTED_COLS].reset_index(drop=True)], axis=1)


def daily_kpi(df: pd.DataFrame, today: pd.Timestamp) -> pd.DataFrame:
    """KPI harian per tanggal Max Booking (hanya yang deadline-nya sudah lewat)."""
    due = df[df["Max Booking"] <= today]
    daily = (
        due.groupby("Max Booking")
        .agg(
            PO=(ZR_PO, "nunique"),
            Total_Qty=(ZR_QTY, "sum"),
            Ontime_Qty=("Vendor's Booking Ontime Qty", "sum"),
        )
        .reset_index()
    )
    daily["Fail_Qty"] = daily["Total_Qty"] - daily["Ontime_Qty"]
    daily["KPI_pct"] = (
        daily["Ontime_Qty"] / daily["Total_Qty"].replace(0, np.nan) * 100
    ).round(1)
    return daily


def split_by_remark(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    parts = {
        REMARK_3PL: df[df["LSP Remark"] == REMARK_3PL],
        REMARK_NON: df[df["LSP Remark"] == REMARK_NON],
    }
    unknown = df[df["LSP Remark"] == REMARK_UNKNOWN]
    if not unknown.empty:
        parts[REMARK_UNKNOWN] = unknown
    return parts


def for_display(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for c in out.select_dtypes(include=["datetime"]).columns:
        out[c] = out[c].dt.date
    return out


@dataclass
class ZrStyle:
    """Format file ZRSD013 asli (header, format kolom, lebar, freeze, filter)."""

    headers: dict[str, dict]
    cols: dict[str, dict]
    widths: dict[str, float]
    freeze: tuple[int, int] | None
    autofilter: bool
    header_height: float | None
    date_fmt: str


DEFAULT_DATE_FMT = "m/d/yyyy"
DATE_COMPUTED_COLS = {"Ex-Plan", "Issue Date", "Estimated Cargo Ready Date", "Max Booking"}
_BORDER = {"thin": 1, "medium": 2, "dashed": 3, "dotted": 4, "thick": 5, "double": 6, "hair": 7}


def _rgb(color) -> str | None:
    try:
        if color is not None and color.type == "rgb" and isinstance(color.rgb, str):
            return "#" + color.rgb[-6:]
    except Exception:  # noqa: BLE001 - warna tema/indexed diabaikan
        pass
    return None


def _cell_fmt(cell) -> dict:
    """Ubah style sel openpyxl menjadi dict format xlsxwriter."""
    f: dict = {"num_format": cell.number_format or "General"}
    font = cell.font
    if font is not None:
        if font.name:
            f["font_name"] = font.name
        if font.size:
            f["font_size"] = font.size
        if font.bold:
            f["bold"] = True
        if font.italic:
            f["italic"] = True
        if _rgb(font.color):
            f["font_color"] = _rgb(font.color)
    if cell.fill is not None and cell.fill.fill_type == "solid" and _rgb(cell.fill.fgColor):
        f["bg_color"] = _rgb(cell.fill.fgColor)
    al = cell.alignment
    if al is not None:
        if al.horizontal in ("left", "center", "right", "fill", "justify"):
            f["align"] = al.horizontal
        if al.vertical:
            f["valign"] = {"center": "vcenter"}.get(al.vertical, al.vertical)
        if al.wrap_text:
            f["text_wrap"] = True
    for side in ("left", "right", "top", "bottom"):
        st_ = getattr(cell.border, side).style if cell.border else None
        if st_:
            f[side] = _BORDER.get(st_, 1)
    return f


def extract_zr_style(file) -> ZrStyle | None:
    """Baca format file ZRSD013 asli. None bila csv / gagal dibaca."""
    if getattr(file, "name", "").lower().endswith((".csv", ".xlsb")):
        return None
    try:
        from openpyxl import load_workbook
        from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

        ws = load_workbook(io.BytesIO(file.getvalue())).worksheets[0]
        names = {
            c.column: str(c.value).strip() for c in ws[1] if c.value is not None
        }
        headers = {n: _cell_fmt(ws.cell(1, i)) for i, n in names.items()}
        cols = (
            {n: _cell_fmt(ws.cell(2, i)) for i, n in names.items()}
            if ws.max_row >= 2
            else {}
        )

        widths: dict[str, float] = {}
        for dim in ws.column_dimensions.values():
            if not dim.width:
                continue
            lo = dim.min or column_index_from_string(dim.index)
            hi = dim.max or lo
            for idx in range(lo, hi + 1):
                if idx in names:
                    widths[names[idx]] = dim.width

        freeze = None
        if ws.freeze_panes:
            col_letter, row = coordinate_from_string(ws.freeze_panes)
            freeze = (row - 1, column_index_from_string(col_letter) - 1)

        podd_fmt = cols.get(ZR_PODD, {}).get("num_format", "General")
        date_fmt = podd_fmt if re.search(r"[ymd]", podd_fmt.lower()) else DEFAULT_DATE_FMT
        height = ws.row_dimensions[1].height
        return ZrStyle(headers, cols, widths, freeze, bool(ws.auto_filter.ref), height, date_fmt)
    except Exception:  # noqa: BLE001 - styling opsional, jangan gagalkan proses
        log.exception("Format file ZRSD013 gagal dibaca, pakai format default")
        return None


def write_detail_sheet(
    writer: pd.ExcelWriter, name: str, df: pd.DataFrame, style: ZrStyle | None
) -> None:
    out = for_display(df)
    if style is None:
        out.to_excel(writer, sheet_name=name, index=False)
        return

    out.to_excel(writer, sheet_name=name, index=False, header=False, startrow=1)
    book, ws = writer.book, writer.sheets[name]
    cache: dict[str, object] = {}

    def fmt(d: dict):
        key = repr(sorted(d.items()))
        if key not in cache:
            cache[key] = book.add_format(d)
        return cache[key]

    orig_cols = [c for c in out.columns if c in style.headers]
    last_orig = orig_cols[-1] if orig_cols else None
    header_default = style.headers.get(last_orig, {"bold": True})
    data_default = dict(style.cols.get(ZR_PODD) or style.cols.get(last_orig) or {})

    for i, col in enumerate(out.columns):
        ws.write(0, i, col, fmt(style.headers.get(col, header_default)))
        if col in style.cols:
            col_fmt = style.cols[col]
        else:  # kolom hasil hitung: gaya kolom terakhir, format tanggal sesuai file asli
            col_fmt = {
                **data_default,
                "num_format": style.date_fmt if col in DATE_COMPUTED_COLS else "General",
            }
        width = style.widths.get(col, 18 if col not in style.headers else 12)
        ws.set_column(i, i, width, fmt(col_fmt))

    if style.header_height:
        ws.set_row(0, style.header_height)
    if style.freeze:
        ws.freeze_panes(*style.freeze)
    if style.autofilter:
        ws.autofilter(0, 0, max(len(out), 1), len(out.columns) - 1)


def to_excel_bytes(
    parts: dict[str, pd.DataFrame],
    report: pd.DataFrame,
    today: pd.Timestamp,
    style: ZrStyle | None = None,
) -> bytes:
    date_fmt = style.date_fmt if style else DEFAULT_DATE_FMT
    buf = io.BytesIO()
    with pd.ExcelWriter(
        buf, engine="xlsxwriter", datetime_format=date_fmt, date_format=date_fmt
    ) as writer:
        for remark, part in parts.items():
            write_detail_sheet(writer, f"Detail {remark}", part, style)
            for_display(daily_kpi(part, today)).to_excel(
                writer, sheet_name=f"Daily {remark}", index=False
            )
        for_display(report).to_excel(writer, sheet_name="PTS Match", index=False)
    return buf.getvalue()


def run_pipeline(
    zr_file, plan_files, fv_files, pts_files, cfg: KpiConfig
) -> tuple[pd.DataFrame, pd.DataFrame]:
    zr = read_table(zr_file, dtype={ZR_PO: str, ZR_SO: str, ZR_ITEM: str})
    plan = read_tables(plan_files, {PLAN_SO: str}, "Export Plan")
    fv = read_tables(fv_files, str, "FlexView_PGDVendorBooking")
    pts_src = read_pts_files(pts_files)

    lines, raw = prepare_zrsd013(zr)
    ex = prepare_plan(plan, lines)
    booking, dead_pts = prepare_flexview(fv, cfg)
    pts_rows = prepare_pts_rows(pts_src, booking, dead_pts, cfg)
    line_map, report = match_pts_to_lines(lines, pts_rows, booking, dead_pts)
    return build_kpi(lines, raw, ex, line_map, cfg), report


# --------------------------------------------------------------------------- #
# UI layer (hanya memanggil fungsi di atas)
# --------------------------------------------------------------------------- #
def render_match_summary(report: pd.DataFrame) -> None:
    counts = report["Match Status"].value_counts()
    bad = report[~report["Match Status"].isin([R_OK])]
    st.caption(
        "Matching PTS ke ZRSD013 (PO + Qty): "
        + ", ".join(f"{k}: {v}" for k, v in counts.items())
    )
    if not bad.empty:
        st.warning(
            f"{len(bad)} PTS belum cocok sempurna dengan ZRSD013 "
            "(CHECK / PARTIAL / NOT MATCHED / NO LINES). Periksa sebelum dipakai."
        )
        with st.expander("Lihat PTS yang perlu dicek"):
            st.dataframe(for_display(bad), use_container_width=True, hide_index=True)


def render_part(remark: str, part: pd.DataFrame, today: pd.Timestamp) -> None:
    daily = daily_kpi(part, today)
    total_qty = int(daily["Total_Qty"].sum()) if not daily.empty else 0
    ontime_qty = int(daily["Ontime_Qty"].sum()) if not daily.empty else 0
    pct = round(ontime_qty / total_qty * 100, 1) if total_qty else 0.0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Baris jatuh tempo", f"{int(len(part[part['Max Booking'] <= today])):,}")
    c2.metric("Total Qty", f"{total_qty:,}")
    c3.metric("Ontime Qty", f"{ontime_qty:,}")
    c4.metric("KPI Booking", f"{pct}%")

    status_counts = part["Vendor's Booking KPI"].value_counts().to_dict()
    st.caption("Jumlah baris per status: " + ", ".join(f"{k}: {v}" for k, v in status_counts.items()))

    st.subheader("KPI harian (per tanggal Max Booking)")
    if daily.empty:
        st.info("Belum ada PO yang jatuh tempo.")
    else:
        st.line_chart(daily.set_index("Max Booking")["KPI_pct"])
        st.dataframe(for_display(daily), use_container_width=True, hide_index=True)

    st.subheader("Detail")
    options = sorted(part["Vendor's Booking KPI"].unique())
    chosen = st.multiselect(
        "Filter status KPI", options, default=options, key=f"flt_{remark}"
    )
    st.dataframe(
        for_display(part[part["Vendor's Booking KPI"].isin(chosen)]),
        use_container_width=True,
        hide_index=True,
    )


def render_pivot_page() -> None:
    st.title("Pivot FlexView_PTS")
    st.caption(
        "Ringkas file FlexView_PTS yang besar: hanya kolom yang diperlukan, Quantity dijumlah untuk "
        "baris dengan info yang sama (mis. baris per size). Download hasilnya, lalu upload langsung "
        "di menu Hitung KPI tanpa pivot ulang."
    )
    files = st.file_uploader(
        "FlexView_PTS (boleh banyak file, mis. per bulan)",
        type=UPLOAD_TYPES,
        accept_multiple_files=True,
        key="pivot_files",
    )
    dedupe = st.checkbox(
        "Buang baris duplikat (PO + Item Line Number + PTS sama) sebelum dijumlah",
        value=True,
        key="pivot_dedupe",
        help="Mencegah Quantity terhitung dobel bila file berisi baris yang sama lebih dari sekali "
        "(termasuk tarikan bulanan yang tumpang tindih).",
    )
    st.caption("Kolom dipakai: " + ", ".join(PTSF_KEYS) + " + Quantity (dijumlah). Item Line Number hanya dipakai untuk membuang duplikat.")

    if st.button("Pivot", type="primary", disabled=not files, key="pivot_run"):
        try:
            frames, stats = [], []
            bar = st.progress(0.0, text="Membaca file...")
            for i, f in enumerate(files, start=1):
                agg, st_ = read_pts_compact(f, dedupe)
                frames.append(agg)
                stats.append(st_)
                bar.progress(i / len(files), text=f"{i}/{len(files)} file selesai")
            how = "max" if dedupe else "sum"
            result = finalize_pts(frames[0] if len(frames) == 1 else combine_pts(frames, how))
            st.session_state["pivot_result"] = (result, pd.DataFrame(stats))
        except ValueError as exc:
            st.error(str(exc))
            st.session_state.pop("pivot_result", None)
        except Exception as exc:  # noqa: BLE001
            log.exception("Pivot gagal")
            st.error(f"Terjadi error saat memproses file: {exc}")
            st.session_state.pop("pivot_result", None)

    if "pivot_result" not in st.session_state:
        return
    result, stats_df = st.session_state["pivot_result"]

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Baris asli", f"{int(stats_df['Baris asli'].sum()):,}")
    c2.metric("Baris hasil pivot", f"{len(result):,}")
    qty_raw, qty_out = int(stats_df["Qty asli"].sum()), int(result[PTSF_QTY].sum())
    c3.metric("Qty asli (semua file)", f"{qty_raw:,}")
    c4.metric("Qty hasil pivot", f"{qty_out:,}")
    if qty_raw != qty_out:
        st.info(
            f"{qty_raw - qty_out:,} Qty dibuang karena duplikat (baris yang sama dengan PO + Item Line "
            "Number + PTS, termasuk yang tumpang tindih antar file). Bandingkan Qty per PTS dengan "
            "'Total Line Quantity' di FlexView_PGDVendorBooking lewat sheet PTS Match pada hasil KPI."
        )
    n_sci = int(stats_df["Baris PTS format ilmiah (E+) dibuang"].sum())
    if n_sci:
        st.warning(
            f"{n_sci:,} baris punya Plan to Ship Numbers berformat ilmiah (mis. 6.15005E+11) dan dibuang, karena "
            "angka PTS-nya sudah rusak (kemungkinan file CSV pernah dibuka dan disimpan di Excel). Tarik ulang "
            "file tersebut dari FlexView dan jangan disimpan ulang lewat Excel."
        )
    st.dataframe(stats_df, use_container_width=True, hide_index=True)

    xlsx = pts_to_excel_bytes(result)
    d1, d2 = st.columns(2)
    d1.download_button(
        f"Download Excel ({len(xlsx) / 1_048_576:.1f} MB)",
        data=xlsx,
        file_name="FlexView_PTS_pivot.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    d2.download_button(
        "Download CSV",
        data=result.to_csv(index=False).encode("utf-8-sig"),
        file_name="FlexView_PTS_pivot.csv",
        mime="text/csv",
    )
    st.dataframe(result.head(200), use_container_width=True, hide_index=True)


def render_kpi_page() -> None:
    st.title("Vendor Booking KPI")

    with st.sidebar:
        st.header("Pengaturan")
        today = pd.Timestamp(st.date_input("Tanggal acuan (hari ini)", value=date.today()))
        lead_days = st.number_input(
            "Max Booking = ECRD minus (hari)", min_value=0, value=DEFAULT_LEAD_DAYS
        )
        keys_text = st.text_area(
            "Kata kunci LSP 3PL (satu per baris)", value="\n".join(DEFAULT_3PL_KEYS)
        )
        excluded = st.multiselect(
            "Status PTS yang dikeluarkan",
            ["Rejected", "Active", "Accepted"],
            default=DEFAULT_EXCLUDED_STATUS,
        )

    c1, c2, c3, c4 = st.columns(4)
    zr_file = c1.file_uploader("ZRSD013", type=UPLOAD_TYPES)
    plan_file = c2.file_uploader(
        "Export Plan (boleh banyak file)", type=UPLOAD_TYPES, accept_multiple_files=True, key="kpi_plan_files"
    )
    fv_file = c3.file_uploader(
        "FlexView_PGDVendorBooking (boleh banyak file)", type=UPLOAD_TYPES, accept_multiple_files=True, key="kpi_fv_files"
    )
    pts_file = c4.file_uploader(
        "FlexView_PTS (mentah atau hasil pivot; boleh banyak file)",
        type=UPLOAD_TYPES,
        accept_multiple_files=True,
        key="kpi_pts_files",
    )

    ready = all([zr_file, plan_file, fv_file, pts_file])
    if st.button("Hitung KPI", type="primary", disabled=not ready):
        cfg = KpiConfig(
            lead_days=int(lead_days),
            keys_3pl=tuple(k.strip() for k in keys_text.splitlines() if k.strip()),
            excluded_status=tuple(excluded),
            today=today,
        )
        try:
            with st.spinner("Menghitung..."):
                df, report = run_pipeline(zr_file, plan_file, fv_file, pts_file, cfg)
            st.session_state["result"] = (df, report, today, extract_zr_style(zr_file))
        except ValueError as exc:
            st.error(str(exc))
            st.session_state.pop("result", None)
        except Exception as exc:  # noqa: BLE001 - tampilkan ke user, log traceback
            log.exception("Pipeline gagal")
            st.error(f"Terjadi error saat memproses data: {exc}")
            st.session_state.pop("result", None)

    if "result" not in st.session_state:
        if not ready:
            st.info("Upload keempat file untuk memulai.")
        return

    df, report, result_today, zr_style = st.session_state["result"]
    parts = split_by_remark(df)

    st.download_button(
        "Download Excel (sheet 3PL / Non 3PL / PTS Match)",
        data=to_excel_bytes(parts, report, result_today, zr_style),
        file_name=f"Booking_KPI_{result_today:%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    render_match_summary(report)
    line_counts = df["Match Status"].value_counts()
    st.caption("Status matching per baris ZRSD013: " + ", ".join(f"{k}: {v}" for k, v in line_counts.items()))

    if REMARK_UNKNOWN in parts:
        st.warning(
            f"{len(parts[REMARK_UNKNOWN])} baris tidak punya LSP (tidak ada di FlexView maupun "
            "kolom Forwarder export plan). Lihat tab Unknown."
        )

    tabs = st.tabs(list(parts.keys()))
    for tab, (remark, part) in zip(tabs, parts.items()):
        with tab:
            render_part(remark, part, result_today)


def main() -> None:
    st.set_page_config(page_title="Vendor Booking KPI", layout="wide")
    page = st.sidebar.radio("Menu", ["Pivot FlexView_PTS", "Hitung KPI"], key="page")
    st.sidebar.divider()
    if page == "Pivot FlexView_PTS":
        render_pivot_page()
    else:
        render_kpi_page()


if __name__ == "__main__":
    main()
