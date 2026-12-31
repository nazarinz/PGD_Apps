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
import re
from dataclasses import dataclass
from datetime import date

import numpy as np
import pandas as pd
import streamlit as st

from utils.vendor_booking_kpi import (
    DEFAULT_LEAD_DAYS, DEFAULT_3PL_KEYS, DEFAULT_EXCLUDED_STATUS,
    UPLOAD_TYPES, PTSF_KEYS, PTSF_QTY, ZR_PODD, R_OK, REMARK_UNKNOWN,
    KpiConfig, log, read_pts_compact, combine_pts, finalize_pts,
    pts_to_excel_bytes, run_pipeline, daily_kpi, split_by_remark,
)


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
            st.session_state["vendor_booking_result"] = (df, report, today, extract_zr_style(zr_file))
        except ValueError as exc:
            st.error(str(exc))
            st.session_state.pop("vendor_booking_result", None)
        except Exception as exc:  # noqa: BLE001 - tampilkan ke user, log traceback
            log.exception("Pipeline gagal")
            st.error(f"Terjadi error saat memproses data: {exc}")
            st.session_state.pop("vendor_booking_result", None)

    if "vendor_booking_result" not in st.session_state:
        if not ready:
            st.info("Upload keempat file untuk memulai.")
        return

    df, report, result_today, zr_style = st.session_state["vendor_booking_result"]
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
