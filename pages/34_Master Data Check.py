import io
import re

import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill

st.set_page_config(page_title="Size Range Checker", layout="wide")

BANNED_STATUS = {"AC", "PC"}
NO_STD_COST = {"00", "0", "IN"}
VALID_PROFIT_CENTER = "508000"

REQUIRED = [
    "X-plant status",
    "Profit Center",
    "Article No",
    "Material",
    "Material description",
    "Planning material",
    "P-P mtl status",
    "Sample Size",
    "Order size Range",
]

OK_PLANNING = {"SAMPLE SIZE - OK", "PLANNING MATERIAL"}


# ------------------------------------------------------------------
# Master sizelist panduan (urutan menentukan isi range A~B)
# ------------------------------------------------------------------
def default_master():
    m = ["3K", "4K"]
    for n in range(5, 14):
        m += [f"{n}K", f"{n}-K"]
    for n in range(1, 14):
        m += [str(n), f"{n}-"]
    m += ["14", "14-", "15", "16", "17", "18"]
    return m


# ------------------------------------------------------------------
# Fungsi bantu
# ------------------------------------------------------------------
def clean(s):
    return str(s).replace("\xa0", " ").strip()


def strip_uk(s):
    s = clean(s).upper()
    return s[3:] if s.startswith("UK_") else s


def norm_code(s):
    """Normalisasi kode angka: '508000.0' -> '508000'."""
    s = clean(s)
    return s[:-2] if re.fullmatch(r"\d+\.0", s) else s


def expand_range(rng, master):
    idx = {}
    for i, v in enumerate(master):
        idx.setdefault(v, i)

    rng = strip_uk(rng)
    if not rng:
        return [], ["Order size Range kosong"]

    sizes, errors = [], []
    for token in rng.split(","):
        token = token.strip()
        if not token:
            continue
        if "~" in token:
            a, b = [t.strip() for t in token.split("~", 1)]
            if a not in idx or b not in idx:
                errors.append(f"token '{token}' tidak ada di master")
            elif idx[a] > idx[b]:
                errors.append(f"token '{token}' urutan terbalik")
            else:
                sizes += master[idx[a] : idx[b] + 1]
        else:
            if token not in idx:
                errors.append(f"token '{token}' tidak ada di master")
            else:
                sizes.append(token)
    return sizes, errors


def desc_size(desc):
    m = re.search(r"UK_(\S+)\s*$", clean(desc), flags=re.IGNORECASE)
    return m.group(1).upper() if m else ""


def last_word(s):
    parts = clean(s).split()
    return parts[-1] if parts else ""


def parse_articles(text):
    return list(dict.fromkeys(a.upper() for a in re.split(r"[\s,;]+", text) if a.strip()))


def read_file(f):
    name = f.name.lower()
    if name.endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(f, dtype=str)
    elif name.endswith(".csv"):
        df = pd.read_csv(f, dtype=str, sep=None, engine="python")
    else:
        df = pd.read_csv(f, dtype=str, sep="\t")
    df.columns = [clean(c) for c in df.columns]
    df = df.fillna("")
    return df.apply(lambda c: c.map(clean))


# ------------------------------------------------------------------
# Proses pengecekan size range + planning material
# ------------------------------------------------------------------
def run_check(df, master):
    df = df.copy()
    df["_size"] = df["Material description"].map(desc_size)

    blank = df["Planning material"] == ""
    blank_pairs = set(zip(df.loc[blank, "Article No"], df.loc[blank, "Material"]))

    def planning_check(r):
        if r["Planning material"] == "":
            if last_word(r["Material description"]) == r["Sample Size"]:
                return "SAMPLE SIZE - OK"
            return "ERROR - WRONG SAMPLE SIZE"
        if (r["Article No"], r["Planning material"]) in blank_pairs:
            return "PLANNING MATERIAL"
        return "WRONG PLANNING MATERIAL"

    df["Planning Material Check"] = df.apply(planning_check, axis=1)

    art_rows = []
    expected_map, range_err_map, dupes_map = {}, {}, {}
    for art, g in df.groupby("Article No", sort=False):
        ranges = [r for r in g["Order size Range"].unique() if r != ""]
        errs = []
        if len(ranges) > 1:
            errs.append("Order size Range berbeda dalam satu Article: " + " | ".join(ranges))
        rng = ranges[0] if ranges else ""
        exp, e = expand_range(rng, master)
        errs += e
        expected_map[art] = exp
        range_err_map[art] = errs

        actual = [s for s in g["_size"] if s]
        missing = [s for s in exp if s not in actual]
        extra = [s for s in dict.fromkeys(actual) if s not in exp]
        dupes = [s for s in dict.fromkeys(actual) if actual.count(s) > 1]
        dupes_map[art] = dupes

        remarks = list(errs)
        if missing:
            remarks.append("Size belum ada material: " + ",".join(missing))
        if extra:
            remarks.append("Material di luar range: " + ",".join(extra))
        if dupes:
            remarks.append("Size ganda: " + ",".join(dupes))
        art_rows.append(
            {
                "Article No": art,
                "Order size Range": rng,
                "Jumlah size di range": len(exp),
                "Jumlah material": len(g),
                "Size belum ada material": ",".join(missing),
                "Material di luar range": ",".join(extra),
                "Status": "OK" if not remarks else "; ".join(remarks),
            }
        )
    summary = pd.DataFrame(art_rows)
    missing_map = {r["Article No"]: r["Size belum ada material"] for r in art_rows}

    def row_remark(r):
        art = r["Article No"]
        notes = list(range_err_map.get(art, []))
        if r["_size"] == "":
            notes.append("Size tidak terbaca dari Material description")
        elif r["_size"] not in expected_map.get(art, []):
            notes.append(f"Size {r['_size']} tidak ada di range")
        if not clean(r["Material description"]).startswith(art):
            notes.append("Article No beda dengan deskripsi")
        if missing_map.get(art):
            notes.append("Size belum ada material: " + missing_map[art])
        if r["_size"] and r["_size"] in dupes_map.get(art, []):
            notes.append(f"Size {r['_size']} ganda")
        if r["Planning Material Check"] not in OK_PLANNING:
            notes.append(r["Planning Material Check"])
        return "; ".join(notes) if notes else "OK"

    df["Expected Sizes"] = df["Article No"].map(lambda a: ",".join(expected_map.get(a, [])))
    df["Remark"] = df.apply(row_remark, axis=1)
    return df.drop(columns=["_size"]), summary


# ------------------------------------------------------------------
# Export Excel
# ------------------------------------------------------------------
def to_excel(result, summary, no_cost, bad_pc):
    buf = io.BytesIO()
    sheets = [
        ("Result", result, "Remark"),
        ("Summary per Article", summary, "Status"),
        ("Belum Ada Std Cost", no_cost, None),
        ("Profit Center Salah", bad_pc, None),
    ]
    red = PatternFill("solid", start_color="FFC7CE")
    green = PatternFill("solid", start_color="C6EFCE")
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, d, col in sheets:
            d.to_excel(xw, index=False, sheet_name=name)
            ws = xw.sheets[name]
            if col:
                ci = list(d.columns).index(col) + 1
                for row in range(2, ws.max_row + 1):
                    c = ws.cell(row=row, column=ci)
                    c.fill = green if c.value == "OK" else red
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    return buf.getvalue()


# ------------------------------------------------------------------
# UI
# ------------------------------------------------------------------
st.title("Size Range Checker")
st.caption(
    "Cek Material / Material description vs Order size Range per Article No, "
    "Planning Material Check, P-P mtl status, dan Profit Center."
)

with st.expander("Master sizelist panduan (urutan menentukan isi range)"):
    master_text = st.text_area(
        "Pisahkan dengan koma, tanpa awalan UK_",
        value=",".join(default_master()),
        height=120,
    )
master = [strip_uk(x) for x in master_text.split(",") if x.strip()]

art_text = st.text_area(
    "Article yang ingin dicek (opsional, pisahkan dengan enter / koma / spasi)",
    placeholder="B24105\nKK2177",
    height=100,
)
user_articles = parse_articles(art_text)
only_user = False
if user_articles:
    only_user = st.checkbox("Hanya cek article yang saya input", value=True)

up = st.file_uploader(
    "Upload data (xlsx / xls / csv / txt tab)",
    type=["xlsx", "xlsm", "xls", "csv", "txt", "tsv"],
)

if up:
    df = read_file(up)
    missing_cols = [c for c in REQUIRED if c not in df.columns]
    if missing_cols:
        st.error("Kolom tidak ditemukan: " + ", ".join(missing_cols))
        st.stop()

    df["Article No"] = df["Article No"].str.upper()
    df["Profit Center"] = df["Profit Center"].map(norm_code)

    # 1. Buang X-plant status AC / PC (banned)
    banned_mask = df["X-plant status"].str.upper().isin(BANNED_STATUS)
    n_banned = int(banned_mask.sum())
    banned_df = df[banned_mask]
    df = df[~banned_mask].copy()

    # 2. Cek article input user terhadap isi file
    if user_articles:
        in_file = set(banned_df["Article No"]) | set(df["Article No"])
        only_banned = [a for a in user_articles if a in set(banned_df["Article No"]) and a not in set(df["Article No"])]
        not_found = [a for a in user_articles if a not in in_file]
        if not_found:
            st.warning("Article tidak ditemukan di file: " + ", ".join(not_found))
        if only_banned:
            st.warning(
                "Article ada di file tetapi semua barisnya X-plant status AC/PC (banned, dihapus): "
                + ", ".join(only_banned)
            )
        found = [a for a in user_articles if a not in not_found and a not in only_banned]
        if found:
            st.success(f"Article ditemukan dan dicek: {', '.join(found)}")
        if only_user:
            df = df[df["Article No"].isin(user_articles)].copy()

    if n_banned:
        st.info(f"{n_banned:,} baris dengan X-plant status AC/PC dihapus (banned).")

    if df.empty:
        st.error("Tidak ada data yang bisa dicek setelah filter.")
        st.stop()

    # 3. Proses pengecekan utama
    result, summary = run_check(df, master)

    # 4. P-P mtl status 00 / IN -> belum ada standard cost
    no_cost = df[df["P-P mtl status"].str.upper().isin(NO_STD_COST)]
    no_cost = no_cost[
        ["Article No", "Model name", "Material", "Material description", "P-P mtl status", "X-plant status"]
        if "Model name" in df.columns
        else ["Article No", "Material", "Material description", "P-P mtl status", "X-plant status"]
    ]

    # 5. Profit Center blank atau bukan 508000
    bad_pc = df[df["Profit Center"] != VALID_PROFIT_CENTER]
    bad_pc = bad_pc[
        ["Article No", "Model name", "Material", "Material description", "Plant", "Profit Center"]
        if {"Model name", "Plant"} <= set(df.columns)
        else ["Article No", "Material", "Material description", "Profit Center"]
    ]

    total = len(result)
    bad = int((result["Remark"] != "OK").sum())
    art_bad = int((summary["Status"] != "OK").sum())

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("Total baris", f"{total:,}")
    c2.metric("Baris bermasalah", f"{bad:,}")
    c3.metric("Total Article", f"{len(summary):,}")
    c4.metric("Article bermasalah", f"{art_bad:,}")
    c5.metric("Belum std cost", f"{len(no_cost):,}")
    c6.metric("Profit Center salah", f"{len(bad_pc):,}")

    only_bad = st.checkbox("Hanya tampilkan yang bermasalah", value=True)

    tab1, tab2, tab3, tab4 = st.tabs(
        ["Detail per baris", "Ringkasan per Article", "Belum Ada Std Cost", "Profit Center Salah"]
    )
    with tab1:
        view = result[result["Remark"] != "OK"] if only_bad else result
        cols = [
            "Article No", "Material", "Material description", "Planning material",
            "Sample Size", "Order size Range", "Planning Material Check", "Remark",
        ]
        st.dataframe(view[cols], use_container_width=True, hide_index=True)
    with tab2:
        view = summary[summary["Status"] != "OK"] if only_bad else summary
        st.dataframe(view, use_container_width=True, hide_index=True)
    with tab3:
        st.caption("P-P mtl status 00 atau IN = belum ada standard cost.")
        st.dataframe(no_cost, use_container_width=True, hide_index=True)
    with tab4:
        st.caption("Profit Center kosong atau bukan 508000.")
        st.dataframe(bad_pc, use_container_width=True, hide_index=True)

    st.download_button(
        "Download hasil (Excel)",
        data=to_excel(result, summary, no_cost, bad_pc),
        file_name="size_range_check_result.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("Upload file data untuk memulai pengecekan.")
