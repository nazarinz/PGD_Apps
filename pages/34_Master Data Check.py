import io
import re

import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill

st.set_page_config(page_title="Material Master Checker", layout="wide")

# ==================================================================
# KONSTANTA
# ==================================================================
BANNED_STATUS = {"AC", "PC"}
NO_STD_COST = {"00", "0", "IN"}
VALID_PROFIT_CENTER = "508000"
OK_PLANNING = {"SAMPLE SIZE - OK", "PLANNING MATERIAL"}

PLANT_REQUIRED = [
    "X-plant status", "Profit Center", "Article No", "Material",
    "Material description", "Planning material", "P-P mtl status",
    "Sample Size", "Order size Range",
]
SALES_REQUIRED = [
    "Material", "Material description", "Sales org.", "Distr. Chl",
    "Pricing Ref. Mtl", "Product Hierarchy", "Item category group", "Gen. item cat. grp",
]
ITEM_COLS = ["Item category group", "Gen. item cat. grp"]
ITEM_VALUE = "SAMM"
STATUS_COLS = ["X-DChain status", "DChain status"]

COMPARISON_COMBOS = (("4020", "10"), ("5030", "10"), ("5030", "TT"))
DEFAULT_COMBOS = ", ".join(f"{org}|{channel}" for org, channel in COMPARISON_COMBOS)
DEFAULT_ALIGN = [
    "Product Hierarchy", "Pricing Ref. Mtl", "Mtl statistics grp",
    "Material pricing grp", "Acct assignment grp", "Item category group",
    "Gen. item cat. grp", "Minimum order quantity", "Minimum delivery quantity",
    "Max. delivery qty",
]

DEFAULT_PH = """A0060B0260C0000290|ORIGINALS
A0060B0260C0001750|SKATEBOARDING
A0060B0260C0000270|BASKETBALL
A0060B0400C0002550|SPORTSWEAR
A0060B0400C0000270|BASKETBALL
A0430B0090C0001870|RUNNING
A0430B0090C0001950|TRAIL RUNNING
A0070B0090C0000600|TRACK AND FIELD
A0140B0590C0000790|FOOTBALL/SOCCER
A0030B0080C0000160|HIKING
A0120B1520C0000670|BADMINTON
A0180B1520C0000950|CRICKET
A0210B1520C0000980|INDOOR
A0250B1520C0001080|BOXING
A0420B1520C0001850|CYCLING
A0440B1520C0001970|WRESTLING
A0450B1520C0000260|TENNIS
A0470B1520C0002050|FENCING
A0480B1520C0002060|WEIGHTLIFTING
A0520B1520C0002130|FIELD HOCKEY
A0530B1520C0000420|OLYMPIC SPORTS
A0160B0640C0002570|NOT SPORTS SPECIFIC
A0160B0640C0000590|SPORT STYLE
A0160B0640C0001010|AMERICAN FOOTBALL
A0160B0640C0002070|MOTORSPORT
A0570B1520C0002620|BOBSLEIGH
A0030B0080C0000080|OUTDOOR"""


def default_master():
    m = ["3K", "4K"]
    for n in range(5, 14):
        m += [f"{n}K", f"{n}-K"]
    for n in range(1, 14):
        m += [str(n), f"{n}-"]
    m += ["14", "14-", "15", "16", "17", "18"]
    return m


# ==================================================================
# FUNGSI BANTU UMUM
# ==================================================================
def clean(s):
    return str(s).replace("\xa0", " ").strip()


def strip_uk(s):
    s = clean(s).upper()
    return s[3:] if s.startswith("UK_") else s


def norm_code(s):
    s = clean(s)
    return s[:-2] if re.fullmatch(r"\d+\.0", s) else s


def parse_articles(text):
    return list(dict.fromkeys(a.upper() for a in re.split(r"[\s,;]+", text) if a.strip()))


def article_of(desc):
    parts = clean(desc).split()
    return parts[0].upper() if parts else ""


def read_file(f):
    name = f.name.lower()
    if name.endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(f, dtype=str)
    elif name.endswith(".csv"):
        df = pd.read_csv(f, dtype=str, sep=None, engine="python")
    else:
        df = pd.read_csv(f, dtype=str, sep="\t")
    df.columns = [clean(c) for c in df.columns]
    df = df.rename(columns={"Material desctiption": "Material description"})
    df = df.fillna("")
    return df.apply(lambda c: c.map(clean))


def to_excel(sheets):
    """sheets = [(nama, df, kolom_status_atau_None)]"""
    buf = io.BytesIO()
    red = PatternFill("solid", start_color="FFC7CE")
    green = PatternFill("solid", start_color="C6EFCE")
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, d, col in sheets:
            name = name[:31]
            d.to_excel(xw, index=False, sheet_name=name)
            ws = xw.sheets[name]
            if col and col in d.columns:
                ci = list(d.columns).index(col) + 1
                for row in range(2, ws.max_row + 1):
                    c = ws.cell(row=row, column=ci)
                    c.fill = green if c.value == "OK" else red
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    return buf.getvalue()


def article_notice(user_articles, found_set, banned_only=()):
    if not user_articles:
        return
    not_found = [a for a in user_articles if a not in found_set and a not in banned_only]
    if not_found:
        st.warning("Article tidak ditemukan di file: " + ", ".join(not_found))
    if banned_only:
        st.warning(
            "Article ada di file tetapi semua barisnya X-plant status AC/PC (banned, dihapus): "
            + ", ".join(banned_only)
        )
    ok = [a for a in user_articles if a in found_set]
    if ok:
        st.success("Article ditemukan dan dicek: " + ", ".join(ok))


# ==================================================================
# PLANT LEVEL
# ==================================================================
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
                sizes += master[idx[a]: idx[b] + 1]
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


def plant_check(df, master):
    df = df.copy().reset_index(drop=True)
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

    art_rows, expected_map, range_err_map, dupes_map = [], {}, {}, {}
    for art, g in df.groupby("Article No", sort=False):
        ranges = [r for r in g["Order size Range"].unique() if r != ""]
        errs = []
        if len(ranges) > 1:
            errs.append("Order size Range berbeda dalam satu Article: " + " | ".join(ranges))
        rng = ranges[0] if ranges else ""
        exp, e = expand_range(rng, master)
        errs += e
        expected_map[art], range_err_map[art] = exp, errs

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
        art_rows.append({
            "Article No": art,
            "Order size Range": rng,
            "Jumlah size di range": len(exp),
            "Jumlah material": len(g),
            "Size belum ada material": ",".join(missing),
            "Material di luar range": ",".join(extra),
            "Status": "OK" if not remarks else "; ".join(remarks),
        })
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


def render_plant(df, master, user_articles, only_user):
    df = df.copy()
    df["Article No"] = df["Article No"].str.upper()
    df["Profit Center"] = df["Profit Center"].map(norm_code)

    banned_mask = df["X-plant status"].str.upper().isin(BANNED_STATUS)
    banned_df = df[banned_mask]
    df = df[~banned_mask].copy()

    if user_articles:
        only_banned = [a for a in user_articles
                       if a in set(banned_df["Article No"]) and a not in set(df["Article No"])]
        article_notice(user_articles, set(df["Article No"]), only_banned)
        if only_user:
            df = df[df["Article No"].isin(user_articles)].copy()

    if len(banned_df):
        st.info(f"{len(banned_df):,} baris dengan X-plant status AC/PC dihapus (banned).")
    if df.empty:
        st.error("Tidak ada data Plant level yang bisa dicek setelah filter.")
        return df

    result, summary = plant_check(df, master)

    c1 = [c for c in ["Article No", "Model name", "Material", "Material description",
                      "P-P mtl status", "X-plant status"] if c in df.columns]
    no_cost = df[df["P-P mtl status"].str.upper().isin(NO_STD_COST)][c1]
    c2 = [c for c in ["Article No", "Model name", "Material", "Material description",
                      "Plant", "Profit Center"] if c in df.columns]
    bad_pc = df[df["Profit Center"] != VALID_PROFIT_CENTER][c2]

    m = st.columns(6)
    m[0].metric("Total baris", f"{len(result):,}")
    m[1].metric("Baris bermasalah", f"{int((result['Remark'] != 'OK').sum()):,}")
    m[2].metric("Total Article", f"{len(summary):,}")
    m[3].metric("Article bermasalah", f"{int((summary['Status'] != 'OK').sum()):,}")
    m[4].metric("Belum std cost", f"{len(no_cost):,}")
    m[5].metric("Profit Center salah", f"{len(bad_pc):,}")

    only_bad = st.checkbox("Hanya tampilkan yang bermasalah", value=True, key="p_bad")
    t = st.tabs(["Detail per baris", "Ringkasan per Article", "Belum Ada Std Cost", "Profit Center Salah"])
    with t[0]:
        view = result[result["Remark"] != "OK"] if only_bad else result
        cols = ["Article No", "Material", "Material description", "Planning material",
                "Sample Size", "Order size Range", "Planning Material Check", "Remark"]
        st.dataframe(view[cols], use_container_width=True, hide_index=True)
    with t[1]:
        view = summary[summary["Status"] != "OK"] if only_bad else summary
        st.dataframe(view, use_container_width=True, hide_index=True)
    with t[2]:
        st.caption("P-P mtl status 00 atau IN = belum ada standard cost.")
        st.dataframe(no_cost, use_container_width=True, hide_index=True)
    with t[3]:
        st.caption("Profit Center kosong atau bukan 508000.")
        st.dataframe(bad_pc, use_container_width=True, hide_index=True)

    st.download_button(
        "Download hasil Plant Level (Excel)",
        data=to_excel([
            ("Result", result, "Remark"),
            ("Summary per Article", summary, "Status"),
            ("Belum Ada Std Cost", no_cost, None),
            ("Profit Center Salah", bad_pc, None),
        ]),
        file_name="plant_level_check_result.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="p_dl",
    )
    return df


# ==================================================================
# SALES ORG LEVEL
# ==================================================================
def parse_combos(text):
    out = []
    for t in text.split(","):
        if "|" in t:
            a, b = [x.strip().upper() for x in t.split("|", 1)]
            out.append((a, b))
    return out


def parse_ph(text):
    mp = {}
    for line in text.splitlines():
        if "|" in line:
            k, v = line.split("|", 1)
            mp[k.strip().upper()] = v.strip()
    return mp


def salesorg_check(df, combos, align_cols, ph_map):
    df = df.copy().reset_index(drop=True)
    df["Article No"] = df["Material description"].map(article_of)
    df["Sales org."] = df["Sales org."].map(norm_code)
    df["Distr. Chl"] = df["Distr. Chl"].map(norm_code).str.upper()
    df["Product Hierarchy"] = df["Product Hierarchy"].str.upper()
    df["PH Convert"] = df["Product Hierarchy"].map(ph_map).fillna("")
    df["_combo"] = list(zip(df["Sales org."], df["Distr. Chl"]))
    expected = set(combos)
    align_cols = [c for c in align_cols if c in df.columns]

    present = df.groupby("Material")["_combo"].apply(set).to_dict()
    missing_map = {m: sorted(expected - p) for m, p in present.items() if expected - p}
    dup = df.duplicated(["Material", "Sales org.", "Distr. Chl"], keep=False)

    # Cakupan kedua perbandingan tetap, meski daftar kombinasi wajib diubah.
    comparison = df[df["_combo"].isin(COMPARISON_COMBOS)]
    align_rows, align_map = [], {}
    for mat, g in comparison.groupby("Material", sort=False):
        diffs = [c for c in align_cols if g[c].nunique() > 1]
        align_map[mat] = diffs
        for c in diffs:
            align_rows.append({
                "Article No": g["Article No"].iloc[0], "Material": mat, "Kolom": c,
                "Nilai berbeda": " | ".join(f"{a}/{b}={v or '(blank)'}" for a, b, v in
                                            zip(g["Sales org."], g["Distr. Chl"], g[c])),
            })
    misalign_df = pd.DataFrame(align_rows, columns=["Article No", "Material", "Kolom", "Nilai berbeda"])

    # Product Hierarchy harus sama antar size dalam satu article
    art_ph = comparison.groupby("Article No")["Product Hierarchy"].nunique()
    art_ph_bad = set(art_ph[art_ph > 1].index)

    ref_expected = df["Material"].str[:15]

    def row_remark(r):
        notes = []
        if expected and r["_combo"] not in expected:
            notes.append(f"Kombinasi {r['Sales org.']}/{r['Distr. Chl']} tidak diharapkan")
        if dup[r.name]:
            notes.append(f"Kombinasi {r['Sales org.']}/{r['Distr. Chl']} ganda")
        miss = missing_map.get(r["Material"])
        if miss:
            notes.append("Kombinasi belum ada: " + ",".join(f"{a}/{b}" for a, b in miss))
        in_scope = r["_combo"] in COMPARISON_COMBOS
        if in_scope and align_map.get(r["Material"]):
            notes.append("Tidak aligned: " + ",".join(align_map[r["Material"]]))
        if r["Pricing Ref. Mtl"] != ref_expected[r.name]:
            notes.append(f"Pricing Ref. Mtl harusnya {ref_expected[r.name]}")
        if r["Product Hierarchy"] == "":
            notes.append("Product Hierarchy kosong")
        elif r["PH Convert"] == "":
            notes.append(f"Product Hierarchy {r['Product Hierarchy']} tidak ada di mapping")
        if in_scope and r["Article No"] in art_ph_bad:
            notes.append("Product Hierarchy beda antar size dalam article")
        for col in ITEM_COLS:
            if r[col].upper() != ITEM_VALUE:
                notes.append(f"{col} = '{r[col] or 'blank'}' (harusnya {ITEM_VALUE})")
        return "; ".join(notes) if notes else "OK"

    df["Remark"] = df.apply(row_remark, axis=1)

    # susun kolom: Article No di depan, PH Convert di sebelah Product Hierarchy
    cols = [c for c in df.columns if c not in ("_combo", "Article No", "PH Convert", "Remark")]
    cols.insert(cols.index("Product Hierarchy") + 1, "PH Convert")
    result = df[["Article No"] + cols + ["Remark"]]

    # ringkasan per article
    rows = []
    for art, g in result.groupby("Article No", sort=False):
        bad = int((g["Remark"] != "OK").sum())
        rows.append({
            "Article No": art,
            "Jumlah material": g["Material"].nunique(),
            "Jumlah baris": len(g),
            "Baris bermasalah": bad,
            "Status": "OK" if bad == 0 else f"{bad} baris bermasalah",
        })
    summary = pd.DataFrame(rows)

    miss_df = pd.DataFrame([
        {"Article No": df.loc[df["Material"] == m, "Article No"].iloc[0], "Material": m,
         "Kombinasi belum ada": ",".join(f"{a}/{b}" for a, b in v)}
        for m, v in missing_map.items()
    ], columns=["Article No", "Material", "Kombinasi belum ada"])

    pr_bad = result[result["Pricing Ref. Mtl"] != ref_expected][
        ["Article No", "Material", "Sales org.", "Distr. Chl", "Pricing Ref. Mtl"]].copy()
    pr_bad["Seharusnya (15 digit)"] = pr_bad["Material"].str[:15]

    item_bad = result[
        (result[ITEM_COLS[0]].str.upper() != ITEM_VALUE) | (result[ITEM_COLS[1]].str.upper() != ITEM_VALUE)
    ][["Article No", "Material", "Sales org.", "Distr. Chl"] + ITEM_COLS]

    sc = [c for c in STATUS_COLS if c in result.columns]
    if sc:
        status_df = result.loc[(result[sc] != "").any(axis=1),
                               ["Article No", "Material", "Sales org.", "Distr. Chl"] + sc]
    else:
        status_df = pd.DataFrame(columns=["Article No", "Material"])

    return result, summary, miss_df, misalign_df, pr_bad, item_bad, status_df


def render_sales(df, combos, align_cols, ph_map, user_articles, only_user, plant_df):
    df = df.copy()
    df["Article No"] = df["Material description"].map(article_of)

    # material banned di plant level tidak ikut dicek
    if plant_df is not None and "X-plant status" in plant_df.columns:
        bmask = plant_df["X-plant status"].str.upper().isin(BANNED_STATUS)
        banned_mats = set(plant_df.loc[bmask, "Material"])
        n = int(df["Material"].isin(banned_mats).sum())
        if n:
            df = df[~df["Material"].isin(banned_mats)].copy()
            st.info(f"{n:,} baris Sales Org dilewati karena materialnya X-plant status AC/PC di Plant level.")

    if user_articles:
        article_notice(user_articles, set(df["Article No"]))
        if only_user:
            df = df[df["Article No"].isin(user_articles)].copy()
    if df.empty:
        st.error("Tidak ada data Sales Org yang bisa dicek setelah filter.")
        return

    result, summary, miss_df, misalign_df, pr_bad, item_bad, status_df = salesorg_check(
        df, combos, align_cols, ph_map)

    # bandingkan dengan plant level
    not_extended = pd.DataFrame()
    not_in_plant = pd.DataFrame()
    if plant_df is not None:
        pdf = plant_df
        if "X-plant status" in pdf.columns:
            pdf = pdf[~pdf["X-plant status"].str.upper().isin(BANNED_STATUS)]
        if user_articles and only_user and "Article No" in pdf.columns:
            pdf = pdf[pdf["Article No"].str.upper().isin(user_articles)]
        keep = [c for c in ["Article No", "Material", "Material description", "Plant"] if c in pdf.columns]
        not_extended = pdf[~pdf["Material"].isin(set(result["Material"]))][keep].drop_duplicates()
        not_in_plant = (result[~result["Material"].isin(set(plant_df["Material"]))]
                        [["Article No", "Material", "Material description"]].drop_duplicates())

    m = st.columns(6)
    m[0].metric("Total baris", f"{len(result):,}")
    m[1].metric("Baris bermasalah", f"{int((result['Remark'] != 'OK').sum()):,}")
    m[2].metric("Kombinasi kurang", f"{len(miss_df):,}")
    m[3].metric("Tidak aligned", f"{misalign_df['Material'].nunique() if len(misalign_df) else 0:,}")
    m[4].metric("Pricing Ref salah", f"{len(pr_bad):,}")
    m[5].metric("Item cat bukan SAMM", f"{len(item_bad):,}")

    only_bad = st.checkbox("Hanya tampilkan yang bermasalah", value=True, key="s_bad")
    t = st.tabs(["Detail per baris", "Ringkasan per Article", "Kombinasi Hilang", "Tidak Aligned",
                 "Pricing Ref Salah", "Item Cat Bukan SAMM", "Status DChain", "Vs Plant Level"])
    with t[0]:
        view = result[result["Remark"] != "OK"] if only_bad else result
        cols = ["Article No", "Material", "Sales org.", "Distr. Chl", "Pricing Ref. Mtl",
                "Product Hierarchy", "PH Convert"] + ITEM_COLS + ["Remark"]
        st.dataframe(view[cols], use_container_width=True, hide_index=True)
    with t[1]:
        view = summary[summary["Status"] != "OK"] if only_bad else summary
        st.dataframe(view, use_container_width=True, hide_index=True)
    with t[2]:
        st.caption("Material yang belum punya salah satu kombinasi Sales org./Distr. Chl yang diharapkan.")
        st.dataframe(miss_df, use_container_width=True, hide_index=True)
    with t[3]:
        st.caption("Material yang nilainya berbeda antar 3 Sales org. level.")
        st.dataframe(misalign_df, use_container_width=True, hide_index=True)
    with t[4]:
        st.caption("Pricing Ref. Mtl harus sama dengan 15 digit pertama Material.")
        st.dataframe(pr_bad, use_container_width=True, hide_index=True)
    with t[5]:
        st.caption("Item category group / Gen. item cat. grp selain SAMM atau kosong.")
        st.dataframe(item_bad, use_container_width=True, hide_index=True)
    with t[6]:
        st.caption("Baris dengan X-DChain status atau DChain status terisi.")
        st.dataframe(status_df, use_container_width=True, hide_index=True)
    with t[7]:
        if plant_df is not None:
            st.write("**Ada di Plant level, belum ada di Sales Org:**")
            st.dataframe(not_extended, use_container_width=True, hide_index=True)
            st.write("**Ada di Sales Org, tidak ada di Plant level:**")
            st.dataframe(not_in_plant, use_container_width=True, hide_index=True)
        else:
            st.info("Upload data Plant level di atas untuk mengaktifkan cek ini.")

    sheets = [
        ("Result", result, "Remark"),
        ("Summary per Article", summary, "Status"),
        ("Kombinasi Hilang", miss_df, None),
        ("Tidak Aligned", misalign_df, None),
        ("Pricing Ref Salah", pr_bad, None),
        ("Item Cat Bukan SAMM", item_bad, None),
        ("Status DChain Terisi", status_df, None),
    ]
    if plant_df is not None:
        sheets += [("Belum Extend Sales Org", not_extended, None), ("Tidak Ada di Plant", not_in_plant, None)]
    st.download_button(
        "Download hasil Sales Org Level (Excel)",
        data=to_excel(sheets),
        file_name="salesorg_level_check_result.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="s_dl",
    )


# ==================================================================
# UI
# ==================================================================
st.title("Material Master Checker")
st.caption("Plant Level (size range, planning material, std cost, profit center) "
           "dan Sales Org Level (kombinasi, alignment, pricing ref, product hierarchy, item category).")

with st.expander("Pengaturan Plant Level: master sizelist panduan"):
    master_text = st.text_area("Pisahkan dengan koma, tanpa awalan UK_",
                               value=",".join(default_master()), height=110)
master = [strip_uk(x) for x in master_text.split(",") if x.strip()]

with st.expander("Pengaturan Sales Org Level"):
    combo_text = st.text_input("Kombinasi Sales org.|Distr. Chl yang harus ada per material",
                               value=DEFAULT_COMBOS)
    st.caption("Alignment dan perbandingan Product Hierarchy antar size hanya berlaku "
               "untuk 4020/10, 5030/10, dan 5030/TT.")
    align_cols = st.multiselect("Kolom yang harus aligned pada tiga kombinasi tersebut",
                                options=DEFAULT_ALIGN, default=DEFAULT_ALIGN)
    ph_text = st.text_area("Mapping Product Hierarchy | Nama (format kode|nama, satu per baris)",
                           value=DEFAULT_PH, height=200)
combos = parse_combos(combo_text)
ph_map = parse_ph(ph_text)

art_text = st.text_area("Article yang ingin dicek (opsional, pisahkan dengan enter / koma / spasi)",
                        placeholder="B24105\nKK2177", height=90)
user_articles = parse_articles(art_text)
only_user = st.checkbox("Hanya cek article yang saya input", value=True) if user_articles else False

FTYPES = ["xlsx", "xlsm", "xls", "csv", "txt", "tsv"]
u1, u2 = st.columns(2)
plant_up = u1.file_uploader("Upload data PLANT level", type=FTYPES, key="up_plant")
sales_up = u2.file_uploader("Upload data SALES ORG level", type=FTYPES, key="up_sales")

if not plant_up and not sales_up:
    st.info("Upload minimal satu file untuk memulai pengecekan.")

plant_raw = None
if plant_up:
    plant_raw = read_file(plant_up)
    miss = [c for c in PLANT_REQUIRED if c not in plant_raw.columns]
    if miss:
        st.error("Plant level, kolom tidak ditemukan: " + ", ".join(miss))
        plant_raw = None

sales_raw = None
if sales_up:
    sales_raw = read_file(sales_up)
    miss = [c for c in SALES_REQUIRED if c not in sales_raw.columns]
    if miss:
        st.error("Sales Org level, kolom tidak ditemukan: " + ", ".join(miss))
        sales_raw = None

tab_plant, tab_sales = st.tabs(["Plant Level", "Sales Org Level"])

with tab_plant:
    if plant_raw is not None:
        render_plant(plant_raw, master, user_articles, only_user)
    else:
        st.info("Upload data Plant level.")

with tab_sales:
    if sales_raw is not None:
        plant_ref = None
        if plant_raw is not None:
            plant_ref = plant_raw.copy()
            plant_ref["Article No"] = plant_ref["Article No"].str.upper()
        render_sales(sales_raw, combos, align_cols, ph_map, user_articles, only_user, plant_ref)
    else:
        st.info("Upload data Sales Org level.")
