"""Stockist stock: closing-stock files from the SSRs' DMS, set against their secondary sales (stock cover in days)."""
from __future__ import annotations
import io
import re
from pathlib import Path
import pandas as pd
import streamlit as st

from . import config as C, ui

STOCK_RX = re.compile(r"stock", re.I)                 # "Stockist Closing stock 21Dec.xlsx", "Stockist stock Jan27.xlsx" ...
SALE_MONTHS = 3                                        # average of the last 3 full months of secondary sales
BANDS = [(-1, "Out of stock"), (15, "Low (under 15 days)"), (45, "Normal (15-45 days)"), (90, "High (45-90 days)"),
         (10**9, "Overstock (over 90 days)")]
DEAD = "No sale in 3 months"
PACK_RX = r"(?i)\s*-\s*(\d+(\.\d+)?|\d/\d)\s*(X|L|LT|KG|ML|G)(?![A-Z]).*$"   # "-20 X 0.9 L PROMO", "-1/2 L", "-210L BRL"
ORDER = ["Out of stock", "Low (under 15 days)", "Normal (15-45 days)", "High (45-90 days)", "Overstock (over 90 days)", DEAD]
NAMES = {199950: "Doshi Enterprises", 200749: "AMCO Distributor [SSA]", 262098: "Madhuban Enterprises"}


def stock_files() -> list[Path]:
    try:
        fs = [f for f in C.DATA_DIR.iterdir() if f.is_file() and not f.name.startswith(("~$", "."))
              and f.suffix.lower() in C.EXTENSIONS and STOCK_RX.search(f.stem)
              and not f.name.lower().startswith(("primary", "secondary", "target"))]
    except OSError:
        return []
    return sorted(fs, key=lambda f: f.stat().st_mtime)


def _norm(x) -> str:
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def _read_one(f: Path) -> pd.DataFrame:
    """One stock export -> rows of stockist, SKU, bucket, litres, value. Finds the sheet / header row by its columns."""
    sheets = {"csv": pd.read_csv(f, header=None, dtype=object)} if f.suffix.lower() == ".csv" else pd.read_excel(f, sheet_name=None, header=None)
    for raw in sheets.values():
        for i in range(min(15, len(raw))):
            cols = [_norm(c) for c in raw.iloc[i]]
            if "skucode" in cols and any(c.startswith("productquantity") for c in cols):
                df = raw.iloc[i + 1:].copy()
                df.columns = cols
                break
        else:
            continue
        pick = lambda *ns: next((c for c in df.columns if any(c.startswith(n) for n in ns)), None)
        out = pd.DataFrame({
            "stockist_code": pd.to_numeric(df[pick("stockistcode")], errors="coerce"),
            "stockist_file": df[pick("stockistname")].astype(str).str.strip(),
            "sku": pd.to_numeric(df[pick("skucode")], errors="coerce"),
            "sku_name": df[pick("skuname")].astype(str).str.strip(),
            "product": df[pick("productname")].astype(str).str.strip() if pick("productname") else "",
            "bucket": df[pick("statusbucket")].astype(str).str.strip() if pick("statusbucket") else "Good",
            "pack_l": pd.to_numeric(df[pick("uombaseqty")], errors="coerce") if pick("uombaseqty") else float("nan"),
            "units": pd.to_numeric(df[pick("inventoryquantity")], errors="coerce") if pick("inventoryquantity") else float("nan"),
            "litres": pd.to_numeric(df[pick("productquantity")], errors="coerce"),
            "value": pd.to_numeric(df[pick("productvalue")], errors="coerce") if pick("productvalue") else 0.0,
        })
        dcol = pick("date")
        when = pd.to_datetime(df[dcol], errors="coerce", dayfirst=True).max() if dcol else pd.NaT
        out["as_on"] = when if pd.notna(when) else pd.Timestamp(f.stat().st_mtime, unit="s").normalize()
        out["file"] = f.name
        out = out.dropna(subset=["sku", "stockist_code"])
        out = out[(out.litres.fillna(0) != 0) & ~out.sku_name.str.upper().str.contains("|".join(C.EXCLUDE_SKU_PATTERNS))]
        out[["sku", "stockist_code"]] = out[["sku", "stockist_code"]].astype("int64")
        out["value"] = out.value.fillna(0.0)
        return out
    raise ValueError(f"{f.name}: no sheet with 'SKU Code' and 'Product Quantity' columns")


@st.cache_data(show_spinner=False)
def _load(sig: tuple) -> tuple[pd.DataFrame, list[str]]:
    frames, probs = [], []
    for name, _ in sig:
        try:
            frames.append(_read_one(C.DATA_DIR / name))
        except Exception as e:                          # a bad file is reported, the others still load
            probs.append(f"{name}: {e}")
    if not frames:
        return pd.DataFrame(), probs
    d = pd.concat(frames, ignore_index=True)
    # Two files for the same stock date: the newer file wins.
    newest = d.groupby("as_on").file.agg(lambda s: s.iloc[-1])
    d = d[d.file == d.as_on.map(newest)]
    d["saleable"] = ~d.bucket.str.lower().str.startswith("def")
    return d, probs


def load() -> tuple[pd.DataFrame, list[str]]:
    fs = stock_files()
    return _load(tuple((f.name, f.stat().st_mtime) for f in fs))


# ---------------------------------------------------------------- PDS products (Sales Review/PDS/<tier>/PDS_<grade>.pdf)
PDS_DIR = C.DATA_DIR.parent / "PDS"
TIER_ORDER = ["Premium", "Aspirational", "MASS"]          # a grade filed under two tiers takes the first
PDS_ALIAS = {"SERVO HYPERSPORT F5": "Premium"}             # F5 billed without a grade in SAP; its grades are in Premium
GRADE_RX = re.compile(r"\d+W-\d+", re.I)


def _key(x) -> str:
    x = re.sub(r"\s+-\s+[\d.]+\s*(HDPE|L|LT)?\b.*$", "", str(x).upper())   # "SERVO PRIDE XL PLUS 15W-40 - 1 HDPE"
    return re.sub(r"[^A-Z0-9]", "", x)


@st.cache_data(show_spinner=False)
def _pds(sig: tuple) -> dict:
    out = {}
    for rel, _ in sig:
        tier, stem = Path(rel).parent.name, Path(rel).stem
        n = re.sub(r"\(\d\)", "", re.sub(r"^PDS[_ ]", "", stem, flags=re.I)).replace("_", " ").strip()
        gs = GRADE_RX.findall(n)
        names = [f"{n[:n.upper().index(gs[0].upper())].replace('(', '').strip()} {g}" for g in gs] if len(gs) > 1 else [n]
        for nm in names:
            k = _key(nm)
            if k not in out or TIER_ORDER.index(tier) < TIER_ORDER.index(out[k][1]):
                out[k] = (nm.upper(), tier)
    for nm, tier in PDS_ALIAS.items():
        out.setdefault(_key(nm), (nm, tier))
    return out


def pds_grades() -> dict:
    """{name key: (grade name, tier)} from the PDS folder; tier = the sub-folder (Premium / Aspirational / MASS)."""
    try:
        fs = [f for f in PDS_DIR.rglob("*") if f.is_file() and f.suffix.lower() in (".pdf", ".docx", ".doc")
              and f.parent.name in TIER_ORDER]
    except OSError:
        return {}
    return _pds(tuple(sorted((str(f.relative_to(PDS_DIR)), f.stat().st_mtime) for f in fs)))


def product_names(stk: pd.DataFrame, sec: pd.DataFrame) -> pd.Series:
    """pcode -> product name: the sales master name, else the stock SKU name without its pack."""
    m = sec.groupby("pcode")["product"].last()
    m = m[~m.astype(str).str.strip().isin(["", "nan", "None", "-"])]
    g = stk.assign(pc=stk.sku // 1000).groupby("pc").sku_name.last().str.replace(PACK_RX, "", regex=True)
    return pd.concat([m, g[~g.index.isin(m.index)]]).astype(str).str.strip()


def tiers(stk: pd.DataFrame, sec: pd.DataFrame) -> pd.Series:
    """pcode -> PDS tier, for products whose name is a PDS grade."""
    pds = pds_grades()
    return product_names(stk, sec).map(lambda n: pds.get(_key(n), (None, None))[1]).dropna()


def missing_grades(stk: pd.DataFrame, sec: pd.DataFrame, sec_last, cv: pd.DataFrame) -> pd.DataFrame:
    """PDS grades an SSR neither holds nor sold in the sales window."""
    pds = pds_grades()
    have = cv.assign(k=cv.Product.map(_key)).groupby("SSR").k.agg(set)
    rows = [{"SSR": nm, "Tier": tier, "PDS grade": g} for nm in NAMES.values()
            for k, (g, tier) in pds.items() if k not in have.get(nm, set()) and k != _key("SERVO HYPERSPORT F5")]
    t = pd.DataFrame(rows, columns=["SSR", "Tier", "PDS grade"])
    t["_o"] = t.Tier.map({x: i for i, x in enumerate(TIER_ORDER)})
    return t.sort_values(["SSR", "_o", "PDS grade"]).drop(columns="_o").reset_index(drop=True)


def _band(days, stock, sale) -> str:
    if sale <= 0:
        return DEAD if stock > 0 else ""
    if stock <= 0:
        return "Out of stock"
    for lim, lab in BANDS[1:]:
        if days < lim: return lab
    return BANDS[-1][1]


def sales_window(sec_last) -> tuple[pd.Timestamp, pd.Timestamp]:
    """Last SALE_MONTHS full months of secondary (a month running to its last day counts as full)."""
    last = pd.Timestamp(sec_last)
    end = last if (last + pd.Timedelta(days=1)).day == 1 else last.replace(day=1) - pd.Timedelta(days=1)
    start = (end.replace(day=1) - pd.DateOffset(months=SALE_MONTHS - 1))
    return start, end


def cover(stk: pd.DataFrame, sec: pd.DataFrame, sec_last, level: str = "Product", tier: pd.Series | None = None) -> pd.DataFrame:
    """One row per SSR x product (all packs) or SSR x SKU: saleable stock, average monthly secondary sales, days of cover."""
    start, end = sales_window(sec_last)
    s = sec[(sec.date >= start) & (sec.date <= end) & sec.stockist_code.isin(NAMES)].copy()
    s["sku"] = s.pcode * 1000 + s.pk
    g = stk[stk.saleable].copy()
    bad = stk[~stk.saleable]
    known = sec[sec.stockist_code.isin(NAMES)]
    if level == "Product":
        g["key"], s["key"], bad = g.sku // 1000, s.pcode, bad.assign(key=bad.sku // 1000)
        label_s = known.groupby("pcode")["product"].last()
        label_s = label_s[~label_s.astype(str).str.strip().isin(["", "nan", "None", "-"])]
        label_g = pd.concat([g, bad]).groupby("key").sku_name.last().str.replace(PACK_RX, "", regex=True)
    else:
        g["key"], s["key"], bad = g.sku, s.sku, bad.assign(key=bad.sku)
        label_s = known.assign(k=known.pcode * 1000 + known.pk).groupby("k").sku_name.last()
        label_g = pd.concat([g, bad]).groupby("key").sku_name.last()
    gs = g.groupby(["stockist_code", "key"]).agg(stock_l=("litres", "sum"), value=("value", "sum"))
    bs = bad.groupby(["stockist_code", "key"]).litres.sum().rename("def_l")
    ss = (s.groupby(["stockist_code", "key"]).kl.sum() * 1000 / SALE_MONTHS).rename("sale_m")
    lastsale = s[s.kl > 0].groupby(["stockist_code", "key"]).date.max().rename("last_sale")
    t = pd.concat([gs, bs, ss, lastsale], axis=1).reset_index()
    t[["stock_l", "value", "def_l", "sale_m"]] = t[["stock_l", "value", "def_l", "sale_m"]].fillna(0.0)
    t = t[(t.stock_l > 0) | (t.def_l > 0) | (t.sale_m > 0)]
    t["name"] = t.key.map(label_s).fillna(t.key.map(label_g)).fillna(t.key.astype(str)).str.strip()
    t["days"] = (t.stock_l / (t.sale_m / 30)).where(t.sale_m > 0)
    t["Status"] = [_band(d, a, m) for d, a, m in zip(t.days, t.stock_l, t.sale_m)]
    t = t[t.Status != ""]
    t["SSR"] = t.stockist_code.map(NAMES)
    t["seg"] = t.name.str.contains("HYPER", case=False).map({True: "HYPER", False: ""})
    out = pd.DataFrame({
        "SSR": t.SSR, "Tier": (t.key if level == "Product" else t.key // 1000).map(tier if tier is not None else {}).fillna("-"),
        ("Product" if level == "Product" else "SKU"): t.name, "Code": t.key,
        "Saleable stock (L)": t.stock_l.round(1), "Stock value (Rs lakh)": (t.value / 1e5).round(2),
        f"Avg monthly sale {start:%b}-{end:%b} (L)": t.sale_m.round(1),
        "Days of cover": t.days.round(0), "Status": t.Status,
        "Last sale": t.last_sale, "Defective stock (L)": t.def_l.round(1),
    })
    out["_o"] = out.Status.map({s: i for i, s in enumerate(ORDER)})
    return out.sort_values(["SSR", "_o", "Saleable stock (L)"], ascending=[True, True, False]).drop(columns="_o").reset_index(drop=True)


def summary(stk: pd.DataFrame, sec: pd.DataFrame, sec_last, cv: pd.DataFrame) -> pd.DataFrame:
    start, end = sales_window(sec_last)
    s = sec[(sec.date >= start) & (sec.date <= end) & sec.stockist_code.isin(NAMES)]
    sale = s.groupby("stockist_code").kl.sum() * 1000 / SALE_MONTHS
    g = stk[stk.saleable].groupby("stockist_code")
    rows = []
    for code, nm in NAMES.items():
        a = stk[stk.stockist_code == code]
        st_l = a[a.saleable].litres.sum()
        m = sale.get(code, 0.0)
        c = cv[cv.SSR == nm]
        rows.append({"SSR": nm, "Saleable stock (KL)": st_l / 1000, "Stock value (Rs lakh)": a[a.saleable].value.sum() / 1e5,
                     "Avg monthly sale (KL)": m / 1000, "Days of cover": (st_l / (m / 30)) if m > 0 else None,
                     "Products in stock": int((c["Saleable stock (L)"] > 0).sum()),
                     "Overstock / no-sale stock (KL)": c[c.Status.isin([ORDER[4], DEAD])]["Saleable stock (L)"].sum() / 1000,
                     "Out of stock (products)": int((c.Status == "Out of stock").sum()),
                     "Defective stock (KL)": a[~a.saleable].litres.sum() / 1000})
    t = pd.DataFrame(rows)
    tot = t.sum(numeric_only=True)
    tot["SSR"] = "Total"
    tot["Days of cover"] = tot["Saleable stock (KL)"] / (tot["Avg monthly sale (KL)"] / 30) if tot["Avg monthly sale (KL)"] else None
    out = pd.concat([t, tot.to_frame().T], ignore_index=True)
    num = [c for c in out.columns if c != "SSR"]
    out[num] = out[num].apply(pd.to_numeric, errors="coerce")
    return out


def excel(summ, prod, sku, note, miss=None) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        pd.DataFrame({"": note}).to_excel(xw, sheet_name="Read me", index=False, header=False)
        summ.to_excel(xw, sheet_name="Summary", index=False)
        for nm, t in (("By product", prod), ("By SKU", sku)):
            x = t.copy()
            x["Last sale"] = pd.to_datetime(x["Last sale"]).dt.strftime("%d-%b-%Y")
            x.to_excel(xw, sheet_name=nm, index=False)
        if miss is not None and not miss.empty:
            miss.to_excel(xw, sheet_name="PDS grades missing", index=False)
    return buf.getvalue()


def render(sec_all: pd.DataFrame, sec_last):
    stk_all, probs = load()
    for p in probs:
        st.warning("Stock file skipped: " + p)
    if stk_all.empty:
        st.info("No stockist stock file in the Data folder yet. Drop the DMS closing-stock export there (any name with 'stock' in it, "
                "e.g. 'Stockist Closing stock 21Dec.xlsx'); it is picked up within a minute.")
        return
    dates = sorted(stk_all.as_on.unique(), reverse=True)
    c1, c4, c2, c3 = st.columns([1.1, 1.3, 1.6, 1.4])
    as_on = c1.selectbox("Stock as on", dates, format_func=lambda d: f"{pd.Timestamp(d):%d-%b-%Y}", key="stk_date")
    tier = tiers(stk_all, sec_all)
    only_pds = c4.toggle("PDS only", True, key="stk_pds",
                         help="Only grades that have a data sheet in the Sales Review/PDS folder (Premium, Aspirational, MASS). Off: every product in the stock file.")
    tsel = c4.multiselect("Tier", TIER_ORDER, placeholder="All tiers", key="stk_tier") if only_pds else []
    all_stk = stk_all
    if only_pds:
        keep = set(tier[tier.isin(tsel)].index) if tsel else set(tier.index)
        stk_all = stk_all[(stk_all.sku // 1000).isin(keep)]
        sec_all = sec_all[sec_all.pcode.isin(keep)]
    stk = stk_all[stk_all.as_on == as_on]
    if stk.empty:
        st.info("No PDS product in this stock file."); return
    start, end = sales_window(sec_last)
    gap = (pd.Timestamp(as_on) - pd.Timestamp(sec_last)).days
    st.caption(f"Stock from **{stk.file.iloc[0]}** as on {pd.Timestamp(as_on):%d-%b-%Y}. Sales rate = average monthly secondary sales "
               f"{start:%b}-{end:%b %Y} (secondary data till {pd.Timestamp(sec_last):%d-%b-%Y}). Days of cover = saleable stock ÷ daily sales rate. "
               "Saleable = Good + Lubes On-Hand + Free buckets; defective buckets shown apart. ClearBlue left out. Sidebar filters do not apply.")
    if gap > 45:
        st.warning(f"Stock date is {gap} days after the last secondary bill: add the latest Secondary file for a current sales rate.")

    if only_pds:
        st.caption(f"Showing **PDS products only** ({len(pds_grades())} grades in the PDS folder): {stk.litres[stk.saleable].sum() / 1000:,.1f} KL of the file's "
                   f"{all_stk[(all_stk.as_on == as_on) & all_stk.saleable].litres.sum() / 1000:,.1f} KL saleable stock. Turn the toggle off for every product.")
    prod = cover(stk, sec_all, sec_last, "Product", tier)
    sku = cover(stk, sec_all, sec_last, "SKU", tier)
    summ = summary(stk, sec_all, sec_last, prod)
    tot = summ.iloc[-1]
    ui.cards([
        ui.kpi("Saleable stock", f"{tot['Saleable stock (KL)']:,.1f} KL", f"₹ {tot['Stock value (Rs lakh)']:,.1f} lakh", tone="plain"),
        ui.kpi("Days of cover", f"{tot['Days of cover']:,.0f}" if pd.notna(tot["Days of cover"]) else "-",
               f"at {tot['Avg monthly sale (KL)']:,.1f} KL a month", tone="plain"),
        ui.kpi("Overstock / no-sale stock", f"{tot['Overstock / no-sale stock (KL)']:,.1f} KL", "over 90 days, or not sold in 3 months", tone="warn"),
        ui.kpi("Out of stock", f"{int(tot['Out of stock (products)']):,} products", "sold in the last 3 months, nil stock", tone="warn"),
    ])
    ui.section("By SSR")
    st.dataframe(summ, hide_index=True, width="stretch",
                 column_config={c: st.column_config.NumberColumn(format="%.0f" if c == "Days of cover" or "(products)" in c or "Products" in c else "%.1f")
                                for c in summ.columns if c != "SSR"})

    if len(dates) > 1:
        tr = (stk_all[stk_all.saleable].groupby(["as_on", "stockist_code"]).litres.sum() / 1000).unstack()
        tr.columns = [NAMES.get(c, c) for c in tr.columns]
        tr.index = [f"{pd.Timestamp(d):%d-%b-%Y}" for d in tr.index]
        ui.section("Stock trend", "saleable KL in each stock file")
        st.dataframe(tr.round(1), width="stretch")

    ui.section("Product / SKU detail")
    level = c2.radio("Show", ["Product (all packs)", "SKU (each pack)"], horizontal=True, key="stk_level")
    ssr = c3.multiselect("SSR", list(NAMES.values()), placeholder="All SSRs", key="stk_ssr")
    t = prod if level.startswith("Product") else sku
    f1, f2 = st.columns([2.5, 1.5])
    stat = f1.multiselect("Status", ORDER, placeholder="All", key="stk_stat")
    find = f2.text_input("Search name", "", key="stk_find", placeholder="e.g. HYPER, 4T, 20W-50")
    if ssr: t = t[t.SSR.isin(ssr)]
    if stat: t = t[t.Status.isin(stat)]
    if find.strip(): t = t[t.iloc[:, 1].str.contains(find.strip(), case=False, regex=False)]
    bc = t.groupby("Status")["Saleable stock (L)"].agg(["count", "sum"]).reindex(ORDER).dropna()
    st.caption("  ·  ".join(f"**{s}**: {int(r['count'])} lines, {r['sum'] / 1000:,.1f} KL" for s, r in bc.iterrows()))
    st.dataframe(t, hide_index=True, width="stretch", height=min(700, 40 + 35 * len(t)),
                 column_config={"Code": st.column_config.NumberColumn(format="%d"),
                                "Last sale": st.column_config.DateColumn(format="DD-MMM-YY"),
                                "Days of cover": st.column_config.NumberColumn(format="%.0f")})
    st.caption("Status: Out of stock = sold in the last 3 months but nil saleable stock; Low < 15 days; Normal 15-45; High 45-90; "
               "Overstock > 90 days; No sale in 3 months = stock with no secondary sale in the window. Product view adds all packs and "
               "promo / non-promo codes of a grade; SKU view matches the exact SKU code, so a pack billed under another code can show as no-sale.")
    note = [f"Stockist stock as on {pd.Timestamp(as_on):%d-%b-%Y} from {stk.file.iloc[0]}",
            f"Sales rate: average monthly secondary sales {start:%b}-{end:%b %Y}; data till {pd.Timestamp(sec_last):%d-%b-%Y}.",
            "Days of cover = saleable stock / (monthly sale / 30). Saleable = Good + Lubes On-Hand + Free buckets. ClearBlue left out.",
            "Status bands: Low < 15 days, Normal 15-45, High 45-90, Overstock > 90, No sale in 3 months, Out of stock."]
    miss = missing_grades(stk, sec_all, sec_last, prod) if only_pds and not tsel else pd.DataFrame()
    if not miss.empty:
        with st.expander(f"PDS grades not with the SSR at all (no stock, no sale {start:%b}-{end:%b}): {len(miss)} SSR x grade lines"):
            st.dataframe(miss.pivot_table(index=["Tier", "PDS grade"], columns="SSR", aggfunc="size", fill_value=0)
                         .replace({1: "missing", 0: ""}).reset_index(), hide_index=True, width="stretch")
    if only_pds: note.append("PDS products only: grades with a data sheet in Sales Review/PDS" + (f" ({', '.join(tsel)})" if tsel else "") + ".")
    st.download_button("⬇ Download stock cover (Excel)", excel(summ.round(2), prod, sku, note, miss),
                       f"Stockist stock {pd.Timestamp(as_on):%d%b%y}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", key="stk_dl")
