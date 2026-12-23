"""SERVO HYPER EXCELLENCE reward scheme, Dec'26-Mar'27 (circular HO/LUBES/RLS/2026-27/33, 04-Dec-2026): tracking tab.

Reward slab on each customer's HYPER series litres in small packs (below 26 L) billed 01-Dec-2026 to 31-Mar-2027.
All secondary customers except OEM and Fleet. Also lists the counters most likely to reach the first slab.
"""
from __future__ import annotations
import io, os, pickle, re
from pathlib import Path
import numpy as np
import pandas as pd
import streamlit as st

from . import ignite as G, ui

CIRCULAR = "HO/LUBES/RLS/2026-27/33 dated 04-Dec-2026"
START, END = pd.Timestamp("2026-12-01"), pd.Timestamp("2027-03-31")
# (litres must be above, reward, maximum value Rs)
SLABS = [(3000, "Travel voucher, 2 nights / 3 days", 75000), (2000, "Electronics gift voucher", 45000),
         (500, "Kitchen / fashion / lifestyle voucher", 10000), (250, "SERVO HYPER products", 4000)]
GOLD = [2050, 2051, 2825, 2828, 2829, 2830, 2914, 2947, 2948, 2949, 2955, 2956, 2960, 2965, 2967, 2971, 7271, 7275, 7388, 7430,
        7434, 7435, 7436, 7584, 7660, 7666, 7667, 7691, 8168, 2589, 2590, 6495, 7878, 2909, 7607]       # gold grades, product categorisation
GOLD_FY = (pd.Timestamp("2024-04-01"), pd.Timestamp("2025-03-31"))
AREA_SNAPSHOT = Path(os.environ.get("AREA_REPORT_STATE", Path.home() / ".local/state/area_report")) / "model.pkl"


def is_hyper(df: pd.DataFrame) -> pd.Series:
    return df["product"].astype(str).str.upper().str.contains("HYPER", regex=False) | df.sku_name.astype(str).str.upper().str.contains("HYPER", regex=False)


def small_pack(df: pd.DataFrame) -> pd.Series:
    """True for containers below 26 litres (20 x 1 L, 4 x 3.5 L, 7.5 L, 20 L ...); 26 L and drums are out."""
    if df.empty: return pd.Series(dtype=bool, index=df.index)
    pairs = df[["pack_desc", "product_raw"]].astype(str).drop_duplicates()
    size = {}
    for a, b in pairs.itertuples(index=False):
        p = G._pack(a, b)
        size[(a, b)] = float(p[:-2] if p and p.endswith("KG") else p[:-1]) if p else np.nan
    v = pd.Series([size[(a, b)] for a, b in zip(df.pack_desc.astype(str), df.product_raw.astype(str))], index=df.index)
    return v < 26


def slab_of(litres: float):
    for lo, reward, rs in SLABS:
        if litres > lo: return reward, rs
    return "", 0


def next_slab(litres: float):
    for lo, reward, rs in reversed(SLABS):
        if litres <= lo: return lo + 1, reward
    return None, ""


@st.cache_data(show_spinner=False)
def _area_model(mtime: float):
    with open(AREA_SNAPSHOT, "rb") as f:
        return pickle.load(f)["cust"][["name", "area", "zone", "mobile", "pin"]]


def locations() -> pd.DataFrame:
    """Counter name / locality / zone / mobile from the Area & Segment model (Customer Master pincode -> Area Master)."""
    try:
        return _area_model(AREA_SNAPSHOT.stat().st_mtime)
    except Exception:
        return pd.DataFrame(columns=["name", "area", "zone", "mobile", "pin"])


def _cid(x) -> str:
    s = str(x).strip()
    return s[:-2] if s.endswith(".0") else s


def period_label(last_date) -> str:
    return f"FY26-27 to {last_date:%d-%b}"


def counter_table(sec: pd.DataFrame, ids, last_date) -> pd.DataFrame:
    """The columns asked for: counter, location, area, sales this FY, FY24-25 gold, Hyper this FY (litres), then who and how to call.
    Monthly average is on purchases excluding Hydrashakti, so one bulk hydraulic lot does not make a counter look big."""
    loc = locations()
    cy = sec[(sec.date >= "2026-04-01") & (sec.date <= last_date)]
    months = max((last_date.year - 2026) * 12 + last_date.month - 4 + 1, 1)
    gold = sec[(sec.date >= GOLD_FY[0]) & (sec.date <= GOLD_FY[1]) & sec.pcode.isin(GOLD)].groupby("customer_id").kl.sum() * 1000
    tot = cy.groupby("customer_id").kl.sum() * 1000
    nohy = G.no_hydra(cy).groupby("customer_id").kl.sum() * 1000
    hy = cy[is_hyper(cy)].groupby("customer_id").kl.sum() * 1000
    srt = pd.concat([sec, cy]).sort_values("date")
    info = srt.groupby("customer_id").agg(name=("customer", "last"), SSR=("stockist", "last"), Channel=("channel", "last"), District=("district", "last"))
    named = srt[~srt.ssf_name.astype(str).str.strip().isin(["-", "", "nan", "Not assigned"])]
    info["SSF"] = named.groupby("customer_id").ssf_name.last().reindex(info.index).fillna("-")      # latest bill that names an SSF
    ids = list(ids)
    k = [_cid(i) for i in ids]
    pick = lambda col, default="": [loc.at[x, col] if x in loc.index and pd.notna(loc.at[x, col]) else default for x in k]
    per = period_label(last_date)
    out = pd.DataFrame({
        "Counter": [n if n else info.at[i, "name"] for n, i in zip(pick("name"), ids)],
        "Location": pick("area"), "Area": pick("zone"),
        f"Sales {per} (L)": tot.reindex(ids).fillna(0).round(0).values,
        "of which Hydrashakti (L)": (tot.reindex(ids).fillna(0) - nohy.reindex(ids).fillna(0)).round(0).values,
        "Gold sales FY24-25 (L)": gold.reindex(ids).fillna(0).round(0).values,
        f"Hyper sales {per} (L)": hy.reindex(ids).fillna(0).round(0).values,
        "Avg per month excl. Hydrashakti (L)": (nohy.reindex(ids).fillna(0) / months).round(0).values,
        "SSR": info.SSR.reindex(ids).values, "SSF": info.SSF.reindex(ids).values, "Channel": info.Channel.reindex(ids).values,
        "Mobile": pick("mobile"), "Customer Id": ids})
    dist = info.District.reindex(ids).astype(str).values
    nopin = out.Location.astype(str).str.startswith("No pincode") | out.Location.eq("")
    out.loc[nopin, "Location"] = "pincode not on record"
    out.loc[nopin | out.Area.isin(["", "Unmapped"]), "Area"] = [f"{d} district" for d in dist[(nopin | out.Area.isin(["", "Unmapped"])).values]]
    out["Note"] = np.where((tot.reindex(ids).fillna(0).values > 0) & (nohy.reindex(ids).fillna(0).values <= 0),
                           "Only Hydrashakti bought this year", np.where(out.Channel.eq("RO") & out.Mobile.eq(""), "Call via RO dealer", ""))
    return out


CHANCE_ORDER = {"High": 0, "Medium": 1, "Low": 2}


def potential(sec: pd.DataFrame, last_date, n=20, gold_only=True, per_ssr=False) -> pd.DataFrame:
    """Counters not buying HYPER this year, best first: eligible channel, still billing, and
    Chance = High   : bought in 4+ of this year's months, billed in the last 2 months, 251 L is at most 25% of 4 months' purchases
             Medium : billed in the last 2 months and 251 L is at most 50% of 4 months' purchases
             Low    : the rest.
    Within a chance band, bigger monthly purchases (excl. Hydrashakti) first. per_ssr=True gives the top n of every SSR."""
    cy = sec[(sec.date >= "2026-04-01") & (sec.date <= last_date)]
    elig = cy[~cy.channel.isin(["OEM", "Fleet"]) & (cy.kl > 0)]
    ids = set(elig.customer_id) - set(cy[is_hyper(cy) & (cy.kl > 0)].customer_id) - set(sec[(sec.date >= START) & is_hyper(sec) & (sec.kl > 0)].customer_id)
    if gold_only:
        g = sec[(sec.date >= GOLD_FY[0]) & (sec.date <= GOLD_FY[1]) & sec.pcode.isin(GOLD)].groupby("customer_id").kl.sum()
        ids &= set(g[g > 0].index)
    t = counter_table(sec, sorted(ids), last_date)
    avg = "Avg per month excl. Hydrashakti (L)"
    t = t[~t.Channel.isin(["OEM", "Fleet"]) & (t[avg] > 0)].copy()
    lube = G.no_hydra(cy)
    lube = lube[lube.kl > 0]
    months_billed = lube.groupby("customer_id").mi.nunique()
    last_bill = lube.groupby("customer_id").date.max()
    recent_from = (last_date.to_period("M") - 1).to_timestamp()            # start of the month before the latest month
    months_total = max((last_date.year - 2026) * 12 + last_date.month - 4 + 1, 1)
    t["Months billed (excl. Hydrashakti)"] = [f"{int(months_billed.get(i, 0))} of {months_total}" for i in t["Customer Id"]]
    t["Last bill"] = [last_bill.get(i) for i in t["Customer Id"]]
    exact = t["Customer Id"].map(G.no_hydra(cy).groupby("customer_id").kl.sum() * 1000 / months_total)
    share = 251 / (exact * 4) * 100
    recent = t["Last bill"].notna() & (pd.to_datetime(t["Last bill"]) >= recent_from)
    regular = t["Customer Id"].map(months_billed).fillna(0) >= 4
    t["Chance"] = np.where(recent & regular & (share <= 25), "High", np.where(recent & (share <= 50), "Medium", "Low"))
    t["251 L as % of 4 months' normal buying"] = [f"{v:.0f}%" for v in share]
    t["Note"] = np.where(share > 100, "Stretch: 251 L is more than 4 months of their normal buying" + np.where(t.Note.ne(""), "; " + t.Note, ""),
                np.where(~recent, "Lapsed since " + pd.to_datetime(t["Last bill"]).dt.strftime("%b") + " - revive first" + np.where(t.Note.ne(""), "; " + t.Note, ""), t.Note))
    t["_c"] = t.Chance.map(CHANCE_ORDER)
    t["_r"] = recent.astype(int)
    t["_m"] = t["Customer Id"].map(months_billed).fillna(0)
    t["_s"] = (share <= 100).astype(int)
    low = t.Chance.eq("Low")                       # the extra keys only order the Low band; High / Medium go purely by size
    t.loc[~low, ["_r", "_m", "_s"]] = 0
    # High / Medium: biggest buyers first. Low: realistic (<=100%) first, then billed recently, then most regular, then biggest
    t = t.sort_values(["_c", "_s", "_r", "_m", avg], ascending=[True, False, False, False, False])
    t = (t.groupby("SSR", group_keys=False).head(n) if per_ssr else t.head(n))
    if per_ssr: t = t.sort_values(["SSR", "_c", "_s", "_r", "_m", avg], ascending=[True, True, False, False, False, False])
    t["Last bill"] = pd.to_datetime(t["Last bill"]).dt.strftime("%d-%b-%y")
    t.insert(0, "Rank", (t.groupby("SSR").cumcount() + 1) if per_ssr else range(1, len(t) + 1))
    sales_col = next(c for c in t.columns if c.startswith("Sales "))
    hyper_col = next(c for c in t.columns if c.startswith("Hyper sales "))
    cols = ["SSR", "Rank", "Counter", "Location", "Area", sales_col, "of which Hydrashakti (L)", "Gold sales FY24-25 (L)", hyper_col, "Chance", avg,
            "251 L as % of 4 months' normal buying", "Months billed (excl. Hydrashakti)", "Last bill", "SSF", "Channel", "Mobile", "Note", "Customer Id"]
    return t[cols].reset_index(drop=True)


def tracking(sec: pd.DataFrame, last_date) -> pd.DataFrame:
    d = sec[(sec.date >= START) & (sec.date <= END) & ~sec.channel.isin(["OEM", "Fleet"])]
    d = d[is_hyper(d)]
    d = d[small_pack(d)]
    l = d.groupby("customer_id").kl.sum() * 1000
    l = l[l > 0]
    if l.empty: return pd.DataFrame()
    t = counter_table(sec, l.index, last_date)
    t["Hyper in scheme (L)"] = l.reindex(t["Customer Id"]).round(0).values
    sl = [slab_of(x) for x in t["Hyper in scheme (L)"]]
    nx = [next_slab(x) for x in t["Hyper in scheme (L)"]]
    days_left = max((END - min(last_date, END)).days, 0)
    t["Reward reached"] = [s[0] or "not yet" for s in sl]
    t["Reward value up to (Rs)"] = [s[1] for s in sl]
    t["Next slab at (L)"] = [x[0] if x[0] else "-" for x in nx]
    t["Litres to next slab"] = [round(x[0] - h) if x[0] else 0 for x, h in zip(nx, t["Hyper in scheme (L)"])]
    t["Needed per month"] = [round(v / max(days_left / 30.4, 1)) if v else 0 for v in t["Litres to next slab"]]
    cols = ["Counter", "Location", "Area", "Hyper in scheme (L)", "Reward reached", "Reward value up to (Rs)", "Next slab at (L)", "Litres to next slab",
            "Needed per month", f"Sales {period_label(last_date)} (L)", "SSR", "SSF", "Channel", "Mobile", "Customer Id"]
    return t[cols].sort_values("Hyper in scheme (L)", ascending=False).reset_index(drop=True)


def excel(track: pd.DataFrame, pot: pd.DataFrame, note: list[str]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        pot.to_excel(xw, sheet_name="Potential counters", index=False)
        (track if len(track) else pd.DataFrame({"": ["No HYPER small-pack billing since 01-Dec-2026 in the files yet."]})).to_excel(xw, sheet_name="Scheme tracking", index=False)
        pd.DataFrame({"": note}).to_excel(xw, sheet_name="Read me", index=False, header=False)
    return buf.getvalue()


def render(sec_all: pd.DataFrame, sec_last):
    sec = sec_all[sec_all.stockist_code.isin(sorted(set(sec_all.stockist_code)))]
    days_in = (min(sec_last, END) - START).days + 1
    st.markdown(f"**SERVO HYPER EXCELLENCE reward scheme, 01-Dec-2026 to 31-Mar-2027** (circular {CIRCULAR}). All HYPER series grades in packs "
                "below 26 L, every secondary customer except OEM and Fleet. Slabs on the customer's HYPER litres for the whole period:")
    ui.cards([ui.kpi(f"Above {lo:,} L", f"₹ {rs:,}", reward, tone="plain") for lo, reward, rs in reversed(SLABS)])
    if days_in <= 0:
        st.warning(f"The secondary files end on {sec_last:%d-%b-%Y}, before the scheme starts: tracking fills in as soon as the December "
                   "Secondary file is added. The potential list below works now.")
    else:
        st.caption(f"Secondary data till {sec_last:%d-%b-%Y} ({days_in} of {(END - START).days + 1} scheme days).")

    ui.section("Scheme tracking", "every eligible customer billed HYPER small packs since 01-Dec-2026")
    tr = tracking(sec, sec_last)
    if tr.empty:
        st.info("No HYPER small-pack billing since 01-Dec-2026 in the files yet.")
    else:
        hit = tr[tr["Reward value up to (Rs)"] > 0]
        ui.cards([
            ui.kpi("Customers billed HYPER", f"{len(tr):,}", "small packs, since 1-Dec", tone="plain"),
            ui.kpi("HYPER litres in scheme", f"{tr['Hyper in scheme (L)'].sum():,.0f}", "net of returns", tone="plain"),
            ui.kpi("Already at a reward", f"{len(hit):,}", f"rewards up to ₹ {hit['Reward value up to (Rs)'].sum():,.0f}", tone="good" if len(hit) else "plain"),
            ui.kpi("Within 100 L of the next slab", f"{int(((tr['Litres to next slab'] > 0) & (tr['Litres to next slab'] <= 100)).sum()):,}", "push these first", tone="warn"),
        ])
        st.dataframe(tr.drop(columns="Customer Id"), hide_index=True, width="stretch", height=min(520, 40 + 35 * len(tr)))

    ui.section("Potential counters", "not buying HYPER this year, most likely to reach the first slab (251 L)")
    c1, c2, c3 = st.columns([1, 1.2, 2])
    n = c1.number_input("How many", 5, 200, 20, step=5, key="hx_n")
    per_ssr = c2.toggle("That many from each SSR", True, key="hx_per",
                        help="On: the top N of every SSR (e.g. 20 each = 60). Off: the top N overall.")
    gold_only = c3.toggle("Only counters that bought gold grades in FY24-25", True, key="hx_gold",
                          help="Gold grades (product categorisation list) are the nearest match to the premium HYPER series.")
    pot = potential(sec, sec_last, int(n), gold_only, per_ssr)
    if pot.empty:
        st.info("No counter matches.")
    else:
        st.dataframe(pot.drop(columns="Customer Id"), hide_index=True, width="stretch", height=min(760, 40 + 35 * len(pot)))
        st.caption("'251 L as % of 4 months' normal buying' = how much of what they normally buy in Dec-Mar must be HYPER to reach the first reward. "
                   "Chance: High = bought in 4+ months this year, billed in the last 2 months, and 251 L is at most 25% of 4 months' purchases; "
                   "Medium = billed in the last 2 months and 251 L is at most 50%; Low = the rest. Within each band, bigger monthly purchases "
                   "(excluding Hydrashakti) first. Location = locality of the counter's pincode; Area = sales zone (district when no pincode is on record). "
                   "ServoXpert workshops are eligible and can appear.")
    note = [f"SERVO HYPER EXCELLENCE, Dec'26-Mar'27, circular {CIRCULAR}", f"Secondary data till {sec_last:%d-%b-%Y}.",
            "Scheme tracking: HYPER series in packs below 26 L, 01-Dec-2026 onwards, all customers except OEM and Fleet, net of returns.",
            "Potential counters: billed this FY, no HYPER in FY26-27, not OEM / Fleet" + (", bought gold grades in FY24-25" if gold_only else "") + "; ranked by monthly purchases.",
            "Reward values are the scheme's maximum reimbursement limits."]
    st.download_button("⬇ Download tracking + potential list (Excel)", excel(tr, pot, note), "Hyper Excellence tracking.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", key="hx_dl")
