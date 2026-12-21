"""Portal price calculator: Amazon, Myntra, Flipkart.

Upload the calculator workbook (Main Sheet / Close SKU) or its CSV export,
pick an OMS SKU, and see selling price, bank settlement and profit per portal.
Amazon rules are copied from the sheet. Myntra and Flipkart rates are
placeholders that you edit in the sidebar.
"""
import io
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Portal price calculator", layout="wide")

PORTALS = ["Amazon", "Myntra", "Flipkart"]
MAX_PRICE = 30000
GRID = np.arange(1, MAX_PRICE + 1, dtype=float)

DEFAULT_FEES = {
    "Myntra":   dict(comm=20.0, fix1=0.0, fix2=0.0, fix3=0.0, coll=0.0, ship=70.0, gst=18.0, ret=30.0),
    "Flipkart": dict(comm=14.0, fix1=5.0, fix2=10.0, fix3=20.0, coll=2.0, ship=60.0, gst=18.0, ret=30.0),
}
FEE_LABELS = dict(comm="Commission %", fix1="Fixed fee up to ₹500", fix2="Fixed fee up to ₹1000",
                  fix3="Fixed fee above ₹1000", coll="Collection fee %", ship="Shipping ₹",
                  gst="GST on fees %", ret="Return cost ₹")


# ---------------------------------------------------------------- loading
def _norm(h):
    return " ".join(str(h).split())


def _parse_frame(df, tag):
    cols = [_norm(c) for c in df.columns]
    ix, oms_seen = {}, 0
    for i, n in enumerate(cols):
        base = n[:-2] if n.endswith(".1") and n[:-2] == "OMS SKU" else n
        if base == "OMS SKU":
            if oms_seen == 0:
                ix["oms"] = i
            elif oms_seen == 1:
                ix["parent"] = i
            oms_seen += 1
        elif n == "Seller SKU": ix.setdefault("seller", i)
        elif n == "ASIN": ix.setdefault("asin", i)
        elif n == "Category": ix.setdefault("cat", i)
        elif n == "PWN": ix.setdefault("pwn", i)
        elif n.startswith("PWN + 50"): ix.setdefault("k", i)
        elif n == "Pick Pack Fee": ix["pick"] = i
        elif n == "Shipping": ix.setdefault("ship", i)
        elif n == "Storage cost per unit sold": ix["stor"] = i
        elif n == "Return Charges": ix["ret"] = i
        elif n == "Shipment Charges": ix["shc"] = i
        elif n == "Storage charges": ix["stc"] = i
        elif n == "Selling Price": ix["sp"] = i
        elif n == "Live Price": ix.setdefault("live", i)
    if not {"oms", "pwn", "sp"} <= ix.keys():
        return None

    def col(key, default=None):
        if key not in ix:
            return pd.Series([default] * len(df))
        return df.iloc[:, ix[key]].reset_index(drop=True)

    num = lambda key, d=0.0: pd.to_numeric(col(key), errors="coerce").fillna(d)
    out = pd.DataFrame({
        "tag": tag,
        "seller": col("seller", ""),
        "asin": col("asin", ""),
        "oms": col("oms").astype(str).str.strip(),
        "parent": col("parent").astype(str).str.strip() if "parent" in ix else col("oms").astype(str).str.strip(),
        "cat": col("cat", ""),
        "pwn": num("pwn"),
        "pick": num("pick"), "ship": num("ship", 60.0), "stor": num("stor"),
        "ret": num("ret"), "shc": num("shc"), "stc": num("stc"),
        "sp": num("sp"),
        "live": pd.to_numeric(col("live"), errors="coerce"),
    })
    out["k"] = pd.to_numeric(col("k"), errors="coerce") if "k" in ix else np.nan
    out["k"] = out["k"].fillna(out["pwn"] + 50)
    out = out[(out["oms"].notna()) & (~out["oms"].isin(["", "nan", "None"])) & (out["pwn"] > 0)]
    return out


@st.cache_data(show_spinner="Reading sheet...")
def load_file(name, data):
    frames = []
    if name.lower().endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(data))
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(data), encoding="cp1252")
        got = _parse_frame(df, "Main")
        if got is not None:
            frames.append(got)
    else:
        for sheet, df in pd.read_excel(io.BytesIO(data), sheet_name=None).items():
            tag = "Close" if "close" in sheet.lower() else ("Main" if "main" in sheet.lower() else sheet)
            got = _parse_frame(df, tag)
            if got is not None and len(got):
                frames.append(got)
    if not frames:
        return None
    return pd.concat(frames, ignore_index=True)


# ---------------------------------------------------------------- maths
def amazon(r, sp, cost_key):
    """Same rules as the sheet: 8% commission above 1000, closing fee 14/27/52,
    shipping with 50% waiver, 18% GST on fees. Works on a number or a numpy array."""
    sp = np.asarray(sp, dtype=float)
    comm = np.where(sp > 1000, 0.08 * sp, 0.0)
    closing = np.where(sp <= 500, 14.0, np.where(sp <= 1000, 27.0, 52.0))
    ship = r["ship"] - r["ship"] * 0.5
    exp = ship + closing + comm + r["pick"] + r["stor"]
    gst = exp * 0.18
    settle = sp - exp - gst
    cost = r["pwn"] if cost_key == "pwn" else r["k"]
    other = r["shc"] + r["stc"]
    profit = settle - other - r["ret"] - cost
    lines = [("Commission", comm), ("Closing fee", closing), ("Shipping (after 50% waiver)", ship + 0 * sp),
             ("Pick and pack", r["pick"] + 0 * sp), ("Storage", r["stor"] + 0 * sp), ("GST on fees", gst)]
    return dict(sp=sp, lines=lines, fees=exp + gst, settle=settle, cost=cost + 0 * sp,
                ret=r["ret"] + 0 * sp, other=other + 0 * sp, profit=profit)


def generic(r, sp, f, cost_key):
    sp = np.asarray(sp, dtype=float)
    comm = sp * f["comm"] / 100
    fix = np.where(sp <= 500, f["fix1"], np.where(sp <= 1000, f["fix2"], f["fix3"]))
    coll = sp * f["coll"] / 100
    exp = comm + fix + coll + f["ship"]
    gst = exp * f["gst"] / 100
    settle = sp - exp - gst
    cost = r["pwn"] if cost_key == "pwn" else r["k"]
    profit = settle - f["ret"] - cost
    lines = [("Commission", comm), ("Fixed fee", fix), ("Collection fee", coll),
             ("Shipping", f["ship"] + 0 * sp), ("GST on fees", gst)]
    return dict(sp=sp, lines=lines, fees=exp + gst, settle=settle, cost=cost + 0 * sp,
                ret=f["ret"] + 0 * sp, other=0 * sp, profit=profit)


def calc(portal, r, sp, fees, cost_key):
    return amazon(r, sp, cost_key) if portal == "Amazon" else generic(r, sp, fees[portal], cost_key)


def solve(portal, r, margin, fees, cost_key, end9):
    """Lowest price whose profit % of price reaches the target."""
    c = calc(portal, r, GRID, fees, cost_key)
    ok = c["profit"] / GRID * 100 >= margin
    if end9:
        ok &= (GRID % 10 == 9)
    ok &= GRID >= np.floor(r["pwn"])
    idx = np.argmax(ok)
    return float(GRID[idx]) if ok[idx] else None


def at(c, i=None):
    """Turn array results into scalars."""
    pick = (lambda v: float(np.asarray(v).reshape(-1)[0]))
    return dict(sp=pick(c["sp"]), lines=[(n, pick(v)) for n, v in c["lines"]], fees=pick(c["fees"]),
                settle=pick(c["settle"]), cost=pick(c["cost"]), ret=pick(c["ret"]),
                other=pick(c["other"]), profit=pick(c["profit"]))


def one(portal, r, sp, fees, cost_key):
    return at(calc(portal, r, np.array([sp]), fees, cost_key))


def rs(x):
    return "-" if x is None or pd.isna(x) else f"₹{x:,.2f}".replace(".00", "")


# ---------------------------------------------------------------- UI
st.title("Portal price calculator")
st.caption("Pick an OMS SKU and compare price, bank settlement and profit on Amazon, Myntra and Flipkart.")

with st.sidebar:
    up = st.file_uploader("Calculator sheet (.xlsx or .csv)", type=["xlsx", "xlsm", "csv"])
    margin = st.number_input("Target profit % of price", 0.0, 80.0, 12.0, 0.5)
    cost_key = st.selectbox("Cost used", ["k", "pwn"], format_func=lambda x: "PWN + 50 (sheet)" if x == "k" else "PWN only")
    end9 = st.selectbox("Price ending", [True, False], format_func=lambda x: "Ends in 9" if x else "Exact rupee")
    with st.expander("Myntra and Flipkart fee settings"):
        st.caption("Placeholder rates. Replace with your real rate cards. Amazon uses the sheet's rules.")
        fees = {}
        for p in ("Myntra", "Flipkart"):
            st.markdown(f"**{p}**")
            fees[p] = {k: st.number_input(f"{FEE_LABELS[k]} ({p})", value=float(v), step=0.5, key=f"{p}-{k}")
                       for k, v in DEFAULT_FEES[p].items()}

if up is None:
    st.info("Upload your calculator workbook in the sidebar to begin. It needs OMS SKU, PWN and Selling Price columns.")
    st.stop()

data = load_file(up.name, up.getvalue())
if data is None or data.empty:
    st.error("No calculator rows found. The sheet needs OMS SKU, PWN and Selling Price columns.")
    st.stop()

first = data.drop_duplicates("oms", keep="first").set_index("oms", drop=False)
st.caption(f"Loaded {len(first):,} OMS SKUs.")
sku = st.selectbox("OMS SKU", first.index.tolist(), index=None, placeholder="Type to search, e.g. 1001YKBEIGE-3XL")
if not sku:
    st.stop()

r = first.loc[sku]
dups = data[data["oms"] == sku]
st.write(f"**{sku}** · {r['cat']} · PWN {rs(r['pwn'])} · sheet price {rs(r['sp'])}"
         + (f" · live price {rs(r['live'])}" if pd.notna(r["live"]) else ""))
st.caption("Seller SKUs: " + ", ".join(map(str, dups["seller"])) + " · ASIN: " + ", ".join(map(str, dups["asin"])))

target, sheet = {}, {}
for p in PORTALS:
    sp = solve(p, r, margin, fees, cost_key, end9)
    target[p] = one(p, r, sp, fees, cost_key) if sp else None
    sheet[p] = one(p, r, r["sp"], fees, cost_key)

st.subheader("Change the selling price")
st.caption("Type any price in a box. Fees, bank settlement, profit and margin update straight away, like the Amazon Revenue Calculator.")
start = st.radio("Boxes start from", ["Target-margin price", "Sheet price"], horizontal=True)

GROUPS = {
    "Portal commission and closing fees": ["Commission", "Closing fee", "Fixed fee", "Collection fee"],
    "Shipping and fulfilment": ["Shipping", "Shipping (after 50% waiver)", "Pick and pack"],
    "Storage": ["Storage"],
    "Taxes on fees (GST)": ["GST on fees"],
}
cols = st.columns(3)
for col, p in zip(cols, PORTALS):
    with col:
        default = (target[p]["sp"] if (start.startswith("Target") and target[p]) else float(r["sp"]))
        st.markdown(f"### {p}")
        price = st.number_input("Item price (₹)", min_value=1.0, max_value=float(MAX_PRICE), step=1.0,
                                value=float(default), key=f"price-{p}-{sku}-{start}-{margin}-{cost_key}-{end9}")
        c = one(p, r, price, fees, cost_key)
        lines = dict(c["lines"])
        for g, names in GROUPS.items():
            tot = sum(lines.get(n, 0.0) for n in names)
            if any(n in lines for n in names):
                with st.expander(f"{g}  {rs(tot)}"):
                    for n in names:
                        if n in lines:
                            st.write(f"{n}: {rs(lines[n])}")
        st.markdown(f"**Total fees:** {rs(c['fees'])}")
        st.metric("Bank settlement", rs(c["settle"]))
        with st.expander(f"Your costs  {rs(c['cost'] + c['ret'] + c['other'])}"):
            st.write(f"Product cost: {rs(c['cost'])}")
            st.write(f"Return charges: {rs(c['ret'])}")
            if c["other"]:
                st.write(f"Shipment and storage charges: {rs(c['other'])}")
        m1, m2 = st.columns(2)
        m1.metric("Net profit", rs(c["profit"]))
        m2.metric("Net margin", f"{c['profit'] / price * 100:.2f}%")

# all sizes of the same style
sibs = first[first["parent"] == r["parent"]]
if len(sibs) > 1:
    st.subheader("All sizes of this style")
    st.caption(f"{r['parent']} · price and bank settlement at {margin:g}% profit")
    out = []
    for _, s in sibs.iterrows():
        row = {"OMS SKU": s["oms"], "PWN": s["pwn"], "Sheet price": s["sp"]}
        for p in PORTALS:
            sp = solve(p, s, margin, fees, cost_key, end9)
            row[f"{p} price"] = sp
            row[f"{p} settles"] = one(p, s, sp, fees, cost_key)["settle"] if sp else None
        out.append(row)
    st.dataframe(pd.DataFrame(out), width="stretch", hide_index=True)

# bulk export
with st.expander("Download prices for every SKU"):
    if st.button("Build Excel for all SKUs"):
        bulk = []
        bar = st.progress(0.0)
        for i, (_, s) in enumerate(first.iterrows()):
            row = {"OMS SKU": s["oms"], "Parent": s["parent"], "PWN": s["pwn"], "Sheet price": s["sp"]}
            for p in PORTALS:
                sp = solve(p, s, margin, fees, cost_key, end9)
                row[f"{p} price"] = sp
                row[f"{p} settlement"] = one(p, s, sp, fees, cost_key)["settle"] if sp else None
                row[f"{p} profit"] = one(p, s, sp, fees, cost_key)["profit"] if sp else None
            bulk.append(row)
            if i % 100 == 0:
                bar.progress(i / len(first))
        bar.empty()
        buf = io.BytesIO()
        pd.DataFrame(bulk).to_excel(buf, index=False)
        st.download_button("Download Excel", buf.getvalue(), "portal_prices.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
