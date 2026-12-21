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

import re
import openpyxl

st.set_page_config(page_title="Portal price calculator", layout="wide")

# ---------------------------------------------------------------- Flipkart panel engine
# Reads the Flipkart workbook and rebuilds each sheet's own slab rules from its formulas.

SLAB_RE = re.compile(r"IF\(\s*[A-Z]+\d+\s*(<=|<|>=|>)\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*[,)]")
OPS = {"<=": np.less_equal, "<": np.less, ">=": np.greater_equal, ">": np.greater}
_cache = {}


def parse_slabs(formula):
    """'=IF(AB2<500,0,IF(AB2<800,2,...))' -> [(op, limit, value), ...]. Falling through gives 0, like Excel's FALSE."""
    key = re.sub(r"(?<=[A-Z])\d+", "#", formula)
    if key not in _cache:
        _cache[key] = [(m.group(1), float(m.group(2)), float(m.group(3))) for m in SLAB_RE.finditer(formula)]
    return _cache[key]


def slab(slabs, x):
    """Evaluate slab list at price(s) x (scalar or numpy array); first matching condition wins."""
    x = np.asarray(x, dtype=float)
    out = np.zeros_like(x)
    done = np.zeros(x.shape, dtype=bool)
    for op, lim, val in slabs:
        hit = OPS[op](x, lim) & ~done
        out = np.where(hit, val, out)
        done |= hit
    return out


def _n(h):
    return " ".join(str(h or "").split())


def _num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


COST_HEADERS = ["PWN + 10% SKU", "PWN + 50₹", "Ads Amount", "Return", "Expenses Charge + Label", "Discount"]


def load_panels(path_or_file):
    wf = openpyxl.load_workbook(path_or_file, read_only=True)
    path_or_file.seek(0) if hasattr(path_or_file, "seek") else None
    wv = openpyxl.load_workbook(path_or_file, read_only=True, data_only=True)
    panels = {}
    for name in wf.sheetnames:
        rf = list(wf[name].iter_rows(values_only=True))
        rv = list(wv[name].iter_rows(values_only=True))
        if not rf:
            continue
        head = [_n(h) for h in rf[0]]
        if "OMS SKU" not in head or "GT Charges" not in head:
            continue
        ix = {}
        for i, h in enumerate(head):
            ix.setdefault(h, i)
        price_col = ix.get("Selling Price", ix.get("Listing Price"))
        if price_col is None:
            continue
        pct_mode = "new commison" in ix
        comm_col = ix["new commison"] if pct_mode else ix.get("Comm.")
        cost_cols = [ix[h] for h in COST_HEADERS if h in ix]
        roy_col = ix.get("Royalty 5%")
        status_col = ix.get("Status", ix.get("Stutas"))
        data = {}
        for f, v in zip(rf[1:], rv[1:]):
            oms = v[ix["OMS SKU"]] or f[ix["OMS SKU"]]
            if not oms or str(oms).startswith("="):
                continue
            oms = str(oms).strip()
            if oms in data:
                data[oms]["dups"] += 1
                continue
            roy = 0.0
            if roy_col is not None and isinstance(f[roy_col], str):
                m = re.search(r"\*\s*(0?\.\d+)", f[roy_col])
                roy = float(m.group(1)) if m else 0.0
            fx = f[ix["Fixed Fee"]]
            data[oms] = dict(
                oms=oms, seller=f[ix.get("Seller SKU Id", 0)], parent=f[ix.get("Parent SKU")],
                cat=v[ix.get("fk-Category", ix.get("Category", 0))] if ("fk-Category" in ix or "Category" in ix) else "",
                status=(v[status_col] if status_col is not None else None),
                price=_num(v[price_col]),
                gt=parse_slabs(f[ix["GT Charges"]]) if isinstance(f[ix["GT Charges"]], str) else [("<", 1e12, _num(v[ix["GT Charges"]]))],
                fixed=parse_slabs(fx) if isinstance(fx, str) else [("<", 1e12, _num(fx))],
                comm_pct=parse_slabs(f[comm_col]) if (pct_mode and isinstance(f[comm_col], str)) else ([("<", 1e12, _num(v[comm_col]))] if pct_mode else None),
                comm_flat=None if pct_mode else _num(v[comm_col]) if comm_col is not None else 0.0,
                pick=_num(v[ix.get("Pick And Pack Fee")]) if "Pick And Pack Fee" in ix else 0.0,
                coll=_num(v[ix.get("Collection Fee")]) if "Collection Fee" in ix else 0.0,
                cost_fixed=sum(_num(v[c]) for c in cost_cols),
                royalty=roy, dups=0,
            )
        if data:
            panels[name.strip()] = data
    return panels


def compute(row, lp):
    """Bank settlement for listing (selling) price lp, using this panel row's rules. lp may be an array."""
    lp = np.asarray(lp, dtype=float)
    gt = slab(row["gt"], lp)
    sp = lp - gt                                  # 'Seller Price'
    comm = sp * slab(row["comm_pct"], lp) / 100 if row["comm_pct"] is not None else row["comm_flat"] + 0 * lp
    fixed = slab(row["fixed"], lp)
    exp = comm + fixed + row["pick"] + row["coll"]
    igst = exp * 0.18
    tcs = sp * 0.952380952380952 * 0.6 / 100      # TCS & TDS
    bank = sp - exp - igst - tcs
    ogst = sp - sp * 100 / 105
    cost = row["cost_fixed"] + row["royalty"] * lp
    return dict(lp=lp, gt=gt, seller_price=sp, comm=comm, fixed=fixed, pick=row["pick"] + 0 * lp, coll=row["coll"] + 0 * lp,
                expenses=exp, input_gst=igst, tcs=tcs, bank=bank, output_gst=ogst, gst_liab=ogst - igst,
                after_gst=bank + ogst - igst, cost=cost, over_pwn=bank - cost, pct=(bank - cost) / np.where(lp == 0, np.nan, lp))


def listing_from_seller_price(row, seller_price, hi=30000):
    """Find the listing price whose Seller Price (listing minus GT) equals the given amount."""
    grid = np.arange(1, hi + 1, dtype=float)
    sp = grid - slab(row["gt"], grid)
    hit = np.where(np.isclose(sp, seller_price, atol=0.005))[0]
    return float(grid[hit[0]]) if len(hit) else None


import types
fp = types.SimpleNamespace(load_panels=load_panels, compute=compute, listing_from_seller_price=listing_from_seller_price)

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
def marketplace_tab():
    st.caption("Pick an OMS SKU and compare price, bank settlement and profit on Amazon, Myntra and Flipkart.")
    with st.sidebar:
        up = st.file_uploader("Amazon calculator sheet (.xlsx or .csv)", type=["xlsx", "xlsm", "csv"])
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
        return

    data = load_file(up.name, up.getvalue())
    if data is None or data.empty:
        st.error("No calculator rows found. The sheet needs OMS SKU, PWN and Selling Price columns.")
        return

    first = data.drop_duplicates("oms", keep="first").set_index("oms", drop=False)
    st.caption(f"Loaded {len(first):,} OMS SKUs.")
    sku = st.selectbox("OMS SKU", first.index.tolist(), index=None, placeholder="Type to search, e.g. 1001YKBEIGE-3XL")
    if not sku:
        return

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


# ---------------------------------------------------------------- Flipkart panels
@st.cache_data(show_spinner="Reading Flipkart workbook (about 15 seconds)...")
def load_flipkart(data):
    return fp.load_panels(io.BytesIO(data))


FK_ROWS = [("GT charges (shipping)", "gt"), ("Seller price (after GT)", "seller_price"), ("Commission", "comm"),
           ("Fixed fee", "fixed"), ("Pick and pack", "pick"), ("Collection fee", "coll"), ("Total expenses", "expenses"),
           ("Input GST on fees", "input_gst"), ("TCS and TDS", "tcs"), ("Bank settlement", "bank"),
           ("Settlement after output GST", "after_gst"), ("Total PWN cost", "cost"), ("Amount over PWN", "over_pwn")]


def fk_value(row, price, price_is):
    """Return computed numbers for one panel row. price_is: 'listing' or 'seller'."""
    lp = price if price_is == "listing" else fp.listing_from_seller_price(row, price)
    if lp is None:
        return None
    c = fp.compute(row, lp)
    return {k: float(np.asarray(v).reshape(-1)[0]) for k, v in c.items()}


def flipkart_tab():
    st.caption("Type a selling price once and see the Flipkart bank settlement in every panel. Rules come from your Flipkart workbook.")
    up = st.file_uploader("Flipkart calculator workbook (.xlsx)", type=["xlsx", "xlsm"], key="fk-up")
    if up is None:
        st.info("Upload your Flipkart workbook (KALINI, Main Price YG, Tasrika, Old YG sheets).")
        return
    panels = load_flipkart(up.getvalue())
    if not panels:
        st.error("No panel sheets found. Each sheet needs OMS SKU and GT Charges columns.")
        return
    st.caption("Panels loaded: " + ", ".join(f"{k} ({len(v):,} SKUs)" for k, v in panels.items()))
    price_is = st.radio("The price I type is the", ["listing", "seller"], horizontal=True,
                        format_func=lambda x: "Selling / listing price (customer pays)" if x == "listing" else "Seller price (listing price minus GT charges)")

    # ---- one SKU
    st.subheader("Check one SKU in all panels")
    all_skus = sorted({s for d in panels.values() for s in d})
    sku = st.selectbox("OMS SKU", all_skus, index=None, placeholder="Type to search", key="fk-sku")
    if sku:
        present = {p: d[sku] for p, d in panels.items() if sku in d}
        default = float(next(iter(present.values()))["price"])
        price = st.number_input("Price (₹)", min_value=1.0, max_value=30000.0, step=1.0, value=default, key=f"fk-price-{sku}-{price_is}")
        cols = st.columns(len(present))
        table = {}
        for col, (p, row) in zip(cols, present.items()):
            v = fk_value(row, price, price_is)
            with col:
                st.markdown(f"**{p}**")
                if v is None:
                    st.warning("No listing price gives that seller price in this panel.")
                    continue
                st.metric("Bank settlement", rs(v["bank"]))
                st.caption(f"Listing price {rs(v['lp'])} · over PWN {rs(v['over_pwn'])} ({v['pct'] * 100:.1f}%)")
            table[p] = v
        if table:
            df = pd.DataFrame({p: {lab: v[k] for lab, k in FK_ROWS} | {"Listing price": v["lp"]} for p, v in table.items()})
            df = df.loc[["Listing price"] + [lab for lab, _ in FK_ROWS]]
            st.dataframe(df.style.format("{:,.2f}"), width="stretch")
        missing = [p for p in panels if p not in present]
        if missing:
            st.caption("Not listed in: " + ", ".join(missing))

    # ---- bulk import
    st.subheader("Import an Excel with OMS SKU and price")
    st.caption("Upload a sheet with an OMS SKU column and a price column. You get back the bank settlement for every SKU in every panel.")
    tpl = io.BytesIO()
    pd.DataFrame({"OMS SKU": ["1001YKBEIGE-3XL"], "Seller Price": [857]}).to_excel(tpl, index=False)
    st.download_button("Download blank template", tpl.getvalue(), "price_import_template.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    imp = st.file_uploader("Price sheet (.xlsx or .csv)", type=["xlsx", "csv"], key="fk-imp")
    if imp is None:
        return
    try:
        df = pd.read_csv(imp) if imp.name.lower().endswith(".csv") else pd.read_excel(imp)
    except Exception:
        st.error("Could not read that file.")
        return
    cols = [str(c) for c in df.columns]
    low = [c.lower() for c in cols]
    guess_o = next((i for i, c in enumerate(low) if "oms" in c), 0)
    guess_p = next((i for i, c in enumerate(low) if "seller price" in c or "selling price" in c or "listing" in c), None)
    if guess_p is None:
        guess_p = next((i for i, c in enumerate(low) if "price" in c), min(1, len(cols) - 1))
    c1, c2 = st.columns(2)
    ocol = c1.selectbox("OMS SKU column", cols, index=guess_o)
    pcol = c2.selectbox("Price column", cols, index=guess_p)
    imp_is = st.radio("The prices in this column are the", ["listing", "seller"], horizontal=True, key="fk-imp-is",
                      index=1 if "seller" in pcol.lower() else 0,
                      format_func=lambda x: "Selling / listing price (customer pays)" if x == "listing" else "Seller price (listing price minus GT charges)")
    work = df[[ocol, pcol]].copy()
    work.columns = ["OMS SKU", "Price"]
    work["OMS SKU"] = work["OMS SKU"].astype(str).str.strip()
    work["Price"] = pd.to_numeric(work["Price"], errors="coerce")
    work = work[work["Price"].notna() & (work["OMS SKU"] != "")]
    out = []
    for _, w in work.iterrows():
        rec = {"OMS SKU": w["OMS SKU"], "Price": w["Price"]}
        for p, d in panels.items():
            row = d.get(w["OMS SKU"])
            v = fk_value(row, w["Price"], imp_is) if row else None
            rec[f"{p} listing price"] = v["lp"] if v else None
            rec[f"{p} bank settlement"] = round(v["bank"], 2) if v else None
            rec[f"{p} amount over PWN"] = round(v["over_pwn"], 2) if v else None
        out.append(rec)
    res = pd.DataFrame(out)
    st.write(f"{len(res):,} rows calculated.")
    st.dataframe(res, width="stretch", hide_index=True)
    buf = io.BytesIO()
    res.to_excel(buf, index=False)
    st.download_button("Download result Excel", buf.getvalue(), "flipkart_settlement.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")



# ---------------------------------------------------------------- main
st.title("Portal price calculator")
tab1, tab2 = st.tabs(["Amazon, Myntra, Flipkart", "Flipkart panels"])
with tab1:
    marketplace_tab()
with tab2:
    flipkart_tab()
