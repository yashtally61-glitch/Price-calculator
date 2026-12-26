"""Portal price calculator: Amazon, Flipkart (every panel) and Myntra.

1. Price -> settlement: type or upload a selling price and see the price, fees, bank
   settlement and profit on every portal side by side.
2. Price needed: give the price on one portal and get the price you need on the others
   to keep the same bank settlement, the same profit or the same margin.

Amazon and Flipkart use the exact rules inside your sheets. Myntra uses placeholder
rates that you can edit in the sidebar (no Myntra calculator has been shared yet).
Needs only: streamlit, pandas, numpy, openpyxl.
"""
import io
import re

import numpy as np
import pandas as pd
import streamlit as st
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Portal price calculator", page_icon="📊", layout="wide")

# =============================================================== look and feel
CSS = """
<style>
.hero{background:linear-gradient(100deg,#E47911 0%,#E6194F 52%,#2874F0 100%);border-radius:16px;padding:20px 26px;color:#fff;margin-bottom:14px}
.hero h1{margin:0;font-size:1.9rem;color:#fff;padding:0}
.hero p{margin:4px 0 0 0;opacity:.95}
.phead{display:flex;align-items:center;gap:10px;padding:9px 14px;border-radius:10px;color:#fff;font-weight:700;font-size:1.02rem;margin-bottom:8px}
.pbadge{display:inline-flex;width:30px;height:30px;border-radius:50%;background:rgba(255,255,255,.22);align-items:center;justify-content:center;font-size:1.05rem}
.ppill{margin-left:auto;font-size:.68rem;font-weight:600;background:rgba(255,255,255,.28);padding:2px 9px;border-radius:99px}
.klabel{font-size:.78rem;opacity:.72;margin-top:8px}
.kbig{font-size:2.05rem;font-weight:700;line-height:1.15}
.chip{display:inline-block;padding:2px 10px;border-radius:99px;font-size:.82rem;font-weight:600;margin:4px 6px 0 0}
.pos{background:rgba(22,163,74,.16);color:#16a34a}
.neg{background:rgba(220,38,38,.16);color:#dc2626}
.neu{background:rgba(128,128,128,.18)}
.ft{width:100%;border-collapse:collapse;font-size:.88rem}
.ft td{padding:3px 0;border-bottom:1px dashed rgba(128,128,128,.25)}
.ft td:last-child{text-align:right;font-variant-numeric:tabular-nums}
.step{display:flex;gap:10px;align-items:flex-start;margin:6px 0}
.stepn{min-width:26px;height:26px;border-radius:50%;background:#2874F0;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:.85rem}
.banner{border-radius:12px;padding:10px 14px;background:rgba(40,116,240,.10);border:1px solid rgba(40,116,240,.35);margin:6px 0 12px 0}
</style>
"""

AMAZON_COLOR, MYNTRA_COLOR = "#E47911", "#E6194F"
FK_COLORS = ["#2874F0", "#0E9AA7", "#7C5CFC", "#D97706"]
FK_DOTS = ["🔵", "🟢", "🟣", "🟡"]

# =============================================================== Flipkart engine
# Slab tables (commission %, fixed fee, GT charges) are read out of the sheet's own
# nested IF formulas, so a changed slab in Excel is followed after re-upload.
SLAB_RE = re.compile(r"IF\(\s*[A-Z]+\d+\s*(<=|<|>=|>)\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*[,)]")
OPS = {"<=": np.less_equal, "<": np.less, ">=": np.greater_equal, ">": np.greater}
_slab_cache = {}
COST_HEADERS = ["PWN + 10% SKU", "PWN + 50₹", "Ads Amount", "Return", "Expenses Charge + Label", "Discount"]


def parse_slabs(formula):
    key = re.sub(r"(?<=[A-Z])\d+", "#", formula)
    if key not in _slab_cache:
        _slab_cache[key] = [(m.group(1), float(m.group(2)), float(m.group(3))) for m in SLAB_RE.finditer(formula)]
    return _slab_cache[key]


def slab(slabs, x):
    """First matching condition wins; falling through gives 0 (Excel's FALSE)."""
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


def load_panels(file):
    wf = openpyxl.load_workbook(file, read_only=True)
    file.seek(0)
    wv = openpyxl.load_workbook(file, read_only=True, data_only=True)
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
        cat_col = ix.get("fk-Category", ix.get("Category"))
        data = {}
        for f, v in zip(rf[1:], rv[1:]):
            oms = v[ix["OMS SKU"]] or f[ix["OMS SKU"]]
            if not oms or str(oms).startswith("="):
                continue
            oms = str(oms).strip()
            if oms in data:
                continue
            roy = 0.0
            if roy_col is not None and isinstance(f[roy_col], str):
                m = re.search(r"\*\s*(0?\.\d+)", f[roy_col])
                roy = float(m.group(1)) if m else 0.0
            fx, gt = f[ix["Fixed Fee"]], f[ix["GT Charges"]]
            data[oms] = dict(
                oms=oms, parent=f[ix["Parent SKU"]] if "Parent SKU" in ix else "",
                seller=f[ix["Seller SKU Id"]] if "Seller SKU Id" in ix else "",
                cat=v[cat_col] if cat_col is not None else "",
                status=(v[status_col] if status_col is not None else None),
                price=_num(v[price_col]),
                gt=parse_slabs(gt) if isinstance(gt, str) else [("<", 1e12, _num(v[ix["GT Charges"]]))],
                fixed=parse_slabs(fx) if isinstance(fx, str) else [("<", 1e12, _num(fx))],
                comm_pct=(parse_slabs(f[comm_col]) if isinstance(f[comm_col], str) else [("<", 1e12, _num(v[comm_col]))]) if pct_mode else None,
                comm_flat=0.0 if pct_mode else (_num(v[comm_col]) if comm_col is not None else 0.0),
                pick=_num(v[ix["Pick And Pack Fee"]]) if "Pick And Pack Fee" in ix else 0.0,
                coll=_num(v[ix["Collection Fee"]]) if "Collection Fee" in ix else 0.0,
                cost_fixed=sum(_num(v[c]) for c in cost_cols), royalty=roy,
            )
        if data:
            panels[name.strip()] = data
    return dict(sorted(panels.items(), key=lambda kv: (0 if "yg" in kv[0].lower() else 1, kv[0])))


def fk_compute(row, lp):
    """Listing price -> minus GT = seller price -> fees, GST, TCS -> bank settlement (the sheet's steps)."""
    lp = np.asarray(lp, dtype=float)
    gt = slab(row["gt"], lp)
    sp = lp - gt
    comm = sp * slab(row["comm_pct"], lp) / 100 if row["comm_pct"] is not None else row["comm_flat"] + 0 * lp
    fixed = slab(row["fixed"], lp)
    exp = comm + fixed + row["pick"] + row["coll"]
    igst = exp * 0.18
    tcs = sp * 0.952380952380952 * 0.6 / 100
    bank = sp - exp - igst - tcs
    ogst = sp - sp * 100 / 105
    cost = row["cost_fixed"] + row["royalty"] * lp
    return dict(lp=lp, gt=gt, sp=sp, comm=comm, fixed=fixed, pick=row["pick"] + 0 * lp, coll=row["coll"] + 0 * lp,
                igst=igst, tcs=tcs, bank=bank, after_gst=bank + ogst - igst, cost=cost, over=bank - cost)


# =============================================================== Amazon loading
def _norm(h):
    return " ".join(str(h).split())


def _parse_frame(df):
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
    txt = lambda key: col(key).fillna("").astype(str).str.strip()
    out = pd.DataFrame({
        "seller": txt("seller"), "asin": txt("asin"), "oms": txt("oms"),
        "parent": txt("parent") if "parent" in ix else txt("oms"),
        "cat": txt("cat"), "pwn": num("pwn"), "pick": num("pick"), "ship": num("ship", 60.0),
        "stor": num("stor"), "ret": num("ret"), "shc": num("shc"), "stc": num("stc"), "sp": num("sp"),
        "live": pd.to_numeric(col("live"), errors="coerce"),
    })
    out["k"] = (pd.to_numeric(col("k"), errors="coerce") if "k" in ix else np.nan)
    out["k"] = out["k"].fillna(out["pwn"] + 50)
    return out[(~out["oms"].isin(["", "nan", "None"])) & (out["pwn"] > 0)]


def read_amazon(name, data):
    frames = []
    if name.lower().endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(data))
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(data), encoding="cp1252")
        got = _parse_frame(df)
        if got is not None:
            frames.append(got)
    else:
        for sheet, df in pd.read_excel(io.BytesIO(data), sheet_name=None).items():
            got = _parse_frame(df)
            if got is not None and len(got):
                frames.append(got)
    if not frames:
        return {}
    allrows = pd.concat(frames, ignore_index=True)
    first = allrows.drop_duplicates("oms", keep="first").set_index("oms", drop=False)
    first["sellers"] = allrows.groupby("oms")["seller"].apply(lambda s: ", ".join(dict.fromkeys(s)))
    first["asins"] = allrows.groupby("oms")["asin"].apply(lambda s: ", ".join(dict.fromkeys(s)))
    return first.to_dict("index")


@st.cache_data(show_spinner="Reading the Amazon sheet...")
def load_amazon(name, data):
    return read_amazon(name, data)


@st.cache_data(show_spinner="Reading the Flipkart workbook (about 15 seconds)...")
def load_flipkart(data):
    return load_panels(io.BytesIO(data))


# =============================================================== one calculation for every portal
def _z(p):
    return 0 * p


def ev_amazon(r, p, S):
    comm = np.where(p > 1000, 0.08 * p, 0.0)
    closing = np.where(p <= 500, 14.0, np.where(p <= 1000, 27.0, 52.0))
    ship = r["ship"] * 0.5
    exp = ship + closing + comm + r["pick"] + r["stor"]
    gst = exp * 0.18
    settle = p - exp - gst
    cost = r["pwn"] if S["cost_key"] == "pwn" else r["k"]
    other = r["shc"] + r["stc"]
    return dict(
        price=p, settle=settle, fees=p - settle, profit=settle - other - r["ret"] - cost, cost_total=cost + r["ret"] + other + _z(p),
        groups=[("Commission and closing fee", [("Commission", comm), ("Closing fee", closing)]),
                ("Shipping and fulfilment", [("Shipping (50% waived)", ship + _z(p)), ("Pick and pack", r["pick"] + _z(p))]),
                ("Storage", [("Storage", r["stor"] + _z(p))]),
                ("GST on fees", [("GST 18%", gst)])],
        costs=[("Product cost", cost + _z(p)), ("Return charges", r["ret"] + _z(p)), ("Shipment and storage charges", other + _z(p))],
        extra=[])


def ev_myntra(r, p, S):
    f = S["myntra"]
    comm = p * f["comm"] / 100
    fix = np.where(p <= 500, f["fix1"], np.where(p <= 1000, f["fix2"], f["fix3"]))
    coll = p * f["coll"] / 100
    exp = comm + fix + coll + f["ship"]
    gst = exp * f["gst"] / 100
    settle = p - exp - gst
    cost = r["pwn"] if S["cost_key"] == "pwn" else r["k"]
    return dict(
        price=p, settle=settle, fees=p - settle, profit=settle - f["ret"] - cost, cost_total=cost + f["ret"] + _z(p),
        groups=[("Commission", [("Commission", comm)]), ("Fixed and collection fee", [("Fixed fee", fix), ("Collection fee", coll)]),
                ("Shipping", [("Shipping", f["ship"] + _z(p))]), ("GST on fees", [("GST", gst)])],
        costs=[("Product cost", cost + _z(p)), ("Return cost", f["ret"] + _z(p))], extra=[])


def ev_flipkart(r, p, S):
    c = fk_compute(r, p)
    return dict(
        price=p, settle=c["bank"], fees=p - c["bank"], profit=c["over"], cost_total=c["cost"],
        groups=[("GT charges (shipping)", [("GT charges", c["gt"])]), ("Commission", [("Commission", c["comm"])]),
                ("Fixed, pick-pack and collection", [("Fixed fee", c["fixed"]), ("Pick and pack", c["pick"]), ("Collection fee", c["coll"])]),
                ("GST and TCS", [("Input GST 18% on fees", c["igst"]), ("TCS and TDS", c["tcs"])])],
        costs=[("Total PWN cost", c["cost"])],
        extra=[("Seller price (listing minus GT)", c["sp"]), ("Settlement after output GST (as per accounts)", c["after_gst"])])


def ev(ch, p, S):
    p = np.atleast_1d(np.asarray(p, dtype=float))
    return {"amazon": ev_amazon, "myntra": ev_myntra, "flipkart": ev_flipkart}[ch["kind"]](ch["row"], p, S)


def sc(d):
    f = lambda v: float(np.asarray(v).reshape(-1)[0])
    out = dict(price=f(d["price"]), settle=f(d["settle"]), fees=f(d["fees"]), profit=f(d["profit"]), cost_total=f(d["cost_total"]),
               groups=[(g, [(n, f(v)) for n, v in ls]) for g, ls in d["groups"]],
               costs=[(n, f(v)) for n, v in d["costs"]], extra=[(n, f(v)) for n, v in d["extra"]])
    out["margin"] = out["profit"] / out["price"] * 100 if out["price"] else 0.0
    return out


GRID = np.arange(1, 8001, dtype=float)
GRID9 = GRID[GRID % 10 == 9]
BASIS = {"settle": "Bank settlement", "profit": "Net profit", "margin": "Margin %"}


def solve_price(ch, S, basis, target):
    """Lowest price (up to ₹8,000) on this portal that reaches the target."""
    grid = GRID9 if S["end9"] else GRID
    d = ev(ch, grid, S)
    v = {"settle": d["settle"], "profit": d["profit"], "margin": d["profit"] / grid * 100}[basis]
    ok = v >= target - 1e-9
    i = int(np.argmax(ok))
    return float(grid[i]) if ok[i] else None


def base_target(res, basis):
    return {"settle": res["settle"], "profit": res["profit"], "margin": res["margin"]}[basis]


# =============================================================== portals for a SKU
def channel_defs(ctx, S):
    defs = []
    if ctx["amazon"]:
        defs.append(dict(key="amazon", label="Amazon", kind="amazon", color=AMAZON_COLOR, dot="🟠", icon="📦", price_label="Selling price"))
    for i, p in enumerate(ctx["panels"]):
        if p in S["panels"]:
            short = re.sub(r"^\s*flipkart\s*[-–·:]*\s*", "", p, flags=re.I).strip() or p
            defs.append(dict(key="fk:" + p, label="Flipkart · " + short, kind="flipkart", panel=p,
                             color=FK_COLORS[i % 4], dot=FK_DOTS[i % 4], icon="🛍️", price_label="Listing price"))
    if ctx["amazon"] and S["show_myntra"]:
        defs.append(dict(key="myntra", label="Myntra", kind="myntra", color=MYNTRA_COLOR, dot="🔴", icon="👗", price_label="Selling price"))
    return defs


def channel_for(d, sku, ctx):
    if d["kind"] == "flipkart":
        r = ctx["panels"][d["panel"]].get(sku)
        default = r["price"] if r else None
    else:
        r = ctx["amazon"].get(sku)
        default = r["sp"] if r else None
    return None if r is None else {**d, "row": r, "default": float(default)}


def channels_for(sku, ctx, S):
    return [c for c in (channel_for(d, sku, ctx) for d in channel_defs(ctx, S)) if c]


# =============================================================== helpers for display and files
def rs(x):
    return "-" if x is None or (isinstance(x, float) and np.isnan(x)) else f"₹{x:,.2f}".replace(".00", "")


def head_html(ch):
    pill = '<span class="ppill">placeholder rates</span>' if ch["kind"] == "myntra" else ""
    return f'<div class="phead" style="background:{ch["color"]}"><span class="pbadge">{ch["icon"]}</span>{ch["label"]}{pill}</div>'


def chips_html(res):
    cls = "pos" if res["profit"] >= 0 else "neg"
    return (f'<span class="chip {cls}">Profit {rs(res["profit"])}</span>'
            f'<span class="chip {cls}">Margin {res["margin"]:.1f}%</span>'
            f'<span class="chip neu">Fees {rs(res["fees"])}</span>')


def table_html(rows):
    return '<table class="ft">' + "".join(f"<tr><td>{a}</td><td>{rs(b)}</td></tr>" for a, b in rows) + "</table>"


def breakdown(res):
    for g, lines in res["groups"]:
        with st.expander(f"{g}  ·  {rs(sum(v for _, v in lines))}"):
            st.markdown(table_html(lines), unsafe_allow_html=True)
    with st.expander(f"Your costs  ·  {rs(res['cost_total'])}"):
        st.markdown(table_html(res["costs"]), unsafe_allow_html=True)
    if res["extra"]:
        with st.expander("Sheet details"):
            st.markdown(table_html(res["extra"]), unsafe_allow_html=True)


def excel_bytes(df, colors, sheet="Result"):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name=sheet)
        ws = xw.sheets[sheet]
        for c in ws[1]:
            name = str(c.value)
            colr = next((h for pre, h in colors.items() if name.startswith(pre)), "#374151")
            c.fill = PatternFill("solid", fgColor=colr.lstrip("#"))
            c.font = Font(bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = "B2"
        for i, col in enumerate(df.columns, start=1):
            L = get_column_letter(i)
            ws.column_dimensions[L].width = 18 if i == 1 else max(12, min(26, len(str(col)) + 2))
            if pd.api.types.is_numeric_dtype(df[col]):
                for cell in ws[L][1:]:
                    cell.number_format = "#,##0.00"
    return buf.getvalue()


XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def color_pm(v):
    if isinstance(v, (int, float)) and not np.isnan(v):
        return "color:#16a34a;font-weight:600" if v >= 0 else "color:#dc2626;font-weight:600"
    return ""


def show_table(df, signed=()):
    cfg = {c: st.column_config.NumberColumn(format="%.2f") for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}
    sty = df.style
    cols = [c for c in df.columns if any(k in c for k in signed)]
    if cols:
        sty = sty.map(color_pm, subset=cols)
    st.dataframe(sty, column_config=cfg, hide_index=True, width="stretch")


# =============================================================== bulk calculations (no UI)
def bulk_prices(ctx, S, work):
    """work: DataFrame with 'OMS SKU' and one optional price column per portal key (blank = sheet price)."""
    defs = channel_defs(ctx, S)
    out = []
    for rec in work.to_dict("records"):
        sku = rec["OMS SKU"]
        row, found = {"OMS SKU": sku}, False
        for d in defs:
            ch = channel_for(d, sku, ctx)
            lab = d["label"]
            if ch is None:
                for suffix in (" price", " settlement", " profit", " margin %"):
                    row[lab + suffix] = None
                continue
            found = True
            v = rec.get(d["key"])
            price = float(v) if v is not None and not pd.isna(v) else ch["default"]
            r = sc(ev(ch, price, S))
            row[lab + " price"], row[lab + " settlement"] = price, round(r["settle"], 2)
            row[lab + " profit"], row[lab + " margin %"] = round(r["profit"], 2), round(r["margin"], 2)
        row["Status"] = "OK" if found else "SKU not found"
        out.append(row)
    return pd.DataFrame(out)


def bulk_needed(ctx, S, work, base_key, basis):
    """work: 'OMS SKU' and 'Base price'. For each SKU find the price needed on the other portals."""
    defs = channel_defs(ctx, S)
    base_def = next(d for d in defs if d["key"] == base_key)
    out = []
    for sku, bp in zip(work["OMS SKU"], work["Base price"]):
        row = {"OMS SKU": sku, base_def["label"] + " price": bp}
        bch = channel_for(base_def, sku, ctx)
        if bch is None:
            row["Status"] = f"SKU not found in {base_def['label']}"
            out.append(row)
            continue
        b = sc(ev(bch, bp, S))
        row[base_def["label"] + " settlement"], row[base_def["label"] + " profit"] = round(b["settle"], 2), round(b["profit"], 2)
        row[base_def["label"] + " margin %"] = round(b["margin"], 2)
        target = base_target(b, basis)
        for d in defs:
            if d["key"] == base_key:
                continue
            ch = channel_for(d, sku, ctx)
            lab = d["label"]
            if ch is None:
                continue
            need = solve_price(ch, S, basis, target)
            if need is None:
                row[lab + " price needed"] = None
                continue
            r = sc(ev(ch, need, S))
            row[lab + " price needed"], row[lab + " settlement"] = need, round(r["settle"], 2)
            row[lab + " profit"], row[lab + " margin %"] = round(r["profit"], 2), round(r["margin"], 2)
            row[lab + " change vs sheet price"] = round(need - ch["default"], 2)
        row["Status"] = "OK"
        out.append(row)
    df = pd.DataFrame(out)
    return df


# =============================================================== tab 1: single SKU
def tab_calc(ctx, S):
    skus = ctx["skus"]
    sku = st.selectbox("🔎 OMS SKU", skus, index=None, placeholder="Type to search, e.g. 1001YKBEIGE-3XL", key="sku1")
    if not sku:
        st.info("Pick an OMS SKU to see every portal side by side.")
        return
    chs = channels_for(sku, ctx, S)
    if not chs:
        st.warning("This SKU has no data for the portals you selected.")
        return
    a = ctx["amazon"].get(sku)
    info = [f"🏷️ **{sku}**"]
    if a:
        info += [f"{a['cat']}", f"PWN {rs(a['pwn'])}"]
    st.caption("  ·  ".join(info))

    mode = st.radio("What do you want to do?", ["💰 Price → settlement", "🎯 Price I need"], horizontal=True, key="mode1")
    if mode.startswith("💰"):
        calc_mode(sku, chs, S)
    else:
        need_mode(sku, chs, S)


def card_grid(chs, per_row=3):
    for i in range(0, len(chs), per_row):
        part = chs[i:i + per_row]
        for ch, col in zip(part, st.columns(per_row)):
            yield ch, col


def calc_mode(sku, chs, S):
    st.markdown("##### Change a price and the settlement updates")
    # summary on top (prices come from the boxes below)
    prices = {c["key"]: float(st.session_state.get(f"p1-{sku}-{c['key']}", c["default"])) for c in chs}
    rows = []
    for c in chs:
        r = sc(ev(c, prices[c["key"]], S))
        rows.append({"Portal": f"{c['dot']} {c['label']}", "Price": prices[c["key"]], "Total fees": r["fees"],
                     "Bank settlement": r["settle"], "Net profit": r["profit"], "Margin %": r["margin"]})
    summ = pd.DataFrame(rows)
    show_table(summ, signed=("Net profit", "Margin"))
    best = summ.loc[summ["Bank settlement"].idxmax()]
    st.markdown(f'<div class="banner">🏆 Highest bank settlement: <b>{best["Portal"]}</b> at {rs(best["Bank settlement"])}</div>', unsafe_allow_html=True)
    st.download_button("⬇️ Download this comparison", excel_bytes(summ, {"Portal": "#374151"}), f"{sku}_comparison.xlsx", XLSX)

    for ch, col in card_grid(chs):
        with col, st.container(border=True):
            st.markdown(head_html(ch), unsafe_allow_html=True)
            if ch.get("row", {}).get("status") and ch["kind"] == "flipkart":
                st.caption(f"Status: {ch['row']['status']}")
            price = st.number_input(f"{ch['price_label']} (₹)", min_value=1.0, max_value=30000.0, step=1.0,
                                    value=ch["default"], key=f"p1-{sku}-{ch['key']}")
            r = sc(ev(ch, price, S))
            st.markdown(f'<div class="klabel">Bank settlement</div><div class="kbig">{rs(r["settle"])}</div>{chips_html(r)}', unsafe_allow_html=True)
            breakdown(r)


def need_mode(sku, chs, S):
    st.markdown("##### Give the price on one portal. Get the price you need on the others.")
    labels = {c["key"]: f"{c['dot']} {c['label']}" for c in chs}
    c1, c2 = st.columns([1, 1])
    base_key = c1.selectbox("I know the price on", list(labels), format_func=labels.get, key=f"nb-{sku}")
    base = next(c for c in chs if c["key"] == base_key)
    bp = c2.number_input(f"{base['price_label']} on {base['label']} (₹)", min_value=1.0, max_value=30000.0, step=1.0,
                         value=base["default"], key=f"nbp-{sku}-{base_key}")
    basis = st.radio("Keep the same", list(BASIS), format_func=BASIS.get, horizontal=True, key="nbasis",
                     help="Bank settlement: the same money lands in your bank. Net profit: the same rupees left after your costs. Margin %: the same profit as a share of the price.")
    b = sc(ev(base, bp, S))
    target = base_target(b, basis)
    tt = f"{rs(target)}" if basis != "margin" else f"{target:.2f}%"
    st.markdown(f'<div class="banner">{base["icon"]} <b>{base["label"]}</b> at {rs(bp)} gives a bank settlement of <b>{rs(b["settle"])}</b>, '
                f'profit <b>{rs(b["profit"])}</b> ({b["margin"]:.1f}%). Target to match: <b>{BASIS[basis]} {tt}</b></div>', unsafe_allow_html=True)
    others = [c for c in chs if c["key"] != base_key]
    if not others:
        st.info("No other portal has this SKU.")
        return
    rows = []
    for ch, col in card_grid(others):
        need = solve_price(ch, S, basis, target)
        with col, st.container(border=True):
            st.markdown(head_html(ch), unsafe_allow_html=True)
            if need is None:
                st.warning("No price up to ₹8,000 reaches this target here.")
                continue
            r = sc(ev(ch, need, S))
            diff = need - ch["default"]
            arrow = "▲" if diff > 0 else ("▼" if diff < 0 else "•")
            dcls = "neg" if diff > 0 else ("pos" if diff < 0 else "neu")
            st.markdown(f'<div class="klabel">{ch["price_label"]} needed</div><div class="kbig">{rs(need)}</div>'
                        f'<span class="chip {dcls}">{arrow} {rs(abs(diff))} vs sheet {rs(ch["default"])}</span>', unsafe_allow_html=True)
            st.markdown(f'<div class="klabel">Bank settlement</div><div class="kbig" style="font-size:1.4rem">{rs(r["settle"])}</div>{chips_html(r)}', unsafe_allow_html=True)
            breakdown(r)
            rows.append({"Portal": f"{ch['dot']} {ch['label']}", "Price needed": need, "Sheet price": ch["default"],
                         "Bank settlement": r["settle"], "Net profit": r["profit"], "Margin %": r["margin"]})
    if rows:
        st.download_button("⬇️ Download these prices", excel_bytes(pd.DataFrame(rows), {"Portal": "#374151"}), f"{sku}_price_needed.xlsx", XLSX)


# =============================================================== tab 2: bulk upload and download
def read_upload(f):
    try:
        if f.name.lower().endswith(".csv"):
            try:
                return pd.read_csv(f)
            except UnicodeDecodeError:
                f.seek(0)
                return pd.read_csv(f, encoding="cp1252")
        return pd.read_excel(f)
    except Exception:
        return None


def guess_col(cols, words, default=None):
    low = [c.lower() for c in cols]
    for w in words:
        for i, c in enumerate(low):
            if w in c:
                return cols[i]
    return default


def to_num(s):
    return pd.to_numeric(s, errors="coerce")


def tab_bulk(ctx, S):
    defs = channel_defs(ctx, S)
    colors = {d["label"]: d["color"] for d in defs}
    st.markdown('<div class="step"><div class="stepn">1</div><div>Pick what you want, download the template, fill it and upload it.</div></div>'
                '<div class="step"><div class="stepn">2</div><div>Check the result on screen, then download the coloured Excel.</div></div>', unsafe_allow_html=True)
    option = st.radio("Choose an option", ["📥 Option 1 · Prices → settlement on all portals", "🎯 Option 2 · One portal's price → price needed on the others"],
                      key="bulkmode")
    if option.startswith("📥"):
        bulk1(ctx, S, defs, colors)
    else:
        bulk2(ctx, S, defs, colors)


def bulk1(ctx, S, defs, colors):
    tpl_cols = ["OMS SKU"] + [d["label"] + " price" for d in defs]
    sample = pd.DataFrame([[next(iter(ctx["skus"]), "")] + [None] * len(defs)], columns=tpl_cols)
    st.download_button("⬇️ Download blank template", excel_bytes(sample, colors, "Template"), "prices_template.xlsx", XLSX, key="t1")
    st.caption("Leave a price blank to use the price already in your calculator sheet for that portal.")
    f = st.file_uploader("Upload your price sheet (.xlsx or .csv)", type=["xlsx", "csv"], key="up1")
    if f is None:
        return
    df = read_upload(f)
    if df is None or df.empty:
        st.error("Could not read that file.")
        return
    cols = [str(c) for c in df.columns]
    df.columns = cols
    with st.expander("Match columns", expanded=True):
        ocol = st.selectbox("OMS SKU column", cols, index=cols.index(guess_col(cols, ["oms", "sku"], cols[0])), key="o1")
        same = st.checkbox("My file has one price column that applies to every portal", key="same1")
        none = "(use the sheet price)"
        mapping = {}
        first_fk = next((d["key"] for d in defs if d["kind"] == "flipkart"), None)
        if same:
            pc = st.selectbox("Price column", cols, index=cols.index(guess_col(cols, ["price"], cols[-1])), key="sp1")
            mapping = {d["key"]: pc for d in defs}
        else:
            grid = st.columns(3)
            for i, d in enumerate(defs):
                short = d["label"].lower().replace("flipkart · ", "")
                words = [short] + (["flipkart", "listing"] if d["key"] == first_fk else [])
                g = guess_col(cols, [w + " price" for w in words] + words)
                if g == ocol:
                    g = None
                opts = [none] + cols
                sel = grid[i % 3].selectbox(f"{d['dot']} {d['label']}", opts, index=opts.index(g) if g else 0, key=f"m1-{d['key']}")
                mapping[d["key"]] = None if sel == none else sel
    if st.button("▶️ Calculate", type="primary", key="go1"):
        work = pd.DataFrame({"OMS SKU": df[ocol].astype(str).str.strip()})
        for d in defs:
            work[d["key"]] = to_num(df[mapping[d["key"]]]) if mapping.get(d["key"]) else np.nan
        work = work[~work["OMS SKU"].isin(["", "nan", "None"])]
        with st.spinner(f"Calculating {len(work):,} SKUs..."):
            st.session_state["res1"] = bulk_prices(ctx, S, work)
    res = st.session_state.get("res1")
    if res is not None:
        ok = int((res["Status"] == "OK").sum())
        st.success(f"{ok:,} SKUs calculated" + (f" · {len(res) - ok:,} not found" if len(res) > ok else ""))
        show_table(res, signed=("profit", "margin"))
        st.download_button("⬇️ Download result Excel", excel_bytes(res, colors), "settlement_all_portals.xlsx", XLSX, type="primary", key="d1")


def bulk2(ctx, S, defs, colors):
    labels = {d["key"]: f"{d['dot']} {d['label']}" for d in defs}
    c1, c2 = st.columns(2)
    base_key = c1.selectbox("The prices in my file are for", list(labels), format_func=labels.get, key="b2")
    basis = c2.radio("Keep the same", list(BASIS), format_func=BASIS.get, horizontal=True, key="basis2",
                     help="Bank settlement: same money in bank. Net profit: same rupees profit. Margin %: same profit share of price.")
    base_label = next(d["label"] for d in defs if d["key"] == base_key)
    tpl = pd.DataFrame({"OMS SKU": [next(iter(ctx["skus"]), "")], base_label + " price": [None]})
    st.download_button("⬇️ Download blank template", excel_bytes(tpl, {base_label: next(d["color"] for d in defs if d["key"] == base_key)}, "Template"),
                       "price_needed_template.xlsx", XLSX, key="t2")
    f = st.file_uploader("Upload your price sheet (.xlsx or .csv)", type=["xlsx", "csv"], key="up2")
    if f is None:
        return
    df = read_upload(f)
    if df is None or df.empty:
        st.error("Could not read that file.")
        return
    cols = [str(c) for c in df.columns]
    df.columns = cols
    g1, g2 = st.columns(2)
    ocol = g1.selectbox("OMS SKU column", cols, index=cols.index(guess_col(cols, ["oms", "sku"], cols[0])), key="o2")
    pcol = g2.selectbox(f"{base_label} price column", cols, index=cols.index(guess_col(cols, [base_label.lower().replace("flipkart · ", ""), "price"], cols[-1])), key="p2")
    if st.button("▶️ Calculate", type="primary", key="go2"):
        work = pd.DataFrame({"OMS SKU": df[ocol].astype(str).str.strip(), "Base price": to_num(df[pcol])})
        work = work[work["Base price"].notna() & ~work["OMS SKU"].isin(["", "nan", "None"])]
        with st.spinner(f"Calculating {len(work):,} SKUs..."):
            st.session_state["res2"] = bulk_needed(ctx, S, work, base_key, basis)
    res = st.session_state.get("res2")
    if res is not None:
        ok = int((res["Status"] == "OK").sum())
        st.success(f"{ok:,} SKUs calculated" + (f" · {len(res) - ok:,} not found" if len(res) > ok else ""))
        show_table(res, signed=("profit", "margin", "change"))
        st.download_button("⬇️ Download result Excel", excel_bytes(res, colors), "price_needed_all_portals.xlsx", XLSX, type="primary", key="d2")


# =============================================================== main
def main():
    st.markdown(CSS, unsafe_allow_html=True)
    st.markdown('<div class="hero"><h1>📊 Portal price calculator</h1><p>Amazon · Flipkart · Myntra. See price, bank settlement and profit in one place, '
                'or find the price you need on each portal.</p></div>', unsafe_allow_html=True)

    with st.sidebar:
        st.header("1 · Upload sheets")
        amz_f = st.file_uploader("📦 Amazon calculator (.xlsx or .csv)", type=["xlsx", "xlsm", "csv"])
        fk_f = st.file_uploader("🛍️ Flipkart workbook (.xlsx)", type=["xlsx", "xlsm"])
        amazon, panels = {}, {}
        if amz_f is not None:
            amazon = load_amazon(amz_f.name, amz_f.getvalue())
            if amazon:
                st.success(f"Amazon: {len(amazon):,} SKUs")
            else:
                st.error("Amazon sheet: no rows found")
        if fk_f is not None:
            try:
                panels = load_flipkart(fk_f.getvalue())
            except Exception:
                panels = {}
            if panels:
                st.success("Flipkart: " + ", ".join(f"{k.replace('Flipkart - ', '')} {len(v):,}" for k, v in panels.items()))
            else:
                st.error("Flipkart workbook: no panels found")
        st.header("2 · Settings")
        cost_key = st.selectbox("Product cost used for Amazon and Myntra", ["k", "pwn"], format_func=lambda x: "PWN + 50 (as in sheet)" if x == "k" else "PWN only")
        end9 = st.toggle("Price needed ends in 9", value=True)
        show_myntra = st.toggle("Show Myntra (placeholder rates)", value=True)
        chosen = st.multiselect("Flipkart panels to show", list(panels), default=list(panels)) if panels else []
        myntra = dict(comm=20.0, fix1=0.0, fix2=0.0, fix3=0.0, coll=0.0, ship=70.0, gst=18.0, ret=30.0)
        with st.expander("🔴 Myntra rates (placeholder)"):
            st.caption("No Myntra calculator was shared, so these are guesses. Replace them with your rate card.")
            labels = dict(comm="Commission %", fix1="Fixed fee up to ₹500", fix2="Fixed fee up to ₹1000", fix3="Fixed fee above ₹1000",
                          coll="Collection fee %", ship="Shipping ₹", gst="GST on fees %", ret="Return cost ₹")
            myntra = {k: st.number_input(labels[k], value=v, step=0.5, key=f"my-{k}") for k, v in myntra.items()}

    S = dict(cost_key=cost_key, end9=end9, show_myntra=show_myntra, myntra=myntra, panels=chosen)
    ctx = dict(amazon=amazon, panels=panels)
    ctx["skus"] = sorted(set(amazon) | {s for d in panels.values() for s in d})

    if not ctx["skus"]:
        st.info("👈 Upload your Amazon calculator and your Flipkart workbook in the left sidebar to start.")
        st.markdown('<div class="step"><div class="stepn">1</div><div>Upload the sheets on the left.</div></div>'
                    '<div class="step"><div class="stepn">2</div><div>🧮 <b>Calculator</b> tab: pick an OMS SKU, change any price and watch the settlement.</div></div>'
                    '<div class="step"><div class="stepn">3</div><div>📤 <b>Bulk upload / download</b> tab: do the same for a whole sheet and download Excel.</div></div>', unsafe_allow_html=True)
        return

    t1, t2 = st.tabs(["🧮 Calculator", "📤 Bulk upload / download"])
    with t1:
        tab_calc(ctx, S)
    with t2:
        tab_bulk(ctx, S)


main()
