"""Hidden diagnostics page (open the app with ?diag=1).

Prints, as plain text, what the sales table contains for a month range, so the
report definitions (our brands, private label, channels, units) can be checked
against the data. Optional query parameters: from=YYYY-MM, to=YYYY-MM.
"""
from __future__ import annotations

import pandas as pd
import streamlit as st

import engine

SKIP = {"__xl_rownumber", "rownumber", "line_id", "source.name"}


def _table(df: pd.DataFrame) -> str:
    return df.to_string(index=False, max_rows=500, max_colwidth=60)


def render(model: "engine.Model", table: str) -> None:
    names = engine._ci(model, table)
    date_col = names["date"]
    measures = [names[m] for m in ("kg", "salesval", "salesqnt") if m in names]
    dims = [c for c in model.columns(table)
            if c not in measures and c != date_col and c.lower() not in SKIP
            and not c.lower().startswith("date (")]

    q = st.query_params
    lo = pd.Period(q.get("from"), "M") if q.get("from") else None
    hi = pd.Period(q.get("to"), "M") if q.get("to") else None

    monthly, parts = [], []
    chunks = model.px.iter_table(table, columns=dims + measures + [date_col], chunk_size=engine.CHUNK_ROWS,
                                 strings_as_categorical=False)
    raw = []
    for chunk in chunks:
        month = engine._as_datetime(chunk[date_col]).dt.to_period("M")
        work = pd.DataFrame({"__m": month})
        for d in dims:
            work[d] = chunk[d].astype("string").fillna("(boş)")
        for m in measures:
            work[m] = pd.to_numeric(chunk[m], errors="coerce").astype("float64")
        monthly.append(work.groupby("__m")[measures].sum())
        raw.append(work.groupby(["__m"] + dims, dropna=False, sort=False)[measures].sum().reset_index())
    allm = pd.concat(monthly).groupby(level=0).sum().sort_index()
    if hi is None:
        hi = allm.index.max()
    if lo is None:
        lo = hi - 5
    for part in raw:
        parts.append(part[(part["__m"] >= lo) & (part["__m"] <= hi)])
    df = pd.concat(parts, ignore_index=True)
    vol = measures[0]

    out = [f"TABLE {table}   RANGE {lo} .. {hi}   rows(grouped) {len(df):,}", ""]
    out.append("SCHEMA")
    out.append(_table(pd.DataFrame({"column": model.columns(table),
                                    "dtype": [model.dtype(table, c) for c in model.columns(table)]})))
    out.append("")
    out.append("MONTHLY TOTALS (whole file)")
    mt = allm.round(0).reset_index().rename(columns={"__m": "month"})
    mt["month"] = mt["month"].astype(str)
    out.append(_table(mt))
    out.append("")
    out.append("RANGE TOTALS: " + ", ".join(f"{m}={df[m].sum():,.0f}" for m in measures))
    total = df[vol].sum() or 1.0

    for d in dims:
        g = df.groupby(d)[measures].sum().sort_values(vol, ascending=False)
        out.append("")
        out.append(f"== {d}: {len(g)} distinct")
        top = g.head(40).round(0).reset_index()
        top["share%"] = (top[vol] / total * 100).round(2)
        out.append(_table(top))

    def cross(cols, n):
        cols = [names[c] for c in cols if c in names]
        if len(cols) < 2:
            return
        g = df.groupby(cols)[measures].sum().sort_values(vol, ascending=False).head(n).round(0).reset_index()
        g["share%"] = (g[vol] / total * 100).round(2)
        out.append("")
        out.append("== CROSS " + " x ".join(cols))
        out.append(_table(g))

    cross(["firm", "firm2", "firm3"], 80)
    cross(["firm", "firm2", "firm3", "brand"], 120)
    cross(["brand", "subbrand"], 60)
    cross(["channel", "retailer", "retailer2"], 80)
    cross(["category_name", "subcat1", "subcat2"], 80)
    cross(["subcat1", "subcat2", "subcat3", "subcat4"], 120)
    cross(["subcat1", "wg group", "weight"], 120)
    cross(["region", "sales_directory"], 60)
    cross(["coverage/rest", "channel"], 20)

    st.code("\n".join(out), language=None)
