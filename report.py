"""Monthly market share report (PDF) built from the sales table of a Market Share workbook.

Three steps, no Streamlit imports:
    cube = load_cube(model, table, "2026-07")     # last 6 months + the same 6 months a year earlier
    data = compute(cube, "KAĞIZ", "vahid")         # every number of the report, as plain Python values
    figs = render(data)                            # one matplotlib Figure per page
    save_pdf(figs, path)

Definitions (columns of the sales table):
    our brands      firm3 == AZERSUN
    private label   firm3 == PRIVATE LABEL   (the ones we produce: firm starts with AZERSUN)
    volume          kg          value   salesval
    channel         channel     network retailer2     sub-category subcat1
    share           our volume / all volume of the same slice
    "now" vs "before" = last 6 months vs the same 6 months one year earlier
"""
from __future__ import annotations

import io
import math
import textwrap
from typing import Callable, Dict, List, Optional

import numpy as np
import pandas as pd
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure
from matplotlib.patches import FancyBboxPatch, Rectangle

import engine

MONTHS_AZ = ["Yan", "Fev", "Mar", "Apr", "May", "İyun", "İyul", "Avq", "Sen", "Okt", "Noy", "Dek"]
MONTHS_AZ_LONG = ["yanvar", "fevral", "mart", "aprel", "may", "iyun", "iyul", "avqust", "sentyabr",
                  "oktyabr", "noyabr", "dekabr"]
N_SUB = 6          # sub-categories shown
N_RET = 6          # networks shown in the trend pages

NAVY, INK, MUTED = "#202a35", "#2b3640", "#6b7a88"
RED, GREEN, BLUE, TEAL = "#b22026", "#1e7d57", "#1f6fb5", "#2e86ab"
CARD, LINE = "#f1f3f5", "#dfe3e8"
SERIF, SANS = "DejaVu Serif", "DejaVu Sans"
PAGE_W, PAGE_H = 13.333, 7.5


class ReportError(Exception):
    """The report cannot be built from this workbook."""


# --------------------------------------------------------------------------
# data
# --------------------------------------------------------------------------
def available_months(model: "engine.Model", table: str) -> List[str]:
    """Months that have rows in the sales table, as 'YYYY-MM', oldest first."""
    date_col = engine._ci(model, table)["date"]
    d = engine._as_datetime(model._load(table, [date_col])[date_col]).dropna()
    return sorted(set(d.dt.strftime("%Y-%m")))


def _period_months(end: str) -> List[str]:
    last = pd.Period(end, "M")
    return [str(last - i) for i in range(5, -1, -1)]


def load_cube(model: "engine.Model", table: str, end: str,
              progress: Optional[Callable[[float, str], None]] = None) -> pd.DataFrame:
    """Rows of the two 6-month windows, summed by month and the report's dimensions."""
    names = engine._ci(model, table)
    for need in ("date", "kg", "salesval", "firm3"):
        if need not in names:
            raise ReportError(f"Hesabat üçün '{need}' sütunu lazımdır, bu faylda yoxdur.")
    dims = {
        "channel": names.get("channel"),
        "retailer": names.get("retailer2") or names.get("retailer"),
        "subcat": names.get("subcat1"),
        "firm": names.get("firm"),
        "firm3": names["firm3"],
        "sku": names.get("sku"),
        "weight": names.get("weight"),
    }
    for need in ("retailer", "subcat", "sku"):
        if not dims[need]:
            raise ReportError(f"Hesabat üçün '{need}' sütunu lazımdır, bu faylda yoxdur.")
    date_col, vol_col, val_col = names["date"], names["kg"], names["salesval"]
    cur = _period_months(end)
    prev = [str(pd.Period(m, "M") - 12) for m in cur]
    keep = set(cur) | set(prev)
    keep_int = {int(m[:4]) * 100 + int(m[5:7]): m for m in keep}
    keys = ["m"] + list(dims)

    load_cols = list(dict.fromkeys([date_col, vol_col, val_col] + [c for c in dims.values() if c]))
    total = model.row_count(table)
    rows_read = 0
    parts: List[pd.DataFrame] = []
    chunks = model.px.iter_table(table, columns=load_cols, chunk_size=engine.CHUNK_ROWS,
                                 strings_as_categorical=False)
    for chunk in chunks:
        rows_read += len(chunk)
        stamp = engine._as_datetime(chunk[date_col])
        ym = stamp.dt.year * 100 + stamp.dt.month           # 202607; empty dates give NaN and drop out
        ok = ym.isin(list(keep_int))
        if bool(ok.any()):
            part = chunk[ok]
            work = pd.DataFrame({"m": ym[ok].astype("int64").map(keep_int).astype(object)}, index=part.index)
            for key, col in dims.items():
                blank = "(boş)" if key in ("channel", "retailer", "subcat") else ""
                if not col:
                    work[key] = blank
                    continue
                # clean each distinct value once, then spread it over the rows
                codes, uniq = pd.factorize(part[col], use_na_sentinel=True)
                text = engine.as_str(pd.Series(uniq, dtype=part[col].dtype), model.dtype(table, col))
                text = np.append(text.fillna("").str.strip().astype(object).to_numpy(dtype=object), "")
                text[text == ""] = blank
                work[key] = text[codes]
            work["vol"] = pd.to_numeric(part[vol_col], errors="coerce").fillna(0.0).astype("float64")
            work["val"] = pd.to_numeric(part[val_col], errors="coerce").fillna(0.0).astype("float64")
            # volume of the rows that have a value, so prices are not diluted by rows without one
            work["pvol"] = work["vol"].where(work["val"] > 0, 0.0)
            parts.append(work.groupby(keys, sort=False)[["vol", "val", "pvol"]].sum().reset_index())
        if progress:
            frac = min(rows_read / total, 1.0) if total else 0.5
            progress(0.02 + 0.58 * frac, f"Oxunur: {rows_read:,} sətir")
    if not parts:
        raise ReportError(f"{cur[0]} – {cur[-1]} dövrü üçün faylda satış yoxdur.")
    df = pd.concat(parts, ignore_index=True)
    df = df.groupby(keys, sort=False)[["vol", "val", "pvol"]].sum().reset_index()

    f3 = df["firm3"].str.upper()
    firm = df["firm"].str.upper()
    is_pl = f3.str.contains("PRIVATE", regex=False)
    is_own = f3 == "AZERSUN"
    df["grp"] = np.where(is_own, "own", np.where(is_pl, "pl", "rival"))
    df["cls"] = np.where(is_own, "own", np.where(is_pl & firm.str.startswith("AZERSUN"), "azpl",
                                                  np.where(is_pl, "rpl", "rival")))
    df["per"] = np.where(df["m"].isin(cur), "cur", "prev")
    df.attrs["cur"] = cur
    df.attrs["prev"] = prev
    if not bool(((df["grp"] == "own") & (df["per"] == "cur")).any()):
        raise ReportError("Bu dövrdə Azersun (firm3 = AZERSUN) satışı tapılmadı.")
    return df


def _pct(a: float, b: float) -> float:
    return float(a) / float(b) * 100.0 if b else float("nan")


def _nan(x) -> bool:
    return x is None or (isinstance(x, float) and math.isnan(x))


def _kp(d: pd.DataFrame):
    tot = float(d["vol"].sum())
    own = float(d.loc[d["grp"] == "own", "vol"].sum())
    pl = float(d.loc[d["grp"] == "pl", "vol"].sum())
    return tot, own, pl


def _two(df: pd.DataFrame, has_prev: bool = True) -> dict:
    """Now vs one year earlier for one slice."""
    ct, co, cp = _kp(df[df["per"] == "cur"])
    pt, po, pp_ = _kp(df[df["per"] == "prev"])
    out = {
        "tot_cur": ct, "tot_prev": pt, "own_cur": co, "own_prev": po,
        "share_cur": _pct(co, ct), "share_prev": _pct(po, pt),
        "pl_cur": _pct(cp, ct), "pl_prev": _pct(pp_, pt),
        "growth": _pct(ct - pt, pt), "own_growth": _pct(co - po, po), "dvol": co - po,
    }
    out["dpp"] = out["share_cur"] - out["share_prev"]
    out["dpl"] = out["pl_cur"] - out["pl_prev"]
    if not has_prev:                      # nothing to compare with: a "change" would be the whole volume
        out["dvol"] = out["own_growth"] = out["growth"] = float("nan")
    return out


def _by(df: pd.DataFrame, dim: str, has_prev: bool = True) -> List[dict]:
    rows = []
    for key, sub in df.groupby(dim, sort=False):
        row = _two(sub, has_prev)
        row["name"] = str(key)
        rows.append(row)
    return rows


def _mshare(sub: pd.DataFrame, months: List[str]) -> List[float]:
    """Our share in each month of the current window."""
    g = sub.groupby(["m", "grp"])["vol"].sum()
    out = []
    for m in months:
        tot = float(sum(g.get((m, k), 0.0) for k in ("own", "pl", "rival")))
        out.append(_pct(float(g.get((m, "own"), 0.0)), tot))
    return out


def _cp(series: pd.Series) -> pd.DataFrame:
    """Series indexed by [..., per] -> frame with columns cur, prev, d."""
    t = series.unstack("per", fill_value=0.0)
    for c in ("cur", "prev"):
        if c not in t.columns:
            t[c] = 0.0
    t["d"] = t["cur"] - t["prev"]
    return t


def _label(monthly: List[float]) -> str:
    """Why a SKU lost volume, read from its six monthly volumes. A guess, not a fact."""
    v = [float(x) for x in monthly]
    if v[-1] <= 0 and v[-2] <= 0:
        return "delistinq"
    mean = sum(v) / len(v)
    spread = float(np.std(v)) / mean if mean > 0 else 0.0
    if any(x <= 0 for x in v) or spread > 0.6:
        return "oynaq (rəf-icra riski)"
    return "eroziya"


def _price(d: pd.DataFrame) -> float:
    pvol = float(d["pvol"].sum())
    return float(d["val"].sum()) / pvol if pvol > 0 else float("nan")


def _trend_row(name: str, sub: pd.DataFrame, months: List[str]) -> dict:
    values = _mshare(sub, months)
    known = [v for v in values if not _nan(v)]
    delta = values[-1] - values[0] if not _nan(values[-1]) and not _nan(values[0]) else float("nan")
    return {"name": name, "values": values, "delta": delta, "known": len(known)}


def compute(df: pd.DataFrame, title: str, unit: str = "vahid") -> dict:
    """Every number shown in the report."""
    months: List[str] = list(df.attrs["cur"])
    cur = df[df["per"] == "cur"]
    own_cur = cur[cur["grp"] == "own"]
    # "now vs a year earlier" only counts the months that exist on both sides, so that
    # six months are never compared with four
    have = set(df["m"])
    pairs = [(c, p) for c, p in zip(months, df.attrs["prev"]) if c in have and p in have]
    has_prev = bool(pairs)
    if has_prev:
        cmp = df[df["m"].isin({m for pair in pairs for m in pair})]
    else:
        cmp = cur
    own = cmp[cmp["grp"] == "own"]
    data: dict = {
        "compared": [c for c, _p in pairs],
        "dropped": [c for c in months if c not in {x for x, _p in pairs}],
        "title": title, "unit": unit, "end": months[-1], "months": months,
        "labels": [MONTHS_AZ[int(m[5:7]) - 1] for m in months],
        "prev_range": f"{df.attrs['prev'][0]} – {df.attrs['prev'][-1]}",
        "cur_range": f"{months[0]} – {months[-1]}",
        "missing_months": [m for m in months if m not in set(cur["m"])],
        "has_prev": has_prev,
    }
    data["total"] = _two(cmp, has_prev)
    data["sku_count"] = int(cur.loc[cur["vol"] > 0, "sku"].nunique())

    # ---- channels
    channels = sorted(_by(cmp, "channel", has_prev), key=lambda r: -r["tot_cur"])
    for row in channels:
        row["monthly"] = _mshare(cur[cur["channel"] == row["name"]], months)
    data["channels"] = [r for r in channels if r["tot_cur"] > 0][:3]

    # ---- sub-categories: the largest ones where we sell (or sold) something
    subs = [r for r in _by(cmp, "subcat", has_prev) if r["tot_cur"] > 0]
    subs.sort(key=lambda r: (-max(r["own_cur"], r["own_prev"]), -r["tot_cur"]))
    data["subcat_total"] = len(subs)
    subs = subs[:N_SUB]
    data["subcats"] = subs

    # ---- networks
    rets = [r for r in _by(cmp, "retailer", has_prev) if r["tot_cur"] > 0 and r["name"] != "(boş)"]
    rets.sort(key=lambda r: -r["tot_cur"])
    data["retailers"] = rets[:10]
    top_rets = [r["name"] for r in rets[:N_RET]]

    # ---- our SKUs by network
    sr = _cp(own.groupby(["sku", "retailer", "per"])["vol"].sum())
    if not has_prev:
        sr = sr.iloc[0:0]
    lost = sr[sr["d"] < 0].sort_values("d").head(10)
    gained = sr[sr["d"] > 0].sort_values("d", ascending=False).head(10)
    data["top_lost"] = [{"sku": s, "retailer": r, "d": float(d)} for (s, r), d in lost["d"].items()]
    data["top_gained"] = [{"sku": s, "retailer": r, "d": float(d)} for (s, r), d in gained["d"].items()]

    # ---- the two networks where we lost the most volume
    pl = cmp[cmp["grp"] == "pl"]
    focus = sorted([r for r in rets if r["dvol"] < 0], key=lambda r: r["dvol"])[:2]
    pages = []
    for row in focus:
        name = row["name"]
        if name in sr.index.get_level_values("retailer"):
            here = sr.xs(name, level="retailer")
        else:
            here = pd.DataFrame({"cur": [], "prev": [], "d": []})
        monthly = (own_cur[own_cur["retailer"] == name].groupby(["sku", "m"])["vol"].sum()
                   .unstack("m", fill_value=0.0).reindex(columns=months, fill_value=0.0))
        lost_r = []
        for sku, d in here[here["d"] < 0].sort_values("d").head(5)["d"].items():
            series = monthly.loc[sku].tolist() if sku in monthly.index else [0.0] * len(months)
            lost_r.append({"sku": sku, "d": float(d), "label": _label(series)})
        gained_r = [{"sku": sku, "d": float(d)}
                    for sku, d in here[here["d"] > 0].sort_values("d", ascending=False).head(5)["d"].items()]
        pl_here = pl[pl["retailer"] == name]
        pl_up = []
        if len(pl_here):
            t = _cp(pl_here.groupby(["sku", "per"])["vol"].sum())
            pl_up = [{"sku": sku, "d": float(d)}
                     for sku, d in t[t["d"] > 0].sort_values("d", ascending=False).head(3)["d"].items()]
        pages.append({"name": name, "kpi": row, "lost": lost_r, "gained": gained_r, "pl_up": pl_up})
    data["focus"] = pages

    # ---- gaps: growing segment (sub-category x pack size) where our share is under 10%
    seg = _cp(cmp.groupby(["subcat", "weight", "per"])["vol"].sum())
    seg_own = own[own["per"] == "cur"].groupby(["subcat", "weight"])["vol"].sum()
    seg["own"] = seg_own.reindex(seg.index).fillna(0.0)
    market_cur = data["total"]["tot_cur"] or 1.0
    gaps = seg[(seg["prev"] > 0) & (seg["cur"] > seg["prev"] * 1.05) & (seg["cur"] >= market_cur * 0.003)
               & (seg["own"] < seg["cur"] * 0.10)].sort_values("cur", ascending=False).head(4)
    data["gaps"] = [{"name": f"{cut(s, 22)} · {w}" if str(w) else str(s), "vol": float(r["cur"]),
                     "growth": _pct(r["cur"] - r["prev"], r["prev"]), "share": _pct(r["own"], r["cur"])}
                    for (s, w), r in gaps.iterrows()]

    # ---- wins that could be repeated elsewhere (upper bound)
    market_rs = cur.groupby(["retailer", "subcat"])["vol"].sum()
    sku_r = own_cur.groupby(["sku", "retailer"])["vol"].sum()
    sku_sub = own_cur.groupby("sku")["subcat"].first()
    transfer = []
    for (sku, src), d in gained["d"].head(3).items():
        sub = sku_sub.get(sku)
        if sub is None:
            continue
        base = float(market_rs.get((src, sub), 0.0))
        if base <= 0:
            continue
        src_share = float(sku_r.get((sku, src), 0.0)) / base
        for target in [r["name"] for r in rets[:10]]:
            if target == src:
                continue
            room = float(market_rs.get((target, sub), 0.0))
            now = float(sku_r.get((sku, target), 0.0))
            if room <= 0 or now / room >= src_share * 0.5:
                continue
            potential = src_share * room - now
            if potential > 0:
                transfer.append({"sku": sku, "retailer": target, "vol": potential})
    transfer.sort(key=lambda r: -r["vol"])
    data["transfer"] = transfer[:4]

    # ---- early warning: three month-on-month drops in a row
    sku_m = (own_cur.groupby(["sku", "m"])["vol"].sum().unstack("m", fill_value=0.0)
             .reindex(columns=months, fill_value=0.0))
    floor = float(own_cur["vol"].sum()) / len(months) * 0.01
    warn = []
    for sku, r in sku_m.iterrows():
        a, b, c, d = (float(r[m]) for m in months[-4:])
        if a > b > c > d and a >= floor and a > 0:
            warn.append({"sku": sku, "from": a, "to": d, "pct": _pct(d - a, a)})
    warn.sort(key=lambda r: r["pct"])
    data["warnings"] = warn[:4]

    # ---- concentration and price
    own_total = float(own_cur["vol"].sum()) or 1.0
    by_sku = own_cur.groupby("sku")["vol"].sum().sort_values(ascending=False)
    by_ret = own_cur.groupby("retailer")["vol"].sum().sort_values(ascending=False)
    prev = df[df["per"] == "prev"]
    data["risk"] = {
        "top5_share": _pct(float(by_sku.head(5).sum()), own_total),
        "top2_share": _pct(float(by_ret.head(2).sum()), own_total),
        "top2_names": [str(x) for x in by_ret.head(2).index],
        "price_own": _price(own_cur), "price_pl": _price(cur[cur["grp"] == "pl"]), "price_all": _price(cur),
        "price_own_prev": _price(prev[prev["grp"] == "own"]), "price_pl_prev": _price(prev[prev["grp"] == "pl"]),
    }

    # ---- six-month trend
    g = cur.groupby(["m", "cls"])["vol"].sum()
    trend = []
    for m in months:
        parts_ = {k: float(g.get((m, k), 0.0)) for k in ("own", "azpl", "rpl", "rival")}
        tot = sum(parts_.values())
        trend.append({"m": m, "tot": tot, "own": parts_["own"],
                      "brand": _pct(parts_["own"], tot), "azersun": _pct(parts_["own"] + parts_["azpl"], tot),
                      "rival_pl": _pct(parts_["rpl"], tot)})
    data["trend"] = trend
    data["has_azpl"] = bool((cur["cls"] == "azpl").any())

    data["trend_channels"] = [_trend_row(r["name"], cur[cur["channel"] == r["name"]], months)
                              for r in data["channels"]]
    data["trend_subcats"] = [_trend_row(r["name"], cur[cur["subcat"] == r["name"]], months) for r in subs]
    data["trend_retailers"] = [_trend_row(n, cur[cur["retailer"] == n], months) for n in top_rets]
    movers = [r for r in data["trend_channels"] + data["trend_subcats"] + data["trend_retailers"]
              if not _nan(r["delta"])]
    movers.sort(key=lambda r: -abs(r["delta"]))
    data["movers"] = [{"name": r["name"], "delta": r["delta"]} for r in movers[:3]]

    # ---- network x sub-category
    first, last = months[0], months[-1]
    cell = cur[cur["m"].isin([first, last])].groupby(["retailer", "subcat", "m", "grp"])["vol"].sum()
    market_last = float(cur.loc[cur["m"] == last, "vol"].sum()) or 1.0
    heat = []
    for rname in top_rets:
        row = []
        for s in subs:
            def part(m: str, grp: Optional[str] = None) -> float:
                if grp:
                    return float(cell.get((rname, s["name"], m, grp), 0.0))
                return float(sum(cell.get((rname, s["name"], m, k), 0.0) for k in ("own", "pl", "rival")))
            share_first, share_last = _pct(part(first, "own"), part(first)), _pct(part(last, "own"), part(last))
            sized = part(first) > 0 and part(last) >= market_last * 0.002
            delta = share_last - share_first if not _nan(share_first) and not _nan(share_last) else float("nan")
            row.append({"delta": delta, "share": share_last, "sized": bool(sized)})
        heat.append({"name": rname, "cells": row})
    data["heat"] = heat
    data["heat_cols"] = [s["name"] for s in subs]
    flat = [(h["name"], data["heat_cols"][i], c["delta"]) for h in heat for i, c in enumerate(h["cells"])
            if c["sized"] and not _nan(c["delta"])]
    data["heat_best"] = max(flat, key=lambda t: t[2]) if flat else None
    data["heat_worst"] = min(flat, key=lambda t: t[2]) if flat else None
    return data


# --------------------------------------------------------------------------
# text formats
# --------------------------------------------------------------------------
def n0(x: float) -> str:
    if _nan(x):
        return "–"
    return f"{x:,.0f}".replace(",", " ").replace("-", "−")


def sg(x: float) -> str:
    if _nan(x):
        return "–"
    body = f"{abs(x):,.0f}".replace(",", " ")
    return ("+" if x > 0 else "−" if x < 0 else "") + body


def p1(x: float) -> str:
    return "–" if _nan(x) else f"{x:.1f}%"


def pp(x: float) -> str:
    if _nan(x):
        return "–"
    x = round(float(x), 1) + 0.0          # so that −0.04 prints as 0.0, not −0.0
    return ("+" if x > 0 else "−" if x < 0 else "") + f"{abs(x):.1f}"


def sp(x: float) -> str:
    """Signed percent, one decimal."""
    return "–" if _nan(x) else pp(x) + "%"


def tone(x: float) -> str:
    if _nan(x) or abs(x) < 0.05:
        return INK
    return GREEN if x > 0 else RED


def cut(text: str, n: int) -> str:
    text = " ".join(str(text).split())
    return text if len(text) <= n else text[:n].rstrip()


def to_text(data: dict) -> str:
    """The report's numbers as plain text (for checking, and as input for the commentary)."""
    t = data["total"]
    L = [f"{data['title']} | son ay {data['end']} | cari dövr {data['cur_range']} | müqayisə dövrü {data['prev_range']}",
         f"Həcm vahidi: {data['unit']}. Pay = Azersun brendlərinin həcmi / bazar həcmi. PL = private label.",
         f"ÜMUMİ: payımız {p1(t['share_cur'])} ({pp(t['dpp'])} pp, əvvəl {p1(t['share_prev'])}); bazar böyüməsi {sp(t['growth'])}; "
         f"bizim həcm {sp(t['own_growth'])} ({sg(t['dvol'])}); PL payı {p1(t['pl_cur'])} ({pp(t['dpl'])} pp); "
         f"bazar həcmi {n0(t['tot_cur'])}; bizim həcm {n0(t['own_cur'])}; SKU sayı {data['sku_count']}"]
    if not data["has_prev"]:
        L.append("DİQQƏT: keçən ilin eyni dövrü faylda yoxdur, müqayisə rəqəmləri boşdur.")
    elif data["dropped"]:
        L.append("DİQQƏT: bu aylar müqayisəyə daxil deyil (özü və ya keçən ilki qarşılığı faylda yoxdur): "
                 + ", ".join(data["dropped"]))

    def block(name: str, rows: List[dict]) -> None:
        L.append("")
        L.append(name + " (cari 6 ay vs keçən ilin eyni dövrü)")
        for r in rows:
            L.append(f"  {r['name']}: pay {p1(r['share_prev'])} → {p1(r['share_cur'])} ({pp(r['dpp'])} pp); "
                     f"bizim həcm {sg(r['dvol'])}; bazar {sp(r['growth'])}; PL payı {p1(r['pl_cur'])} ({pp(r['dpl'])} pp); "
                     f"bazar həcmi {n0(r['tot_cur'])}")

    block("KANAL", data["channels"])
    block("ALT KATEQORİYA", data["subcats"])
    block("ŞƏBƏKƏ", data["retailers"])
    for f in data["focus"]:
        L.append("")
        L.append(f"ŞƏBƏKƏ DETALI {f['name']}: həcm {sg(f['kpi']['dvol'])}")
        L.append("  itirilən SKU: " + "; ".join(f"{x['sku']} {sg(x['d'])} [{x['label']}]" for x in f["lost"]))
        L.append("  qazanılan SKU: " + "; ".join(f"{x['sku']} {sg(x['d'])}" for x in f["gained"]))
        L.append("  artan PL: " + "; ".join(f"{x['sku']} {sg(x['d'])}" for x in f["pl_up"]))
    L.append("")
    L.append("TOP İTKİ (SKU × şəbəkə): " + "; ".join(f"{x['sku']} @ {x['retailer']} {sg(x['d'])}" for x in data["top_lost"]))
    L.append("TOP QAZANC (SKU × şəbəkə): " + "; ".join(f"{x['sku']} @ {x['retailer']} {sg(x['d'])}" for x in data["top_gained"]))
    L.append("BOŞLUQLAR (bazar böyüyür, payımız <10%): "
             + "; ".join(f"{x['name']} bazar {n0(x['vol'])} ({sp(x['growth'])}), pay {p1(x['share'])}" for x in data["gaps"]))
    L.append("KÖÇÜRÜLƏ BİLƏN UĞURLAR (yuxarı hədd): "
             + "; ".join(f"{x['sku']} → {x['retailer']} {n0(x['vol'])}" for x in data["transfer"]))
    L.append("3 AY ARDICIL ENİŞ: "
             + "; ".join(f"{x['sku']} {n0(x['from'])} → {n0(x['to'])} ({sp(x['pct'])})" for x in data["warnings"]))
    r = data["risk"]

    def pr(v: float) -> str:
        return "–" if _nan(v) else f"{v:.3f}"

    L.append(f"RİSK: həcmin {p1(r['top5_share'])} top 5 SKU-dan, {p1(r['top2_share'])} {' və '.join(r['top2_names'])} şəbəkələrindən. "
             f"Qiymət: biz {pr(r['price_own'])}, PL {pr(r['price_pl'])}, bazar {pr(r['price_all'])}; "
             f"keçən il biz {pr(r['price_own_prev'])}, PL {pr(r['price_pl_prev'])}")
    L.append("")
    L.append("AYLIQ (" + ", ".join(data["months"]) + ")")
    L.append("  brend payı: " + " ".join(p1(x["brand"]) for x in data["trend"]))
    L.append("  Azersun cəmi (öz PL daxil): " + " ".join(p1(x["azersun"]) for x in data["trend"]))
    L.append("  rəqib PL: " + " ".join(p1(x["rival_pl"]) for x in data["trend"]))
    L.append("  bizim həcm: " + " ".join(n0(x["own"]) for x in data["trend"]))
    L.append("  bazar həcmi: " + " ".join(n0(x["tot"]) for x in data["trend"]))
    for name, key in (("KANAL", "trend_channels"), ("ALT KATEQORİYA", "trend_subcats"), ("ŞƏBƏKƏ", "trend_retailers")):
        for r in data[key]:
            L.append(f"  {name} {r['name']}: " + " ".join(p1(v) for v in r["values"]) + f" (dəyişim {pp(r['delta'])} pp)")
    L.append("")
    L.append("ŞƏBƏKƏ × ALT KATEQORİYA (6 ayda pay dəyişimi pp / cari pay)")
    for h in data["heat"]:
        L.append(f"  {h['name']}: " + "; ".join(f"{data['heat_cols'][i]} {pp(c['delta'])}/{p1(c['share'])}"
                                                 for i, c in enumerate(h["cells"]) if c["sized"]))
    return "\n".join(L)


# --------------------------------------------------------------------------
# drawing
# --------------------------------------------------------------------------
class Page:
    """A 16:9 page. Coordinates are fractions of the page, y measured from the top."""

    def __init__(self, bg: str = "white"):
        self.fig = Figure(figsize=(PAGE_W, PAGE_H))
        FigureCanvasAgg(self.fig)
        self.fig.patch.set_facecolor(bg)
        self.ax = self.fig.add_axes([0, 0, 1, 1])
        self.ax.set_xlim(0, 1)
        self.ax.set_ylim(1, 0)
        self.ax.axis("off")

    def text(self, x, y, s, size=11, color=INK, weight="normal", family=SANS, ha="left", va="top",
             style="normal", spacing=1.35):
        self.ax.text(x, y, s, fontsize=size, color=color, fontweight=weight, fontfamily=family,
                     ha=ha, va=va, fontstyle=style, linespacing=spacing)

    def box(self, x, y, w, h, fc, ec="none", r=0.008, lw=0.8):
        self.ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0,rounding_size={r}",
                                         mutation_aspect=PAGE_W / PAGE_H, fc=fc, ec=ec, lw=lw))

    def rect(self, x, y, w, h, fc, ec="none", lw=0.8):
        self.ax.add_patch(Rectangle((x, y), w, h, fc=fc, ec=ec, lw=lw))

    def hline(self, x0, x1, y, color=LINE, lw=0.8):
        self.ax.plot([x0, x1], [y, y], color=color, lw=lw, solid_capstyle="butt")

    def axes(self, x, y, w, h):
        return self.fig.add_axes([x, 1 - y - h, w, h])

    def head(self, title: str, subtitle: str) -> None:
        self.text(0.056, 0.055, title, size=30, weight="bold", family=SERIF)
        self.text(0.057, 0.148, subtitle, size=12.5, color=MUTED)

    def label(self, x, y, s, color=MUTED) -> None:
        self.text(x, y, s, size=10, color=color, weight="bold")

    def rows(self, x, y, w, rows: List[List[tuple]], row_h=0.0615, size=10.5) -> float:
        """Bordered table with alternating rows. A cell is (offset from x, text, ha, color, weight).
        A negative offset counts from the right edge. Returns the y under the table."""
        for i, cells in enumerate(rows):
            top = y + i * row_h
            self.rect(x, top, w, row_h, CARD if i % 2 == 0 else "white", ec=INK, lw=0.9)
            for off, s, ha, color, weight in cells:
                cx = x + off if off >= 0 else x + w + off
                self.text(cx, top + row_h / 2, s, size=size, color=color, weight=weight, ha=ha, va="center")
        return y + len(rows) * row_h


def _style_axis(ax, percent: bool = False) -> None:
    for side in ("top", "right", "left"):
        ax.spines[side].set_visible(False)
    ax.spines["bottom"].set_color(MUTED)
    ax.tick_params(axis="x", colors=MUTED, labelsize=10, length=3)
    ax.tick_params(axis="y", colors=MUTED, labelsize=10, length=0)
    if percent:
        ax.yaxis.set_major_formatter(lambda v, _pos: f"{v:.0f}%")


def _line_chart(pg: Page, x, y, w, h, labels: List[str], series: List[tuple], percent: bool = True) -> None:
    ax = pg.axes(x, y, w, h)
    known = [v for _n, _c, vals in series for v in vals if not _nan(v)]
    lo, hi = (min(known), max(known)) if known else (0.0, 1.0)
    pad = max((hi - lo) * 0.25, 2.0)
    ax.set_ylim(math.floor(lo - pad), math.ceil(hi + pad))
    xs = list(range(len(labels)))
    for k, (name, color, vals) in enumerate(series):
        ys = [float("nan") if _nan(v) else v for v in vals]
        ax.plot(xs, ys, color=color, lw=3, marker="o", ms=6.5, label=name, zorder=3)
        above = k % 2 == 0                # neighbouring lines put their labels on opposite sides
        for xi, v in zip(xs, ys):
            if not _nan(v):
                ax.annotate(f"{v:.1f}", (xi, v), xytext=(0, 9 if above else -9), textcoords="offset points",
                            ha="center", va="bottom" if above else "top", fontsize=8.5, color=INK,
                            fontfamily=SANS)
    ax.set_xticks(xs)
    ax.set_xticklabels(labels, fontfamily=SANS)
    ax.set_xlim(-0.5, len(labels) - 0.5)
    ax.grid(axis="y", color=LINE, lw=0.8)
    ax.set_axisbelow(True)
    _style_axis(ax, percent=percent)
    if series:
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.09), ncol=len(series), frameon=False,
                  prop={"family": SANS, "size": 10})


def _bar_chart(pg: Page, x, y, w, h, names: List[str], values: List[float], fmt: Callable[[float], str]) -> None:
    """Horizontal bars, first name at the bottom."""
    ax = pg.axes(x, y, w, h)
    vals = [0.0 if _nan(v) else float(v) for v in values]
    ys = list(range(len(names)))
    ax.barh(ys, vals, color=[GREEN if v >= 0 else RED for v in vals], height=0.72, zorder=3)
    span = max([abs(v) for v in vals] + [1e-9])
    lo, hi = min(vals + [0.0]), max(vals + [0.0])
    ax.set_xlim(lo - span * 0.38, hi + span * 0.38)
    for yi, v, raw in zip(ys, vals, values):
        if _nan(raw):
            continue
        ax.annotate(fmt(v), (v, yi), xytext=(6 if v >= 0 else -6, 0), textcoords="offset points",
                    ha="left" if v >= 0 else "right", va="center", fontsize=10, color=INK, fontfamily=SANS)
    ax.set_yticks(ys)
    ax.set_yticklabels([cut(n, 21) for n in names], fontfamily=SANS)
    ax.tick_params(axis="y", labelcolor=INK)
    ax.axvline(0, color=MUTED, lw=1.0, zorder=4)
    ax.grid(axis="x", color=LINE, lw=0.8)
    ax.set_axisbelow(True)
    _style_axis(ax)
    ax.spines["bottom"].set_visible(True)


def _cover(d: dict) -> Page:
    pg = Page(NAVY)
    t = d["total"]
    pg.box(0.067, 0.18, 0.24, 0.056, RED, r=0.012)
    pg.text(0.187, 0.208, f"{d['title']} · {d['end']}", size=10.5, color="white", weight="bold", ha="center", va="center")
    pg.text(0.075, 0.285, "Bazar payı — aylıq analiz", size=40, color="white", weight="bold", family=SERIF)
    pg.text(0.075, 0.405, "Şəbəkə, kanal, format və SKU səviyyəsində · son 6 ayın müqayisəsi", size=14, color="#c5ced6")
    tiles = [
        (p1(t["share_cur"]), f"payımız ({pp(t['dpp'])} pp)"),
        (sp(t["growth"]), "bazar böyüməsi"),
        (sp(t["own_growth"]), "bizim həcm"),
        (p1(t["pl_cur"]), f"PL payı ({pp(t['dpl'])} pp)"),
    ]
    for i, (big, small) in enumerate(tiles):
        x = 0.067 + i * 0.2215
        pg.text(x, 0.60, big, size=32, color="white", weight="bold", family=SERIF)
        pg.text(x, 0.70, small, size=11, color="#9aa7b3")
    foot = f"Son 6 ay kateqoriya həcmi {n0(t['tot_cur'])} {d['unit']} · {d['sku_count']} SKU · müqayisə: {d['prev_range']}"
    if not d["has_prev"]:
        foot += " · keçən ilin eyni dövrü faylda yoxdur, müqayisə rəqəmləri boşdur"
    elif d["dropped"]:
        foot += " · müqayisəyə daxil deyil: " + ", ".join(d["dropped"])
    pg.text(0.075, 0.905, foot, size=9.5, color="#8794a1")
    return pg


def _channels(d: dict) -> Page:
    pg = Page()
    pg.head("Kanal", "Aylıq bazar payı və son 6 ayın dəyişimi")
    rows = d["channels"]
    palette = [BLUE, RED, TEAL]
    _line_chart(pg, 0.075, 0.215, 0.56, 0.53, d["labels"],
                [(r["name"], palette[i % 3], r["monthly"]) for i, r in enumerate(rows)])
    cards = sorted(rows, key=lambda r: -(r["dpp"] if not _nan(r["dpp"]) else -1e9))
    gap = 0.025
    height = min(0.295, (0.66 - gap * (len(cards) - 1)) / max(len(cards), 1))
    for i, r in enumerate(cards):
        y = 0.205 + i * (height + gap)
        pg.box(0.67, y, 0.28, height, CARD, ec=LINE)
        tight = height < 0.25             # three cards: less air between the lines
        pg.label(0.695, y + (0.022 if tight else 0.035), r["name"], color=tone(r["dpp"]))
        pg.text(0.695, y + (0.052 if tight else 0.075), f"{p1(r['share_prev'])} → {p1(r['share_cur'])}",
                size=20, weight="bold", family=SERIF)
        pg.text(0.695, y + height - (0.085 if tight else 0.105), f"Δ {pp(r['dpp'])} pp · həcm {sg(r['dvol'])}", size=11.5)
        pg.text(0.695, y + height - (0.048 if tight else 0.068), f"Bazar {sp(r['growth'])} · PL {pp(r['dpl'])} pp", size=11.5)
    return pg


def _subcats(d: dict) -> Page:
    pg = Page()
    note = "" if d["subcat_total"] <= N_SUB else f" · ən böyük {N_SUB} alt kateqoriya"
    pg.head("Alt kateqoriya", "Pay dəyişimi (pp) və bazar böyüməsi, son 6 ay vs keçən ilin eyni dövrü" + note)
    rows = sorted(d["subcats"], key=lambda r: (r["dpp"] if not _nan(r["dpp"]) else 0.0))
    _bar_chart(pg, 0.17, 0.215, 0.40, 0.63, [r["name"] for r in rows], [r["dpp"] for r in rows],
               lambda v: f"{v:.1f} pp")
    pg.label(0.60, 0.215, "Bazar böyüməsi vs bizim həcm")
    step = min(0.097, 0.62 / max(len(rows), 1))
    for i, r in enumerate(rows):
        y = 0.268 + i * step
        pg.text(0.60, y, cut(r["name"], 34), size=11, weight="bold")
        pg.text(0.60, y + 0.04, f"bazar {sp(r['growth'])}", size=9.5, color=MUTED)
        pg.text(0.945, y + 0.018, sg(r["dvol"]), size=11.5, weight="bold", color=tone(r["dvol"]), ha="right")
        pg.hline(0.60, 0.945, y + step - 0.022)
    return pg


def _retailers(d: dict) -> Page:
    pg = Page()
    pg.head("Şəbəkə xəritəsi", f"Həcm dəyişimi ({d['unit']}) və pay dəyişimi (pp)")
    rows = sorted(d["retailers"], key=lambda r: r["dvol"])
    _bar_chart(pg, 0.14, 0.215, 0.43, 0.64, [r["name"] for r in rows], [r["dvol"] for r in rows],
               lambda v: f"{v:,.0f}")
    pg.label(0.62, 0.215, "Pay dəyişimi (pp)")
    ranked = sorted(d["retailers"], key=lambda r: -(r["dpp"] if not _nan(r["dpp"]) else -1e9))
    step = min(0.076, 0.64 / max(len(ranked), 1))
    for i, r in enumerate(ranked):
        y = 0.262 + i * step
        mid = y + step / 2 - 0.012
        pg.text(0.62, mid, cut(r["name"], 16), size=11, weight="bold", va="center")
        pg.text(0.775, mid, f"{pp(r['share_prev']).lstrip('+')} → {pp(r['share_cur']).lstrip('+')}", size=10,
                color=MUTED, va="center")
        pg.text(0.95, mid, pp(r["dpp"]), size=11.5, weight="bold", color=tone(r["dpp"]), ha="right", va="center")
        pg.hline(0.62, 0.95, y + step - 0.012)
    return pg


def _focus(d: dict, f: dict) -> Page:
    pg = Page()
    k = f["kpi"]
    pg.head(f["name"], "İtki mənbələri")
    pg.box(0.048, 0.19, 0.282, 0.126, RED)
    pg.text(0.067, 0.212, sg(k["dvol"]), size=22, color="white", weight="bold", family=SERIF)
    pg.text(0.067, 0.272, f"həcm dəyişimi ({d['unit']})", size=10.5, color="white")
    pg.box(0.348, 0.19, 0.282, 0.126, CARD)
    pg.text(0.367, 0.212, f"{p1(k['share_prev'])} → {p1(k['share_cur'])}", size=22, weight="bold", family=SERIF)
    pg.text(0.367, 0.272, f"payımız ({pp(k['dpp'])} pp)", size=10.5, color=MUTED)
    pg.box(0.648, 0.19, 0.282, 0.126, CARD)
    pg.text(0.667, 0.212, p1(k["pl_cur"]), size=22, weight="bold", family=SERIF)
    pg.text(0.667, 0.272, f"PL payı ({pp(k['dpl'])} pp)", size=10.5, color=MUTED)

    pg.label(0.048, 0.36, "İTİRDİYİMİZ SKU-LAR", color=RED)
    pg.rows(0.048, 0.398, 0.443, [[(0.009, cut(x["sku"], 29), "left", INK, "normal"),
                                   (0.248, x["label"], "left", MUTED, "normal"),
                                   (-0.009, sg(x["d"]), "right", RED, "bold")] for x in f["lost"]])
    pg.label(0.517, 0.36, "QAZANDIĞIMIZ SKU-LAR", color=GREEN)
    pg.rows(0.517, 0.398, 0.431, [[(0.009, cut(x["sku"], 40), "left", INK, "normal"),
                                   (-0.009, sg(x["d"]), "right", GREEN, "bold")] for x in f["gained"]])
    pg.box(0.048, 0.745, 0.90, 0.108, NAVY)
    if f["pl_up"]:
        line = "PL artan: " + " · ".join(f"{cut(x['sku'], 34)} {sg(x['d'])}" for x in f["pl_up"])
    else:
        line = "Bu şəbəkədə həcmi artan PL məhsulu yoxdur."
    pg.text(0.075, 0.799, "\n".join(textwrap.wrap(line, 118)), size=11, color="white", va="center")
    return pg


def _top10(d: dict) -> Page:
    pg = Page()
    pg.head("Top 10 — SKU × şəbəkə", "Həcm dəyişimi, son 6 ay vs keçən il")
    pg.label(0.048, 0.213, "İTİRDİYİMİZ", color=RED)
    pg.rows(0.048, 0.252, 0.455, [[(0.009, cut(x["sku"], 30), "left", INK, "normal"),
                                   (0.26, cut(x["retailer"], 14), "left", MUTED, "normal"),
                                   (-0.009, sg(x["d"]), "right", RED, "bold")] for x in d["top_lost"]])
    pg.label(0.52, 0.213, "QAZANDIĞIMIZ", color=GREEN)
    pg.rows(0.52, 0.252, 0.43, [[(0.009, cut(x["sku"], 28), "left", INK, "normal"),
                                 (0.235, cut(x["retailer"], 14), "left", MUTED, "normal"),
                                 (-0.009, sg(x["d"]), "right", GREEN, "bold")] for x in d["top_gained"]])
    return pg


def _signals(d: dict) -> Page:
    pg = Page()
    pg.head("Aksiyon siqnalları", "Boşluqlar, köçürülə bilən uğurlar və erkən xəbərdarlıqlar")
    empty = [[(0.009, "Bu dövrdə uyğun sətir yoxdur", "left", MUTED, "normal")]]
    pg.label(0.048, 0.205, "BOŞLUQ — BAZAR BÖYÜYÜR, PAYIMIZ <10%", color=RED)
    pg.rows(0.048, 0.243, 0.455, [[(0.009, cut(x["name"], 30), "left", INK, "normal"),
                                   (0.26, f"{n0(x['vol'])} · {sg(round(x['growth']))}%", "left", MUTED, "normal"),
                                   (-0.009, p1(x["share"]), "right", INK, "bold")] for x in d["gaps"]] or empty)
    pg.label(0.048, 0.53, "ERKƏN XƏBƏRDARLIQ — 3 AY ARDICIL ENİŞ", color=RED)
    pg.rows(0.048, 0.568, 0.455, [[(0.009, cut(x["sku"], 30), "left", INK, "normal"),
                                   (0.26, f"{n0(x['from'])} → {n0(x['to'])}", "left", MUTED, "normal"),
                                   (-0.009, f"{x['pct']:.0f}%".replace("-", "−"), "right", RED, "bold")]
                                  for x in d["warnings"]] or empty)
    pg.label(0.52, 0.205, "KÖÇÜRÜLƏ BİLƏN UĞURLAR (yuxarı hədd)", color=GREEN)
    pg.rows(0.52, 0.243, 0.43, [[(0.009, f"{cut(x['sku'], 26)}  → {cut(x['retailer'], 12)}", "left", INK, "normal"),
                                 (-0.009, n0(x["vol"]), "right", GREEN, "bold")] for x in d["transfer"]] or empty)
    r = d["risk"]
    pg.box(0.52, 0.52, 0.43, 0.305, CARD, ec=LINE)
    pg.label(0.545, 0.55, "Risk profili")
    para = (f"Həcmimizin {r['top5_share']:.0f}%-i top 5 SKU-dan, {r['top2_share']:.0f}%-i "
            f"{' və '.join(r['top2_names'])} şəbəkələrindən gəlir.")
    pg.text(0.545, 0.60, "\n".join(textwrap.wrap(para, 48)), size=12, spacing=1.45)

    def price(v: float) -> str:
        return "–" if _nan(v) else f"{v:.3f}"

    pg.text(0.545, 0.725, f"Qiymət ({d['unit']}): biz {price(r['price_own'])} · PL {price(r['price_pl'])} · bazar {price(r['price_all'])}",
            size=11.5)
    pg.text(0.545, 0.763, f"Keçən il: biz {price(r['price_own_prev'])} · PL {price(r['price_pl_prev'])}", size=11.5)
    pg.text(0.048, 0.895, 'Qeyd: "delistinq", "rəf-icra riski" kimi xarakteristikalar rəqəm profilindən çıxarılan ehtimallardır — '
            "kommersiya tərəfdən təsdiq tələb edir.", size=10, color=MUTED, style="italic")
    return pg


def _trend(d: dict) -> Page:
    pg = Page()
    tr = d["trend"]
    pg.head("Son 6 ayın tendensiyası", " → ".join(d["labels"]) + " · pay, həcm faizi")
    series = [("Azersun brend", NAVY, [x["brand"] for x in tr])]
    if d["has_azpl"]:
        series.append(("Azersun cəmi (öz PL daxil)", TEAL, [x["azersun"] for x in tr]))
    series.append(("Rəqib private label", RED, [x["rival_pl"] for x in tr]))
    pg.text(0.34, 0.215, "Pay dinamikası (%)", size=11.5, color=MUTED, ha="center")
    _line_chart(pg, 0.08, 0.255, 0.52, 0.50, d["labels"], series, percent=False)

    brand = [x["brand"] for x in tr]
    known = [(v, i) for i, v in enumerate(brand) if not _nan(v)]
    pg.box(0.63, 0.20, 0.32, 0.30, CARD, ec=LINE)
    pg.label(0.655, 0.232, "6 aylıq istiqamət")
    if len(known) >= 2:
        first, last = known[0][0], known[-1][0]
        step = last - known[-2][0]
        hi, lo = max(known), min(known)
        pg.text(0.655, 0.275, f"{pp(last - first)} pp", size=32, weight="bold", family=SERIF, color=tone(last - first))
        para = (f"Brend payı {p1(first)} → {p1(last)}. Son ay {pp(step)} pp. Dövr içində "
                f"{MONTHS_AZ_LONG[int(d['months'][hi[1]][5:7]) - 1]} piki ({p1(hi[0])}) və "
                f"{MONTHS_AZ_LONG[int(d['months'][lo[1]][5:7]) - 1]} dibi ({p1(lo[0])}) arasında dalğalanma var.")
        pg.text(0.655, 0.385, "\n".join(textwrap.wrap(para, 46)), size=10, spacing=1.45)
    pg.box(0.63, 0.525, 0.32, 0.335, CARD, ec=LINE)
    pg.label(0.655, 0.553, f"Həcm (aylıq, {d['unit']})")
    for i, x in enumerate(tr):
        y = 0.60 + i * 0.042
        pg.text(0.655, y, d["labels"][i], size=10.5)
        pg.text(0.835, y, n0(x["own"]), size=10.5, weight="bold", ha="right")
        pg.text(0.935, y + 0.003, f"bazar {n0(x['tot'])}", size=8.5, color=MUTED, ha="right")
    return pg


def _trend_tables(d: dict) -> Page:
    pg = Page()
    pg.head("Tendensiya — hara baxmaq lazımdır", "Brend payı (%), " + " · ".join(d["labels"]))

    def rows(items: List[dict]) -> List[List[tuple]]:
        out = []
        for r in items:
            vals = "  ".join("–" if _nan(v) else f"{v:.1f}" for v in r["values"])
            if _nan(r["delta"]):
                mark, color = "–", MUTED
            elif abs(r["delta"]) < 0.05:
                mark, color = "0.0", MUTED
            else:
                mark = ("▲ " if r["delta"] >= 0 else "▼ ") + f"{abs(r['delta']):.1f}"
                color = GREEN if r["delta"] >= 0 else RED
            out.append([(0.009, cut(r["name"], 22), "left", INK, "normal"),
                        (-0.078, vals, "right", MUTED, "normal"),
                        (-0.009, mark, "right", color, "bold")])
        return out

    row_h = 0.066
    pg.label(0.048, 0.205, "KANAL")
    bottom = pg.rows(0.048, 0.243, 0.455, rows(d["trend_channels"]), row_h=row_h, size=10)
    pg.label(0.048, bottom + 0.035, "ALT KATEQORİYA")
    pg.rows(0.048, bottom + 0.073, 0.455, rows(d["trend_subcats"]), row_h=row_h, size=10)
    pg.label(0.52, 0.205, "ŞƏBƏKƏ")
    bottom = pg.rows(0.52, 0.243, 0.43, rows(d["trend_retailers"]), row_h=row_h, size=10)
    top = max(bottom + 0.05, 0.70)
    pg.box(0.52, top, 0.43, 0.165, CARD, ec=LINE)
    pg.label(0.545, top + 0.03, "6 ayda ən kəskin hərəkət")
    pg.text(0.545, top + 0.068, "\n".join(f"{cut(m['name'], 30)}: {pp(m['delta'])} pp" for m in d["movers"]),
            size=11, spacing=1.5)
    return pg


def _heat(d: dict) -> Page:
    pg = Page()
    pg.head("Şəbəkə × alt kateqoriya",
            f"Brend payının 6 aylıq dəyişimi (pp) · {d['labels'][0]} → {d['labels'][-1]} · rəqəm: cari pay %")
    cols = d["heat_cols"]
    x0, y0 = 0.19, 0.255
    cw = (0.985 - x0) / max(len(cols), 1)
    rh = min(0.097, 0.58 / max(len(d["heat"]), 1))
    for j, name in enumerate(cols):
        pg.text(x0 + j * cw + (cw - 0.006) / 2, 0.238, "\n".join(textwrap.wrap(cut(name, 26), 13)[:2]), size=8.5,
                color=MUTED, weight="bold", ha="center", va="bottom", spacing=1.15)
    for i, h in enumerate(d["heat"]):
        y = y0 + i * rh
        pg.text(0.048, y + (rh - 0.01) / 2, cut(h["name"], 14), size=10.5, weight="bold", va="center")
        for j, c in enumerate(h["cells"]):
            x = x0 + j * cw
            delta = c["delta"]
            if _nan(delta) or not c["sized"] or abs(delta) < 0.05:
                fill, ink = "#f4f5f7", MUTED
            elif abs(delta) >= 8:
                fill, ink = (GREEN if delta > 0 else RED), "white"
            elif abs(delta) >= 3:
                fill, ink = ("#bfe0d2" if delta > 0 else "#f2c9cb"), (GREEN if delta > 0 else RED)
            else:
                fill, ink = ("#e9f3ee" if delta >= 0 else "#fbeced"), (GREEN if delta >= 0 else RED)
            pg.box(x, y, cw - 0.006, rh - 0.01, fill, r=0.006)
            cx, cy = x + (cw - 0.006) / 2, y + (rh - 0.01) / 2
            pg.text(cx, cy - 0.012, pp(delta), size=12.5, color=ink, weight="bold", ha="center", va="center")
            pg.text(cx, cy + 0.022, p1(c["share"]), size=8.5, color=ink, ha="center", va="center")
    lines = []
    if d["heat_best"]:
        lines.append(f"Ən güclü irəliləyiş: {d['heat_best'][0]} · {d['heat_best'][1]} {pp(d['heat_best'][2])} pp")
    if d["heat_worst"]:
        lines.append(f"Ən sürətli eroziya: {d['heat_worst'][0]} · {d['heat_worst'][1]} {pp(d['heat_worst'][2])} pp")
    pg.text(0.048, 0.85, "\n".join(lines), size=11, spacing=1.35)
    pg.text(0.048, 0.918, "Yuxarıdakı rəqəm 6 aylıq dəyişim (pp), altdakı cari aydakı paydır. Boz xanalar şərh üçün çox kiçikdir.",
            size=9.5, color=MUTED, style="italic")
    return pg


def _commentary(d: dict, note: dict) -> Page:
    """One page of written commentary: {"headline": str, "sections": [{"title": str, "points": [str]}]}."""
    pg = Page()
    pg.head("Şərh və tövsiyələr", "Claude Opus 5.6 hesabatın rəqəmləri əsasında yazıb · qərardan əvvəl kommersiya ilə yoxlayın")
    pg.box(0.048, 0.20, 0.90, 0.10, NAVY)
    pg.text(0.07, 0.25, "\n".join(textwrap.wrap(str(note.get("headline", "")), 96)[:2]), size=12.5, color="white",
            weight="bold", va="center", spacing=1.4)
    sections = list(note.get("sections", []))[:4]
    col_w = 0.90 / 2
    slots = [(0.048, 0.335), (0.048 + col_w + 0.01, 0.335), (0.048, 0.625), (0.048 + col_w + 0.01, 0.625)]
    for (x, y), sec in zip(slots, sections):
        pg.label(x, y, str(sec.get("title", "")).replace("i", "İ").upper(), color=RED)
        lines: List[str] = []
        for point in list(sec.get("points", []))[:3]:
            wrapped = textwrap.wrap(str(point), 64)
            if not wrapped or len(lines) + len(wrapped) > 9:      # nine lines fit above the next section
                break
            lines.append("•  " + wrapped[0])
            lines.extend("    " + w for w in wrapped[1:])
        pg.text(x, y + 0.038, "\n".join(lines), size=10, spacing=1.45)
    return pg


def render(data: dict, commentary: Optional[dict] = None) -> List[Figure]:
    pages = [_cover(data), _channels(data), _subcats(data), _retailers(data)]
    pages += [_focus(data, f) for f in data["focus"]]
    pages += [_top10(data), _signals(data), _trend(data), _trend_tables(data), _heat(data)]
    if commentary:
        pages.append(_commentary(data, commentary))
    return [p.fig for p in pages]


def save_pdf(figures: List[Figure], path) -> None:
    with PdfPages(str(path)) as pdf:
        for fig in figures:
            pdf.savefig(fig, facecolor=fig.get_facecolor())


def page_png(fig: Figure, dpi: int = 100) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor=fig.get_facecolor())
    return buf.getvalue()
