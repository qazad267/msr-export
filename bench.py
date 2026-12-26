"""Timing test (open the app with ?diag=bench and pick a file).

Runs the CSV export with several column sets and the PDF report on the selected
workbook, times every phase, shows the result as text and appends it to
work/logs/bench.log.
"""
from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path

import streamlit as st

import engine

CHEAP = ["firm3", "trend", "trend2", "m2 - group", "sales_directory_nonfood"]      # few distinct values
STORE = ["store_group_name", "retailer"]                                            # one value per shop


def _pick(available: list, wanted: list) -> list:
    low = {c.lower(): c for c in available}
    return [low[w] for w in wanted if w in low]


def render(model: "engine.Model", table: str, display_name: str, months: list, work: Path, report_modules) -> None:
    logs = work / "logs"
    logs.mkdir(parents=True, exist_ok=True)
    log_file = logs / "bench.log"
    out = work / "exports" / "_bench.zip"
    box = st.empty()
    lines: list = []

    def say(text: str) -> None:
        lines.append(text)
        box.code("\n".join(lines), language=None)
        with open(log_file, "a", encoding="utf-8") as fh:
            fh.write(text + "\n")

    standard = engine.standard_columns(model, table)
    extra = engine.optional_columns(model, table)
    years = sorted({int(m[:4]) for m in months})
    size_mb = Path(model.path).stat().st_size / 1e6
    say(f"=== {datetime.now():%Y-%m-%d %H:%M:%S}  {display_name}  {size_mb:.0f} MB  "
        f"{model.row_count(table) or 0:,} sətir  aylar {months[0]}..{months[-1]}")

    t0 = time.perf_counter()
    engine.Model(model.path)
    say(f"fayl açılır (soyuq, restartdan sonra bir dəfə): {time.perf_counter() - t0:6.1f} s")

    variants = [
        ("standart sütunlar, son 2 il", standard, years[-2:]),
        ("standart sütunlar, bütün illər", standard, years),
        ("standart + yüngül əlavələr (" + ", ".join(_pick(extra, CHEAP)) + "), son 2 il",
         standard + _pick(extra, CHEAP), years[-2:]),
        ("standart + mağaza sütunları (" + ", ".join(_pick(extra, STORE)) + "), son 2 il",
         standard + _pick(extra, STORE), years[-2:]),
        (f"bütün sütunlar (standart + {len(extra)} əlavə), son 2 il", standard + extra, years[-2:]),
    ]
    say("")
    say(f"{'variant':<78} {'oxu+qrup':>9} {'yazma':>7} {'cəmi':>7} {'sətir':>11} {'zip MB':>7}")
    for label, cols, yrs in variants:
        marks = {}

        def on_progress(fraction: float, text: str, marks=marks) -> None:
            if text.startswith("CSV yazılır") and "write" not in marks:
                marks["write"] = time.perf_counter()

        start = time.perf_counter()
        try:
            res = engine.export_dax_style(model, table, list(dict.fromkeys(cols)), yrs, None, out,
                                          inner_name="bench.csv", zipped=True, progress=on_progress)
            end = time.perf_counter()
            mid = marks.get("write", end)
            zip_mb = out.stat().st_size / 1e6
            say(f"{label[:78]:<78} {mid - start:8.1f}s {end - mid:6.1f}s {end - start:6.1f}s "
                f"{res.rows_written:>11,} {zip_mb:7.1f}")
        except Exception as exc:
            say(f"{label[:78]:<78} XƏTA {type(exc).__name__}: {exc}")
        finally:
            out.unlink(missing_ok=True)

    say("")
    try:
        rep, _ai = report_modules()
        a = time.perf_counter()
        cube = rep.load_cube(model, table, months[-1])
        b = time.perf_counter()
        data = rep.compute(cube, "TEST", "kq")
        c = time.perf_counter()
        figs = rep.render(data)
        pdf = work / "exports" / "_bench.pdf"
        rep.save_pdf(figs, pdf)
        d = time.perf_counter()
        say(f"PDF hesabat (şərhsiz): oxu {b - a:.1f}s · hesab {c - b:.1f}s · çəkmə+yazma {d - c:.1f}s · "
            f"cəmi {d - a:.1f}s · {len(figs)} səhifə · {pdf.stat().st_size / 1e6:.2f} MB")
        pdf.unlink(missing_ok=True)
    except Exception as exc:
        say(f"PDF hesabat: XƏTA {type(exc).__name__}: {exc}")
    say("=== bitdi")
