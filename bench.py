"""Timing test (open the app with ?diag=bench, pick a file, press the button).

Runs the CSV export with several column sets and the PDF report on the selected
workbook, times every phase, shows the result as text and appends it to
work/logs/bench.log. Two variants are also written with the original, slower
writer and the two files are compared byte for byte (sha256 of the CSV).
"""
from __future__ import annotations

import hashlib
import time
import zipfile
from datetime import datetime
from pathlib import Path

import streamlit as st

import engine

CHEAP = ["firm3", "trend", "trend2", "m2 - group", "sales_directory_nonfood"]
STORE = ["store_group_name", "retailer"]                                            # one value per shop


def _pick(available: list, wanted: list) -> list:
    low = {c.lower(): c for c in available}
    return [low[w] for w in wanted if w in low]


def _csv_hash(zip_path: Path) -> str:
    digest = hashlib.sha256()
    with zipfile.ZipFile(zip_path) as zf, zf.open(zf.namelist()[0]) as member:
        for block in iter(lambda: member.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def render(model: "engine.Model", table: str, display_name: str, months: list, work: Path, report_modules) -> None:
    st.caption("Bu test bir neçə dəqiqə serveri məşğul edir.")
    if not st.button("Testi başlat", type="primary"):
        return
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

    # (label, columns, years, also run the original writer and compare the files)
    variants = [
        ("standart sütunlar, son 2 il", standard, years[-2:], True),
        ("standart sütunlar, bütün illər", standard, years, False),
        ("standart + firm3, trend, TREND2, m2 - group, sales_dir_nonfood", standard + _pick(extra, CHEAP), years[-2:], False),
        ("standart + mağaza sütunları, son 2 il", standard + _pick(extra, STORE), years[-2:], False),
        (f"bütün sütunlar (standart + {len(extra)} əlavə), son 2 il", standard + extra, years[-2:], True),
    ]
    say("")
    say(f"{'variant':<64} {'üsul':<6} {'oxu+qrup':>9} {'yazma':>7} {'cəmi':>7} {'sətir':>11} {'zip MB':>7}  csv sha256")

    def one(label: str, cols: list, yrs: list, fast: bool) -> str:
        marks = {}

        def on_progress(fraction: float, text: str) -> None:
            if text.startswith("CSV yazılır") and "write" not in marks:
                marks["write"] = time.perf_counter()

        start = time.perf_counter()
        try:
            res = engine.export_dax_style(model, table, list(dict.fromkeys(cols)), yrs, None, out,
                                          inner_name="bench.csv", zipped=True, progress=on_progress, fast=fast)
            end = time.perf_counter()
            mid = marks.get("write", end)
            sha = _csv_hash(out)
            say(f"{label[:64]:<64} {'yeni' if fast else 'köhnə':<6} {mid - start:8.1f}s {end - mid:6.1f}s "
                f"{end - start:6.1f}s {res.rows_written:>11,} {out.stat().st_size / 1e6:7.1f}  {sha[:16]}")
            return sha
        except Exception as exc:
            say(f"{label[:64]:<64} XƏTA {type(exc).__name__}: {exc}")
            return ""
        finally:
            out.unlink(missing_ok=True)

    for label, cols, yrs, compare in variants:
        new = one(label, cols, yrs, True)
        if compare:
            old = one(label, cols, yrs, False)
            same = "EYNİDİR" if new and new == old else "FƏRQLİDİR !!!"
            say(f"{'':<64} köhnə və yeni üsulla yazılan CSV: {same}")

    say("")
    try:
        rep, _ai = report_modules()
        a = time.perf_counter()
        cube = rep.load_cube(model, table, months[-1])
        b = time.perf_counter()
        data = rep.compute(cube, "TEST", "kq")
        c = time.perf_counter()
        figs = rep.render(data)
        pdf = work / "exports" / "_bench.pdf.part"
        rep.save_pdf(figs, pdf)
        d = time.perf_counter()
        t = data["total"]
        say(f"PDF hesabat (şərhsiz): oxu {b - a:.1f}s · hesab {c - b:.1f}s · çəkmə+yazma {d - c:.1f}s · "
            f"cəmi {d - a:.1f}s · {len(figs)} səhifə · {pdf.stat().st_size / 1e6:.2f} MB")
        say(f"PDF yoxlama rəqəmləri: pay {t['share_cur']:.4f}% · bazar {t['tot_cur']:.0f} · bizim {t['own_cur']:.0f} · "
            f"PL {t['pl_cur']:.4f}% · kub {len(cube):,} sətir")
        pdf.unlink(missing_ok=True)
    except Exception as exc:
        say(f"PDF hesabat: XƏTA {type(exc).__name__}: {exc}")
    say("=== bitdi")
