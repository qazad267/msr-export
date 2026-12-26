"""Market Share Report -> CSV. One simple screen over engine.py.

Run:  python -m streamlit run app.py
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

import engine
from engine import ExportError, ModelError

BASE = Path(__file__).resolve().parent
WORK = BASE / "work"
UPLOADS = WORK / "uploads"
EXPORTS = WORK / "exports"
MAX_FILTER_OPTIONS = 3000
AUTO_DOWNLOAD_MB = 200

for folder in (UPLOADS, EXPORTS):
    folder.mkdir(parents=True, exist_ok=True)

st.set_page_config(page_title="Market Share → CSV", layout="centered")


# --------------------------------------------------------------------------
# files
# --------------------------------------------------------------------------
def save_upload(up) -> Path:
    """Store the upload under a content-hash name; remember its display name next to it."""
    ident = (getattr(up, "file_id", None), up.name, up.size)
    cached = st.session_state.get("_upload")
    if cached and cached[0] == ident and Path(cached[1]).exists():
        return Path(cached[1])
    digest = hashlib.sha256()
    up.seek(0)
    for block in iter(lambda: up.read(1 << 20), b""):
        digest.update(block)
    dest = UPLOADS / f"{digest.hexdigest()[:24]}.xlsx"
    if not dest.exists():
        up.seek(0)
        tmp = dest.with_suffix(".part")
        with open(tmp, "wb") as fh:
            shutil.copyfileobj(up, fh, 1 << 20)
        os.replace(tmp, dest)
    dest.with_suffix(".name").write_text(up.name, encoding="utf-8")
    up.seek(0)
    st.session_state["_upload"] = (ident, str(dest))
    return dest


def stored_files() -> dict:
    """display name -> path, newest first"""
    found = []
    for p in UPLOADS.glob("*.xlsx"):
        try:
            name_file = p.with_suffix(".name")
            name = name_file.read_text(encoding="utf-8").strip() if name_file.exists() else p.name
            found.append((p.stat().st_mtime, name, p))
        except OSError:
            continue
    out = {}
    for _, name, p in sorted(found, key=lambda x: x[0], reverse=True):
        out.setdefault(name, p)
    return out


def short_name(display_name: str) -> str:
    """'Market Share Report -Kagiz_11.2026.xlsx' -> 'kgz 11.26' (the names used so far)."""
    low = display_name.lower()
    tag = None
    for key, short in (("kagiz", "kgz"), ("kağız", "kgz"), ("hijyen", "hjy"), ("temizlik", "tmz"), ("təmizlik", "tmz")):
        if key in low:
            tag = short
            break
    m = re.search(r"(\d{2})[._ ](\d{4})", display_name)
    if tag and m:
        return f"{tag} {m.group(1)}.{m.group(2)[2:]}"
    return engine.safe_name(Path(display_name).stem)


@st.cache_resource(max_entries=2, show_spinner="Fayl oxunur…")
def get_model(path: str, mtime: float, size: int) -> engine.Model:
    return engine.Model(path)


@st.cache_data(max_entries=50, show_spinner="İllər oxunur…")
def get_years(path: str, mtime: float, size: int, table: str) -> list:
    return engine.available_years(get_model(path, mtime, size), table)


@st.cache_data(max_entries=200, show_spinner="Dəyərlər oxunur…")
def get_values(path: str, mtime: float, size: int, table: str, column: str) -> list:
    return get_model(path, mtime, size).distinct_values(table, column)


def keep_valid(key: str, options: list) -> None:
    allowed = set(options)
    if key in st.session_state:
        st.session_state[key] = [v for v in st.session_state[key] if v in allowed]


def clear_work() -> None:
    st.cache_resource.clear()
    st.cache_data.clear()
    for folder in (UPLOADS, EXPORTS):
        for item in folder.glob("*"):
            try:
                item.unlink()
            except OSError:
                pass
    for key in ("_upload", "result", "download", "stored_pick"):
        st.session_state.pop(key, None)
    st.session_state["_upl_n"] = st.session_state.get("_upl_n", 0) + 1


# --------------------------------------------------------------------------
# 1. file
# --------------------------------------------------------------------------
st.title("Market Share → CSV")

upload = st.file_uploader("1. Hesabat faylı (.xlsx)", type=["xlsx"],
                          key=f"upload_{st.session_state.get('_upl_n', 0)}")
stored = stored_files()
source_path, display_name = None, ""
if upload is not None:
    source_path, display_name = save_upload(upload), upload.name
elif stored:
    pick = st.selectbox("və ya əvvəl yüklənmiş fayl", ["—"] + list(stored), key="stored_pick")
    if pick != "—":
        source_path, display_name = stored[pick], pick

if source_path is None or not Path(source_path).exists():
    st.info("Hesabat faylını yükləyin.")
    st.stop()

stat = Path(source_path).stat()
file_key = (str(source_path), stat.st_mtime, stat.st_size)
try:
    model = get_model(*file_key)
except ModelError as exc:
    st.error(str(exc))
    st.stop()

table = engine.find_sales_table(model)
if table is None:
    st.error("Bu faylda satış cədvəli (kg, salesval və date sütunları olan) tapılmadı.")
    st.stop()

# a different file -> start from the defaults again
if st.session_state.get("_file") != str(source_path):
    for key in list(st.session_state):
        if key in ("years", "cols", "filter_cols", "result", "download") or str(key).startswith("fv::"):
            st.session_state.pop(key, None)
    st.session_state["_file"] = str(source_path)

# --------------------------------------------------------------------------
# 2. years, 3. columns
# --------------------------------------------------------------------------
years = get_years(*file_key, table)
if not years:
    st.error("Faylda tarix tapılmadı.")
    st.stop()
if "years" not in st.session_state:
    st.session_state["years"] = years[-2:]           # last two years, as in the manual export
keep_valid("years", years)
sel_years = st.multiselect("2. İllər", years, key="years")

standard = engine.standard_columns(model, table)
extra = engine.optional_columns(model, table)
all_cols = standard + extra
if "cols" not in st.session_state:
    st.session_state["cols"] = list(standard)
keep_valid("cols", all_cols)
sel_cols = st.multiselect("3. Fayla düşəcək sütunlar", all_cols, key="cols",
                          help="Standart siyahı əvvəlki exportla eynidir. Lazım olmayanı silin, lazım olanı əlavə edin.")
st.caption("Tarix, Vol (kq) və Val (məbləğ) həmişə əlavə olunur. Satışı olmayan sətirlər yazılmır.")

# --------------------------------------------------------------------------
# optional filter
# --------------------------------------------------------------------------
filters = {}
with st.expander("Filtr (istəyə bağlı): yalnız bəzi subcat, brend və s."):
    keep_valid("filter_cols", all_cols)
    filter_cols = st.multiselect("Hansı sütun üzrə", all_cols, key="filter_cols")
    for col in filter_cols:
        values = get_values(*file_key, table, col)
        if len(values) > MAX_FILTER_OPTIONS:
            st.warning(f"{col}: {len(values):,} fərqli dəyər var, filtr üçün çoxdur.")
            continue
        keep_valid("fv::" + col, values)
        picked = st.multiselect(f"{col}", values, key="fv::" + col)
        if picked:
            filters[col] = picked

# --------------------------------------------------------------------------
# run
# --------------------------------------------------------------------------
out_stem = short_name(display_name)
ready = bool(sel_years) and bool(sel_cols)
if st.button("CSV hazırla", type="primary", disabled=not ready):
    st.session_state.pop("result", None)
    st.session_state.pop("download", None)
    target = EXPORTS / f"{out_stem}.zip"
    bar = st.progress(0.0, text="Başlayır…")

    def on_progress(done: int, total) -> None:
        bar.progress(min(done / total, 1.0) if total else 0.0, text=f"{done:,} sətir oxundu")

    try:
        result = engine.export_dax_style(model, table, sel_cols, sel_years, filters, target,
                                         inner_name=f"{out_stem}.csv", zipped=True, progress=on_progress)
    except ExportError as exc:
        bar.empty()
        st.error(str(exc))
    except Exception as exc:
        bar.empty()
        st.error(f"Alınmadı: {type(exc).__name__}: {exc}")
    else:
        bar.empty()
        st.session_state["result"] = {
            "path": result.path, "rows": result.rows_written, "read": result.rows_read,
            "vol": result.sums["Vol"], "val": result.sums["Val"], "seconds": result.seconds,
            "years": list(sel_years), "source": display_name,
        }

res = st.session_state.get("result")
if res and Path(res["path"]).exists():
    rpath = Path(res["path"])
    size_mb = rpath.stat().st_size / 1e6
    st.success(f"Hazırdır: {rpath.name} · {size_mb:.1f} MB · {res['seconds']:.0f} san")
    c1, c2, c3 = st.columns(3)
    c1.metric("Sətir", f"{res['rows']:,}")
    c2.metric("Cəmi Vol", f"{res['vol']:,.0f}")
    c3.metric("Cəmi Val", f"{res['val']:,.0f}")
    st.caption(f"Mənbə: {res['source']} · illər: {', '.join(str(y) for y in res['years'])}")
    loaded = st.session_state.get("download")
    if not (loaded and loaded[0] == str(rpath) and loaded[1] == rpath.stat().st_mtime):
        if size_mb <= AUTO_DOWNLOAD_MB:
            st.session_state["download"] = (str(rpath), rpath.stat().st_mtime, rpath.read_bytes())
            loaded = st.session_state["download"]
        else:
            loaded = None
            st.warning(f"Fayl böyükdür ({size_mb:.0f} MB); illəri və ya sütunları azaldın.")
    if loaded:
        st.download_button("Endir", data=loaded[2], file_name=rpath.name, mime="application/zip")
    with st.expander("Faylın ilk sətirləri"):
        try:
            with zipfile.ZipFile(rpath) as zf, zf.open(zf.namelist()[0]) as member:
                head = [member.readline().decode("utf-8-sig", "replace").rstrip("\r\n") for _ in range(12)]
            st.code("\n".join(line for line in head if line), language=None)
        except Exception as exc:
            st.caption(f"Göstərilə bilmədi: {exc}")

with st.expander("Faylın içi haqqında"):
    st.caption(f"{display_name} · {stat.st_size / 1e6:.1f} MB · cədvəl: {table} · "
               f"{model.row_count(table) or 0:,} sətir · illər: {years[0]}–{years[-1]}")
    st.dataframe(pd.DataFrame({"Sütun": all_cols,
                               "Tip": [model.dtype(table, c) for c in all_cols]}), hide_index=True)
    st.button("Serverdəki faylları sil", on_click=clear_work,
              help="Yüklənmiş hesabatları və hazırlanmış CSV-ləri serverdən silir.")
