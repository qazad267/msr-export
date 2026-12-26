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
MAX_UNZIPPED_BYTES = 3 * 1024 ** 3

for folder in (UPLOADS, EXPORTS):
    folder.mkdir(parents=True, exist_ok=True)

st.set_page_config(page_title="Market Share → CSV", layout="centered")

# Light, quiet look: paper background, one deep green for actions, numbers in tabular figures.
st.markdown(
    """
<style>
  .block-container { max-width: 820px; padding-top: 2.6rem; padding-bottom: 4rem; }
  html, body, [class*="st-"] { font-family: "Segoe UI Variable Text", "Segoe UI", system-ui, sans-serif; }
  h1 { font-size: 2.1rem !important; font-weight: 650 !important; letter-spacing: -0.02em; margin-bottom: .1rem !important; }
  .msr-lede { color: #55645f; font-size: 1.02rem; margin: 0 0 1.6rem 0; }
  .msr-step { display: flex; align-items: baseline; gap: .6rem; margin: 1.7rem 0 .5rem 0; }
  .msr-step b { display: inline-block; min-width: 1.7rem; height: 1.7rem; line-height: 1.7rem; text-align: center;
                border-radius: 50%; background: #1e6b52; color: #fff; font-size: .9rem; font-weight: 600; }
  .msr-step span { font-size: 1.18rem; font-weight: 620; color: #1c2826; }
  .msr-step small { color: #6b7a74; font-size: .9rem; }
  div[data-testid="stCheckbox"] label p { font-size: .95rem; }
  div[data-testid="stMetricValue"] { font-variant-numeric: tabular-nums; font-weight: 640; }
  div[data-testid="stFileUploaderDropzone"] { border: 1.5px dashed #b9c8bf; background: #f3f7f2; }
  .stButton > button[kind="primary"], .stDownloadButton > button { font-weight: 620; padding: .55rem 1.3rem; }
</style>
""",
    unsafe_allow_html=True,
)


def step(number: int, title: str, note: str = "") -> None:
    extra = f"<small>{note}</small>" if note else ""
    st.markdown(f'<div class="msr-step"><b>{number}</b><span>{title}</span>{extra}</div>', unsafe_allow_html=True)


# --------------------------------------------------------------------------
# files
# --------------------------------------------------------------------------
def _store(stream, display_name: str) -> Path:
    """Write a readable binary stream to uploads/<content hash>.xlsx and remember its name."""
    tmp = UPLOADS / f"incoming-{os.getpid()}.part"
    digest = hashlib.sha256()
    written = 0
    with open(tmp, "wb") as fh:
        for block in iter(lambda: stream.read(1 << 20), b""):
            written += len(block)
            if written > MAX_UNZIPPED_BYTES:
                fh.close()
                tmp.unlink(missing_ok=True)
                raise ValueError("Fayl çox böyükdür.")
            digest.update(block)
            fh.write(block)
    dest = UPLOADS / f"{digest.hexdigest()[:24]}.xlsx"
    if dest.exists():
        tmp.unlink(missing_ok=True)
    else:
        os.replace(tmp, dest)
    dest.with_suffix(".name").write_text(display_name, encoding="utf-8")
    return dest


def save_upload(up) -> tuple:
    """Returns (path, display name). A .zip upload is opened and the workbook inside is used."""
    ident = (getattr(up, "file_id", None), up.name, up.size)
    cached = st.session_state.get("_upload")
    if cached and cached[0] == ident and Path(cached[1]).exists():
        return Path(cached[1]), cached[2]
    up.seek(0)
    if up.name.lower().endswith(".zip"):
        with zipfile.ZipFile(up) as zf:
            books = [i for i in zf.infolist()
                     if i.filename.lower().endswith(".xlsx") and not i.is_dir()
                     and not Path(i.filename).name.startswith("~$") and "__MACOSX" not in i.filename]
            if not books:
                raise ValueError("Zip-in içində .xlsx faylı tapılmadı.")
            info = max(books, key=lambda i: i.file_size)
            if info.file_size > MAX_UNZIPPED_BYTES:
                raise ValueError("Zip-in içindəki fayl çox böyükdür.")
            name = Path(info.filename).name
            with zf.open(info) as member:
                dest = _store(member, name)
    else:
        name = up.name
        dest = _store(up, name)
    up.seek(0)
    st.session_state["_upload"] = (ident, str(dest), name)
    return dest, name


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


def set_columns(names: list, standard: list) -> None:
    """Button callback: tick exactly the standard columns."""
    wanted = set(standard)
    for name in names:
        st.session_state["col::" + name] = name in wanted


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
st.markdown('<p class="msr-lede">Aylıq hesabat faylından analiz üçün hazır CSV.</p>', unsafe_allow_html=True)

step(1, "Hesabat faylı", "xlsx və ya zip")
upload = st.file_uploader("Hesabat faylı", type=["xlsx", "zip"], label_visibility="collapsed",
                          key=f"upload_{st.session_state.get('_upl_n', 0)}")
stored = stored_files()
source_path, display_name = None, ""
if upload is not None:
    try:
        source_path, display_name = save_upload(upload)
    except (ValueError, zipfile.BadZipFile) as exc:
        st.error(f"Fayl açılmadı: {exc}")
        st.stop()
elif stored:
    pick = st.selectbox("və ya əvvəl yüklənmiş fayl", ["—"] + list(stored), key="stored_pick")
    if pick != "—":
        source_path, display_name = stored[pick], pick

if source_path is None or not Path(source_path).exists():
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

standard = engine.standard_columns(model, table)
extra = engine.optional_columns(model, table)
all_cols = standard + extra

# a different file -> start from the defaults again
if st.session_state.get("_file") != str(source_path):
    for key in list(st.session_state):
        if key in ("years", "filter_cols", "result", "download") or str(key).startswith(("fv::", "col::")):
            st.session_state.pop(key, None)
    st.session_state["_file"] = str(source_path)
for name in all_cols:
    st.session_state.setdefault("col::" + name, name in standard)

st.caption(f"{display_name} · {stat.st_size / 1e6:.0f} MB · {model.row_count(table) or 0:,} sətir")

# --------------------------------------------------------------------------
# 2. years
# --------------------------------------------------------------------------
years = get_years(*file_key, table)
if not years:
    st.error("Faylda tarix tapılmadı.")
    st.stop()
if "years" not in st.session_state:
    st.session_state["years"] = years[-2:]           # last two years, as in the manual export
keep_valid("years", years)
step(2, "İllər")
sel_years = st.pills("İllər", years, selection_mode="multi", key="years", label_visibility="collapsed") or []

# --------------------------------------------------------------------------
# 3. columns: tick boxes, the manual export's list ticked by default
# --------------------------------------------------------------------------
step(3, "Fayla düşəcək sütunlar", "quşu qoyun və ya götürün")
grid = st.columns(4)
for n, name in enumerate(standard):
    grid[n % 4].checkbox(name, key="col::" + name)
if extra:
    with st.expander(f"Əlavə sütunlar ({len(extra)})"):
        egrid = st.columns(4)
        for n, name in enumerate(extra):
            egrid[n % 4].checkbox(name, key="col::" + name)
st.button("Standart siyahıya qayıt", on_click=set_columns, args=(all_cols, standard), type="tertiary")
sel_cols = [name for name in all_cols if st.session_state.get("col::" + name)]
st.caption("Tarix, Vol (kq) və Val (məbləğ) həmişə əlavə olunur. Satışı olmayan sətirlər yazılmır.")

# --------------------------------------------------------------------------
# optional filter
# --------------------------------------------------------------------------
filters = {}
with st.expander("Filtr: yalnız bəzi subcat, brend və s. (istəyə bağlı)"):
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
st.write("")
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
if not ready:
    st.caption("Ən azı bir il və bir sütun seçin.")

res = st.session_state.get("result")
if res and Path(res["path"]).exists():
    rpath = Path(res["path"])
    size_mb = rpath.stat().st_size / 1e6
    with st.container(border=True):
        st.markdown(f"**{rpath.name}** hazırdır")
        c1, c2, c3 = st.columns(3)
        c1.metric("Sətir", f"{res['rows']:,}")
        c2.metric("Cəmi Vol", f"{res['vol']:,.0f}")
        c3.metric("Cəmi Val", f"{res['val']:,.0f}")
        st.caption(f"{res['source']} · illər: {', '.join(str(y) for y in res['years'])} · "
                   f"{size_mb:.1f} MB · {res['seconds']:.0f} san")
        loaded = st.session_state.get("download")
        if not (loaded and loaded[0] == str(rpath) and loaded[1] == rpath.stat().st_mtime):
            if size_mb <= AUTO_DOWNLOAD_MB:
                st.session_state["download"] = (str(rpath), rpath.stat().st_mtime, rpath.read_bytes())
                loaded = st.session_state["download"]
            else:
                loaded = None
                st.warning(f"Fayl böyükdür ({size_mb:.0f} MB); illəri və ya sütunları azaldın.")
        if loaded:
            st.download_button("Endir", data=loaded[2], file_name=rpath.name, mime="application/zip", type="primary")
    with st.expander("Faylın ilk sətirləri"):
        try:
            with zipfile.ZipFile(rpath) as zf, zf.open(zf.namelist()[0]) as member:
                head = [member.readline().decode("utf-8-sig", "replace").rstrip("\r\n") for _ in range(12)]
            st.code("\n".join(line for line in head if line), language=None)
        except Exception as exc:
            st.caption(f"Göstərilə bilmədi: {exc}")

with st.expander("Server"):
    st.caption("Yüklənmiş hesabatlar və hazırlanmış CSV-lər serverdə saxlanılır.")
    st.button("Serverdəki faylları sil", on_click=clear_work)
