"""Market Share Report -> CSV. One compact screen over engine.py.

Run:  python -m streamlit run app.py
"""
from __future__ import annotations

import hashlib
import os
import re
import time
import uuid
import zipfile
from pathlib import Path

import streamlit as st

import engine
from engine import ExportError, ModelError

BASE = Path(__file__).resolve().parent
WORK = BASE / "work"
UPLOADS = WORK / "uploads"
EXPORTS = WORK / "exports"
SETTINGS = WORK / "settings"
KEY_FILE = SETTINGS / "claude_api_key"
LOGS = WORK / "logs"
AUTO_DOWNLOAD_MB = 200
MAX_UNZIPPED_BYTES = 3 * 1024 ** 3

for folder in (UPLOADS, EXPORTS):
    folder.mkdir(parents=True, exist_ok=True)

st.set_page_config(page_title="Market Share → CSV", layout="wide")

# Light, quiet look, sized so a laptop screen shows everything without scrolling.
st.markdown(
    """
<style>
  .block-container { max-width: 1180px; padding-top: 1.1rem; padding-bottom: 1rem; }
  header[data-testid="stHeader"] { height: 0; min-height: 0; background: transparent; }
  h1 { font-size: 1.55rem !important; font-weight: 650 !important; letter-spacing: -0.02em;
       padding: 0 !important; margin: 0 0 .5rem 0 !important; }
  .msr-step { display: flex; align-items: baseline; gap: .55rem; margin: .55rem 0 .3rem 0; }
  .msr-step b { display: inline-block; min-width: 1.5rem; height: 1.5rem; line-height: 1.5rem; text-align: center;
                border-radius: 50%; background: #1e6b52; color: #fff; font-size: .82rem; font-weight: 600; }
  .msr-step span { font-size: 1.05rem; font-weight: 620; color: #1c2826; }
  .msr-step small { color: #6b7a74; font-size: .85rem; }
  div[data-testid="stVerticalBlock"] { gap: .55rem; }
  div[data-testid="stCheckbox"] { min-height: 1.6rem; }
  div[data-testid="stCheckbox"] label p { font-size: .93rem; }
  div[data-testid="stMetricValue"] { font-variant-numeric: tabular-nums; font-weight: 640; font-size: 1.12rem; }
  div[data-testid="stMetricValue"] > div { overflow: visible; text-overflow: clip; white-space: nowrap; }
  div[data-testid="stMetricLabel"] p { font-size: .8rem; }
  div[data-testid="stFileUploaderDropzone"] { border: 1.5px dashed #b9c8bf; background: #f3f7f2; padding: .55rem .8rem; min-height: 0; }
  .stButton > button[kind="primary"], .stDownloadButton > button { font-weight: 620; padding: .5rem 1.3rem; }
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
    tmp = UPLOADS / f"incoming-{uuid.uuid4().hex}.part"     # one per upload: two people can upload at once
    digest = hashlib.sha256()
    written = 0
    too_big = False
    try:
        with open(tmp, "wb") as fh:
            for block in iter(lambda: stream.read(1 << 20), b""):
                written += len(block)
                if written > MAX_UNZIPPED_BYTES:
                    too_big = True
                    break
                digest.update(block)
                fh.write(block)
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    if too_big:
        tmp.unlink(missing_ok=True)
        raise ValueError("Fayl çox böyükdür.")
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
            # the .name file is rewritten on every upload, so it tells which content was uploaded last
            found.append(((name_file if name_file.exists() else p).stat().st_mtime, name, p))
        except OSError:
            continue
    out = {}
    for _, name, p in sorted(found, key=lambda x: x[0], reverse=True):
        out.setdefault(name, p)
    return out


def short_name(display_name: str) -> str:
    """'Market Share Report -Kagiz_11.2026.xlsx' -> 'kgz 11.26' (the names used so far)."""
    low = display_name.lower().replace("\u0307", "").replace("ı", "i")
    tag = None
    for key, short in (("kagiz", "kgz"), ("kağiz", "kgz"), ("hijyen", "hjy"), ("temizlik", "tmz"), ("təmizlik", "tmz")):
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


@st.cache_data(max_entries=50, show_spinner="Aylar oxunur…")
def get_months(path: str, mtime: float, size: int, table: str) -> list:
    """Months that have rows, as 'YYYY-MM', oldest first."""
    mdl = get_model(path, mtime, size)
    date_col = engine._ci(mdl, table)["date"]
    dates = engine._as_datetime(mdl._load(table, [date_col])[date_col]).dropna()
    return sorted(set(dates.dt.strftime("%Y-%m")))


@st.cache_resource(show_spinner="Hesabat modulu qurulur (yalnız ilk dəfə, bir dəqiqəyə qədər)…")
def report_modules():
    """Imports report.py and ai.py, installing their libraries on first use."""
    import importlib
    import importlib.util
    import subprocess
    import sys

    need = [("matplotlib", "matplotlib>=3.8"), ("anthropic", "anthropic")]
    missing = [spec for mod, spec in need if importlib.util.find_spec(mod) is None]
    if missing:
        subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "--no-cache-dir", *missing],
                       check=True, timeout=900)
        importlib.invalidate_caches()
    import ai
    import report
    return report, ai


def report_title(display_name: str) -> tuple:
    """(title on the cover, volume unit, file name part)"""
    low = display_name.lower().replace("\u0307", "").replace("ı", "i")
    for keys, title, unit, slug in ((("kagiz", "kağiz"), "KAĞIZ", "vahid", "Kagiz"),
                                    (("hijyen", "gigiyen"), "HİJYEN", "kq", "Hijyen"),
                                    (("temizlik", "təmizlik"), "TƏMİZLİK", "kq", "Temizlik")):
        if any(k in low for k in keys):
            return title, unit, slug
    return "BAZAR", "kq", "Bazar"


def save_api_key() -> None:
    """Button callback: keep the Claude API key on the server, never in the page."""
    value = (st.session_state.get("api_key_input") or "").strip()
    st.session_state["api_key_input"] = ""
    if (not value.startswith("sk-ant-") or len(value) < 30 or not value.isascii()
            or any(ch.isspace() for ch in value)):
        st.session_state["_key_msg"] = "Bu, Claude API açarına oxşamır (sk-ant- ilə başlamalıdır)."
        return
    SETTINGS.mkdir(parents=True, exist_ok=True)
    KEY_FILE.write_text(value, encoding="utf-8")
    try:
        os.chmod(KEY_FILE, 0o600)
    except OSError:
        pass
    st.session_state["_key_msg"] = ""


def delete_api_key() -> None:
    KEY_FILE.unlink(missing_ok=True)
    st.session_state["pdf_ai"] = False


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
                if item.suffix == ".part" and time.time() - item.stat().st_mtime < 3600:
                    continue                      # someone's upload or export is being written right now
                item.unlink()
            except OSError:
                pass
    for key in ("_upload", "result", "download", "stored_pick", "pdf"):
        st.session_state.pop(key, None)
    st.session_state["_upl_n"] = st.session_state.get("_upl_n", 0) + 1


def log_run(kind: str, name: str, detail: str, seconds: float) -> None:
    """One line per export in work/logs/exports.log (kept when the server files are cleared)."""
    try:
        LOGS.mkdir(parents=True, exist_ok=True)
        stamp = time.strftime("%Y-%m-%d %H:%M:%S")
        with open(LOGS / "exports.log", "a", encoding="utf-8") as fh:
            fh.write(f"{stamp}\t{kind}\t{name}\t{detail}\t{seconds:.1f}s\n")
    except OSError:
        pass


def wait_text(label: str, fraction: float, started: float) -> str:
    """'Oxunur: … · 42% · təxminən 12 san qaldı'"""
    text = f"{label} · {fraction * 100:.0f}%"
    elapsed = time.monotonic() - started
    if 0.05 <= fraction < 1.0 and elapsed >= 1.0:
        left = elapsed * (1.0 - fraction) / fraction
        text += f" · təxminən {left / 60:.0f} dəq qaldı" if left >= 90 else f" · təxminən {max(left, 1):.0f} san qaldı"
    return text


# --------------------------------------------------------------------------
# owner's page (?admin=1): the only place where the Claude API key can be set.
# The key is never shown again and the normal screen has no field for it.
# --------------------------------------------------------------------------
if st.query_params.get("admin"):
    st.title("Claude API açarı")
    if KEY_FILE.exists():
        st.success("Açar serverdə saxlanılıb. Təhlükəsizlik üçün göstərilmir.")
        st.button("Açarı sil", on_click=delete_api_key)
    else:
        st.text_input("Claude API açarı", type="password", key="api_key_input", placeholder="sk-ant-…")
        st.button("Açarı saxla", on_click=save_api_key, type="primary")
        if st.session_state.get("_key_msg"):
            st.caption(st.session_state["_key_msg"])
    st.caption("Açar yalnız «Opus 5.6 şərh səhifəsi» quşu qoyulanda istifadə olunur.")
    st.stop()

# --------------------------------------------------------------------------
# layout: left = file, years, run, result; right = columns
# --------------------------------------------------------------------------
st.title("Market Share → CSV")
left, right = st.columns([5, 7], gap="large")

with left:
    step(1, "Hesabat faylı", "xlsx və ya zip")
    upload = st.file_uploader("Hesabat faylı", type=["xlsx", "zip"], label_visibility="collapsed",
                              key=f"upload_{st.session_state.get('_upl_n', 0)}")
    stored = stored_files()
    source_path, display_name = None, ""
    if upload is not None:
        try:
            source_path, display_name = save_upload(upload)
        except RuntimeError:
            st.error("Zip parolla qorunur. Parolsuz zip və ya xlsx yükləyin.")
            st.stop()
        except (ValueError, zipfile.BadZipFile, NotImplementedError, OSError) as exc:
            st.error(f"Fayl açılmadı: {exc}")
            st.stop()
    elif stored:
        pick = st.selectbox("Əvvəl yüklənmiş fayl", ["Əvvəl yüklənmiş fayl seçin"] + list(stored),
                            key="stored_pick", label_visibility="collapsed")
        if pick in stored:
            source_path, display_name = stored[pick], pick

if source_path is None or not Path(source_path).exists():
    with right:
        st.info("Başlamaq üçün soldan hesabat faylını yükləyin.")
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

months = get_months(*file_key, table)
if not months:
    st.error("Faylda tarix tapılmadı.")
    st.stop()

diag_mode = st.query_params.get("diag")
if diag_mode == "report":          # the report's numbers as text, then its pages as pictures
    rep, _ai = report_modules()
    cover, unit, _slug = report_title(display_name)
    numbers = rep.compute(rep.load_cube(model, table, st.query_params.get("end") or months[-1]), cover, unit)
    st.code(rep.to_text(numbers), language=None)
    if st.query_params.get("pages") != "0":
        for figure in rep.render(numbers):
            st.image(rep.page_png(figure))
    st.stop()
if diag_mode == "bench":           # timing test of the exports, written to work/logs/bench.log
    import bench
    bench.render(model, table, display_name, months, WORK, report_modules)
    st.stop()
if diag_mode:
    import diag
    diag.render(model, table)
    st.stop()

standard = engine.standard_columns(model, table)
extra = engine.optional_columns(model, table)
all_cols = standard + extra

# a different file -> start from the defaults again
if st.session_state.get("_file") != str(source_path):
    for key in list(st.session_state):
        if key in ("years", "result", "download", "pdf", "pdf_end", "pdf_ai") or str(key).startswith("col::"):
            st.session_state.pop(key, None)
    st.session_state["_file"] = str(source_path)
for name in all_cols:
    st.session_state.setdefault("col::" + name, name in standard)

years = sorted({int(m[:4]) for m in months})
if "years" not in st.session_state:
    st.session_state["years"] = years[-2:]           # last two years, as in the manual export
keep_valid("years", years)

with right:
    step(3, "Fayla düşəcək sütunlar", "quşu qoyun və ya götürün")
    grid = st.columns(3)
    for n, name in enumerate(standard):
        grid[n % 3].checkbox(name, key="col::" + name)
    tools = st.columns([3, 3, 4])
    if extra:
        with tools[0].popover(f"Əlavə sütunlar ({len(extra)})"):
            egrid = st.columns(2)
            for n, name in enumerate(extra):
                egrid[n % 2].checkbox(name, key="col::" + name)
    tools[1].button("Standart siyahıya qayıt", on_click=set_columns, args=(all_cols, standard), type="tertiary")
    st.caption("Tarix, Vol (kq) və Val (məbləğ) həmişə əlavə olunur. Satışı olmayan sətirlər yazılmır.")

sel_cols = [name for name in all_cols if st.session_state.get("col::" + name)]

with left:
    st.caption(f"{display_name} · {stat.st_size / 1e6:.0f} MB · {model.row_count(table) or 0:,} sətir")
    step(2, "İllər")
    sel_years = st.pills("İllər", years, selection_mode="multi", key="years", label_visibility="collapsed") or []

    out_stem = short_name(display_name)
    ready = bool(sel_years) and bool(sel_cols)
    b_csv, b_pdf, b_set = st.columns([1.1, 1.1, 1])
    run = b_csv.button("CSV hazırla", type="primary", disabled=not ready)
    run_pdf = b_pdf.button("PDF hesabat")
    has_key = KEY_FILE.exists()
    st.session_state.setdefault("pdf_ai", False)      # the paid commentary is never on unless ticked
    if not has_key:
        st.session_state["pdf_ai"] = False
    if st.session_state.get("pdf_end") not in months:
        st.session_state["pdf_end"] = months[-1]
    with b_set.popover("PDF ayarı"):
        st.selectbox("Hesabatın son ayı", months[::-1], key="pdf_end")
        st.caption("Hesabat bu ayla bitən 6 ayı keçən ilin eyni 6 ayı ilə müqayisə edir.")
        st.caption("PDF yalnız «PDF hesabat» düyməsini basanda hazırlanır və pulsuzdur: rəqəmləri kod hesablayır.")
        st.checkbox("Sonda Opus 5.6 şərh səhifəsi (ödənişli)", key="pdf_ai", disabled=not has_key)
        st.caption("Şərh hər hesabat üçün API balansından təxminən $0.15–0.30 xərcləyir. "
                   "Yalnız quş qoyanda əlavə olunur; hər yeni faylda yenidən sönülü gəlir.")
        if has_key:
            st.caption("Şərh üçün Anthropic-ə hesabatın rəqəmləri gedir: şəbəkə və SKU adları, pay, həcm, qiymət. "
                       "Xam satış sətirləri getmir.")
        else:
            st.caption("Şərh hələ qoşulmayıb.")
    if not ready:
        st.caption("Ən azı bir il və bir sütun seçin.")
    if run_pdf:
        st.session_state.pop("pdf", None)
        started = time.monotonic()
        bar = st.progress(0.0, text="Başlayır · 0%")

        def on_pdf(fraction: float, label: str) -> None:
            bar.progress(fraction, text=wait_text(label, fraction, started))

        try:
            rep, ai_mod = report_modules()
            end = st.session_state["pdf_end"]
            cover, unit, slug = report_title(display_name)
            cube = rep.load_cube(model, table, end, progress=on_pdf)
            on_pdf(0.62, "Hesablanır")
            numbers = rep.compute(cube, cover, unit)
            note, ai_msg = None, ""
            if st.session_state.get("pdf_ai") and KEY_FILE.exists():
                on_pdf(0.68, "Şərh yazılır (Opus 5.6)")
                try:
                    note = ai_mod.commentary(rep.to_text(numbers), KEY_FILE.read_text(encoding="utf-8").strip())
                except Exception as exc:      # the report still comes out, without the commentary page
                    ai_msg = str(exc) if isinstance(exc, ai_mod.AiError) else type(exc).__name__
            on_pdf(0.86, "Səhifələr çəkilir")
            figures = rep.render(numbers, note)
            pdf_name = f"Bazar_Payi_{slug}_{end.replace('-', '_')}.pdf"
            target = EXPORTS / f"{pdf_name}.{uuid.uuid4().hex[:8]}.part"
            on_pdf(0.94, "PDF yazılır")
            try:
                rep.save_pdf(figures, target)
                pdf_bytes = target.read_bytes()       # kept in this session only, not shared on disk
            finally:
                target.unlink(missing_ok=True)
        except Exception as exc:
            bar.empty()
            known = type(exc).__name__ == "ReportError"
            st.error(str(exc) if known else f"Hesabat alınmadı: {type(exc).__name__}: {exc}")
        else:
            bar.empty()
            log_run("PDF", display_name, f"son ay {end}, {len(figures)} səhifə, "
                    + ("Opus şərhi ilə" if note is not None else "şərhsiz"), time.monotonic() - started)
            st.session_state["pdf"] = {"name": pdf_name, "data": pdf_bytes, "pages": len(figures), "ai": ai_msg,
                                       "with_ai": note is not None,
                                       "seconds": time.monotonic() - started}
    if run:
        old = st.session_state.pop("result", None)
        if old:
            Path(old["path"]).unlink(missing_ok=True)
        st.session_state.pop("download", None)
        # each run writes its own file, so two people exporting the same month never share one
        target = EXPORTS / f"{out_stem}.{uuid.uuid4().hex[:8]}.zip"
        for stale in EXPORTS.glob("*.zip"):           # results nobody cleared: gone after a day
            try:
                if time.time() - stale.stat().st_mtime > 86400:
                    stale.unlink()
            except OSError:
                pass
        started = time.monotonic()
        bar = st.progress(0.0, text="Başlayır · 0%")

        def on_progress(fraction: float, label: str) -> None:
            bar.progress(fraction, text=wait_text(label, fraction, started))

        try:
            result = engine.export_dax_style(model, table, sel_cols, sel_years, None, target,
                                             inner_name=f"{out_stem}.csv", zipped=True, progress=on_progress)
        except ExportError as exc:
            bar.empty()
            st.error(str(exc))
        except Exception as exc:
            bar.empty()
            st.error(f"Alınmadı: {type(exc).__name__}: {exc}")
        else:
            bar.progress(1.0, text="Endirmə hazırlanır · 100%")
            st.session_state["result"] = {
                "path": result.path, "name": f"{out_stem}.zip", "rows": result.rows_written,
                "vol": result.sums["Vol"], "val": result.sums["Val"], "seconds": result.seconds,
                "years": list(sel_years),
            }
            rpath = Path(result.path)
            log_run("CSV", display_name, f"{len(sel_cols)} sütun, illər {','.join(str(y) for y in sel_years)}, "
                    f"{result.rows_written:,} sətir, {rpath.stat().st_size / 1e6:.1f} MB", time.monotonic() - started)
            if rpath.stat().st_size / 1e6 <= AUTO_DOWNLOAD_MB:
                st.session_state["download"] = (str(rpath), rpath.stat().st_mtime, rpath.read_bytes())
            bar.empty()

    res = st.session_state.get("result")
    if res and Path(res["path"]).exists():
        rpath = Path(res["path"])
        size_mb = rpath.stat().st_size / 1e6
        with st.container(border=True):
            st.markdown(f"**{res.get('name', rpath.name)}** hazırdır · {size_mb:.1f} MB · {res['seconds']:.0f} san")
            c1, c2, c3 = st.columns(3)
            c1.metric("Sətir", f"{res['rows']:,}")
            c2.metric("Cəmi Vol", f"{res['vol']:,.0f}")
            c3.metric("Cəmi Val", f"{res['val']:,.0f}")
            loaded = st.session_state.get("download")
            b1, b2 = st.columns([1, 1])
            if loaded and loaded[0] == str(rpath):
                b1.download_button("Endir", data=loaded[2], file_name=res.get("name", rpath.name), mime="application/zip",
                                   type="primary", on_click="ignore")
            else:
                st.warning(f"Fayl böyükdür ({size_mb:.0f} MB); illəri və ya sütunları azaldın.")
            with b2.popover("İlk sətirlər"):
                try:
                    with zipfile.ZipFile(rpath) as zf, zf.open(zf.namelist()[0]) as member:
                        head = [member.readline().decode("utf-8-sig", "replace").rstrip("\r\n") for _ in range(8)]
                    st.code("\n".join(line for line in head if line), language=None)
                except Exception as exc:
                    st.caption(f"Göstərilə bilmədi: {exc}")

    pdf = st.session_state.get("pdf")
    if pdf and pdf.get("data"):
        with st.container(border=True):
            paid = " · Opus şərhi ilə (ödənişli)" if pdf.get("with_ai") else " · şərhsiz, pulsuz"
            st.markdown(f"**{pdf['name']}** hazırdır · {pdf['pages']} səhifə · {pdf['seconds']:.0f} san{paid}")
            if pdf.get("ai"):
                st.caption(f"Şərh səhifəsi əlavə olunmadı: {pdf['ai']}")
            st.download_button("PDF endir", data=pdf["data"], file_name=pdf["name"], mime="application/pdf",
                               type="primary", on_click="ignore")

with right:
    with st.popover("Server"):
        st.caption("Yüklənmiş hesabatlar və hazırlanmış CSV-lər serverdə saxlanılır.")
        st.button("Serverdəki faylları sil", on_click=clear_work)
        log_parts = [p.read_text(encoding="utf-8") for p in (LOGS / "exports.log", LOGS / "bench.log") if p.exists()]
        if log_parts:
            st.download_button("Log faylını endir", data="\n".join(log_parts).encode("utf-8"),
                               file_name="msr-log.txt", mime="text/plain", on_click="ignore")
