"""Market Share Report -> CSV. Streamlit UI over engine.py.

Run:  python -m streamlit run app.py
"""
from __future__ import annotations

import gc
import hashlib
import os
import shutil
from pathlib import Path

import pandas as pd
import streamlit as st

import engine
from engine import ExportError, ExportSpec, ModelError, cid

BASE = Path(__file__).resolve().parent
WORK = BASE / "work"
UPLOADS = WORK / "uploads"
EXPORTS = WORK / "exports"
PROFILES = BASE / "profiles"
INBOX = Path(os.environ.get("MSR_INBOX", str(BASE / "inbox")))
MAX_OPTIONS = 3000          # above this a filter becomes a text box instead of a pick list
AUTO_DOWNLOAD_MB = 150      # larger results are loaded for download only on request
SEPARATORS = {"Vergül ( , )": ",", "Nöqtəli vergül ( ; )": ";", "Tab": "\t"}

for folder in (UPLOADS, EXPORTS, PROFILES, INBOX):
    folder.mkdir(parents=True, exist_ok=True)

st.set_page_config(page_title="Market Share → CSV", layout="wide")

# Re-assign widget-backed values on every run. Without this, a run in which the
# Export widgets are not drawn (no file chosen yet) would reset them in the browser.
PERSIST = {"fact", "dims", "measures", "filter_cols", "aggregate", "row_count", "zipped",
           "sep", "decimal", "profile_name", "out_name"}
for _key in list(st.session_state):
    if _key in PERSIST or str(_key).startswith(("hdr::", "fv::", "fvt::")):
        st.session_state[_key] = st.session_state[_key]


# --------------------------------------------------------------------------
# cached access
# --------------------------------------------------------------------------
@st.cache_resource(max_entries=2, show_spinner="Model oxunur…")
def get_model(path: str, mtime: float, size: int) -> engine.Model:
    return engine.Model(path)


@st.cache_data(max_entries=200, show_spinner="Dəyərlər oxunur…")
def get_values(path: str, mtime: float, size: int, table: str, column: str) -> list:
    return get_model(path, mtime, size).distinct_values(table, column)


def save_upload(up) -> Path:
    """Store the upload under a content-hash name (never the user-supplied name)."""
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
    up.seek(0)
    st.session_state["_upload"] = (ident, str(dest))
    return dest


# --------------------------------------------------------------------------
# session-state helpers
# --------------------------------------------------------------------------
def keep_valid(key: str, options: list) -> None:
    """Drop stale selections so a widget never receives a value outside its options."""
    allowed = set(options)
    st.session_state[key] = [v for v in st.session_state.get(key, []) if v in allowed]


def apply_profile(spec_dict: dict) -> None:
    """Button callback: push a saved profile into the widget state."""
    spec = ExportSpec.from_dict(spec_dict)
    ss = st.session_state
    ss["fact"] = spec.fact
    ss["dims"] = [cid(c["table"], c["column"]) for c in spec.columns]
    ss["measures"] = [cid(spec.fact, m["column"]) for m in spec.measures]
    for c in spec.columns:
        ss["hdr::" + cid(c["table"], c["column"])] = str(c.get("header") or c["column"])
    for m in spec.measures:
        ss["hdr::" + cid(spec.fact, m["column"])] = str(m.get("header") or m["column"])
    ss["filter_cols"] = [cid(f["table"], f["column"]) for f in spec.filters]
    for f in spec.filters:
        fid = cid(f["table"], f["column"])
        values = [str(v) for v in f.get("values", [])]
        ss["fv::" + fid] = values
        ss["fvt::" + fid] = "\n".join(values)
    ss["aggregate"] = spec.aggregate
    ss["row_count"] = spec.row_count
    ss["zipped"] = spec.zipped
    ss["sep"] = next((k for k, v in SEPARATORS.items() if v == spec.sep), list(SEPARATORS)[0])
    ss["decimal"] = spec.decimal if spec.decimal in (".", ",") else "."
    ss["_profile_req"] = spec.to_dict()   # remembered so missing columns/values can be reported


def select_all(dim_ids: list, measure_ids: list) -> None:
    st.session_state["dims"] = list(dim_ids)
    st.session_state["measures"] = list(measure_ids)


def clear_work() -> None:
    """Button callback: forget the current file and delete everything under work/."""
    st.cache_resource.clear()   # release the model first so Windows lets the xlsx go
    st.cache_data.clear()
    gc.collect()
    for key in ("_upload", "result", "download"):
        st.session_state.pop(key, None)
    st.session_state["_upl_n"] = st.session_state.get("_upl_n", 0) + 1   # new key = empty uploader
    st.session_state["inbox_choice"] = "—"
    failed = 0
    for folder in (UPLOADS, EXPORTS):
        for item in folder.glob("*"):
            try:
                item.unlink()
            except OSError:
                failed += 1
    st.session_state["_clear_msg"] = (
        f"{failed} fayl silinə bilmədi (başqa proses istifadə edir)." if failed else "Müvəqqəti fayllar silindi."
    )


# --------------------------------------------------------------------------
# sidebar: choose the workbook
# --------------------------------------------------------------------------
st.sidebar.header("1. Fayl")
upload = st.sidebar.file_uploader("Market Share Report (.xlsx)", type=["xlsx"],
                                  key=f"upload_{st.session_state.get('_upl_n', 0)}")
def _inbox_files() -> list:
    found = []
    for p in INBOX.glob("*.xlsx"):
        if p.name.startswith("~$"):      # Excel lock file
            continue
        try:
            found.append((p.stat().st_mtime, p))
        except OSError:
            continue
    return [p for _, p in sorted(found, key=lambda item: item[0], reverse=True)]


inbox_files = _inbox_files()
inbox_choice = None
if inbox_files:
    inbox_choice = st.sidebar.selectbox(
        "və ya inbox qovluğundan", ["—"] + [p.name for p in inbox_files], key="inbox_choice"
    )
st.sidebar.caption(f"Inbox qovluğu: {INBOX}")
st.sidebar.button("Müvəqqəti faylları sil", on_click=clear_work,
                  help="Yüklənmiş xlsx və hazırlanmış CSV fayllarını serverdən silir, cari faylı bağlayır.")
if "_clear_msg" in st.session_state:
    st.sidebar.caption(st.session_state.pop("_clear_msg"))

source_path = None
display_name = ""
if upload is not None:
    source_path = save_upload(upload)
    display_name = upload.name
elif inbox_choice and inbox_choice != "—":
    source_path = INBOX / inbox_choice
    display_name = inbox_choice

st.title("Market Share Report → CSV")
if source_path is None or not source_path.exists():
    st.info("Soldan Market Share Report xlsx faylını yükləyin və ya inbox qovluğundan seçin.")
    st.stop()

stat = source_path.stat()
file_key = (str(source_path), stat.st_mtime, stat.st_size)
try:
    model = get_model(*file_key)
except ModelError as exc:
    st.error(str(exc))
    st.stop()

st.caption(f"Fayl: {display_name} · {stat.st_size / 1e6:.1f} MB · {len(model.tables)} cədvəl · {len(model.rels)} əlaqə")
for w in model.warnings:
    st.warning(w)

tab_export, tab_model, tab_check, tab_help = st.tabs(["Export", "Model", "Yoxlama", "Kömək"])

# --------------------------------------------------------------------------
# Export tab
# --------------------------------------------------------------------------
with tab_export:
    ss = st.session_state

    with st.expander("Profil (saxlanmış seçimlər)", expanded=False):
        profiles = engine.list_profiles(PROFILES)
        if profiles:
            pcol1, pcol2 = st.columns([3, 1])
            chosen = pcol1.selectbox("Profil", [p.stem for p in profiles], key="profile_pick")
            try:
                chosen_spec = engine.load_profile(PROFILES / f"{chosen}.json").to_dict()
                pcol2.button("Tətbiq et", on_click=apply_profile, args=(chosen_spec,))
            except Exception as exc:  # broken json
                pcol2.error(f"Oxunmadı: {exc}")
        else:
            st.caption("Hələ profil yoxdur. Seçimləri edib aşağıda saxlayın.")

    # ---- fact table
    counts = {t: model.row_count(t) for t in model.tables}
    default_fact = max(model.tables, key=lambda t: counts.get(t) or 0)
    if ss.get("fact") not in model.tables:
        ss["fact"] = default_fact
    fact = st.selectbox(
        "2. Əsas (fact) cədvəl", model.tables, key="fact",
        format_func=lambda t: f"{t}  ({counts[t]:,} sətir)" if counts.get(t) else t,
    )
    paths, _notes = model.paths(fact)
    reachable = [fact] + [t for t in model.tables if t in paths and t != fact]

    col_index = {}
    for t in reachable:
        for c in model.columns(t):
            col_index[cid(t, c)] = (t, c)
    measure_options = [cid(fact, c) for c in model.columns(fact) if model.is_numeric(fact, c)]
    all_ids = list(col_index)

    # ---- columns
    st.subheader("3. Sütunlar")
    keep_valid("measures", measure_options)
    keep_valid("dims", all_ids)
    text_ids = [i for i in all_ids if i not in set(measure_options)]
    st.button("Hamısını seç (mətn sütunları + rəqəm ölçüləri)", on_click=select_all, args=(text_ids, measure_options))
    measures = st.multiselect("Cəmlənəcək rəqəm sütunları (ölçülər)", measure_options, key="measures",
                              help="Fact cədvəlinin rəqəm sütunları. Qruplaşdırma açıqdırsa SUM alınır.")
    dim_options = [i for i in all_ids if i not in set(measures)]
    keep_valid("dims", dim_options)
    dims = st.multiselect("CSV sütunları (seçim sırası = CSV-də sıra)", dim_options, key="dims")

    selected = dims + measures
    if selected:
        with st.expander("CSV başlıqları", expanded=False):
            hcols = st.columns(3)
            for n, col_id in enumerate(selected):
                key = "hdr::" + col_id
                if key not in ss:
                    ss[key] = col_index[col_id][1]
                hcols[n % 3].text_input(col_id, key=key)

    # ---- filters
    st.subheader("4. Filtrlər (subcat və s.)")
    keep_valid("filter_cols", all_ids)
    filter_cols = st.multiselect("Filtr sütunları", all_ids, key="filter_cols")
    filters = []
    for fid in filter_cols:
        t, c = col_index[fid]
        values = get_values(*file_key, t, c)
        if len(values) <= MAX_OPTIONS:
            keep_valid("fv::" + fid, values)
            picked = st.multiselect(f"{fid} — {len(values)} dəyər", values, key="fv::" + fid)
        else:
            if "fvt::" + fid not in ss:
                ss["fvt::" + fid] = ""
            raw = st.text_area(f"{fid} — {len(values):,} dəyər var; hər sətirə bir dəyər yazın", key="fvt::" + fid)
            by_trimmed = {v.strip(): v for v in values}   # typed text -> exact model value
            picked = [by_trimmed.get(line.strip(), line) for line in raw.splitlines() if line.strip()]
            unknown = sorted(set(picked) - set(values))
            if unknown:
                st.warning(f"Modeldə tapılmayan dəyərlər: {', '.join(unknown[:10])}")
        if picked:
            filters.append({"table": t, "column": c, "values": picked})
        else:
            st.caption(f"{fid}: dəyər seçilməyib, filtr tətbiq olunmayacaq.")

    # ---- report anything the applied profile asked for that this workbook does not have
    req = ss.get("_profile_req")
    if req:
        missing = []
        if req["fact"] != fact:
            missing.append(f"fact cədvəli {req['fact']} (hazırda: {fact})")
        missing += [f"sütun {cid(c['table'], c['column'])}" for c in req["columns"]
                    if cid(c["table"], c["column"]) not in dims]
        missing += [f"ölçü {cid(req['fact'], m['column'])}" for m in req["measures"]
                    if cid(req["fact"], m["column"]) not in measures]
        applied = {cid(f["table"], f["column"]): set(f["values"]) for f in filters}
        for f in req["filters"]:
            fid = cid(f["table"], f["column"])
            wanted = [str(v) for v in f.get("values", [])]
            if fid not in applied:
                missing.append(f"FİLTR {fid} tətbiq olunmur")
            else:
                gone = [v for v in wanted if v not in applied[fid]]
                if gone:
                    missing.append(f"filtr {fid} dəyərləri: {', '.join(gone[:8])}")
        if missing:
            st.error("Tətbiq edilmiş profildən fərqlənir (faylda yoxdur və ya dəyişdirilib): " + "; ".join(missing))
            st.button("Fərqləri qəbul et", on_click=lambda: st.session_state.pop("_profile_req", None))

    # ---- options
    st.subheader("5. Format")
    for key, default in (("aggregate", True), ("row_count", False), ("zipped", True),
                         ("sep", list(SEPARATORS)[0]), ("decimal", ".")):
        if key not in ss:
            ss[key] = default
    if ss["sep"] not in SEPARATORS:
        ss["sep"] = list(SEPARATORS)[0]
    o1, o2, o3, o4 = st.columns(4)
    aggregate = o1.checkbox("Qruplaşdır və cəmlə", key="aggregate",
                            help="Açıq: seçilmiş sütunlar üzrə GROUP BY + SUM. Bağlı: fact cədvəlinin hər sətri ayrıca yazılır.")
    row_count = o1.checkbox("Sətir sayı sütunu əlavə et", key="row_count", disabled=not aggregate)
    sep_label = o2.selectbox("Ayırıcı", list(SEPARATORS), key="sep")
    decimal = o3.selectbox("Onluq işarəsi", [".", ","], key="decimal")
    zipped = o4.checkbox("ZIP kimi yaz", key="zipped")
    if ss.get("_out_name_src") != str(source_path) or "out_name" not in ss:
        ss["out_name"] = engine.safe_name(Path(display_name).stem)   # new file -> new default name
        ss["_out_name_src"] = str(source_path)
    out_name = st.text_input("Fayl adı", key="out_name")

    spec = ExportSpec(
        fact=fact,
        columns=[{"table": col_index[i][0], "column": col_index[i][1], "header": ss.get("hdr::" + i) or col_index[i][1]} for i in dims],
        measures=[{"column": col_index[i][1], "header": ss.get("hdr::" + i) or col_index[i][1]} for i in measures],
        filters=filters, aggregate=aggregate, row_count=row_count and aggregate,
        sep=SEPARATORS[sep_label], decimal=decimal, zipped=zipped,
    )
    if spec.sep == spec.decimal:
        st.warning("Ayırıcı və onluq işarəsi eynidir; fərqli seçin.")

    with st.expander("Bu seçimləri profil kimi saxla", expanded=False):
        pname = st.text_input("Profilin adı (məs. tmz, hjy, kgz)", key="profile_name")
        if st.button("Saxla", disabled=not pname.strip()):
            saved = engine.save_profile(PROFILES, pname, spec)
            st.success(f"Saxlandı: {saved.name}. Profil siyahısında növbəti kliklə görünəcək.")

    # ---- run
    if st.button("CSV hazırla", type="primary", disabled=not selected or spec.sep == spec.decimal):
        stem = engine.safe_name(out_name)
        target = EXPORTS / (f"{stem}.zip" if zipped else f"{stem}.csv")
        ss.pop("result", None)      # an interrupted run must not look like a finished one
        ss.pop("download", None)
        bar = st.progress(0.0, text="Başlayır…")

        def on_progress(done: int, total) -> None:
            frac = min(done / total, 1.0) if total else 0.0
            bar.progress(frac, text=f"{done:,} sətir oxundu")

        try:
            result = model.export(spec, target, inner_name=f"{stem}.csv", progress=on_progress)
        except ExportError as exc:
            bar.empty()
            st.error(str(exc))
        except Exception as exc:
            bar.empty()
            st.error(f"Export alınmadı: {type(exc).__name__}: {exc}")
        else:
            bar.empty()
            ss["result"] = {
                "path": result.path, "rows_read": result.rows_read, "rows_written": result.rows_written,
                "sums": result.sums, "warnings": result.warnings, "seconds": result.seconds,
                "source": display_name,
            }
            ss.pop("download", None)

    res = ss.get("result")
    if res and Path(res["path"]).exists():
        rpath = Path(res["path"])
        size_mb = rpath.stat().st_size / 1e6
        st.success(f"Hazırdır: {rpath.name} · {size_mb:.1f} MB · {res['rows_written']:,} sətir "
                   f"({res['rows_read']:,} fact sətri oxundu, {res['seconds']:.0f} san) · mənbə: {res['source']}")
        for w in res["warnings"]:
            st.warning(w)
        if res["sums"]:
            st.dataframe(pd.DataFrame({"Ölçü": list(res["sums"]), "Cəm": list(res["sums"].values())}), hide_index=True)
        st.caption(f"Serverdəki yeri: {rpath}")
        loaded = ss.get("download")
        if not (loaded and loaded[0] == str(rpath) and loaded[1] == rpath.stat().st_mtime):
            if size_mb <= AUTO_DOWNLOAD_MB or st.button(f"Endirmə üçün yüklə ({size_mb:.0f} MB yaddaşa oxunacaq)"):
                ss["download"] = (str(rpath), rpath.stat().st_mtime, rpath.read_bytes())
                loaded = ss["download"]
            else:
                loaded = None
        if loaded:
            st.download_button("Endir", data=loaded[2], file_name=rpath.name,
                               mime="application/zip" if rpath.suffix == ".zip" else "text/csv")

# --------------------------------------------------------------------------
# Model tab
# --------------------------------------------------------------------------
with tab_model:
    st.subheader("Cədvəllər")
    st.dataframe(pd.DataFrame({
        "Cədvəl": model.tables,
        "Sətir": [model.row_count(t) for t in model.tables],
        "Sütun": [len(model.columns(t)) for t in model.tables],
    }), hide_index=True)
    st.subheader("Əlaqələr")
    rel_df = model.relationships_frame()
    if rel_df.empty:
        st.caption("Modeldə əlaqə yoxdur (tək düz cədvəl).")
    else:
        st.dataframe(rel_df, hide_index=True)
    st.subheader("Sütunlar")
    pick = st.selectbox("Cədvəl", model.tables, key="model_table")
    st.dataframe(pd.DataFrame({
        "Sütun": model.columns(pick),
        "Tip": [model.dtype(pick, c) for c in model.columns(pick)],
    }), hide_index=True)
    if st.button("İlk 100 sətri göstər"):
        try:
            st.dataframe(model.preview(pick, 100))
        except Exception as exc:
            st.error(f"Oxunmadı: {type(exc).__name__}: {exc}")
    st.subheader("DAX ölçüləri (yalnız mətn; hesablanmır)")
    mdf = model.measures_frame()
    if mdf.empty:
        st.caption("Ölçü tapılmadı və ya bu fayl formatında oxunmur.")
    else:
        st.dataframe(mdf, hide_index=True)

# --------------------------------------------------------------------------
# Check tab: compare with a DAX Studio export
# --------------------------------------------------------------------------
with tab_check:
    st.write("DAX Studio ilə aldığınız CSV-ni yükləyin: sətir sayı və rəqəm sütunlarının cəmi "
             "son hazırlanan nəticə ilə müqayisə olunur. Sətirlərin sırası fərqli ola bilər, ona görə cəmlər tutuşdurulur.")
    c1, c2 = st.columns(2)
    ref_sep = SEPARATORS[c1.selectbox("Etalon CSV ayırıcısı", list(SEPARATORS), key="ref_sep")]
    ref_dec = c2.selectbox("Etalon CSV onluq işarəsi", [".", ","], key="ref_dec")
    ref = st.file_uploader("Etalon CSV", type=["csv"], key="ref_csv")
    if ref is not None and st.button("Müqayisə et"):
        try:
            ref.seek(0)
            ref_rows, ref_sums = engine.summarize_csv(ref, sep=ref_sep, decimal=ref_dec)
        except Exception as exc:
            st.error(f"Etalon oxunmadı: {type(exc).__name__}: {exc}")
        else:
            last = st.session_state.get("result")
            st.write(f"Etalon: {ref_rows:,} sətir." + (f" Son nəticə: {last['rows_written']:,} sətir." if last else ""))
            mine = last["sums"] if last else {}
            names = list(dict.fromkeys(list(ref_sums) + list(mine)))
            table = pd.DataFrame({
                "Sütun": names,
                "Etalon cəmi": [ref_sums.get(n) for n in names],
                "Bu tətbiqin cəmi": [mine.get(n) for n in names],
            })
            table["Fərq"] = table["Bu tətbiqin cəmi"] - table["Etalon cəmi"]
            st.dataframe(table, hide_index=True)
            st.caption("Başlıqlar eyni adlanmalıdır ki, sətirlər üst-üstə düşsün. "
                       "Etalonda Table[Column] formatındadırsa, CSV başlıqlarını ona uyğun adlandırın.")

# --------------------------------------------------------------------------
with tab_help:
    st.markdown(
        """
**Necə işləyir**

1. Soldan aylıq xlsx faylını yükləyin.
2. Fact cədvəli avtomatik seçilir (ən çox sətri olan). Lazımdırsa dəyişin.
3. CSV-də olacaq sütunları və cəmlənəcək rəqəm sütunlarını seçin. Əlaqəli lookup cədvəllərinin sütunları da siyahıdadır.
4. Subcat və digər filtrləri seçin.
5. **CSV hazırla** düyməsini basın, sonra **Endir**.
6. Seçimləri profil kimi saxlayın: növbəti ay faylı yükləyib profili tətbiq etmək kifayətdir.

**Bilməli olduqlarınız**

- Bu tətbiq DAX işlətmir. Sütunlar modelin cədvəllərindən birbaşa oxunur, əlaqələr üzrə birləşdirilir, rəqəmlər SUM ilə cəmlənir.
  Modeldəki DAX ölçüləri (pay %, fərqli say və s.) hesablanmır.
- İlk dəfə nəticəni **Yoxlama** vərəqində DAX Studio CSV-si ilə tutuşdurun.
- Boş (null) dəyəri olan Boolean sütunları kitabxana `True` kimi oxuya bilər.
- Fayllar yalnız bu serverin `work` qovluğunda saxlanır; **Müvəqqəti faylları sil** onları təmizləyir.
"""
    )
