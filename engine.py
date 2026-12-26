"""Power Pivot (xlsx) -> flat CSV engine.

No Streamlit imports here: this module only needs pandas and pbixray, so it can
also be used from a plain script or a scheduled job.

pbixray does not evaluate DAX. This module rebuilds the usual "flat export"
query instead: fact table rows, joined to the lookup tables through the model's
relationships, filtered by column values, optionally grouped with SUM.
"""
from __future__ import annotations

import io
import json
import os
import re
import time
import uuid
import zipfile
from collections import deque
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, Iterator, List, Optional, Tuple

import numpy as np
import pandas as pd
from pandas.api import types as pdt
from pbixray import PBIXRay

try:  # present in pbixray >= 0.15
    from pbixray import NoEmbeddedModelError
except ImportError:  # pragma: no cover
    class NoEmbeddedModelError(RuntimeError):
        pass

CHUNK_ROWS = 250_000
REAGG_ROWS = 2_000_000
NUMERIC_TYPES = {"int64", "float64", "Int64", "Float64"}
INTEGER_TYPES = {"int64", "Int64", "bool", "boolean"}


class ModelError(Exception):
    """The workbook could not be opened as a Power Pivot model."""


class ExportError(Exception):
    """The export specification is invalid for this model."""


def cid(table: str, column: str) -> str:
    """Display id of a column, DAX style: Table[Column]."""
    return f"{table}[{column}]"


@dataclass(frozen=True)
class Rel:
    """Many-to-one relationship: from_table (many side) -> to_table (lookup)."""
    from_table: str
    from_col: str
    to_table: str
    to_col: str


@dataclass
class ExportSpec:
    fact: str
    columns: List[dict] = field(default_factory=list)   # {table, column, header}
    measures: List[dict] = field(default_factory=list)  # {column, header} (fact table, summed)
    filters: List[dict] = field(default_factory=list)   # {table, column, values:[str]}
    aggregate: bool = True
    row_count: bool = False
    sep: str = ","
    decimal: str = "."
    zipped: bool = True

    def to_dict(self) -> dict:
        return {
            "fact": self.fact, "columns": self.columns, "measures": self.measures,
            "filters": self.filters, "aggregate": self.aggregate,
            "row_count": self.row_count, "sep": self.sep, "decimal": self.decimal,
            "zipped": self.zipped,
        }

    @staticmethod
    def from_dict(d: dict) -> "ExportSpec":
        return ExportSpec(
            fact=str(d.get("fact", "")),
            columns=[dict(x) for x in d.get("columns", [])],
            measures=[dict(x) for x in d.get("measures", [])],
            filters=[dict(x) for x in d.get("filters", [])],
            aggregate=bool(d.get("aggregate", True)),
            row_count=bool(d.get("row_count", False)),
            sep=str(d.get("sep", ",")),
            decimal=str(d.get("decimal", ".")),
            zipped=bool(d.get("zipped", True)),
        )


@dataclass
class ExportResult:
    path: str
    rows_read: int
    rows_written: int
    sums: Dict[str, float]
    warnings: List[str]
    seconds: float


# --------------------------------------------------------------------------
# value normalisation helpers
# --------------------------------------------------------------------------
def _to_int_or_float(s: pd.Series) -> pd.Series:
    try:
        return s.astype("Int64")
    except (TypeError, ValueError):
        return s.astype("float64")


def _coerce(s: pd.Series, declared: Optional[str]) -> pd.Series:
    """Declared-integer columns become nullable Int64.

    pbixray returns them as float64 (or object) whenever nulls are present, and a
    left join upcasts int64 to float64, which would print 2024 as "2024.0".
    """
    if declared in ("int64", "Int64"):
        return _to_int_or_float(pd.to_numeric(s, errors="coerce"))
    return s


def as_str(s: pd.Series, declared: Optional[str] = None) -> pd.Series:
    """Deterministic per-value text form, used for filter values.

    The same value must give the same text whether it is formatted as part of a
    whole column or of one chunk, so the declared model type decides the form.
    """
    if isinstance(s.dtype, pd.CategoricalDtype):
        s = s.astype("string")
    if pdt.is_datetime64_any_dtype(s):
        txt = s.dt.strftime("%Y-%m-%d %H:%M:%S").astype("string")
        return txt.str.replace(r" 00:00:00$", "", regex=True)
    if declared in INTEGER_TYPES or pdt.is_bool_dtype(s) or pdt.is_integer_dtype(s):
        num = pd.to_numeric(s, errors="coerce")
        return _to_int_or_float(num).astype("string")
    if declared in NUMERIC_TYPES or pdt.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce").astype("float64").astype("string")
    return s.astype("string")


def _norm_key(s: pd.Series) -> pd.Series:
    """Bring a join key to a dtype that merges reliably (Int64/float64/string/datetime)."""
    if isinstance(s.dtype, pd.CategoricalDtype):
        s = s.astype("string")
    if pdt.is_datetime64_any_dtype(s):
        return s
    if pdt.is_bool_dtype(s):
        return s.astype("Int64")
    if pdt.is_numeric_dtype(s):
        return _to_int_or_float(s)
    if pdt.is_object_dtype(s):
        num = pd.to_numeric(s, errors="coerce")
        if int(num.notna().sum()) == int(s.notna().sum()):
            return _to_int_or_float(num)
        return s.astype("string")
    return s.astype("string")


def _kind(s: pd.Series) -> str:
    if pdt.is_datetime64_any_dtype(s):
        return "dt"
    if pdt.is_numeric_dtype(s):
        return "num"
    return "str"


def _align_keys(left: pd.Series, right: pd.Series, what: str) -> Tuple[pd.Series, pd.Series]:
    kl, kr = _kind(left), _kind(right)
    if kl == kr:
        if kl == "num" and str(left.dtype) != str(right.dtype):
            return left.astype("float64"), right.astype("float64")
        return left, right
    if "dt" in (kl, kr):
        raise ExportError(f"Əlaqə açarlarının tipi uyğun deyil ({what}): tarix və qeyri-tarix.")
    return left.astype("string"), right.astype("string")


def _merge_lookup(left: pd.DataFrame, fk: str, lookup: pd.DataFrame, how: str, what: str) -> pd.DataFrame:
    lk = lookup.rename(columns={"__key": "__lk"})
    lkey, rkey = _align_keys(left[fk], lk["__lk"], what)
    left = left.assign(**{fk: lkey})
    lk = lk.assign(__lk=rkey)
    merged = left.merge(lk, left_on=fk, right_on="__lk", how=how, sort=False)
    return merged.drop(columns=[fk, "__lk"])


# --------------------------------------------------------------------------
# model wrapper
# --------------------------------------------------------------------------
class Model:
    def __init__(self, path, on_disk: bool = False, temp_dir: Optional[str] = None):
        self.path = str(path)
        try:
            self.px = PBIXRay(self.path, on_disk=on_disk, temp_dir=temp_dir)
        except NoEmbeddedModelError as e:
            raise ModelError("Bu faylda Power Pivot data modeli yoxdur (xl/model/item.data tapılmadı).") from e
        except FileNotFoundError as e:
            raise ModelError(f"Fayl tapılmadı: {self.path}") from e
        except Exception as e:  # corrupt / unsupported container
            raise ModelError(f"Model oxuna bilmədi: {type(e).__name__}: {e}") from e

        schema = self.px.schema
        self.tables: List[str] = [str(t) for t in list(self.px.tables)]
        self._dtype: Dict[Tuple[str, str], str] = {}
        self._cols: Dict[str, List[str]] = {t: [] for t in self.tables}
        for row in schema.itertuples(index=False):
            t, c = str(row.TableName), str(row.ColumnName)
            self._dtype[(t, c)] = str(row.PandasDataType)
            self._cols.setdefault(t, []).append(c)
        self.warnings: List[str] = []
        self.rels: List[Rel] = self._read_rels()
        self._rowcount: Dict[str, Optional[int]] = {}

    # ---- metadata -------------------------------------------------------
    def columns(self, table: str) -> List[str]:
        return list(self._cols.get(table, []))

    def dtype(self, table: str, column: str) -> str:
        return self._dtype.get((table, column), "object")

    def is_numeric(self, table: str, column: str) -> bool:
        return self.dtype(table, column) in NUMERIC_TYPES

    def has(self, table: str, column: str) -> bool:
        return (table, column) in self._dtype

    def _read_rels(self) -> List[Rel]:
        df = self.px.relationships
        need = {"FromTableName", "FromColumnName", "ToTableName", "ToColumnName"}
        if df is None or df.empty or not need.issubset(set(df.columns)):
            return []
        rels: List[Rel] = []
        seen = set()
        self._active: Dict[Rel, bool] = {}
        for row in df.to_dict("records"):
            vals = [row.get(k) for k in ("FromTableName", "FromColumnName", "ToTableName", "ToColumnName")]
            if not all(isinstance(v, str) and v for v in vals):
                continue
            ft, fc, tt, tc = vals
            card = str(row.get("Cardinality", "M:1"))
            if card == "1:M":
                ft, fc, tt, tc = tt, tc, ft, fc
            elif card == "M:M":
                self.warnings.append(f"Many-to-many əlaqə nəzərə alınmadı: {cid(ft, fc)} ↔ {cid(tt, tc)}")
                continue
            if not self.has(ft, fc) or not self.has(tt, tc):
                self.warnings.append(f"Əlaqənin sütunu modeldə tapılmadı: {cid(ft, fc)} → {cid(tt, tc)}")
                continue
            rel = Rel(ft, fc, tt, tc)
            if rel not in seen:
                seen.add(rel)
                rels.append(rel)
                self._active[rel] = bool(row.get("IsActive", False))
        # When two relationships link the same pair of tables and exactly one is
        # flagged active, prefer it. The flag is not fully reliable for xlsx
        # models, so it is only a tiebreaker; the choice is reported as a warning.
        pairs: Dict[Tuple[str, str], List[Rel]] = {}
        for r in rels:
            pairs.setdefault((r.from_table, r.to_table), []).append(r)
        demoted = set()
        for group in pairs.values():
            active = [r for r in group if self._active.get(r)]
            if len(group) > 1 and len(active) == 1:
                demoted.update(r for r in group if r is not active[0])
        return [r for r in rels if r not in demoted] + [r for r in rels if r in demoted]

    def relationships_frame(self) -> pd.DataFrame:
        return pd.DataFrame(
            [{"Çox tərəf (fact)": cid(r.from_table, r.from_col), "Bir tərəf (lookup)": cid(r.to_table, r.to_col),
              "IsActive (fayldakı işarə)": self._active.get(r, False)}
             for r in self.rels]
        )

    def measures_frame(self) -> pd.DataFrame:
        try:
            df = self.px.dax_measures
            return df.copy() if df is not None else pd.DataFrame()
        except Exception:
            return pd.DataFrame()

    def row_count(self, table: str) -> Optional[int]:
        """Row count without decoding data (private pbixray API, guarded)."""
        if table in self._rowcount:
            return self._rowcount[table]
        n: Optional[int] = None
        try:
            src = self.px._metadata.source
            sdf = src.schema_df
            row = sdf[sdf["TableName"] == table].iloc[0]
            total = sum(int(s["records"]) for s in src.get_segment_meta(row))
            n = total if total > 0 else None
        except Exception:
            n = None
        self._rowcount[table] = n
        return n

    def paths(self, fact: str) -> Tuple[Dict[str, List[Rel]], List[str]]:
        """Tables reachable from `fact` over many-to-one relationships (BFS)."""
        paths: Dict[str, List[Rel]] = {fact: []}
        notes: List[str] = []
        queue = deque([fact])
        while queue:
            cur = queue.popleft()
            for r in self.rels:
                if r.from_table != cur:
                    continue
                if r.to_table in paths:
                    if r.to_table != fact and r not in paths[r.to_table]:
                        used = paths[r.to_table][-1]
                        notes.append(
                            f"{r.to_table} cədvəlinə birdən çox yol var: {cid(used.from_table, used.from_col)} üzrə birləşdirildi, "
                            f"{cid(r.from_table, r.from_col)} əlaqəsi istifadə olunmadı. Power Pivot diaqramı ilə yoxlayın."
                        )
                    continue
                paths[r.to_table] = paths[cur] + [r]
                queue.append(r.to_table)
        return paths, notes

    # ---- data -----------------------------------------------------------
    def _load(self, table: str, cols: List[str]) -> pd.DataFrame:
        cols = list(dict.fromkeys(cols))
        df = self.px.get_table(table, columns=cols)
        if len(df.columns) == 0:
            return pd.DataFrame({c: pd.Series(dtype="object") for c in cols})
        return df

    def distinct_values(self, table: str, column: str) -> List[str]:
        df = self._load(table, [column])
        s = as_str(df[column], self.dtype(table, column)).dropna()
        return sorted(str(v) for v in s.unique())

    def preview(self, table: str, rows: int = 100) -> pd.DataFrame:
        for chunk in self.px.iter_table(table, chunk_size=rows, strings_as_categorical=False):
            return chunk
        return pd.DataFrame()

    # ---- export ---------------------------------------------------------
    def export(self, spec: ExportSpec, out_path, inner_name: str = "export.csv",
               progress: Optional[Callable[[int, Optional[int]], None]] = None) -> ExportResult:
        t0 = time.perf_counter()
        warnings: List[str] = []
        fact = spec.fact
        if fact not in self.tables:
            raise ExportError(f"Fact cədvəli modeldə yoxdur: {fact}")
        paths, notes = self.paths(fact)

        # ---- validate and index the spec
        out_ids: List[str] = []
        headers: List[str] = []
        out_cols: Dict[str, List[str]] = {}
        for c in spec.columns:
            t, col = str(c["table"]), str(c["column"])
            if not self.has(t, col):
                raise ExportError(f"Sütun modeldə yoxdur: {cid(t, col)}")
            if t not in paths:
                raise ExportError(f"{t} cədvəli {fact} ilə əlaqəli deyil: {cid(t, col)}")
            out_ids.append(cid(t, col))
            headers.append(str(c.get("header") or col))
            out_cols.setdefault(t, []).append(col)
        measure_ids: List[str] = []
        for m in spec.measures:
            col = str(m["column"])
            if not self.has(fact, col):
                raise ExportError(f"Ölçü sütunu modeldə yoxdur: {cid(fact, col)}")
            measure_ids.append(cid(fact, col))
            headers.append(str(m.get("header") or col))
            out_cols.setdefault(fact, []).append(col)
        all_ids = out_ids + measure_ids
        if not all_ids:
            raise ExportError("Heç bir sütun seçilməyib.")
        if len(set(all_ids)) != len(all_ids):
            raise ExportError("Eyni sütun iki dəfə seçilib (sütun və ölçü kimi).")
        if spec.aggregate and spec.row_count:
            headers = headers + ["rows"]
        dup = sorted({h for h in headers if headers.count(h) > 1})
        if dup:
            raise ExportError(f"CSV başlıqları təkrarlanır: {', '.join(dup)}")

        filters: Dict[str, Dict[str, set]] = {}
        for f in spec.filters:
            t, col = str(f["table"]), str(f["column"])
            values = {str(v) for v in f.get("values", [])}
            if not values:
                continue
            if not self.has(t, col):
                raise ExportError(f"Filtr sütunu modeldə yoxdur: {cid(t, col)}")
            if t not in paths:
                raise ExportError(f"{t} cədvəli {fact} ilə əlaqəli deyil (filtr): {cid(t, col)}")
            filters.setdefault(t, {}).setdefault(col, set()).update(values)

        # ---- join tree restricted to the tables actually needed
        needed = (set(out_cols) | set(filters)) - {fact}
        children: Dict[str, List[Rel]] = {}
        for t in sorted(needed):
            for r in paths[t]:
                lst = children.setdefault(r.from_table, [])
                if r not in lst:
                    lst.append(r)
        used_tables = {fact} | {r.to_table for lst in children.values() for r in lst}
        warnings.extend(n for n in notes if any(n.startswith(t + " ") for t in used_tables))

        def build_dim(table: str, key_col: str) -> Tuple[pd.DataFrame, bool, pd.Series]:
            crels = children.get(table, [])
            own_out = out_cols.get(table, [])
            own_filters = filters.get(table, {})
            load = [key_col] + own_out + list(own_filters) + [r.from_col for r in crels]
            df = self._load(table, load)
            all_keys = _norm_key(df[key_col]).dropna().drop_duplicates().reset_index(drop=True)
            filtered = False
            for col, allowed in own_filters.items():
                df = df[as_str(df[col], self.dtype(table, col)).isin(allowed)]
                filtered = True
            out = pd.DataFrame({"__key": _norm_key(df[key_col])}, index=df.index)
            for col in own_out:
                out[cid(table, col)] = _coerce(df[col], self.dtype(table, col))
            for i, r in enumerate(crels):
                out[f"__fk{i}"] = _norm_key(df[r.from_col])
            for i, r in enumerate(crels):
                child, child_filtered, _child_keys = build_dim(r.to_table, r.to_col)
                how = "inner" if child_filtered else "left"
                out = _merge_lookup(out, f"__fk{i}", child, how, f"{cid(r.from_table, r.from_col)} → {cid(r.to_table, r.to_col)}")
                filtered = filtered or child_filtered
            out = out[out["__key"].notna()]
            dups = out.duplicated("__key")
            if bool(dups.any()):
                warnings.append(
                    f"{cid(table, key_col)} açarı unikal deyil ({int(dups.sum())} təkrar sətir atıldı); nəticəni yoxlayın."
                )
                out = out[~dups]
            return out.reset_index(drop=True), filtered, all_keys

        direct = children.get(fact, [])
        lookups = []
        lookup_keys: List[pd.Series] = []
        for r in direct:
            lk, lk_filtered, lk_keys = build_dim(r.to_table, r.to_col)
            lookups.append((r, lk, lk_filtered))
            lookup_keys.append(lk_keys)
        unmatched = [0] * len(direct)

        fact_out = out_cols.get(fact, [])
        fact_filters = filters.get(fact, {})
        load_cols = list(dict.fromkeys(fact_out + list(fact_filters) + [r.from_col for r in direct]))
        total = self.row_count(fact)
        group_ids = out_ids
        rows_read = 0
        rows_written = 0
        sums = {mid: 0.0 for mid in measure_ids}
        partials: List[pd.DataFrame] = []
        partial_rows = 0

        value_cols = measure_ids + ["__rows"]

        def totals(df: pd.DataFrame) -> pd.DataFrame:
            # one row, built per column so integer columns stay integer
            return pd.DataFrame({c: [df[c].sum()] for c in value_cols})

        def reaggregate(frames: List[pd.DataFrame]) -> pd.DataFrame:
            df = pd.concat(frames, ignore_index=True)
            if group_ids:
                return df.groupby(group_ids, dropna=False, sort=False, observed=True)[value_cols].sum().reset_index()
            return totals(df)

        def finish(df: pd.DataFrame) -> pd.DataFrame:
            cols = all_ids + (["__rows"] if spec.aggregate and spec.row_count else [])
            df = df[cols].copy()
            df.columns = headers
            return df

        out_path = Path(out_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        measure_types = {cid(fact, str(m["column"])): self.dtype(fact, str(m["column"])) for m in spec.measures}
        # The sink writes to a temporary sibling and publishes it only on success, so
        # a failed or interrupted run never leaves a truncated file under the final name.
        with _atomic_target(out_path) as tmp_path, _open_sink(tmp_path, spec.zipped, inner_name) as fh:
            first = True
            chunks = self.px.iter_table(fact, columns=load_cols, chunk_size=CHUNK_ROWS, strings_as_categorical=False)
            for chunk in chunks:
                rows_read += len(chunk)
                for col, allowed in fact_filters.items():
                    chunk = chunk[as_str(chunk[col], self.dtype(fact, col)).isin(allowed)]
                out = pd.DataFrame(index=chunk.index)
                for col in fact_out:
                    out[cid(fact, col)] = _coerce(chunk[col], self.dtype(fact, col))
                for i, r in enumerate(direct):
                    out[f"__fk{i}"] = _norm_key(chunk[r.from_col])
                for i, (r, lk, lk_filtered) in enumerate(lookups):
                    what = f"{cid(r.from_table, r.from_col)} → {cid(r.to_table, r.to_col)}"
                    # fact keys that exist in no lookup row (before lookup filters)
                    lkey, rkey = _align_keys(out[f"__fk{i}"], lookup_keys[i], what)
                    unmatched[i] += int((lkey.notna() & ~lkey.isin(rkey)).sum())
                    how = "inner" if lk_filtered else "left"
                    out = _merge_lookup(out, f"__fk{i}", lk, how, what)
                for mid in measure_ids:
                    num = pd.to_numeric(out[mid], errors="coerce")
                    out[mid] = _coerce(num, measure_types.get(mid))
                    sums[mid] += float(num.sum())
                if spec.aggregate:
                    out["__rows"] = 1
                    if group_ids:
                        part = out.groupby(group_ids, dropna=False, sort=False, observed=True)[value_cols].sum().reset_index()
                    else:
                        part = totals(out)
                    partials.append(part)
                    partial_rows += len(part)
                    if partial_rows > REAGG_ROWS:
                        merged = reaggregate(partials)
                        partials = [merged]
                        partial_rows = len(merged)
                else:
                    res = finish(out)
                    res.to_csv(fh, index=False, header=first, sep=spec.sep, decimal=spec.decimal)
                    first = False
                    rows_written += len(res)
                if progress:
                    progress(rows_read, total)
            if spec.aggregate:
                if partials:
                    final = reaggregate(partials)
                else:
                    final = pd.DataFrame(columns=all_ids + ["__rows"])
                try:
                    if group_ids:
                        final = final.sort_values(group_ids, kind="stable", na_position="last")
                except Exception:
                    pass
                res = finish(final)
                res.to_csv(fh, index=False, header=True, sep=spec.sep, decimal=spec.decimal)
                rows_written = len(res)
            elif first:
                finish(pd.DataFrame(columns=all_ids)).to_csv(fh, index=False, header=True, sep=spec.sep)

        for i, r in enumerate(direct):
            if unmatched[i]:
                warnings.append(
                    f"{unmatched[i]:,} fact sətrinin {cid(r.from_table, r.from_col)} açarı {r.to_table} cədvəlində tapılmadı "
                    f"(bu sətirlərdə {r.to_table} sütunları boş qalır, {r.to_table} üzrə filtr varsa sətirlər düşür)."
                )
        named_sums = {headers[len(out_ids) + i]: sums[mid] for i, mid in enumerate(measure_ids)}
        return ExportResult(
            path=str(out_path), rows_read=rows_read, rows_written=rows_written,
            sums=named_sums, warnings=warnings, seconds=time.perf_counter() - t0,
        )


@contextmanager
def _atomic_target(final: Path) -> Iterator[Path]:
    """Yield a temporary sibling path; rename it onto `final` only if the block succeeds.

    BaseException is caught on purpose: Streamlit interrupts a running script with a
    BaseException subclass when the user touches a widget mid-export.
    """
    tmp = final.with_name(f"{final.name}.{uuid.uuid4().hex[:8]}.part")
    try:
        yield tmp
        os.replace(tmp, final)
    except BaseException:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise


@contextmanager
def _open_sink(path: Path, zipped: bool, inner_name: str) -> Iterator[io.TextIOBase]:
    """Text handle (UTF-8 with BOM, so Excel shows ə/ö/ü correctly) to a csv or a zip member."""
    if zipped:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            with zf.open(inner_name, "w", force_zip64=True) as raw:
                fh = io.TextIOWrapper(raw, encoding="utf-8-sig", newline="")
                try:
                    yield fh
                finally:
                    fh.flush()
                    fh.detach()
    else:
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:
            yield fh


# --------------------------------------------------------------------------
# "DAX Studio style" export: the flat file that used to be produced by hand
#   SUMMARIZECOLUMNS(<columns>, 'DateTable'[Date], year filter,
#                    "Vol", SUM(Database[kg]), "Val", SUM(Database[salesval]))
# --------------------------------------------------------------------------
STANDARD_COLUMNS = [
    "category_name", "subcat1", "subcat2", "subcat3", "subcat4", "subcat5", "subcat6",
    "weight", "Wg group", "firm", "firm2", "brand", "SKU",
    "channel", "region", "sales_directory", "retailer2", "coverage/rest",
]
VOL, VAL = "__vol", "__val"        # working names of the two sums, so a column called Vol or Val cannot clash
HIDDEN_COLUMNS = {"__xl_rownumber", "rownumber", "line_id", "source.name", "kg", "salesval",
                  "date", "date (year)", "date (quarter)", "date (month index)", "date (month)"}


def _ci(model: "Model", table: str) -> Dict[str, str]:
    """lower-case name -> real column name"""
    return {c.lower(): c for c in model.columns(table)}


def find_sales_table(model: "Model") -> Optional[str]:
    """The fact table: the one that has kg, salesval and date columns."""
    for t in model.tables:
        names = _ci(model, t)
        if {"kg", "salesval", "date"}.issubset(names):
            return t
    return None


def standard_columns(model: "Model", table: str) -> List[str]:
    names = _ci(model, table)
    return [names[c.lower()] for c in STANDARD_COLUMNS if c.lower() in names]


def optional_columns(model: "Model", table: str) -> List[str]:
    std = {c.lower() for c in STANDARD_COLUMNS}
    return [c for c in model.columns(table) if c.lower() not in std and c.lower() not in HIDDEN_COLUMNS]


def _as_datetime(s: pd.Series) -> pd.Series:
    if pdt.is_datetime64_any_dtype(s):
        return s
    num = pd.to_numeric(s, errors="coerce")
    if int(num.notna().sum()) == int(s.notna().sum()):      # Excel serial day numbers
        return pd.to_datetime(num, unit="D", origin="1899-12-30")
    return pd.to_datetime(s, errors="coerce")


def available_years(model: "Model", table: str) -> List[int]:
    date_col = _ci(model, table)["date"]
    d = _as_datetime(model._load(table, [date_col])[date_col]).dropna()
    return sorted(int(y) for y in d.dt.year.unique())


def _fmt_text(s: pd.Series) -> pd.Series:
    t = s.astype("string").fillna("").astype(object)
    return '"' + t.str.replace('"', '""', regex=False) + '"'


def _fmt_number(s: pd.Series) -> pd.Series:
    num = pd.to_numeric(s, errors="coerce").astype("float64")

    def one(v: float) -> str:
        if v != v:
            return ""
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        return repr(v)

    return num.map(one).astype(object)


def _fmt_date(s: pd.Series) -> pd.Series:
    d = _as_datetime(s)
    txt = d.dt.strftime("%Y-%m-%d %H:%M:%S").astype(object)
    return txt.where(d.notna(), "").map(lambda v: v + ".000" if v else "")


def export_dax_style(model: "Model", table: str, columns: List[str], years: List[int],
                     filters: Optional[Dict[str, List[str]]], out_path, inner_name: str = "export.csv",
                     zipped: bool = True,
                     progress: Optional[Callable[[float, str], None]] = None,
                     fast: bool = True) -> ExportResult:
    """Group the sales table by `columns` + date, sum kg -> Vol and salesval -> Val,
    drop rows with no sales, and write it the way DAX Studio writes a CSV.

    progress(fraction 0..1, label) is called through all phases: read, group, write.
    """
    t0 = time.perf_counter()

    def tell(fraction: float, label: str) -> None:
        if progress:
            progress(max(0.0, min(1.0, fraction)), label)

    tell(0.01, "Fayl açılır")
    names = _ci(model, table)
    for need in ("kg", "salesval", "date"):
        if need not in names:
            raise ExportError(f"{table} cədvəlində '{need}' sütunu yoxdur.")
    date_col, vol_col, val_col = names["date"], names["kg"], names["salesval"]
    columns = list(dict.fromkeys(columns))
    for c in columns:
        if not model.has(table, c):
            raise ExportError(f"Sütun modeldə yoxdur: {c}")
    if not years:
        raise ExportError("Ən azı bir il seçin.")
    year_set = {int(y) for y in years}
    flt = {c: {str(v) for v in vals} for c, vals in (filters or {}).items() if vals}
    for c in flt:
        if not model.has(table, c):
            raise ExportError(f"Filtr sütunu modeldə yoxdur: {c}")

    keys = columns + [date_col]
    load_cols = list(dict.fromkeys(keys + [vol_col, val_col] + list(flt)))
    total = model.row_count(table)
    rows_read = 0
    partials: List[pd.DataFrame] = []
    partial_rows = 0

    def aggregate(frames: List[pd.DataFrame]) -> pd.DataFrame:
        df = pd.concat(frames, ignore_index=True)
        # min_count=1: a group whose values are all empty stays empty (BLANK in DAX)
        return df.groupby(keys, dropna=False, sort=False, observed=True)[[VOL, VAL]].sum(min_count=1).reset_index()

    chunks = model.px.iter_table(table, columns=load_cols, chunk_size=CHUNK_ROWS, strings_as_categorical=False)
    for chunk in chunks:
        rows_read += len(chunk)
        dates = _as_datetime(chunk[date_col])
        keep = dates.dt.year.isin(year_set)
        for c, allowed in flt.items():
            keep &= as_str(chunk[c], model.dtype(table, c)).isin(allowed)
        chunk = chunk[keep]
        if len(chunk):
            work = pd.DataFrame(index=chunk.index)
            for c in columns:
                work[c] = _coerce(chunk[c], model.dtype(table, c))
            work[date_col] = dates[keep]
            work[VOL] = pd.to_numeric(chunk[vol_col], errors="coerce").astype("float64")
            work[VAL] = pd.to_numeric(chunk[val_col], errors="coerce").astype("float64")
            part = aggregate([work])
            partials.append(part)
            partial_rows += len(part)
            if partial_rows > REAGG_ROWS:
                merged = aggregate(partials)
                partials, partial_rows = [merged], len(merged)
        if total:
            tell(0.02 + 0.33 * min(rows_read / total, 1.0), f"Oxunur: {rows_read:,} / {total:,} sətir")
        else:
            tell(0.2, f"Oxunur: {rows_read:,} sətir")

    tell(0.37, "Qruplaşdırılır")
    if partials:
        final = aggregate(partials)
        final = final[final[VOL].notna() | final[VAL].notna()]
        try:
            final = final.sort_values(keys, kind="stable", na_position="last")
        except Exception:
            pass
        final = final.reset_index(drop=True)
    else:
        final = pd.DataFrame(columns=keys + [VOL, VAL])

    n_out = int(len(final))
    tell(0.42, f"CSV yazılır: 0 / {n_out:,} sətir")

    def head(name: str) -> str:
        if any(ch in name for ch in ',"\r\n'):
            return '"' + name.replace('"', '""') + '"'
        return name

    header = ",".join([head(c) for c in columns] + ["Date", "Vol", "Val"])
    numeric_cols = {c for c in columns if model.dtype(table, c) in NUMERIC_TYPES}

    # A column has few distinct values compared with its rows, so each distinct value is
    # turned into text once and the rows only look it up: (codes per row, text per code).
    # The text comes from the same _fmt_* functions, so the file is the same as before.
    lookups: Dict[str, Optional[Tuple[np.ndarray, np.ndarray]]] = {}
    if fast and n_out:
        for c in columns + [date_col]:
            col = final[c]
            lookups[c] = None
            if c == date_col:
                codes, uniq = pd.factorize(col, use_na_sentinel=True)
                texts = np.append(_fmt_date(pd.Series(uniq)).to_numpy(dtype=object), "")
            elif c in numeric_cols:
                codes, uniq = pd.factorize(col, use_na_sentinel=True)
                texts = np.append(_fmt_number(pd.Series(uniq)).to_numpy(dtype=object), "")
            elif pdt.is_object_dtype(col):
                codes, uniq = pd.factorize(col, use_na_sentinel=True)
                if not all(isinstance(v, str) for v in uniq):
                    continue                              # mixed values: keep the row-by-row path
                texts = np.append(_fmt_text(pd.Series(uniq, dtype=object)).to_numpy(dtype=object), '""')
            else:
                continue
            lookups[c] = (codes, texts)                   # code -1 (empty) reads the last slot

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with _atomic_target(out_path) as tmp_path, _open_sink(tmp_path, zipped, inner_name) as fh:
        fh.write(header + "\r\n")
        # format and write in slices, so progress moves steadily and memory stays low
        step = 50_000
        for start in range(0, n_out, step):
            piece = final.iloc[start:start + step]
            if fast:
                fields: List[list] = []
                for c in columns + [date_col]:
                    found = lookups.get(c)
                    if found is not None:
                        fields.append(found[1][found[0][start:start + step]].tolist())
                    elif c == date_col:
                        fields.append(_fmt_date(piece[c]).tolist())
                    else:
                        fields.append((_fmt_number(piece[c]) if c in numeric_cols else _fmt_text(piece[c])).tolist())
                fields.append(_fmt_number(piece[VOL]).tolist())
                fields.append(_fmt_number(piece[VAL]).tolist())
                fh.write("\r\n".join(map(",".join, zip(*fields))) + "\r\n")
            else:                                         # the original path, kept for comparison
                parts: List[pd.Series] = []
                for c in columns:
                    parts.append(_fmt_number(piece[c]) if c in numeric_cols else _fmt_text(piece[c]))
                parts.append(_fmt_date(piece[date_col]))
                parts.append(_fmt_number(piece[VOL]))
                parts.append(_fmt_number(piece[VAL]))
                lines = parts[0].str.cat(parts[1:], sep=",")
                fh.write("\r\n".join(lines.tolist()) + "\r\n")
            done = min(start + step, n_out)
            tell(0.42 + 0.57 * done / n_out, f"CSV yazılır: {done:,} / {n_out:,} sətir")
    tell(1.0, "Hazırdır")

    sums = {"Vol": float(final[VOL].sum()) if len(final) else 0.0,
            "Val": float(final[VAL].sum()) if len(final) else 0.0}
    return ExportResult(path=str(out_path), rows_read=rows_read, rows_written=int(len(final)),
                        sums=sums, warnings=[], seconds=time.perf_counter() - t0)


# --------------------------------------------------------------------------
# profiles and reconciliation
# --------------------------------------------------------------------------
def safe_name(name: str, default: str = "export") -> str:
    cleaned = re.sub(r"[^\w\-. ]+", "_", str(name), flags=re.UNICODE).strip(" .")
    return cleaned[:80] or default


def save_profile(folder, name: str, spec: ExportSpec) -> Path:
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{safe_name(name, 'profil')}.json"
    path.write_text(json.dumps(spec.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def load_profile(path) -> ExportSpec:
    return ExportSpec.from_dict(json.loads(Path(path).read_text(encoding="utf-8")))


def list_profiles(folder) -> List[Path]:
    folder = Path(folder)
    return sorted(folder.glob("*.json")) if folder.is_dir() else []


def summarize_csv(source, sep: str = ",", decimal: str = ".", chunk_rows: int = 200_000) -> Tuple[int, Dict[str, float]]:
    """Row count and per-column sums of a reference CSV (for comparing with DAX Studio output).

    A column counts as numeric when every non-empty value parses as a number.
    """
    rows = 0
    sums: Dict[str, float] = {}
    numeric_n: Dict[str, int] = {}
    nonnull_n: Dict[str, int] = {}
    reader = pd.read_csv(source, sep=sep, dtype=str, chunksize=chunk_rows, encoding="utf-8-sig", keep_default_na=False)
    for chunk in reader:
        rows += len(chunk)
        for col in chunk.columns:
            s = chunk[col].astype("string").str.strip()
            s = s[s != ""]
            if decimal != ".":
                s = s.str.replace(".", "", regex=False).str.replace(decimal, ".", regex=False)
            num = pd.to_numeric(s, errors="coerce")
            nonnull_n[col] = nonnull_n.get(col, 0) + int(len(s))
            numeric_n[col] = numeric_n.get(col, 0) + int(num.notna().sum())
            sums[col] = sums.get(col, 0.0) + float(num.sum())
    numeric = {c: v for c, v in sums.items() if nonnull_n.get(c, 0) > 0 and numeric_n.get(c) == nonnull_n.get(c)}
    return rows, numeric
