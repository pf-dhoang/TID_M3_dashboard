"""Local SQLite row cache. Oracle access is SELECT-only; no TTL snapshots."""
from __future__ import annotations

import hashlib
import json
import logging
import re
import sqlite3
from collections import defaultdict
from contextlib import nullcontext
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Mapping, Optional, Sequence, Tuple

LOG = logging.getLogger("m3_tid_dashboard")
CACHE_FORMAT = 1


def _json_default(value: Any) -> str:
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    raise TypeError("Unsupported cached database value: " + type(value).__name__)


def encode(value: Any) -> str:
    return json.dumps(value, default=_json_default, sort_keys=True,
                      ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def signature(value: Any) -> str:
    return hashlib.sha256(encode(value).encode("utf-8")).hexdigest()


def _key(value: Any) -> str:
    if value is None or not str(value).strip():
        raise ValueError("Cache source key is blank; use --no-cache to inspect the source")
    return str(value).strip()


def _name(value: str) -> str:
    value = value.strip().upper()
    if not re.fullmatch(r"[A-Z][A-Z0-9_$#]*(?:\.[A-Z][A-Z0-9_$#]*)?", value):
        raise ValueError("Invalid cache source identifier")
    return value


class RecordCache:
    def __init__(self, path: Path):
        self.path = path
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(str(path), timeout=60)
        self.db.execute("CREATE TABLE IF NOT EXISTS records (scope TEXT NOT NULL, "
                        "row_key TEXT NOT NULL, version TEXT, payload TEXT NOT NULL, "
                        "PRIMARY KEY(scope, row_key))")
        self.db.commit()

    def __enter__(self) -> "RecordCache":
        return self

    def __exit__(self, *args: Any) -> None:
        self.db.close()

    def sync(self, scope: str, index: Sequence[Tuple[str, Optional[str], Any]],
             fetch: Callable[[Optional[List[Any]]], Mapping[str, Mapping[str, Any]]],
             force: bool = False) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
        self.db.execute("BEGIN IMMEDIATE")
        try:
            return self._sync(scope, index, fetch, force)
        except Exception:
            self.db.rollback()
            raise

    def _sync(self, scope: str, index: Sequence[Tuple[str, Optional[str], Any]],
              fetch: Callable[[Optional[List[Any]]], Mapping[str, Mapping[str, Any]]],
              force: bool = False) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
        """Check every key/version; download only new/changed records.

        A missing source key deletes its cached row. No database watermark is
        used, so late inserts and changed old rows remain detectable.
        """
        current = {key: (version, raw_key) for key, version, raw_key in index}
        if len(current) != len(index):
            raise ValueError("Duplicate cache source keys; use --no-cache to inspect the source")
        previous = dict(self.db.execute("SELECT row_key, version FROM records WHERE scope=?", (scope,)))
        dirty = [key for key, (version, _) in current.items()
                 if force or version is None or key not in previous or previous[key] != version]
        removed = set(previous) - set(current)
        downloaded: Mapping[str, Mapping[str, Any]] = {}
        if dirty:
            # One full read is faster than hundreds of ID batches on first run.
            keys = None if len(dirty) == len(current) else [current[key][1] for key in dirty]
            downloaded = fetch(keys)  # Complete before touching the prior cache.
        updates = [(scope, key, current[key][0], encode(downloaded[key]))
                   for key in dirty if key in downloaded]
        disappeared = {key for key in dirty if key not in downloaded}
        with self.db:
            self.db.executemany("DELETE FROM records WHERE scope=? AND row_key=?",
                                [(scope, key) for key in removed | disappeared])
            self.db.executemany("INSERT INTO records(scope,row_key,version,payload) VALUES(?,?,?,?) "
                                "ON CONFLICT(scope,row_key) DO UPDATE SET "
                                "version=excluded.version,payload=excluded.payload", updates)
            # Read within the transaction so concurrent invocations cannot
            # prune this run's selected rows between the commit and the read.
            rows = [json.loads(payload) for (payload,) in self.db.execute(
                "SELECT payload FROM records WHERE scope=? ORDER BY row_key", (scope,))]
        stats = dict(checked=len(current), reused=len(current) - len(dirty),
                     downloaded=len(updates), removed=len(removed | (disappeared & set(previous))))
        return rows, stats


def _step(label: str, progress: Optional[Callable[[str], Any]]):
    return progress(label) if progress else nullcontext()


def _fetch(cursor: Any, query: str, binds: Any, label: str = "",
           progress: Optional[Callable[[str], Any]] = None) -> List[Dict[str, Any]]:
    with _step(label + " execute", progress):
        cursor.execute(query, binds)
    names = [column[0].upper() for column in cursor.description]
    rows = []
    with _step(label + " fetch", progress):
        while True:
            batch = cursor.fetchmany(5000)
            if not batch:
                break
            rows.extend(dict(zip(names, row)) for row in batch)
            if label:
                LOG.info("%s: %s index rows read", label, format(len(rows), ","))
    return rows


def change_marker(cursor: Any, table: str, prefix: str = "", override: str = "",
                  progress: Optional[Callable[[str], Any]] = None) -> List[str]:
    """Discover actual columns; never invent a LASTUPDATE field."""
    table = _name(table)
    with _step("M3 metadata " + table, progress):
        cursor.execute("SELECT * FROM " + table + " WHERE 1=0")
    columns = {column[0].upper() for column in cursor.description}
    if override:
        column = _name(override)
        if "." in column or column not in columns:
            raise ValueError("Configured TID_CACHE_UPDATE_COLUMN does not exist in TID")
        return [column]
    if prefix:
        candidates = [prefix + suffix for suffix in ("CHNO", "LMDT", "LMTM")]
        if candidates[0] in columns or all(c in columns for c in candidates[1:]):
            return [c for c in candidates if c in columns]
    else:
        for column in ("LASTUPDATE", "TS_LASTUPDATE", "LAST_UPDATE", "LAST_UPDATED", "UPDATED_AT", "TS_UPDATE"):
            if column in columns:
                return [column]
    try:
        with _step("M3 change-marker probe " + table, progress):
            cursor.execute("SELECT ORA_ROWSCN FROM " + table + " WHERE 1=0")
        return ["ORA_ROWSCN"]
    except Exception as exc:
        if not any(code in str(exc) for code in ("ORA-00904", "ORA-01446", "ORA-01732", "ORA-30657")):
            raise
    return []


def _scope(kind: str, context: Any, markers: Any) -> str:
    # Only a digest is stored. Connection strings/passwords are never stored
    # in SQLite payloads, logs, or the exported report.
    return kind + ":" + signature([CACHE_FORMAT, context, markers])


def _tid_rows(rows: Sequence[Mapping[str, Any]]) -> Dict[str, Mapping[str, Any]]:
    result = {_key(row.get("ID")): row for row in rows}
    if len(result) != len(rows):
        raise ValueError("TID ID is not unique; use --no-cache to inspect the source")
    return result


def sync_tid(cache: RecordCache, connect: Callable[[], Any],
             read_rows: Callable[[Optional[List[Any]]], List[Dict[str, Any]]],
             start: datetime, end: datetime, table: str, context: Any,
             force: bool = False, update_column: str = "",
             version_columns: Sequence[str] = ()) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    connection = connect()
    try:
        cursor = connection.cursor()
        try:
            markers = change_marker(cursor, table, override=update_column)
            if markers:
                # Results may change while a test session is still running.
                # Check these values as well, even when LASTUPDATE/TS_END stay the same.
                for column in version_columns:
                    column = _name(column)
                    if "." in column:
                        raise ValueError("TID version columns must be unqualified column names")
                    if column not in markers:
                        markers.append(column)
                selected = ["ID"] + [column + " AS CACHE_V%d" % i for i, column in enumerate(markers)]
                selected.append("TS_END AS CACHE_END")
                rows = _fetch(cursor, "SELECT " + ", ".join(selected) + " FROM " + _name(table) +
                              " WHERE TS_START >= ? AND TS_START < ? AND MONO IS NOT NULL", [start, end])
        finally:
            cursor.close()
    finally:
        connection.close()
    scope = _scope("tid", context, markers)
    if markers:
        index = [(_key(row["ID"]), signature([row.get("CACHE_V%d" % i) for i in range(len(markers))] +
                                           [row.get("CACHE_END")]) if row.get("CACHE_V0") is not None else None,
                  row["ID"]) for row in rows]
        result, stats = cache.sync(scope, index, lambda ids: _tid_rows(read_rows(ids)), force)
        stats["strategy"] = "ID + " + ",".join(markers) + " + TS_END"
    else:
        LOG.warning("TID has no usable change marker; verifying full source data to avoid missed updates")
        data = _tid_rows(read_rows(None))
        result, stats = cache.sync(scope, [(key, signature(row), key) for key, row in data.items()],
                                   lambda ids: data, force)
        stats["strategy"] = "Full source verification (no change marker)"
    LOG.info("TID cache: %s checked; %s reused; %s downloaded; %s removed; %s",
             stats["checked"], stats["reused"], stats["downloaded"], stats["removed"], stats["strategy"])
    return result, stats


def _m3_groups(rows: Sequence[Mapping[str, Any]]) -> Dict[str, Mapping[str, Any]]:
    groups: Dict[str, List[Mapping[str, Any]]] = defaultdict(list)
    for row in rows:
        groups[_key(row.get("MONO"))].append(row)
    return {key: dict(MONO=key, ROWS=group) for key, group in groups.items()}


def sync_m3(cache: RecordCache, connect: Callable[[], Any],
            read_rows: Callable[[Optional[List[Any]]], List[Dict[str, Any]]],
            query_builder: Callable[..., Any], schema: str, monos: Sequence[str],
            status_min: int, status_max: int, locations: Sequence[str], company: Optional[int],
            context: Any, force: bool = False,
            progress: Optional[Callable[[str], Any]] = None,
            connection: Any = None, batch_size: int = 500,
            configure_cursor: Optional[Callable[[Any], None]] = None) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    if not monos:
        return [], dict(checked=0, reused=0, downloaded=0, removed=0, strategy="No TID MOs")
    if not 1 <= batch_size <= 900:
        raise ValueError("M3 cache batch size must be between 1 and 900")
    total_batches = (len(monos) + batch_size - 1) // batch_size
    LOG.info("[2/5] M3 cache: checking %s unique MOs in %s batches", format(len(monos), ","), total_batches)
    owns_connection = connection is None
    if owns_connection:
        connection = connect()
    markers = {}
    try:
        marker_cursor = connection.cursor()
        try:
            # Metadata SELECT * may describe many wide columns. Do not
            # allocate the large data-fetch buffer for these zero-row probes.
            marker_cursor.arraysize = 1
            marker_cursor.prefetchrows = 1
            for alias, table, prefix in (("H", "MWOHED", "VH"), ("E", "MWOOPE", "VO"), ("M", "MITMAS", "MM")):
                markers[alias] = change_marker(marker_cursor, _name(schema) + "." + table, prefix, progress=progress)
                LOG.info("M3 %s change marker: %s", table, ", ".join(markers[alias]) or "full verification needed")
        finally:
            marker_cursor.close()
        indexed = []
        if all(markers.values()):
            cursor = connection.cursor()
            try:
                if configure_cursor:
                    configure_cursor(cursor)
                for offset in range(0, len(monos), batch_size):
                    chunk = monos[offset:offset + batch_size]
                    label = "M3 cache-index batch %d/%d (%d MOs)" % (offset // batch_size + 1, total_batches, len(chunk))
                    LOG.info("%s - checking changes", label)
                    query, binds = query_builder(schema, len(chunk), status_min, status_max, locations,
                                                 company, index_markers=markers)
                    binds.update({"mo_%d" % i: mono for i, mono in enumerate(chunk)})
                    indexed.extend(_fetch(cursor, query, binds, label, progress))
            finally:
                cursor.close()
    finally:
        if owns_connection:
            connection.close()
    scope = _scope("m3", context, markers)
    if all(markers.values()):
        with _step("M3 cache: compare versions and load changed MOs", progress):
            groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
            for row in indexed:
                groups[_key(row["MONO"])].append(row)
            index = [(key, signature(sorted(encode(row) for row in group))
                      if all(row.get("CACHE_H_0") is not None for row in group) else None, key)
                     for key, group in groups.items()]
            records, stats = cache.sync(scope, index, lambda keys: _m3_groups(read_rows(keys)), force)
        stats["strategy"] = "MO header + routing + product change markers"
    else:
        LOG.warning("M3 has no complete change-marker set; verifying full source data to avoid missed updates")
        data = _m3_groups(read_rows(None))
        index = [(key, signature(sorted(encode(row) for row in value["ROWS"])), key)
                 for key, value in data.items()]
        records, stats = cache.sync(scope, index, lambda keys: data, force)
        stats["strategy"] = "Full source verification (no change marker)"
    LOG.info("M3 cache: %s MOs checked; %s reused; %s downloaded; %s removed; %s",
             stats["checked"], stats["reused"], stats["downloaded"], stats["removed"], stats["strategy"])
    return [row for record in records for row in record["ROWS"]], stats
