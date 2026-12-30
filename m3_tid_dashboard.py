#!/usr/bin/env python3
"""Export a rolling 30-day M3/TID session dashboard and a real XLSX workbook.

M3 connection: same ALS_DB_* / EDWH_TABLE_SCHEMA settings as the supplied
MF1_MO40_Routing_Instructions.py. TID connection: same TID_* settings as
test_adaptor_usages.py. All database statements are SELECT statements.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import logging
import math
import os
import posixpath
import re
import sys
import tempfile
import webbrowser
import zipfile
from collections import Counter, defaultdict, deque
from contextlib import contextmanager
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from threading import Event, Thread
from time import perf_counter
from urllib.parse import quote
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple
from xml.sax.saxutils import escape
from xml.etree import ElementTree as ET

HERE = Path(__file__).resolve().parent
LOG = logging.getLogger("m3_tid_dashboard")
VERSION = "1.3.1"
DEFAULT_CACHE_DIR = Path(os.getenv("LOCALAPPDATA") or str(Path.home() / ".cache")) / "MX_TID_M3_dashboard"
DEFAULT_OUTPUT_DIR = Path(
    r"\\pfsg-netapp2.ap.p-f.biz\files\87-Manufacturing-Excellence\_Common"
    r"\04-M+S-SEA-DASH BOARD\Raw_data\TID_M3_dashboard"
)
_TID_CONNECTION_USED = ""  # Retained privately so later query errors can be redacted too.
LOCATION_LABELS = {"BT1": "BT1", "BT": "BT1", "MF1": "MF1", "SG1": "MF1", "SG": "MF1",
                   "VN1": "VN1", "VN": "VN1", "CZ2": "CZ", "CZ": "CZ",
                   "H": "H", "HU": "H", "MA1": "MHM", "MHM": "MHM"}
TID_RESULT_COLUMNS = ["TEST_PASSED", "TEST_FAILED", "TEST_REPAIRED", "TEST_REPEATED"]
TID_COLUMNS = ["ID", "MONO", "ITNO", "SYSTEMTYPE", "FIXTURES", "TESTINST", "TS_START", "TS_END"] + TID_RESULT_COLUMNS
M3_COLUMNS = ["COMPANY", "FACI", "WHLO", "MONO", "ITNO", "MO_STATUS", "PRODUCT_NAME", "MO_QTY",
              "OPN", "OPN_DESCRIPTION", "OPN_STATUS", "M3_TEST_PROGRAM"]
EXCLUDED_OPN_TERMS = ("MARRIAGE", "MERGING")
# M3 columns use light sky blue. Date/time fields split
# the two original TID timestamps, as clarified by the user.
COLUMNS = [
    dict(key="LOCATION", label="Location", source="M3", type="text", width=12),
    dict(key="MO_STATUS", label="MO Status", source="M3", type="number", width=12),
    dict(key="MONO", label="MONO", source="M3", type="text", width=18),
    dict(key="ITNO", label="ITNO", source="M3", type="text", width=16),
    dict(key="PRODUCT_NAME", label="Product Name", source="M3", type="text", width=34),
    dict(key="MO_QTY", label="MO Qty", source="M3", type="number", width=12),
    dict(key="TS_START_DAY", label="TS_START_DAY", source="TID", type="date", width=17),
    dict(key="TS_START_TIME", label="TS_START_TIME", source="TID", type="time", width=18),
    dict(key="TS_END_DAY", label="TS_END_DAY", source="TID", type="date", width=17),
    dict(key="TS_END_TIME", label="TS_END_TIME", source="TID", type="time", width=18),
    dict(key="SYSTEMTYPE", label="SYSTEMTYPE", source="TID", type="text", width=17),
    dict(key="FIXTURES", label="FIXTURES", source="TID", type="text", width=44),
    dict(key="TEST_PASSED", label="TEST-PASS", source="TID", type="number", width=15),
    dict(key="TEST_FAILED", label="TEST FAIL", source="TID", type="number", width=15),
    dict(key="TEST_REPAIRED", label="TEST-REPAIRED", source="TID", type="number", width=19),
    dict(key="TEST_REPEATED", label="TEST-REPEAT", source="TID", type="number", width=17),
    dict(key="OPN_DESCRIPTION", label="OPN Description", source="M3", type="text", width=28),
    dict(key="TESTINST", label="TESTINST", source="TID", type="text", width=25),
    dict(key="OPN_STATUS", label="OPN Status", source="M3", type="number", width=14),
]
REVIEW_COLUMNS = [
    dict(key=k, label=label, source=("TID" if k in TID_COLUMNS else "Report" if k == "REASON" else "M3"), type="text", width=width)
    for k, label, width in [
        ("REASON", "Reason", 54), ("ID", "TID ID", 16), ("MONO", "MONO", 18),
        ("ITNO", "ITNO", 16), ("TESTINST", "TID TESTINST", 25), ("TS_START", "TID TS_START", 24),
        ("LOCATION", "M3 FACI / WHLO", 26), ("OPN", "M3 OPN candidates", 25),
        ("M3_TEST_PROGRAM", "M3 program candidates", 44), ("OPN_STATUS", "M3 OPN Status candidates", 28),
    ]
]


def clean(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    return str(value).replace("\u00a0", " ").strip()


def identifier(value: Any) -> str:
    """Trim padded database CHARs and Excel's numeric '.0'; preserve zeros."""
    result = clean(value).upper()
    return re.sub(r"^([0-9]+)\.0+$", r"\1", result)


def numeric(value: Any) -> Optional[Any]:
    if not clean(value):
        return None
    try:
        number = Decimal(clean(value))
        if not number.is_finite():
            return None
        return int(number) if number == number.to_integral_value() else float(number)
    except InvalidOperation:
        return None


def load_env(path: Path) -> None:
    """Reuse existing environment settings; never log secret values."""
    if not path.exists():
        return
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key, value = key.strip(), value.strip()
        if key.startswith("export "):
            key = key[7:].strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        os.environ.setdefault(key, value)


def safe_database_error(exc: Exception, connection_string: str = "") -> str:
    """Remove Oracle NUL padding and redact known passwords before logging."""
    message = str(exc).replace("\x00", "")
    if "HYC00" in message and "SQLSetConnectAttr" in message:
        return ("HYC00 / SQLSetConnectAttr: the Oracle ODBC driver rejected an optional "
                "connection attribute. Use the same DSN and driver as the working TID script. "
                "This version does not request readonly, autocommit or timeout overrides.")
    connections = (os.getenv("TID_CONNECTION_STRING", ""), connection_string, _TID_CONNECTION_USED)
    secrets = [os.getenv("ALS_DB_PASSWORD", ""), *connections]
    for value in connections:
        match = re.search(r"(?:^|;)\s*(?:PWD|PASSWORD)\s*=\s*(\{(?:[^}]|}})*\}|[^;]*)", value, re.I)
        if match:
            password = match[1]
            if password.startswith("{") and password.endswith("}"):
                password = password[1:-1].replace("}}", "}")
            secrets.append(password)
    for secret in sorted({s for s in secrets if s}, key=len, reverse=True):
        message = message.replace(secret, "[redacted]")
    return message


def sql_name(value: str, qualified: bool = False) -> str:
    pattern = r"[A-Z][A-Z0-9_$#]*"
    if qualified:
        pattern += r"(?:\.[A-Z][A-Z0-9_$#]*)?"
    value = value.strip().upper()
    if not re.fullmatch(pattern, value):
        raise ValueError("Invalid database table/schema name")
    return value


def parse_offset(value: str) -> timezone:
    if value.lower() == "local":
        return datetime.now().astimezone().tzinfo  # type: ignore[return-value]
    match = re.fullmatch(r"([+-])(\d{2}):(\d{2})", value)
    if not match or int(match[2]) > 14 or int(match[3]) > 59:
        raise ValueError("TID_UTC_OFFSET must be +07:00, +00:00, or local")
    minutes = int(match[2]) * 60 + int(match[3])
    if minutes > 14 * 60:
        raise ValueError("TID_UTC_OFFSET is outside the supported range")
    return timezone(timedelta(minutes=minutes if match[1] == "+" else -minutes))


def timestamp(value: Any, tz: timezone) -> Optional[datetime]:
    if value is None or not clean(value):
        return None
    if isinstance(value, datetime):
        result = value
    elif isinstance(value, date):
        result = datetime.combine(value, time())
    else:
        raw = clean(value).replace("Z", "+00:00")
        try:
            result = datetime.fromisoformat(raw)
        except ValueError:
            return None
    return result.astimezone(tz).replace(tzinfo=None) if result.tzinfo else result


def configure_logging(output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    handlers = [logging.StreamHandler(sys.stdout),
                logging.FileHandler(output_dir / "m3_tid_dashboard.log", encoding="utf-8")]
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        datefmt="%Y-%m-%d %H:%M:%S", handlers=handlers, force=True)


@contextmanager
def progress_stage(label: str, interval: float = 15.0):
    """Keep the current Oracle stage visible while its call is blocking."""
    started = perf_counter()
    stopped = Event()
    LOG.info("%s - started", label)

    def heartbeat() -> None:
        while not stopped.wait(interval):
            LOG.info("%s - still waiting (%.1f seconds elapsed)", label, perf_counter() - started)

    worker = Thread(target=heartbeat, name="m3-progress", daemon=True)
    worker.start()
    completed = False
    try:
        yield
        completed = True
    finally:
        stopped.set()
        worker.join(timeout=1.0)
        LOG.info("%s - %s (%.2f seconds)", label, "done" if completed else "stopped", perf_counter() - started)


def open_tid_connection() -> Any:
    global _TID_CONNECTION_USED
    try:
        import pyodbc  # type: ignore
    except ImportError as exc:
        raise RuntimeError("Missing pyodbc. Install requirements.txt with the selected Python.") from exc
    connection_string = os.getenv("TID_CONNECTION_STRING", "DSN=ODSSG_64bit").strip()
    if not connection_string:
        raise ValueError("TID_CONNECTION_STRING is empty")
    _TID_CONNECTION_USED = connection_string
    LOG.info("TID ODBC: plain connection; optional connection attribute overrides disabled")
    try:
        # Match test_adaptor_usages.py. Older Oracle ODBC drivers can reject
        # readonly/login-timeout settings or connection.timeout with HYC00
        # from SQLSetConnectAttr. All TID statements below remain SELECTs.
        return pyodbc.connect(connection_string)
    except Exception as exc:
        if "ORA-01017" in str(exc):
            raise RuntimeError(
                "TID authentication failed (ORA-01017). Oracle rejected the login. "
                "Check UID/PWD and DSN in TID_CONNECTION_STRING in .env / environment. Use the TID account "
                "from the working test_adaptor_usages.py configuration. "
                "No automatic login retry was made."
            ) from None
        raise RuntimeError("TID connection failed: " + safe_database_error(exc, connection_string)) from None


def read_tid_database(start: datetime, end: datetime, table: str,
                      ids: Optional[Sequence[Any]] = None) -> List[Dict[str, Any]]:
    query = """SELECT {columns} FROM {table}
               WHERE TS_START >= ? AND TS_START < ? AND MONO IS NOT NULL""".format(
        columns=", ".join(TID_COLUMNS), table=sql_name(table, qualified=True))
    LOG.info("[1/5] TID: %s <= TS_START < %s", start, end)
    if ids is not None and not ids:
        return []
    rows = []
    connection = open_tid_connection()
    try:
        cursor = connection.cursor()
        try:
            cursor.arraysize = 5000
            chunks = [None] if ids is None else [ids[i:i + 500] for i in range(0, len(ids), 500)]
            for chunk in chunks:
                extra = "" if chunk is None else " AND ID IN (" + ",".join("?" for _ in chunk) + ")"
                cursor.execute(query + extra, [start, end] + ([] if chunk is None else list(chunk)))
                names = [c[0].upper() for c in cursor.description]
                while True:
                    batch = cursor.fetchmany(5000)
                    if not batch:
                        break
                    rows.extend(dict(zip(names, row)) for row in batch)
                    LOG.info("TID rows read: %s", format(len(rows), ","))
        finally:
            cursor.close()
    finally:
        connection.close()
    return rows


def build_m3_query(schema: str, mono_count: int, status_min: int, status_max: int,
                   locations: Sequence[str], company: Optional[int],
                   index_markers: Optional[Mapping[str, Sequence[str]]] = None) -> Tuple[str, Dict[str, Any]]:
    """Bind values only; table names must pass sql_name. No MO date restriction."""
    schema = sql_name(schema)
    binds: Dict[str, Any] = {"status_min": status_min, "status_max": status_max}
    markers = ",".join(":mo_%d" % i for i in range(mono_count))
    where_extra = ""
    if company is not None:
        where_extra += " AND H.VHCONO = :company"
        binds["company"] = company
    if locations:
        sites = ",".join(":site_%d" % i for i in range(len(locations)))
        where_extra += " AND (H.VHFACI IN ({0}) OR H.VHWHLO IN ({0}))".format(sites)
        binds.update({"site_%d" % i: site for i, site in enumerate(locations)})
    select_columns = """H.VHCONO AS COMPANY, H.VHFACI AS FACI, H.VHWHLO AS WHLO,
               H.VHMFNO AS MONO, H.VHPRNO AS ITNO,
               H.VHWHST AS MO_STATUS, H.VHORQA AS MO_QTY,
               (SELECT MAX(M.MMITDS) FROM {schema}.MITMAS M
                 WHERE M.MMCONO = H.VHCONO AND M.MMITNO = H.VHPRNO) AS PRODUCT_NAME,
               E.VOOPNO AS OPN, E.VOOPDS AS OPN_DESCRIPTION,
               E.VOWOST AS OPN_STATUS, E.VODOID AS M3_TEST_PROGRAM""".format(schema=schema)
    product_join = ""
    if index_markers:
        selected = ["H.VHCONO AS COMPANY", "H.VHFACI AS FACI", "H.VHWHLO AS WHLO",
                    "H.VHMFNO AS MONO", "H.VHPRNO AS ITNO", "H.VHWHST AS MO_STATUS", "E.VOOPNO AS OPN"]
        for alias in ("H", "E", "M"):
            selected.extend(alias + "." + sql_name(column) + " AS CACHE_%s_%d" % (alias, i)
                            for i, column in enumerate(index_markers[alias]))
        select_columns = ", ".join(selected)
        product_join = ("LEFT JOIN {schema}.MITMAS M ON M.MMCONO=H.VHCONO "
                        "AND M.MMITNO=H.VHPRNO").format(schema=schema)
    query = """
        SELECT {select_columns}
          FROM {schema}.MWOHED H
          LEFT JOIN {schema}.MWOOPE E
            ON E.VOCONO = H.VHCONO AND E.VOFACI = H.VHFACI
           AND E.VOMFNO = H.VHMFNO AND E.VOPRNO = H.VHPRNO
           AND TRIM(E.VODOID) IS NOT NULL
          {product_join}
         WHERE H.VHMFNO IN ({markers})
           AND H.VHWHST BETWEEN :status_min AND :status_max
           {where_extra}
         {order_by}
    """.format(schema=schema, markers=markers, where_extra=where_extra,
               select_columns=select_columns, product_join=product_join,
               order_by="" if index_markers else "ORDER BY H.VHCONO, H.VHFACI, H.VHWHLO, H.VHMFNO, E.VOOPNO")
    return query, binds


def open_m3_connection() -> Any:
    required = ("ALS_DB_USER", "ALS_DB_PASSWORD", "ALS_DB_HOST", "ALS_DB_SERVICE_NAME")
    missing = [key for key in required if not os.getenv(key, "").strip()]
    if missing:
        raise ValueError("Missing .env settings: " + ", ".join(missing))
    LOG.info("[2/5] M3: loading Oracle driver/client")
    try:
        import oracledb  # type: ignore
    except ImportError as exc:
        raise RuntimeError("Missing oracledb. Install requirements.txt with the selected Python.") from exc
    client_dir = os.getenv("ORACLE_CLIENT_LIB_DIR", "").strip()
    if client_dir:
        with progress_stage("M3 Oracle client initialization"):
            oracledb.init_oracle_client(lib_dir=client_dir)
    service = os.environ["ALS_DB_SERVICE_NAME"].strip()
    dsn = oracledb.makedsn(os.environ["ALS_DB_HOST"].strip(),
                          int(os.getenv("ALS_DB_PORT", "1521")), service_name=service)
    with progress_stage("M3 Oracle connection"):
        connection = oracledb.connect(user=os.environ["ALS_DB_USER"].strip(),
                                      password=os.environ["ALS_DB_PASSWORD"], dsn=dsn)
    try:
        connection.call_timeout = int(os.getenv("DB_QUERY_TIMEOUT", "600")) * 1000
        LOG.info("M3 Oracle connection ready; per-call timeout: %s seconds", connection.call_timeout // 1000)
        return connection
    except Exception:
        connection.close()
        raise


def m3_batch_size() -> int:
    value = int(os.getenv("M3_BATCH_SIZE", "900"))
    if not 1 <= value <= 900:
        raise ValueError("M3_BATCH_SIZE must be between 1 and 900")
    return value


def configure_m3_cursor(cursor: Any) -> None:
    value = int(os.getenv("M3_FETCH_ROWS", "5000"))
    if not 100 <= value <= 20000:
        raise ValueError("M3_FETCH_ROWS must be between 100 and 20000")
    # fetchmany(5000) alone does not set the driver's internal fetch buffer.
    # Set this before the first data execute on this Oracle cursor.
    cursor.arraysize = value
    # Keep the driver's normal prefetch policy for variable-sized result sets.
    LOG.info("M3 fetch buffers: arraysize=%s, prefetchrows=%s", cursor.arraysize,
             getattr(cursor, "prefetchrows", "driver default"))


def read_m3_database(tid_rows: Sequence[Mapping[str, Any]], status_min: int, status_max: int,
                     locations: Sequence[str], company: Optional[int],
                     monos_override: Optional[Sequence[str]] = None,
                     connection: Any = None) -> List[Dict[str, Any]]:
    monos = (list(monos_override) if monos_override is not None else
             sorted({identifier(r.get("MONO")) for r in tid_rows
                     if identifier(r.get("MONO")) not in ("", "0") and identifier(r.get("ITNO"))}))
    if not monos:
        LOG.info("[2/5] No TID MO numbers to look up")
        return []
    schema = sql_name(os.getenv("EDWH_TABLE_SCHEMA", "PFODS"))
    LOG.info("[2/5] M3: %s distinct MOs; MO Status %d through %d inclusive",
             format(len(monos), ","), status_min, status_max)
    rows = []
    batch_size = m3_batch_size()
    owns_connection = connection is None
    if owns_connection:
        connection = open_m3_connection()
    try:
        cursor = connection.cursor()
        try:
            configure_m3_cursor(cursor)
            for offset in range(0, len(monos), batch_size):
                chunk = monos[offset:offset + batch_size]
                label = "M3 detail batch %d/%d (%d MOs)" % (offset // batch_size + 1, (len(monos) + batch_size - 1) // batch_size, len(chunk))
                query, binds = build_m3_query(schema, len(chunk), status_min, status_max, locations, company)
                binds.update({"mo_%d" % i: value for i, value in enumerate(chunk)})
                with progress_stage(label + " execute"):
                    cursor.execute(query, binds)
                names = [c[0].upper() for c in cursor.description]
                with progress_stage(label + " fetch"):
                    while True:
                        batch = cursor.fetchmany(5000)
                        if not batch:
                            break
                        rows.extend(dict(zip(names, row)) for row in batch)
                        LOG.info("%s: %s total routing rows read", label, format(len(rows), ","))
                LOG.info("M3 lookup: %s / %s MOs; %s routing rows read",
                         format(min(offset + batch_size, len(monos)), ","), format(len(monos), ","),
                         format(len(rows), ","))
        finally:
            cursor.close()
    finally:
        if owns_connection:
            connection.close()
    return rows


def read_records(path: Path, sheet_name: Optional[str] = None) -> List[Dict[str, Any]]:
    """Offline testing with raw TID and M3 exports. XLSX support is read-only."""
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as f:
            return [{clean(k).upper(): v for k, v in row.items()} for row in csv.DictReader(f)]
    if path.suffix.lower() == ".json":
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        if not isinstance(data, list):
            raise ValueError("JSON input must contain a list of row objects")
        return [{clean(k).upper(): v for k, v in row.items()} for row in data]
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Offline input must be .xlsx, .csv, or .json")
    try:
        from openpyxl import load_workbook  # read-only input, never workbook authoring
    except ImportError as exc:
        raise RuntimeError("Reading XLSX input requires openpyxl") from exc
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook[sheet_name] if sheet_name else workbook.worksheets[0]
        iterator = sheet.iter_rows(values_only=True)
        header = [clean(c).upper() for c in next(iterator, ())]
        if not header:
            raise ValueError("The input sheet is empty: " + str(path))
        if len(set(h for h in header if h)) != len([h for h in header if h]):
            raise ValueError("Offline input must have unique column headers")
        return [{k: v for k, v in zip(header, row) if k} for row in iterator if any(v is not None for v in row)]
    finally:
        workbook.close()


def canonical_m3(rows: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    aliases = {
        "MONO": ("MONO", "MO_NO", "ORDER_NO", "VHMFNO"),
        "ITNO": ("ITNO", "PRODUCT", "ITEM", "VHPRNO"),
        "MO_STATUS": ("MO_STATUS", "MO STATUS", "VHWHST"),
        "PRODUCT_NAME": ("PRODUCT_NAME", "PRODUCT NAME", "PRODUCT DESCRIPTION", "MMITDS"),
        "MO_QTY": ("MO_QTY", "MO QTY", "ORDER_QTY", "VHORQA"),
        "OPN": ("OPN", "OP_NO", "VOOPNO"),
        "OPN_DESCRIPTION": ("OPN_DESCRIPTION", "OPN DESCRIPTION", "OP_NAME", "VOOPDS"),
        "OPN_STATUS": ("OPN_STATUS", "OPN STATUS", "VOWOST"),
        "M3_TEST_PROGRAM": ("M3_TEST_PROGRAM", "DOCS_ID", "PLAN_TEST_PROGRAMS", "VODOID"),
        "COMPANY": ("COMPANY", "CONO", "VHCONO"),
        "FACI": ("FACI", "VHFACI"), "WHLO": ("WHLO", "VHWHLO"),
    }
    if rows:
        required = ("MONO", "ITNO", "MO_STATUS", "PRODUCT_NAME", "MO_QTY",
                    "OPN_DESCRIPTION", "OPN_STATUS", "M3_TEST_PROGRAM")
        missing = [k for k in required if not any(a in rows[0] for a in aliases[k])]
        if missing:
            raise ValueError("Missing M3 columns: " + ", ".join(missing))
    return [{key: next((row[a] for a in names if a in row), None) for key, names in aliases.items()}
            for row in rows]


def program_text(value: Any) -> str:
    result = re.sub(r"\s+", "", clean(value).upper())
    result = re.split(r"[/\\]", result)[-1]
    return re.sub(r"\.(?:PAR|SEQ|TXT)$", "", result)


def program_key(value: Any) -> str:
    """Match 908 revisions, retaining the revision and preferring exact text.

    Examples: 908-A4M0E, 908-A4M0_E and 908-A4M0_E-P have the same
    revision key. 908-A4M0_D must never match revision E. Unknown program
    formats only match their exact normalized text.
    """
    raw = program_text(value)
    match = re.fullmatch(r"T?(908-[A-Z0-9]{4})(.*)", raw)
    if not match:
        return raw
    tail = re.sub(r"_(?:EN|DE|CZ|HU|VN|FR)$", "", match[2])
    if tail in ("", "_", "__") or tail.startswith("__-"):
        revision = ""
    else:
        index = re.fullmatch(r"_?([A-Z])(?:[-_].*)?", tail)
        if not index:
            return raw
        revision = index[1]
    return match[1] + ":" + (revision or "__")


def programs_match(left: Any, right: Any) -> bool:
    if not program_key(left) or program_key(left) != program_key(right):
        return False
    # A stage suffix provided on BOTH sides must also agree. A plain M3
    # document code has no stage, whereas a TID program may end in -P / -F.
    pattern = r"^T?908-[A-Z0-9]{4}_?[A-Z]-([A-Z0-9]+)(?:$|[-_])"
    lstage, rstage = re.match(pattern, program_text(left)), re.match(pattern, program_text(right))
    return not (lstage and rstage and lstage[1] != rstage[1])


def joined(values: Sequence[Any]) -> str:
    return "; ".join(dict.fromkeys(clean(v) for v in values if clean(v)))


def status_value(values: Sequence[Any]) -> Any:
    numbers = list(dict.fromkeys(numeric(v) for v in values if numeric(v) is not None))
    if len(numbers) == 1:
        return numbers[0]
    return "; ".join(str(n) for n in sorted(numbers))


def location_label(faci: Any, whlo: Any) -> str:
    for value in (faci, whlo):
        if identifier(value) in LOCATION_LABELS:
            return LOCATION_LABELS[identifier(value)]
    return identifier(faci) or identifier(whlo)


def expand_locations(value: str) -> List[str]:
    requested = [s.strip().upper() for s in value.split(",") if s.strip()]
    result = list(requested)
    for site in requested:
        label = LOCATION_LABELS.get(site, site)
        result.extend(raw for raw, shown in LOCATION_LABELS.items() if shown == label)
    return list(dict.fromkeys(result))


def build_report(tid_rows: Sequence[Mapping[str, Any]], m3_rows: Sequence[Mapping[str, Any]],
                 start: datetime, end: datetime, tz: timezone, status_min: int, status_max: int,
                 locations: Sequence[str] = (), company: Optional[int] = None) -> Dict[str, Any]:
    if tid_rows:
        required = ("MONO", "ITNO", "SYSTEMTYPE", "FIXTURES", "TESTINST", "TS_START", "TS_END")
        missing = [k for k in required if k not in tid_rows[0]]
        if missing:
            raise ValueError("Missing TID columns: " + ", ".join(missing))
    m3_rows = canonical_m3(m3_rows)
    # TID has no facility/company. Never choose one of several M3 headers
    # arbitrarily when the same MONO / ITNO appears at multiple locations.
    index: Dict[Tuple[str, str], Dict[Tuple[str, ...], List[Mapping[str, Any]]]] = defaultdict(lambda: defaultdict(list))
    for row in m3_rows:
        state = numeric(row.get("MO_STATUS"))
        if state is None or not status_min <= state <= status_max:
            continue
        if company is not None and identifier(row.get("COMPANY")) != str(company):
            continue
        if locations and not ({identifier(row.get("FACI")), identifier(row.get("WHLO"))} & set(locations)):
            continue
        key = (identifier(row.get("MONO")), identifier(row.get("ITNO")))
        header = tuple(identifier(row.get(c)) for c in ("COMPANY", "FACI", "WHLO", "MONO", "ITNO"))
        index[key][header].append(row)
    report_rows, details, review = [], [], []
    counts: Counter = Counter()
    for tid_index, tid in enumerate(tid_rows):
        ts_start, ts_end = timestamp(tid.get("TS_START"), tz), timestamp(tid.get("TS_END"), tz)
        if ts_start is None:
            counts["invalid_ts_start"] += 1
            continue
        if not start <= ts_start < end:
            counts["outside_window"] += 1
            continue
        counts["tid_in_window"] += 1
        key = (identifier(tid.get("MONO")), identifier(tid.get("ITNO")))
        if key[0] in ("", "0") or not key[1]:
            counts["invalid_mo_item"] += 1
            reason, headers = "Missing usable TID MONO / ITNO", {}
        else:
            headers = index.get(key, {})
            reason = ("No M3 MO / item with selected MO Status / location" if not headers
                      else "Multiple M3 companies / locations for the same MONO / ITNO" if len(headers) > 1 else "")
        if reason:
            counts["not_exported"] += 1
            if headers:
                counts["ambiguous_header"] += 1
            else:
                counts["no_eligible_header"] += 1
            review.append(dict(REASON=reason, ID=identifier(tid.get("ID")), MONO=key[0], ITNO=key[1],
                               TESTINST=clean(tid.get("TESTINST")), TS_START=ts_start.isoformat(sep=" "),
                               LOCATION=joined([" / ".join(h[:3]) for h in headers])))
            continue
        header_key, operations = next(iter(headers.items()))
        header = operations[0]
        code = program_text(tid.get("TESTINST"))
        # Exact match wins before 908 document/program-format normalization.
        matches = [r for r in operations if code and program_text(r.get("M3_TEST_PROGRAM")) == code]
        match_kind = "exact"
        if not matches:
            matches = [r for r in operations if programs_match(tid.get("TESTINST"), r.get("M3_TEST_PROGRAM"))]
            match_kind = "revision"
        unique = {}
        for r in matches:
            signature = tuple(identifier(r.get(k)) for k in ("OPN", "OPN_DESCRIPTION", "OPN_STATUS", "M3_TEST_PROGRAM"))
            unique[signature] = r
        matches = list(unique.values())
        eligible = []
        for operation in matches:
            description = clean(operation.get("OPN_DESCRIPTION"))
            if not description or any(term in description.upper() for term in EXCLUDED_OPN_TERMS):
                excluded_description = "blank" if not description else "marriage_or_merging"
                counts["excluded_opn_description"] += 1
                counts["excluded_opn_description_" + excluded_description] += 1
            else:
                eligible.append(operation)
        if not eligible:
            if not matches:
                counts["excluded_opn_description"] += 1
                counts["excluded_opn_description_blank"] += 1
            counts["not_exported"] += 1
            continue
        issue = ""
        if len(eligible) > 1:
            counts["multiple_operations"] += 1
        if clean(tid.get("TS_END")) and ts_end is None:
            issue = joined([issue, "Invalid TID TS_END"])
        if ts_end and ts_end < ts_start:
            issue = joined([issue, "TID TS_END is earlier than TS_START"])
        counts["dashboard_sessions"] += 1
        tid_id = identifier(tid.get("ID"))
        session_key = "tid:" + tid_id if tid_id else "input:" + str(tid_index)
        for operation in eligible:
            row = dict(
                LOCATION=location_label(header.get("FACI"), header.get("WHLO")),
                MO_STATUS=numeric(header.get("MO_STATUS")), MONO=identifier(header.get("MONO")),
                ITNO=identifier(header.get("ITNO")), PRODUCT_NAME=clean(header.get("PRODUCT_NAME")),
                MO_QTY=numeric(header.get("MO_QTY")),
                TS_START_DAY=ts_start.strftime("%Y-%m-%d"), TS_START_TIME=ts_start.strftime("%H:%M:%S"),
                TS_END_DAY=ts_end.strftime("%Y-%m-%d") if ts_end else "",
                TS_END_TIME=ts_end.strftime("%H:%M:%S") if ts_end else "",
                SYSTEMTYPE=clean(tid.get("SYSTEMTYPE")), FIXTURES=clean(tid.get("FIXTURES")),
                OPN_DESCRIPTION=clean(operation.get("OPN_DESCRIPTION")),
                TESTINST=clean(tid.get("TESTINST")), OPN_STATUS=status_value([operation.get("OPN_STATUS")]),
            )
            # TID results repeat on each matched OPN row; never add or allocate them.
            row.update({key: tid.get(key) for key in TID_RESULT_COLUMNS})
            report_rows.append(row)
            details.append(dict(location=row["LOCATION"], raw_location=" / ".join(h for h in header_key[1:3] if h),
                                mo_key="|".join(header_key), issue=issue,
                                opn=clean(operation.get("OPN")), tid_id=tid_id,
                                session_key=session_key, match=match_kind))
            if issue:
                review.append(dict(REASON=issue, ID=tid_id, MONO=key[0], ITNO=key[1],
                                   TESTINST=row["TESTINST"], TS_START=ts_start.isoformat(sep=" "),
                                   LOCATION=details[-1]["raw_location"], OPN=clean(operation.get("OPN")),
                                   M3_TEST_PROGRAM=clean(operation.get("M3_TEST_PROGRAM")),
                                   OPN_STATUS=clean(operation.get("OPN_STATUS"))))
    # Each row keeps exactly one TID session and one matched M3 operation.
    order = sorted(range(len(report_rows)), key=lambda i: (
        report_rows[i]["TS_START_DAY"], report_rows[i]["TS_START_TIME"], report_rows[i]["MONO"]), reverse=True)
    report_rows, details = [report_rows[i] for i in order], [details[i] for i in order]
    counts["dashboard_rows"] = len(report_rows)
    return dict(columns=COLUMNS, rows=report_rows, details=details, review=review,
                meta=dict(version=VERSION, row_grain="tid_session_operation", window_start=start.isoformat(sep=" "),
                          window_end=end.isoformat(sep=" "), timezone=str(tz),
                          status_min=status_min, status_max=status_max,
                          locations=list(locations), company=company, counts=dict(counts),
                          generated=datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S")))


def xml_text(value: Any) -> str:
    # XML 1.0 character set. Write all literal strings as inlineStr, so values
    # starting with '=' are never interpreted as workbook formulas.
    result = "".join(c for c in str(value) if c in "\t\r\n" or
                     0x20 <= ord(c) <= 0xD7FF or 0xE000 <= ord(c) <= 0xFFFD or
                     0x10000 <= ord(c) <= 0x10FFFF)
    return escape(result[:32767], {'"': "&quot;"})


def excel_col(index: int) -> str:
    result = ""
    while index:
        index, mod = divmod(index - 1, 26)
        result = chr(65 + mod) + result
    return result


def make_xlsx(report: Mapping[str, Any]) -> bytes:
    """Portable OOXML export, using the same stdlib approach as the reference.

    No Excel installation, COM, Node, JavaScript CDN, or web service is needed
    on the user's Windows machine. The bundled XML stylesheet is shared with
    the browser exporter so both exports preserve light sky blue M3 columns.
    """
    rows = report["rows"]
    sheets = [("Dashboard", COLUMNS, rows)]
    if report.get("review"):
        sheets.append(("Join review", REVIEW_COLUMNS, report["review"]))
    output = io.BytesIO()
    base = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + ''.join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i
                             for i in range(1, len(sheets) + 1)) + '</Types>')
        z.writestr("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", '<workbook ' + base + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + ''.join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (xml_text(s[0]), i, i) for i, s in enumerate(sheets, 1))
                   + '</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i)
                             for i in range(1, len(sheets) + 1))
                   + '<Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", (HERE / "xlsx_styles.xml").read_text(encoding="utf-8"))
        for sheet_id, (_, columns, data) in enumerate(sheets, 1):
            if len(data) > 1048575:
                raise ValueError("More rows than Excel allows. Reduce --days or select --locations.")
            last = excel_col(len(columns))
            # Stream the large worksheet directly to the ZIP rather than
            # keeping a second full XML copy in memory.
            with z.open("xl/worksheets/sheet%d.xml" % sheet_id, "w") as raw:
                def put(text: str) -> None:
                    raw.write(text.encode("utf-8"))
                put('<worksheet ' + base + '><dimension ref="A1:%s%d"/>' % (last, len(data) + 1)
                    + '<sheetViews><sheetView workbookViewId="0" showGridLines="0">'
                    '<pane xSplit="4" ySplit="1" topLeftCell="E2" activePane="bottomRight" state="frozen"/>'
                    '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="22"/><cols>')
                for i, column in enumerate(columns, 1):
                    put('<col min="%d" max="%d" width="%s" customWidth="1"/>' % (i, i, column["width"]))
                put('</cols><sheetData><row r="1" ht="30" customHeight="1">')
                for i, column in enumerate(columns, 1):
                    style = 1 if column["source"] == "M3" else 2
                    put('<c r="%s1" s="%d" t="inlineStr"><is><t>%s</t></is></c>' %
                        (excel_col(i), style, xml_text(column["label"])))
                put('</row>')
                for n, row in enumerate(data, 2):
                    lines = max([1] + [max(1, math.ceil(len(clean(row.get(c["key"]))) / max(8, c["width"] - 2)))
                                          for c in columns if c["type"] == "text"])
                    put('<row r="%d" ht="%s" customHeight="1">' % (n, min(409, max(22, lines * 14))))
                    for i, column in enumerate(columns, 1):
                        value = row.get(column["key"])
                        style = 3 if column["source"] == "M3" else 4
                        kind = column["type"]
                        if value is not None and value != "" and kind == "date":
                            value = (date.fromisoformat(str(value)) - date(1899, 12, 30)).days
                            style = 5
                        elif value is not None and value != "" and kind == "time":
                            moment = time.fromisoformat(str(value))
                            value = (moment.hour * 3600 + moment.minute * 60 + moment.second) / 86400
                            style = 6
                        elif kind == "number" and numeric(value) is not None:
                            value = numeric(value)
                            style = 7 if column["source"] == "M3" else 8
                            if isinstance(value, float) and not value.is_integer():
                                style = 9 if column["source"] == "M3" else 10
                        address = excel_col(i) + str(n)
                        if value is None or value == "":
                            put('<c r="%s" s="%d"/>' % (address, style))
                        elif isinstance(value, (int, float, Decimal)):
                            put('<c r="%s" s="%d"><v>%s</v></c>' % (address, style, value))
                        else:
                            put('<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' %
                                (address, style, xml_text(value)))
                    put('</row>')
                put('</sheetData><autoFilter ref="A1:%s%d"/></worksheet>' % (last, len(data) + 1))
    return output.getvalue()


def safe_json(value: Any) -> str:
    return (json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
            .replace("&", "\\u0026").replace("<", "\\u003c").replace(">", "\\u003e"))


def excel_dashboard_values(xlsx_bytes: bytes) -> List[List[Any]]:
    """Stream displayed values from the Excel Dashboard, without openpyxl/COM."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as z:
        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = workbook.find(ns + "sheets")
        selected = next((s for s in sheets if s.get("name") == "Dashboard"), None) if sheets is not None else None
        if selected is None:
            raise ValueError("Excel source must contain a Dashboard sheet")
        relations = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = next((r.get("Target", "") for r in relations if r.get("Id") == selected.get(rel_ns + "id")), "")
        sheet_path = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
        properties = workbook.find(ns + "workbookPr")
        epoch = datetime(1904, 1, 1) if properties is not None and properties.get("date1904") in ("1", "true") else datetime(1899, 12, 30)
        strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            with z.open("xl/sharedStrings.xml") as stream:
                for _, node in ET.iterparse(stream, events=("end",)):
                    if node.tag == ns + "si":
                        strings.append("".join(t.text or "" for t in node.iter(ns + "t")))
                        node.clear()
        result: List[List[Any]] = []
        positions: Optional[List[int]] = None
        with z.open(sheet_path) as stream:
            for _, node in ET.iterparse(stream, events=("end",)):
                if node.tag != ns + "row":
                    continue
                cells: Dict[int, Any] = {}
                for cell in node.findall(ns + "c"):
                    letters = re.match(r"[A-Z]+", cell.get("r", ""))
                    if not letters:
                        continue
                    index = 0
                    for letter in letters[0]:
                        index = index * 26 + ord(letter) - 64
                    kind, value_node = cell.get("t"), cell.find(ns + "v")
                    raw = value_node.text if value_node is not None else None
                    if kind == "inlineStr":
                        value = "".join(t.text or "" for t in cell.iter(ns + "t"))
                    elif kind == "s":
                        value = strings[int(raw)] if raw is not None else ""
                    elif kind in ("str", "d", "e"):
                        value = raw or ""
                    else:
                        value = numeric(raw) if raw is not None else None
                    cells[index - 1] = value
                if positions is None:
                    headers = {clean(value).upper(): index for index, value in cells.items()}
                    missing = [c["label"] for c in COLUMNS if c["label"].upper() not in headers]
                    if missing:
                        message = "Missing Excel Dashboard headers: " + ", ".join(missing)
                        if any(c["label"] in missing for c in COLUMNS if c["key"] in TID_RESULT_COLUMNS):
                            message += (". Run run_M3_TID_Dashboard.bat once to download the TID test results "
                                        "and generate an updated Excel before using --html-from-excel.")
                        raise ValueError(message)
                    positions = [headers[c["label"].upper()] for c in COLUMNS]
                elif any(value is not None and value != "" for value in cells.values()):
                    row = []
                    for column, index in zip(COLUMNS, positions):
                        value = cells.get(index)
                        if value is not None and value != "" and column["type"] == "date" and isinstance(value, (int, float)):
                            value = (epoch + timedelta(days=value)).date().isoformat()
                        elif value is not None and value != "" and column["type"] == "time" and isinstance(value, (int, float)):
                            seconds = round(value * 86400) % 86400
                            value = "%02d:%02d:%02d" % (seconds // 3600, seconds // 60 % 60, seconds % 60)
                        elif value is not None and column["type"] == "text":
                            value = str(value)
                        row.append(value)
                    result.append(row)
                node.clear()
        if positions is None:
            raise ValueError("Excel Dashboard sheet is empty")
        return result


def data_filename(xlsx_name: str) -> str:
    return Path(xlsx_name).stem + "_data.js"


def display_excel_values(xlsx_bytes: bytes) -> List[List[Any]]:
    opn = next(i for i, column in enumerate(COLUMNS) if column["key"] == "OPN_DESCRIPTION")
    return [row for row in excel_dashboard_values(xlsx_bytes) if clean(row[opn]) and
            not any(term in clean(row[opn]).upper() for term in EXCLUDED_OPN_TERMS)]


def make_data_js(report: Mapping[str, Any], xlsx_bytes: bytes, xlsx_name: str) -> str:
    rows = display_excel_values(xlsx_bytes)
    if len(rows) != len(report["details"]):
        raise ValueError("Excel Dashboard rows and report details are inconsistent")
    payload = dict(columns=report["columns"], rows=rows, details=report["details"],
                   meta=report["meta"], xlsx_name=xlsx_name,
                   revision=hashlib.sha256(xlsx_bytes).hexdigest()[:16])
    return "window.M3_TID_REPORT=" + safe_json(payload) + ";\n"


def make_html(report: Mapping[str, Any], xlsx_bytes: bytes, xlsx_name: str) -> str:
    """Small HTML shell: all row data comes from the Excel-derived companion."""
    template = (HERE / "dashboard_template.html").read_text(encoding="utf-8")
    revision = hashlib.sha256(xlsx_bytes).hexdigest()[:16]
    replacements = {
        "__DATA_SCRIPT__": quote(data_filename(xlsx_name)) + "?v=" + revision,
        "__DATA_REVISION__": safe_json(revision),
        "__XLSX_EXPORT_JS__": (HERE / "xlsx_export.js").read_text(encoding="utf-8"),
        "__STYLES_DATA__": safe_json((HERE / "xlsx_styles.xml").read_text(encoding="utf-8")),
    }
    # Substitute only original template tokens so source data cannot inject
    # additional template placeholders.
    return re.sub("|".join(map(re.escape, replacements)), lambda m: replacements[m[0]], template)


def export_existing_excel(args: argparse.Namespace, tz: timezone) -> None:
    """Rebuild the display files from the saved Excel without querying Oracle."""
    xlsx_path = args.output_dir / (args.name + ".xlsx")
    data_path = args.output_dir / data_filename(xlsx_path.name)
    xlsx_bytes = xlsx_path.read_bytes()
    rows = display_excel_values(xlsx_bytes)
    previous: Dict[str, Any] = {}
    if data_path.exists():
        try:
            text = data_path.read_text(encoding="utf-8")
            prefix = "window.M3_TID_REPORT="
            if text.startswith(prefix):
                previous = json.loads(text[len(prefix):].rstrip().removesuffix(";"))
                if not isinstance(previous, dict):
                    previous = {}
        except (ValueError, OSError):
            LOG.warning("Prior display metadata could not be read; using Excel content")
    description_index = next(i for i, c in enumerate(COLUMNS) if c["key"] == "OPN_DESCRIPTION")
    status_index = next(i for i, c in enumerate(COLUMNS) if c["key"] == "OPN_STATUS")
    if previous.get("meta", {}).get("row_grain") != "tid_session_operation" and any(
            ";" in clean(row[description_index]) or ";" in clean(row[status_index]) for row in rows):
        raise ValueError("This Excel contains combined operation descriptions/statuses from an older report. "
                         "Run run_M3_TID_Dashboard.bat once to rebuild separate OPN rows from the source/cache; "
                         "their original pairing cannot be safely recovered from joined Excel text.")
    known: Dict[str, Any] = defaultdict(deque)
    if previous.get("columns") == COLUMNS:
        for row, detail in zip(previous.get("rows", []), previous.get("details", [])):
            known[safe_json(row)].append(detail)
    data = [dict(zip((c["key"] for c in COLUMNS), values)) for values in rows]
    details = []
    for row_index, (values, row) in enumerate(zip(rows, data)):
        matches = known.get(safe_json(values))
        details.append(matches.popleft() if matches else dict(location=clean(row["LOCATION"]),
            raw_location=clean(row["LOCATION"]), mo_key="|".join(clean(row[k]) for k in ("LOCATION", "MONO", "ITNO")),
            issue="Excel source row; Oracle join details are not available", opn="", tid_id="",
            session_key="excel-row:" + str(row_index), match="excel"))
    starts = [str(row["TS_START_DAY"]) for row in data if row.get("TS_START_DAY")]
    meta = dict(previous.get("meta", {}))
    meta.update(version=VERSION, row_grain="tid_session_operation", mode="Exported from existing Excel; Oracle was not queried",
                generated=datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S"), timezone=str(tz),
                window_start=(min(starts) + " 00:00:00") if starts else "No data",
                window_end=((date.fromisoformat(max(starts)) + timedelta(days=1)).isoformat() + " 00:00:00") if starts else "No data",
                status_min=args.status_min, status_max=args.status_max,
                counts=dict(dashboard_rows=len(rows)))
    report = dict(columns=COLUMNS, rows=data, details=details, meta=meta)
    html_path = args.output_dir / (args.name + ".html")
    data_js = make_data_js(report, xlsx_bytes, xlsx_path.name)
    html = make_html(report, xlsx_bytes, xlsx_path.name)
    atomic_write(data_path, data_js.encode("utf-8"))
    atomic_write(html_path, html.encode("utf-8"))
    LOG.info("Excel -> display data -> lightweight HTML completed: %s", html_path)
    LOG.info("HTML size: %.1f KB", len(html.encode("utf-8")) / 1024)
    if args.open:
        webbrowser.open(html_path.resolve().as_uri())


def atomic_write(path: Path, data: bytes) -> None:
    """An interrupted refresh must leave the preceding complete file intact."""
    temp = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, prefix=path.name + ".", suffix=".tmp", delete=False) as f:
            temp = Path(f.name)
            f.write(data)
        os.replace(str(temp), str(path))
    finally:
        if temp and temp.exists():
            temp.unlink()


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    # Load --env before reading defaults from environment variables.
    early = argparse.ArgumentParser(add_help=False)
    early.add_argument("--env", type=Path, default=HERE / ".env")
    known, _ = early.parse_known_args(argv)
    load_env(known.env)
    p = argparse.ArgumentParser(description=__doc__, parents=[early])
    p.add_argument("--days", type=int, default=30, help="Rolling TS_START days ending at run start (default: 30)")
    p.add_argument("--end", help="Reproducible end timestamp, e.g. 2026-12-01T17:00:00; default is now")
    p.add_argument("--status-min", type=int, default=60, help="Inclusive minimum MO status (default: 60)")
    p.add_argument("--status-max", type=int, default=90, help="Inclusive maximum MO status (default: 90)")
    p.add_argument("--locations", default=os.getenv("M3_LOCATIONS", ""), help="Optional comma-separated FACI / WHLO; default: all")
    p.add_argument("--company", type=int, default=os.getenv("M3_COMPANY") or None, help="Optional M3 company; default: all")
    p.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR,
                   help="Output folder for HTML / XLSX (default: the shared TID_M3_dashboard folder)")
    p.add_argument("--name", default="M3_TID_Dashboard", help="Stable output basename, without extension")
    p.add_argument("--open", action="store_true", help="Open the generated HTML after success")
    p.add_argument("--tid-file", type=Path, help="Offline raw TID XLSX / CSV / JSON instead of database")
    p.add_argument("--m3-file", type=Path, help="Offline M3 routing XLSX / CSV / JSON instead of database")
    p.add_argument("--tid-sheet", help="Optional input sheet name")
    p.add_argument("--m3-sheet", help="Optional input sheet name")
    p.add_argument("--html-from-excel", action="store_true",
                   help="Rebuild HTML/data from the existing output Excel without Oracle or SQLite access")
    cache_mode = p.add_mutually_exclusive_group()
    cache_mode.add_argument("--refresh", "--refresh-cache", dest="refresh_cache", action="store_true",
                            help="Reload all rows from Oracle and rebuild the selected cache profile")
    cache_mode.add_argument("--no-cache", action="store_true", help="Read Oracle directly without using or updating SQLite")
    p.add_argument("--cache-dir", type=Path,
                   default=Path(os.getenv("DASHBOARD_CACHE_DIR", "").strip() or str(DEFAULT_CACHE_DIR)),
                   help="Local SQLite cache folder (default: LOCALAPPDATA/MX_TID_M3_dashboard)")
    args = p.parse_args(argv)
    if args.html_from_excel and (args.tid_file or args.m3_file or args.refresh_cache or args.no_cache):
        p.error("Use --html-from-excel separately from database / offline input options")
    if args.days <= 0:
        p.error("--days must be greater than zero")
    if not 0 <= args.status_min <= args.status_max <= 99:
        p.error("MO status range must satisfy 0 <= minimum <= maximum <= 99")
    if bool(args.tid_file) != bool(args.m3_file):
        p.error("Use --tid-file and --m3-file together for offline mode")
    if not re.fullmatch(r"[A-Za-z0-9_-]+", args.name):
        p.error("--name may contain letters, digits, underscores and hyphens only")
    return args


def read_live_data(args: argparse.Namespace, start: datetime, end: datetime,
                   locations: Sequence[str], tz: timezone) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Any]]:
    table = sql_name(os.getenv("TID_TABLE", "PFODS.PPL_TESTSYSTEMS_UTILISATION"), qualified=True)
    if args.no_cache:
        tid_rows = read_tid_database(start, end, table)
        return tid_rows, read_m3_database(tid_rows, args.status_min, args.status_max, locations, args.company), {}
    try:
        from incremental_cache import RecordCache, sync_tid, sync_m3
    except ImportError as exc:
        raise RuntimeError("Missing incremental_cache.py. Extract all files from the latest ZIP.") from exc
    # Context values are hashed inside the cache module, never stored as data.
    tid_context = [os.getenv("TID_CONNECTION_STRING", "DSN=ODSSG_64bit"), table,
                   args.days, str(tz), TID_COLUMNS]
    schema = sql_name(os.getenv("EDWH_TABLE_SCHEMA", "PFODS"))
    m3_context = [[os.getenv(k, "") for k in ("ALS_DB_USER", "ALS_DB_PASSWORD", "ALS_DB_HOST",
                  "ALS_DB_PORT", "ALS_DB_SERVICE_NAME")], schema, args.days,
                  args.status_min, args.status_max, sorted(locations), args.company, M3_COLUMNS]
    with RecordCache(args.cache_dir / "m3_tid_cache.sqlite3") as cache:
        LOG.info("Incremental cache: %s", cache.path)
        started = perf_counter()
        tid_rows, tid_stats = sync_tid(cache, open_tid_connection,
            lambda ids: read_tid_database(start, end, table, ids), start, end, table,
            tid_context, args.refresh_cache, os.getenv("TID_CACHE_UPDATE_COLUMN", "").strip(),
            version_columns=TID_RESULT_COLUMNS)
        LOG.info("TID sync elapsed: %.2f seconds", perf_counter() - started)
        monos = sorted({identifier(r.get("MONO")) for r in tid_rows
                        if identifier(r.get("MONO")) not in ("", "0") and identifier(r.get("ITNO"))})
        started = perf_counter()
        if monos:
            batch_size = m3_batch_size()
            LOG.info("[2/5] M3: %s usable MOs; batch size %s; one shared Oracle connection",
                     format(len(monos), ","), batch_size)
            connection = open_m3_connection()
            try:
                m3_rows, m3_stats = sync_m3(cache, open_m3_connection,
                    lambda keys: read_m3_database(tid_rows, args.status_min, args.status_max, locations,
                                                 args.company, keys, connection=connection),
                    build_m3_query, schema, monos, args.status_min, args.status_max, locations, args.company,
                    m3_context, args.refresh_cache, progress=progress_stage, connection=connection,
                    batch_size=batch_size, configure_cursor=configure_m3_cursor)
            finally:
                connection.close()
        else:
            m3_rows, m3_stats = [], dict(checked=0, reused=0, downloaded=0, removed=0, strategy="No usable TID MOs")
        LOG.info("M3 sync elapsed: %.2f seconds", perf_counter() - started)
    return tid_rows, m3_rows, dict(tid=tid_stats, m3=m3_stats)


def main(argv: Optional[Sequence[str]] = None) -> int:
    run_started = perf_counter()
    args = parse_args(argv)
    try:
        configure_logging(args.output_dir)
        tz = parse_offset(os.getenv("TID_UTC_OFFSET", "+07:00"))
        if args.html_from_excel:
            export_existing_excel(args, tz)
            return 0
        end = timestamp(args.end, tz) if args.end else datetime.now(tz).replace(tzinfo=None)
        if end is None:
            raise ValueError("--end must be an ISO timestamp such as 2026-12-01T17:00:00")
        start = end - timedelta(days=args.days)
        locations = expand_locations(args.locations)
        LOG.info("M3 / TID Dashboard v%s; TID clock %s", VERSION, tz)
        cache_stats: Dict[str, Any] = {}
        if args.tid_file:
            LOG.info("[1/5] Reading offline TID input")
            tid_rows = read_records(args.tid_file, args.tid_sheet)
            LOG.info("[2/5] Reading offline M3 input")
            m3_rows = read_records(args.m3_file, args.m3_sheet)
        else:
            tid_rows, m3_rows, cache_stats = read_live_data(args, start, end, locations, tz)
        LOG.info("[3/5] Matching TID sessions to M3 MO / item / test program")
        report = build_report(tid_rows, m3_rows, start, end, tz, args.status_min, args.status_max, locations, args.company)
        report["meta"]["mode"] = ("Offline input files" if args.tid_file else
                                  "Live change check + incremental cache" if cache_stats else "Live database snapshot")
        if cache_stats:
            report["meta"]["cache"] = cache_stats
        report["meta"]["days"] = args.days
        LOG.info("[4/5] Building Excel: %s operation rows from %s TID sessions, %s review rows",
                 len(report["rows"]), report["meta"]["counts"].get("dashboard_sessions", 0), len(report["review"]))
        xlsx_bytes = make_xlsx(report)
        LOG.info("[5/5] Reading Excel content and building lightweight HTML + external data")
        xlsx_name = args.name + ".xlsx"
        data_js = make_data_js(report, xlsx_bytes, xlsx_name)
        html_data = make_html(report, xlsx_bytes, xlsx_name)
        html_path, xlsx_path = args.output_dir / (args.name + ".html"), args.output_dir / xlsx_name
        # Build every deliverable before replacing any previous output.
        atomic_write(xlsx_path, xlsx_bytes)
        atomic_write(args.output_dir / data_filename(xlsx_name), data_js.encode("utf-8"))
        atomic_write(html_path, html_data.encode("utf-8"))
        atomic_write(args.output_dir / (args.name + "_summary.json"),
                     json.dumps(report["meta"], ensure_ascii=False, indent=2).encode("utf-8"))
        LOG.info("Completed. HTML: %s", html_path.resolve())
        LOG.info("Excel: %s", xlsx_path.resolve())
        LOG.info("HTML size: %.1f KB; data from Excel: %s", len(html_data.encode("utf-8")) / 1024, data_filename(xlsx_name))
        LOG.info("Rows: %s", json.dumps(report["meta"]["counts"], ensure_ascii=False))
        LOG.info("Total elapsed: %.2f seconds", perf_counter() - run_started)
        if report["review"]:
            LOG.warning("See the Join review Excel sheet for unmatched / ambiguous records.")
        if args.open:
            webbrowser.open(html_path.resolve().as_uri())
        return 0
    except Exception as exc:
        message = safe_database_error(exc)
        LOG.error("%s: %s", type(exc).__name__, message)
        LOG.error("The report was not refreshed.")
        if isinstance(exc, PermissionError):
            LOG.error("Close an open output XLSX and check output folder permissions before retrying.")
        return 1


if __name__ == "__main__":
    sys.exit(main())
