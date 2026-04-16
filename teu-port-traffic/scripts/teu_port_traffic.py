#!/usr/bin/env python3
"""
U.S. Port TEU Traffic Fetcher
==============================
Pulls monthly TEU (Twenty-foot Equivalent Unit) container statistics from the
major U.S. container ports and produces a consolidated Excel workbook.

Sources (all public):
  - Port of Los Angeles        https://www.portoflosangeles.org/business/statistics/container-statistics
  - Port of Long Beach         https://polb.com/port-info/port-statistics/
  - Port of NY / New Jersey    https://www.panynj.gov/port/en/our-port/facts-and-figures.html
  - Port of Savannah (GPA)     https://gaports.com/port-information/port-statistics/
  - Northwest Seaport Alliance https://www.nwseaportalliance.com/stats-stories/teu-volumes
  - Port Houston               https://porthouston.com/about/newsroom/statistics/
  - Port of Virginia           https://www.portofvirginia.com/logistics/statistics/
  - Port of Charleston (SCPA)  https://scspa.com/news/statistics/
  - Port of Oakland            https://www.oaklandseaport.com/performance/facts-figures/
  - JAXPORT                    https://www.jaxport.com/cargo-shipping/statistics
  - PortMiami                  https://www.miamidade.gov/global/economy/portmiami/statistics.page
  - Port of Baltimore          https://mpa.maryland.gov/Pages/port-statistics.aspx

Output: /mnt/user-data/outputs/US_Port_TEU_Traffic.xlsx
"""

from __future__ import annotations

import argparse
import calendar
import html
import io
import json
import os
import re
import ssl
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from html.parser import HTMLParser
from typing import Callable, Iterable
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

OUTPUT_DIR = "/mnt/user-data/outputs"
DEFAULT_OUTPUT = os.path.join(OUTPUT_DIR, "US_Port_TEU_Traffic.xlsx")

USER_AGENT = (
    "Mozilla/5.0 (compatible; TEU-Port-Traffic-Skill/1.0; "
    "+https://claude.ai/code)"
)

MONTH_NAME_TO_NUM = {m.lower(): i for i, m in enumerate(calendar.month_name) if m}
MONTH_ABBR_TO_NUM = {m.lower(): i for i, m in enumerate(calendar.month_abbr) if m}
MONTHS_LOOKUP = {**MONTH_NAME_TO_NUM, **MONTH_ABBR_TO_NUM}


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------

@dataclass
class MonthlyTEU:
    """One month of TEU data for a single port."""
    port: str
    coast: str                 # "West" | "East" | "Gulf"
    year: int
    month: int                 # 1-12
    loaded_imports: float | None = None
    loaded_exports: float | None = None
    empties: float | None = None
    total: float | None = None

    @property
    def yyyymm(self) -> int:
        return self.year * 100 + self.month

    @property
    def period_label(self) -> str:
        return f"{calendar.month_abbr[self.month]} {self.year}"


# ---------------------------------------------------------------------------
# HTTP helpers
# ---------------------------------------------------------------------------

def http_get(url: str, timeout: int = 30) -> str | None:
    """GET a URL with a browser-like User-Agent. Returns body text or None."""
    req = Request(url, headers={
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.8",
    })
    ctx = ssl.create_default_context()
    try:
        with urlopen(req, timeout=timeout, context=ctx) as resp:
            raw = resp.read()
            encoding = resp.headers.get_content_charset() or "utf-8"
            return raw.decode(encoding, errors="replace")
    except HTTPError as e:
        print(f"    HTTP {e.code} for {url}: {e.reason}")
    except URLError as e:
        print(f"    Network error for {url}: {e.reason}")
    except Exception as e:    # noqa: BLE001
        print(f"    Unexpected error for {url}: {e}")
    return None


def http_get_json(url: str, timeout: int = 30):
    body = http_get(url, timeout=timeout)
    if body is None:
        return None
    try:
        return json.loads(body)
    except json.JSONDecodeError:
        return None


# ---------------------------------------------------------------------------
# Simple HTML table extractor (stdlib only)
# ---------------------------------------------------------------------------

class _TableExtractor(HTMLParser):
    """Extracts all <table> elements as list[list[list[str]]] (tables → rows → cells)."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self._table_stack: list[list[list[str]]] = []
        self._row: list[str] | None = None
        self._cell: list[str] | None = None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self._table_stack.append([])
        elif tag == "tr" and self._table_stack:
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._cell = []

    def handle_endtag(self, tag):
        if tag == "table" and self._table_stack:
            self.tables.append(self._table_stack.pop())
        elif tag == "tr" and self._row is not None and self._table_stack:
            self._table_stack[-1].append(self._row)
            self._row = None
        elif tag in ("td", "th") and self._cell is not None and self._row is not None:
            text = " ".join("".join(self._cell).split())
            self._row.append(text)
            self._cell = None

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)


def extract_tables(html_text: str) -> list[list[list[str]]]:
    parser = _TableExtractor()
    parser.feed(html_text)
    return parser.tables


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------

NUM_RE = re.compile(r"-?\d[\d,]*\.?\d*")


def parse_number(text: str) -> float | None:
    """Parse a string like '742,353' or '1.2M' or '(1,234)' → float."""
    if text is None:
        return None
    s = text.strip().replace("\xa0", " ")
    if not s or s in {"-", "--", "—", "N/A", "n/a"}:
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = s.replace("(", "").replace(")", "")
    mult = 1.0
    if s.endswith(("M", "m")):
        mult = 1_000_000.0
        s = s[:-1]
    elif s.endswith(("K", "k")):
        mult = 1_000.0
        s = s[:-1]
    m = NUM_RE.search(s)
    if not m:
        return None
    try:
        val = float(m.group(0).replace(",", "")) * mult
        return -val if neg else val
    except ValueError:
        return None


def parse_month_token(text: str) -> int | None:
    """'January', 'Jan', '1', '01' → 1..12"""
    if text is None:
        return None
    s = text.strip().lower().rstrip(".")
    if s in MONTHS_LOOKUP:
        return MONTHS_LOOKUP[s]
    if s.isdigit():
        n = int(s)
        if 1 <= n <= 12:
            return n
    return None


def parse_year_token(text: str) -> int | None:
    if text is None:
        return None
    m = re.search(r"(19|20)\d{2}", text)
    return int(m.group(0)) if m else None


# ---------------------------------------------------------------------------
# Per-port fetchers
# ---------------------------------------------------------------------------
#
# Each fetcher returns a list[MonthlyTEU]. When a source can't be reached or
# parsed, the fetcher logs a warning and returns [].
#
# These parsers target the public statistics pages of each port authority.
# Port websites change layouts periodically; if a parser breaks, update the
# URL and selector logic for that single port.
# ---------------------------------------------------------------------------


def fetch_pola(years_back: int) -> list[MonthlyTEU]:
    """Port of Los Angeles — historical TEU statistics by year."""
    port, coast = "Los Angeles", "West"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    this_year = date.today().year
    base = "https://www.portoflosangeles.org/business/statistics/container-statistics/historical-teu-statistics-{y}"
    for year in range(this_year - years_back + 1, this_year + 1):
        body = http_get(base.format(y=year))
        if not body:
            continue
        tables = extract_tables(body)
        for tbl in tables:
            rows = _parse_monthly_four_column(tbl, year)
            for r in rows:
                out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                      loaded_imports=r.get("loaded_imports"),
                                      loaded_exports=r.get("loaded_exports"),
                                      empties=r.get("empties"),
                                      total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_polb(years_back: int) -> list[MonthlyTEU]:
    """Port of Long Beach — monthly TEU archive."""
    port, coast = "Long Beach", "West"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    urls = [
        "https://polb.com/port-info/port-statistics/",
        "https://polb.com/port-info/teus-archive-1995-to-present/",
    ]
    body = None
    for u in urls:
        body = http_get(u)
        if body:
            break
    if not body:
        print(f"    {port}: unreachable")
        return out
    tables = extract_tables(body)
    cutoff_year = date.today().year - years_back + 1
    for tbl in tables:
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_panynj(years_back: int) -> list[MonthlyTEU]:
    """Port of New York / New Jersey — Port Authority monthly reports."""
    port, coast = "NY/NJ", "East"
    print(f"  Fetching {port}...")
    urls = [
        "https://www.panynj.gov/port/en/our-port/facts-and-figures.html",
        "https://www.panynj.gov/port/en/our-port/monthly-statistics.html",
    ]
    out: list[MonthlyTEU] = []
    cutoff_year = date.today().year - years_back + 1
    for u in urls:
        body = http_get(u)
        if not body:
            continue
        for tbl in extract_tables(body):
            for r in _parse_year_rows_month_cols(tbl):
                if r["year"] < cutoff_year:
                    continue
                out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                      total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_gpa_savannah(years_back: int) -> list[MonthlyTEU]:
    """Georgia Ports — Savannah monthly TEU."""
    port, coast = "Savannah", "East"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://gaports.com/port-information/port-statistics/")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_nwsa(years_back: int) -> list[MonthlyTEU]:
    """Northwest Seaport Alliance (Seattle + Tacoma)."""
    port, coast = "NWSA (Seattle/Tacoma)", "West"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://www.nwseaportalliance.com/stats-stories/teu-volumes")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_houston(years_back: int) -> list[MonthlyTEU]:
    """Port Houston monthly statistics."""
    port, coast = "Houston", "Gulf"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://porthouston.com/about/newsroom/statistics/")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_virginia(years_back: int) -> list[MonthlyTEU]:
    port, coast = "Virginia", "East"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://www.portofvirginia.com/logistics/statistics/")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_charleston(years_back: int) -> list[MonthlyTEU]:
    port, coast = "Charleston", "East"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://scspa.com/news/statistics/")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_oakland(years_back: int) -> list[MonthlyTEU]:
    port, coast = "Oakland", "West"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://www.oaklandseaport.com/performance/facts-figures/")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_jaxport(years_back: int) -> list[MonthlyTEU]:
    port, coast = "Jacksonville", "East"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://www.jaxport.com/cargo-shipping/statistics")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_miami(years_back: int) -> list[MonthlyTEU]:
    port, coast = "Miami", "East"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://www.miamidade.gov/global/economy/portmiami/statistics.page")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


def fetch_baltimore(years_back: int) -> list[MonthlyTEU]:
    port, coast = "Baltimore", "East"
    print(f"  Fetching {port}...")
    out: list[MonthlyTEU] = []
    body = http_get("https://mpa.maryland.gov/Pages/port-statistics.aspx")
    if not body:
        print(f"    {port}: unreachable")
        return out
    cutoff_year = date.today().year - years_back + 1
    for tbl in extract_tables(body):
        for r in _parse_year_rows_month_cols(tbl):
            if r["year"] < cutoff_year:
                continue
            out.append(MonthlyTEU(port, coast, r["year"], r["month"],
                                  total=r.get("total")))
    print(f"    {port}: {len(out)} monthly rows")
    return out


# ---------------------------------------------------------------------------
# Generic table shape recognizers
# ---------------------------------------------------------------------------


def _parse_year_rows_month_cols(table: list[list[str]]) -> Iterable[dict]:
    """
    Parse tables shaped like:

        Year | Jan | Feb | Mar | ... | Dec | (YTD/Total)

    Yields {year, month, total} dicts.
    """
    if len(table) < 2:
        return
    header = [h.strip() for h in table[0]]
    month_cols: list[tuple[int, int]] = []     # (col_index, month_num)
    year_col: int | None = None
    for i, h in enumerate(header):
        mn = parse_month_token(h)
        if mn is not None:
            month_cols.append((i, mn))
            continue
        if year_col is None and ("year" in h.lower() or re.fullmatch(r"(19|20)\d{2}?", h.strip()) or h.strip() == ""):
            year_col = i
    if not month_cols:
        return
    if year_col is None:
        year_col = 0

    for row in table[1:]:
        if not row or len(row) <= max(c for c, _ in month_cols):
            continue
        y = parse_year_token(row[year_col])
        if y is None:
            # Sometimes year is in first cell even if header said something else.
            y = parse_year_token(row[0])
        if y is None:
            continue
        for col_idx, month_num in month_cols:
            val = parse_number(row[col_idx]) if col_idx < len(row) else None
            if val is None:
                continue
            yield {"year": y, "month": month_num, "total": val}


def _parse_monthly_four_column(table: list[list[str]], default_year: int) -> Iterable[dict]:
    """
    Parse POLA-style tables shaped like:

        Month | Loaded Imports | Loaded Exports | Empties | Total TEUs

    Yields {year, month, loaded_imports, loaded_exports, empties, total}.
    """
    if len(table) < 2:
        return
    header = [h.strip().lower() for h in table[0]]

    def col_for(*keywords):
        for i, h in enumerate(header):
            if all(k in h for k in keywords):
                return i
        return None

    c_month = 0
    c_imp = col_for("load", "import") or col_for("import")
    c_exp = col_for("load", "export") or col_for("export")
    c_emp = col_for("empt")
    c_tot = col_for("total")

    if c_tot is None and c_imp is None:
        return

    for row in table[1:]:
        if not row:
            continue
        mn = parse_month_token(row[c_month])
        if mn is None:
            continue
        rec = {"year": default_year, "month": mn}
        if c_imp is not None and c_imp < len(row):
            rec["loaded_imports"] = parse_number(row[c_imp])
        if c_exp is not None and c_exp < len(row):
            rec["loaded_exports"] = parse_number(row[c_exp])
        if c_emp is not None and c_emp < len(row):
            rec["empties"] = parse_number(row[c_emp])
        if c_tot is not None and c_tot < len(row):
            rec["total"] = parse_number(row[c_tot])
        elif {"loaded_imports", "loaded_exports", "empties"} <= rec.keys():
            parts = [rec.get(k) for k in ("loaded_imports", "loaded_exports", "empties")]
            if all(p is not None for p in parts):
                rec["total"] = sum(parts)
        yield rec


# ---------------------------------------------------------------------------
# Registry
# ---------------------------------------------------------------------------

PORT_FETCHERS: list[tuple[str, Callable[[int], list[MonthlyTEU]]]] = [
    ("Los Angeles",          fetch_pola),
    ("Long Beach",           fetch_polb),
    ("NY/NJ",                fetch_panynj),
    ("Savannah",             fetch_gpa_savannah),
    ("NWSA (Seattle/Tacoma)", fetch_nwsa),
    ("Houston",              fetch_houston),
    ("Virginia",             fetch_virginia),
    ("Charleston",           fetch_charleston),
    ("Oakland",              fetch_oakland),
    ("Jacksonville",         fetch_jaxport),
    ("Miami",                fetch_miami),
    ("Baltimore",            fetch_baltimore),
]


# ---------------------------------------------------------------------------
# Analytics
# ---------------------------------------------------------------------------

def deduplicate(records: list[MonthlyTEU]) -> list[MonthlyTEU]:
    """Keep the most-informative record per (port, year, month)."""
    best: dict[tuple[str, int, int], MonthlyTEU] = {}
    for r in records:
        key = (r.port, r.year, r.month)
        cur = best.get(key)
        if cur is None:
            best[key] = r
            continue

        def score(x: MonthlyTEU) -> int:
            return sum(1 for v in (x.loaded_imports, x.loaded_exports, x.empties, x.total) if v is not None)

        if score(r) > score(cur):
            best[key] = r
    return sorted(best.values(), key=lambda r: (r.port, r.year, r.month))


def pivot_total(records: list[MonthlyTEU]) -> tuple[list[tuple[int, int]], list[str], dict]:
    """Return (periods sorted asc, ports sorted, {port: {(y,m): total}})."""
    ports = sorted({r.port for r in records})
    periods = sorted({(r.year, r.month) for r in records})
    data: dict[str, dict[tuple[int, int], float]] = defaultdict(dict)
    for r in records:
        if r.total is not None:
            data[r.port][(r.year, r.month)] = r.total
    return periods, ports, data


def yoy_pct(records: list[MonthlyTEU]) -> dict[tuple[str, int, int], float]:
    by_key = {(r.port, r.year, r.month): r.total for r in records if r.total is not None}
    out: dict[tuple[str, int, int], float] = {}
    for (port, y, m), tot in by_key.items():
        prev = by_key.get((port, y - 1, m))
        if prev and prev != 0:
            out[(port, y, m)] = (tot - prev) / prev * 100
    return out


def rolling_12(records: list[MonthlyTEU]) -> dict[tuple[str, int, int], float]:
    by_port: dict[str, dict[tuple[int, int], float]] = defaultdict(dict)
    for r in records:
        if r.total is not None:
            by_port[r.port][(r.year, r.month)] = r.total
    out: dict[tuple[str, int, int], float] = {}
    for port, series in by_port.items():
        periods = sorted(series.keys())
        for i in range(11, len(periods)):
            window = periods[i - 11 : i + 1]
            out[(port, *periods[i])] = sum(series[p] for p in window)
    return out


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

def write_excel(records: list[MonthlyTEU], output_path: str) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("ERROR: openpyxl is required. Install with: pip install openpyxl --break-system-packages")
        sys.exit(1)

    wb = Workbook()

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F4E79")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="666666")
    data_font = Font(name="Calibri", size=11)
    label_font = Font(name="Calibri", size=11, bold=True)
    thin = Side(style="thin", color="C0C0C0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_header(ws, row, ncols):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=row, column=c)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = border

    def autosize(ws, min_width=10, max_width=28):
        for col in ws.columns:
            width = min_width
            letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value is not None:
                    width = max(width, min(max_width, len(str(cell.value)) + 2))
            ws.column_dimensions[letter].width = width

    periods, ports, data = pivot_total(records)
    yoy = yoy_pct(records)
    r12 = rolling_12(records)
    now = datetime.now().strftime("%B %d, %Y")

    # --- Summary sheet ---
    ws = wb.active
    ws.title = "Summary"
    ws.merge_cells("A1:F1")
    ws["A1"] = "U.S. Port TEU Traffic — Summary"
    ws["A1"].font = title_font
    ws.merge_cells("A2:F2")
    ws["A2"] = f"Generated {now}  |  Sources: public port authority statistics pages"
    ws["A2"].font = subtitle_font

    headers = ["Port", "Coast", "Latest Month", "Total TEUs", "YoY %", "TTM Total"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, len(headers))

    coast_by_port = {r.port: r.coast for r in records}
    row = 5
    coast_totals: dict[str, float] = defaultdict(float)
    for port in ports:
        series = data.get(port, {})
        if not series:
            continue
        latest = max(series.keys())
        total = series[latest]
        yoy_val = yoy.get((port, *latest))
        ttm = r12.get((port, *latest))
        coast = coast_by_port.get(port, "")
        if ttm is not None:
            coast_totals[coast] += ttm

        ws.cell(row=row, column=1, value=port).font = label_font
        ws.cell(row=row, column=2, value=coast).font = data_font
        ws.cell(row=row, column=3, value=f"{calendar.month_abbr[latest[1]]} {latest[0]}").font = data_font
        c = ws.cell(row=row, column=4, value=total); c.number_format = "#,##0"; c.font = data_font
        if yoy_val is not None:
            c = ws.cell(row=row, column=5, value=yoy_val / 100); c.number_format = "0.0%"
            c.font = Font(color="008000" if yoy_val >= 0 else "CC0000")
        else:
            ws.cell(row=row, column=5, value="—")
        if ttm is not None:
            c = ws.cell(row=row, column=6, value=ttm); c.number_format = "#,##0"; c.font = data_font
        for col in range(1, 7):
            ws.cell(row=row, column=col).border = border
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="— Coast Totals (TTM) —").font = title_font
    row += 1
    for coast in ("West", "East", "Gulf"):
        if coast_totals.get(coast):
            ws.cell(row=row, column=1, value=f"{coast} Coast").font = label_font
            c = ws.cell(row=row, column=2, value=coast_totals[coast]); c.number_format = "#,##0"
            row += 1

    autosize(ws)
    ws.column_dimensions["A"].width = 26

    # --- All Ports Monthly (wide: rows=periods, cols=ports) ---
    ws = wb.create_sheet("All Ports Monthly")
    ws.cell(row=1, column=1, value="Period")
    for i, port in enumerate(ports, 2):
        ws.cell(row=1, column=i, value=port)
    style_header(ws, 1, 1 + len(ports))
    for i, (y, m) in enumerate(periods, 2):
        ws.cell(row=i, column=1, value=f"{y}-{m:02d}").font = data_font
        for j, port in enumerate(ports, 2):
            v = data.get(port, {}).get((y, m))
            if v is not None:
                c = ws.cell(row=i, column=j, value=v); c.number_format = "#,##0"; c.font = data_font
    autosize(ws)

    # --- YoY Change ---
    ws = wb.create_sheet("YoY Change")
    ws.cell(row=1, column=1, value="Period")
    for i, port in enumerate(ports, 2):
        ws.cell(row=1, column=i, value=port)
    style_header(ws, 1, 1 + len(ports))
    for i, (y, m) in enumerate(periods, 2):
        ws.cell(row=i, column=1, value=f"{y}-{m:02d}").font = data_font
        for j, port in enumerate(ports, 2):
            v = yoy.get((port, y, m))
            if v is not None:
                c = ws.cell(row=i, column=j, value=v / 100); c.number_format = "0.0%"
                c.font = Font(color="008000" if v >= 0 else "CC0000")
    autosize(ws)

    # --- Rolling 12-Month ---
    ws = wb.create_sheet("Rolling 12-Month")
    ws.cell(row=1, column=1, value="Period")
    for i, port in enumerate(ports, 2):
        ws.cell(row=1, column=i, value=port)
    style_header(ws, 1, 1 + len(ports))
    for i, (y, m) in enumerate(periods, 2):
        ws.cell(row=i, column=1, value=f"{y}-{m:02d}").font = data_font
        for j, port in enumerate(ports, 2):
            v = r12.get((port, y, m))
            if v is not None:
                c = ws.cell(row=i, column=j, value=v); c.number_format = "#,##0"; c.font = data_font
    autosize(ws)

    # --- One sheet per port ---
    by_port: dict[str, list[MonthlyTEU]] = defaultdict(list)
    for r in records:
        by_port[r.port].append(r)

    for port in ports:
        name = re.sub(r"[:\\/?*\[\]]", "-", port)[:28]
        ws = wb.create_sheet(name)
        headers = ["Year", "Month", "Loaded Imports", "Loaded Exports", "Empties", "Total TEUs", "YoY %"]
        for i, h in enumerate(headers, 1):
            ws.cell(row=1, column=i, value=h)
        style_header(ws, 1, len(headers))

        rows_sorted = sorted(by_port[port], key=lambda r: (r.year, r.month))
        for i, r in enumerate(rows_sorted, 2):
            ws.cell(row=i, column=1, value=r.year).font = data_font
            ws.cell(row=i, column=2, value=calendar.month_abbr[r.month]).font = data_font
            for j, val in enumerate((r.loaded_imports, r.loaded_exports, r.empties, r.total), 3):
                if val is not None:
                    c = ws.cell(row=i, column=j, value=val); c.number_format = "#,##0"; c.font = data_font
            yv = yoy.get((port, r.year, r.month))
            if yv is not None:
                c = ws.cell(row=i, column=7, value=yv / 100); c.number_format = "0.0%"
                c.font = Font(color="008000" if yv >= 0 else "CC0000")
        autosize(ws)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)
    print(f"\nOK: Saved {output_path}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--years", type=int, default=5, help="Years of history (default: 5)")
    parser.add_argument("--ports", type=str, default="",
                        help="Comma-separated port names (default: all)")
    parser.add_argument("--out", type=str, default=DEFAULT_OUTPUT, help="Output Excel path")
    args = parser.parse_args()

    selected = {p.strip().lower() for p in args.ports.split(",") if p.strip()}

    print(f"Pulling monthly TEU data — {args.years} years of history")
    print(f"Ports: {', '.join(n for n, _ in PORT_FETCHERS) if not selected else args.ports}")
    print()

    all_records: list[MonthlyTEU] = []
    for name, fetcher in PORT_FETCHERS:
        if selected and name.lower() not in selected:
            continue
        try:
            all_records.extend(fetcher(args.years))
        except Exception as e:    # noqa: BLE001
            print(f"    ERROR in {name}: {e}")

    all_records = deduplicate(all_records)
    print(f"\nTotal monthly records collected: {len(all_records)}")

    if not all_records:
        print("ERROR: No data fetched from any port. Check network connectivity.")
        sys.exit(1)

    write_excel(all_records, args.out)


if __name__ == "__main__":
    main()
