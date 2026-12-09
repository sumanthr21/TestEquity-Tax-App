"""
Core engine for the Test Equity OS - Tax Compliance Specialist report automation.

How the master report works
---------------------------
Every summary (month sheets such as Dec'26, Daily, Weekly, charts) is a COUNTIFS formula over four daily
data sheets (Invalid Report, Tax Certificate Upload - T-hold, ... - Email, Credit Memo), counted by Name and Date.
So "updating the report" means:
  1. add each person's rows for the day to those four sheets (Month, Date, Week, Name + the EOD columns), and
  2. move the report date (cell B6) on the current month sheet to that day.
Excel recalculates everything else when the file is opened.

The EOD files are running logs (every day since March 2025 in one workbook), so the app picks out the rows
whose Date equals the report date.

Why the workbook XML is edited directly
---------------------------------------
The master holds 190+ chart parts. A normal library (openpyxl / pandas) silently drops those on save.
Appending rows straight into the sheet XML keeps every chart, format and formula exactly as it was.
"""
from __future__ import annotations

import datetime as dt
import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import openpyxl

import config

EPOCH = dt.datetime(1899, 12, 30)
MONTHS = {m: i + 1 for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"])}
NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
MAX_EOD_COL = 12   # EOD columns A..L are enough; later columns hold personal notes the report never carries


# --------------------------------------------------------------------------- helpers
def to_serial(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, (int, float)):
        return int(v)
    return None


def serial_to_date(n) -> dt.date:
    return (EPOCH + dt.timedelta(days=int(n))).date()


def week_label(d: dt.date) -> str:
    """'Week N' as the master labels it: Monday-Sunday weeks; Week 1 is the week containing the first
    weekday (Mon-Fri) of the month (the same rule that reproduces every existing date/week pair in the
    sibling Hisco masters; Dec 4 2026 -> Week 1 matches this master as well)."""
    fw = d.replace(day=1)
    while fw.weekday() >= 5:
        fw += dt.timedelta(days=1)
    week1_monday = fw - dt.timedelta(days=fw.weekday())
    return f"Week {(d - week1_monday).days // 7 + 1}"


def col_index(letter: str) -> int:
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n - 1


def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s).replace("\u00a0", " ").strip().lower())


def _keep(v):
    """Keep values exactly as typed (the master keeps e.g. a trailing non-breaking space).
    Only blank strings become None and whole floats become ints."""
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and v.strip() == "":
        return None
    return v


def agent_guess(filename: str) -> str | None:
    f = filename.lower()
    for word, who in config.FILE_HINTS.items():
        if word in f:
            return who
    return None


def sheet_key(title: str) -> str | None:
    t = _norm(title)
    for key, spec in config.SHEETS.items():
        if t in spec["eod"]:
            return key
    return None


# --------------------------------------------------------------------------- EOD parsing
@dataclass
class EodResult:
    filename: str
    agent: str | None = None
    # key -> list of (date_serial, [values A..L]) for every dated row in the file
    sheets: dict = field(default_factory=dict)
    unhandled: dict = field(default_factory=dict)   # sheet title -> Counter(date_serial -> rows)
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    def rows_on(self, key: str, serial: int) -> list:
        return [v for d, v in self.sheets.get(key, []) if d == serial]

    def count_on(self, serial: int) -> dict:
        return {k: len(self.rows_on(k, serial)) for k in config.SHEETS}

    def dates(self) -> Counter:
        c: Counter = Counter()
        for rows in self.sheets.values():
            for d, _ in rows:
                c[d] += 1
        return c


def parse_eod(data: bytes, filename: str, agent: str | None = None) -> EodResult:
    """Read a person's running-log EOD workbook; keeps every dated row of the four handled sheets."""
    res = EodResult(filename=filename, agent=agent or agent_guess(filename))
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        titles = list(wb.sheetnames)
    except Exception as e:  # noqa: BLE001
        res.errors.append(f"Could not open file: {e}")
        return res

    for title in titles:
        key = sheet_key(title)
        low = _norm(title)
        if key:
            spec = config.SHEETS[key]
            ws = wb[title]
            rows, header = [], None
            for i, r in enumerate(ws.iter_rows(min_row=1, max_col=MAX_EOD_COL, values_only=True)):
                r = list(r) + [None] * (MAX_EOD_COL - len(r))
                if i == 0:
                    header = r
                    continue
                s = to_serial(r[0]) if isinstance(r[0], (dt.datetime, dt.date)) else None
                if s is None or not any(v not in (None, "") for v in r[1:]):
                    continue
                rows.append((s, [_keep(v) for v in r]))
            res.sheets[key] = rows
            bad = [f"'{kw}' in column {chr(65 + ix)}" for ix, kw in spec["check"].items()
                   if header is None or kw not in _norm(header[ix] if header[ix] is not None else "")]
            if bad:
                res.warnings.append(f"Sheet '{title}': header does not look as usual ({', '.join(bad)} expected) - "
                                    "check the columns are in the usual order.")
        elif any(w in low for w in config.NOT_HANDLED):
            ws = wb[title]
            c: Counter = Counter()
            for r in ws.iter_rows(min_row=2, max_col=1, values_only=True):
                if r and isinstance(r[0], (dt.datetime, dt.date)):
                    c[to_serial(r[0])] += 1
            res.unhandled[title] = c

    if not res.sheets:
        res.errors.append("None of the expected sheets (Invalid report, T-Hold, E-Mail, Credit Memo) were found.")
    return res


def latest_date(results: list[EodResult]) -> dt.date | None:
    """Most recent date that has rows in any file (the usual report date)."""
    ds = [d for r in results for d in r.dates()]
    return serial_to_date(max(ds)) if ds else None


# --------------------------------------------------------------------------- workbook plumbing
def _sheet_parts(zf: zipfile.ZipFile) -> dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = {r.attrib["Id"]: r.attrib["Target"] for r in rels.iter(f"{NS_PKG}Relationship")}
    out = {}
    for s in wb.iter(f"{NS_MAIN}sheet"):
        t = target[s.attrib[f"{NS_REL}id"]]
        out[s.attrib["name"]] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return out


def find_month_sheet(names, d: dt.date) -> str | None:
    """Month sheets are named like Dec'26, July'26, April'26, Mar'25 (3-letter prefix + 2 or 4 digit year)."""
    for n in names:
        m = re.match(r"^([A-Za-z]+)'(\d{2}|\d{4})\s*$", n)
        if not m or MONTHS.get(m.group(1)[:3].lower()) != d.month:
            continue
        y = int(m.group(2))
        if (y if y > 99 else 2000 + y) == d.year:
            return n
    return None


def check_master(master: bytes) -> None:
    try:
        parts = _sheet_parts(zipfile.ZipFile(io.BytesIO(master)))
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"This does not look like an .xlsx workbook ({e}).") from e
    missing = [s["master"] for s in config.SHEETS.values() if s["master"] not in parts]
    if missing:
        if "Quote" in parts or "Data" in parts:
            raise ValueError("This looks like a different team's report, not the Tax Compliance Specialist report.")
        raise ValueError("This is not the Tax Compliance Specialist report - missing sheet(s): " + ", ".join(missing))


def rows_already_present(master: bytes, d: dt.date) -> dict:
    """Per data sheet, how many rows already carry this date (guards against uploading an EOD twice)."""
    zf = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zf)
    pat = rb'<c r="B\d+"(?: s="\d+")?><v>%d</v></c>' % to_serial(d)
    return {k: len(re.findall(pat, zf.read(parts[s["master"]]))) for k, s in config.SHEETS.items()}


# --------------------------------------------------------------------------- building rows
def _inline(ref, style, text):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _num(ref, style, n):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s}><v>{n}</v></c>'


def _learn_styles(tail_rows):
    """Most common style per (column, kind) from the last rows; kind 's' text, 'd' date, 'n' number."""
    seen: dict[tuple, Counter] = {}
    for m in tail_rows:
        for col, st, attrs, body in re.findall(
                rb'<c r="([A-Z]+)\d+"(?: s="(\d+)")?([^>]*?)(/>|>(?:<v>[^<]*</v>|<is>.*?</is>)?)', m.group(3), flags=re.S):
            if body == b"/>":
                continue
            style = st.decode() if st else None
            if b't="s"' in attrs or b"inlineStr" in attrs or b't="str"' in attrs:
                kind = "s"
            else:
                v = re.search(rb"<v>([^<]*)</v>", body)
                try:
                    num = float(v.group(1)) if v else 0
                except ValueError:
                    num = 0
                kind = "d" if 30000 <= num <= 80000 else "n"
            seen.setdefault((col.decode(), kind), Counter())[style] += 1
    return {k: c.most_common(1)[0][0] for k, c in seen.items()}


def _style_for(styles, col, kind):
    for k in [kind, "s", "n", "d"]:
        if (col, k) in styles:
            return styles[(col, k)]
    return None


def _cell(ref, styles, col, value):
    if value is None:
        return ""
    if isinstance(value, (dt.datetime, dt.date)):
        return _num(ref, _style_for(styles, col, "d"), to_serial(value))
    if isinstance(value, bool):
        return _inline(ref, _style_for(styles, col, "s"), str(value))
    if isinstance(value, (int, float)):
        return _num(ref, _style_for(styles, col, "n"), value)
    return _inline(ref, _style_for(styles, col, "s"), str(value))


@dataclass
class UpdateResult:
    data: bytes
    rows_added: dict
    month_sheet: str
    report_date: dt.date


def append_rows(master: bytes, work: dict, report_date: dt.date) -> UpdateResult:
    """work: {sheet key: [(agent, [EOD values A..L]), ...]}. Adds the rows, moves B6, returns the new workbook."""
    work = {k: v for k, v in work.items() if v}
    if not work:
        raise ValueError("Nothing to append.")
    zin = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zin)
    month_sheet = find_month_sheet(parts, report_date)
    if month_sheet is None:
        raise ValueError(f"The master has no month sheet for {report_date:%B %Y}. Create it first (copy last "
                         f"month's sheet and rename it, e.g. {report_date.strftime('%b')}'{report_date:%y}), "
                         "then run again.")
    serial = to_serial(report_date)
    replace: dict[str, bytes] = {}
    added: dict[str, int] = {}

    for key, entries in work.items():
        spec = config.SHEETS[key]
        part = parts[spec["master"]]
        xml = zin.read(part)
        end = xml.rfind(b"</sheetData>")
        tail = xml[max(0, end - 200000):end]
        matches = list(re.finditer(rb'<row r="(\d+)"([^>]*)>(.*?)</row>', tail, flags=re.S))
        if len(matches) < 3:
            raise ValueError(f"Could not read the last rows of '{spec['master']}'.")
        last_row = int(matches[-1].group(1))
        row_attrs = re.sub(r'\s*spans="[^"]*"', "", matches[-1].group(2).decode())
        styles = _learn_styles(matches[1:])
        out = []
        for n, (agent, vals) in enumerate(entries, start=1):
            r = last_row + n
            cells = [
                _inline(f"A{r}", _style_for(styles, "A", "s"), month_sheet),
                _num(f"B{r}", _style_for(styles, "B", "d"), serial),
                _inline(f"C{r}", _style_for(styles, "C", "s"), week_label(report_date)),
                _inline(f"E{r}", _style_for(styles, "E", "s"), agent),
            ]
            for eod_ix, mcol in spec["colmap"].items():
                c = _cell(f"{mcol}{r}", styles, mcol, vals[eod_ix])
                if c:
                    cells.append((col_index(mcol), c))
            # keep cells in column order (A,B,C,E first, then mapped columns ascending)
            head, tail_cells = cells[:4], sorted([c for c in cells[4:]], key=lambda t: t[0])
            out.append(f'<row r="{r}"{row_attrs}>{"".join(head)}{"".join(c for _, c in tail_cells)}</row>')
        new_last = last_row + len(entries)
        new_xml = xml[:end] + "".join(out).encode("utf8") + xml[end:]
        new_xml = re.sub(rb'<dimension ref="A1:([A-Z]+)\d+"/>',
                         lambda m: b'<dimension ref="A1:' + m.group(1) + str(new_last).encode() + b'"/>', new_xml, count=1)
        replace[part] = new_xml
        added[spec["master"]] = len(entries)

    mpart = parts[month_sheet]
    mxml = zin.read(mpart)
    cell = config.MONTH_SHEET_DATE_CELL.encode()
    pat = re.compile(rb'(<c r="%s"[^>]*>)<v>[\d.]+</v>(</c>)' % cell)
    if not pat.search(mxml):
        raise ValueError(f"Cell {config.MONTH_SHEET_DATE_CELL} on '{month_sheet}' is not a plain date value as expected.")
    replace[mpart] = pat.sub(lambda m: m.group(1) + b"<v>%d</v>" % serial + m.group(2), mxml, count=1)

    wxml = zin.read("xl/workbook.xml")
    if b"fullCalcOnLoad" not in wxml:
        if re.search(rb"<calcPr", wxml):
            wxml = re.sub(rb"<calcPr([^>]*?)/>", rb'<calcPr\1 fullCalcOnLoad="1"/>', wxml, count=1)
        else:
            wxml = wxml.replace(b"</workbook>", b'<calcPr fullCalcOnLoad="1"/></workbook>')
    replace["xl/workbook.xml"] = wxml
    for info in zin.infolist():
        if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", info.filename):
            pc = zin.read(info.filename)
            if b"refreshOnLoad" not in pc:
                replace[info.filename] = pc.replace(b"<pivotCacheDefinition ", b'<pivotCacheDefinition refreshOnLoad="1" ', 1)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for info in zin.infolist():
            content = replace.get(info.filename)
            if content is None:
                content = zin.read(info.filename)
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, content)
    return UpdateResult(buf.getvalue(), added, month_sheet, report_date)


def output_filename(original: str, report_date: dt.date) -> str:
    """Test_Equity_-_OS_-_Tax_Compliance_Specialist__4-Dec-2026.xlsx -> same name with the new date."""
    stamp = f"{report_date.day}-{report_date.strftime('%b')}-{report_date.year}"
    if re.search(r"\d{1,2}-[A-Za-z]{3}-\d{4}", original):
        return re.sub(r"\d{1,2}-[A-Za-z]{3}-\d{4}", stamp, original)
    return f"{original.rsplit('.', 1)[0]}_{stamp}.xlsx"
