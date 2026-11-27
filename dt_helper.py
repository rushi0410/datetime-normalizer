#!/usr/bin/env python3
"""Datetime Normalizer - local helper (works offline, built for multi-GB files).

Run:  python dt_helper.py      (needs: pip install openpyxl)
Opens http://127.0.0.1:8766 with the UI (datetime_normalizer.html, same folder).
Options: --port N (first port to try; the next 19 are tried if it is busy), --no-browser

How it handles big files: the source is streamed once (never loaded whole), every row is
parked in a temporary SQLite file on disk, and the output is written row by row in
timestamp order. Memory stays small whatever the file size. Results are Excel (.xlsx) with every tag value stored as a real
number (continuing on extra sheets past Excel's row limit), or CSV (no row limit, but Excel decides the cell types when it
opens it). Opening a file and showing the preview reads only the first few rows, so it is instant even for multi-GB workbooks.
Set DT_SLOW_READER=1 to force the general openpyxl reader instead of the quick streaming one.
"""
import codecs, csv, glob, html, json, math, os, pickle, re, sqlite3, sys, tempfile, threading, time, traceback, webbrowser, zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, date, time as dtime, timedelta
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import quote, unquote, urlparse, parse_qs

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, from_excel

PORT = 8766
HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(tempfile.gettempdir(), "dt_normalizer_work")
OUT_FMT = "%d-%m-%Y %H:%M:%S"
MAX_PATTERNS = 200
EPOCH = datetime(1970, 1, 1)
NUM = re.compile(r"\d+")
NUMERIC_STR = re.compile(r"^[+-]?\d+([.,]\d+)?$")
LIMIT_STR = re.compile(r"^(?:[<>]=?|[≤≥])\s*([+-]?\d+(?:[.,]\d+)?)$")  # ">400", "< 200", ">=5", "≤ 3"
ORD = {"dmy": (0, 1, 2), "mdy": (1, 0, 2), "ymd": (2, 1, 0)}   # (day, month, year) positions in the first three numbers
DIM = (0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)
S = {"path": None, "name": "", "kind": None, "book": None, "csv": None, "sheets": [], "est": {},
     "outs": {}, "job": None, "db": None, "pat": [], "tags": [], "skipped": [], "skipped_total": 0,
     "sheets_used": None}


class Cancelled(Exception):
    pass


# ---------- small helpers ----------
def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def show(v):
    return "" if v is None else str(v)


def parse_col(x):
    x = str(x).strip()
    return int(x) if x.isdigit() else column_index_from_string(x.upper())


def clean_value(v):
    """Tag cell text -> (value, note). Numeric text becomes a number; limit text like ">400" or "<200" keeps just
    the number (note "limit"); any other text becomes empty (note "text")."""
    t = v.strip()
    if not t:
        return None, None
    if NUMERIC_STR.match(t):
        return float(t.replace(",", ".")), None
    m = LIMIT_STR.match(t)
    if m:
        return float(m.group(1).replace(",", ".")), "limit"
    return None, "text"


def csv_val(v):
    """One tag value -> CSV text (whole numbers without a trailing .0, empty for missing)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def sig_of(v):
    """Shape of a raw cell: digits -> n (Y for 4 digits), words -> a."""
    if blank(v):
        return "(empty)"
    if isinstance(v, datetime):
        return "<datetime>"
    if isinstance(v, date):
        return "<date>"
    if isinstance(v, dtime):
        return "<time>"
    if isinstance(v, (int, float)):
        return "<number>"
    s = _SIG_WORD.sub("a", str(v).strip())
    s = _SIG_Y.sub("Y", s)
    return _SIG_WS.sub(" ", _SIG_N.sub("n", s))


# same result as tokenising with a callback, but each step runs inside the regex engine
_SIG_WORD, _SIG_Y, _SIG_N, _SIG_WS = (re.compile(p) for p in (r"[^\W\d_]+", r"(?<!\d)\d{4}(?!\d)", r"\d+", r"\s+"))


def valid(y, m, d, h, mi, s):
    if y < 100:
        y += 2000
    if not (1 <= m <= 12 and d >= 1 and h < 24 and mi < 60 and s < 60):
        return False
    dim = DIM[m] + (1 if m == 2 and y % 4 == 0 and (y % 100 != 0 or y % 400 == 0) else 0)
    return d <= dim


def fmt_parts(y, m, d, h, mi, s):
    return f"{d:02d}-{m:02d}-{y + 2000 if y < 100 else y:04d} {h:02d}:{mi:02d}:{s:02d}"


# ---------- reading cell text into numbers ----------
def time_from_text(s):
    n = [int(x) for x in NUM.findall(s)]
    if not n:
        return None
    h, m, sec = (n + [0, 0])[:3]
    ap = re.search(r"(?<![A-Za-z])([ap])\.?m\b", s, re.I)
    if ap:
        if ap.group(1).lower() == "p" and h < 12:
            h += 12
        if ap.group(1).lower() == "a" and h == 12:
            h = 0
    return h, m, sec


def time_parts(v):
    if isinstance(v, datetime):
        return v.hour, v.minute, v.second
    if isinstance(v, dtime):
        return v.hour, v.minute, v.second
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        secs = round((v % 1) * 86400) % 86400
        return secs // 3600, secs % 3600 // 60, secs % 60
    return time_from_text(str(v))


def row_parts(dv, tv, sep):
    """-> (signature, fixed, a, b, c, h, mi, s). a is None when the row cannot be read.
    a, b, c are the first three numbers of the date (typed Excel dates are given as day, month, year)."""
    sig = sig_of(dv) + ("|" + sig_of(tv) if sep else "")
    fixed, in_date = False, None
    if isinstance(dv, (datetime, date)) or (isinstance(dv, (int, float)) and not isinstance(dv, bool)):
        d = dv if isinstance(dv, datetime) else (datetime.combine(dv, dtime()) if isinstance(dv, date) else from_excel(dv))
        a, b, c, fixed, in_date = d.day, d.month, d.year, True, (d.hour, d.minute, d.second)
    else:
        s = str(dv)
        ms = list(NUM.finditer(s))
        if len(ms) < 3:
            return sig, False, None, None, None, None, None, None
        a, b, c = int(ms[0].group()), int(ms[1].group()), int(ms[2].group())
        rest = s[ms[2].end():]
        in_date = time_from_text(rest) if NUM.search(rest) else None
    if sep and not blank(tv):
        t = time_parts(tv)
        if t is None:
            return sig, fixed, None, None, None, None, None, None
    else:
        t = in_date or (0, 0, 0)
    return sig, fixed, a, b, c, t[0], t[1], t[2]


def date_ok(y, m, d):
    if y < 100:
        y += 2000
    return 1 <= m <= 12 and d >= 1 and d <= DIM[m] + (1 if m == 2 and y % 4 == 0 and (y % 100 != 0 or y % 400 == 0) else 0)


def time_ok(h, mi, s):
    return h < 24 and mi < 60 and s < 60


def read_row(dv, tv, sep, dcache, tcache):
    """row_parts() plus the date orders the row does not fit, with the work shared between rows.
    A text date and a text time each repeat many times in a big file, so each is read once and remembered.
    -> (signature, fixed, a, b, c, h, mi, s, bad) where bad is the tuple of orders that fail."""
    if not (sep and type(dv) is str and type(tv) in (str, float, int, type(None))):
        sig, fixed, a, b, c, h, mi, s = row_parts(dv, tv, sep)
        bad = ()
        if a is not None:
            t3 = (a, b, c)
            bad = tuple(o for o in (("dmy",) if fixed else ORD)
                        if not valid(t3[ORD[o][2]], t3[ORD[o][1]], t3[ORD[o][0]], h, mi, s))
        return sig, fixed, a, b, c, h, mi, s, bad
    dp = dcache.get(dv)
    if dp is None:
        ms = list(NUM.finditer(dv))
        if len(ms) < 3:
            dp = (sig_of(dv), None, None, None, None, True, ())
        else:
            a, b, c = int(ms[0].group()), int(ms[1].group()), int(ms[2].group())
            rest = dv[ms[2].end():]
            inner = time_from_text(rest) if NUM.search(rest) else None
            t3 = (a, b, c)
            dbad = tuple(o for o in ORD if not date_ok(t3[ORD[o][2]], t3[ORD[o][1]], t3[ORD[o][0]]))
            dp = (sig_of(dv), a, b, c, inner, inner is None or time_ok(*inner), dbad)
        if len(dcache) >= 100000:
            dcache.clear()
        dcache[dv] = dp
    sigd, a, b, c, inner, inner_ok, dbad = dp
    tp = tcache.get(tv)
    if tp is None:
        if blank(tv):
            tp = ("(empty)", None, True)
        else:
            t = time_parts(tv)
            tp = (sig_of(tv), t, t is not None and time_ok(*t))
        if len(tcache) >= 100000:
            tcache.clear()
        tcache[tv] = tp
    sigt, t, tok = tp
    sig = sigd + "|" + sigt
    if a is None:
        return sig, False, None, None, None, None, None, None, ()
    if blank(tv):
        t, tok = inner or (0, 0, 0), inner_ok
    elif t is None:
        return sig, False, None, None, None, None, None, None, ()
    return sig, False, a, b, c, t[0], t[1], t[2], (dbad if tok else tuple(ORD))


# ---------- reading the source file (streamed) ----------
def csv_setup(path):
    with open(path, "rb") as f:
        head = f.read(65536)
    try:
        codecs.getincrementaldecoder("utf-8-sig")().decode(head, final=False)
        enc = "utf-8-sig"
    except UnicodeDecodeError:
        enc = "latin-1"
    try:
        dialect = csv.Sniffer().sniff(head.decode(enc, errors="replace")[:5000], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    est = int(os.path.getsize(path) / max(1, len(head) / max(1, head.count(b"\n"))))
    return (enc, dialect), est


class FastFail(Exception):
    """The quick reader met something it does not understand. The caller falls back to openpyxl."""


# The quick reader streams the worksheet XML in chunks and cuts it up with regular expressions. It is
# several times faster than openpyxl, and it never loads the shared-string table up front (openpyxl does,
# which is what made big files sit on "loading the preview"). Strings are pulled in only as far as the
# rows being read need them.
ROW_RE = re.compile(r"<row\b([^>]*?)(?:/>|>(.*?)</row>)", re.S)
ROWNUM_RE = re.compile(r'\sr="(\d+)"')
CELL_RE = re.compile(r'<c\b(?=[^>]*?\sr="([A-Z]+)\d+")(?:(?=[^>]*?\ss="(\d+)"))?(?:(?=[^>]*?\st="(\w+)"))?'
                     r'[^>]*?(?:/>|>(.*?)</c>)', re.S)
SI_RE = re.compile(r"<si>(.*?)</si>|<si/>", re.S)
T_RE = re.compile(r"<t(?:\s[^>]*)?>(.*?)</t>", re.S)
RPH_RE = re.compile(r"<rPh\b.*?</rPh>", re.S)
DIM_RE = re.compile(r'<dimension\s+ref="[A-Z]+\d+(?::[A-Z]+(\d+))?"')
CHUNK = 1 << 22


def _xml_chunks(zf, member):
    dec = codecs.getincrementaldecoder("utf-8")()
    with zf.open(member) as f:
        while True:
            raw = f.read(CHUNK)
            text = dec.decode(raw, final=not raw)
            yield text, not raw
            if not raw:
                return


def _unesc(s):
    return html.unescape(s) if "&" in s else s


def _vtext(inner):
    """Text of the <v> element inside a cell body (or None)."""
    i = inner.find("<v")
    if i < 0:
        return None
    i = inner.find(">", i)
    j = inner.find("</v>", i)
    if i < 0 or j < 0:
        return None
    return inner[i + 1:j]


class FastBook:
    """Streaming .xlsx reader. Same interface as OpxBook: sheets, dim(), rows(), close()."""

    def __init__(self, path):
        self.zf = zipfile.ZipFile(path)
        names = set(self.zf.namelist())
        wbx = ET.fromstring(self.zf.read("xl/workbook.xml"))
        rels = {}
        rel_path = "xl/_rels/workbook.xml.rels"
        for r in ET.fromstring(self.zf.read(rel_path)):
            tgt = r.get("Target", "")
            tgt = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
            rels[r.get("Id")] = (r.get("Type", ""), tgt)
        self.epoch = CALENDAR_WINDOWS_1900
        self.paths, self.sheets, sst = {}, [], None
        for el in wbx.iter():
            tag = el.tag.rsplit("}", 1)[-1]
            if tag == "workbookPr" and el.get("date1904") in ("1", "true"):
                self.epoch = CALENDAR_MAC_1904
            elif tag == "sheet":
                rid = next((v for k, v in el.attrib.items() if k.endswith("}id")), None)
                typ, tgt = rels.get(rid, ("", ""))
                if typ.endswith("/worksheet") and tgt in names:
                    self.sheets.append(el.get("name"))
                    self.paths[el.get("name")] = tgt
        for typ, tgt in rels.values():
            if typ.endswith("/sharedStrings") and tgt in names:
                sst = tgt
        if not self.sheets:
            raise FastFail("no worksheets found")
        self.date_styles, self.td_styles = set(), set()
        if "xl/styles.xml" in names:
            self._read_styles(ET.fromstring(self.zf.read("xl/styles.xml")))
        self._sst_gen = self._strings(sst) if sst else iter(())
        self._sst = []
        self._cols = {}

    def _read_styles(self, root):
        custom, xfs = {}, []
        for el in root.iter():
            tag = el.tag.rsplit("}", 1)[-1]
            if tag == "numFmt":
                custom[int(el.get("numFmtId"))] = el.get("formatCode", "")
        for el in root:
            if el.tag.rsplit("}", 1)[-1] == "cellXfs":
                xfs = [int(x.get("numFmtId", 0)) for x in el if x.tag.rsplit("}", 1)[-1] == "xf"]
        for i, fid in enumerate(xfs):       # style ids are kept as text: that is how the cells carry them
            code = custom.get(fid) or BUILTIN_FORMATS.get(fid)
            if code and is_date_format(code):
                self.date_styles.add(str(i))
                if is_timedelta_format(code):
                    self.td_styles.add(str(i))

    def _strings(self, member):
        buf = ""
        for text, last in _xml_chunks(self.zf, member):
            buf += text
            pos = 0
            for m in SI_RE.finditer(buf):
                pos = m.end()
                body = m.group(1)
                if body is None:
                    yield ""
                    continue
                if "<rPh" in body:
                    body = RPH_RE.sub("", body)
                yield _unesc("".join(T_RE.findall(body)))
            buf = buf[pos:]

    def _str(self, i):
        sst = self._sst
        while len(sst) <= i:
            try:
                sst.append(next(self._sst_gen))
            except StopIteration:
                raise FastFail("shared string index out of range")
        return sst[i]

    def dim(self, name):
        with self.zf.open(self.paths[name]) as f:       # the <dimension> tag sits at the very top of the sheet
            m = DIM_RE.search(f.read(20000).decode("utf-8", "ignore"))
        return int(m.group(1)) if m and m.group(1) else None

    def _xml_rows(self, name):
        buf = ""
        for text, last in _xml_chunks(self.zf, self.paths[name]):
            buf += text
            pos = 0
            for m in ROW_RE.finditer(buf):
                pos = m.end()
                yield m.group(1), m.group(2)
            buf = buf[pos:]

    def rows(self, name):
        cols, dstyles, tstyles, epoch, getstr = self._cols, self.date_styles, self.td_styles, self.epoch, self._str
        last = 0
        for attrs, body in self._xml_rows(name):
            m = ROWNUM_RE.search(attrs)
            rn = int(m.group(1)) if m else last + 1
            if rn <= last:
                raise FastFail("rows are out of order")
            while last + 1 < rn:            # keep row numbers aligned with the sheet, like openpyxl does
                last += 1
                yield ()
            last = rn
            if not body:
                yield ()
                continue
            cells = CELL_RE.findall(body)       # (column letters, style, type, inner xml); "" where absent
            if len(cells) != body.count("<c "):
                raise FastFail("could not read every cell of a row")
            row = []
            for letters, st, t, inner in cells:
                ci = cols.get(letters)
                if ci is None:
                    ci = cols[letters] = column_index_from_string(letters)
                w = len(row)
                if ci != w + 1:
                    if ci <= w:
                        raise FastFail("cells are out of order")
                    row.extend([None] * (ci - 1 - w))
                v = None
                if inner:
                    if not t or t == "n":
                        i = inner.find("<v>")
                        if i >= 0:
                            x = inner[i + 3:inner.find("</v>", i)]
                            if x:
                                v = float(x) if ("." in x or "E" in x or "e" in x) else int(x)
                                if dstyles and (st or "0") in dstyles:
                                    try:
                                        v = from_excel(v, epoch, timedelta=st in tstyles)
                                    except (OverflowError, ValueError):
                                        v = "#VALUE!"
                        elif "<v" in inner:
                            raise FastFail("unexpected <v> element")
                    elif t == "s":
                        x = _vtext(inner)
                        v = getstr(int(x)) if x else None
                    elif t == "str" or t == "e":
                        x = _vtext(inner)
                        v = (_unesc(x) or None) if x is not None else None
                    elif t == "inlineStr":
                        v = _unesc("".join(T_RE.findall(RPH_RE.sub("", inner)))) if "<is" in inner else None
                    elif t == "b":
                        x = _vtext(inner)
                        v = bool(int(x)) if x else None
                    else:
                        raise FastFail(f"cell type '{t}' is not handled")
                row.append(v)
            yield tuple(row)

    def close(self):
        try:
            self.zf.close()
        except Exception:
            pass


class OpxBook:
    """openpyxl fallback with the same interface (slower, and it loads every shared string up front)."""

    def __init__(self, path):
        self.wb = load_workbook(path, read_only=True, data_only=True)
        self.sheets = [ws.title for ws in self.wb.worksheets]

    def dim(self, name):
        try:
            return self.wb[name].max_row
        except Exception:
            return None

    def rows(self, name):
        ws = self.wb[name]
        ws.reset_dimensions()
        yield from ws.iter_rows(values_only=True)

    def close(self):
        try:
            self.wb.close()
        except Exception:
            pass


def open_book(path, quick=True):
    if quick and not os.environ.get("DT_SLOW_READER"):
        try:
            return FastBook(path)
        except Exception as e:
            print(f"Quick reader not used ({e}); falling back to openpyxl.")
    return OpxBook(path)


def rows_of(name, book):
    if S["kind"] == "csv":
        enc, dialect = S["csv"]
        with open(S["path"], newline="", encoding=enc, errors="replace") as f:
            yield from csv.reader(f, dialect)
    else:
        yield from book.rows(name)


def get_book():
    if S["book"] is None:
        S["book"] = open_book(S["path"])
    return S["book"]


def close_book():
    if S["book"] is not None:
        S["book"].close()
        S["book"] = None


def open_source(path, name):
    close_book()
    S.update(path=path, name=name, outs={}, pat=[], tags=[], job=None, db=None, sheets_used=None)
    S["kind"] = "csv" if path.lower().endswith(".csv") else "xlsx"
    if S["kind"] == "csv":
        S["csv"], est = csv_setup(path)
        S["sheets"], S["est"] = ["CSV"], {"CSV": est}
    else:
        book = get_book()
        S["sheets"] = list(book.sheets)
        S["est"] = {}
        for s in book.sheets:
            try:
                S["est"][s] = book.dim(s)
            except Exception:
                S["est"][s] = None
    return {"name": name, "size": os.path.getsize(path),
            "sheets": [{"name": s, "rows": S["est"].get(s)} for s in S["sheets"]]}


def api_open_path(p):
    path = str(p["path"]).strip().strip('"').strip("'")
    if not os.path.isfile(path):
        raise ValueError(f"File not found: {path}")
    if not path.lower().endswith((".xlsx", ".xlsm", ".csv")):
        raise ValueError("Use an .xlsx, .xlsm or .csv file.")
    return open_source(path, os.path.basename(path))


def api_preview(p):
    for attempt in (1, 2):
        out = []
        g = rows_of(p["sheet"], get_book() if S["kind"] == "xlsx" else None)
        try:
            for i, r in enumerate(g):
                if i >= 15:
                    break
                r = list(r) + [None] * 12
                out.append([("" if v is None else str(v))[:22] for v in r[:12]])
            return {"rows": out}
        except FastFail as e:
            if attempt == 2:
                raise
            print(f"Quick reader gave up on the preview ({e}); using openpyxl.")
            close_book()
            S["book"] = OpxBook(S["path"])
        finally:
            g.close()


# ---------- jobs (run in a thread, polled by the UI) ----------
def start_job(fn, *args):
    if S["job"] and S["job"]["status"] == "running":
        raise ValueError("Another step is still running.")
    j = {"status": "running", "phase": "", "detail": "", "done": 0, "total": 0, "t0": time.time(),
         "cancel": False, "result": None, "error": None}
    S["job"] = j

    def run():
        try:
            j["result"] = fn(j, *args)
            j["status"] = "done"
        except Cancelled:
            j["status"] = "cancelled"
        except Exception as e:
            traceback.print_exc()
            j["error"], j["status"] = str(e), "error"
    threading.Thread(target=run, daemon=True).start()
    return {"started": True}


def check(j):
    if j["cancel"]:
        raise Cancelled()


def api_job(_=None):
    j = S["job"]
    if not j:
        return {"status": "idle"}
    return {"status": j["status"], "phase": j["phase"], "detail": j["detail"], "done": j["done"], "total": j["total"],
            "elapsed": round(time.time() - j["t0"], 1), "error": j["error"],
            "result": j["result"] if j["status"] == "done" else None}


def api_cancel(_=None):
    if S["job"]:
        S["job"]["cancel"] = True
    return {"ok": True}


# ---------- step 1: read the file once into a temporary database ----------
def api_extract(p):
    sep = p["mode"] == "separate"
    L = {"sep": sep, "first": int(p["first_row"]), "dc": parse_col(p["date_col"]),
         "tc": parse_col(p["time_col"]) if sep else None, "tag": parse_col(p["tag_col"]), "hdr": int(p["header_row"])}
    if L["hdr"] and L["hdr"] >= L["first"]:
        raise ValueError("The row with tag names must be above the first data row (use 0 if there are no tag names).")
    if not p["sheets"]:
        raise ValueError("Select at least one sheet.")
    return start_job(extract_job, L, list(p["sheets"]))


def extract_job(j, L, sheets):
    close_book()
    if S["kind"] != "xlsx":
        return _extract(j, L, sheets, None)
    book = open_book(S["path"])
    try:
        return _extract(j, L, sheets, book)
    except FastFail as e:       # unusual file layout: start again with the slower, fully general reader
        print(f"Quick reader gave up ({e}); restarting with openpyxl.")
        j["phase"], j["detail"] = "Reading the file", "Unusual layout, using the slower reader"
        return _extract(j, L, sheets, OpxBook(S["path"]))


def _extract(j, L, sheets, book):
    os.makedirs(WORK, exist_ok=True)
    dbp = os.path.join(WORK, "work.sqlite")
    if os.path.exists(dbp):
        os.remove(dbp)
    db = sqlite3.connect(dbp)
    db.executescript("PRAGMA journal_mode=OFF; PRAGMA synchronous=OFF; PRAGMA cache_size=-200000;"
                     "CREATE TABLE raw(rid INTEGER PRIMARY KEY, sh INT, rn INT, sig INT, a INT, b INT, c INT, h INT, mi INT, s INT, ts INT);"
                     "CREATE TABLE vals(rid INTEGER PRIMARY KEY, data BLOB);")
    sep, first, dc, tc, tagc, hdr = L["sep"], L["first"], L["dc"], L["tc"], L["tag"], L["hdr"]
    tags, tagids, pats, sigids = [], {}, [], {}
    skipped, skipped_total, blank_rows, rid, rows_read = [], 0, 0, 0, 0
    raw_b, val_b, dcache, tcache, dup_cols = [], [], {}, {}, False
    n_limit, n_text, text_seen = 0, 0, Counter()
    j["phase"], j["total"], j["done"] = "Reading the file", sum(S["est"].get(s) or 0 for s in sheets), 0

    def flush():
        db.executemany("INSERT INTO raw(rid,sh,rn,sig,a,b,c,h,mi,s) VALUES(?,?,?,?,?,?,?,?,?,?)", raw_b)
        db.executemany("INSERT INTO vals VALUES(?,?)", val_b)
        raw_b.clear()
        val_b.clear()

    try:
        for si, sh in enumerate(sheets):
            names, colmap, sheet_tids = None, {}, set()
            g = rows_of(sh, book)
            try:
                for rn, row in enumerate(g, 1):
                    if rn == hdr:
                        names = row
                    if rn < first:
                        continue
                    rows_read += 1
                    if rows_read % 5000 == 0:
                        check(j)
                        j["done"], j["detail"] = rows_read, f"Sheet {si + 1} of {len(sheets)}: {sh}"
                    dv = row[dc - 1] if dc <= len(row) else None
                    if blank(dv):
                        if any(not blank(x) for x in row[tagc - 1:]):
                            skipped_total += 1
                            if len(skipped) < 500:
                                skipped.append([sh, rn, "date is empty but the row has tag values"])
                        else:
                            blank_rows += 1
                        continue
                    tv = row[tc - 1] if tc and tc <= len(row) else None
                    sig, fixed, a, b, c, h, mi, s, bad = read_row(dv, tv, sep, dcache, tcache)
                    sid = sigids.get(sig)
                    if sid is None:
                        if len(pats) >= MAX_PATTERNS:
                            sid = 0
                        else:
                            sid = sigids[sig] = len(pats) + 1
                            p = {"id": sid, "sig": sig, "fixed": fixed, "unreadable": a is None, "count": 0,
                                 "example": (show(dv) + (" | " + show(tv) if sep else ""))[:80], "loc": [sh, rn],
                                 "fail": {o: 0 for o in ORD}, "first_fail": {o: [] for o in ORD},
                                 "parsed": {o: None for o in ORD}}
                            if a is not None:
                                t3 = (a, b, c)
                                for o in (("dmy",) if fixed else ORD):
                                    di, mo, yi = ORD[o]
                                    if valid(t3[yi], t3[mo], t3[di], h, mi, s):
                                        p["parsed"][o] = fmt_parts(t3[yi], t3[mo], t3[di], h, mi, s)
                            pats.append(p)
                    if sid:
                        p = pats[sid - 1]
                        p["count"] += 1
                        for o in bad:
                            p["fail"][o] += 1
                            ff = p["first_fail"][o]
                            if len(ff) < 5:
                                ff.append([sh, rn, a, b, c, h, mi, s])
                    rid += 1
                    raw_b.append((rid, si, rn, sid, a, b, c, h, mi, s))
                    vals = []
                    for ci, v in enumerate(row[tagc - 1:], tagc - 1):
                        if v is None:
                            continue
                        tp = type(v)
                        if tp is str and not v.strip():
                            continue
                        tid = colmap.get(ci)
                        if tid is None:
                            hname = names[ci] if names and ci < len(names) else None
                            nm = str(hname).strip() if not blank(hname) else f"{sh}!{get_column_letter(ci + 1)}"
                            tid = tagids.get(nm)
                            if tid is None:
                                tid = tagids[nm] = len(tags)
                                tags.append(nm)
                            if tid in sheet_tids:       # two columns of one sheet carry the same tag name
                                dup_cols = True
                            sheet_tids.add(tid)
                            colmap[ci] = tid
                        if tp is str:
                            raw_txt = v
                            v, note = clean_value(v)
                            if note == "limit":
                                n_limit += 1
                            elif note == "text":
                                n_text += 1
                                k = raw_txt.strip()
                                if k in text_seen or len(text_seen) < 1000:     # keep the examples list bounded
                                    text_seen[k] += 1
                            if v is None:
                                continue
                        elif tp is not float and tp is not int and isinstance(v, (datetime, date, dtime)):
                            v = str(v)
                        vals.append((tid, v))
                    if vals:
                        val_b.append((rid, pickle.dumps(vals, 4)))
                    if len(raw_b) >= 20000:
                        flush()
            finally:
                g.close()
        flush()
        db.commit()
    finally:
        db.close()
        if book:
            book.close()
    for p in pats:
        if p["fixed"]:
            for o in ORD:
                p["fail"][o], p["first_fail"][o], p["parsed"][o] = p["fail"]["dmy"], p["first_fail"]["dmy"], p["parsed"]["dmy"]
    S.update(db=dbp, pat=pats, tags=tags, skipped=skipped, skipped_total=skipped_total, sheets_used=list(sheets),
             dup_cols=dup_cols, n_limit=n_limit, n_text=n_text,
             text_examples=[[t, n] for t, n in text_seen.most_common(10)])
    j["done"] = rows_read
    return {"rows": rows_read, "blank": blank_rows, "skipped_total": skipped_total, "tags": len(tags),
            "stored": rid, "patterns": pats}


# ---------- step 2: compute timestamps, merge, write files ----------
class Out:
    """Streams rows into a CSV. There is no row limit, so a multi-GB result stays one file.
    utf-8-sig so Excel reads accents correctly; timestamps are written as DD-MM-YYYY HH:mm:ss text.
    A CSV carries no cell types: Excel guesses them when it opens the file, so with a comma-decimal
    regional setting 101.5 can arrive as text. Use XlsxOut when numbers must be real numbers."""
    ext = ".csv"

    def __init__(self, path, header):
        self.path = path
        self.f = open(path, "w", newline="", encoding="utf-8-sig", buffering=1 << 20)
        self.w = csv.writer(self.f)
        self.w.writerow(header)
        self.rows = 0

    def add(self, ts, vals):
        self.rows += 1
        self.w.writerow([(EPOCH + timedelta(seconds=ts)).strftime(OUT_FMT)] + [csv_val(v) for v in vals])

    def close(self):
        self.f.close()


def xl_val(v):
    """One tag value -> what goes in an Excel cell. Numbers stay numbers (whole floats become ints),
    anything that is not a finite number is left as text, and missing values stay empty."""
    if v is None:
        return None
    if isinstance(v, float):
        if not math.isfinite(v):
            return None
        return int(v) if v.is_integer() and abs(v) < 1e15 else v
    if isinstance(v, str):
        return ILLEGAL_CHARACTERS_RE.sub("", v)
    return v


class XlsxOut:
    """Streams rows into an .xlsx. Every tag value is written as a numeric cell (never text); the timestamp
    stays DD-MM-YYYY HH:mm:ss text. A sheet holds at most 1,048,576 rows, so a longer result continues on
    'Data 2', 'Data 3', ... with the header repeated."""
    ext = ".xlsx"
    MAX_ROWS = 1048576

    def __init__(self, path, header, sheet="Data"):
        self.path, self.sheet, self.rows, self.n_sheets = path, sheet, 0, 0
        self.header = [ILLEGAL_CHARACTERS_RE.sub("", str(h)) for h in header]
        self.wb = Workbook(write_only=True)
        self._new_sheet()

    def _new_sheet(self):
        self.n_sheets += 1
        self.ws = self.wb.create_sheet(self.sheet if self.n_sheets == 1 else f"{self.sheet} {self.n_sheets}")
        self.ws.append(self.header)
        self.left = self.MAX_ROWS - 1

    def add(self, ts, vals):
        if not self.left:
            self._new_sheet()
        self.left -= 1
        self.rows += 1
        self.ws.append([(EPOCH + timedelta(seconds=ts)).strftime(OUT_FMT)] + [xl_val(v) for v in vals])

    def close(self):
        self.wb.save(self.path)


def api_build(p):
    if not S["db"] or not os.path.exists(S["db"]):
        raise ValueError("Read the file first (step 2).")
    return start_job(build_job, p.get("formats", {}), p.get("output", "xlsx"))


def build_job(j, formats, output="xlsx"):
    pats, tags = S["pat"], S["tags"]
    Writer = Out if output == "csv" else XlsxOut
    ext = Writer.ext
    db = sqlite3.connect(S["db"])
    db.executescript("PRAGMA journal_mode=OFF; PRAGMA synchronous=OFF; PRAGMA cache_size=-200000;"
                     "DROP TABLE IF EXISTS dups;"
                     "CREATE TABLE dups(k INT, ts INT, tag INT, v, sh INT, rn INT, kv, ksh INT, krn INT);")
    j["phase"], j["detail"] = "Computing timestamps", "Applying your formats to every row"
    cols = "abc"
    def case(pos):
        parts = []
        for p in pats:
            o = "dmy" if p["fixed"] else (formats.get(str(p["id"])) or {}).get("order", "dmy")
            parts.append(f"WHEN {p['id']} THEN {cols[ORD[o][pos]]}")
        return "CASE sig " + " ".join(parts) + " END"
    if pats:
        D, M, Y0 = case(0), case(1), case(2)
        Y = f"(CASE WHEN {Y0}<100 THEN {Y0}+2000 ELSE {Y0} END)"
        ds = f"printf('%04d-%02d-%02d', {Y}, {M}, {D})"
        db.execute(f"UPDATE raw SET ts = CASE WHEN a IS NOT NULL AND h<24 AND mi<60 AND s<60 "
                   f"AND strftime('%d', {ds}) = printf('%02d', {D}) "
                   f"THEN CAST(strftime('%s', {ds}) AS INTEGER) + h*3600 + mi*60 + s END")
        db.commit()
    total = db.execute("SELECT count(*) FROM raw WHERE ts IS NOT NULL").fetchone()[0]
    unread = db.execute("SELECT count(*) FROM raw WHERE ts IS NULL").fetchone()[0]
    check(j)

    for f in glob.glob(os.path.join(WORK, "out_*.csv")) + glob.glob(os.path.join(WORK, "out_*.xlsx")):
        os.remove(f)
    S["outs"] = {}
    stem = os.path.splitext(S["name"])[0]
    main_name = f"{stem}_normalized{ext}"
    main = Writer(os.path.join(WORK, "out_" + main_name), ["Timestamp"] + tags)
    T = len(tags)
    j["phase"], j["total"], j["done"] = "Merging and writing the main file", total, 0
    n_ts, same, n_dup = 0, 0, 0
    pend = []
    single_ok = not S.get("dup_cols")   # a timestamp seen once can skip the duplicate check, unless two columns share a tag

    def emit(ts, group):
        """Write one timestamp. group = every source row that landed on it: [(sheet, row number, [(tag, value)])]."""
        nonlocal n_ts, n_dup, same
        row = [None] * T
        if len(group) == 1 and single_ok:
            for tid, v in group[0][2]:
                row[tid] = v
        else:
            slot = {}
            for sh, rn, vals in group:
                for tid, v in vals:
                    occ = slot.setdefault(tid, [])
                    if any(v == o[0] for o in occ):
                        same += 1       # identical value repeated: nothing to keep twice
                    else:
                        occ.append((v, sh, rn))
            for tid, occ in slot.items():
                row[tid] = occ[0][0]
                for k in range(1, len(occ)):
                    n_dup += 1
                    pend.append((k + 1, ts, tid, occ[k][0], occ[k][1], occ[k][2], occ[0][0], occ[0][1], occ[0][2]))
            if len(pend) >= 5000:
                db.executemany("INSERT INTO dups VALUES(?,?,?,?,?,?,?,?,?)", pend)
                pend.clear()
        main.add(ts, row)
        n_ts += 1

    cur_rows = db.execute("SELECT rid, ts, sh, rn FROM raw WHERE ts IS NOT NULL ORDER BY ts, rid")
    look = db.cursor()
    cur, group = None, []
    for i, (rid, ts, sh, rn) in enumerate(cur_rows, 1):
        if i % 5000 == 0:
            check(j)
            j["done"], j["detail"] = i, f"{n_ts:,} timestamps written"
        if ts != cur:
            if group:
                emit(cur, group)
            cur, group = ts, []
        r = look.execute("SELECT data FROM vals WHERE rid=?", (rid,)).fetchone()
        group.append((sh, rn, pickle.loads(r[0]) if r else ()))
    if group:
        emit(cur, group)
    if pend:
        db.executemany("INSERT INTO dups VALUES(?,?,?,?,?,?,?,?,?)", pend)
        pend.clear()
    db.commit()
    j["phase"], j["detail"] = "Saving the main file", main_name
    main.close()
    S["outs"][main_name] = main.path
    files = [{"name": main_name, "kind": "main", "rows": n_ts, "tag_count": T, "tags": tags[:12]}]

    maxk = db.execute("SELECT max(k) FROM dups").fetchone()[0] or 1
    for k in range(2, maxk + 1):
        check(j)
        fname = f"{stem}_duplicates_{k}{ext}"
        j["phase"], j["detail"] = "Writing duplicate files", fname
        kt = [t for (t,) in db.execute("SELECT DISTINCT tag FROM dups WHERE k=? ORDER BY tag", (k,))]
        pos = {t: i for i, t in enumerate(kt)}
        out = Writer(os.path.join(WORK, "out_" + fname), ["Timestamp"] + [tags[t] for t in kt])
        cur_k, row, nrows = None, None, 0
        for ts, tag, v in db.execute("SELECT ts, tag, v FROM dups WHERE k=? ORDER BY ts, tag", (k,)):
            if ts != cur_k:
                if row is not None:
                    out.add(cur_k, row)
                    nrows += 1
                cur_k, row = ts, [None] * len(kt)
            row[pos[tag]] = v
        if row is not None:
            out.add(cur_k, row)
            nrows += 1
        out.close()
        S["outs"][fname] = out.path
        files.append({"name": fname, "kind": f"occurrence {k}", "rows": nrows, "tag_count": len(kt),
                      "tags": [tags[t] for t in kt][:12]})

    sheet_names = S.get("sheets_used") or S["sheets"]
    def src(si, rn):
        return f"{sheet_names[si]}!{rn}" if si < len(sheet_names) else f"?!{rn}"
    dups = [{"ts": (EPOCH + timedelta(seconds=ts)).strftime(OUT_FMT), "tag": tags[tag], "kept": kv, "kept_src": src(ksh, krn),
             "extra": v, "extra_src": src(sh, rn), "file": f"{stem}_duplicates_{k}{ext}"}
            for k, ts, tag, v, sh, rn, kv, ksh, krn in
            db.execute("SELECT k, ts, tag, v, sh, rn, kv, ksh, krn FROM dups ORDER BY ts, tag, k LIMIT 2000")]
    skipped = list(S["skipped"])
    room = 500 - len(skipped)
    if room > 0 and unread:
        for si, rn in db.execute("SELECT sh, rn FROM raw WHERE ts IS NULL ORDER BY rid LIMIT ?", (room,)):
            skipped.append([sheet_names[si] if si < len(sheet_names) else "?", rn, "date or time cannot be read with the chosen format"])
    db.close()
    return {"timestamps": n_ts, "tags": T, "dup_total": n_dup, "same": same, "files": files, "dups": dups,
            "skipped": skipped, "skipped_total": S["skipped_total"] + unread,
            "limit_cells": S.get("n_limit", 0), "text_cells": S.get("n_text", 0),
            "text_examples": S.get("text_examples", [])}


# ---------- server ----------
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _ok_origin(self):
        """Only accept requests addressed to this local server (blocks other websites and DNS-rebinding)."""
        if self.headers.get("Host", "") not in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
            return False
        origin = self.headers.get("Origin")
        return origin is None or origin in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}")

    def _send(self, code, body, ctype="application/json", headers=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _file(self, path, name, ctype):
        size = os.path.getsize(path)
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(size))
        ascii_name = name.encode("ascii", "replace").decode().replace('"', "_")
        self.send_header("Content-Disposition", f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quote(name)}")
        self.end_headers()
        with open(path, "rb") as f:
            while True:
                chunk = f.read(1 << 20)
                if not chunk:
                    break
                self.wfile.write(chunk)

    def do_GET(self):
        if not self._ok_origin():
            return self._send(403, "forbidden", "text/plain")
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            with open(os.path.join(HERE, "datetime_normalizer.html"), "rb") as f:
                self._send(200, f.read(), "text/html; charset=utf-8")
        elif path == "/favicon.ico":
            self._send(204, b"", "image/x-icon")
        elif path == "/api/job":
            self._send(200, json.dumps(api_job(), default=str))
        elif path == "/download_zip" and S["outs"]:
            zp = os.path.join(WORK, "normalized_files.zip")
            with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as z:
                for name, fp in S["outs"].items():
                    z.write(fp, name)
            self._file(zp, "normalized_files.zip", "application/zip")
        elif path == "/download":
            name = parse_qs(urlparse(self.path).query).get("name", [""])[0]
            fp = S["outs"].get(name)
            if not fp:
                return self._send(404, "not found", "text/plain")
            xl = name.lower().endswith(".xlsx")
            self._file(fp, name, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if xl else "text/csv; charset=utf-8")
        else:
            self._send(404, "not found", "text/plain")

    def do_POST(self):
        if not self._ok_origin():
            return self._send(403, json.dumps({"error": "forbidden"}))
        n = int(self.headers.get("Content-Length", 0))
        try:
            if self.path == "/api/upload":      # stream to disk so a multi-GB file never sits in memory
                os.makedirs(WORK, exist_ok=True)
                close_book()
                for f in glob.glob(os.path.join(WORK, "upload_*")):
                    os.remove(f)
                name = os.path.basename(unquote(self.headers.get("X-Filename", "data.xlsx")))
                dest = os.path.join(WORK, "upload_" + name)
                with open(dest, "wb") as f:
                    left = n
                    while left > 0:
                        chunk = self.rfile.read(min(1 << 20, left))
                        if not chunk:
                            break
                        f.write(chunk)
                        left -= len(chunk)
                res = open_source(dest, name)
            else:
                p = json.loads(self.rfile.read(n) or b"{}")
                fn = {"/api/open_path": api_open_path, "/api/preview": api_preview, "/api/extract": api_extract,
                      "/api/build": api_build, "/api/cancel": api_cancel}[self.path]
                res = fn(p)
            self._send(200, json.dumps(res, default=str))
        except Exception as e:
            traceback.print_exc()
            self._send(400, json.dumps({"error": str(e)}))


def main():
    global PORT
    args = sys.argv[1:]
    open_browser = "--no-browser" not in args
    if "--port" in args:
        PORT = int(args[args.index("--port") + 1])
    os.makedirs(WORK, exist_ok=True)
    srv = None
    for port in range(PORT, PORT + 20):
        try:
            srv = ThreadingHTTPServer(("127.0.0.1", port), Handler)
            PORT = port
            break
        except OSError:
            continue
    if srv is None:
        print("Could not open a local port.")
        sys.exit(1)
    url = f"http://127.0.0.1:{PORT}"
    print(f"Datetime Normalizer running at {url}  (Ctrl+C to stop)")
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        sys.exit(0)


if __name__ == "__main__":
    main()
