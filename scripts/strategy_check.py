"""Edge or Luck — checks of a list of trades and a report.

Commands:
  python strategy_check.py inspect FILE
      tables of the file (sheets, sections), the header row found, columns, first rows, a guess of what each column means;
      decimal separator and date order; strategy settings (Properties sheet)
  python strategy_check.py normalize FILE --map MAP.json --out trades.csv
      bring any list of trades to one table: entry_time, exit_time, side, entry_price, exit_price, qty, pnl, fee, stop
  python strategy_check.py run trades.csv --params PARAMS.json --out DIR [--lang ru|en | --strings FILE.json] [--sheet-lang ru|en]
      all checks → DIR/results.json, DIR/summary.md (conclusion for chat), DIR/report.md (main report, one file: the block charts are
      Mermaid charts inside the text), DIR/report.png, DIR/report.pdf (summary sheet)

All method and styling numbers — assets/config.json; captions in languages — assets/strings.json. Parameters are described in SKILL.md.
"""
import argparse
import csv
import datetime as _dt
import html.parser
import json
import math
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

NORM_COLS = ["entry_time", "exit_time", "side", "entry_price", "exit_price", "qty", "pnl", "fee", "stop"]
LONG_WORDS = ["long", "buy", "bot", "лонг", "покуп", "купл", "длин", "bid", "compra", "achat", "kauf"]
SHORT_WORDS = ["short", "sell", "sld", "шорт", "продаж", "корот", "ask", "venta", "vente", "verkauf"]
CLOSE_WORDS = ["close", "закры", "exit", "выход", "cierre", "fermeture"]
GUESS = {  # words in column names → meaning (inspect only hints; the model decides, and asks when in doubt)
    "entry_time": ["entry time", "open time", "opened", "opening time", "время входа", "время открытия", "открыт", "entry date",
                   "open date", "дата входа", "дата открытия"],
    "exit_time": ["exit time", "close time", "closed", "closing time", "время выхода", "время закрытия", "закрыт", "exit date",
                  "close date", "дата выхода", "дата закрытия"],
    "time": ["date/time", "date and time", "datetime", "time", "date", "время", "дата", "date(utc)", "create time", "trade time",
             "дата заключения"],
    "side": ["side", "direction", "type", "направлен", "сторона", "тип", "buy/sell", "long/short", "операция", "вид сделки", "action"],
    "entry_price": ["entry price", "open price", "avg entry", "цена входа", "цена открытия", "вход", "opening price"],
    "exit_price": ["exit price", "close price", "avg close", "цена выхода", "цена закрытия", "выход", "closing price"],
    "price": ["price", "цена", "avg price", "fill price", "filled price", "цена за единицу"],
    "qty": ["qty", "quantity", "size", "contracts", "amount", "volume", "position size", "объём", "объем", "количество", "лот",
            "кол-во", "executed", "filled"],
    "pnl": ["p&l", "pnl", "profit", "realized", "net p&l", "прибыль", "результат", "доход", "net usd", "gross usd"],
    "fee": ["fee", "commission", "комисс", "fees"],
    "stop": ["stop", "sl", "s / l", "s/l", "стоп"],
    "symbol": ["symbol", "ticker", "instrument", "pair", "contracts", "item", "инструмент", "тикер", "пара", "бумага", "код актива"],
    "trade_id": ["trade #", "trade id", "trade no", "№ сделки", "сделка #", "сделка №"],
}


# ───────────────────────────── common helpers ─────────────────────────────

def load_config(assets):
    p = Path(assets) / "config.json"
    if not p.exists():
        sys.exit(f"Missing {p}. Pass --assets <folder with config.json and fonts/>.")
    return json.loads(p.read_text(encoding="utf-8"))


def default_assets():
    """The assets folder: next to the script (../assets — Claude skill) or in the same folder (ChatGPT: everything in /mnt/data)."""
    here = Path(__file__).resolve().parent
    for p in [here.parent / "assets", here, Path.cwd(), Path("/mnt/data")]:
        if (p / "config.json").exists():
            return p
    return here.parent / "assets"


DATE_RE = re.compile(r"^\s*(\d{1,4})[./-](\d{1,2})[./-](\d{1,4})")
NUM_RE = re.compile(r"[-+]?\d[\d.,]*(?:[eE][-+]?\d+)?")


def cell_str(v):
    """Cell → string: an Excel date without time — "2024-01-05", a time — "09:35:00", an integer — without ".0"."""
    if v is None or (isinstance(v, float) and np.isnan(v)) or v is pd.NaT:
        return ""
    if isinstance(v, (pd.Timestamp, _dt.datetime)):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second, v.microsecond) == (0, 0, 0, 0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, _dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, _dt.time):
        return v.strftime("%H:%M:%S")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def looks_date(t):
    return bool(DATE_RE.match(t)) and (":" in t or t.count(".") == 2 or t.count("/") == 2 or t.count("-") == 2)


def decimal_votes(values):
    """Votes for the decimal separator over number strings: (comma, dot). Dates and times are not counted."""
    com = dot = 0
    for v in values:
        if not isinstance(v, str):
            continue
        t = v.strip().replace("\xa0", "").replace(" ", "").replace(" ", "")
        if not t or looks_date(t) or ":" in t:
            continue
        m = NUM_RE.search(t)
        if not m:
            continue
        x = m.group(0)
        if "," in x and "." in x:
            com, dot = (com + 1, dot) if x.rfind(",") > x.rfind(".") else (com, dot + 1)
        elif "," in x:
            parts = x.split(",")
            if len(parts) == 2 and len(parts[1]) != 3:
                com += 1
            elif len(parts) > 2:
                dot += 1  # 1,234,567 — comma as thousands separator
        elif "." in x:
            parts = x.split(".")
            if len(parts) == 2 and len(parts[1]) != 3:
                dot += 1
            elif len(parts) > 2:
                com += 1  # 1.234.567 — dot as thousands separator
    return com, dot


def guess_decimal(df):
    """Decimal separator of the file: "," or ".". First for each column with unambiguous numbers; the overall result — by majority."""
    com = dot = 0
    for c in df.columns:
        a, b = decimal_votes(df[c].tolist())
        com, dot = com + a, dot + b
    return "," if com > dot else "."


def to_num(s, decimal=None):
    """Number from a cell: "1 234,5", "$1,234.50", "-0.5%", "(12.3)", "0.001BTC", "43.21 USDT", "−5" → float.
    decimal — "," or "."; not set — from the column itself (unambiguous cases), otherwise a dot."""
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    if decimal is None:
        a, b = decimal_votes(s.tolist())
        decimal = "," if a > b else "."

    def one(v):
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return np.nan
        if isinstance(v, (int, float, np.integer, np.floating)):
            return float(v)
        t = str(v).strip().replace("−", "-").replace("–", "-").replace("\xa0", "").replace(" ", "").replace(" ", "")
        if t in ("", "-", "—", "nan", "None", "NaN"):
            return np.nan
        neg = t.startswith("(") and t.endswith(")")
        m = NUM_RE.search(t)
        if not m:
            return np.nan
        x = m.group(0)
        pre = t[:m.start()]
        if pre.endswith("-") or "-" in pre.replace(" ", "")[-2:]:  # «-$12.5», «USD -12»
            x = "-" + x.lstrip("+-")
        if decimal == ",":
            x = x.replace(".", "").replace(",", ".")
        else:
            x = x.replace(",", "")
        try:
            r = float(x)
        except ValueError:
            return np.nan
        return -abs(r) if neg else r
    return s.map(one).astype(float)


def guess_dayfirst(values):
    """Order "day.month" or "month/day" from the dates themselves: a number greater than 12 in the first or second place; dots — day first."""
    first = second = dots = slash = 0
    for v in values:
        m = DATE_RE.match(str(v))
        if not m or len(m.group(1)) == 4:
            continue
        a, b = int(m.group(1)), int(m.group(2))
        first += a > 12
        second += b > 12
        dots += "." in str(v)[:6]
        slash += "/" in str(v)[:6]
    if first and not second:
        return True
    if second and not first:
        return False
    return dots > 0 and dots >= slash


def to_time(s, dayfirst=None):
    """Time from cells. Numbers: Unix seconds/milliseconds or Excel days. dayfirst=None — day and month order from the dates themselves."""
    if pd.api.types.is_numeric_dtype(s):
        v = s.astype(float)
        med = v.median()
        if 1e4 < med < 1e5:  # Excel days (1900): 45296.4 = 2024-01-05 09:36
            return pd.to_datetime(v, unit="D", origin="1899-12-30")
        unit = "ms" if med > 1e11 else "s"
        return pd.to_datetime(v, unit=unit)
    st = s.map(cell_str)
    nums = pd.to_numeric(st, errors="coerce")
    if nums.notna().mean() > 0.9:
        return to_time(nums, dayfirst)
    if dayfirst is None:
        dayfirst = guess_dayfirst(st.tolist())
    st = st.str.replace(r"\s*\((UTC|GMT)[^)]*\)\s*$", "", regex=True)
    t = pd.to_datetime(st, dayfirst=dayfirst, errors="coerce", format="mixed", utc=True)
    return t.dt.tz_localize(None)


def to_side(s, fills=False):
    """Direction → 1 (long / buy) or −1 (short / sell).
    fills=True — an execution row: "Close long" — a sell, "Close short" — a buy; "Buy" / "Sell" — as is."""
    def one(v):
        if isinstance(v, (int, float, np.integer, np.floating)) and not pd.isna(v):
            return 1 if v > 0 else -1 if v < 0 else np.nan
        t = str(v).strip().lower()
        if t in ("b", "l", "1", "+1"):
            return 1
        if t in ("s", "-1"):
            return -1
        lw = any(w in t for w in LONG_WORDS)
        sw = any(w in t for w in SHORT_WORDS)
        if lw and sw:  # "buy to cover short", "sell long" — the action decides (buy/sell)
            lw = any(w in t for w in ["buy", "покуп", "купл", "bot"])
            sw = not lw
        d = 1 if lw else -1 if sw else np.nan
        if fills and not pd.isna(d) and any(w in t for w in CLOSE_WORDS) and not any(w in t for w in ["buy", "sell", "покуп", "продаж", "купл"]):
            d = -d  # "Close long" — a sell
        return d
    return s.map(one)


# ───────────────────────────── reading any tables ─────────────────────────────

class _HTMLTables(html.parser.HTMLParser):
    """All <table> elements of an HTML page (terminal reports) → lists of rows; colspan is expanded by repeating the value."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self._stack, self._cell, self._span, self._hidden = [], [], None, 1, False

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self._stack.append([])
        elif tag == "tr" and self._stack:
            self._stack[-1].append([])
        elif tag in ("td", "th") and self._stack:
            if not self._stack[-1]:
                self._stack[-1].append([])
            self._cell = []
            a = dict(attrs)
            self._hidden = "hidden" in (a.get("class") or "").lower() or "display:none" in (a.get("style") or "").replace(" ", "").lower()
            try:
                self._span = max(1, int(a.get("colspan", 1)))
            except ValueError:
                self._span = 1
        elif tag == "br" and self._cell is not None:
            self._cell.append(" ")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self._cell is not None and self._stack:
            txt = re.sub(r"\s+", " ", "".join(self._cell)).strip()
            if not self._hidden:  # hidden cells (in terminal reports) are not visible on screen and do not shift columns
                self._stack[-1][-1].extend([txt] * self._span)
            self._cell = None
        elif tag == "table" and self._stack:
            t = self._stack.pop()
            if t:
                self.tables.append(t)

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)


def read_text(p):
    """File text in any common encoding: UTF-8 (with and without BOM), UTF-16 (terminal reports), Windows-1251."""
    b = Path(p).read_bytes()
    if b[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return b.decode("utf-16")
    if b[:3] == b"\xef\xbb\xbf":
        return b[3:].decode("utf-8", errors="replace")
    if len(b) > 4 and b[1:4:2] == b"\x00\x00":
        return b.decode("utf-16-le", errors="replace")
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("cp1251", errors="replace")


def split_text(lines):
    """Text lines → table. The delimiter is the one that gives the same number of columns in most lines."""
    best, best_score = None, 0
    for sep in [";", "\t", ",", "|"]:
        rows = list(csv.reader(lines, delimiter=sep, quotechar='"'))
        widths = [len(r) for r in rows if len(r) > 1]
        if not widths:
            continue
        w = max(set(widths), key=widths.count)
        score = widths.count(w) * (w > 1) + 0.01 * w
        if score > best_score:
            best, best_score = rows, score
    if best is None or best_score < 2:  # columns aligned with spaces (a table from chat or a terminal)
        best = [re.split(r"\s{2,}", ln.strip()) for ln in lines]
    return best


def read_markdown(lines):
    rows = []
    for ln in lines:
        s = ln.strip()
        if not s.startswith("|"):
            continue
        if set(s.replace("|", "").strip()) <= set("-: "):
            continue
        rows.append([c.strip() for c in s.strip("|").split("|")])
    return rows


def raw_tables(path):
    """All tables of the file without headers: {name: DataFrame of rows as is}. XLSX/XLS — sheets; HTML — each <table>; CSV/TXT/MD — one."""
    p = Path(path)
    ext = p.suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xls"):
        book = pd.read_excel(p, sheet_name=None, header=None)
        return {str(k): v for k, v in book.items()}
    if ext == ".json":
        df = pd.read_json(p)
        return {"json": pd.DataFrame([list(df.columns)] + df.values.tolist())}
    text = read_text(p)
    if ext in (".htm", ".html") or text.lstrip()[:200].lower().startswith(("<!doctype html", "<html", "<table", "<?xml")) and "<table" in text.lower():
        hp = _HTMLTables()
        hp.feed(text)
        out = {}
        for i, t in enumerate(hp.tables):
            w = max(len(r) for r in t)
            out[f"table{i + 1}"] = pd.DataFrame([r + [""] * (w - len(r)) for r in t])
        return out
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if sum(ln.lstrip().startswith("|") for ln in lines) >= 2:
        rows = read_markdown(lines)
    else:
        rows = split_text(lines)
    w = max(len(r) for r in rows) if rows else 0
    return {"table": pd.DataFrame([r + [""] * (w - len(r)) for r in rows])}


def _is_texty(v):
    t = cell_str(v)
    if not t:
        return False
    if looks_date(t) or isinstance(v, (int, float, np.integer, np.floating, pd.Timestamp, _dt.datetime, _dt.date, _dt.time)):
        return False
    return not re.fullmatch(r"[-+−(]?[\d\s.,]+%?\)?", t)


def row_info(raw):
    """For each row: how many cells are filled and how many of them are text (not numbers and not dates)."""
    filled = raw.apply(lambda r: sum(bool(cell_str(v)) for v in r), axis=1).values
    texty = raw.apply(lambda r: len({cell_str(v) for v in r if _is_texty(v)}), axis=1).values  # distinct texts: merged cells count as one
    return filled, texty


def find_header(raw, limit=80):
    """Header row: the first one with almost as many text cells as the most "textual" row at the top of the table,
    and the next row is filled too (data)."""
    filled, texty = row_info(raw.head(limit))
    n = len(filled)
    if n == 0:
        return 0
    distinct = raw.head(limit).apply(lambda r: len({cell_str(v) for v in r if cell_str(v)}), axis=1).values
    cand = [i for i in range(n) if texty[i] >= 2 and texty[i] >= 0.6 * distinct[i] and (i + 1 >= n or filled[i + 1] >= max(2, 0.5 * filled[i]))]
    if not cand:
        return -1  # no header: columns col1, col2, …
    top = max(texty[i] for i in cand)
    return next(i for i in cand if texty[i] >= 0.7 * top)


def dedup(names):
    out, seen = [], {}
    for i, n in enumerate(names):
        n = cell_str(n) or f"col{i + 1}"
        if n in seen:
            seen[n] += 1
            n = f"{n}.{seen[n]}"
        else:
            seen[n] = 0
        out.append(n)
    return out


def sections(raw):
    """Section title rows: one filled cell in the row (for example "Positions", "Orders", "Deals")."""
    filled, _ = row_info(raw)
    out = []
    for i in range(len(raw)):
        if filled[i] == 1 or (filled[i] > 1 and len({cell_str(v) for v in raw.iloc[i] if cell_str(v)}) == 1):
            txt = next(cell_str(v) for v in raw.iloc[i] if cell_str(v))
            out.append((i, txt))
    return out


def table_at(raw, header=None, rows=None):
    """Table with a header. header — header row number (or a list of rows — a multi-row header; names are joined);
    rows — [first, last] data row (numbers as in inspect). Without rows the data runs until the first empty row or
    section row (one filled cell)."""
    if header is None:
        header = find_header(raw)
    hs = header if isinstance(header, list) else [header]
    names = []
    if hs == [-1]:
        names = [f"col{j + 1}" for j in range(raw.shape[1])]
        hs = []
    for j in range(raw.shape[1] if hs else 0):
        parts = []
        for h in hs:
            v = cell_str(raw.iat[h, j])
            if v and (not parts or parts[-1] != v):
                parts.append(v)
        names.append(" ".join(parts))
    names = dedup(names)
    start = max(hs) + 1 if hs else 0
    if rows:
        body = raw.iloc[rows[0]:rows[1] + 1]
    else:
        filled, _ = row_info(raw)
        w = sum(bool(n) for n in names)
        hrow = [cell_str(v) for v in raw.iloc[hs[0]]] if hs else None
        keep_ix, i = [], start
        while i < len(raw):
            if hrow is not None and [cell_str(v) for v in raw.iloc[i]] == hrow:
                i += len(hs)  # the header repeats on every "page" of the report
                continue
            if filled[i] == 0 or (w >= 3 and (filled[i] == 1 or (filled[i] > 1 and len({cell_str(v) for v in raw.iloc[i] if cell_str(v)}) == 1))):
                # break: an empty row, a section row or "1 of 5". If the same header appears again in the next rows — the table continues
                nxt = next((j for j in range(i + 1, min(i + 5, len(raw))) if hrow is not None and [cell_str(v) for v in raw.iloc[j]] == hrow), None)
                if nxt is None:
                    break
                i = nxt
                continue
            keep_ix.append(i)
            i += 1
        body = raw.iloc[keep_ix]
    df = body.copy()
    df.columns = names
    keep = [c for c in df.columns if not (c.startswith("col") and df[c].map(cell_str).eq("").all())]
    df = df[keep]
    df = df[df.apply(lambda r: any(cell_str(v) for v in r), axis=1)]
    df.attrs["header_row"] = header
    df.attrs["first_row"] = int(body.index.min()) if len(body) else None
    df.attrs["rows_kept"] = len(body)
    df.attrs["last_row"] = int(body.index.max()) if len(body) else None
    return df.reset_index(drop=True)


def read_any(path, sheet=None, header=None, rows=None):
    """All tables of the file with the header found: {name: DataFrame}."""
    raws = raw_tables(path)
    if sheet is not None:
        if str(sheet) not in raws:
            sys.exit(f"No sheet / table \"{sheet}\". Available: {list(raws)}")
        raws = {str(sheet): raws[str(sheet)]}
    return {k: table_at(v, header, rows) for k, v in raws.items() if v.shape[0] > 0}


def guess_columns(cols):
    out = {}
    low = {c: str(c).strip().lower() for c in cols}
    for key, words in GUESS.items():
        hit = [c for c in cols if any(w == low[c] or (len(w) > 3 and w in low[c]) for w in words)]
        if hit:
            out[key] = hit
    return out


# ───────────────────────────── inspect ─────────────────────────────

SETTING_WORDS = ["commission", "комисс", "slippage", "проскал", "capital", "капитал", "order size", "размер ордера", "pyramid",
                 "currency", "валют", "margin", "маржа", "contract", "контракт", "point value", "lot size", "размер лота"]


def cmd_inspect(a):
    raws = raw_tables(a.file)
    for name, raw in raws.items():
        if raw.shape[0] == 0:
            continue
        df = table_at(raw)
        hr = df.attrs["header_row"]
        print(f"\n=== table \"{name}\": {raw.shape[0]} rows in the file; "
              + ("no header — columns are named col1, col2, … (meaning — by values)" if hr == -1 else f"header — row {hr}")
              + f"; data — rows {df.attrs['first_row']}…{df.attrs['last_row']} ({len(df)} rows)")
        if hr not in (-1, 0, [0]):
            print("rows before the header:")
            for i in range(min(hr if isinstance(hr, int) else min(hr), 12)):
                t = " | ".join(dict.fromkeys(cell_str(v) for v in raw.iloc[i] if cell_str(v)))
                if t:
                    print(f"  {i}: {t[:160]}")
        sec = sections(raw)
        if len(sec) > 0:
            print("sections (row: title) — for another table of this sheet use \"header\": the number of its header row:",
                  "; ".join(f"{i}: {s[:40]}" for i, s in sec[:30]))
        print("columns:", list(df.columns))
        with pd.option_context("display.max_columns", 60, "display.width", 250):
            print(df.head(6).to_string())
        if len(df) > 6:
            print("last rows:")
            with pd.option_context("display.max_columns", 60, "display.width", 250):
                print(df.tail(2).to_string())
        g = guess_columns(df.columns)
        print("guess by names (check against the values!):", json.dumps({k: [str(x) for x in v] for k, v in g.items()}, ensure_ascii=False))
        dec = guess_decimal(df)
        tcols = [c for c in df.columns if df[c].map(lambda v: looks_date(cell_str(v))).mean() > 0.5]
        df_first = {c: guess_dayfirst(df[c].map(cell_str).tolist()) for c in tcols}
        print(f"decimal separator: \"{dec}\"; date columns: {tcols}; day first (dayfirst): {df_first}")
        tcol = next((c for c in df.columns if str(c).strip().lower() in ("type", "тип")), None)
        if tcol is not None and df[tcol].astype(str).str.lower().str.contains("entry|exit|вход|выход").any():
            print("looks like a strategy tester list of trades: two rows per trade (entry / exit) → layout tv_two_rows")
        if any(w in str(name).lower() for w in ["propert", "свойств", "настро", "setting"]) or (df.shape[1] <= 3 and raw.astype(str).apply(
                lambda c: c.str.lower().str.contains("commission|комисс|slippage|проскал").any()).any()):
            print("settings (Properties):")
            for _, r in raw.iterrows():
                t = " | ".join(cell_str(v) for v in r.values if cell_str(v))
                if any(w in t.lower() for w in SETTING_WORDS):
                    print("  ", t)


# ───────────────────────────── normalize ─────────────────────────────

def col(df, spec):
    """spec — a column name or a list of names (joined with a space: "date" + "time")."""
    if isinstance(spec, list):
        return df[spec].apply(lambda r: " ".join(cell_str(v) for v in r), axis=1)
    return df[spec]


def num(df, spec, decimal):
    """Number from a column; a list of columns — the sum (broker commission + exchange commission, commission + swap)."""
    if isinstance(spec, list):
        return sum(to_num(df[c], decimal).fillna(0.0) for c in spec)
    return to_num(df[spec], decimal)


def fee_from_model(model, qty, entry, exit_):
    """Trade commission (entry + exit), if the data has none but the model is known (strategy settings in the tester)."""
    t, v = model["type"], float(model["value"])
    if t == "percent":
        return v / 100 * qty.abs() * (entry + exit_)
    if t == "per_unit":
        return 2 * v * qty.abs()
    if t == "per_order":
        return pd.Series(2 * v, index=qty.index)
    sys.exit(f"fee_model.type: percent | per_unit | per_order, got {t}")


def norm_one_row(df, m, dec):
    c = m["columns"]
    out = pd.DataFrame(index=df.index)
    dayfirst = m.get("dayfirst")
    out["exit_time"] = to_time(col(df, c["exit_time"]), dayfirst)
    out["entry_time"] = to_time(col(df, c["entry_time"]), dayfirst) if c.get("entry_time") else out["exit_time"]
    if c.get("side"):
        out["side"] = to_side(col(df, c["side"]))
        if m.get("side_is_closing"):  # the column holds the side of the closing order: Sell closes a long
            out["side"] = -out["side"]
    else:
        out["side"] = 1 if m.get("fixed_side", "long") == "long" else -1
    for k in ["entry_price", "exit_price", "qty", "pnl", "fee", "stop"]:
        out[k] = num(df, c[k], dec) if c.get(k) else np.nan
    if c.get("qty"):
        out["qty"] = out["qty"].abs()
    if m.get("fee_abs", True) and c.get("fee"):
        out["fee"] = out["fee"].abs()
    return out


def norm_tv(df, m, dec):
    """Strategy tester list of trades: two rows per trade — entry and exit, a shared trade number."""
    c = m["columns"]
    tid, typ = c["trade_id"], c["type"]
    t = df.copy()
    t["_type"] = t[typ].astype(str).str.lower()
    t["_tid"] = to_num(t[tid], ".")
    is_entry = t._type.str.contains("entry|вход")
    is_exit = t._type.str.contains("exit|выход")
    en, ex = t[is_entry].drop_duplicates("_tid").set_index("_tid"), t[is_exit].drop_duplicates("_tid").set_index("_tid")
    if c.get("signal"):
        open_ = ex[c["signal"]].astype(str).str.strip().str.lower().isin(["open", "открыта", "открыт", "открытая"])
        if open_.any():
            print(f"open trades without an exit — {int(open_.sum())}, not taken")
            ex = ex[~open_]
    ids = en.index.intersection(ex.index)
    en, ex = en.loc[ids], ex.loc[ids]
    dayfirst = m.get("dayfirst")
    out = pd.DataFrame(index=ids)
    out["entry_time"] = to_time(en[c["time"]], dayfirst).values
    out["exit_time"] = to_time(ex[c["time"]], dayfirst).values
    out["side"] = to_side(en["_type"]).values
    out["entry_price"] = num(en, c["price"], dec).values
    out["exit_price"] = num(ex, c["price"], dec).values
    out["qty"] = num(en, c["qty"], dec).abs().values
    out["pnl"] = num(ex, c["pnl"], dec).values
    out["fee"] = num(ex, c["fee"], dec).abs().values if c.get("fee") else np.nan
    out["stop"] = np.nan
    return out.reset_index(drop=True)


def norm_fills(df, m, dec):
    """Execution history (each row is a buy or a sell). A trade = from opening a position to returning to 0;
    a position reversal is split into a close and a new open. A position still open at the end is not taken.
    A "newest first" export is reversed so that executions within the same second keep the file order."""
    c = m["columns"]
    t = pd.DataFrame({"time": to_time(col(df, c["time"]), m.get("dayfirst")), "side": to_side(col(df, c["side"]), fills=True),
                      "price": num(df, c["price"], dec), "qty": num(df, c["qty"], dec).abs()})
    t["fee"] = num(df, c["fee"], dec).abs() if c.get("fee") else 0.0
    t["pnl_file"] = num(df, c["pnl"], dec) if c.get("pnl") else np.nan
    t["symbol"] = col(df, c["symbol"]).astype(str) if c.get("symbol") else "-"
    t["pos_qty"] = t["qty"]  # how many coins were actually added to or removed from the position
    if c.get("fee") and not isinstance(c["fee"], list):
        fee_money(t, df, c, m)
    t = t[t.time.notna() & t.side.notna() & t.qty.gt(0) & t.price.notna()]
    tv = t.time.values
    if len(tv) > 2 and (np.diff(tv).astype("int64") < 0).sum() > (np.diff(tv).astype("int64") > 0).sum():
        t = t.iloc[::-1]
        print("executions in the file are newest first; order reversed")
    t = t.sort_values("time", kind="mergesort")
    rows = []
    for sym, g in t.groupby("symbol", sort=False):
        pos, cur = 0.0, None
        for r in g.itertuples():
            q = r.side * r.pos_qty
            left = q
            while abs(left) > 1e-12:
                if pos == 0:
                    cur = {"symbol": sym, "entry_time": r.time, "side": int(np.sign(left)), "eq": 0.0, "ev": 0.0, "xq": 0.0, "xv": 0.0, "fee": 0.0}
                if np.sign(left) == cur["side"]:  # open or add
                    cur["eq"] += abs(left)
                    cur["ev"] += abs(left) * r.price
                    cur["fee"] += r.fee * abs(left) / r.pos_qty
                    pos += left
                    left = 0.0
                else:  # close (partial or full)
                    cq = min(abs(left), abs(pos))
                    cur["xq"] += cq
                    cur["xv"] += cq * r.price
                    cur["fee"] += r.fee * cq / r.pos_qty
                    pos += np.sign(left) * cq
                    left -= np.sign(left) * cq
                    if abs(pos) < 1e-9 * max(1.0, cur["eq"]):
                        pos = 0.0
                        ep, xp = cur["ev"] / cur["eq"], cur["xv"] / cur["xq"]
                        rows.append({"entry_time": cur["entry_time"], "exit_time": r.time, "side": cur["side"], "entry_price": ep,
                                     "exit_price": xp, "qty": cur["eq"], "pnl": cur["side"] * (xp - ep) * cur["eq"], "fee": cur["fee"],
                                     "stop": np.nan, "symbol": sym})
        if pos != 0:
            print(f"{sym}: position still open at the end of history — not taken")
    return pd.DataFrame(rows, columns=NORM_COLS + ["symbol"])


SPLIT_RE = re.compile(r"[-_/ :.]")
CCY_RE = re.compile(r"([A-Za-z][A-Za-z0-9]{1,11})\s*$")


def fee_money(t, df, c, m):
    """Execution commission — in the trade's money. The currency — from a column (\"fee_currency\") or from the cell itself ("0.00031BTC").
    Commission in the bought coin (BTC for the BTCUSDT pair) → × price, and fewer coins went into the position; in the price currency (USDT) — as is;
    in a third coin (BNB etc.) — cannot be converted to money: not counted, and a message says so."""
    if c.get("fee_currency"):
        ccy = df[c["fee_currency"]].map(cell_str).str.strip().str.upper()
    else:
        ccy = df[c["fee"]].map(lambda v: (CCY_RE.search(cell_str(v)) or [None, ""])[1] if isinstance(v, str) else "").str.upper()
    if (ccy == "").all():
        return
    sym = t["symbol"].str.upper()
    base, other = [], []
    for i, (s_, f_) in enumerate(zip(sym, ccy)):
        if not f_:
            base.append(False), other.append(False)
            continue
        parts = [p for p in SPLIT_RE.split(s_) if p]
        if len(parts) >= 2:
            b, q = parts[0], parts[1]
        else:
            q = next((x for x in ["USDT", "USDC", "FDUSD", "BUSD", "TUSD", "USD", "EUR", "RUB", "TRY", "BRL", "BTC", "ETH", "BNB"] if s_.endswith(x) and s_ != x), "")
            b = s_[:len(s_) - len(q)] if q else ""
        base.append(f_ == b and b != "")
        other.append(f_ not in (b, q) and not (q == "" and b == ""))
    base, other = np.array(base), np.array(other)
    if base.any():
        fq = t["fee"].values.copy()
        t.loc[base, "fee"] = fq[base] * t.loc[base, "price"].values
        if not m.get("fee_from_received", False):  # commission was taken from the received coins: fewer went into the position
            t.loc[base & (t["side"].values == 1), "pos_qty"] = t.loc[base & (t["side"].values == 1), "qty"] - fq[base & (t["side"].values == 1)]
        print(f"commission in the bought coin in {int(base.sum())} rows — converted to money at the execution price")
    if other.any():
        print(f"commission in another coin ({', '.join(sorted(set(ccy[other])))}) in {int(other.sum())} rows — cannot be converted to money, "
              f"not counted; ask the user for the commission in % and set EXTRA_COST_PCT_SIDE")
        t.loc[other, "fee"] = 0.0


def implied_multiplier(out):
    """How many units are in one "lot": profit / (price difference × size). For shares and coins — 1; for lots and contracts — the lot size."""
    ok = out.pnl.notna() & out.entry_price.notna() & out.exit_price.notna() & out.qty.gt(0)
    d = (out.side * (out.exit_price - out.entry_price) * out.qty)[ok]
    p = out.pnl[ok]
    big = d.abs() > d.abs().quantile(0.5)  # trades with a noticeable price move: the commission in the profit interferes less
    if big.sum() < 5:
        return None
    r = (p[big] / d[big]).values
    r = r[np.isfinite(r) & (r > 0)]
    if len(r) < 5:
        return None
    med = float(np.median(r))
    if 0.5 < med < 2 or (np.abs(r / med - 1) < 0.05).mean() < 0.8:
        return None
    k = 10 ** math.floor(math.log10(med))
    for nice in (1, 2, 2.5, 5, 10):
        if abs(med / (nice * k) - 1) < 0.02:
            return nice * k
    return med


def cmd_normalize(a):
    m = json.loads(Path(a.map).read_text(encoding="utf-8"))
    book = read_any(a.file, m.get("sheet"), m.get("header"), m.get("rows"))
    df = next(iter(book.values()))
    dec = m.get("decimal") or guess_decimal(df)
    lay = m.get("layout", "one_row")
    out = {"one_row": norm_one_row, "tv_two_rows": norm_tv, "fills": norm_fills}[lay](df, m, dec)
    mult = m.get("qty_multiplier")
    if mult is None and lay != "fills" and len(out):
        mult = implied_multiplier(out)
        if mult:
            print(f"size in lots or contracts: profit matches the prices if 1 lot = {mult:g} units — size multiplied by {mult:g} "
                  f"(if wrong — set \"qty_multiplier\" in map.json)")
    if mult and mult != 1:
        out["qty"] = out["qty"] * float(mult)
        if lay == "fills":
            out["pnl"] = out["pnl"] * float(mult)
    if m.get("fee_model"):
        out["fee"] = fee_from_model(m["fee_model"], out["qty"], out["entry_price"], out["exit_price"]).values
    bad = out["exit_time"].isna() | out["side"].isna()
    if bad.any():
        print(f"rows without exit time or direction — {int(bad.sum())}, not taken (totals, deposits, cancelled orders etc.)")
        out = out[~bad]
    cols = NORM_COLS + (["symbol"] if "symbol" in out else [])
    out = out[cols].sort_values(["exit_time", "entry_time"], kind="mergesort")
    out["side"] = out["side"].map({1: "long", -1: "short"})
    out.to_csv(a.out, index=False)
    print(f"decimal separator \"{dec}\"; trades: {len(out)}; period {out.entry_time.min()} … {out.exit_time.max()}; written {a.out}")
    print(out.head(5).to_string())
    print("empty columns:", [k for k in NORM_COLS if out[k].isna().all()])


# ───────────────────────────── preparing trades ─────────────────────────────

class Book:
    """Trades in one form. mode: compound (account known — compounding, as ORB) | money (sum in money) | percent (sum of trade %).
    unit: R. 1R — the stop from the file (present for all trades) or, without a stop, the risk from the parameters: RISK_MODE account_pct — account before the trade × RISK_PCT%,
    entry_pct — size × entry price × RISK_PCT%."""

    def __init__(self, df, P):
        d = df.copy()
        d["exit_time"] = pd.to_datetime(d["exit_time"])
        d["entry_time"] = pd.to_datetime(d["entry_time"]).fillna(d["exit_time"])
        d = d.sort_values(["exit_time", "entry_time"], kind="mergesort").reset_index(drop=True)
        d["side"] = d["side"].map(lambda v: 1 if str(v).lower() in ("long", "1", "1.0") else -1)
        self.d = d
        has_px = d.entry_price.notna().all() and d.exit_price.notna().all()
        has_qty = d.qty.notna().all() and (d.qty > 0).all()
        has_pnl = d.pnl.notna().all()
        self.money = bool(has_pnl or (has_px and has_qty))
        q = d.qty.abs() if has_qty else pd.Series(1.0, index=d.index)
        fee = d.fee.fillna(0.0) if (has_qty or has_pnl) else pd.Series(0.0, index=d.index)
        if has_pnl:
            gross = d.pnl + (fee if P["PNL_INCLUDES_FEE"] else 0.0)
        elif has_px:
            gross = d.side * (d.exit_price - d.entry_price) * q
        else:
            sys.exit("Trade profit or entry and exit prices are needed.")
        turnover = q * (d.entry_price + d.exit_price) if has_px else pd.Series(np.nan, index=d.index)
        if P["EXTRA_COST_PCT_SIDE"] and not has_px:
            sys.exit("Costs in % of the trade amount cannot be added without entry and exit prices.")
        if P["EXTRA_COST_PER_UNIT_SIDE"] and not has_qty:
            sys.exit("Costs per share / contract cannot be added without the trade size.")
        extra = (P["EXTRA_COST_PCT_SIDE"] / 100 * turnover if has_px else 0.0) + P["EXTRA_COST_PER_UNIT_SIDE"] * 2 * q
        extra = pd.Series(extra, index=d.index).fillna(0.0)
        cost = fee + extra
        # costs of "1 unit" per trade (entry + exit) — for display in market units: 1% of the amount or 1 ¢ per share
        self.cost_unit = P["COST_UNIT"]
        if self.cost_unit == "cents_per_share":
            self.unit_base = (0.01 * 2 * q).values.astype(float) if has_qty else None
        else:
            self.unit_base = (turnover / 100).values.astype(float) if has_px else None
        self.gross, self.cost, self.turnover = gross.values.astype(float), cost.values.astype(float), turnover.values.astype(float)
        cap = P["CAPITAL"]
        # account: compound — capital and trade money are known; money — money without capital; percent — prices only (sum of trade %)
        self.mode = ("compound" if cap else "money") if self.money else "percent"
        self.capital = float(cap) if self.mode == "compound" else 0.0
        as_file = self.gross - fee.values.astype(float)  # trades as in the file (their commission, if any, is already subtracted)
        if self.mode == "compound":
            # account before the trade (by exit time) for trades as in the file — as A in orb.simulate: the trade's share of the account is set by the file,
            # added costs reduce the account but do not inflate the share of the following trades
            A = self.capital + np.r_[0.0, np.cumsum(as_file)[:-1]]
            if (A <= 0).any():
                sys.exit("The account goes to zero or below along the trades — check the starting capital.")
            self.A = A
        # 1R — trade risk in money: the stop from the file; no stop — the risk the user named (RISK_MODE, RISK_PCT)
        has_stop = has_px and d.stop.notna().all() and ((d.entry_price - d.stop).abs() > 0).all()
        rm, rp = P.get("RISK_MODE"), P.get("RISK_PCT")
        if rm is not None:
            if rm not in ("account_pct", "entry_pct"):
                sys.exit(f"RISK_MODE: account_pct | entry_pct, got {rm}")
            if not rp or rp <= 0:
                sys.exit("RISK_PCT: risk in percent, greater than zero (for example, 1).")
            if rm == "account_pct":
                if self.mode != "compound":
                    sys.exit("Risk in % of the account: starting capital (CAPITAL) and trade profit in money are needed.")
                risk = pd.Series(self.A * rp / 100, index=d.index)  # current account before the trade × the given %
            else:
                if not has_px:
                    sys.exit("Stop in % of the entry price: entry and exit prices are needed.")
                risk = q * d.entry_price * rp / 100  # size × entry price × the given %
            has_stop = False
        elif has_stop:
            risk = q * (d.entry_price - d.stop).abs()
        else:
            n_no = int((~(d.stop.notna() & ((d.entry_price - d.stop).abs() > 0))).sum()) if has_px else len(d)
            sys.exit(f"No stop for {n_no} of {len(d)} trades. Ask the user how to count the risk and set in the parameters "
                     "RISK_MODE (account_pct — a fixed risk in % of the account; entry_pct — a stop in % of the entry price) and RISK_PCT.")
        self.unit, den = "R", risk
        self.risk_mode = rm or "stop"
        self.risk_pct = float(rp) if rm is not None else None
        self.den = den.values.astype(float)
        self.res_gross, self.res_cost = self.gross / self.den, self.cost / self.den
        self.res = self.res_gross - self.res_cost
        if self.mode == "compound":
            self.cost_den = A
            self.risk_frac = risk.values.astype(float) / A
        elif self.mode == "money":
            self.cost_den = np.ones(len(d))
        else:
            self.cost_den = (q * d.entry_price / 100).values.astype(float)  # % of the trade amount
        self.f_gross, self.f_cost = self.gross / self.cost_den, self.cost / self.cost_den
        self.f_fee = fee.values.astype(float) / self.cost_den  # commission that was already in the file
        self.has_px = has_px
        self.has_stop = has_stop
        self.exit = d.exit_time
        self.entry = d.entry_time

    # account step per trade at cost multiplier m
    def incr(self, m=1.0, cost_base=None):
        cb = self.f_cost if cost_base is None else cost_base
        return self.f_gross - m * cb

    def total(self, inc):
        """Result: compound — capital at the end; money/percent — the sum."""
        if self.mode == "compound":
            return float(self.capital * np.prod(1 + inc))
        return float(np.sum(inc))

    def path(self, inc):
        if self.mode == "compound":
            return self.capital * np.cumprod(1 + inc)
        return np.cumsum(inc)

    def gain(self, total):
        """Result relative to the start: compound — %, otherwise — the sum itself."""
        return (total / self.capital - 1) * 100 if self.mode == "compound" else total

    def max_dd(self, inc):
        e = np.r_[self.capital, self.path(inc)] if self.mode == "compound" else np.r_[0.0, self.path(inc)]
        pk = np.maximum.accumulate(e)
        return float(((e / pk - 1) * 100).min()) if self.mode == "compound" else float((e - pk).min())


def bootstrap_ci(v, B, seed, level):
    """As orb.bootstrap_ci: B resamples of trades with replacement, percentiles of the means."""
    v = np.asarray(v, float)
    if len(v) < 2:
        return [float("nan"), float("nan")]
    rng = np.random.default_rng(seed)
    means = v[rng.integers(0, len(v), (B, len(v)))].mean(1)
    lo = (100 - level) / 2
    return [float(np.percentile(means, lo)), float(np.percentile(means, 100 - lo))]


# ───────────────────────────── checks ─────────────────────────────

def edge(v, C):
    ch = C["checks"]
    return {"mean": float(np.mean(v)) if len(v) else float("nan"), "ci": bootstrap_ci(v, ch["CI_BOOTSTRAP_SAMPLES"], ch["CI_SEED"], ch["CI_LEVEL_PCT"]),
            "n": int(len(v))}


def check_basic(b, C):
    inc = b.incr()
    tot = b.total(inc)
    r = b.res
    w, lo = r[r > 0], r[r <= 0]
    aw, al = (float(w.mean()) if len(w) else float("nan")), (float(lo.mean()) if len(lo) else float("nan"))
    return {
        "trades": int(len(r)), "first": str(b.entry.min()), "last": str(b.exit.max()),
        "years": float((b.exit.max() - b.entry.min()).days / C["checks"]["DAYS_PER_YEAR"]),
        "median_hold_hours": float((b.exit - b.entry).dt.total_seconds().median() / 3600),
        "long_share": float((b.d.side == 1).mean()),
        "mode": b.mode, "unit": b.unit, "capital": b.capital, "risk_mode": b.risk_mode, "risk_pct": b.risk_pct,
        "total": tot, "gain": b.gain(tot), "max_dd": b.max_dd(inc),
        "total_gross": b.total(b.incr(0.0)), "gain_gross": b.gain(b.total(b.incr(0.0))),
        "edge_net": edge(r, C), "edge_gross": edge(b.res_gross, C),
        "user_cost": float(np.nanmedian(np.where(b.unit_base > 0, b.cost / b.unit_base, np.nan))) if b.unit_base is not None else None,
        "cost_unit": b.cost_unit,
        "costs_total": float(b.cost.sum()),
        "winrate": float((r > 0).mean()), "avg_win": aw, "avg_loss": al,
        "payoff": aw / abs(al) if len(w) and len(lo) and al != 0 else float("nan"),
        "breakeven_winrate": abs(al) / (aw + abs(al)) if len(w) and len(lo) else float("nan"),
    }


def best_first(res):
    """Order of trades from best to worst; equal ones (to 9 digits — division noise, e.g. exactly 10R at the target) — earlier in time first."""
    return np.lexsort((np.arange(len(res)), -np.round(res, 9)))


def check_top(b, C):
    """Sort by result (after costs) in descending order, ties — earlier in time first; remove ⌈share·N⌉."""
    n = len(b.res)
    order = best_first(b.res)
    inc = b.incr()
    out = {"variants": []}
    for share in C["checks"]["TOP_SHARES"]:
        k = math.ceil(share * n)
        keep = np.ones(n, bool)
        keep[order[:k]] = False
        tot = b.total(inc[keep])
        out["variants"].append({"share": share, "removed": k, "trades": int(keep.sum()), "edge": edge(b.res[keep], C),
                                "total": tot, "gain": b.gain(tot), "removed_dates": [str(x) for x in b.exit.values[order[:k]]][:50]})
    # how many best trades hold the whole profit: the smallest k at which the result without them is ≤ the start
    base = b.total(inc)
    start = b.capital if b.mode == "compound" else 0.0
    if base <= start:
        out["hold_all_plus"] = 0
    else:
        if b.mode == "compound":
            lg = np.log1p(inc)
            rest = lg.sum() - np.cumsum(lg[order])
            k = int(np.argmax(rest <= 0)) + 1 if (rest <= 0).any() else None
        else:
            rest = inc.sum() - np.cumsum(inc[order])
            k = int(np.argmax(rest <= 0)) + 1 if (rest <= 0).any() else None
        out["hold_all_plus"] = k
    out["hold_all_plus_share"] = (out["hold_all_plus"] / n) if out["hold_all_plus"] else None
    return out


def check_costs(b, C):
    """Ladder: costs of each trade × multiplier; your costs — ×1. Without your costs — a grid in % per side."""
    ch = C["checks"]
    ub = b.unit_base
    if ub is None:
        return {"available": False, "why": "no prices or sizes in the trades — costs in market units cannot be computed"}
    user = float(np.nanmedian(np.where(ub > 0, b.cost / ub, np.nan)))  # your costs in market units (% or ¢), per entry and the same per exit
    rows = []
    if user > 0:
        base_c, per = b.f_cost, user
        levels = [(m, m * user) for m in ch["COST_MULTIPLIERS"]]
    else:
        base_c, per = ub / b.cost_den, 1.0
        levels = [(c, c) for c in ch["COST_GRID_IF_ZERO"][b.cost_unit]]
    base_r = base_c * b.cost_den / b.den
    for m, c in levels:
        inc = b.f_gross - m * base_c
        tot = b.total(inc)
        rows.append({"mult": m, "cost": c, "edge": edge(b.res_gross - m * base_r, C), "total": tot, "gain": b.gain(tot)})
    start = b.capital if b.mode == "compound" else 0.0
    f = lambda m: b.total(b.f_gross - m * base_c) - start
    if f(0) <= 0:
        be = 0.0
    else:
        hi = 1.0
        while f(hi) > 0 and hi < 1e6:
            hi *= 2
        lo = 0.0
        for _ in range(80):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if f(mid) > 0 else (lo, mid)
        be = (lo + hi) / 2
    return {"available": True, "cost_unit": b.cost_unit, "user_cost": user, "rows": rows, "breakeven_cost": be * per,
            "breakeven_mult_of_user": (be if user > 0 else None), "_base_c": base_c}


def period_returns(b, inc, freq, full_range=True):
    """Result by period (year / quarter / month) by exit time; empty periods — 0."""
    per = b.exit.dt.to_period(freq)
    s = pd.Series(inc, index=per)
    if b.mode == "compound":
        g = s.groupby(level=0).apply(lambda x: float(np.prod(1 + x.values) - 1) * 100)
    else:
        g = s.groupby(level=0).sum()
    if full_range:
        g = g.reindex(pd.period_range(per.min(), per.max(), freq=freq), fill_value=0.0)
    return g


def check_years(b, C):
    """Trades, share of winners, average trade, year result, drawdown within the year."""
    inc = b.incr()
    y = b.exit.dt.year.values
    e_all = b.path(inc)
    prev = b.capital if b.mode == "compound" else 0.0
    rows = []
    for yr in sorted(set(y)):
        k = y == yr
        e = np.r_[prev, e_all[k]]
        pk = np.maximum.accumulate(e)
        r = b.res[k]
        rows.append({"year": int(yr), "trades": int(k.sum()), "winrate": float((r > 0).mean()), "edge": float(r.mean()),
                     "result": ((e[-1] / prev - 1) * 100) if b.mode == "compound" else float(e[-1] - prev),
                     "max_dd": float(((e / pk - 1) * 100).min()) if b.mode == "compound" else float((e - pk).min())})
        prev = e[-1]
    return {"rows": rows, "plus": sum(r["result"] > 0 for r in rows), "total": len(rows)}


def check_quarters(b, C, years):
    freq = "Q" if years >= C["checks"]["MIN_YEARS_FOR_QUARTERS"] else "M"
    g = period_returns(b, b.incr(), freq)
    worst = g.idxmin()
    return {"freq": freq, "labels": [str(p) for p in g.index], "values": [float(v) for v in g.values],
            "minus": int((g < 0).sum()), "total": int(len(g)), "worst": str(worst), "worst_value": float(g.min())}


def daily_values(b):
    inc = b.incr()
    day = b.exit.dt.normalize()
    s = pd.Series(inc, index=day)
    if b.mode == "compound":
        return s.groupby(level=0).apply(lambda x: float(np.prod(1 + x.values) - 1))
    return s.groupby(level=0).sum()


def path_stats(e0, e, additive):
    """Maximum drawdown of a path, days from the peak to the return to it (or to the end), whether it recovered."""
    e = np.r_[e0, e]
    pk = np.maximum.accumulate(e)
    dd = (e - pk) if additive else (e / pk - 1)
    tr = int(np.argmin(dd))
    p = int(np.argmax(e[:tr + 1]))
    rec = np.flatnonzero(e[tr:] >= e[p])
    recovered = len(rec) > 0
    under = (tr + rec[0] - p) if recovered else (len(e) - 1 - p)
    return {"final": float(e[-1]), "max_dd": float(dd.min() * (1 if additive else 100)), "under": int(under), "recovered": bool(recovered)}


def fan(r, additive, e0, C, rng=None):
    """Block bootstrap of daily results, a block of BLOCK days, block start — random, with replacement; path length = history length."""
    ch = C["checks"]
    N, BL = ch["FAN_PATHS"], ch["FAN_BLOCK_DAYS"]
    rng = rng if rng is not None else np.random.default_rng(ch["FAN_SEED"])
    r = np.asarray(r, float)
    n = len(r)
    bl = min(BL, n)
    nb = int(np.ceil(n / bl))
    idx = np.empty((N, n), dtype=np.int64)
    out = []
    for i in range(N):
        st = rng.integers(0, n - bl + 1, nb)
        ii = np.concatenate([np.arange(s, s + bl) for s in st])[:n]
        idx[i] = ii
        rr = r[ii]
        e = (e0 + np.cumsum(rr)) if additive else e0 * np.cumprod(1 + rr)
        out.append(path_stats(e0, e, additive))
    P = pd.DataFrame(out)
    rec = P[P.recovered]
    q = ch["FAN_DD_QUANTILE"]
    real = path_stats(e0, (e0 + np.cumsum(r)) if additive else e0 * np.cumprod(1 + r), additive)
    summ = {"paths": N, "block": bl, "days": n,
            "final": {"p5": float(P.final.quantile(.05)), "median": float(P.final.median()), "p95": float(P.final.quantile(.95))},
            "max_dd_median": float(P.max_dd.median()), "max_dd_p95": float(P.max_dd.quantile(q)), "max_dd_good": float(P.max_dd.quantile(1 - q)),
            "under_median_recovered": float(rec.under.median()) if len(rec) else None,
            "under_median_all": float(P.under.median()), "share_not_recovered": float((~P.recovered).mean()),
            "real": real, "real_final_share_le": float((P.final <= real["final"]).mean()),
            "real_dd_share_deeper_or_equal": float((P.max_dd <= real["max_dd"]).mean())}
    if not additive:
        summ["share_dd_deeper_30"] = float((P.max_dd < -30).mean())
        summ["share_dd_deeper_50"] = float((P.max_dd < -50).mean())
    return summ, idx, P


def check_fan(b, C):
    dv = daily_values(b)
    additive = b.mode != "compound"
    e0 = b.capital if not additive else 0.0
    summ, idx, P = fan(dv.values, additive, e0, C)
    span = (b.exit.max() - b.entry.min()).days
    cal_per_day = span / max(len(dv), 1)
    for k in ["under_median_recovered", "under_median_all"]:
        summ[k + "_months"] = (summ[k] * cal_per_day / C["checks"]["DAYS_PER_MONTH"]) if summ[k] is not None else None
    summ["real_under_months"] = summ["real"]["under"] * cal_per_day / C["checks"]["DAYS_PER_MONTH"]
    summ["calendar_days_per_trade_day"] = cal_per_day
    return summ, idx, dv


def check_later(b, C):
    """Without the first year of trades; the result from each start date (the start of each month)."""
    ch = C["checks"]
    inc = b.incr()
    t0 = b.entry.min()
    keep = (b.entry >= t0 + pd.Timedelta(days=ch["LATER_START_DAYS"])).values
    res = {"available": bool(keep.sum() >= 2)}
    if res["available"]:
        tot = b.total(inc[keep])
        res.update({"trades": int(keep.sum()), "total": tot, "gain": b.gain(tot), "edge": edge(b.res[keep], C),
                    "max_dd": b.max_dd(inc[keep]), "from": str(b.entry[keep].min())})
    starts = pd.date_range(t0.normalize().replace(day=1), b.exit.max(), freq=ch["START_DATES_FREQ"])
    pts = []
    for s in starts:
        k = (b.entry >= s).values
        if k.sum() == 0:
            continue
        tot = b.total(inc[k])
        pts.append({"start": str(s.date()), "trades": int(k.sum()), "gain": b.gain(tot)})
    res["starts"] = pts
    g = np.array([p["gain"] for p in pts])
    res["starts_plus"] = int((g > 0).sum())
    res["starts_total"] = int(len(g))
    if len(g):
        w = int(np.argmin(g))
        res["worst_start"], res["worst_start_gain"] = pts[w]["start"], float(g[w])
    return res


def check_decay(b, C, years):
    """Two halves of the period (by time) and rolling 12 months — average trade."""
    ch = C["checks"]
    t0, t1 = b.entry.min(), b.exit.max()
    mid = t0 + (t1 - t0) / 2
    k1 = (b.exit < mid).values
    out = {"mid": str(mid.date()), "first": edge(b.res[k1], C), "second": edge(b.res[~k1], C)}
    if years >= ch["MIN_YEARS_FOR_ROLLING"]:
        W = pd.DateOffset(months=ch["ROLLING_MONTHS"])
        ends = pd.date_range(t0 + W, t1, freq="ME")
        pts = []
        for e in ends:
            k = ((b.exit > e - W) & (b.exit <= e)).values
            if k.sum():
                pts.append({"end": str(e.date()), "edge": float(b.res[k].mean()), "trades": int(k.sum())})
        out["rolling"] = pts
    return out


def check_big(b, C, freq):
    """Where in time the N trades that added the most to the account lie (with an equal result, e.g. exactly 10R at the target,
    the contribution to the account decides; without an account — the trade result)."""
    n = C["checks"]["TOP_N_BIG_WINS"]
    order = best_first(b.incr())[:n]
    per = b.exit.dt.to_period(freq)
    top = per.values[order]
    cnt = pd.Series(top).value_counts()
    all_p = pd.period_range(per.min(), per.max(), freq=freq)
    return {"n": int(len(order)), "freq": freq, "dates": [str(b.exit.values[i])[:10] for i in order],
            "results": [float(b.res[i]) for i in order], "distinct_periods": int(len(cnt)), "periods_total": int(len(all_p)),
            "max_in_one": int(cnt.max()), "busiest": str(cnt.idxmax()), "distinct_years": int(pd.Series([p.year for p in top]).nunique()),
            "share_of_plus": (float(b.incr()[order].sum() / b.incr()[b.incr() > 0].sum()) if (b.incr() > 0).any() else None)}


def check_size(b, C, idx, dv):
    """Ladder: risk per trade, % of account → drawdown in a bad case (the FAN_DD_QUANTILE of the fan paths). The daily result is scaled
    by the ratio of the step to the current risk per trade (to the stop, or the given one without a stop). Needs capital."""
    if b.mode != "compound":
        return {"available": False, "why": "starting capital is needed"}
    ch = C["checks"]
    r = dv.values

    def dd_q(k):
        rr = np.maximum(1 + k * r[idx], 0.0)
        e = np.cumprod(rr, axis=1)
        e = np.concatenate([np.ones((e.shape[0], 1)), e], axis=1)
        dd = (e / np.maximum.accumulate(e, axis=1) - 1).min(1) * 100
        return float(np.quantile(dd, ch["FAN_DD_QUANTILE"]))

    fin = b.risk_frac[np.isfinite(b.risk_frac)]
    now = float(np.median(fin) * 100) if len(fin) and np.median(fin) > 0 else None
    if now is None:
        return {"available": False, "why": "the current risk per trade is not known"}
    rows = [{"risk_pct": float(x), "dd_bad": dd_q(x / now)} for x in ch["SIZE_LADDER_PCT"]]
    return {"available": True, "what": b.risk_mode, "rows": rows, "now_pct": now, "dd_now": dd_q(1.0)}


def run_all(df, P, C):
    b = Book(df, P)
    basic = check_basic(b, C)
    yrs = basic["years"]
    q = check_quarters(b, C, yrs)
    fan_s, idx, dv = check_fan(b, C)
    R = {"params": P, "basic": basic, "top": check_top(b, C), "costs": check_costs(b, C), "years": check_years(b, C),
         "quarters": q, "fan": fan_s, "later": check_later(b, C), "decay": check_decay(b, C, yrs),
         "big": check_big(b, C, q["freq"]), "size": check_size(b, C, idx, dv)}
    R["viz"] = viz(b, R, C)
    return R



# ───────────────────────────── language ─────────────────────────────

class Lang:
    """Captions of one language from assets/strings.json (ru, en) or from a file translated by the AI (--strings)."""

    def __init__(self, d):
        self.d = d
        self.code = d.get("code", "xx")
        self.num = d["num"]

    def t(self, key, **kw):
        return self.d["t"][key].format(**kw)

    def form(self, n, key):
        f = self.d["plural"][key]
        rule = self.d.get("plural_rule", "one_other")
        n = abs(int(n))
        if rule in ("ru", "pl"):
            if rule == "ru":
                k = 0 if n % 10 == 1 and n % 100 != 11 else 1 if 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14 else 2
            else:
                k = 0 if n == 1 else 1 if 2 <= n % 10 <= 4 and not 12 <= n % 100 <= 14 else 2
        elif rule == "fr":
            k = 0 if n in (0, 1) else 1
        elif rule == "none":
            k = 0
        else:
            k = 0 if n == 1 else 1
        return f[min(k, len(f) - 1)]

    def pl(self, n, key):
        """Number + word in the right form: 1 year, 5 years (by the plural rule of the language)."""
        return f"{int(n)} {self.form(n, key)}"

    def pl_float(self, x, d, key):
        """Fractional number + word: "2.5 years", "11 years"."""
        if d == 0 or float(x).is_integer():
            return self.pl(round(x), key)
        f = self.d["plural"][key]
        return f"{nf(x, d)} {f[min(self.d.get('plural_fraction_index', 1), len(f) - 1)]}"

    def mon(self, m, gen=False):
        return self.d["months_short_gen" if gen else "months_short"][m - 1]


def load_lang(assets, lang="en", strings=None):
    """A built-in language (ru, en) or a translation file. File: {"xx": {...}} or the block itself {...}; missing captions — from en."""
    base = json.loads((Path(assets) / "strings.json").read_text(encoding="utf-8"))
    if strings:
        d = json.loads(Path(strings).read_text(encoding="utf-8"))
        if "t" not in d:
            d = next(v for k, v in d.items() if isinstance(v, dict) and "t" in v)
        en = base["en"]
        merged = {**en, **d, "t": {**en["t"], **d.get("t", {})}, "num": {**en["num"], **d.get("num", {})},
                  "plural": {**en["plural"], **d.get("plural", {})}}
        return Lang(merged)
    if lang not in base:
        sys.exit(f"Built-in languages: ru, en. For \"{lang}\" translate the en block of assets/strings.json and pass --strings file.json")
    return Lang(base[lang])


LG = None  # current caption language (switched for the sheet and for report.md)


def set_lang(lg):
    global LG
    LG = lg


def ensure_lang():
    """Language not set (the script is called as a module, for example from another program) — English."""
    if LG is None:
        set_lang(load_lang(default_assets(), "en"))


# ───────────────────────────── text for chat ─────────────────────────────

def nf(x, d=2, sign=False):
    if x is None or (isinstance(x, float) and not np.isfinite(x)):
        return "—"
    s = f"{x:+,.{d}f}" if sign else f"{x:,.{d}f}"
    g, dec = (LG.num["group"], LG.num["decimal"]) if LG else (" ", ",")
    s = s.replace(",", "\x00").replace(".", dec).replace("\x00", g)
    return s.replace("-", "−")


def dp(x):
    """Digits after the decimal point: large numbers — whole, small ones — with a fraction."""
    return 0 if (x is None or not np.isfinite(x) or abs(x) >= 10) else 1 if abs(x) >= 1 else 2


def money(x, sign=False):
    s = nf(abs(x), 0 if abs(x) >= 10 else 2)
    fmt = LG.num["money"] if LG else "{n} $"
    return ("−" if x < 0 else ("+" if sign and x > 0 else "")) + fmt.format(n=s)  # as in the author's videos: "117 505 $"


def risk_txt(B):
    """The "Risk per trade" line in the conditions: the stop from the file or the risk the user set."""
    if B["risk_mode"] == "stop":
        return LG.t("h_risk_stop")
    p = nf(B["risk_pct"], 2).rstrip("0").rstrip(LG.num["decimal"])
    return LG.t("h_risk_account" if B["risk_mode"] == "account_pct" else "h_risk_entry", p=p)


def pct_txt(x):
    """Risk per trade, % of account: 0.5% / 1% / 0.85% — without trailing zeros."""
    s = nf(x, 2)
    if LG.num["decimal"] in s:
        s = s.rstrip("0").rstrip(LG.num["decimal"])
    return s + "%"


def unit_txt(R, v, sign=True):
    u = R["basic"]["unit"]
    d = 2 if (v is None or not np.isfinite(v) or abs(v) >= 0.1) else 3
    if u == "R":
        return nf(v, d, sign) + " R"
    if u == "%":
        return nf(v, d, sign) + "%"
    return money(v, sign)


# ───────────────────────────── view for a person ─────────────────────────────
# Below — presentation only: the same check results retold in money and % of account, pictures and verdicts.

def viz(b, R, C):
    """Data for pictures and phrases: account curves, the ladder as curves, trade in money, average trade by year, best trades by year."""
    ch = C["checks"]
    t = [str(x)[:10] for x in b.exit.values]
    n = len(b.res)
    inc = b.incr()
    k5 = math.ceil(ch["TOP_SHARES"][-1] * n)
    keep = np.ones(n, bool)
    keep[best_first(b.res)[:k5]] = False
    V = {"t": t, "file": b.path(b.f_gross - b.f_fee).tolist(), "net": b.path(inc).tolist(),
         "no_top": {"t": [t[i] for i in np.flatnonzero(keep)], "v": b.path(inc[keep]).tolist(), "share": ch["TOP_SHARES"][-1]},
         "has_extra": bool(np.any(np.abs(b.f_cost - b.f_fee) > 1e-15))}
    Cc = R["costs"]
    if Cc["available"]:
        bc = Cc.pop("_base_c")
        V["ladder"] = [b.path(b.f_gross - r["mult"] * bc).tolist() for r in Cc["rows"]]
    scale = b.capital if b.mode == "compound" else 1.0
    tm = inc * scale  # trade in money at the starting account (compound), in money (money) or in % of the trade amount (percent)
    e = edge(tm, C)
    w = b.res > 0
    V["trade"] = {"mean": e["mean"], "ci": e["ci"], "gross": float(np.mean(b.f_gross * scale)),
                  "win": float(tm[w].mean()) if w.any() else float("nan"), "loss": float(tm[~w].mean()) if (~w).any() else float("nan")}
    yrs = b.exit.dt.year.values
    V["year_trade"] = [{"year": int(y), "v": float(tm[yrs == y].mean())} for y in sorted(set(yrs))]
    D = R["decay"]
    k1 = (b.exit < pd.Timestamp(D["mid"])).values
    if D.get("rolling"):
        last = pd.Timestamp(D["rolling"][-1]["end"])
        kn = ((b.exit > last - pd.DateOffset(months=ch["ROLLING_MONTHS"])) & (b.exit <= last)).values
        now_lab = ("rolling", ch["ROLLING_MONTHS"])
    else:
        kn, now_lab = ~k1, ("half", None)
    V["before_now"] = {"before": float(tm[k1].mean()), "now": float(tm[kn].mean()), "now_label": now_lab}
    top = best_first(b.res)[:k5]  # the same best 5% that "without the best trades" removes
    years_all = list(range(int(yrs.min()), int(yrs.max()) + 1))
    cnt = pd.Series(yrs[top]).value_counts()
    per = pd.Series(yrs).value_counts()
    V["big5"] = {"n": int(k5), "share": ch["TOP_SHARES"][-1], "years": years_all,
                 "count": [int(cnt.get(y, 0)) for y in years_all],
                 "even": [float(k5 * per.get(y, 0) / n) for y in years_all]}  # even: proportional to the number of trades in the year
    t_first, t_last = b.entry.min(), b.exit.max()
    V["big5"]["partial"] = [  # partial year: history starts later than the start of the year or ends earlier than its end
        (("from", t_first.day, t_first.month) if (y == t_first.year and t_first.dayofyear > ch["PARTIAL_YEAR_DAYS"]) else
         ("to", t_last.day, t_last.month) if (y == t_last.year and t_last.dayofyear < 365 - ch["PARTIAL_YEAR_DAYS"]) else None)
        for y in years_all]
    st = R["later"]["starts"]
    pts = [p for i, p in enumerate(st) if i == 0 or p["start"][5:7] == "01"]
    if len(pts) > ch["LATER_POINTS_MAX"]:
        ix = np.unique(np.round(np.linspace(0, len(pts) - 1, ch["LATER_POINTS_MAX"])).astype(int))
        pts = [pts[i] for i in ix]
    V["later_points"] = pts
    return V


def plabel(s):
    """2020Q4 → Q4 2020, 2026-04 → Apr 2026 (in the format of the caption language)."""
    s = str(s)
    if "Q" in s:
        y, q = s.split("Q")
        return LG.t("quarter_label", q=q, y=y)
    if len(s) == 7 and s[4] == "-":
        return LG.t("month_label", mon=LG.mon(int(s[5:7])), y=s[:4])
    return s


def now_label(V):
    kind, m = V["before_now"]["now_label"]
    return LG.t("decay_now_rolling", m=m) if kind == "rolling" else LG.t("decay_now_half")


def partial_label(pt):
    if not pt:
        return None
    kind, d, m = pt
    return LG.t("partial_from" if kind == "from" else "partial_to", d=d, mon=LG.mon(m, gen=True))


class Say:
    """Numbers in words in the person's units: money, % of account, their commission."""

    def __init__(self, R):
        self.R = R
        self.B = R["basic"]
        self.mode = self.B["mode"]
        self.cap = self.B["capital"]

    def trade(self, v, sign=True):
        if self.mode == "compound":
            return LG.t("trade_compound", m=money(v, sign), p=nf(v / self.cap * 100, 3 if abs(v / self.cap * 100) < 0.1 else 2, sign))
        if self.mode == "money":
            return money(v, sign)
        return LG.t("trade_percent", p=nf(v, 3 if abs(v) < 0.1 else 2, sign))

    def trade_short(self, v, sign=True):
        return money(v, sign) if self.mode != "percent" else nf(v, 3 if abs(v) < 0.1 else 2, sign) + "%"

    def total(self, tot):
        if self.mode == "compound":
            return money(tot)
        if self.mode == "money":
            return money(tot, True)
        return nf(tot, 1, True) + "%"

    def gain_short(self, g):
        return (nf(g, dp(g), True) + "%") if self.mode == "compound" else (money(g, True) if self.mode == "money" else nf(g, 1, True) + "%")

    def dd(self, v):
        return nf(v, dp(v)) + "%" if self.mode == "compound" else (money(v) if self.mode == "money" else nf(v, 1) + "%")

    def cost(self, c):
        cu = self.R["costs"].get("cost_unit", self.B["cost_unit"])
        if cu == "cents_per_share":
            return LG.t("cost_cents", c=nf(c, 2 if c < 10 else 1))
        return LG.t("cost_pct", c=nf(c, 3 if c < 1 else 2))

    def start(self):
        return self.cap if self.mode == "compound" else 0.0


def blocks(R, C):
    """Blocks of the sheet, chat and report.md: question, answer in words and a number, verdict (True — fine, False — danger)."""
    ensure_lang()
    S = Say(R)
    B, T, Cc, Y, Q, F, L, G, Z, V = (R[k] for k in ["basic", "top", "costs", "years", "quarters", "fan", "later", "big", "size", "viz"])
    VD = C["verdicts"]
    t = LG.t
    out = {}
    yrs = max(B["years"], 0.0)
    # 1. is there an edge
    tr = V["trade"]
    e = B["edge_net"]
    lo, hi = tr["ci"]
    ok = lo > 0  # verdict — by the range shown on the sheet (money / % of account)
    lines = []
    if S.mode == "compound":
        lines.append(t("edge_account", cap=money(S.cap), total=money(B["total"]), years=LG.pl_float(yrs, 1 if yrs < 3 else 0, "year"),
                       fee=t("edge_account_fee") if V["has_extra"] or B["costs_total"] > 0 else ""))
    else:
        lines.append(t("edge_total", total=S.total(B["total"])))
    lines.append(t("edge_gross", v=S.trade(tr["gross"])))
    if B["unit"] == "R":
        lines.append(t("edge_r", r=unit_txt(R, e["mean"])))
    spread = t("edge_spread", lo=S.trade_short(lo), hi=S.trade_short(hi), where=t("edge_spread_above") if ok else (t("edge_spread_below") if hi < 0 else t("edge_spread_zero")))
    out["edge"] = {"q": t("edge_q"), "big": S.trade_short(tr["mean"]),
                   "big_sub": t("edge_big_sub") + (" (" + t("pct_of_account", p=nf(tr['mean'] / S.cap * 100, 3, True)) + ")" if S.mode == "compound" else ""),
                   "ans": " ".join(lines + [spread]), "lines": lines, "ok": ok, "spread": [lo, tr["mean"], hi],
                   "verdict": t("edge_v_ok") if ok else t("edge_v_bad")}
    # 2. best trades
    v1, v5 = T["variants"][0], T["variants"][-1]
    hold = T["hold_all_plus"]
    ok = v5["total"] > S.start() if B["total"] > S.start() else False
    ans = t("top_ans", all=S.total(B["total"]), n1=nf(v1["removed"], 0), s1=nf(v1["share"] * 100, 0), t1=S.total(v1["total"]),
            n5=nf(v5["removed"], 0), s5=nf(v5["share"] * 100, 0), t5=S.total(v5["total"]))
    if hold:
        ans += t("top_hold", hold=LG.pl(hold, "trade"), n=B["trades"])
    s5 = nf(v5["share"] * 100, 0)
    out["top"] = {"q": t("top_q"), "ans": ans, "ok": ok,
                  "verdict": (t("top_v_ok", s=s5) if ok else (t("top_v_flat") if not hold else t("top_v_bad", s=s5)))}
    # 3. often or big
    wr, be = B["winrate"] * 100, B["breakeven_winrate"] * 100
    rare = wr < 50 and B["payoff"] > 1
    ok = (wr - be) >= VD["WINRATE_MARGIN_PP"]
    out["winrate"] = {"q": t("win_q"),
                      "ans": (t("win_ans", wr=LG.pl(round(wr), "trade"), w=S.trade_short(tr["win"]), l=S.trade_short(tr["loss"]))
                              + (t("win_rare") if rare else t("win_often"))),
                      "ok": ok, "verdict": (t("win_v_ok", be=nf(be, 0), wr=nf(wr, 0)) if ok else t("win_v_bad", be=nf(be, 0), wr=nf(wr, 0)))}
    # 4. costs
    if Cc["available"]:
        rows = Cc["rows"]
        uc, bec = Cc["user_cost"], Cc["breakeven_cost"]
        r0 = rows[0]
        if uc > 0:
            r1 = next(r for r in rows if r["mult"] == 1)
            ans = (t("cost_ans", c=S.cost(uc), t1=S.total(r1["total"]), t0=S.total(r0["total"]))
                   + (t("cost_be", c=S.cost(bec)) if bec > 0 else t("cost_minus")))
            m = Cc["breakeven_mult_of_user"]
            ok = r1["total"] > S.start() and m >= VD["COST_SAFE_MULT"]
            verdict = (t("cost_v_ok", m=nf(m, 1)) if ok else (t("cost_v_minus") if r1["total"] <= S.start() else t("cost_v_thin", m=nf(m, 1))))
        else:
            ans = t("cost_none_ans", t0=S.total(r0["total"])) + (t("cost_none_be", c=S.cost(bec)) if bec > 0 else t("cost_minus"))
            ok = bec > 0
            verdict = t("cost_none_v_ok") if ok else t("cost_none_v_bad")
        out["costs"] = {"q": t("cost_q"), "ans": ans, "ok": ok, "verdict": verdict}
    else:
        out["costs"] = {"q": t("cost_q"), "ans": t("cost_why"), "ok": None, "verdict": t("cost_v_na")}
    # 5. big wins
    bg = V["big5"]
    i_max = int(np.argmax(bg["count"]))
    y_max, c_max, e_max = bg["years"][i_max], bg["count"][i_max], bg["even"][i_max]
    ratio = c_max / e_max if e_max > 0 else float("inf")
    ok = ratio <= VD["BIG_MAX_RATIO_TO_EVEN"]
    out["big"] = {"q": t("big_q"),
                  "ans": t("big_ans", s=nf(bg["share"] * 100, 0), n=bg["n"], y=y_max, c=c_max, e=nf(e_max, 0)),
                  "ok": ok, "verdict": (t("big_v_ok") if ok else t("big_v_bad", y=y_max, r=nf(ratio, 1)))}
    # 6. years
    yv = np.array([r["result"] for r in Y["rows"]])
    slope = float(np.polyfit(np.arange(len(yv)), yv, 1)[0]) if len(yv) >= 3 else 0.0
    best, worst = max(Y["rows"], key=lambda r: r["result"]), min(Y["rows"], key=lambda r: r["result"])
    share = Y["plus"] / Y["total"]
    ok = share >= VD["YEARS_MIN_PLUS_SHARE"] and slope >= 0
    out["years"] = {"q": t("years_q"),
                    "ans": t("years_ans", plus=LG.pl(Y["plus"], "year"), total=Y["total"], by=best["year"], bv=S.gain_short(best["result"]),
                             wy=worst["year"], wv=S.gain_short(worst["result"])),
                    "ok": ok, "verdict": (t("years_v_ok") if ok else
                                          (t("years_v_few", plus=Y["plus"], total=Y["total"]) if share < VD["YEARS_MIN_PLUS_SHARE"] else t("years_v_down"))),
                    "slope": slope}
    # 7. quarters / months
    isq = Q["freq"] == "Q"
    word = "quarter" if isq else "month"
    qv = np.array(Q["values"])
    qslope = float(np.polyfit(np.arange(len(qv)), qv, 1)[0]) if len(qv) >= 3 else 0.0
    mshare = Q["minus"] / Q["total"]
    ok = mshare <= VD["QUARTERS_MAX_MINUS_SHARE"] and qslope >= 0
    every = Q["total"] / Q["minus"] if Q["minus"] else None
    out["quarters"] = {"q": t("q_q" if isq else "m_q"),
                       "ans": t("qm_ans", minus=LG.pl(Q["minus"], word), total=Q["total"], every=(t("qm_every", k=nf(every, 0)) if every else ""),
                                label=plabel(Q["worst"]), v=S.gain_short(Q["worst_value"])),
                       "ok": ok, "verdict": (t("q_v_ok" if isq else "m_v_ok") if ok else
                                             (t("q_v_down" if isq else "m_v_down") if qslope < 0 else t("qm_v_many", minus=LG.pl(Q["minus"], word), total=Q["total"]))),
                       "slope": qslope}
    # 8. start later
    pts = V["later_points"]
    bad = [p for p in pts if p["gain"] <= 0]
    ok = not bad
    items = "; ".join(t("later_item", lab=(p["start"][:4] if p["start"][5:7] == "01" or i == 0 else p["start"][:7]), g=S.gain_short(p["gain"]))
                      for i, p in enumerate(pts))
    later_ans = t("later_ans", g=S.gain_short(L["gain"]), items=items) if L["available"] else items
    out["later"] = {"q": t("later_q"), "ans": later_ans, "ok": ok,
                    "verdict": t("later_v_ok") if ok else t("later_v_bad", y=bad[0]["start"][:4], g=S.gain_short(bad[0]["gain"]))}
    # 9. is it weakening
    bn = V["before_now"]
    ok = bn["now"] > 0 and bn["now"] >= VD["DECAY_MIN_RATIO"] * bn["before"]
    out["decay"] = {"q": t("decay_q"),
                    "ans": t("decay_ans", b=S.trade_short(bn["before"]), now_label=now_label(V), n=S.trade_short(bn["now"]),
                             cap=t("decay_cap", cap=money(S.cap)) if S.mode == "compound" else ""),
                    "ok": ok, "verdict": (t("decay_v_ok") if ok else (t("decay_v_minus") if bn["now"] <= 0 else
                                                                      t("decay_v_weak", p=nf(bn["now"] / bn["before"] * 100, 0))))}
    # 10. drawdown
    badc = F["max_dd_p95"]
    um = F.get("under_median_all_months")
    out["dd"] = {"q": t("dd_q"),
                 "ans": t("dd_ans", real=S.dd(F["real"]["max_dd"]), med=S.dd(F["max_dd_median"]), bad=S.dd(badc))
                        + (t("dd_rec", um=LG.pl(round(um), "month_about")) if um else ""),
                 "ok": None, "verdict": ""}  # no drawdown limit: shown as numbers, without a Fine/Danger verdict
    # 11. how much to put on a trade: a ladder "risk per trade → drawdown in a bad case", no verdict (there is no drawdown limit)
    if Z["available"]:
        steps = [t("size_step", p=pct_txt(r["risk_pct"]), dd=S.dd(r["dd_bad"])) for r in Z["rows"]]
        steps.append(t("size_step_now", p=pct_txt(Z["now_pct"]), dd=S.dd(Z["dd_now"])))
        out["size"] = {"q": t("size_q"), "ans": t("size_ans", steps="; ".join(steps)), "ok": None, "verdict": ""}
    else:
        out["size"] = {"q": t("size_q"), "ans": t("size_na"), "ok": None, "verdict": ""}
    return out


SECTIONS = [("sec_edge", ["edge"]), ("sec_hold", ["top", "costs", "winrate", "big"]),
            ("sec_time", ["years", "quarters", "later", "decay"]), ("sec_prepare", ["dd", "size"])]
ORDER = ["edge", "equity", "top", "costs", "winrate", "big", "years", "quarters", "later", "decay", "dd", "size"]


def verdict_line(b):
    if b["ok"] is None or not b["verdict"]:
        return None
    return ("→ " + LG.t("ok") + ": " if b["ok"] else "→ " + LG.t("danger") + ": ") + b["verdict"] + "."


def summary_md(R, C):
    """Short conclusion for chat; the channel line — once, the last line."""
    K = blocks(R, C)
    B = R["basic"]
    brand = chat_brand(C["style"])
    L = [f"**{LG.t('checked', trades=LG.pl(B['trades'], 'trade'), first=B['first'][:10], last=B['last'][:10])}**",
         f"{LG.t('h_risk')}: {risk_txt(B)}.", ""]
    for _, ids in SECTIONS:
        for k in ids:
            b = K[k]
            L += [f"**{b['q']}**", b["ans"]]
            v = verdict_line(b)
            if v:
                L.append(v)
            L.append("")
    L += [f"_{LG.t('closing')}_", "", brand]
    return "\n".join(L)


def md_table(head, rows):
    L = ["| " + " | ".join(head) + " |", "|" + "|".join("---" for _ in head) + "|"]
    L += ["| " + " | ".join(str(x) for x in r) + " |" for r in rows]
    return L


# ───────────────────────────── Mermaid charts for report.md ─────────────────────────────
# report.md has no pictures: each block gets a Mermaid chart (xychart) drawn from the same numbers as the picture of the block on the sheet.
# claude.ai and GitHub draw Mermaid right in the text; pictures in claude.ai are shown only on a click.

def mm_num(v, d=4):
    """Number for Mermaid: a dot as the decimal point, no group separators, no trailing zeros."""
    v = float(v) if v is not None and np.isfinite(v) else 0.0
    s = f"{round(v, d):.{d}f}".rstrip("0").rstrip(".") if d else str(int(round(v)))
    return "0" if s in ("-0", "") else s


def mm_text(s):
    """Caption inside quotes: without quotes and line breaks."""
    return " ".join(str(s).replace('"', "'").split())


def mm_bound(x, span, up):
    """Axis end: a little beyond the data, rounded to a round number."""
    if x == 0:
        return 0.0
    unit = 10 ** math.floor(math.log10(span)) / 10 if span > 0 else 1.0
    x = x + (0.04 * span if up else -0.04 * span)
    return (math.ceil(x / unit) if up else math.floor(x / unit)) * unit


def mm_chart(title, x, unit, series, d=4, palette=None, legend=None, y_span=None):
    """One xychart. x — list of captions or (axis title, from, to) for a time axis in years; series — [("bar" | "line", values)].
    legend — what each bar or line means, written under the chart as the axis title (Mermaid has no legend of its own).
    The only setting is the colours: claude.ai drops a chart's settings altogether when there is anything else besides the colours.
    Bars in Mermaid start at the lower end of the axis, so bars are used only for values not below zero (the axis then starts at 0)."""
    allv = [float(v) for _, vs in series for v in vs if v is not None and np.isfinite(v)] or [0.0]
    if y_span:  # the same scale as on the neighbouring charts
        allv += [float(y_span[0]), float(y_span[1])]
    bars = any(k == "bar" for k, _ in series)
    lo, hi = (min(0.0, min(allv)), max(0.0, max(allv))) if bars else (min(allv), max(allv))
    span = (hi - lo) or 1.0
    lo_b, hi_b = mm_bound(lo, span, False), mm_bound(hi, span, True)
    lo_b, hi_b = (max(lo_b, 0.0) if lo >= 0 else lo_b), (min(hi_b, 0.0) if hi <= 0 else hi_b)  # the axis does not cross zero if the data do not
    if unit == "%" and lo >= -100:  # a loss in % of the account is not deeper than −100%
        lo_b = max(lo_b, -100.0)
    L = ["```mermaid"]
    if palette:
        L.append('%%{init: {"themeVariables": {"xyChart": {"plotColorPalette": "' + ", ".join(palette) + '"}}}}%%')
    L += ["xychart-beta", f'    title "{mm_text(title)}"']
    if isinstance(x, tuple):
        L.append(f'    x-axis "{mm_text(legend or x[0])}" {mm_num(x[1], 4)} --> {mm_num(x[2], 4)}')
    else:
        L.append("    x-axis " + (f'"{mm_text(legend)}" ' if legend else "") + "[" + ", ".join(f'"{mm_cap(s)}"' for s in x) + "]")
    L.append(f'    y-axis "{mm_text(unit)}" {mm_num(lo_b, 4)} --> {mm_num(hi_b, 4)}')
    for kind, vs in series:
        L.append(f"    {kind} [" + ", ".join(mm_num(v, d) for v in vs) + "]")
    L.append("```")
    return L


MM_ZW = ["\u200b", "\u200c", "\u200d", "\u2060"]  # zero-width characters


def mm_blank(i):
    """An invisible caption under a point, different for every point (Mermaid merges points with the same caption)."""
    i, s = i + 1, ""
    while i:
        s += MM_ZW[i % 4]
        i //= 4
    return s


def mm_cap(s):
    """Caption under a point: visible text is cleaned; an invisible one is kept as it is."""
    return s if s and all(ch in MM_ZW for ch in s) else mm_text(s)


def mm_thin(labels, most=12):
    """At most `most` captions under the axis (more would run into each other): every k-th is shown, the rest are invisible."""
    k = max(1, int(math.ceil(len(labels) / most)))
    return [lab if i % k == 0 else mm_blank(i) for i, lab in enumerate(labels)]


def mm_trend(vals):
    """Trend line as on the sheet: a straight line through the points (least squares); fewer than 3 points — no trend."""
    if len(vals) < 3:
        return None
    k, c0 = np.polyfit(np.arange(len(vals)), np.asarray(vals, float), 1)
    return (c0 + k * np.arange(len(vals))).tolist()


def mm_pos(lab):
    """Place of a period on the time axis, in years: 2016 → 2016.0, 2016Q3 → 2016.5, 2016-04 → 2016.25, 2016-04-15 → by the day."""
    s = str(lab)
    if re.fullmatch(r"\d{4}", s):
        return float(s)
    if re.fullmatch(r"\d{4}Q[1-4]", s):
        return int(s[:4]) + (int(s[5]) - 1) / 4
    if re.fullmatch(r"\d{4}-\d{2}", s):
        return int(s[:4]) + (int(s[5:7]) - 1) / 12
    ts = pd.Timestamp(s[:10])
    return ts.year + (ts.dayofyear - 1) / (366 if ts.is_leap_year else 365)


def mm_short(lab):
    """Caption of a period: a date → its month."""
    return plabel(str(lab)[:7]) if len(str(lab)) >= 10 else plabel(str(lab))


def mm_signed(title, labels, vals, unit, base=0.0, say=("mm_leg_split", "mm_leg_zero"), trend=None):
    """One line through the values (the tops of the bars on the sheet): above the base line and below it in different colours; the base line
    (zero, or the account at the start) is a horizontal straight line. claude.ai paints charts in its own colours and ignores ours, so the
    caption names no colours: the base line is "horizontal", the trend is "sloping". Mermaid paints a whole line one colour, so the line is
    drawn as two: one cut at the base from below, the other cut from above; where each is cut it lies on the base, the base line hides it. The
    points are put densely between the periods, so the colour changes at the base. History of 10 years and longer — the axis is years;
    shorter — the periods are named under the axis (at most 12 captions). trend — a sloping straight line."""
    t = LG.t
    S = C_STYLE[0]
    n = len(vals)
    if n < 3:  # two points — the table says it better than a line
        return []
    v = np.asarray(vals, float)
    pos = np.array([mm_pos(l) for l in labels], float)
    long_ = pos[-1] - pos[0] >= 10
    if long_:  # a time axis in years; the periods are evenly spaced in time
        k = max(1, int(math.ceil(400 / (n - 1))))
        fx = np.linspace(pos[0], pos[-1], k * (n - 1) + 1)
        fv = np.interp(fx, pos, v)
        tr = np.interp(fx, pos, np.asarray(trend, float)) if trend is not None else None
    else:  # captions under the axis: the periods by order, k points between neighbours, every period on a point
        k = max(2, min(8, 150 // (n - 1)))
        fi = np.linspace(0, n - 1, k * (n - 1) + 1)
        fv = np.interp(fi, np.arange(n), v)
        tr = np.interp(fi, np.arange(n), np.asarray(trend, float)) if trend is not None else None
        shown = set(np.flatnonzero(np.isin(np.arange(n), np.arange(0, n, max(1, int(math.ceil(n / 12)))))))
        caps = [mm_short(labels[int(round(x))]) if (abs(x - round(x)) < 1e-9 and int(round(x)) in shown) else mm_blank(j)
                for j, x in enumerate(fi)]
    # above first: claude.ai gives the first line its first colour (blue), the second — orange
    series = [("line", np.maximum(fv, base)), ("line", np.minimum(fv, base)), ("line", np.full_like(fv, base))]
    palette = [S["BLUE"], S["RED"], S["GREY"]]  # used where the viewer takes our colours (GitHub, VS Code); the caption does not rely on them
    leg = [t(x) for x in say]
    if tr is not None:
        series.append(("line", tr))
        palette.append(S["MD_TREND"])
        leg.append(t("mm_leg_trend"))
    legend = " · ".join(leg)
    x = (legend, pos[0], pos[-1]) if long_ else caps
    return mm_chart(title, x, unit, series, palette=palette, legend=legend)


C_STYLE = [None]  # the style of the current run, for the chart helpers


def mm_equity(R, C):
    """Account curve: the lines "as in the file", "with your commission" (when it differs) and "without the best 5%"; under the chart — what
    each colour means. Points — the account at the end of each month (history shorter than 2 years — at the end of each trading day): the same
    values as on the sheet, taken at those moments; at the start — the starting account. No trend line: on an ordinary (not log) scale the
    trend of a compounding account is a curve that runs away from the account."""
    B, V = R["basic"], R["viz"]
    comp = B["mode"] == "compound"
    t = LG.t
    S = C["style"]
    tt = pd.to_datetime(pd.Series(V["t"]))
    nt = pd.to_datetime(pd.Series(V["no_top"]["t"]))
    months = (tt.iloc[-1].year - tt.iloc[0].year) * 12 + tt.iloc[-1].month - tt.iloc[0].month + 1
    if months >= 24:
        grid = pd.date_range(tt.iloc[0].to_period("M").start_time, tt.iloc[-1].to_period("M").end_time.normalize(), freq="ME")
        x0 = tt.iloc[0].to_period("M").start_time
        ttl = "mm_equity_m"
    else:  # shorter: the end of each week (each day would give too many points)
        grid = pd.date_range(tt.iloc[0].normalize(), tt.iloc[-1].normalize() + pd.Timedelta(days=6), freq="W-SUN")
        x0 = tt.iloc[0].normalize() - pd.Timedelta(days=1)
        ttl = "mm_equity_w"
    start = B["capital"] if comp else 0.0

    def at(times, vals):
        ix = np.searchsorted(times.dt.normalize().values, grid.values, side="right") - 1  # the last trade closed by the end of the moment
        v = np.asarray(vals, float)
        return [start] + [float(v[i]) if i >= 0 else start for i in ix]

    lines = [(S["BLUE"], t("mm_eq_file"), at(tt, V["file"]))]
    if V["has_extra"]:
        lines.append((S["GREY"], t("mm_eq_fee"), at(tt, V["net"])))
    lines.append((S["RED"], t("mm_eq_no_top", s=nf(V["no_top"]["share"] * 100, 0)), at(nt, V["no_top"]["v"])))
    yr = lambda ts: ts.year + (ts.dayofyear - 1) / (366 if ts.is_leap_year else 365)  # noqa: E731
    u = mm_unit("total", B)
    if months >= 120:  # a time axis in years
        x = (t("mm_years_axis"), yr(x0), yr(grid[-1] + pd.Timedelta(days=1)))
    elif months >= 24:  # captions under the axis: the start, then the months; at most 12 are shown
        x = mm_thin([plabel(str(x0)[:7])] + [plabel(str(g)[:7]) for g in grid])
    else:  # weeks: the month is named under its first week; more than 12 months — every k-th month
        mon = [str(x0)[:7]] + [str(g)[:7] for g in grid]
        first = [i for i, m in enumerate(mon) if i == 0 or m != mon[i - 1]]
        keep = set(first[::max(1, int(math.ceil(len(first) / 12)))])
        x = [plabel(m) if i in keep else mm_blank(i) for i, m in enumerate(mon)]
    # one line per chart: claude.ai paints lines in its own colours, so lines on one chart could not be told apart by a caption.
    # The same scale on all of them, so that they can be compared.
    allv = [v for _, _, vs in lines for v in vs]
    out = []
    for c, lab, vs in lines:
        out += mm_chart(t(ttl, what=t("mm_account" if comp else "mm_sum"), u=u) + " · " + lab, x, u, [("line", vs)], palette=[c],
                        y_span=(min(allv), max(allv))) + [""]
    return out[:-1]


def mm_unit(kind, B):
    """Axis unit: money, % or pieces — the same as the numbers of the block in the text."""
    mode = B["mode"]
    money_u = LG.num["money"].format(n="").strip()
    if kind == "pcs":
        return LG.t("mm_pcs")
    if kind == "total":  # account / sum: compound and money — money, percent — %
        return "%" if mode == "percent" else money_u
    if kind == "gain":  # result of a period / drawdown: compound — %, money — money, percent — %
        return money_u if mode == "money" else "%"
    return "%" if mode == "percent" else money_u  # trade


def mermaid_blocks(R, C):
    """Charts of report.md: only where a picture shows what the text and the table do not — how things go over time. Blocks whose answer is a
    few numbers (is there an edge, without the best trades, commission, how often it wins, drawdown, how much to put on a trade) have no chart:
    the text and the table say it more clearly. Every line and bar is named under the chart."""
    t = LG.t
    C_STYLE[0] = C["style"]
    B, Y, Q, V = (R[k] for k in ["basic", "years", "quarters", "viz"])
    comp = B["mode"] == "compound"
    out = {"equity": mm_equity(R, C)}
    # big wins by year against an even spread — where in time the best trades sit
    bg = V["big5"]
    out["big"] = [] if len(bg["years"]) < 3 else mm_chart(t("mm_big", s=nf(bg["share"] * 100, 0)), mm_thin([str(y) for y in bg["years"]]), t("mm_pcs"),
                          [("bar", bg["count"]), ("line", bg["even"])], palette=[C["style"]["BLUE"], C["style"]["MD_TREND"]],
                          legend=t("mm_leg_big"))
    # results by year, by quarter (month), by start, the average trade by year — one line, blue above zero, red below
    u = mm_unit("gain", B)
    yv = [r["result"] for r in Y["rows"]]
    out["years"] = mm_signed(t("mm_years", u=u), [str(r["year"]) for r in Y["rows"]], yv, u, trend=mm_trend(yv))
    out["quarters"] = mm_signed(t("mm_quarters" if Q["freq"] == "Q" else "mm_months", u=u), Q["labels"], Q["values"], u,
                                trend=mm_trend(Q["values"]))
    pts = V["later_points"]
    if comp:
        out["later"] = mm_signed(t("mm_later_acc", u=mm_unit("total", B)), [p["start"] for p in pts],
                                 [B["capital"] * (1 + p["gain"] / 100) for p in pts], mm_unit("total", B),
                                 base=B["capital"], say=("mm_leg_split_start", "mm_leg_start"))
    else:
        out["later"] = mm_signed(t("mm_later_sum", u=u), [p["start"] for p in pts], [p["gain"] for p in pts], u)
    yt = V["year_trade"]
    vals = [r["v"] for r in yt]
    u = mm_unit("trade", B)
    out["decay"] = mm_signed(t("mm_decay", u=u), [str(r["year"]) for r in yt], vals, u, trend=mm_trend(vals))
    return out


def report_md(R, C, title):
    """Main report: a line with the channel and its links, conditions, each check — question, answer in words, conclusion, table of numbers,
    a Mermaid chart. All numbers come from the same calculation R as the chat and the sheet."""
    K = blocks(R, C)
    S = Say(R)
    t = LG.t
    B, T, Cc, Y, Q, F, Lr, Z, V = (R[k] for k in ["basic", "top", "costs", "years", "quarters", "fan", "later", "size", "viz"])
    comp = B["mode"] == "compound"
    st = C["style"]
    charts = mermaid_blocks(R, C)
    L = [f"**{st['SIGNATURE']}** · [Telegram {st['CHANNEL']}]({st['CHANNEL_URL']}) · YouTube " + brand_links_md(st, " · ")[1], "",
         f"# {title}", "", f"_{t('sub_title')}_", ""]
    # conditions
    yrs = B["years"]
    cu = B["user_cost"]
    L += [f"## {t('md_conditions')}", ""]
    L += md_table([t("md_what"), t("md_value")], [
        (t("h_period"), f"{B['first'][:10]} — {B['last'][:10]} · " + (LG.pl(round(yrs), "year") if yrs >= 1 else t("h_months", m=nf(yrs * 12, 0)))),
        (t("h_trades"), nf(B["trades"], 0)),
        (t("h_capital"), money(B["capital"]) if comp else (t("h_cap_money") if B["mode"] == "money" else t("h_cap_percent"))),
        (t("h_fee"), t("h_fee_val", c=S.cost(cu)) if cu else t("h_fee_none")),
        (t("h_risk"), risk_txt(B))])
    L.append("")
    # in short: all conclusions in one table
    L += [f"## {t('md_short')}", ""]
    rows = []
    for _, ids in SECTIONS:
        for k in ids:
            b = K[k]
            if b["ok"] is None or not b["verdict"]:
                continue
            rows.append((b["q"], (t("ok") if b["ok"] else t("danger")) + ": " + b["verdict"]))
    L += md_table([t("md_col_check"), t("md_col_verdict")], rows) + [""]

    def head(key, q):
        L.extend([f"### {q}", ""])

    def body(key):
        b = K.get(key)
        if b:
            L.extend([b["ans"], ""])
            v = verdict_line(b)
            if v:
                L.extend([f"**{v}**", ""])

    def pic(key):
        if charts.get(key):
            L.extend(charts[key] + [""])

    ts = S.trade_short
    for sec_key, ids in SECTIONS:
        L += [f"## {t(sec_key)}", ""]
        for key in (["edge", "equity"] if sec_key == "sec_edge" else ids):
            q = K[key]["q"] if key in K else t("equity_q")
            head(key, q)
            body(key)
            tb = []
            if key == "edge":
                tr = V["trade"]
                tb = [(t("md_mean_trade"), S.trade(tr["mean"])), (t("md_mean_gross"), S.trade(tr["gross"])),
                      (t("md_ci_lo"), ts(tr["ci"][0])), (t("md_ci_hi"), ts(tr["ci"][1]))]
                if B["unit"] == "R":
                    tb.append((t("md_mean_r"), unit_txt(R, B["edge_net"]["mean"])))
            elif key == "equity":
                tb = ([(t("md_start"), money(B["capital"]))] if comp else []) + [(t("md_end_file"), S.total(V["file"][-1]))]
                if V["has_extra"]:
                    tb.append((t("md_end_net"), S.total(V["net"][-1])))
                tb += [(t("md_end_no_top", s=nf(V["no_top"]["share"] * 100, 0)), S.total(V["no_top"]["v"][-1])),
                       (t("md_max_dd"), S.dd(B["max_dd"]))]
            if tb:
                L += md_table([t("md_what"), t("md_value")], tb) + [""]
            if key == "top":
                rws = [(t("row_all"), 0, nf(B["trades"], 0), unit_txt(R, B["edge_net"]["mean"]), S.total(B["total"]))]
                for v in T["variants"]:
                    rws.append((t("row_no_top", s=nf(v["share"] * 100, 0)), v["removed"], nf(v["trades"], 0), unit_txt(R, v["edge"]["mean"]), S.total(v["total"])))
                L += md_table([t("md_variant"), t("md_removed"), t("md_trades_left"), t("md_mean_trade") + (" (R)" if B["unit"] == "R" else ""),
                               t("md_total")], rws) + [""]
                if T["hold_all_plus"]:
                    L += [f"{t('md_hold')}: **{T['hold_all_plus']}**", ""]
            elif key == "costs" and Cc["available"]:
                rws = []
                for r in Cc["rows"]:
                    lab = S.cost(r["cost"]) if r["cost"] else "0"
                    sub = (t("sub_no_cost") if r["mult"] == 0 else t("sub_your_fee") if r["mult"] == 1 else f"× {nf(r['mult'], 0)}") if Cc["user_cost"] > 0 \
                        else (t("sub_no_cost") if r["cost"] == 0 else "")
                    rws.append((lab + (f" ({sub})" if sub else ""), unit_txt(R, r["edge"]["mean"]), S.total(r["total"])))
                L += md_table([t("md_cost_level"), t("md_mean_trade") + (" (R)" if B["unit"] == "R" else ""), t("md_total")], rws) + [""]
                if Cc["breakeven_cost"] > 0:
                    L += [f"{t('md_be')}: **{S.cost(Cc['breakeven_cost'])}**", ""]
            elif key == "winrate":
                L += md_table([t("md_what"), t("md_value")], [
                    (t("md_winrate"), nf(B["winrate"] * 100, 1) + "%"), (t("md_avg_win"), ts(V["trade"]["win"])),
                    (t("md_avg_loss"), ts(V["trade"]["loss"])), (t("md_be_winrate"), nf(B["breakeven_winrate"] * 100, 1) + "%")]) + [""]
            elif key == "big":
                bg = V["big5"]
                L += md_table([t("md_year"), t("md_best_count"), t("md_even")],
                              [(y, c, nf(e, 1)) for y, c, e in zip(bg["years"], bg["count"], bg["even"])]) + [""]
            elif key == "years":
                L += md_table([t("md_year"), t("md_trades"), t("md_winrate"), t("md_mean_trade") + (" (R)" if B["unit"] == "R" else ""),
                               t("md_year_result"), t("md_year_dd")],
                              [(r["year"], r["trades"], nf(r["winrate"] * 100, 0) + "%", unit_txt(R, r["edge"]), S.gain_short(r["result"]), S.dd(r["max_dd"]))
                               for r in Y["rows"]]) + [""]
            elif key == "quarters":
                L += md_table([t("md_period"), t("md_result")], [(plabel(lb), S.gain_short(v)) for lb, v in zip(Q["labels"], Q["values"])]) + [""]
            elif key == "later":
                L += md_table([t("md_start_from"), t("md_trades"), t("md_gain")],
                              [(p["start"], p["trades"], S.gain_short(p["gain"])) for p in Lr["starts"] if p["start"][5:7] == "01" or p is Lr["starts"][0]]) + [""]
            elif key == "decay":
                D = R["decay"]
                bn = V["before_now"]
                rws = [(t("md_first_half", d=D["mid"]), ts(bn["before"])), (now_label(V), ts(bn["now"]))]
                L += md_table([t("md_period"), t("md_mean_trade")], rws) + [""]
                L += md_table([t("md_year"), t("md_mean_trade")], [(r["year"], ts(r["v"])) for r in V["year_trade"]]) + [""]
            elif key == "dd":
                L += md_table([t("md_what"), t("md_value")], [
                    (t("md_real_dd"), S.dd(F["real"]["max_dd"])), (t("md_med_dd"), S.dd(F["max_dd_median"])),
                    (t("md_bad_dd"), S.dd(F["max_dd_p95"])), (t("md_good_dd"), S.dd(F["max_dd_good"])),
                    (t("md_rec"), nf(F["under_median_all_months"], 0) if F.get("under_median_all_months") else "—"),
                    (t("md_variants"), nf(F["paths"], 0))]) + [""]
            elif key == "size" and Z["available"]:
                rws = [(pct_txt(r["risk_pct"]), S.dd(r["dd_bad"])) for r in Z["rows"]]
                rws.append((t("md_size_now", p=pct_txt(Z["now_pct"])), S.dd(Z["dd_now"])))
                L += md_table([t("md_size_risk"), t("md_size_dd")], rws) + [""]
            pic(key)
    L += [f"## {t('md_terms')}", ""]
    if B["unit"] == "R":
        L.append("- " + t("md_term_r"))
    L += ["- " + t("md_term_spread"), "- " + t("md_term_bad", n=nf(F["paths"], 0)), ""]
    L += [f"## {t('md_sheet_pdf_h')}", "", t("md_sheet_pdf"), ""]  # the sheet is not repeated in report.md — it is the separate file report.pdf
    L += ["---", "", f"_{t('closing')}_", ""]
    return "\n".join(L)


def asset_file(assets, rel, what):
    """A file from assets: by the path from config.json or, in ChatGPT (everything in one folder /mnt/data), by the name alone."""
    p = Path(assets) / rel
    if not p.exists():
        p = Path(assets) / Path(rel).name
    if not p.exists():
        sys.exit(f"Missing {what} {rel} in {assets}")
    return p


def brand_links_md(S, yt_sep):
    """Channel links for markdown: Telegram and YouTube; yt_sep — the separator between YouTube channels."""
    return f"[{S['CHANNEL']}]({S['CHANNEL_URL']})", yt_sep.join(f"[{h}]({u})" for h, u in S["YOUTUBE"])


def chat_brand(S):
    """Channel line for chat — the last line of summary.md, the same in every language: FIAT LVX · Telegram @channel (a link)."""
    return f"{S['SIGNATURE']} · Telegram {brand_links_md(S, ', ')[0]}"


def report(R, out_png, out_pdf, C, assets, title):
    """One sheet of slide blocks in the style of the author's videos: question title, grey line of conditions, one large picture,
    numbers at the bars and line ends, conclusion in a "pill"."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.dates as mdates
    import matplotlib.pyplot as plt
    import matplotlib.ticker as mticker
    from matplotlib import font_manager as fm
    from matplotlib.patches import Circle, FancyBboxPatch

    ensure_lang()
    S = C["style"]
    for wgt, rel in S["FONTS"].items():
        fm.fontManager.addfont(str(asset_file(assets, rel, "font")))
    # text.parse_math=False — "$" in text is not read as a formula, no escaping needed; DejaVu Sans — fallback for letters that Onest lacks
    plt.rcParams.update({"font.family": ["Onest", "DejaVu Sans"], "axes.unicode_minus": False, "text.parse_math": False})
    tx = LG.t
    K = blocks(R, C)
    Sy = Say(R)
    B, V, T = R["basic"], R["viz"], R["top"]
    comp = B["mode"] == "compound"
    SW, M, BH, NCOL = S["W"], S["MARGIN"], S["BLOCK_H"], S["COLUMNS"]  # width of one slide block and number of blocks in a row
    W = SW * NCOL
    k_pt = S["PX_TO_PT"]
    order = ORDER
    sec_of = {k: (i + 1, tx(name)) for i, (name, ks) in enumerate(SECTIONS) for k in ks}
    sec_of["equity"] = sec_of["edge"]
    H = S["HEADER_H"] + BH * math.ceil(len(order) / NCOL) + 260
    fig = plt.figure(figsize=(W / S["DPI"], H / S["DPI"]), dpi=S["DPI"])
    fig.patch.set_facecolor(S["BG"])
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, W)
    ax.set_ylim(H, 0)
    ax.axis("off")
    main_ax = ax
    rend = fig.canvas.get_renderer()
    OX = OY = 0  # top left corner of the current block on the sheet
    slot_i = -1

    def slot():
        """Next place in the grid: the block's own axes in slide coordinates (0…SW × 0…BH). Returns y = 0."""
        nonlocal ax, OX, OY, slot_i
        slot_i += 1
        OX, OY = (slot_i % NCOL) * SW, S["HEADER_H"] + (slot_i // NCOL) * BH
        ax = fig.add_axes([OX / W, 1 - (OY + BH) / H, SW / W, BH / H])
        ax.set_xlim(0, SW)
        ax.set_ylim(BH, 0)
        ax.axis("off")
        return 0

    def t(x, y, s, px, w=400, c=S["TXT"], ha="left", va="center", **kw):
        return ax.text(x, y, s, fontsize=px * k_pt, fontweight=w, color=c, ha=ha, va=va, **kw)

    def width(artist):
        return artist.get_window_extent(renderer=rend).width * W / fig.bbox.width

    def pill(x, y, s, px=28, kind=None):
        bg, c = {True: (S["PILL_GREEN"], S["GREEN"]), False: (S["PILL_RED"], S["RED"]), None: (S["PILL"], S["TXT"])}[kind]
        tt_ = t(x + 24, y, s, px, 700, c, zorder=3)
        h = px * 1.25 + 26
        ax.add_patch(FancyBboxPatch((x, y - h / 2), width(tt_) + 48, h, boxstyle=f"round,pad=0,rounding_size={h / 2}", fc=bg, ec="none", zorder=2))

    def verdict_pill(x, y, blk):
        if blk["verdict"] and blk["ok"] is not None:
            pill(x, y, tx("verdict_prefix") + blk["verdict"], 28, blk["ok"])

    def chart(x, y, w, h):
        x, y = x + OX, y + OY  # block coordinates → sheet coordinates
        a = fig.add_axes([x / W, 1 - (y + h) / H, w / W, h / H])
        a.set_facecolor(S["BG"])
        for sp in a.spines.values():
            sp.set_visible(False)
        a.tick_params(colors=S["GREY"], labelsize=20 * k_pt, length=0, pad=10)
        a.grid(axis="y", color=S["LINE"], lw=1.2)
        a.set_axisbelow(True)
        return a

    def ybox():
        return dict(boxstyle="round,pad=0.3", fc=S["BG"], ec="none", alpha=0.9)

    def trend(a, xs, ys, say, px=22):
        if len(xs) >= 3:
            k, c0 = np.polyfit(np.arange(len(xs)), ys, 1)
            yl = c0 + k * np.arange(len(xs))
            a.plot(xs, yl, color=S["TXT"], lw=2, ls=(0, (5, 4)), alpha=0.85, zorder=3)
            a.annotate(tx("trend").rstrip() + "\n" + say(k), (xs[-1] + 0.45, yl[-1]), xytext=(12, 0), textcoords="offset points", color=S["TXT"],
                       fontsize=px * k_pt, fontweight=700, ha="left", va="center", annotation_clip=False)

    def money_axis(v, _):
        if B["mode"] == "percent":
            return nf(v, 0) + "%"
        if abs(v) >= 1e6:
            return nf(v / 1e6, 1 if abs(v) < 1e7 else 0) + LG.num["million"]
        return nf(v / 1e3, 0) + LG.num["thousand"] if abs(v) >= 1e3 else nf(v, 0)

    def date_h(s):
        d = pd.Timestamp(s)
        return f"{LG.mon(d.month)} {d.day}, {d.year}" if LG.code == "en" else f"{d.day} {LG.mon(d.month, gen=True)} {d.year}"

    def block(y, key, cond):
        """Block frame: question title, grey line of conditions, section caption, divider. Returns the top and bottom of the picture."""
        blk = K.get(key)
        q = blk["q"] if blk else tx("equity_q")
        t(M, y + 95, q, 56, 700)
        t(M, y + 158, cond, 26, 400, S["GREY"])
        n, name = sec_of[key]
        t(M, y + BH - 45, f"{n:02d}", 26, 800, S["BLUE"])
        t(M + 46, y + BH - 45, name, 22, 600, S["TXT"])
        ax.plot([0, SW], [y + BH - 4, y + BH - 4], color=S["LINE"], lw=3)
        if blk:
            verdict_pill(M, y + BH - 125, blk)
        return y + 220, y + BH - 190

    def hbars(top, bottom, rows, ref=None):
        """Rows "caption on the left — rounded bar — large number at the end". rows: (caption, subline, value, text, colour)."""
        x0, xmax = 420, 1420
        vals = [r[2] for r in rows]
        lo, hi = min(0.0, min(vals)), max(0.0, max(vals))
        span = (hi - lo) or 1.0
        z = x0 + (xmax - x0) * (0 - lo) / span
        step = (bottom - top) / len(rows)
        for i, (lab, sub, v, vt, c) in enumerate(rows):
            yc = top + step * (i + 0.5)
            t(M, yc - (14 if sub else 0), lab, 38, 800, c if c in (S["BLUE"], S["RED"], S["GREEN"]) else S["TXT"])
            if sub:
                t(M, yc + 28, sub, 22, 400, S["GREY"])
            L = (xmax - x0) * abs(v) / span
            xs = z if v >= 0 else z - L
            ax.add_patch(FancyBboxPatch((xs, yc - 24), max(L, 30), 48, boxstyle="round,pad=0,rounding_size=24", fc=c, ec="none", zorder=2))
            t((xs + max(L, 30) + 24) if v >= 0 else z + 24, yc, vt, 42, 800, c, zorder=4,
              bbox=dict(boxstyle="square,pad=0.15", fc=S["BG"], ec="none"))
        if ref is not None:
            xr = z + (xmax - x0) * ref[0] / span
            ax.plot([xr, xr], [top - 10, bottom + 10], color=S["GREY"], lw=2, ls=(0, (4, 4)), zorder=0)
            t(xr, top - 26, ref[1], 20, 600, S["GREY"], ha="center")

    def vbars(a, labels, vals, cols, value_txt=None, every=1, label_ix=None):
        xs = np.arange(len(vals))
        a.bar(xs, vals, color=cols, width=0.7)
        a.axhline(0, color=S["GREY"], lw=1.2)
        ix = range(len(vals)) if label_ix is None else label_ix
        if value_txt:
            for i in ix:
                v = vals[i]
                a.annotate(value_txt(v), (xs[i], v), xytext=(0, 8 if v >= 0 else -8), textcoords="offset points", color=cols[i],
                           fontsize=22 * k_pt, fontweight=800, ha="center", va="bottom" if v >= 0 else "top", annotation_clip=False, zorder=5)
        tk = list(range(0, len(vals), every))
        a.set_xticks(tk)
        a.set_xticklabels([labels[i] for i in tk])
        lo, hi = min(0, min(vals)), max(0, max(vals))
        a.set_ylim(lo - 0.18 * (hi - lo), hi + 0.22 * (hi - lo))
        return xs

    def sgn_col(v):
        return S["GREEN"] if v > 0 else S["RED"] if v < 0 else S["GREY"]

    # ── header
    y = 0
    t(M, 110, title, 64, 700)
    t(M, 175, tx("sub_title"), 28, 400, S["GREY"])
    yrs = B["years"]
    cu = B["user_cost"]
    rows = [(tx("h_period"), f"{date_h(B['first'])} — {date_h(B['last'])} · " + (LG.pl(round(yrs), "year") if yrs >= 1 else tx("h_months", m=nf(yrs * 12, 0)))),
            (tx("h_trades"), nf(B["trades"], 0)),
            (tx("h_capital"), money(B["capital"]) if comp else tx("h_cap_money") if B["mode"] == "money" else tx("h_cap_percent")),
            (tx("h_fee"), tx("h_fee_val", c=Sy.cost(cu)) if cu else tx("h_fee_none")),
            (tx("h_risk"), risk_txt(B))]
    for i, (k, v) in enumerate(rows):
        yy = 300 + i * 92
        ax.plot([M, 1300], [yy + 52, yy + 52], color=S["LINE"], lw=2)
        t(M, yy, k, 30, 400, S["GREY"])
        t(460, yy, v, 34, 600)
    start = B["capital"] if comp else 0.0
    head = (tx("head_fee", cap=money(B["capital"]), tot=money(B["total"])) if comp and (V["has_extra"] or B["costs_total"] > 0)
            else (tx("head_total", cap=money(B["capital"]), tot=money(B["total"])) if comp else tx("head_sum", t=Sy.total(B["total"]))))
    pill(M, 790, head, 30, B["total"] > start)
    # channel on the right: logo and name, Telegram and YouTube under them
    xr = W - M - 6
    nm = t(xr, 195, S["SIGNATURE"], 115, 800, S["TXT"], ha="right", va="baseline")
    lg = plt.imread(str(asset_file(assets, S["LOGO"], "logo")))
    a_ = np.nonzero(lg[..., 3] > 0)
    lg = lg[a_[0].min():a_[0].max() + 1, a_[1].min():a_[1].max() + 1]  # without transparent margins
    lh = 100
    lx1 = xr - width(nm) - 50
    ax.imshow(lg, extent=(lx1 - lh * lg.shape[1] / lg.shape[0], lx1, 195, 195 - lh), aspect="auto", interpolation="antialiased", zorder=3)
    ax.set_xlim(0, W)
    ax.set_ylim(H, 0)
    t(xr, 272, f"Telegram {S['CHANNEL']}", 46.5, 600, S["GREY"], ha="right", va="baseline")
    t(xr, 342, "YouTube " + " · ".join(h for h, _ in S["YOUTUBE"]), 46.5, 600, S["GREY"], ha="right", va="baseline")
    ax.plot([0, W], [S["HEADER_H"] - 4, S["HEADER_H"] - 4], color=S["LINE"], lw=3)
    y = S["HEADER_H"]

    period = f"{B['first'][:4]} – {B['last'][:4]}"
    cap_s = tx("on_start", m=money(B["capital"])) if comp else ""
    cost_s = tx("with_fee") if cu else tx("no_fee")

    # ── 1. is there an edge
    blk = K["edge"]
    lo_, mid, hi_ = blk["spread"]
    cond = " · ".join(x for x in [tx("your_trades"), cost_s, (tx("c_edge_r", r=unit_txt(R, B["edge_net"]["mean"])) if B["unit"] == "R" else "")] if x)
    y = slot()
    top, bot = block(y, "edge", cond)
    vc = S["GREEN"] if blk["ok"] else S["RED"]
    t(M, top + 110, blk["big"], 150, 800, vc)
    t(M, top + 215, blk["big_sub"], 26, 400, S["GREY"])
    t(980, top + 110, Sy.trade_short(V["trade"]["gross"]), 90, 800, S["TXT"])
    t(980, top + 215, tx("avg_no_fee"), 26, 400, S["GREY"])
    # bar of the average trade range
    sx0, sx1, sy = 200, 1600, top + 390
    lo_v, hi_v = min(lo_, 0), max(hi_, 0)
    pad = 0.08 * (hi_v - lo_v)
    X = lambda v: sx0 + (sx1 - sx0) * (v - lo_v + pad) / (hi_v - lo_v + 2 * pad)
    t(M, sy - 95, tx("spread_label"), 24, 600, S["GREY"])
    ax.add_patch(FancyBboxPatch((X(lo_), sy - 20), X(hi_) - X(lo_), 40, boxstyle="round,pad=0,rounding_size=20", fc=S["BAND"], ec="none"))
    ax.plot([X(0), X(0)], [sy - 45, sy + 45], color=S["TXT"], lw=3)
    t(X(0), sy - 62, tx("zero"), 22, 600, S["GREY"], ha="center")
    ax.plot([X(mid), X(mid)], [sy - 32, sy + 32], color=vc, lw=7, solid_capstyle="round")
    t(X(mid), sy - 62, tx("on_avg", v=Sy.trade_short(mid)), 26, 800, vc, ha="center")
    t(X(lo_), sy + 62, Sy.trade_short(lo_), 30, 800, S["TXT"], ha="center")
    t(X(hi_), sy + 62, Sy.trade_short(hi_), 30, 800, S["TXT"], ha="center")

    # ── account curve
    y = slot()
    top, bot = block(y, "equity", " · ".join(x for x in [tx("your_trades"), period, cap_s] if x))
    a = chart(170, top, 1330, bot - top + 40)
    tt = pd.to_datetime(V["t"])
    ef = np.array(V["file"])
    if comp:
        a.set_yscale("log")
        a.yaxis.set_minor_formatter(mticker.NullFormatter())
        a.axhline(B["capital"], color=S["GREY"], lw=1.2)
    a.yaxis.set_major_formatter(mticker.FuncFormatter(money_axis))
    d = (tt - tt[0]).days.values.astype(float)
    if comp:
        kk, c0 = np.polyfit(d, np.log(ef), 1)
        tl = np.exp(c0 + kk * d)
        tsay = nf((np.exp(kk * C["checks"]["DAYS_PER_YEAR"]) - 1) * 100, 0, True) + "%" + tx("per_year")
    else:
        kk, c0 = np.polyfit(d, ef, 1)
        tl = c0 + kk * d
        tsay = (money(kk * C["checks"]["DAYS_PER_YEAR"], True) if B["mode"] == "money" else nf(kk * C["checks"]["DAYS_PER_YEAR"], 1, True) + "%") + tx("per_year")
    nt = pd.to_datetime(V["no_top"]["t"])
    a.plot(nt, V["no_top"]["v"], color=S["RED"], lw=2.2)
    if V["has_extra"]:
        a.plot(tt, V["net"], color=S["GREY"], lw=2.2)
    a.plot(tt, ef, color=S["BLUE"], lw=3.4)
    a.plot(tt, tl, color=S["TXT"], lw=2, ls=(0, (5, 4)), alpha=0.85)
    a.annotate(tx("trend") + tsay, (tt[-1], tl[-1]), xytext=(-6, 18), textcoords="offset points", color=S["TXT"], fontsize=22 * k_pt,
               fontweight=700, ha="right", va="bottom", annotation_clip=False, bbox=ybox())
    a.xaxis.set_major_locator(mdates.YearLocator(base=max(1, math.ceil(yrs / 8))))
    a.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ends = [(ef[-1], Sy.total(ef[-1]), tx("end_file"), S["BLUE"]),
            (V["no_top"]["v"][-1], Sy.total(V["no_top"]["v"][-1]), tx("end_no_top", s=nf(V['no_top']['share'] * 100, 0)), S["RED"])]
    if V["has_extra"]:
        ends.append((V["net"][-1], Sy.total(V["net"][-1]), tx("with_fee"), S["GREY"]))
    fig.canvas.draw()
    pos = []
    for v, vt, lab, c in ends:  # captions at line ends; they do not overlap each other
        yd = a.transData.transform((mdates.date2num(tt[-1]), max(v, 1e-9) if comp else v))[1]
        pos.append([H - yd * H / fig.bbox.height - OY, vt, lab, c])
    pos.sort(key=lambda r: r[0])
    for i in range(1, len(pos)):
        pos[i][0] = max(pos[i][0], pos[i - 1][0] + 95)
    for yy, vt, lab, c in pos:
        t(1530, yy - 14, vt, 38, 800, c)
        t(1530, yy + 26, lab, 22, 400, S["GREY"])

    # ── 2. best trades
    v1, v5 = T["variants"][0], T["variants"][-1]
    y = slot()
    top, bot = block(y, "top", " · ".join(x for x in [tx("your_trades"), cost_s, (tx("c_hold", hold=LG.pl(T['hold_all_plus'], 'trade'), n=nf(B['trades'], 0))
                                                                               if T["hold_all_plus"] else "")] if x))
    rows = [(tx("row_all"), "", B["total"], Sy.total(B["total"]), S["BLUE"])]
    for v in (v1, v5):
        c = S["GREEN"] if v["total"] > start else S["RED"]
        rows.append((tx("row_no_top", s=nf(v['share'] * 100, 0)), tx("row_removed", n=LG.pl(v['removed'], 'trade')), v["total"], Sy.total(v["total"]), c))
    hbars(top + 40, bot, rows, (start, tx("on_start", m=money(start))) if comp else None)

    # ── costs
    Cc = R["costs"]
    y = slot()
    top, bot = block(y, "costs", " · ".join(x for x in [tx("your_trades"), period, cap_s, tx("c_both_sides"),
                                                         (tx("c_be", c=Sy.cost(Cc['breakeven_cost'])) if Cc.get("available") and Cc["breakeven_cost"] > 0 else "")] if x))
    if Cc["available"]:
        rows = []
        for r in Cc["rows"]:
            if Cc["user_cost"] > 0:
                sub = tx("sub_no_cost") if r["mult"] == 0 else (tx("sub_your_fee") if r["mult"] == 1 else f"× {nf(r['mult'], 0)}")
            else:
                sub = tx("sub_no_cost") if r["cost"] == 0 else ""
            main = Cc["user_cost"] > 0 and r["mult"] == 1
            c = S["BLUE"] if main else (S["GREEN"] if r["mult"] == 0 else (S["GREY"] if r["total"] > start else S["RED"]))
            num_ = nf(r["cost"], 3).rstrip("0").rstrip(LG.num["decimal"]) if r["cost"] else "0"
            lab = num_ + (" ¢" if Cc["cost_unit"] == "cents_per_share" else "%")
            rows.append((lab, sub, r["total"], Sy.total(r["total"]), c))
        hbars(top + 40, bot, rows)
    else:
        t(M, top + 150, tx("cost_why"), 30, 600, S["GREY"])

    # ── share of winners
    blk = K["winrate"]
    wr = B["winrate"] * 100
    y = slot()
    top, bot = block(y, "winrate", tx("c_win", be=nf(B['breakeven_winrate'] * 100, 0)))
    n_win = int(round(wr))
    gx, gy, st = M + 20, top + 30, 44
    for i in range(100):
        r_, c_ = divmod(i, 10)
        ax.add_patch(Circle((gx + c_ * st + 18, gy + r_ * st + 18), 16, color=S["GREEN"] if i < n_win else S["LINE"], lw=0))
    t(gx + 10 * st + 50, gy + 2.5 * st, tx("of_100", n=n_win), 72, 800, S["GREEN"])
    t(gx + 10 * st + 50, gy + 2.5 * st + 70, tx("close_plus"), 26, 400, S["GREY"])
    tr = V["trade"]
    t(1180, gy + 1.5 * st, Sy.trade_short(tr["win"]), 72, 800, S["GREEN"])
    t(1180, gy + 1.5 * st + 66, tx("avg_win"), 26, 400, S["GREY"])
    t(1180, gy + 6 * st, Sy.trade_short(tr["loss"]), 72, 800, S["RED"])
    t(1180, gy + 6 * st + 66, tx("avg_loss"), 26, 400, S["GREY"])
    rare = wr < 50 and B["payoff"] > 1
    t(gx + 10 * st + 50, gy + 6 * st, tx("rare_big") if rare else tx("often_small"), 30, 700, S["TXT"])

    # ── big wins
    bg = V["big5"]
    y = slot()
    top, bot = block(y, "big", tx("c_big", s=nf(bg['share'] * 100, 0), n=nf(bg['n'], 0)))
    a = chart(170, top + 30, 1380, bot - top - 90)
    xs = vbars(a, [str(v) for v in bg["years"]], bg["count"], [S["BLUE"]] * len(bg["count"]), lambda v: nf(v, 0), 1 if len(bg["years"]) <= 14 else 2)
    full = [e for e, pt in zip(bg["even"], bg["partial"]) if not pt] or bg["even"]
    for xi, e, pt in zip(xs, bg["even"], bg["partial"]):
        a.plot([xi - 0.45, xi + 0.45], [e, e], color=S["TXT"], lw=2.4, ls=(0, (4, 3)), alpha=0.9, zorder=3)
        if pt:  # partial year — the expectation is lower, the caption is right above the bar
            a.annotate(tx("partial_year", pt=partial_label(pt)), (xi, max(e, bg["count"][int(xi)])), xytext=(0, 34), textcoords="offset points",
                       color=S["GREY"], fontsize=18 * k_pt, fontweight=600, ha="center", va="bottom", annotation_clip=False)
    a.annotate(tx("even_note", n=nf(np.mean(full), 0)), (xs[-1] + 0.5, full[-1]), xytext=(12, 0), textcoords="offset points",
               color=S["TXT"], fontsize=22 * k_pt, fontweight=700, ha="left", va="center", annotation_clip=False)
    a.yaxis.set_major_locator(mticker.MaxNLocator(4, integer=True))

    # ── years
    Y = R["years"]
    y = slot()
    top, bot = block(y, "years", " · ".join(x for x in [tx("c_years"), cost_s, cap_s] if x))
    a = chart(170, top + 30, 1380, bot - top - 90)
    yv = [r["result"] for r in Y["rows"]]
    xs = vbars(a, [str(r["year"]) for r in Y["rows"]], yv, [sgn_col(v) for v in yv], Sy.gain_short, 1 if len(yv) <= 14 else 2)
    a.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: (nf(v, 0) + "%") if B["mode"] != "money" else money_axis(v, _)))
    trend(a, xs, np.array(yv), lambda k: (nf(k, dp(k), True) + "%" + tx("per_year")) if B["mode"] != "money" else money(k, True) + tx("per_year"))

    # ── quarters / months
    Q = R["quarters"]
    qword = "quarter" if Q["freq"] == "Q" else "month"
    y = slot()
    top, bot = block(y, "quarters", tx("c_quarters", minus=LG.pl(Q['minus'], qword), total=Q['total'], label=plabel(Q['worst']), v=Sy.gain_short(Q['worst_value'])))
    a = chart(170, top + 30, 1380, bot - top - 90)
    qv = Q["values"]
    first = [i for i, s in enumerate(Q["labels"]) if i == 0 or s[:4] != Q["labels"][i - 1][:4]]
    first = first[::max(1, math.ceil(len(first) / 10))]
    iw = int(np.argmin(qv))
    xs = vbars(a, [s[:4] for s in Q["labels"]], qv, [sgn_col(v) for v in qv], Sy.gain_short, label_ix=[iw, int(np.argmax(qv))])
    a.set_xticks(first)
    a.set_xticklabels([Q["labels"][i][:4] for i in first])
    a.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: (nf(v, 0) + "%") if B["mode"] != "money" else money_axis(v, _)))
    per_q = tx("per_quarter") if Q["freq"] == "Q" else tx("per_month")
    trend(a, xs, np.array(qv), lambda k: (nf(k, dp(k), True) + "%" + per_q) if B["mode"] != "money" else money(k, True) + per_q)

    # ── start later
    Lr = R["later"]
    pts = V["later_points"]
    y = slot()
    top, bot = block(y, "later", " · ".join(x for x in [tx("c_later"), cost_s, (tx("c_later_no_first", g=Sy.gain_short(Lr['gain'])) if Lr["available"] else "")] if x))
    rows = []
    for i, p in enumerate(pts):
        lab = tx("from_lab", lab=p["start"][:4] if (p["start"][5:7] == "01" or i == 0) else plabel(p["start"][:7]))
        fin = B["capital"] * (1 + p["gain"] / 100) if comp else p["gain"]
        rows.append((lab, "", fin, (money(fin) + f"  ({Sy.gain_short(p['gain'])})") if comp else Sy.gain_short(p["gain"]),
                     S["GREEN"] if p["gain"] > 0 else S["RED"]))
    hbars(top + 40, bot, rows, (start, tx("on_start", m=money(start))) if comp else None)

    # ── is it weakening
    bn = V["before_now"]
    y = slot()
    top, bot = block(y, "decay", tx("c_decay", b=Sy.trade_short(bn['before']), now_label=now_label(V), n=Sy.trade_short(bn['now']))
                     + (tx("c_decay_cap", cap=money(B['capital'])) if comp else ""))
    a = chart(170, top + 30, 1380, bot - top - 90)
    yt = V["year_trade"]
    vals = [r["v"] for r in yt]
    xs = vbars(a, [str(r["year"]) for r in yt], vals, [sgn_col(v) for v in vals], lambda v: Sy.trade_short(v), 1 if len(vals) <= 14 else 2)
    a.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: (("−" if v < 0 else "") + LG.num["money"].format(n=nf(abs(v), 0)))
                                                    if B["mode"] != "percent" else nf(v, 2) + "%"))
    trend(a, xs, np.array(vals), lambda k: Sy.trade_short(k) + tx("per_year"))

    # ── drawdown
    F = R["fan"]
    um = F.get("under_median_all_months")
    y = slot()
    top, bot = block(y, "dd", " · ".join(x for x in [tx("c_dd"), f"{nf(F['paths'], 0)} {LG.form(F['paths'], 'variant')}",
                                                     (tx("c_dd_rec", um=LG.pl(round(um), 'month')) if um else "")] if x))
    good, med, bad, real = F["max_dd_good"], F["max_dd_median"], F["max_dd_p95"], F["real"]["max_dd"]
    sx0, sx1, sy = 200, 1700, top + 240
    lo_v = min(bad, real) * 1.12
    X = lambda v: sx1 - (sx1 - sx0) * (v / lo_v)  # 0 on the right, deeper — further left
    ax.add_patch(FancyBboxPatch((X(bad), sy - 22), X(good) - X(bad), 44, boxstyle="round,pad=0,rounding_size=22", fc=S["BAND"], ec="none"))
    ax.plot([X(0), X(0)], [sy - 40, sy + 40], color=S["GREY"], lw=2)
    t(X(0), sy + 70, "0%", 22, 600, S["GREY"], ha="center")
    marks = [(bad, tx("dd_bad"), S["RED"], -1), (med, tx("dd_med"), S["TXT"], -1), (good, tx("dd_good"), S["GREY"], -1),
             (real, tx("dd_real"), S["BLUE"], 1)]
    for v, lab, c, side in marks:
        ax.plot([X(v), X(v)], [sy - 34, sy + 34], color=c, lw=6, solid_capstyle="round")
        if side < 0:
            t(X(v), sy - 105, Sy.dd(v), 40, 800, c, ha="center")
            t(X(v), sy - 62, lab, 22, 600, S["GREY"], ha="center")
        else:
            t(X(v), sy + 75, Sy.dd(v), 40, 800, c, ha="center")
            t(X(v), sy + 118, lab, 22, 600, S["GREY"], ha="center")

    # ── how much to put on a trade: ladder "risk per trade → drawdown in a bad case"
    Z = R["size"]
    y = slot()
    top, bot = block(y, "size", tx("c_size") if Z["available"] else tx("c_size_na"))
    if Z["available"]:
        rows = [(tx("pct_of_account", p=pct_txt(r["risk_pct"]).rstrip("%")), None, r["dd_bad"], Sy.dd(r["dd_bad"]), S["GREY"]) for r in Z["rows"]]
        rows.append((tx("pct_of_account", p=pct_txt(Z["now_pct"]).rstrip("%")), tx("size_now_sub"), Z["dd_now"], Sy.dd(Z["dd_now"]), S["BLUE"]))
        hbars(top + 20, bot + 100, rows)

    # ── signature
    ax = main_ax
    y = S["HEADER_H"] + BH * math.ceil(len(order) / NCOL)
    for c in range(1, NCOL):  # vertical column dividers
        ax.plot([c * SW, c * SW], [S["HEADER_H"], y], color=S["LINE"], lw=3)
    t(M, y + 110, tx("disclaimer"), 26, 400, S["GREY"])
    t(W - M, y + 95, S["SIGNATURE"], 40, 800, S["GREY"], ha="right")
    t(W - M, y + 150, S["CHANNEL"], 24, 600, S["GREY"], ha="right")
    fig.savefig(out_png, facecolor=S["BG"])
    if out_pdf:
        fig.savefig(out_pdf, facecolor=S["BG"], metadata={"CreationDate": None})  # no date or time zone inside the file
    plt.close(fig)


def make_title(P):
    """Title: "Strategy check" in the caption language; the name — only if the person named it themselves (NAME)."""
    name = P.get("NAME")
    if not name and P.get("TITLE") and ":" in str(P["TITLE"]):
        name = str(P["TITLE"]).split(":", 1)[1].strip()
    return LG.t("title_named", name=name) if name else LG.t("title")


def cmd_run(a):
    assets = Path(a.assets) if a.assets else default_assets()
    C = load_config(assets)
    P = json.loads(Path(a.params).read_text(encoding="utf-8"))
    need = ["CAPITAL", "PNL_INCLUDES_FEE", "EXTRA_COST_PCT_SIDE", "EXTRA_COST_PER_UNIT_SIDE", "COST_UNIT"]
    miss = [k for k in need if k not in P]
    if miss:
        sys.exit(f"Missing fields in the parameters: {miss} (value null — \"not set\")")
    text_lang = load_lang(assets, a.lang, a.strings)
    sheet_code = a.sheet_lang or ("ru" if text_lang.code == "ru" else "en")
    sheet_lang = text_lang if sheet_code == text_lang.code and not a.strings else load_lang(assets, sheet_code)
    df = pd.read_csv(a.trades)
    R = run_all(df, P, C)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "results.json").write_text(json.dumps({**{k: v for k, v in R.items() if k != "viz"}, "trade_money": R["viz"]["trade"]}, ensure_ascii=False, indent=1,
                                                 default=lambda o: float(o) if isinstance(o, (np.floating, np.integer)) else str(o)), encoding="utf-8")
    # summary sheet: Russian if the person writes in Russian, otherwise English
    set_lang(sheet_lang)
    report(R, out / "report.png", out / "report.pdf", C, assets, make_title(P))
    # chat and report.md — in the person's language; report.md charts (Mermaid) — with captions in the same language
    set_lang(text_lang)
    md = summary_md(R, C)
    (out / "summary.md").write_text(md, encoding="utf-8")
    (out / "report.md").write_text(report_md(R, C, make_title(P)), encoding="utf-8")
    print(md)
    print(f"\nfiles: {out / 'report.md'}, {out / 'report.pdf'}, {out / 'report.png'}, {out / 'results.json'} (report.md — one file, Mermaid charts inside)")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = ap.add_subparsers(dest="cmd", required=True)
    p = sp.add_parser("inspect")
    p.add_argument("file")
    p.set_defaults(fn=cmd_inspect)
    p = sp.add_parser("normalize")
    p.add_argument("file")
    p.add_argument("--map", required=True)
    p.add_argument("--out", required=True)
    p.set_defaults(fn=cmd_normalize)
    p = sp.add_parser("run")
    p.add_argument("trades")
    p.add_argument("--params", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--assets")
    p.add_argument("--lang", default="en", help="language of chat and report.md: ru | en (built in)")
    p.add_argument("--strings", help="captions file in another language (translation of the en block of assets/strings.json)")
    p.add_argument("--sheet-lang", choices=["ru", "en"], help="language of the PNG/PDF sheet; by default ru if the text is in Russian, otherwise en")
    p.set_defaults(fn=cmd_run)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
