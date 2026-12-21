---
name: edge-or-luck
description: Strategy check of a trader's list of trades (export from a strategy tester, exchange, terminal, broker, or the trader's own table) — average trade, without the best trades, costs, years, quarters, drawdowns, risk. Gives report.pdf (one-page summary) and report.md (full report, charts inside the text) and a short conclusion in chat — in the user's language.
---

# Edge or Luck

A free tool of the FIAT LVX channel (@fiatlvxtrading). A trader gives a list of their trades — the skill runs checks that the TradingView tester does not have and returns a one-page summary sheet `report.pdf`, the main report `report.md` (all checks as tables and words, with charts) and a short conclusion in chat.

**The skill checks, it does not promise.** No "the strategy is good / bad", "it will make money", return forecasts, advice to buy or sell. Only what happened on these trades.

## When to run

The user sent or described a list of trades (a file, an export, a table as text) and wants to know whether the result holds up.

## What is needed

- `scripts/strategy_check.py` — everything in one file: `inspect`, `normalize`, `run`.
- `assets/config.json` — method numbers and styling; `assets/strings.json` — captions in Russian and English; `assets/fonts/` — Onest 400/600/700/800 (OFL license, `fonts/OFL.txt`); `assets/mark_cut.png` — the channel logo.
- Python with `pandas`, `numpy`, `matplotlib` (and `Pillow`, it comes with matplotlib); for XLSX — `openpyxl`. If something is missing — `pip install`.

## Language

- Reply in chat and write `report.md` in the user's language. **Do not ask.**
- The language is not clear (only a file, no text) — English.
- Russian and English are built in: `--lang ru` / `--lang en`.
- Another language: translate the `en` block of `assets/strings.json` (values only; do not touch keys, `{fields}`, `\n`; `num` — separators and money format as usual in the language; `plural_rule` and the `plural` forms — by the rule of the language, see `_about`), save it as `strings_xx.json` and pass `--strings strings_xx.json`.
- The PNG/PDF sheet is in Russian if the user writes in Russian, otherwise in English. The script does this itself: `--lang ru` — Russian sheet, any other language — English sheet.

## Workflow

### 1. File

- The file is the path to the uploaded file. A table as text in chat — save it as is to `.md` (a table with `|`), `.csv` or `.txt` and work with the file.
- Run: `python scripts/strategy_check.py inspect <file>`. The script reads CSV / TXT (any delimiter, UTF-8, UTF-16, Windows-1251), XLSX (all sheets), HTML reports (each table), markdown tables and space-aligned columns by itself. It shows: the header row (the title and account data above the table are skipped), sections inside the sheet, columns, first and last rows, a guess by names, the decimal separator, the day/month order in dates, the strategy settings (Properties sheet).

### 2. Columns — by meaning

Identify them by names **and values** (the guess from `inspect` is only a hint). Names can be in any language ("Цена входа", "Entry Price", "Open price", "Price" + a separate direction column). The list of sources is not fixed in advance.

| Field | What it is | Required |
|---|---|---|
| `entry_time`, `exit_time` | entry and exit time; date and time in separate columns — as a list `["date", "time"]` | exit — yes |
| `side` | direction: long / short, buy / sell, лонг / шорт, покупка / продажа | yes, if there are prices |
| `entry_price`, `exit_price` | entry and exit prices | needed for % and costs |
| `qty` | size (shares, contracts, coins, lots), not an amount of money | no |
| `pnl` | trade profit in money | no, if there are prices and size |
| `fee` | trade commission in money; in several columns (broker + exchange commission, commission + swap) — as a list, they are added up | no |
| `stop` | stop price | no; present for all trades → 1R = loss at the stop; missing for at least one — ask about risk (step 4) |

Three table types (`layout`):

- `one_row` — one row = one trade.
- `tv_two_rows` — the strategy tester's list of trades: two rows per trade (entry / exit) with a shared number. Fields: `trade_id`, `type`, `time`, `signal` (if present — open trades are dropped), `price`, `qty`, `pnl`.
- `fills` — execution history (exchange, terminal, broker statement): each row is a buy or a sell. Fields: `time`, `side`, `price`, `qty`, `fee`, `symbol`. A trade = from opening a position to returning to zero; a reversal is split into two trades; a position still open at the end is not taken. "Open long / Close short" and the like are understood as a buy or a sell. A "newest first" export is reversed automatically.

What else can be set in `map.json`:

- `"sheet"` — the XLSX sheet or HTML table (`table3`), if not the first one is needed;
- `"header"` — the header row number from `inspect` (or a list of rows, if the header takes two rows); `"rows": [first, last]` — if the sheet has several sections and the needed one is not the first (otherwise data runs until the first empty row or section row);
- `"decimal": ","` or `"."` — if `inspect` guessed wrong; `"dayfirst": true / false` — if the order in dates cannot be determined (by default — from the dates themselves);
- `"side_is_closing": true` — the direction column holds the side of the **closing** order (Sell closes a long);
- `"qty_multiplier"` — how many units are in a lot or contract. If profit, prices and size are all present, the script checks them against each other itself and, if the size is in lots, says so and recalculates;
- `"fixed_side": "long"` — if there is no direction column and all trades are in one direction (only from the user's words);
- `"fee_model"` — see step 3.

**If a column cannot be understood unambiguously — ask the user** (for example, whether "Profit" is in money or in %, whether "Amount" is coins or dollars, whether "Price" is the entry or the average, whether the commission is in a coin rather than in money). Do not guess.

Write `map.json` and run:

```
python scripts/strategy_check.py normalize <file> --map map.json --out trades.csv
```

```json
{"layout": "one_row", "sheet": null, "header": null, "dayfirst": null,
 "columns": {"entry_time": "Open time", "exit_time": "Close time", "side": "Side",
             "entry_price": "Entry", "exit_price": "Exit", "qty": "Size", "pnl": "PnL", "fee": ["Commission", "Swap"], "stop": null}}
```

Check the `normalize` output: number of trades, period, first rows, empty columns, messages (how many rows were dropped and why, lots). The number of trades does not match what the user expects — sort it out before the calculation.

### 3. Commission

- **Present in the trades** (a commission column, not zeros) — take it. Find out whether it is already subtracted from profit: by the name ("Net P&L", "Closed P&L", "Realized PnL after commission") or by checking `pnl` against prices × size. Not clear — ask. Subtracted → `PNL_INCLUDES_FEE: true`.
- **Strategy tester (TradingView)** — profit in the list of trades is already net of the commission from the strategy settings. XLSX: the commission is on the Properties sheet (`inspect` prints it). CSV: the file has no settings — ask what commission is set in the strategy settings. Write `"fee_model": {"type": "percent" | "per_unit" | "per_order", "value": ...}` to `map.json` (percent — % of the amount per side; per_unit — money per contract per side; per_order — money per order) and `PNL_INCLUDES_FEE: true`. Commission in the settings is 0 — `fee_model` is not needed, `PNL_INCLUDES_FEE: false`. The tester's slippage is already in the execution prices.
- **None or 0** — ask **two separate questions**: the commission, and the slippage, each **in market units** (per entry; the exit is counted the same way). Slippage not known or skipped — 0. Write their sum:
  - stocks, futures, contracts — money per share / contract (for example, commission $0.0005 and slippage 0 → 0.0005) → `EXTRA_COST_PER_UNIT_SIDE`, `COST_UNIT: "cents_per_share"`;
  - crypto and anything where the exchange commission is in % — % of the trade amount → `EXTRA_COST_PCT_SIDE`, `COST_UNIT: "pct"`.
  The market is clear from the file (ticker, pair, size in shares or coins) — do not ask; not clear — ask. The user says "no costs" — 0.
- `COST_UNIT` is always set: the report shows the commission in it ("0.05 ¢ per share", "0.05% of trade value").

### 4. Questions to the user — in one message

- **Starting capital.** Known → `CAPITAL` (trades are converted to % of the account and compounded). Not known → `null` (trade profits are simply added up in money). Do not make anything up.
- Do not ask about an acceptable drawdown: the "How much to put on a trade" block shows a ladder of risks and drawdowns instead.
- Commission — if it is missing (step 3). Slippage — a separate question, in the same message (step 3).
- Unclear columns — if any (step 2).
- **Risk per trade — if at least one trade has no stop** (there is no stop column, or after `normalize` it has empty values). Ask with exactly this text, word for word, as plain text (not a code block). Do not rephrase it, do not add or remove words, do not add your own lines to it (no "choose an option", "name the %" and the like).
  - Russian:
    > В файле нет стопа. Как считать риск в сделке?
    > 1. Фиксированный риск в % от счёта (например, 1%).
    > 2. Стоп в % от цены входа (например, 1%).
  - English:
    > Your file has no stop-loss. How should I size the risk per trade?
    > 1. Fixed risk as a % of the account (e.g. 1%).
    > 2. Stop at a fixed % from entry (e.g. 1%).
  - Another language — a translation of the English text line by line: the same question, the same two numbered options, nothing added.
  Answer 1 → `"RISK_MODE": "account_pct"`, answer 2 → `"RISK_MODE": "entry_pct"`; the named % → `RISK_PCT`. Do not choose the option or the % yourself.
  Option 1 is chosen, but the capital is not named — ask for the starting capital. **Do not calculate without capital.**
  Option 2 is chosen, but the file has no entry prices — say that this option cannot be calculated without entry prices.

### 5. Calculation

`params.json`:

```json
{"CAPITAL": 10000, "PNL_INCLUDES_FEE": false, "EXTRA_COST_PCT_SIDE": 0.05, "EXTRA_COST_PER_UNIT_SIDE": 0,
 "COST_UNIT": "pct", "NAME": null, "RISK_MODE": null, "RISK_PCT": null}
```

`RISK_MODE` and `RISK_PCT` — only if the trades have no stop (step 4); all trades have a stop — `null`. If `RISK_MODE` is set, the stop from the file is not used.
- `account_pct`: 1R = account before the trade × `RISK_PCT`%; needs `CAPITAL`.
- `entry_pct`: 1R = size × entry price × `RISK_PCT`%; needs prices.
Without a stop and without `RISK_MODE` the script does not calculate and asks to ask about risk.

The title is "Strategy check" in the report language. Do not invent a strategy name; if the person named it themselves — `"NAME": "their name"`.

```
python scripts/strategy_check.py run trades.csv --params params.json --out out --lang en
python scripts/strategy_check.py run trades.csv --params params.json --out out --strings strings_es.json   # another language
```

Output (all numbers come from one calculation):

- `out/report.pdf` — the one-page summary sheet, convenient to forward;
- `out/report.md` — **the main report**, one file without pictures: a line with the channel and its links, conditions, all checks as words and tables, and Mermaid charts written in the text (claude.ai and GitHub draw them right in the file) only where a picture shows more than the text — how things go over time;
- `out/summary.md` — a short conclusion for chat;
- `out/report.png` — the same sheet as a picture: give it only if the user asks for the sheet as a picture;
- `out/results.json` — all numbers.


### 6. Reply in chat

- **At the very top of the reply, before any text — two files.** In claude.ai copy them to `/mnt/user-data/outputs/` and show them as files before writing the text, in one call, in this order: `report.md`, then `report.pdf` — claude.ai opens the last file in the preview, and the preview must show the PDF sheet. In Claude Code — the full paths in the first lines: `report.pdf`, then `report.md`.
- Do not give `report.png` — only if the user asks for the sheet as a picture.
- Below the files — a short breakdown in text, following `summary.md`: in each block **question → answer in words and a number in money, % of account, their commission → the verdict line from `summary.md`, word for word (in English "OK" or "Red flag — why", in Russian «Нормально» or «Опасно — почему»)**. The same phrases are in `report.md` and on the sheet.
- R — if the trades have a stop or the user named the risk (step 4), and explain once: "R is how much you risked in a trade". Do not write "bootstrap", "quantile", "95 of 100 paths", "per side", "accounting for randomness", check numbers. In a reply in Russian, also do not write "edge" / «эдж».
- Numbers — only from `summary.md` / `results.json`. Do not add your own assessments and advice.
- The "What drawdown to expect?" block has no verdict: only the numbers. The "How much to put on a trade" block has no verdict either: only the ladder "risk per trade → drawdown in a bad case".
- At the end — "This is a check of past trades…" from `summary.md`. The last line of the reply — the channel line, the last line of `summary.md`, verbatim with the link: FIAT LVX · Telegram [@fiatlvxtrading](https://t.me/fiatlvxtrading). Once, only at the end; not at the top.

## What is calculated (the algorithms are agreed with the channel author)

A trade result is in R. All trades have a stop: 1R = loss at the stop. No stop: 1R comes from the user's answer (step 4): account before the trade × the given % or size × entry price × the given %.

| Check | How |
|---|---|
| Average trade | mean and 95% interval: 2,000 resamples of trades with replacement; before and after costs |
| What it rests on | share of winners, average win and loss, share of winners needed to break even |
| Without the best trades | sort by result, remove the ⌈1%⌉ and ⌈5%⌉ best, recalculate; how many best trades hold the whole profit |
| Increasing costs | no costs, your commission, ×2, ×3 (no costs of their own — a grid in ¢ per share or in %); at what commission the result hits zero |
| By year | year result, trades, share of winners, average trade, drawdown within the year; how many years are positive |
| By quarter | result of each quarter, how many are negative, the worst; history shorter than 2 years — by month |
| Different order of trades | 1,000 paths: blocks of 20 days with trades in random order; the drawdown not exceeded in 95% of paths; time to get out of it |
| Starting a year later | without the first year; result from the start of each month |
| Is it weakening | average trade in the first and second half of the period; rolling 12 months (history of 2 years or more) |
| Big wins | the 10 trades that added the most to the account: in how many quarters (months) and years; on the sheet — the best 5% of trades by year against an even spread |
| How much to put on a trade | a ladder: risk per trade 0.5%, 1%, 2%, 3% of the account and the current risk (to the stop, or the given one without a stop) → the drawdown in a bad case (1 in 20) for each, on the same paths; no verdict; needs capital |

"The best trades" are chosen by result in R. Without a stop, R is set by the user's answer, so "without the best 5%" for the same trades with a stop and with a given risk can differ.

Not done: checks that need market prices (random entries, "always long / short", "buy and hold"). If asked — say that this cannot be calculated from a list of trades alone.

## Report sheet

One sheet of slide blocks in the style of the channel's videos: black background, Onest, blue — the main thing, green — good, red — bad, grey — captions. The header is "Strategy check" and a table of conditions (period, trades, starting account, commission, risk per trade: "stop from the file", "N% of the current account" or "stop N% from the entry price"; the same line is in `report.md` and `summary.md`). Then the blocks: a large question title, a grey line of conditions, one large picture, numbers at the bars and line ends, a conclusion in a "Verdict: …" pill (green — fine, red — danger). Order: is there an edge and how the account grew → what it rests on (best trades, commission, how often it wins, big wins) → is it stable over time (years, quarters, starting later, is it weakening) → what to be ready for (drawdown, how much to put on a trade). Verdict thresholds — `assets/config.json`, the `verdicts` section. On the right of the header — the logo, FIAT LVX, Telegram and YouTube. In `report.md` a block has a Mermaid chart only when the picture shows more than the text and the table: the account curve, the best trades by year, the result by year and by quarter (month), starting later, the average trade by year. Blocks whose answer is a few numbers have no chart. A result that can be above or below zero is one line: blue above zero (or above the starting account), red below, grey — the zero line. Under each chart — what every line and bar means. Captions in the report language. The first line of `report.md` — FIAT LVX · Telegram · YouTube with links.
