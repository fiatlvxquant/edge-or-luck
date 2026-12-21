<p align="right"><b>EN</b> | <a href="README.ru.md">RU</a></p>

A free tool from FIAT LVX · [Telegram @fiatlvxtrading](https://t.me/fiatlvxtrading) · YouTube [@fiatlvx_ru](https://www.youtube.com/@fiatlvx_ru) · [@fiatlvx_trading](https://www.youtube.com/@fiatlvx_trading)

# Edge or Luck

A reality check for your backtest. Feed it your trade list and find out: do you have a real edge, or did you just get lucky?

[![Example report](example/en/preview.png)](example/en/report.png)

Example: 2,724 trades from an opening-range breakout (ORB) strategy on QQQ, 2016–2026. [Full one-page report](example/en/report.png) · full reports: [English](example/en/report.md), [Spanish](example/es/report.md), [Russian](example/ru/report.md).

## Quick start

### Claude Code

1. Install:

```bash
git clone https://github.com/fiatlvxquant/edge-or-luck.git ~/.claude/skills/edge-or-luck
```

2. Open Claude Code in the folder with your trades file and type (use your file name):

```
/edge-or-luck trades.csv
```

---

### Claude in the browser (claude.ai)

1. Download **[edge-or-luck.zip](dist/edge-or-luck.zip)**.
2. In claude.ai: **Plugins → Add → Upload plugin** → choose the zip.
3. In a new chat, attach your trades file and type:

```
check my strategy
```

---

### ChatGPT

1. Download **[edge-or-luck.zip](dist/edge-or-luck.zip)**.
2. **Projects → New project** → project settings → **Instructions** → paste the whole text of [`chatgpt/project_instructions.txt`](chatgpt/project_instructions.txt).
3. In a project chat, attach the zip and your trades file and type:

```
check my strategy
```

Works with exports from TradingView, crypto exchanges, MetaTrader, your broker, or your own spreadsheet. Full installation steps are below.

## What it checks

- **Do you have an edge?** Your average trade and how wide its likely range is.
- **Does it all hinge on a few trades?** What's left after you remove the top 1% and 5%.
- **How much do fees eat into profits?** The fee level where you hit break-even.
- **Steady every year, or a couple of lucky ones?** Results by year and quarter, a later start date, and whether performance is fading.
- **What drawdown to expect and how much to risk per trade,** with the same trades reshuffled.

Each check gives a plain answer, a number, and a verdict: "OK" or "Red flag", with the reason. Drawdown and risk per trade get no verdict: drawdown is shown as numbers, and risk as a ladder of risk per trade → bad-case drawdown. It only looks at past trades. It doesn't promise returns or tell you what to buy.

## Installation

### Claude Code

One command. On macOS or Linux:

```bash
git clone https://github.com/fiatlvxquant/edge-or-luck.git ~/.claude/skills/edge-or-luck
```

On Windows (PowerShell):

```powershell
git clone https://github.com/fiatlvxquant/edge-or-luck.git "$HOME\.claude\skills\edge-or-luck"
```

To install it for one project only, clone into `.claude/skills/edge-or-luck` inside the project folder.

The skill needs Python with `pandas`, `numpy`, `matplotlib` and `openpyxl`. If anything is missing, Claude will install it, or you can run:

```bash
pip install pandas numpy matplotlib openpyxl
```

**Make sure it works.** Start `claude` and type `/skills`. You should see `edge-or-luck` in the list. If it's not there, type `/reload-skills` or restart Claude Code. Then type `/edge-or-luck trades.csv` (use your file name).

Sources: [Claude Code skills](https://code.claude.com/docs/en/skills).

### Claude in the browser (claude.ai)

1. Download `edge-or-luck.zip` (the file `dist/edge-or-luck.zip` in this repository).
2. Turn on code execution: **Settings → Capabilities → Code execution and file creation** (in the new interface it may be called **Create and edit files**). On Team and Enterprise plans an owner turns on code execution and Skills in **Organization settings**.
3. Open **Plugins** in the sidebar (or claude.ai/plugins) → **Add** → **Upload plugin** → choose `edge-or-luck.zip`. If your sidebar shows **Customize** instead: **Customize → Skills → + → Create skill → Upload a skill**.
4. In a new chat, attach your trades file and type "check my strategy".

The uploaded skill is visible only to you. Source: [Use skills in Claude](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

### ChatGPT

1. Download `edge-or-luck.zip` (the file `dist/edge-or-luck.zip` in this repository).
2. **Projects → New project**, name it "Edge or Luck".
3. Project settings → **Instructions** → paste the whole text of [`chatgpt/project_instructions.txt`](chatgpt/project_instructions.txt).
4. In a project chat, attach `edge-or-luck.zip` and your trades file, and type "check my strategy".

On the free plan you can upload 3 files a day. One check uses 2 of them: the zip and your trades file.

<details>
<summary><b>What you get</b></summary>

- **Two files at the top of the reply.** `report.pdf` is a one-page summary that's easy to share. `report.md` is the full report: every check in words and tables, plus inline charts wherever a chart says more than the numbers, mostly how things change over time (Mermaid charts: claude.ai and GitHub render them when you open the file).
- **A short summary in the chat** below the files. For each check: question → answer in your account currency and in % of the account → "OK" or "Red flag", and why.
- **The one-page summary as a PNG image,** only if you ask for it.

The chat summary and `report.md` come in whatever language you write in. The one-page summary is in Russian if you write in Russian, and in English otherwise.

</details>

<details>
<summary><b>How to export your trades</b></summary>

**TradingView.** Exporting from the Strategy Tester requires the **Essential** plan or higher. On the free Basic plan you can see the List of Trades but can't download it ([TradingView pricing](https://www.tradingview.com/pricing/): "Export trades in CSV" and "Export report in XLSX" start from Essential).

1. Add the strategy to the chart and open the strategy report (Strategy Tester).
2. Open the **List of trades** tab and press the download button at the top right. You get a CSV file.
3. Or export the full report as XLSX. It also includes the strategy properties, commission included.

The file comes out in your interface language. The skill reads any language.

**Exchanges.** Menu names change from time to time; look for "Trade History" or "Closed P&L" and an **Export** button.

- **Binance:** Orders → Spot Order or Futures Order → **Trade History** → Export.
- **Bybit:** Orders → Derivatives → **Closed P&L** → Export (one row per closed position). Spot: Orders → Spot → **Trade History** → Export.
- **OKX:** Assets → Order center → **Trading history** or **Position history** → Download ([OKX help](https://www.okx.com/en-us/help/how-to-check-download-order-history-position-history-and-trading-history)).

Trading platforms (MetaTrader 4 and 5, cTrader), broker statements and your own spreadsheets work too: just send the file as is.

</details>

<details>
<summary><b>What the skill asks</b></summary>

All in one message, and only what it can't find in the file:

- **Starting balance.** If you don't know it, P&L is simply summed in your account currency.
- **Fees and slippage**, if the file has none. For a TradingView CSV it asks what commission is set in the strategy properties, because the P&L in the file is already net of it.
- **Unclear columns.** For example, whether "Profit" is in cash or in %.
- **Risk per trade, if the file has no stop.** Two options: a fixed % of the account (say, 1%) or a stop at a fixed % from entry (say, 1%). The first needs your starting balance, the second needs entry prices in the file. The skill won't run the numbers until you answer.

It doesn't ask which language to use.

</details>

<details>
<summary><b>Limitations</b></summary>

- Past trades only. Not a forecast and not financial advice.
- Only closed trades count. A position still open at the end of the file is skipped.
- No checks that need market data, such as random entries, always-long or buy-and-hold benchmarks.
- Trade results are measured in R. If every trade has a stop, 1R = the loss at the stop. If there's no stop, you set 1R: a % of the account before the trade, or a stop at a % from entry. So "without the top 5%" can come out different for the same trades with a real stop vs. a risk you set. The "Risk per trade" row in the report shows which one was used. Without prices, the fee check can't be done.
- Fees paid in a third coin (BNB, for example) can't be converted to cash. The skill flags it and asks for your fee in %.
- Timestamps are used as is. No time-zone conversion.
- Lots and contracts: the skill works out the lot size when the file has P&L, prices and volume. Otherwise it asks.
- The one-page summary is in Russian or English. Its font (Onest) covers Latin and Cyrillic. Other scripts may show up as empty boxes in chart labels; the chat summary and `report.md` are not affected.

</details>

## License

[MIT](LICENSE). The Onest fonts in `assets/fonts/` are under the SIL Open Font License 1.1 ([`assets/fonts/OFL.txt`](assets/fonts/OFL.txt)). The FIAT LVX name and logo (`assets/mark_cut.png`) are not covered by the MIT License.
