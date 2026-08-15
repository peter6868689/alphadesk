# AlphaDesk · 阿尔法终端

A native macOS **watchlist command center** for equities and crypto. A liquid-glass desktop UI (pywebview / WKWebView) sits on top of a multi-source market-analysis engine that turns any basket of tickers into a **per-instrument research workbook** (Excel, with embedded candlestick charts) plus a **100-point market-sentiment panel**.

Built to answer two questions fast: *"is this name worth my attention?"* and *"is the whole market greedy or fearful right now?"* — the second so you can size down when everyone else is euphoric.

> Personal research tool. The bundled basket is a generic demo — no real holdings, no keys. Bring your own tickers (`watchlist.json`) and API key.

## What it does

- **Self-serve watchlist** — search a name/code, the app *validates it can actually pull a quote* before letting you add it, tags a category, and writes it to `watchlist.json`. Next analysis run picks it up automatically; no code edits.
- **Per-instrument workbook** — for each name, `ai final.py` pulls 100 days of daily K-line (multi-exchange failover for crypto), draws candlestick charts, layers in fundamentals, a macro-cycle read, and mental-model checklists, and lays it all into a formatted Excel dashboard.
- **Market-sentiment engine** — `sentiment_engine.py` scores overall market mood 0–100 from six weighted modules and has DeepSeek write it up as an institutional-style Chinese note (rule-based fallback if no key).

## Architecture

```
 watchlist_studio.py + .html     native pywebview shell (liquid-glass UI, WKWebView)
        │  Api bridge (JS ⇄ Python)
        ▼
 manage_watchlist.py             quote validation · watchlist.json I/O · run orchestration
        │                                   │
        ▼                                   ▼
 ai final.py  ───────────────►  Excel research workbook (per instrument)
   ├─ fundamental_analysis.py     valuation / growth / quality
   ├─ kondratiev_cycle.py         long-wave macro regime
   └─ munger_models.py            mental-model / bias checklist
        │
 sentiment_engine.py  ─────────►  100-point market-sentiment panel (+ DeepSeek writeup)
   └─ bili.py                     WBI-signed Bilibili client (retail-comment sampling)
```

### Market-sentiment score (0–100, weighted)

| Module | Weight | Source |
|---|---|---|
| Margin / leverage (两融) | 25 | 东方财富 |
| Turnover heat (成交) | 20 | Sina / 腾讯 |
| Retail-comment NLP (散户) | 20 | 东财股吧 + B站财经UP评论区 → DeepSeek |
| News | 15 | headlines |
| Volatility | 10 | yfinance (VIX etc.) |
| Global factors | 10 | yfinance (SPX / NDX / DXY / gold / oil / HK) |

Plus breadth (涨跌停家数), crowding, and a crypto fear/greed read (alternative.me).

## Data sources

All public / keyless where possible, with graceful degradation when any one is down:

- **Crypto** — OKX → Binance → Gate → Kraken failover (via `ccxt`), so BTC/ETH always resolve.
- **A-shares / HK / US** — 腾讯 & 新浪 quote endpoints, `yfinance`, 东方财富 push2ex.
- **Retail sentiment** — 东方财富股吧, Bilibili finance-creator comment sections.
- **Macro** — `yfinance` (VIX, indices, DXY, gold, oil, copper, treasuries).

## Run

```bash
pip install -r requirements.txt
cp keys.env.example keys.env        # add DEEPSEEK_API_KEY (optional but recommended)
cp watchlist.sample.json watchlist.json   # or start from the demo basket in ai final.py

python watchlist_studio.py          # the desktop app
# or run pieces headless:
python "ai final.py"                 # build the research workbook
python sentiment_engine.py           # build the sentiment panel
```

macOS 11+, Python 3.11+. The native window chrome uses PyObjC (optional); without it the app still runs in a standard pywebview window.

## Engineering notes

- **Multi-exchange failover** keeps the crypto column alive through any single venue's flaky public API.
- **Validate-before-add** means the watchlist can never contain a ticker the pipeline can't actually fetch.
- **Everything degrades** — a dead data source or missing API key drops that module and annotates the output instead of crashing the run.
- The **UI is a thin bridge**: `watchlist_studio.py` exposes a small `Api` class to JS and reuses the exact same backend the headless scripts use, so the app and the automation never drift.

## License

MIT — see [LICENSE](LICENSE). Not investment advice.
