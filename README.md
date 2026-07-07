# StockPulse for Google Sheets

A personal, read-only stock attention monitor that runs entirely inside one
Google Sheet using Google Apps Script. It tracks a small watchlist of stock
tickers and ranks them by a transparent "Buzz Score" combining news coverage,
social media mention counts, sentiment, trading-volume anomalies, and price
momentum. Results appear on a spreadsheet dashboard, with optional email
alerts when attention and trading volume spike together.

**This tool is informational only. It provides no financial advice and never
recommends buying or selling any security.**

## What it does — and doesn't do

- **Read-only everywhere.** The script only *reads* public data (market
  prices, news headlines, public social posts). It never posts, comments,
  votes, messages, or creates content on any platform.
- **Personal, non-commercial.** Runs as a private Apps Script bound to one
  personal Google Sheet. Collected data is used by one person, is never
  sold, shared, republished, or used for AI/ML training, and is
  automatically pruned after 60 days (see `pruneOldRows_` in `Helpers.gs`).
- **Low volume.** A scan runs a few times per weekday for ~15–20 tickers.

## Reddit integration (for API access review)

The entire Reddit integration lives in [`Social.gs`](Social.gs):

- `redditToken_()` — OAuth2 client-credentials token request
- `reddit_()` — one read-only search per ticker per scan, restricted to a
  fixed list of public finance subreddits (r/wallstreetbets, r/stocks,
  r/investing, r/StockMarket, r/options), last 24 hours, sorted by new

Per matching public post, the script stores title, subreddit, permalink,
author name, timestamp, and a locally computed sentiment score in the
private spreadsheet, and counts mentions per ticker per day. Roughly 60–80
Reddit API requests per day total. Permalinks are kept so the user can click
through to read and join the discussion on Reddit itself. The Reddit source
is disabled by default until valid credentials are configured.

No API keys or secrets are stored in this repository — all credentials live
in a private spreadsheet tab (`API_Config`) that stays with the user.

## File map

| File | Purpose |
|---|---|
| `Main.gs` | Custom menu, refresh orchestration |
| `Setup.gs` | Builds all workbook tabs, headers, defaults, in-sheet README |
| `Helpers.gs` | Settings/key readers, sentiment lexicon, dedup, retention |
| `MarketData.gs` | GOOGLEFINANCE live data + historical returns and volume averages |
| `News.gs` | Google News RSS, Yahoo Finance RSS, Finnhub company news |
| `Social.gs` | StockTwits (keyless) and Reddit (OAuth2, read-only search) |
| `Scoring.gs` | Six-component Buzz Score, dashboard writer, daily history |
| `Alerts.gs` | Email/SMS spike alerts with per-day cooldowns, daily/weekly summaries |
| `Triggers_v2.gs` | Time-driven scheduling at specific clock times |

## Setup

Paste the `.gs` files into a Google Sheet's Apps Script project
(Extensions → Apps Script), run `setupSheets()`, add tickers on the
Watchlist tab, and run "Refresh All Data" from the Stock Monitor menu.
Full instructions are in `SETUP_GUIDE.md`.
