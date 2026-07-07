# StockPulse for Google Sheets — Setup Guide

A stock attention monitor that lives entirely in one Google Sheet. It ranks your watchlist by a transparent Buzz Score combining social media mentions, news coverage, mention growth, sentiment, volume spikes, and price momentum — with email/SMS alerts when attention and trading volume spike together.

**Informational only. Nothing this tool produces is financial advice or a recommendation to buy or sell any security.**

## 1. Recommended APIs, limits, and tradeoffs

The design principle: keyless sources carry the tool, free keys enrich it, and the only paid API in the entire design (X/Twitter) is optional and off by default.

**Market data — GOOGLEFINANCE (keyless, primary).** Native to Sheets, zero API calls, zero quota. It supplies live price, change, volume, and market cap through formulas, and the script pulls its daily history to compute the 5-day through 5-year returns, the all-time return, and the 5/30/90-day volume averages. Tradeoffs: quotes are delayed up to ~20 minutes, history loads asynchronously (the script polls until it settles), and a few thinly traded symbols aren't covered. For those, the script falls back to **Twelve Data** if you add its free key — the free tier allows 800 calls/day, far more than a daily watchlist scan needs. **Alpha Vantage was considered and rejected as the fallback**: its free tier is now capped at 25 requests/day, which one 20-ticker scan would exhaust.

**News — Google News RSS + Yahoo Finance RSS (keyless, primary) and Finnhub (free key, recommended).** Google News aggregates CNBC, MarketWatch, Bloomberg, Seeking Alpha, Barron's and others into one keyless feed — which also means those outlets are covered without scraping their sites (their terms generally prohibit that). Yahoo's per-ticker RSS adds a second keyless stream. A free Finnhub key (60 calls/min — the most generous free tier among market data providers) adds curated, ticker-tagged company news and also powers automatic company-name fill-in. Benzinga was considered but its news API is enterprise-priced, and Bloomberg has no retail API — both arrive via Google News headlines instead.

**Social — StockTwits (keyless) + Reddit (free keys strongly recommended).** StockTwits' public symbol stream needs no key and includes users' own bullish/bearish tags, which beat any lexicon for sentiment. Reddit works two ways: the script first tries free "script app" credentials (two minutes to create at reddit.com/prefs/apps) via OAuth, which is reliable; without keys it falls back to Reddit's public JSON endpoint, which Reddit sometimes throttles for Google's server IPs — so the free keys are the difference between "always works" and "usually works." **X/Twitter requires a paid API tier** (about $200/month at the Basic level), so it's implemented but disabled by default; the ranking works well without it. **YouTube** coverage is available via a free Google Cloud API key if you want it.

**Alerts — Gmail (built-in) + three SMS options.** Email uses Apps Script's own MailApp — no setup at all, though it counts against Gmail's daily send quota (100/day on consumer accounts; plenty). For texts, pick one in Settings: **Twilio** (~$0.008/SMS plus ~$1.15/month for a number — the reliable option), your carrier's **email-to-SMS gateway** (free, e.g. number@vtext.com, but carriers are increasingly unreliable with these), or a **Google Chat webhook** (free, instant, and arguably better than SMS if you use Chat).

**Apps Script quotas** are the real ceiling, not the APIs: 6 minutes per execution and ~90 minutes of daily trigger runtime on consumer accounts. A 15–20 ticker watchlist scanning four times a day uses a fraction of that. Past ~40 tickers, split the watchlist or reduce frequency.

## 2. Installation (about 10 minutes)

1. Create a new Google Sheet (sheets.new).
2. Extensions → Apps Script. Delete the placeholder code.
3. For each of the 8 `.gs` files in this package, click **+ → Script**, name it to match (Main, Helpers, Setup, MarketData, News, Social, Scoring, Alerts), and paste the contents.
4. In the editor toolbar, select the function `setupSheets` and click **Run**. Approve the authorization prompts (the script needs Sheets, external requests for the APIs, and Gmail for alerts). This builds all ten tabs: README, Dashboard, Watchlist, Market_Data, News_Data, Social_Data, Alerts_Log, Daily_History, Settings, API_Config.
5. Back in the spreadsheet: enter tickers on **Watchlist** (check Active + Alert Enabled + Email), put your email in **Settings → Email Recipient**, and paste any keys you created into **API_Config**.
6. Reload the sheet — a **Stock Monitor** menu appears. Run **Refresh All Data** (first run takes 1–3 minutes while GOOGLEFINANCE history loads).
7. Run **Stock Monitor → Install Triggers** to automate everything: scans every N hours, the daily summary email, and the weekly recap, all per your Settings.

## 3. How a scan works

Refresh All Data runs four stages. **Market:** the Market_Data tab is rewritten with live GOOGLEFINANCE formulas for price/change/volume/market cap, then the script writes history formulas for every ticker side-by-side on a hidden Calc_GF sheet, waits for them to resolve, and computes the period returns and volume averages (volume averages exclude today, so a spike can't inflate its own baseline). **News and Social:** each enabled source is fetched per ticker; every item gets a sentiment score and a dedup key, and only genuinely new items are appended — same-URL items are skipped across scans, and the same story syndicated across outlets is counted once by normalized title. **Dashboard:** today's mentions are aggregated per ticker, growth is computed against yesterday's Daily_History row, the six component scores are combined using your Settings weights, and the ranked table is written with a plain-English reason per row. **Alerts:** the three spike conditions are checked against your thresholds, respecting each ticker's Watchlist switches and the once-per-day cooldown in Alerts_Log.

## 4. The Buzz Score

Six components, each 0–100, weighted per the Settings tab (defaults: Social Mentions 25, Mention Growth 10, News 20, Sentiment 10, Volume Spike 25, Price Momentum 10 — the spec's example 35/20/25/10/10 split with the social bucket divided into level and growth; edit the weights any time, they're renormalized if they don't total 100). Social, News, and Growth are *relative* — log-scaled and min-max normalized across your watchlist, since attention is inherently comparative. Sentiment, Volume Spike, and Momentum are *absolute*: sentiment is 50 + 50 × the average text score, volume is 50 × (today ÷ 30-day average) capped at 100, and momentum is 50 + 5 × (0.5×today% + 0.3×5-day% + 0.2×1-month%). The Key Reason column names the two components contributing most above the neutral baseline, plus the top discussion keywords.

## 5. Alerts

Immediate alerts require the ticker's **Alert Enabled** box on the Watchlist plus the matching toggle on Settings: a **social spike** (growth ≥ 150% with ≥ 25 mentions), a **volume spike** (≥ 100% above the 30-day average, i.e. 2×), or a **combined spike** replacing both when they coincide. Every alert email contains the ticker, price, today's move, volume spike, social count and growth, news count, buzz rank, sentiment, top headline, the exact threshold that was crossed, and the disclaimer. Daily and weekly summaries email the full ranking table; the daily one refreshes data first so it reflects the day's close.

## 6. Troubleshooting

"No GOOGLEFINANCE data" in Market_Data means the symbol isn't recognized — verify it on google.com/finance, or add a Twelve Data key for the fallback. Zero Reddit mentions usually means the public endpoint was throttled — add the free Reddit keys. Mention growth shows 0% on day one by design; it needs yesterday's Daily_History row to compare against. If a trigger run ever exceeds six minutes (very large watchlist), reduce ticker count or disable a source on Settings. All errors are logged (Apps Script editor → Executions) and never abort the scan — a failed source is skipped and the rest of the pipeline completes.
