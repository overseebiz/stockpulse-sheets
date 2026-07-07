/**
 * StockPulse for Google Sheets — MarketData.gs
 * ---------------------------------------------------------------
 * Strategy (per spec: "use GoogleFinance when possible"):
 *   - Live columns (Price, Change, Change %, Volume, Market Cap) are
 *     real GOOGLEFINANCE formulas, so they refresh on their own.
 *   - Period returns (5D..All-Time) and 5/30/90-day volume averages
 *     are computed by script from GOOGLEFINANCE *history* written to
 *     a hidden scratch sheet (Calc_GF), then read back.
 *   - If GOOGLEFINANCE has no data for a ticker (or fails to load),
 *     an optional Twelve Data key on API_Config is used as fallback;
 *     otherwise the row is marked in "Data Status".
 */

/** Menu entry: rebuilds the whole Market_Data tab for active tickers. */
function refreshMarketData() {
  const sh = sheet_(SHEETS.MARKET);
  const watch = getWatchlist_(true);
  const tickers = watch.map(function (w) { return w.ticker; });

  // Full rewrite keeps removed tickers from lingering
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  }
  if (!tickers.length) { toast_('Watchlist has no active tickers.'); return; }

  // 1) Live GOOGLEFINANCE formula columns (B..F) + Vol Spike formula (P)
  const rows = tickers.map(function (t, i) {
    const r = i + 2;
    return ['' + t,
      '=IFERROR(GOOGLEFINANCE($A' + r + ',"price"),"")',
      '=IFERROR(GOOGLEFINANCE($A' + r + ',"change"),"")',
      '=IFERROR(GOOGLEFINANCE($A' + r + ',"changepct"),"")',
      '=IFERROR(GOOGLEFINANCE($A' + r + ',"volume"),"")',
      '=IFERROR(GOOGLEFINANCE($A' + r + ',"marketcap"),"")',
      '', '', '', '', '', '',           // G..L returns (script-filled)
      '', '', '',                       // M..O volume averages
      '=IF(AND(ISNUMBER($E' + r + '),ISNUMBER($N' + r + '),$N' + r +
        '>0),($E' + r + '/$N' + r + '-1)*100,"")', // P: live spike vs 30D
      'loading…', ''];                  // Q status, R timestamp
  });
  sh.getRange(2, 1, rows.length, 18).setValues(rows);
  SpreadsheetApp.flush();

  // 2) History via hidden sheet -> compute returns + volume averages
  const hist = fetchHistories_(tickers);
  const now = Utilities.formatDate(new Date(),
    SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
  const keys = getApiKeys_();

  const calcVals = tickers.map(function (t) {
    var h = hist[t];
    if ((!h || !h.closes.length) && keys['Twelve Data API Key']) {
      h = twelveDataHistory_(t, keys['Twelve Data API Key']); // fallback
    }
    if (!h || !h.closes.length) {
      return ['', '', '', '', '', '', '', '', '',
        'No GOOGLEFINANCE data — check the ticker symbol', now];
    }
    return computeFromHistory_(h).concat([h.status || 'OK', now]);
  });
  sh.getRange(2, 7, calcVals.length, 11).setValues(calcVals); // G..Q + R

  fillCompanyNames_(watch, keys);   // auto-fill blank Watchlist names
  toast_('Market data refreshed for ' + tickers.length + ' tickers.');
}

/**
 * Writes GOOGLEFINANCE history formulas for ALL tickers side by side
 * on the hidden Calc_GF sheet, waits for them to load, and parses:
 *   daily block  : "all" (Date/Open/High/Low/Close/Volume), ~5.2 years
 *   weekly block : "close" since 1980 (for the All-Time return)
 * Returns {ticker: {closes[], volumes[], dates[], firstClose, status}}.
 */
function fetchHistories_(tickers) {
  const ss = SpreadsheetApp.getActive();
  const calc = ss.getSheetByName(SHEETS.CALC) || ss.insertSheet(SHEETS.CALC);
  calc.hideSheet();
  calc.clearContents();

  const D = 8;                                // column stride per daily block
  const wStart = tickers.length * D + 2;      // weekly blocks start here
  tickers.forEach(function (t, i) {
    calc.getRange(1, i * D + 1).setFormula(
      '=IFERROR(GOOGLEFINANCE("' + t + '","all",TODAY()-1900,TODAY(),"DAILY"),"ERR")');
    calc.getRange(1, wStart + i * 3).setFormula(
      '=IFERROR(GOOGLEFINANCE("' + t + '","close",DATE(1980,1,1),TODAY(),"WEEKLY"),"ERR")');
  });
  SpreadsheetApp.flush();

  // Poll until the async formulas resolve (header cell becomes "Date")
  var vals;
  for (var attempt = 0; attempt < 10; attempt++) {
    Utilities.sleep(attempt === 0 ? 2500 : 1500);
    vals = calc.getDataRange().getValues();
    var pending = 0;
    tickers.forEach(function (t, i) {
      const v = String(vals[0][i * D] || '');
      if (v !== 'Date' && v !== 'ERR') pending++;
    });
    if (!pending) break;
  }

  const tz = ss.getSpreadsheetTimeZone();
  const todayStr = today_();
  const out = {};
  tickers.forEach(function (t, i) {
    const c0 = i * D;
    if (String(vals[0][c0]) !== 'Date') { out[t] = null; return; }
    const closes = [], volumes = [], dates = [];
    for (var r = 1; r < vals.length; r++) {
      const d = vals[r][c0];
      if (!(d instanceof Date)) break;
      dates.push(Utilities.formatDate(d, tz, 'yyyy-MM-dd'));
      closes.push(Number(vals[r][c0 + 4]));   // Close
      volumes.push(Number(vals[r][c0 + 5]));  // Volume
    }
    // All-time: first weekly close since 1980 (or earliest available)
    var firstClose = null;
    const wc = wStart - 1 + i * 3;
    if (String(vals[0][wc]) === 'Date' && vals[1] &&
        vals[1][wc] instanceof Date) {
      firstClose = Number(vals[1][wc + 1]);
    }
    out[t] = { closes: closes, volumes: volumes, dates: dates,
      firstClose: firstClose, lastIsToday: dates[dates.length - 1] === todayStr,
      status: 'OK' };
  });
  calc.clearContents();   // keep the hidden sheet light
  return out;
}

/**
 * Turns one ticker's history into the 9 script-computed cells:
 * [5D%, 1M%, 6M%, 1Y%, 5Y%, AllTime%, AvgVol5D, AvgVol30D, AvgVol90D]
 * Returns are measured close-to-close over trading days; volume
 * averages EXCLUDE today so a spike can't inflate its own baseline.
 */
function computeFromHistory_(h) {
  const closes = h.closes, n = closes.length;
  const ref = closes[n - 1];                       // latest close
  function ret(daysBack) {
    const idx = n - 1 - daysBack;
    if (idx < 0 || !closes[idx]) return '';
    return round2_((ref - closes[idx]) / closes[idx] * 100);
  }
  const allTime = (h.firstClose && h.firstClose > 0)
    ? round2_((ref - h.firstClose) / h.firstClose * 100) : '';

  const past = h.lastIsToday ? h.volumes.slice(0, -1) : h.volumes.slice();
  function avg(k) {
    const tail = past.slice(-k);
    if (!tail.length) return '';
    return Math.round(tail.reduce(function (a, b) { return a + b; }, 0) /
      tail.length);
  }
  return [ret(5), ret(21), ret(126), ret(252), ret(1260), allTime,
    avg(5), avg(30), avg(90)];
}

function round2_(x) { return Math.round(x * 100) / 100; }

/**
 * Optional fallback when GOOGLEFINANCE has nothing for a ticker:
 * Twelve Data /time_series (free tier: 800 credits/day). Pulls ~5000
 * daily bars; the free tier's history depth still covers 5Y for most
 * US names. All-time on fallback = earliest bar returned.
 */
function twelveDataHistory_(ticker, key) {
  const data = fetchJson_('https://api.twelvedata.com/time_series?symbol=' +
    encodeURIComponent(ticker) + '&interval=1day&outputsize=5000&apikey=' + key);
  if (!data || !data.values || !data.values.length) return null;
  const rows = data.values.slice().reverse();      // API returns newest-first
  const closes = rows.map(function (r) { return Number(r.close); });
  const volumes = rows.map(function (r) { return Number(r.volume || 0); });
  const dates = rows.map(function (r) { return String(r.datetime); });
  return { closes: closes, volumes: volumes, dates: dates,
    firstClose: closes[0],
    lastIsToday: dates[dates.length - 1] === today_(),
    status: 'OK (Twelve Data fallback)' };
}

/**
 * Fills blank Company Name cells on the Watchlist using Finnhub's
 * profile endpoint (free key) — skipped quietly with no key.
 */
function fillCompanyNames_(watch, keys) {
  const fh = keys['Finnhub API Key'];
  if (!fh) return;
  const sh = sheet_(SHEETS.WATCHLIST);
  watch.forEach(function (w) {
    if (w.name) return;
    const p = fetchJson_('https://finnhub.io/api/v1/stock/profile2?symbol=' +
      encodeURIComponent(w.ticker) + '&token=' + fh);
    if (p && p.name) sh.getRange(w.row, 2).setValue(p.name);
  });
}
