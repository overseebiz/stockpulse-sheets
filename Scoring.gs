/**
 * StockPulse for Google Sheets — Scoring.gs
 * ---------------------------------------------------------------
 * updateDashboard():
 *   1. reads Market_Data (live formula values + computed columns)
 *   2. aggregates TODAY's rows from News_Data and Social_Data
 *   3. computes mention growth vs yesterday's Daily_History row
 *   4. scores six components 0-100, weights them per Settings
 *   5. writes the ranked Dashboard and upserts Daily_History
 * Returns the dashboard row objects (used by the alert checker).
 *
 * Component definitions (documented on the README tab too):
 *   Social / News   relative: log(1+count), min-max across watchlist
 *   Mention Growth  relative: day-over-day %, min-max across watchlist
 *   Sentiment       absolute: 50 + 50 x average score
 *   Volume Spike    absolute: 50 x (volume / 30-day avg), capped 100
 *   Momentum        absolute: 50 + 5 x (0.5xToday + 0.3x5D + 0.2x1M)
 */

var COMPONENTS = ['Social Mentions', 'Mention Growth', 'News', 'Sentiment',
  'Volume Spike', 'Price Momentum'];

/** Menu entry / pipeline step: rebuilds the Dashboard tab. */
function updateDashboard() {
  const s = getSettings_();
  const watch = getWatchlist_(true);
  if (!watch.length) { toast_('No active tickers.'); return []; }

  const market = readMarket_();
  const agg = aggregateMentions_(watch);
  const prev = readYesterdayHistory_();

  // ── Component raw values ─────────────────────────────────────
  const rows = watch.map(function (w) {
    const m = market[w.ticker] || {};
    const a = agg[w.ticker] || { social: 0, news: 0, avgSent: 0,
      topHeadline: '', keywords: [] };
    const total = a.social + a.news;
    const prevTotal = prev[w.ticker];
    const growth = (prevTotal === undefined) ? 0
      : Math.round((total - prevTotal) / Math.max(prevTotal, 1) * 1000) / 10;
    return { w: w, m: m, a: a, total: total, growth: growth };
  });

  // Relative components: min-max scaled across the watchlist
  const socialScore = minmax_(rows.map(function (r) {
    return Math.log(1 + r.a.social); }));
  const newsScore = minmax_(rows.map(function (r) {
    return Math.log(1 + r.a.news); }));
  const growthScore = minmax_(rows.map(function (r) { return r.growth; }));

  // Weights from Settings (renormalized if they don't total 100)
  const wts = COMPONENTS.map(function (c) {
    return Number(s['Weight: ' + c + ' (%)']) || 0; });
  const wSum = wts.reduce(function (a, b) { return a + b; }, 0) || 100;

  rows.forEach(function (r, i) {
    const sent = clamp_(50 + 50 * r.a.avgSent);
    const spikeRatio = (isNum_(r.m.volume) && isNum_(r.m.avg30) && r.m.avg30 > 0)
      ? r.m.volume / r.m.avg30 : 1;
    const volScore = clamp_(50 * spikeRatio);
    const blended = 0.5 * num_(r.m.d1) + 0.3 * num_(r.m.d5) +
      0.2 * num_(r.m.m1);
    const momScore = clamp_(50 + 5 * blended);

    r.scores = [socialScore[i], growthScore[i], newsScore[i], sent,
      volScore, momScore];
    r.buzz = Math.round(r.scores.reduce(function (acc, sc, k) {
      return acc + sc * wts[k]; }, 0) / wSum * 10) / 10;
    r.spikePct = (isNum_(r.m.volume) && isNum_(r.m.avg30) && r.m.avg30 > 0)
      ? Math.round((spikeRatio - 1) * 100) : '';
    r.reason = reason_(r, wts, wSum);
  });

  rows.sort(function (a, b) { return b.buzz - a.buzz; });

  // ── Write the Dashboard ──────────────────────────────────────
  const now = Utilities.formatDate(new Date(),
    SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
  const out = rows.map(function (r, i) {
    return [i + 1, r.w.ticker, r.w.name || '', v_(r.m.price), v_(r.m.d1pct),
      v_(r.m.d5), v_(r.m.m1), v_(r.m.m6), v_(r.m.y1), v_(r.m.y5),
      v_(r.m.all), v_(r.m.volume), v_(r.m.avg30), r.spikePct,
      r.a.news, r.a.social, sentimentLabel_(r.a.avgSent), r.buzz,
      r.reason, now];
  });
  const dash = sheet_(SHEETS.DASHBOARD);
  if (dash.getLastRow() > 1) {
    dash.getRange(2, 1, dash.getLastRow() - 1, dash.getLastColumn())
      .clearContent();
  }
  if (out.length) dash.getRange(2, 1, out.length, out[0].length).setValues(out);

  upsertHistory_(rows);

  // Rich objects for the alert checker
  return rows.map(function (r, i) {
    return { rank: i + 1, ticker: r.w.ticker, w: r.w, price: r.m.price,
      d1pct: r.m.d1pct, spikePct: r.spikePct, social: r.a.social,
      news: r.a.news, growth: r.growth, sentiment: sentimentLabel_(r.a.avgSent),
      topHeadline: r.a.topHeadline, buzz: r.buzz, reason: r.reason };
  });
}

/** Reads Market_Data into {ticker: metrics}. */
function readMarket_() {
  const sh = sheet_(SHEETS.MARKET);
  const last = sh.getLastRow();
  const out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 18).getValues().forEach(function (r) {
    if (!r[0]) return;
    out[String(r[0]).toUpperCase()] = {
      price: r[1], d1: r[3], d1pct: r[3], volume: r[4], mcap: r[5],
      d5: r[6], m1: r[7], m6: r[8], y1: r[9], y5: r[10], all: r[11],
      avg5: r[12], avg30: r[13], avg90: r[14], status: r[16],
    };
  });
  return out;
}

/** Aggregates TODAY's News_Data + Social_Data per ticker. */
function aggregateMentions_(watch) {
  const todayStr = today_();
  const out = {};
  watch.forEach(function (w) {
    out[w.ticker] = { social: 0, news: 0, sentSum: 0, sentN: 0,
      avgSent: 0, topHeadline: '', topAbs: -1, texts: [] };
  });
  function todayRows(name) {
    const sh = sheet_(name);
    const last = sh.getLastRow();
    if (last < 2) return [];
    return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues()
      .filter(function (r) {
        const d = r[0] instanceof Date ? Utilities.formatDate(r[0],
          SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd')
          : String(r[0]);
        return d === todayStr;
      });
  }
  todayRows(SHEETS.NEWS).forEach(function (r) {   // [date,tkr,headline,src,pub,link,sent,key]
    const a = out[String(r[1]).toUpperCase()];
    if (!a) return;
    a.news++; a.sentSum += Number(r[6]) || 0; a.sentN++;
    a.texts.push(r[2]);
    if (Math.abs(Number(r[6]) || 0) > a.topAbs) {
      a.topAbs = Math.abs(Number(r[6]) || 0); a.topHeadline = r[2];
    }
  });
  todayRows(SHEETS.SOCIAL).forEach(function (r) { // [date,tkr,src,text,author,posted,link,sent,key]
    const a = out[String(r[1]).toUpperCase()];
    if (!a) return;
    a.social++; a.sentSum += Number(r[7]) || 0; a.sentN++;
    a.texts.push(r[3]);
  });
  Object.keys(out).forEach(function (t) {
    const a = out[t];
    a.avgSent = a.sentN ? Math.round(a.sentSum / a.sentN * 1000) / 1000 : 0;
    a.keywords = topKeywords_(a.texts, t, '', 5);
  });
  return out;
}

/** Yesterday's total mentions per ticker from Daily_History. */
function readYesterdayHistory_() {
  const sh = sheet_(SHEETS.HISTORY);
  const last = sh.getLastRow();
  const out = {};
  if (last < 2) return out;
  const y = yesterday_();
  sh.getRange(2, 1, last - 1, 5).getValues().forEach(function (r) {
    const d = r[0] instanceof Date ? Utilities.formatDate(r[0],
      SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd')
      : String(r[0]);
    if (d === y) out[String(r[1]).toUpperCase()] = Number(r[4]) || 0;
  });
  return out;
}

/** Writes/replaces today's Daily_History rows (one per ticker). */
function upsertHistory_(rows) {
  const sh = sheet_(SHEETS.HISTORY);
  const todayStr = today_();
  const last = sh.getLastRow();
  var keep = [];
  if (last > 1) {
    keep = sh.getRange(2, 1, last - 1, 6).getValues()
      .filter(function (r) {
        const d = r[0] instanceof Date ? Utilities.formatDate(r[0],
          SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd')
          : String(r[0]);
        return d !== todayStr;
      });
    sh.getRange(2, 1, last - 1, 6).clearContent();
  }
  rows.forEach(function (r) {
    keep.push([todayStr, r.w.ticker, r.a.social, r.a.news, r.total,
      r.a.avgSent]);
  });
  if (keep.length) sh.getRange(2, 1, keep.length, 6).setValues(keep);
}

/** Names the two components contributing most above the 50 baseline. */
function reason_(r, wts, wSum) {
  const contribs = r.scores.map(function (sc, k) {
    return { k: k, c: (sc - 50) * wts[k] / wSum };
  }).sort(function (a, b) { return b.c - a.c; });
  const bits = [];
  contribs.slice(0, 2).forEach(function (x) {
    if (x.c <= 0) return;
    switch (COMPONENTS[x.k]) {
      case 'Social Mentions': bits.push(r.a.social + ' social mentions'); break;
      case 'Mention Growth': bits.push('mentions ' +
        (r.growth >= 0 ? '+' : '') + r.growth + '% vs yesterday'); break;
      case 'News': bits.push(r.a.news + ' news stories'); break;
      case 'Sentiment': bits.push(sentimentLabel_(r.a.avgSent) +
        ' sentiment'); break;
      case 'Volume Spike': bits.push('volume ' +
        (r.spikePct >= 0 ? '+' : '') + r.spikePct + '% vs 30-day avg'); break;
      case 'Price Momentum': bits.push('price ' +
        (num_(r.m.d1pct) >= 0 ? '+' : '') +
        (Math.round(num_(r.m.d1pct) * 10) / 10) + '% today'); break;
    }
  });
  var text = bits.length ? bits.join(' and ')
    : 'quiet across all signals today';
  if (r.a.keywords && r.a.keywords.length) {
    text += ' — talking about: ' + r.a.keywords.slice(0, 3).join(', ');
  }
  return text.charAt(0).toUpperCase() + text.slice(1);
}

// ── tiny numeric helpers ─────────────────────────────────────────
function minmax_(arr) {
  var lo = Math.min.apply(null, arr), hi = Math.max.apply(null, arr);
  if (hi === lo) return arr.map(function () { return 50; });
  return arr.map(function (v) {
    return Math.round((v - lo) / (hi - lo) * 1000) / 10; });
}
function clamp_(x) { return Math.max(0, Math.min(100, Math.round(x * 10) / 10)); }
function isNum_(v) { return typeof v === 'number' && isFinite(v); }
function num_(v) { return isNum_(v) ? v : 0; }
function v_(x) { return (x === undefined || x === null) ? '' : x; }
