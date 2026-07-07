/**
 * StockPulse for Google Sheets — Helpers.gs
 * ---------------------------------------------------------------
 * Shared constants and utilities used by every other file.
 */

var SHEETS = {
  WATCHLIST: 'Watchlist',
  DASHBOARD: 'Dashboard',
  MARKET: 'Market_Data',
  NEWS: 'News_Data',
  SOCIAL: 'Social_Data',
  ALERTS: 'Alerts_Log',
  SETTINGS: 'Settings',
  API: 'API_Config',
  README: 'README',
  HISTORY: 'Daily_History',   // stores per-day mention counts for growth calc
  CALC: 'Calc_GF',            // hidden scratch sheet for GOOGLEFINANCE history
};

var DISCLAIMER = 'StockPulse is informational only. Nothing in this ' +
  'spreadsheet is financial advice or a recommendation to buy or sell ' +
  'any security.';

var UA = 'StockPulse-GoogleSheets/1.0';

/** Small toast in the bottom-left of the sheet. */
function toast_(msg) {
  try { SpreadsheetApp.getActive().toast(msg, 'StockPulse', 6); } catch (e) {}
}

/** Today / yesterday as yyyy-MM-dd in the spreadsheet's timezone. */
function today_() {
  return Utilities.formatDate(new Date(),
    SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}
function yesterday_() {
  return Utilities.formatDate(new Date(Date.now() - 86400000),
    SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

/** Returns the sheet, or throws a friendly error telling the user to run setup. */
function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" is missing. Run ' +
    'Stock Monitor > Initial Setup first.');
  return sh;
}

/** Reads Settings!A:B into an object keyed by the label in column A. */
function getSettings_() {
  const vals = sheet_(SHEETS.SETTINGS).getDataRange().getValues();
  const out = {};
  for (var i = 1; i < vals.length; i++) {
    if (vals[i][0]) out[String(vals[i][0]).trim()] = vals[i][1];
  }
  return out;
}

/** Reads API_Config!A:B into an object keyed by provider label. */
function getApiKeys_() {
  const vals = sheet_(SHEETS.API).getDataRange().getValues();
  const out = {};
  for (var i = 1; i < vals.length; i++) {
    if (vals[i][0]) out[String(vals[i][0]).trim()] = String(vals[i][1] || '').trim();
  }
  return out;
}

/** True when a Settings toggle (checkbox or text) is on. */
function isOn_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE' ||
    String(v).toUpperCase() === 'ON' || String(v).toUpperCase() === 'YES';
}

/**
 * Reads the Watchlist. Returns array of
 * {ticker, name, active, alert, email, sms, notes, row}.
 * Invalid/blank ticker rows are skipped.
 */
function getWatchlist_(activeOnly) {
  const sh = sheet_(SHEETS.WATCHLIST);
  const vals = sh.getDataRange().getValues();
  const out = [];
  for (var i = 1; i < vals.length; i++) {
    const t = String(vals[i][0] || '').trim().toUpperCase();
    if (!t) continue;
    const w = {
      ticker: t, name: String(vals[i][1] || '').trim(),
      active: isOn_(vals[i][2]), alert: isOn_(vals[i][3]),
      email: isOn_(vals[i][4]), sms: isOn_(vals[i][5]),
      notes: vals[i][6], row: i + 1,
    };
    if (!activeOnly || w.active) out.push(w);
  }
  return out;
}

/** UrlFetch wrapper that never throws; returns parsed JSON or null. */
function fetchJson_(url, opts) {
  try {
    opts = opts || {};
    opts.muteHttpExceptions = true;
    opts.headers = opts.headers || {};
    if (!opts.headers['User-Agent']) opts.headers['User-Agent'] = UA;
    const res = UrlFetchApp.fetch(url, opts);
    if (res.getResponseCode() >= 300) {
      Logger.log('HTTP ' + res.getResponseCode() + ' for ' + url);
      return null;
    }
    return JSON.parse(res.getContentText());
  } catch (e) {
    Logger.log('fetchJson_ failed: ' + url + ' -> ' + e);
    return null;
  }
}

/** UrlFetch wrapper returning raw text (for RSS/XML) or null. */
function fetchText_(url) {
  try {
    const res = UrlFetchApp.fetch(url,
      { muteHttpExceptions: true, headers: { 'User-Agent': UA } });
    return res.getResponseCode() < 300 ? res.getContentText() : null;
  } catch (e) {
    Logger.log('fetchText_ failed: ' + url + ' -> ' + e);
    return null;
  }
}

// ─────────────────────────────────────────────────────────────────
// Sentiment: a compact finance-tuned word lexicon (VADER-style idea,
// implemented locally so it costs zero API calls). Scores ~[-1, 1].
// ─────────────────────────────────────────────────────────────────
var LEXICON = {
  gain: 2, gains: 2, gained: 2, rally: 2, rallies: 2, rallied: 2,
  surge: 3, surges: 3, surged: 3, soar: 3, soars: 3, soared: 3,
  jump: 2, jumps: 2, jumped: 2, beat: 2, beats: 2, strong: 2,
  growth: 2, record: 2, upgrade: 3, upgraded: 3, outperform: 3,
  bull: 3, bullish: 3, breakout: 2, profit: 2, profits: 2,
  profitable: 2, upside: 2, win: 2, wins: 2, winning: 2, boom: 2,
  rise: 1, rises: 1, rising: 1, higher: 1, positive: 2, optimistic: 2,
  momentum: 1, success: 2, expands: 1, expansion: 1, moon: 2,
  rocket: 2, undervalued: 2, buyback: 2, dividend: 1, approves: 2,
  approval: 2, partnership: 1, breakthrough: 3,
  loss: -2, losses: -2, fall: -2, falls: -2, fell: -2, drop: -2,
  drops: -2, dropped: -2, plunge: -3, plunges: -3, plunged: -3,
  crash: -3, crashes: -3, crashed: -3, tank: -3, tanks: -3,
  tanked: -3, sink: -2, sinks: -2, slump: -2, slumps: -2, miss: -2,
  misses: -2, missed: -2, weak: -2, weakness: -2, downgrade: -3,
  downgraded: -3, underperform: -3, bear: -3, bearish: -3,
  selloff: -3, lawsuit: -2, probe: -2, investigation: -2, fraud: -3,
  bankruptcy: -3, bankrupt: -3, warning: -2, warn: -2, warns: -2,
  fear: -2, fears: -2, concern: -2, concerns: -2, worry: -2,
  worries: -2, decline: -2, declines: -2, declining: -2, lower: -1,
  down: -1, negative: -2, layoffs: -2, recall: -2, halt: -2,
  halted: -2, dump: -2, dumped: -2, overvalued: -2, bubble: -2,
  dilution: -2, scandal: -3, delisting: -3, default: -2, cuts: -1,
};

/** Scores a text to roughly [-1, 1]; 0 when no lexicon words match. */
function sentimentScore_(text) {
  const words = String(text || '').toLowerCase().match(/[a-z']+/g) || [];
  var sum = 0;
  for (var i = 0; i < words.length; i++) {
    if (LEXICON.hasOwnProperty(words[i])) sum += LEXICON[words[i]];
  }
  return Math.max(-1, Math.min(1, sum / 6));
}

/** Converts an average score into a label using fixed cutoffs. */
function sentimentLabel_(avg) {
  if (avg >= 0.15) return 'positive';
  if (avg <= -0.15) return 'negative';
  return 'neutral';
}

// Stopwords for the keyword extractor (finance-noise words included)
var STOPWORDS = ('a an and are as at be but by for from has have i if in ' +
  'is it its just like me my not of on or so that the this to was we what ' +
  'when will with you your stock stocks share shares price market today ' +
  'says say said new vs amid after before over under about report reports ' +
  'why how up down here their they them these those than then more most ' +
  'inc corp company shares stockpulse').split(' ');

/** Top-N recurring keywords across texts, excluding ticker/company words. */
function topKeywords_(texts, ticker, company, n) {
  n = n || 5;
  const skip = {};
  STOPWORDS.forEach(function (w) { skip[w] = 1; });
  skip[ticker.toLowerCase()] = 1;
  (String(company || '').toLowerCase().match(/[a-z]+/g) || [])
    .forEach(function (w) { skip[w] = 1; });
  const counts = {};
  texts.forEach(function (t) {
    (String(t || '').toLowerCase().match(/[a-z][a-z'-]{2,}/g) || [])
      .forEach(function (w) { if (!skip[w]) counts[w] = (counts[w] || 0) + 1; });
  });
  return Object.keys(counts)
    .filter(function (w) { return counts[w] > 1; })
    .sort(function (a, b) { return counts[b] - counts[a]; })
    .slice(0, n);
}

/** Normalized title used to drop the same story syndicated across outlets. */
function normKey_(title) {
  return String(title || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ')
    .trim().slice(0, 120);
}

/**
 * Builds a Set-like object of existing dedup keys from a data sheet
 * (key column index is 1-based). Used before appending new rows.
 */
function existingKeys_(sheetName, keyCol) {
  const sh = sheet_(sheetName);
  const last = sh.getLastRow();
  const out = {};
  if (last < 2) return out;
  sh.getRange(2, keyCol, last - 1, 1).getValues()
    .forEach(function (r) { if (r[0]) out[r[0]] = 1; });
  return out;
}

/** Appends rows (2D array) to a sheet in one batched write. */
function appendRows_(sheetName, rows) {
  if (!rows.length) return;
  const sh = sheet_(sheetName);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length)
    .setValues(rows);
}

/**
 * Retention: rewrites News_Data / Social_Data / Daily_History keeping
 * only rows newer than the Settings retention window, so the file
 * doesn't grow forever.
 */
function pruneOldRows_() {
  const days = Number(getSettings_()['History Retention (days)']) || 60;
  const cutoff = Utilities.formatDate(
    new Date(Date.now() - days * 86400000),
    SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  [SHEETS.NEWS, SHEETS.SOCIAL, SHEETS.HISTORY].forEach(function (name) {
    const sh = sheet_(name);
    const last = sh.getLastRow();
    if (last < 2) return;
    const vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
    const keep = vals.filter(function (r) {
      const d = r[0] instanceof Date
        ? Utilities.formatDate(r[0],
            SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd')
        : String(r[0]);
      return d >= cutoff;
    });
    if (keep.length === vals.length) return;
    sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, keep[0].length).setValues(keep);
  });
}
