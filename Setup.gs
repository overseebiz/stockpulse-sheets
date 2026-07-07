/**
 * StockPulse for Google Sheets — Setup.gs
 * ---------------------------------------------------------------
 * setupSheets() builds the whole workbook: every tab, headers,
 * checkboxes, defaults, conditional formatting, and the README.
 * Safe to re-run: existing tabs are kept (headers refreshed), and
 * your data, settings, and API keys are NOT deleted.
 */

var INK = '#0B1120';     // header background (terminal navy)
var AMBER = '#FFAE1A';   // accent
var MUTED = '#8FA3C0';

function setupSheets() {
  const ss = SpreadsheetApp.getActive();

  // ── Watchlist ───────────────────────────────────────────────
  const watch = ensure_(ss, SHEETS.WATCHLIST, ['Ticker', 'Company Name',
    'Active', 'Alert Enabled', 'Email Alert Enabled', 'SMS Alert Enabled',
    'Notes']);
  watch.getRange('C2:F200').insertCheckboxes();
  if (watch.getLastRow() < 2) {              // starter row as an example
    watch.getRange(2, 1, 1, 7).setValues([['AAPL', 'Apple Inc', true, true,
      true, false, 'Example row — replace or add more below']]);
  }
  watch.setColumnWidth(7, 320);

  // ── Market_Data ─────────────────────────────────────────────
  ensure_(ss, SHEETS.MARKET, ['Ticker', 'Price', 'Change $', 'Change %',
    'Volume', 'Market Cap', '5D %', '1M %', '6M %', '1Y %', '5Y %',
    'All-Time %', 'Avg Vol 5D', 'Avg Vol 30D', 'Avg Vol 90D',
    'Vol Spike % (vs 30D)', 'Data Status', 'Last Updated']);

  // ── News_Data / Social_Data ─────────────────────────────────
  ensure_(ss, SHEETS.NEWS, ['Date Collected', 'Ticker', 'Headline', 'Source',
    'Published', 'Link', 'Sentiment', 'Dedup Key']);
  ensure_(ss, SHEETS.SOCIAL, ['Date Collected', 'Ticker', 'Source',
    'Post (truncated)', 'Author', 'Posted', 'Link', 'Sentiment',
    'Dedup Key']);

  // ── Dashboard (exact columns from the spec) ─────────────────
  const dash = ensure_(ss, SHEETS.DASHBOARD, ['Rank', 'Ticker',
    'Company Name', 'Current Price', 'Today %', '5 Day %', '1 Month %',
    '6 Month %', '1 Year %', '5 Year %', 'All-Time %', 'Daily Volume',
    'Average Volume (30D)', 'Volume Spike %', 'News Mentions',
    'Social Media Mentions', 'Sentiment', 'Buzz Score',
    'Key Reason for Ranking', 'Last Updated']);
  dashFormatting_(dash);

  // ── Alerts_Log / Daily_History ──────────────────────────────
  ensure_(ss, SHEETS.ALERTS, ['Timestamp', 'Ticker', 'Alert Type',
    'Channels', 'Details']);
  ensure_(ss, SHEETS.HISTORY, ['Date', 'Ticker', 'Social Mentions',
    'News Mentions', 'Total Mentions', 'Avg Sentiment']);

  // ── Settings (only fills missing keys; keeps your values) ───
  seedKeyValue_(ss, SHEETS.SETTINGS,
    ['Setting', 'Value', 'What it does'], [
    ['Email Recipient', '', 'Where alert + summary emails go'],
    ['SMS Recipient', '', 'Phone number, e.g. +14155551234 (Twilio) '],
    ['SMS Method', 'none', 'none / twilio / email_gateway / chat_webhook'],
    ['SMS Email Gateway Address', '', 'e.g. 4155551234@vtext.com (carrier email-to-SMS)'],
    ['Chat Webhook URL', '', 'Google Chat space webhook (alternative to SMS)'],
    ['Refresh Frequency (hours)', 4, 'How often the automatic scan runs (1/2/4/6/8/12)'],
    ['Daily Email Hour (0-23)', 17, 'When the daily summary email is sent'],
    ['Weekly Email Day', 'FRIDAY', 'Day for the weekly summary'],
    ['Weekly Email Hour', 17, 'Hour for the weekly summary'],
    ['Volume Spike Alert Threshold (%)', 100, 'Alert when volume is this % ABOVE the 30-day avg (100 = 2x)'],
    ['Social Spike Alert Threshold (%)', 150, 'Alert when mentions grew this % vs yesterday'],
    ['Social Spike Min Mentions', 25, 'Growth alert also needs at least this many mentions'],
    ['Weight: Social Mentions (%)', 25, 'Buzz Score weightings — must total 100'],
    ['Weight: Mention Growth (%)', 10, ''],
    ['Weight: News (%)', 20, ''],
    ['Weight: Sentiment (%)', 10, ''],
    ['Weight: Volume Spike (%)', 25, ''],
    ['Weight: Price Momentum (%)', 10, ''],
    ['Enable Daily Summary', true, 'Checkbox toggles'],
    ['Enable Weekly Summary', false, ''],
    ['Enable Immediate Social Alerts', true, ''],
    ['Enable Immediate Volume Alerts', true, ''],
    ['Enable Immediate Combined Alerts', true, ''],
    ['Source: Google News', true, 'Keyless. Aggregates CNBC, MarketWatch, Bloomberg, etc.'],
    ['Source: Yahoo Finance RSS', true, 'Keyless per-ticker headlines'],
    ['Source: Finnhub News', true, 'Needs free key on API_Config'],
    ['Source: StockTwits', true, 'Keyless'],
    ['Source: Reddit', true, 'Best with free Reddit app keys on API_Config'],
    ['Source: YouTube', false, 'Needs YouTube Data API key'],
    ['Source: Twitter/X', false, 'Needs PAID X API bearer token'],
    ['History Retention (days)', 60, 'Older News/Social/History rows are pruned'],
  ]);
  markCheckboxRows_(ss.getSheetByName(SHEETS.SETTINGS));

  // ── API_Config ──────────────────────────────────────────────
  seedKeyValue_(ss, SHEETS.API,
    ['Provider', 'Key / Value', 'Where to get it', 'Needed for'], [
    ['Finnhub API Key', '', 'finnhub.io (free tier)', 'Company news + company names'],
    ['Twelve Data API Key', '', 'twelvedata.com (free tier)', 'Optional price-history fallback'],
    ['YouTube API Key', '', 'console.cloud.google.com', 'Optional finance-video mentions'],
    ['Reddit Client ID', '', 'reddit.com/prefs/apps (script app, free)', 'Reliable Reddit access'],
    ['Reddit Client Secret', '', 'same page as above', ''],
    ['Reddit User Agent', 'StockPulse/1.0 by your_username', 'any descriptive string', ''],
    ['Reddit Subreddits', 'wallstreetbets,stocks,investing,StockMarket,options', 'comma separated', ''],
    ['Twitter Bearer Token', '', 'developer.x.com (PAID tier)', 'Optional tweet mentions'],
    ['Twilio Account SID', '', 'twilio.com', 'SMS alerts (if SMS Method = twilio)'],
    ['Twilio Auth Token', '', '', ''],
    ['Twilio From Number', '', 'your Twilio phone number', ''],
  ]);

  // ── README + hidden calc sheet ──────────────────────────────
  writeReadme_(ss);
  var calc = ss.getSheetByName(SHEETS.CALC) || ss.insertSheet(SHEETS.CALC);
  calc.hideSheet();

  // Tab order + colors
  const order = [SHEETS.README, SHEETS.DASHBOARD, SHEETS.WATCHLIST,
    SHEETS.MARKET, SHEETS.NEWS, SHEETS.SOCIAL, SHEETS.ALERTS,
    SHEETS.HISTORY, SHEETS.SETTINGS, SHEETS.API];
  order.forEach(function (name, i) {
    const sh = ss.getSheetByName(name);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  ss.getSheetByName(SHEETS.DASHBOARD).setTabColor(AMBER);
  ss.setActiveSheet(ss.getSheetByName(SHEETS.README));
  toast_('Setup complete. Add tickers on Watchlist, then Refresh All Data.');
}

/** Creates a sheet if missing and (re)writes its header row + styling. */
function ensure_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground(INK)
    .setFontFamily('IBM Plex Mono');
  sh.setFrozenRows(1);
  return sh;
}

/** Seeds a key/value sheet, adding only rows whose key is missing. */
function seedKeyValue_(ss, name, headers, rows) {
  const sh = ensure_(ss, name, headers);
  const existing = {};
  const last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 1).getValues()
      .forEach(function (r) { if (r[0]) existing[String(r[0]).trim()] = 1; });
  }
  const add = rows.filter(function (r) { return !existing[r[0]]; });
  if (add.length) {
    sh.getRange(sh.getLastRow() + 1, 1, add.length, headers.length)
      .setValues(add.map(function (r) {
        while (r.length < headers.length) r.push('');
        return r;
      }));
  }
  sh.setColumnWidth(1, 260).setColumnWidth(2, 220).setColumnWidth(3, 380);
  sh.getRange('C2:D100').setFontColor(MUTED);
}

/** Turns boolean Settings values into real checkboxes. */
function markCheckboxRows_(sh) {
  const vals = sh.getDataRange().getValues();
  for (var i = 1; i < vals.length; i++) {
    if (vals[i][1] === true || vals[i][1] === false) {
      sh.getRange(i + 1, 2).insertCheckboxes()
        .setValue(vals[i][1] === true);
    }
  }
}

/** Dashboard number formats + conditional color rules (set once). */
function dashFormatting_(sh) {
  sh.getRange('D2:D200').setNumberFormat('$#,##0.00');
  sh.getRange('E2:K200').setNumberFormat('+0.0"%";-0.0"%";0.0"%"');
  sh.getRange('L2:M200').setNumberFormat('#,##0');
  sh.getRange('N2:N200').setNumberFormat('+0"%";-0"%";0"%"');
  sh.getRange('R2:R200').setNumberFormat('0.0');
  sh.setColumnWidth(19, 340);

  const rules = [];
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(0).setFontColor('#1E8E5A')
    .setRanges([sh.getRange('E2:K200'), sh.getRange('N2:N200')]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0).setFontColor('#C4302B')
    .setRanges([sh.getRange('E2:K200'), sh.getRange('N2:N200')]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpoint('#FFFFFF').setGradientMaxpoint(AMBER)
    .setRanges([sh.getRange('R2:R200')]).build());
  sh.setConditionalFormatRules(rules);
}

/** Writes the in-sheet user manual. */
function writeReadme_(ss) {
  const sh = ensure_(ss, SHEETS.README, ['StockPulse — how to use this workbook']);
  sh.getRange('A1').setFontSize(14);
  const lines = [
    [''],
    [DISCLAIMER],
    [''],
    ['GETTING STARTED'],
    ['1. Watchlist tab: enter tickers in column A (one per row). Check "Active" to include a ticker in scans.'],
    ['2. Settings tab: enter your email in "Email Recipient". Adjust thresholds and Buzz Score weights if you like (weights must total 100).'],
    ['3. API_Config tab (optional but recommended): a free Finnhub key adds curated news and auto-fills company names; free Reddit app keys make Reddit collection reliable. Everything else works with no keys.'],
    ['4. Menu bar > Stock Monitor > Refresh All Data. First run takes 1-3 minutes.'],
    ['5. Menu bar > Stock Monitor > Install Triggers to automate scans and the daily/weekly summary emails.'],
    [''],
    ['WHAT EACH TAB DOES'],
    ['Dashboard — active tickers ranked by Buzz Score, with price performance, volume vs average, mention counts, sentiment, and a plain-English reason for each rank. Use Data > Create a filter to sort by any column.'],
    ['Watchlist — your tickers plus per-ticker alert switches (Alert Enabled must be on for a ticker to trigger immediate alerts; Email/SMS choose the channel).'],
    ['Market_Data — live GOOGLEFINANCE price/volume plus script-computed period returns and 5/30/90-day volume averages. "Data Status" shows "OK" or explains what is missing (e.g. an invalid ticker).'],
    ['News_Data / Social_Data — every deduplicated headline and post collected, with source, link, and sentiment. Filter by ticker to read the raw items behind the counts.'],
    ['Daily_History — one row per ticker per day with mention counts; this is how "mention growth vs yesterday" is computed. Growth reads 0% until you have two days of history.'],
    ['Alerts_Log — every alert sent, when, and through which channel. Also enforces the one-alert-per-ticker-per-type-per-day cooldown.'],
    ['Settings / API_Config — all knobs and keys. No API keys are hard-coded in the script.'],
    [''],
    ['HOW THE BUZZ SCORE WORKS'],
    ['Six components, each scored 0-100, combined with the weights on Settings:'],
    ['- Social Mentions and News: log-scaled mention counts compared across your watchlist (relative attention).'],
    ['- Mention Growth: today vs yesterday, compared across the watchlist.'],
    ['- Sentiment: 50 = neutral, 100 = strongly positive, 0 = strongly negative (word-lexicon scoring, plus StockTwits bull/bear tags).'],
    ['- Volume Spike: 50 at normal volume, 100 at 2x the 30-day average.'],
    ['- Price Momentum: blend of today (50%), 5-day (30%) and 1-month (20%) moves; +10% blended = 100.'],
    ['The "Key Reason" column names the two components that contributed most.'],
    [''],
    ['ALERTS'],
    ['Immediate alerts fire at most once per ticker per type per day: social spike (mention growth over threshold with a minimum count), volume spike (over the 30-day-average threshold), and combined spike when both happen together. Daily and weekly summary emails send the full ranking table.'],
    ['SMS options: Twilio (fill API_Config), your carrier email-to-SMS gateway (set the gateway address in Settings), or a Google Chat webhook.'],
    [''],
    ['TROUBLESHOOTING'],
    ['Invalid ticker: Market_Data "Data Status" says "No GOOGLEFINANCE data" — check the symbol on google.com/finance.'],
    ['No news/social counts: check the Source toggles on Settings and keys on API_Config; sources without keys are skipped silently.'],
    ['Emails not arriving: run Stock Monitor > Send Test Email; check spam; confirm Email Recipient on Settings.'],
    ['Slow first refresh: GOOGLEFINANCE history loads asynchronously; later refreshes are faster.'],
  ];
  sh.getRange(2, 1, lines.length, 1).setValues(lines).setWrap(true);
  sh.setColumnWidth(1, 900);
}
