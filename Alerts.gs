/**
 * StockPulse for Google Sheets — Alerts.gs
 * ---------------------------------------------------------------
 * Immediate alerts (checked after every full refresh):
 *   social_spike   mention growth >= threshold AND count >= minimum
 *   volume_spike   volume >= threshold % above the 30-day average
 *   combined_spike both at once (sent INSTEAD of the two singles)
 * Each fires at most once per ticker per type per day (Alerts_Log
 * is the cooldown record). A ticker must have "Alert Enabled"
 * checked on the Watchlist to alert at all; the Email/SMS checkboxes
 * pick its channels.
 *
 * Scheduled: sendDailySummary / sendWeeklySummary (trigger-driven).
 */

/** Runs the three spike checks against fresh dashboard rows. */
function checkImmediateAlerts_(rows) {
  if (!rows || !rows.length) return;
  const s = getSettings_();
  const growThresh = Number(s['Social Spike Alert Threshold (%)']) || 150;
  const minMentions = Number(s['Social Spike Min Mentions']) || 25;
  const volThresh = Number(s['Volume Spike Alert Threshold (%)']) || 100;

  rows.forEach(function (r) {
    if (!r.w.alert) return;   // per-ticker master switch on the Watchlist

    const socialHit = r.growth >= growThresh && r.social >= minMentions;
    const volumeHit = isFinite(Number(r.spikePct)) && r.spikePct !== '' &&
      Number(r.spikePct) >= volThresh;

    if (socialHit && volumeHit && isOn_(s['Enable Immediate Combined Alerts'])) {
      fireAlert_(r, 'combined_spike',
        'Social mentions grew ' + fmtPct_(r.growth) + ' vs yesterday AND ' +
        'volume is ' + fmtPct_(r.spikePct) + ' above its 30-day average — ' +
        'attention and trading are spiking together.');
    } else if (socialHit && isOn_(s['Enable Immediate Social Alerts'])) {
      fireAlert_(r, 'social_spike',
        'Social mentions grew ' + fmtPct_(r.growth) + ' vs yesterday (' +
        r.social + ' mentions today), above your ' + growThresh +
        '% threshold.');
    } else if (volumeHit && isOn_(s['Enable Immediate Volume Alerts'])) {
      fireAlert_(r, 'volume_spike',
        'Trading volume is ' + fmtPct_(r.spikePct) + ' above the 30-day ' +
        'average, over your ' + volThresh + '% threshold.');
    }
  });
}

/** Builds the alert body (all fields from the spec) and delivers it. */
function fireAlert_(r, type, why) {
  if (alreadyAlertedToday_(r.ticker, type)) return;
  const subject = 'StockPulse ' + type.replace('_', ' ') + ': ' + r.ticker;
  const body = [
    'Ticker:          ' + r.ticker + (r.w.name ? ' (' + r.w.name + ')' : ''),
    'Current price:   ' + (isFinite(r.price) ? '$' + r.price : 'n/a'),
    'Move today:      ' + fmtPct_(r.d1pct),
    'Volume spike:    ' + (r.spikePct === '' ? 'n/a'
      : fmtPct_(r.spikePct) + ' vs 30-day average'),
    'Social mentions: ' + r.social + ' (' + fmtPct_(r.growth) +
      ' vs yesterday)',
    'News mentions:   ' + r.news,
    'Buzz rank:       #' + r.rank + ' (score ' + r.buzz + ')',
    'Sentiment:       ' + r.sentiment,
    'Top headline:    ' + (r.topHeadline || 'none collected'),
    '',
    'Why this alert:  ' + why,
    '',
    DISCLAIMER,
  ].join('\n');
  deliver_(subject, body, r.w, type, r.ticker);
}

/** Sends through the channels enabled for this ticker + Settings. */
function deliver_(subject, body, w, type, ticker) {
  const s = getSettings_();
  const channels = [];
  if (w.email && s['Email Recipient']) {
    try {
      MailApp.sendEmail(s['Email Recipient'], subject, body);
      channels.push('email');
    } catch (e) { Logger.log('Email failed: ' + e); }
  }
  if (w.sms && sendSms_(subject + '\n' + body.split('\n\n')[0], s)) {
    channels.push('sms:' + s['SMS Method']);
  }
  logAlert_(ticker, type, channels.join(',') || 'none (no channel enabled)',
    subject);
}

/**
 * SMS via the method chosen on Settings:
 *   twilio         REST API call with API_Config credentials
 *   email_gateway  email to the carrier's email-to-SMS address
 *   chat_webhook   POST to a Google Chat space webhook
 */
function sendSms_(text, s) {
  const method = String(s['SMS Method'] || 'none').toLowerCase();
  try {
    if (method === 'twilio') {
      const k = getApiKeys_();
      if (!k['Twilio Account SID']) return false;
      const res = UrlFetchApp.fetch(
        'https://api.twilio.com/2010-04-01/Accounts/' +
        k['Twilio Account SID'] + '/Messages.json', {
          method: 'post',
          payload: { To: String(s['SMS Recipient'] || ''),
            From: k['Twilio From Number'], Body: text.slice(0, 1500) },
          headers: { Authorization: 'Basic ' + Utilities.base64Encode(
            k['Twilio Account SID'] + ':' + k['Twilio Auth Token']) },
          muteHttpExceptions: true,
        });
      return res.getResponseCode() < 300;
    }
    if (method === 'email_gateway' && s['SMS Email Gateway Address']) {
      MailApp.sendEmail(s['SMS Email Gateway Address'], '',
        text.slice(0, 300));   // gateways truncate; keep it short
      return true;
    }
    if (method === 'chat_webhook' && s['Chat Webhook URL']) {
      UrlFetchApp.fetch(s['Chat Webhook URL'], {
        method: 'post', contentType: 'application/json',
        payload: JSON.stringify({ text: text }),
        muteHttpExceptions: true,
      });
      return true;
    }
  } catch (e) { Logger.log('SMS failed (' + method + '): ' + e); }
  return false;
}

/** True if this ticker already got this alert type today. */
function alreadyAlertedToday_(ticker, type) {
  const sh = sheet_(SHEETS.ALERTS);
  const last = sh.getLastRow();
  if (last < 2) return false;
  const todayStr = today_();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const vals = sh.getRange(Math.max(2, last - 300), 1,
    Math.min(301, last - 1), 3).getValues();   // recent rows are enough
  return vals.some(function (r) {
    const d = r[0] instanceof Date
      ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]).slice(0, 10);
    return d === todayStr && String(r[1]) === ticker && String(r[2]) === type;
  });
}

/** Appends one row to Alerts_Log. */
function logAlert_(ticker, type, channels, details) {
  appendRows_(SHEETS.ALERTS, [[new Date(), ticker, type, channels, details]]);
}

// ── Scheduled summaries (installed by installTriggers) ───────────
function sendDailySummary() {
  const s = getSettings_();
  if (!isOn_(s['Enable Daily Summary']) || !s['Email Recipient']) return;
  refreshAllDataQuiet_();   // make sure the summary reflects today
  MailApp.sendEmail(s['Email Recipient'],
    'StockPulse daily summary — ' + today_(), summaryBody_());
  logAlert_('ALL', 'daily_summary', 'email', 'Daily summary sent');
}

function sendWeeklySummary() {
  const s = getSettings_();
  if (!isOn_(s['Enable Weekly Summary']) || !s['Email Recipient']) return;
  MailApp.sendEmail(s['Email Recipient'],
    'StockPulse weekly summary — week ending ' + today_(), summaryBody_());
  logAlert_('ALL', 'weekly_summary', 'email', 'Weekly summary sent');
}

/** Full refresh without toasts (safe inside triggers). */
function refreshAllDataQuiet_() {
  try { refreshMarketData(); refreshNewsData(); refreshSocialData();
    checkImmediateAlerts_(updateDashboard()); } catch (e) {
    Logger.log('Quiet refresh failed: ' + e);
  }
}

/** Plain-text ranking table from the current Dashboard. */
function summaryBody_() {
  const sh = sheet_(SHEETS.DASHBOARD);
  const last = sh.getLastRow();
  const lines = ['StockPulse ranking', '----------------------------------'];
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 19).getValues().forEach(function (r) {
      lines.push('#' + r[0] + ' ' + pad_(r[1], 6) +
        ' buzz ' + pad_(r[17], 5) +
        ' | $' + r[3] + ' ' + fmtPct_(r[4]) +
        ' | ' + r[15] + ' social / ' + r[14] + ' news | ' + r[16]);
      lines.push('      ' + r[18]);
    });
  } else {
    lines.push('(no dashboard data — run Refresh All Data)');
  }
  lines.push('', DISCLAIMER);
  return lines.join('\n');
}

function fmtPct_(x) {
  const n = Number(x);
  if (!isFinite(n)) return 'n/a';
  return (n >= 0 ? '+' : '') + Math.round(n * 10) / 10 + '%';
}
function pad_(v, n) { return (String(v) + '      ').slice(0, n); }
