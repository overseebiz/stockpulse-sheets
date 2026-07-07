/**
 * StockPulse for Google Sheets — Main.gs
 * ---------------------------------------------------------------
 * Entry points: custom menu, full-refresh orchestration, triggers.
 *
 * INSTALL ORDER (see SETUP_GUIDE.md):
 *   1. Paste all .gs files into Extensions > Apps Script
 *   2. Run setupSheets() once (from Setup.gs) and authorize
 *   3. Add tickers on the Watchlist tab, keys on API_Config
 *   4. Menu: Stock Monitor > Refresh All Data
 *   5. Menu: Stock Monitor > Install Triggers (for automation)
 *
 * DISCLAIMER: informational only — never provides buy/sell advice.
 */

/** Builds the custom menu every time the spreadsheet opens. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Stock Monitor')
    .addItem('Refresh All Data', 'refreshAllData')
    .addSeparator()
    .addItem('Refresh Market Data', 'refreshMarketData')
    .addItem('Refresh News', 'refreshNewsData')
    .addItem('Refresh Social Media', 'refreshSocialData')
    .addItem('Update Dashboard Only', 'updateDashboard')
    .addSeparator()
    .addItem('Send Test Email', 'sendTestEmail')
    .addItem('Open Settings', 'openSettings')
    .addSeparator()
    .addItem('Initial Setup (create sheets)', 'setupSheets')
    .addItem('Install Triggers (automation)', 'installTriggers')
    .addToUi();
}

/**
 * Full pipeline: market -> news -> social -> dashboard -> alerts.
 * Also the function run by the time-driven refresh trigger.
 */
function refreshAllData() {
  const t0 = Date.now();
  refreshMarketData();
  refreshNewsData();
  refreshSocialData();
  const rows = updateDashboard();     // also writes Daily_History
  checkImmediateAlerts_(rows);
  pruneOldRows_();                    // keep sheets within retention window
  toast_('Full refresh done in ' + Math.round((Date.now() - t0) / 1000) + 's');
}

/** Jumps the user to the Settings tab (menu convenience). */
function openSettings() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  if (sh) SpreadsheetApp.getActive().setActiveSheet(sh);
}

/** Sends a sample alert email so the user can verify delivery. */
function sendTestEmail() {
  const s = getSettings_();
  if (!s['Email Recipient']) {
    toast_('Set "Email Recipient" on the Settings tab first.');
    return;
  }
  const body = [
    'This is a StockPulse test alert. If you can read this, email',
    'delivery is working.',
    '',
    'Ticker:          TEST',
    'Current price:   $123.45',
    'Move today:      +4.20%',
    'Volume spike:    +140% vs 30-day average',
    'Social mentions: 87 (+210% vs yesterday)',
    'News mentions:   12',
    'Sentiment:       positive',
    'Top headline:    Example headline for the test alert',
    '',
    'Why: this is only a test triggered from the Stock Monitor menu.',
    '',
    DISCLAIMER,
  ].join('\n');
  MailApp.sendEmail(s['Email Recipient'], 'StockPulse test alert', body);
  toast_('Test email sent to ' + s['Email Recipient']);
}

/**
 * Installs the three time-driven triggers based on Settings:
 *   - refreshAllData every N hours (snapped to 1/2/4/6/8/12)
 *   - sendDailySummary at the configured hour, every day
 *   - sendWeeklySummary on the configured day + hour
 * Re-running replaces existing StockPulse triggers (safe to repeat).
 */
function installTriggers() {
  const mine = ['refreshAllData', 'sendDailySummary', 'sendWeeklySummary'];
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (mine.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });

  const s = getSettings_();
  const allowed = [1, 2, 4, 6, 8, 12];
  const want = Number(s['Refresh Frequency (hours)']) || 4;
  const every = allowed.reduce(function (a, b) {
    return Math.abs(b - want) < Math.abs(a - want) ? b : a;
  });
  ScriptApp.newTrigger('refreshAllData').timeBased().everyHours(every).create();

  ScriptApp.newTrigger('sendDailySummary').timeBased().everyDays(1)
    .atHour(Number(s['Daily Email Hour (0-23)']) || 17).create();

  const days = {
    MONDAY: ScriptApp.WeekDay.MONDAY, TUESDAY: ScriptApp.WeekDay.TUESDAY,
    WEDNESDAY: ScriptApp.WeekDay.WEDNESDAY, THURSDAY: ScriptApp.WeekDay.THURSDAY,
    FRIDAY: ScriptApp.WeekDay.FRIDAY, SATURDAY: ScriptApp.WeekDay.SATURDAY,
    SUNDAY: ScriptApp.WeekDay.SUNDAY,
  };
  const day = days[String(s['Weekly Email Day'] || 'FRIDAY').toUpperCase()] ||
    ScriptApp.WeekDay.FRIDAY;
  ScriptApp.newTrigger('sendWeeklySummary').timeBased().onWeekDay(day)
    .atHour(Number(s['Weekly Email Hour']) || 17).create();

  toast_('Triggers installed: refresh every ' + every + 'h, daily summary at ' +
    (s['Daily Email Hour (0-23)'] || 17) + ':00.');
}
