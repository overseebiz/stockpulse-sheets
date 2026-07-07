/**
 * StockPulse — Triggers_v2.gs
 * ---------------------------------------------------------------
 * UPGRADE: run scans at SPECIFIC clock times instead of
 * "every N hours".
 *
 * INSTALL (3 steps):
 *   1. In the Apps Script editor, add this file (+ > Script,
 *      name it Triggers_v2), then DELETE the old installTriggers()
 *      function from Main.gs so there is only one definition.
 *   2. On the Settings tab, add these rows anywhere in column A/B:
 *        Scan Times (HH:MM, comma separated) | 06:35, 09:30, 12:45, 16:10
 *        Daily Email Time (HH:MM)            | 17:05
 *        Skip Weekend Scans                  | TRUE   (make it a checkbox)
 *      (If you skip a row, sensible defaults apply, and the old
 *       "Daily Email Hour (0-23)" row still works as a fallback.)
 *   3. Menu: Stock Monitor > Install Triggers (re-run any time you
 *      change the times — old StockPulse triggers are replaced).
 *
 * ACCURACY: Google fires atHour().nearMinute() triggers within
 * about +/-15 minutes of the requested time, in the SCRIPT
 * project's timezone (Apps Script editor > Project Settings >
 * Time zone — set it to your local zone). If you truly need
 * to-the-minute precision, see enableExactDailyScan() at the
 * bottom, which self-reschedules a one-off trigger and lands
 * within ~1 minute.
 */

/** Trigger handler: honors the weekend switch, then runs the scan. */
function scheduledScan() {
  const s = getSettings_();
  if (isOn_(s['Skip Weekend Scans'])) {
    const day = new Date().getDay();          // 0 = Sunday, 6 = Saturday
    if (day === 0 || day === 6) {
      Logger.log('Weekend — scan skipped per Settings.');
      return;
    }
  }
  refreshAllData();
}

/** REPLACEMENT for the installTriggers() in Main.gs. */
function installTriggers() {
  // Remove every trigger this project previously installed
  const mine = ['refreshAllData', 'scheduledScan', 'sendDailySummary',
    'sendWeeklySummary', 'rearmExactScan_'];
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (mine.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });

  const s = getSettings_();

  // ── Scans at the specific times listed on Settings ───────────
  const scanTimes = parseTimes_(
    s['Scan Times (HH:MM, comma separated)'] || '07:00, 10:00, 13:00, 16:00');
  scanTimes.forEach(function (t) {
    ScriptApp.newTrigger('scheduledScan').timeBased()
      .everyDays(1).atHour(t.h).nearMinute(t.m).create();
  });

  // ── Daily summary: "Daily Email Time (HH:MM)" wins; falls back
  //    to the original "Daily Email Hour (0-23)" row ─────────────
  const dailyStr = s['Daily Email Time (HH:MM)'] ||
    ((s['Daily Email Hour (0-23)'] || 17) + ':05');
  const daily = parseTimes_(String(dailyStr))[0] || { h: 17, m: 5 };
  ScriptApp.newTrigger('sendDailySummary').timeBased()
    .everyDays(1).atHour(daily.h).nearMinute(daily.m).create();

  // ── Weekly summary (unchanged: day + hour) ───────────────────
  const days = {
    MONDAY: ScriptApp.WeekDay.MONDAY, TUESDAY: ScriptApp.WeekDay.TUESDAY,
    WEDNESDAY: ScriptApp.WeekDay.WEDNESDAY,
    THURSDAY: ScriptApp.WeekDay.THURSDAY, FRIDAY: ScriptApp.WeekDay.FRIDAY,
    SATURDAY: ScriptApp.WeekDay.SATURDAY, SUNDAY: ScriptApp.WeekDay.SUNDAY,
  };
  const day = days[String(s['Weekly Email Day'] || 'FRIDAY').toUpperCase()] ||
    ScriptApp.WeekDay.FRIDAY;
  ScriptApp.newTrigger('sendWeeklySummary').timeBased().onWeekDay(day)
    .atHour(Number(s['Weekly Email Hour']) || 17).create();

  toast_('Triggers installed. Scans at: ' + scanTimes.map(function (t) {
    return pad2_(t.h) + ':' + pad2_(t.m);
  }).join(', ') + ' (+/-15 min, script timezone). Daily email ~' +
    pad2_(daily.h) + ':' + pad2_(daily.m) + '.');
}

/** "06:35, 9:30,16:10" -> [{h:6,m:35},{h:9,m:30},{h:16,m:10}] */
function parseTimes_(str) {
  return String(str).split(',')
    .map(function (x) { return x.trim(); })
    .filter(String)
    .map(function (x) {
      const parts = x.split(':');
      const h = Math.max(0, Math.min(23, parseInt(parts[0], 10) || 0));
      const m = Math.max(0, Math.min(59, parseInt(parts[1] || '0', 10) || 0));
      return { h: h, m: m };
    });
}

function pad2_(n) { return ('0' + n).slice(-2); }

// ─────────────────────────────────────────────────────────────────
// OPTIONAL: to-the-minute precision (only if +/-15 min isn't enough)
// ---------------------------------------------------------------
// Run enableExactDailyScan() ONCE from the editor. It arms a one-off
// trigger for the next occurrence of EXACT_SCAN_TIME; each run then
// re-arms itself for tomorrow. Runs land within ~1 minute of target.
// To stop it, delete the rearmExactScan_ trigger under Triggers.
// ─────────────────────────────────────────────────────────────────
var EXACT_SCAN_TIME = '06:30';   // edit, script-project timezone

function enableExactDailyScan() {
  armExact_(false);
  toast_('Exact daily scan armed for ' + EXACT_SCAN_TIME + '.');
}

function rearmExactScan_() {
  try { scheduledScan(); } finally { armExact_(true); }
}

function armExact_(forceTomorrow) {
  // Clear any previous one-off so re-running never stacks triggers
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'rearmExactScan_') ScriptApp.deleteTrigger(t);
  });
  const t = parseTimes_(EXACT_SCAN_TIME)[0];
  const next = new Date();
  next.setHours(t.h, t.m, 0, 0);
  if (forceTomorrow || next.getTime() <= Date.now()) {
    next.setDate(next.getDate() + 1);
  }
  ScriptApp.newTrigger('rearmExactScan_').timeBased().at(next).create();
}
