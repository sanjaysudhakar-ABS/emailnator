/**
 * Sending window, warm-up ramp and the daily counter.
 * All date arithmetic happens in CONFIG.TIMEZONE, not the script's locale.
 */

function inSendingWindow_() {
  var now = new Date();
  var dow = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, 'u')) % 7; // 1=Mon..7=Sun -> 0=Sun
  var hour = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, 'H'));
  if (CONFIG.SEND_DAYS.indexOf(dow) === -1) return false;
  return hour >= CONFIG.SEND_START_HOUR && hour <= CONFIG.SEND_END_HOUR;
}

/** Days elapsed since the first send, counted in the configured timezone. */
function daysSinceStart_() {
  var props = PropertiesService.getScriptProperties();
  var start = props.getProperty(PROP_START_DATE);
  var today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  if (!start) {
    start = today;
    props.setProperty(PROP_START_DATE, start);
  }
  var a = Date.UTC.apply(null, ymd_(start));
  var b = Date.UTC.apply(null, ymd_(today));
  return Math.floor((b - a) / 86400000) + 1;
}

function dailyCap_() {
  var days = daysSinceStart_();
  for (var i = 0; i < CONFIG.WARMUP.length; i++) {
    if (days <= CONFIG.WARMUP[i][0]) return CONFIG.WARMUP[i][1];
  }
  return CONFIG.WARMUP[CONFIG.WARMUP.length - 1][1];
}

function dailyKey_() {
  return PROP_DAILY_PREFIX + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function sentToday_() {
  return Number(PropertiesService.getScriptProperties().getProperty(dailyKey_()) || 0);
}

function bumpDailyCounter_() {
  var p = PropertiesService.getScriptProperties();
  p.setProperty(dailyKey_(), String(sentToday_() + 1));
}

/**
 * Adds N working days and lands on the start of the sending window.
 * Working days are whatever SEND_DAYS says, so changing the window changes
 * the follow-up schedule with it.
 */
function addBusinessDays_(fromDate, days) {
  var civil = Utilities.formatDate(fromDate, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  var parts = ymd_(civil);
  var cursor = new Date(Date.UTC(parts[0], parts[1], parts[2]));

  var added = 0;
  var guard = 0;
  while (added < Math.max(0, days) && guard++ < 400) {
    cursor = new Date(cursor.getTime() + 86400000);
    if (CONFIG.SEND_DAYS.indexOf(cursor.getUTCDay()) > -1) added++;
  }
  // A zero-day delay still has to land inside the window.
  if (days <= 0) {
    while (CONFIG.SEND_DAYS.indexOf(cursor.getUTCDay()) === -1 && guard++ < 400) {
      cursor = new Date(cursor.getTime() + 86400000);
    }
  }

  var dateStr = Utilities.formatDate(cursor, 'UTC', 'yyyy-MM-dd');
  return Utilities.parseDate(dateStr + ' ' + pad2_(CONFIG.SEND_START_HOUR) + ':00',
                             CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
}

function ymd_(dateStr) {
  var p = String(dateStr).split('-');
  return [Number(p[0]), Number(p[1]) - 1, Number(p[2])];
}

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

function resetDailyCounter() {
  applySettings_();
  PropertiesService.getScriptProperties().deleteProperty(dailyKey_());
  ui_().alert('Today\'s counter reset to zero.');
}

function resetWarmup() {
  applySettings_();
  var resp = ui_().alert(
    'Restart the warm-up ramp from today?\n\n' +
    'The daily cap goes back to ' + CONFIG.WARMUP[0][1] + ' and climbs again from there.',
    ui_().ButtonSet.YES_NO);
  if (resp !== ui_().Button.YES) return;
  PropertiesService.getScriptProperties().deleteProperty(PROP_START_DATE);
  ui_().alert('Warm-up ramp restarted.');
}
