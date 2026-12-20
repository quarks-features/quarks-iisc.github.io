var NOTIFY_CONFIG = {SHEET: 'Validated',
  TIMEZONE: 'Asia/Kolkata',
  HUB_PATH: '/student-hub/',
  LEAD_MIN: 0,
  GRACE_MIN: 30,
  NOTIFY_ON_CANCEL: true};
var NTF_REMINDER_HEADER = 'Reminder Sent';
function notifyNewEvent_(data, club, annId, isNew) {
  if (!isNew) return;
  try {ntfSend_({title: 'New event: ' + data.title,
      body: ntfDetails_(club, data.dateISO, data.time, data.venue),
      url: NOTIFY_CONFIG.HUB_PATH,
      tag: 'new-' + annId,
      ttl: 86400});} 
  catch (err) {ntfFailed_('New-event notification failed', annId, err);}}
function notifyCancelled_(title, club, reason, annId) {
  if (!NOTIFY_CONFIG.NOTIFY_ON_CANCEL) return;
  try {ntfSend_({title: 'Cancelled: ' + title,
      body: [club, reason].filter(String).join(' · '),
      url: NOTIFY_CONFIG.HUB_PATH,
      tag: 'cancel-' + annId,
      ttl: 86400});} 
  catch (err) {ntfFailed_('Cancellation notification failed', annId, err);}}
function installReminderTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'sendStartReminders') {ScriptApp.deleteTrigger(trigger);}});
  ScriptApp.newTrigger('sendStartReminders').timeBased().everyMinutes(5).create();}
function sendStartReminders() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {var sheet = ntfSpreadsheet_().getSheetByName(NOTIFY_CONFIG.SHEET);
    if (!sheet || sheet.getLastRow() < 2) return;
    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(ntfNorm_);
    var reminderCol = headers.indexOf(ntfNorm_(NTF_REMINDER_HEADER));
    if (reminderCol < 0) {reminderCol = lastCol;
      sheet.getRange(1, reminderCol + 1).setValue(NTF_REMINDER_HEADER).setFontColor('#888888');
      headers.push(ntfNorm_(NTF_REMINDER_HEADER));
      lastCol++;}
    var col = {id: headers.indexOf('announcement id'),
      title: headers.indexOf('announcement title'),
      club: headers.indexOf('club name'),
      date: headers.indexOf('date'),
      time: headers.indexOf('time'),
      venue: headers.indexOf('venue'),
      status: headers.indexOf('announcement status'),
      reminder: reminderCol};
    if (col.title < 0 || col.date < 0 || col.time < 0 || col.status < 0) {throw new Error('The ' + NOTIFY_CONFIG.SHEET + ' tab is missing a column (Announcement Title, Date, Time or Announcement Status).');}
    var shown = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getDisplayValues();
    var due = ntfDue_(shown, col, Date.now(), NOTIFY_CONFIG);
    due.forEach(function(event) {
      try {var report = ntfSend_({title: 'Starting now: ' + event.title,
          body: ntfDetails_(event.club, event.dateISO, event.time, event.venue),
          url: NOTIFY_CONFIG.HUB_PATH,
          tag: 'start-' + (event.annId || event.rowNum),
          ttl: 3600});
        if (report) {sheet.getRange(event.rowNum, reminderCol + 1).setNumberFormat('@').setValue(event.startKey);}} 
      catch (err) {ntfFailed_('Start reminder failed', event.annId, err);}});} 
      finally {lock.releaseLock();}}
function ntfDue_(rows, col, now, cfg) {
  var due = [];
  rows.forEach(function(row, i) {var cell = function(index) {return index >= 0 ? String(row[index] || '').trim() : '';};
    if (cell(col.status).toLowerCase() !== 'published') return;
    var title = cell(col.title);
    var dateISO = ntfDateKey_(cell(col.date), cfg.TIMEZONE);
    var time = ntfTimeKey_(cell(col.time));
    if (!title || !dateISO || !time) return;
    var startKey = dateISO + ' ' + time;
    var start = Utilities.parseDate(startKey, cfg.TIMEZONE, 'yyyy-MM-dd HH:mm').getTime();
    if (now < start - cfg.LEAD_MIN * 60000 || now > start + cfg.GRACE_MIN * 60000) return;
    if (cell(col.reminder) === startKey) return;
    due.push({rowNum: i + 2,
      annId: cell(col.id),
      title: title,
      club: cell(col.club),
      dateISO: dateISO,
      time: time,
      venue: cell(col.venue),
      startKey: startKey});});
  return due;}
function ntfDetails_(club, dateISO, time, venue) {
  var parts = [club];
  var when = '';
  if (dateISO) {var day = Utilities.parseDate(dateISO + ' 12:00', NOTIFY_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
    when = Utilities.formatDate(day, NOTIFY_CONFIG.TIMEZONE, 'EEE d MMM') + (time ? ', ' + time : '');}
  parts.push(when, venue);
  return parts.filter(function(p) {
    return String(p || '').trim();}).join(' · ');}
function ntfSend_(message) {
  var props = PropertiesService.getScriptProperties();
  var url = props.getProperty('NOTIFY_URL');
  var secret = props.getProperty('NOTIFY_SECRET');
  if (!url || !secret) {console.log('notify: NOTIFY_URL / NOTIFY_SECRET are not set; nothing sent.');
    return null;}
  var response = UrlFetchApp.fetch(url, {method: 'post',
    contentType: 'application/json',
    headers: {Authorization: 'Bearer ' + secret},
    payload: JSON.stringify(message),
    muteHttpExceptions: true});
  var code = response.getResponseCode();
  if (code !== 200) {throw new Error('push-send returned HTTP ' + code + ': ' + String(response.getContentText()).slice(0, 200));}
  return JSON.parse(response.getContentText());}
function ntfFailed_(subject, annId, err) {
  var message = String(err && err.message || err);
  console.error(subject + ' (' + annId + '): ' + message);
  try {if (typeof notifyAdmins_ === 'function') {notifyAdmins_(subject, 'Announcement ' + annId + ':\n\n' + message);}} 
  catch (ignored) {}}
function ntfSpreadsheet_() {
  return typeof ss_ === 'function' ? ss_() : SpreadsheetApp.getActive();}
function ntfNorm_(value) {
  return String(value || '').trim().toLowerCase();}
function ntfDateKey_(text, tz) {
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
  if (!text) return '';
  var parsed = new Date(text);
  return isNaN(parsed.getTime()) ? '' : Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');}
function ntfTimeKey_(text) {
  var match = String(text).trim().match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*([ap]m)?$/i);
  if (!match) return '';
  var hour = parseInt(match[1], 10);
  var minute = match[2] ? parseInt(match[2], 10) : 0;
  var ampm = (match[3] || '').toLowerCase();
  if (minute > 59) return '';
  if (ampm) {
    if (hour < 1 || hour > 12) return '';
    if (ampm === 'pm' && hour < 12) hour += 12;
    if (ampm === 'am' && hour === 12) hour = 0;} 
  else if (hour > 23) {return '';}
  return (hour < 10 ? '0' : '') + hour + ':' + (minute < 10 ? '0' : '') + minute;}
