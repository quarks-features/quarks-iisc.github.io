var CONFIG = {
  SPREADSHEET_ID: 'PASTE_SPREADSHEET_ID_HERE',  // the form-responses spreadsheet
  RESPONSES_SHEET: 'Form Responses 1',          // raw, untrusted form responses
  VALIDATED_SHEET: 'Validated',                 // read by the calendar script (must be the first tab)
  CONVENERS_SHEET: 'Conveners',                 // columns: Club | Email (one row per convener)
  REQUIRE_CONVENER: true,
  ADMIN_EMAILS: ['admin@example.com'],
  TIMEZONE: 'Asia/Kolkata',
  GITHUB: {
    OWNER: 'your-org',
    REPO: 'quarks',
    BRANCH: 'main',
    DIR: 'announcements'                        // adjust to Quarks' real structure
  }
};

// Form column names (case-insensitive). First match wins.
var F = {
  email:   ['email address', 'email'],
  club:    ['club name', 'club', 'category'],
  title:   ['title', 'announcement title'],
  date:    ['date', 'event date'],
  start:   ['start time', 'time'],
  end:     ['end time'],
  endDate: ['end date'],
  loc:     ['location', 'venue'],
  link:    ['link'],
  desc:    ['description'],
  cancel:  ['cancel this announcement?', 'cancel']
};

// Columns this script adds to the responses tab.
var HELPER = {
  annId:  'Announcement ID',
  path:   'Announcement Path',
  status: 'Status',
  error:  'Error'
};

// Headers of the Validated tab. Names match what the calendar script looks for.
var V_HEADERS = ['Title', 'Date', 'Start Time', 'End Time', 'End Date', 'Location',
                 'Club', 'Link', 'Description', 'Announcement ID', 'Calendar Event ID'];

/* ---------- setup (run once, in this order) ---------- */

function setupValidatedSheet() {
  var ss = ss_();
  var sh = ss.getSheetByName(CONFIG.VALIDATED_SHEET);
  if (!sh) sh = ss.insertSheet(CONFIG.VALIDATED_SHEET, 0);
  var width = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  V_HEADERS.forEach(function (h) {
    if (existing.indexOf(h.toLowerCase()) < 0) {
      var col = existing.filter(String).length + 1;
      existing.push(h.toLowerCase());
      sh.getRange(1, col).setValue(h).setFontWeight('bold');
    }
  });
  sh.setFrozenRows(1);
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1); // make it the first tab: the calendar script reads the first tab
}

function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss_()).onFormSubmit().create();
}

// Re-run any rows that ended in "Error" (e.g. after fixing a GitHub token problem).
function retryFailed() {
  var sheet = ss_().getSheetByName(CONFIG.RESPONSES_SHEET);
  var n = sheet.getLastRow();
  for (var r = 2; r <= n; r++) {
    var ctx = readRow_(sheet, r);
    if (/^error/i.test(String(ctx.vals[ctx.helpers.status] || ''))) {
      withLock_(function () { processRow_(sheet, r); });
    }
  }
}

/* ---------- entry point ---------- */

function onFormSubmit(e) {
  var sheet = e.range.getSheet();
  var row = e.range.getRow();
  withLock_(function () { processRow_(sheet, row); });
}

function ss_() { return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID); }

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { fn(); } finally { lock.releaseLock(); }
}

function processRow_(sheet, rowNum) {
  var ctx = readRow_(sheet, rowNum);
  try {
    handle_(ctx);
  } catch (err) {
    var msg = String(err && err.message || err);
    if (err && err.isRejection) {
      setStatus_(ctx, 'Rejected', msg);
      notifySubmitter_(ctx, msg);
    } else {
      setStatus_(ctx, 'Error', msg);
      notifyAdmins_('Quarks announcement failed (row ' + rowNum + ')',
        'Row ' + rowNum + ' failed:\n\n' + msg + '\n\n' + (err && err.stack || '') +
        '\n\nSheet: ' + ss_().getUrl());
    }
  }
}

/* ---------- main logic ---------- */

function handle_(ctx) {
  var email = String(pick_(ctx, F.email)).trim().toLowerCase();
  var club = String(pick_(ctx, F.club)).trim();

  // Authorisation first: before anything is created, edited or deleted.
  if (!email) reject_('No email on the response. The form must collect verified email addresses.');
  if (!club) reject_('No club selected.');
  if (CONFIG.REQUIRE_CONVENER && !isConvener_(club, email)) {
    reject_(email + ' is not listed as a convener of "' + club + '".');
  }

  var annId = String(ctx.vals[ctx.helpers.annId] || '');
  var path = String(ctx.vals[ctx.helpers.path] || '');

  // Delete requested
  if (/^\s*(yes|true|cancel|delete)/i.test(String(pick_(ctx, F.cancel, true)))) {
    remove_(ctx, annId, path);
    return;
  }

  // Validate everything before touching anything
  var d = parse_(ctx);

  if (!annId) annId = Utilities.getUuid().slice(0, 8);
  var isNew = !path;
  if (!path) path = CONFIG.GITHUB.DIR + '/' + d.dateISO + '-' + slug_(d.title) + '-' + annId + '.md';

  putFile_(path, buildMarkdown_(d, club, annId),
    (isNew ? 'Add' : 'Update') + ' announcement: ' + d.title + ' [' + club + ']');

  try {
    upsertValidatedRow_(annId, d, club);
  } catch (err) {
    if (isNew) { try { deleteFile_(path, 'Rollback announcement ' + annId); } catch (e2) {} }
    throw err;
  }

  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.annId + 1).setValue(annId);
  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.path + 1).setValue(path);
  setStatus_(ctx, 'Published', '');
}

function remove_(ctx, annId, path) {
  if (!annId && !path) { setStatus_(ctx, 'Nothing to delete', ''); return; }
  if (path) deleteFile_(path, 'Remove announcement ' + annId);
  if (annId) blankValidatedTitle_(annId); // calendar script deletes the event when Title is empty
  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.path + 1).setValue('');
  setStatus_(ctx, 'Deleted', '');
}

/* ---------- Validated tab (what the calendar script reads) ---------- */

function vSheet_() {
  var sh = ss_().getSheetByName(CONFIG.VALIDATED_SHEET);
  if (!sh) throw new Error('Validated tab missing. Run setupValidatedSheet() first.');
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) {
    return String(h).trim().toLowerCase();
  });
  var col = {};
  V_HEADERS.forEach(function (h) {
    var i = headers.indexOf(h.toLowerCase());
    if (i < 0) throw new Error('Validated tab is missing column "' + h + '". Run setupValidatedSheet().');
    col[h] = i + 1;
  });
  return { sh: sh, col: col };
}

function findValidatedRow_(v, annId) {
  var last = v.sh.getLastRow();
  if (last < 2) return 0;
  var ids = v.sh.getRange(2, v.col['Announcement ID'], last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === annId) return i + 2;
  return 0;
}

function upsertValidatedRow_(annId, d, club) {
  var v = vSheet_();
  var row = findValidatedRow_(v, annId) || (v.sh.getLastRow() + 1);
  // Plain-text values (yyyy/MM/dd, HH:mm) so Sheets doesn't reinterpret them.
  // The Calendar Event ID column is deliberately never written here (the calendar script owns it).
  var fields = {
    'Title': d.title,
    'Date': d.dateISO.replace(/-/g, '/'),
    'Start Time': d.start,
    'End Time': d.end,
    'End Date': d.endDateISO.replace(/-/g, '/'),
    'Location': d.location,
    'Club': club,
    'Link': d.link,
    'Description': d.desc,
    'Announcement ID': annId
  };
  Object.keys(fields).forEach(function (h) {
    v.sh.getRange(row, v.col[h]).setNumberFormat('@').setValue(fields[h]);
  });
}

function blankValidatedTitle_(annId) {
  var v = vSheet_();
  var row = findValidatedRow_(v, annId);
  if (row) v.sh.getRange(row, v.col['Title']).setValue('');
}

/* ---------- validation / parsing ---------- */

function parse_(ctx) {
  var title = String(pick_(ctx, F.title)).trim();
  if (!title) reject_('Title is required.');

  var dateISO = dateStr_(pick_(ctx, F.date), pick_(ctx, F.date, true));
  if (!dateISO) reject_('A valid date is required.');

  var startRaw = String(pick_(ctx, F.start, true)).trim();
  var endRaw = String(pick_(ctx, F.end, true)).trim();
  var start = startRaw ? timeStr_(startRaw) : '';
  var end = endRaw ? timeStr_(endRaw) : '';
  if (startRaw && !start) reject_('Could not read start time "' + startRaw + '".');
  if (endRaw && !end) reject_('Could not read end time "' + endRaw + '".');
  if (end && !start) reject_('End time given without a start time.');

  var endDateRaw = pick_(ctx, F.endDate);
  var endDateISO = (endDateRaw && dateStr_(endDateRaw, pick_(ctx, F.endDate, true))) || dateISO;
  if (endDateISO < dateISO) reject_('End date is before the start date.');

  var link = String(pick_(ctx, F.link)).trim();
  if (link && !/^https?:\/\//i.test(link)) reject_('Link must start with http:// or https://');

  return {
    title: title,
    dateISO: dateISO,
    endDateISO: endDateISO,
    start: start,
    end: end,
    location: String(pick_(ctx, F.loc)).trim(),
    link: link,
    desc: String(pick_(ctx, F.desc)).trim()
  };
}

function dateStr_(v, display) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  var s = String(display || v || '').trim();
  if (!s) return '';
  var d = new Date(s);
  return isNaN(d) ? '' : Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

// Parses the *displayed* text ("6:00 PM", "18:00", "18:00:00").
function timeStr_(s) {
  var m = String(s).trim().match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*([ap]m)?$/i);
  if (!m) return '';
  var h = parseInt(m[1], 10), min = m[2] ? parseInt(m[2], 10) : 0, ap = (m[3] || '').toLowerCase();
  if (h > 23 || min > 59) return '';
  if (ap === 'pm' && h < 12) h += 12;
  if (ap === 'am' && h === 12) h = 0;
  return (h < 10 ? '0' : '') + h + ':' + (min < 10 ? '0' : '') + min;
}

/* ---------- convener check ---------- */

function isConvener_(club, email) {
  var sh = ss_().getSheetByName(CONFIG.CONVENERS_SHEET);
  if (!sh) throw new Error('Missing "' + CONFIG.CONVENERS_SHEET + '" tab (columns: Club, Email).');
  var rows = sh.getDataRange().getValues().slice(1);
  var c = club.toLowerCase();
  return rows.some(function (r) {
    return String(r[0]).trim().toLowerCase() === c && String(r[1]).trim().toLowerCase() === email;
  });
}

/* ---------- Quarks announcement (GitHub) ---------- */

// Adjust to whatever format Quarks expects.
function buildMarkdown_(d, club, annId) {
  var q = function (s) { return JSON.stringify(String(s || '')); }; // valid YAML string
  return [
    '---',
    'id: ' + q(annId),
    'title: ' + q(d.title),
    'club: ' + q(club),
    'date: ' + q(d.dateISO),
    'endDate: ' + q(d.endDateISO),
    'startTime: ' + q(d.start),
    'endTime: ' + q(d.end),
    'location: ' + q(d.location),
    'link: ' + q(d.link),
    '---',
    '',
    d.desc || ''
  ].join('\n') + '\n';
}

function gh_(method, path, payload) {
  var g = CONFIG.GITHUB;
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('GITHUB_TOKEN script property is not set.');
  var url = 'https://api.github.com/repos/' + g.OWNER + '/' + g.REPO + '/contents/' + encodeURI(path);
  if (method === 'get') url += '?ref=' + encodeURIComponent(g.BRANCH);
  var res = UrlFetchApp.fetch(url, {
    method: method,
    headers: {
      Authorization: 'Bearer ' + token,
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28'
    },
    contentType: 'application/json',
    payload: payload ? JSON.stringify(payload) : undefined,
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (method === 'get' && code === 404) return null;
  if (code >= 300) throw new Error('GitHub ' + method.toUpperCase() + ' ' + path + ' -> ' + code + ': ' + res.getContentText());
  return JSON.parse(res.getContentText());
}

function putFile_(path, content, message) {
  var existing = gh_('get', path);
  var body = {
    message: message,
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8),
    branch: CONFIG.GITHUB.BRANCH
  };
  if (existing && existing.sha) body.sha = existing.sha;
  gh_('put', path, body);
}

function deleteFile_(path, message) {
  var existing = gh_('get', path);
  if (!existing) return; // already gone
  gh_('delete', path, { message: message, sha: existing.sha, branch: CONFIG.GITHUB.BRANCH });
}

/* ---------- sheet + notification helpers ---------- */

function readRow_(sheet, rowNum) {
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function (h) {
    return String(h).trim().toLowerCase();
  });
  var helpers = {};
  Object.keys(HELPER).forEach(function (k) {
    var i = headers.indexOf(HELPER[k].toLowerCase());
    if (i < 0) {
      headers.push(HELPER[k].toLowerCase());
      i = headers.length - 1;
      if (sheet.getMaxColumns() < headers.length) {
        sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
      }
      sheet.getRange(1, i + 1).setValue(HELPER[k]).setFontColor('#888888');
    }
    helpers[k] = i;
  });
  var rng = sheet.getRange(rowNum, 1, 1, headers.length);
  return {
    sheet: sheet, rowNum: rowNum, headers: headers, helpers: helpers,
    vals: rng.getValues()[0], disp: rng.getDisplayValues()[0]
  };
}

function pick_(ctx, names, display) {
  for (var k = 0; k < names.length; k++) {
    var i = ctx.headers.indexOf(names[k]);
    if (i >= 0) return display ? ctx.disp[i] : ctx.vals[i];
  }
  return '';
}

function setStatus_(ctx, status, err) {
  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.status + 1).setValue(status + ' @ ' + new Date().toISOString());
  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.error + 1).setValue(err || '');
}

function reject_(msg) {
  var e = new Error(msg);
  e.isRejection = true;
  throw e;
}

function slug_(s) {
  return String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 50) || 'announcement';
}

function notifyAdmins_(subject, body) {
  if (CONFIG.ADMIN_EMAILS.length) MailApp.sendEmail(CONFIG.ADMIN_EMAILS.join(','), subject, body);
}

function notifySubmitter_(ctx, reason) {
  var email = String(pick_(ctx, F.email)).trim();
  if (!email) return;
  try {
    MailApp.sendEmail(email, 'Your announcement was not published',
      'Your submission was rejected:\n\n' + reason +
      '\n\nNo announcement or calendar event was created or changed. ' +
      'If you think this is a mistake, contact the admins.');
  } catch (e) { /* don't let an email failure mask the rejection */ }
}
