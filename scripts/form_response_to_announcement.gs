var CONFIG = {
  SPREADSHEET_ID: '1pVjzmhOxB7q7BECvP1UnfsqMd-nvY7dV1mCaQ1bztT4',
  RESPONSES_SHEET: 'Form Responses 1',
  VALIDATED_SHEET: 'Validated',
  CONVENORS_SHEET: 'Convenors',
  REQUIRE_CONVENER: true,
  ADMIN_EMAILS: ['aarshiyami14@gmail.com'],
  TIMEZONE: 'Asia/Kolkata',
  GITHUB: {
    OWNER: 'quarks-features',
    REPO: 'quarks-iisc.github.io',
    BRANCH: 'student-hub',
    DIR: 'announcements'
  }
};

var F = {
  email: 'Email address',
  club: 'Club Name',
  title: 'Announcement Title',
  date: 'Date',
  time: 'Time',
  venue: 'Venue',
  link: 'Link',
  description: 'Description',
  poster: 'Poster'
};

var HELPER = {
  annId: 'Announcement ID',
  path: 'Announcement Path',
  status: 'Status',
  error: 'Error'
};

var V_HEADERS = [
  'Announcement Title',
  'Club Name',
  'Date',
  'Time',
  'Venue',
  'Link',
  'Description',
  'Poster',
  'Announcement ID',
  'Calendar Event ID'
];

function setupValidatedSheet() {
  var ss = ss_();
  var sh = ss.getSheetByName(CONFIG.VALIDATED_SHEET);

  if (!sh) {
    sh = ss.insertSheet(CONFIG.VALIDATED_SHEET, 0);
  }

  var lastCol = sh.getLastColumn();
  var existing = [];

  if (lastCol > 0) {
    existing = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(normalizeHeader_);
  }

  V_HEADERS.forEach(function (header) {
    if (existing.indexOf(normalizeHeader_(header)) === -1) {
      var col = sh.getLastColumn() + 1;
      if (col < 1) col = 1;
      sh.getRange(1, col).setValue(header).setFontWeight('bold');
      existing.push(normalizeHeader_(header));
    }
  });

  sh.setFrozenRows(1);
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
}

function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'onFormSubmit') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('onFormSubmit')
    .forSpreadsheet(ss_())
    .onFormSubmit()
    .create();
}

function retryFailed() {
  var sheet = ss_().getSheetByName(CONFIG.RESPONSES_SHEET);
  if (!sheet) {
    throw new Error('Missing response sheet "' + CONFIG.RESPONSES_SHEET + '".');
  }

  var lastRow = sheet.getLastRow();

  for (var row = 2; row <= lastRow; row++) {
    var ctx = readRow_(sheet, row);
    var status = String(ctx.vals[ctx.helpers.status] || '');

    if (/^error\b/i.test(status)) {
      withLock_(function () {
        processRow_(sheet, row);
      });
    }
  }
}

function onFormSubmit(e) {
  if (!e || !e.range) {
    throw new Error('onFormSubmit must be run by a spreadsheet form-submit trigger.');
  }

  var sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.RESPONSES_SHEET) return;

  var row = e.range.getRow();
  withLock_(function () {
    processRow_(sheet, row);
  });
}

function ss_() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    fn();
  } finally {
    lock.releaseLock();
  }
}

function processRow_(sheet, rowNum) {
  var ctx = readRow_(sheet, rowNum);

  try {
    handle_(ctx);
  } catch (err) {
    var message = String(err && err.message || err);

    if (err && err.isRejection) {
      setStatus_(ctx, 'Rejected', message);
      notifySubmitter_(ctx, message);
    } else {
      setStatus_(ctx, 'Error', message);
      notifyAdmins_(
        'Quarks announcement failed (row ' + rowNum + ')',
        'Row ' + rowNum + ' failed:\n\n' + message +
          '\n\n' + (err && err.stack || '') +
          '\n\nSheet: ' + ss_().getUrl()
      );
    }
  }
}

function handle_(ctx) {
  var email = String(pick_(ctx, F.email) || '').trim().toLowerCase();
  var club = String(pick_(ctx, F.club) || '').trim();

  if (!email) {
    reject_('No email on the response. The Form must collect verified email addresses.');
  }

  if (!club) {
    reject_('No club selected.');
  }

  if (CONFIG.REQUIRE_CONVENER && !isConvener_(club, email)) {
    reject_(email + ' is not listed as a convener of "' + club + '".');
  }

  var annId = String(ctx.vals[ctx.helpers.annId] || '').trim();
  var path = String(ctx.vals[ctx.helpers.path] || '').trim();
  var data = parse_(ctx);

  if (!annId) {
    annId = Utilities.getUuid().slice(0, 8);
  }

  var isNew = !path;

  if (!path) {
    path = CONFIG.GITHUB.DIR + '/' + data.dateISO + '-' +
      slug_(data.title) + '-' + annId + '.md';
  }

  putFile_(
    path,
    buildMarkdown_(data, club, annId),
    (isNew ? 'Add' : 'Update') + ' announcement: ' + data.title + ' [' + club + ']'
  );

  try {
    upsertValidatedRow_(annId, data, club);
  } catch (err) {
    if (isNew) {
      try {
        deleteFile_(path, 'Rollback announcement ' + annId);
      } catch (rollbackError) {
      }
    }
    throw err;
  }

  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.annId + 1).setValue(annId);
  ctx.sheet.getRange(ctx.rowNum, ctx.helpers.path + 1).setValue(path);
  setStatus_(ctx, 'Published', '');
}

function vSheet_() {
  var sh = ss_().getSheetByName(CONFIG.VALIDATED_SHEET);

  if (!sh) {
    throw new Error('Validated tab missing. Run setupValidatedSheet() first.');
  }

  var lastCol = sh.getLastColumn();
  if (lastCol < 1) {
    throw new Error('Validated tab has no header row. Run setupValidatedSheet() first.');
  }

  var headers = sh.getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(normalizeHeader_);

  var col = {};

  V_HEADERS.forEach(function (header) {
    var index = headers.indexOf(normalizeHeader_(header));

    if (index < 0) {
      throw new Error(
        'Validated tab is missing column "' + header +
        '". Run setupValidatedSheet() first.'
      );
    }

    col[header] = index + 1;
  });

  return { sh: sh, col: col };
}

function findValidatedRow_(validated, annId) {
  var lastRow = validated.sh.getLastRow();
  if (lastRow < 2) return 0;

  var idColumn = validated.col['Announcement ID'];
  var ids = validated.sh.getRange(2, idColumn, lastRow - 1, 1).getValues();

  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(annId)) {
      return i + 2;
    }
  }

  return 0;
}

function upsertValidatedRow_(annId, data, club) {
  var validated = vSheet_();
  var row = findValidatedRow_(validated, annId) || (validated.sh.getLastRow() + 1);

  var fields = {};
  fields['Announcement Title'] = data.title;
  fields['Club Name'] = club;
  fields['Date'] = data.dateISO;
  fields['Time'] = data.time;
  fields['Venue'] = data.venue;
  fields['Link'] = data.link;
  fields['Description'] = data.description;
  fields['Poster'] = data.poster;
  fields['Announcement ID'] = annId;

  Object.keys(fields).forEach(function (header) {
    var column = validated.col[header];

    if (typeof column !== 'number' || column < 1) {
      throw new Error('Invalid/missing Validated sheet column for "' + header + '".');
    }

    validated.sh.getRange(row, column)
      .setNumberFormat('@')
      .setValue(fields[header]);
  });
}

function blankValidatedTitle_(annId) {
  var validated = vSheet_();
  var row = findValidatedRow_(validated, annId);

  if (row) {
    validated.sh.getRange(row, validated.col['Announcement Title']).setValue('');
  }
}

function parse_(ctx) {
  var title = String(pick_(ctx, F.title) || '').trim();
  if (!title) reject_('Announcement Title is required.');

  var dateValue = pick_(ctx, F.date);
  var dateDisplay = pick_(ctx, F.date, true);
  var dateISO = dateStr_(dateValue, dateDisplay);

  if (!dateISO) reject_('A valid Date is required.');

  var timeRaw = String(pick_(ctx, F.time, true) || '').trim();
  var time = timeRaw ? timeStr_(timeRaw) : '';

  if (timeRaw && !time) {
    reject_('Could not read Time "' + timeRaw + '".');
  }

  var link = String(pick_(ctx, F.link) || '').trim();
  if (link && !/^https?:\/\//i.test(link)) {
    reject_('Link must start with http:// or https://');
  }

  return {
    title: title,
    dateISO: dateISO,
    time: time,
    venue: String(pick_(ctx, F.venue) || '').trim(),
    link: link,
    description: String(pick_(ctx, F.description) || '').trim(),
    poster: String(pick_(ctx, F.poster) || '').trim()
  };
}

function dateStr_(value, display) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }

  var textValue = String(display || value || '').trim();
  if (!textValue) return '';

  var parsed = new Date(textValue);
  if (isNaN(parsed.getTime())) return '';

  return Utilities.formatDate(parsed, CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function timeStr_(value) {
  var match = String(value).trim().match(
    /^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*([ap]m)?$/i
  );

  if (!match) return '';

  var hour = parseInt(match[1], 10);
  var minute = match[2] ? parseInt(match[2], 10) : 0;
  var ampm = (match[3] || '').toLowerCase();

  if (minute > 59) return '';

  if (ampm) {
    if (hour < 1 || hour > 12) return '';
    if (ampm === 'pm' && hour < 12) hour += 12;
    if (ampm === 'am' && hour === 12) hour = 0;
  } else if (hour > 23) {
    return '';
  }

  return (hour < 10 ? '0' : '') + hour + ':' +
    (minute < 10 ? '0' : '') + minute;
}

function isConvener_(club, email) {
  var sh = ss_().getSheetByName(CONFIG.CONVENORS_SHEET);

  if (!sh) {
    throw new Error('Missing "' + CONFIG.CONVENORS_SHEET +
      '" tab (columns: Club, Email).');
  }

  var rows = sh.getDataRange().getValues();
  if (rows.length < 2) return false;

  var clubIndex = -1;
  var emailIndex = -1;
  var headers = rows[0].map(normalizeHeader_);

  headers.forEach(function (header, index) {
    if (header === 'club') clubIndex = index;
    if (header === 'email') emailIndex = index;
  });

  if (clubIndex < 0 || emailIndex < 0) {
    throw new Error('Convenors sheet must have "Club" and "Email" headers in row 1.');
  }

  var targetClub = String(club).trim().toLowerCase();
  var targetEmail = String(email).trim().toLowerCase();

  return rows.slice(1).some(function (row) {
    return String(row[clubIndex] || '').trim().toLowerCase() === targetClub &&
      String(row[emailIndex] || '').trim().toLowerCase() === targetEmail;
  });
}

function buildMarkdown_(data, club, annId) {
  var quote = function (value) {
    return JSON.stringify(String(value || ''));
  };

  return [
    '---',
    'id: ' + quote(annId),
    'title: ' + quote(data.title),
    'club: ' + quote(club),
    'date: ' + quote(data.dateISO),
    'startTime: ' + quote(data.time),
    'location: ' + quote(data.venue),
    'link: ' + quote(data.link),
    'poster: ' + quote(data.poster),
    '---',
    '',
    data.description || ''
  ].join('\n') + '\n';
}

function gh_(method, path, payload) {
  var github = CONFIG.GITHUB;
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');

  if (!token) {
    throw new Error('GITHUB_TOKEN Script Property is not set.');
  }

  var url = 'https://api.github.com/repos/' + github.OWNER + '/' +
    github.REPO + '/contents/' + path.split('/').map(encodeURIComponent).join('/');

  if (method === 'get') {
    url += '?ref=' + encodeURIComponent(github.BRANCH);
  }

  var response = UrlFetchApp.fetch(url, {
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

  var code = response.getResponseCode();

  if (method === 'get' && code === 404) return null;

  if (code >= 300) {
    throw new Error(
      'GitHub ' + method.toUpperCase() + ' ' + path + ' -> ' +
      code + ': ' + response.getContentText()
    );
  }

  var responseText = response.getContentText();
  return responseText ? JSON.parse(responseText) : {};
}

function putFile_(path, content, message) {
  var existing = gh_('get', path);

  var body = {
    message: message,
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8),
    branch: CONFIG.GITHUB.BRANCH
  };

  if (existing && existing.sha) {
    body.sha = existing.sha;
  }

  gh_('put', path, body);
}

function deleteFile_(path, message) {
  var existing = gh_('get', path);
  if (!existing) return;

  gh_('delete', path, {
    message: message,
    sha: existing.sha,
    branch: CONFIG.GITHUB.BRANCH
  });
}

function readRow_(sheet, rowNum) {
  var lastCol = sheet.getLastColumn();

  if (lastCol < 1) {
    throw new Error('The response sheet has no header row.');
  }

  var headers = sheet.getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(normalizeHeader_);

  var helperIndexes = {};

  Object.keys(HELPER).forEach(function (key) {
    var target = normalizeHeader_(HELPER[key]);
    var index = headers.indexOf(target);

    if (index < 0) {
      index = headers.length;

      if (sheet.getMaxColumns() < index + 1) {
        sheet.insertColumnsAfter(
          sheet.getMaxColumns(),
          index + 1 - sheet.getMaxColumns()
        );
      }

      sheet.getRange(1, index + 1)
        .setValue(HELPER[key])
        .setFontColor('#888888');

      headers.push(target);
    }

    helperIndexes[key] = index;
  });

  var range = sheet.getRange(rowNum, 1, 1, headers.length);

  return {
    sheet: sheet,
    rowNum: rowNum,
    headers: headers,
    helpers: helperIndexes,
    vals: range.getValues()[0],
    disp: range.getDisplayValues()[0]
  };
}

function pick_(ctx, header, useDisplayValue) {
  var index = ctx.headers.indexOf(normalizeHeader_(header));

  if (index < 0) return '';

  return useDisplayValue ? ctx.disp[index] : ctx.vals[index];
}

function setStatus_(ctx, status, errorMessage) {
  var statusColumn = ctx.helpers.status + 1;
  var errorColumn = ctx.helpers.error + 1;

  ctx.sheet.getRange(ctx.rowNum, statusColumn)
    .setValue(status + ' @ ' + new Date().toISOString());

  ctx.sheet.getRange(ctx.rowNum, errorColumn)
    .setValue(errorMessage || '');
}

function normalizeHeader_(value) {
  return String(value || '').trim().toLowerCase();
}

function reject_(message) {
  var error = new Error(message);
  error.isRejection = true;
  throw error;
}

function slug_(value) {
  return String(value)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 50) || 'announcement';
}

function notifyAdmins_(subject, body) {
  if (CONFIG.ADMIN_EMAILS.length) {
    MailApp.sendEmail(CONFIG.ADMIN_EMAILS.join(','), subject, body);
  }
}

function notifySubmitter_(ctx, reason) {
  var email = String(pick_(ctx, F.email) || '').trim();
  if (!email) return;

  try {
    MailApp.sendEmail(
      email,
      'Your announcement was not published',
      'Your submission was rejected:\n\n' + reason +
        '\n\nNo announcement was published or changed. ' +
        'If you think this is a mistake, contact the admins.'
    );
  } catch (error) {
  }
}
