
/************************************************************
 * QUARKS ANNOUNCEMENT AUTOMATION
 *
 * Reads Google Form responses, assigns permanent Event IDs,
 * publishes announcements to GitHub, detects edits, and
 * publishes separate notices for significant changes.
 *
 * This script does NOT modify Google Calendar.
 ************************************************************/

const CONFIG = {
  // Google Form ID: the long ID in the Form's URL.
  FORM_ID: 'PASTE_GOOGLE_FORM_ID_HERE',

  // GitHub repository details.
  GITHUB_OWNER: 'YOUR_GITHUB_USERNAME_OR_ORG',
  GITHUB_REPO: 'YOUR_REPOSITORY_NAME',
  GITHUB_BRANCH: 'main',

  // Exact question titles from your Google Form.
  FIELDS: {
    CLUB: 'Club Name',
    TITLE: 'Announcement Title',
    DATE: 'Date',
    START: 'Start Time',
    END: 'End Time',
    VENUE: 'Venue',
    LINK: 'Link',
    DESCRIPTION: 'Description',
    POSTER: 'Poster',
    STATUS: 'Status'
  },

  REGISTRY_SHEET: 'Announcement Registry',

  // Scheduled polling interval, in minutes.
  POLL_MINUTES: 5
};

const REGISTRY_HEADERS = [
  'Response ID',
  'Event ID',
  'Last Hash',
  'Previous Snapshot',
  'Announcement Path',
  'Update Count',
  'Edit URL',
  'Last Processed'
];


/************************************************************
 * SETUP
 *
 * Run this function once manually.
 ************************************************************/

function setupAnnouncementAutomation() {
  const form = FormApp.openById(CONFIG.FORM_ID);

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  let registry = spreadsheet.getSheetByName(
    CONFIG.REGISTRY_SHEET
  );

  if (!registry) {
    registry = spreadsheet.insertSheet(
      CONFIG.REGISTRY_SHEET
    );
  }

  if (registry.getLastRow() === 0) {
    registry.appendRow(REGISTRY_HEADERS);
  }

  // Avoid installing duplicate triggers.
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(trigger => {
    if (
      trigger.getHandlerFunction() ===
      'scanAnnouncementResponses'
    ) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('scanAnnouncementResponses')
    .timeBased()
    .everyMinutes(CONFIG.POLL_MINUTES)
    .create();

  Logger.log('Announcement automation installed.');
  Logger.log('Connected to form: ' + form.getTitle());
}


/************************************************************
 * MAIN RESPONSE SCANNER
 ************************************************************/

function scanAnnouncementResponses() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(20000)) return;

  try {
    const form = FormApp.openById(CONFIG.FORM_ID);
    const responses = form.getResponses();

    const spreadsheet =
      SpreadsheetApp.getActiveSpreadsheet();

    const registry = spreadsheet.getSheetByName(
      CONFIG.REGISTRY_SHEET
    );

    const records = getRegistryRecords_(registry);

    responses.forEach(response => {
      const responseId = response.getId();

      const answers = getAnswers_(response);
      const snapshot = makeSnapshot_(answers);

      const hash = hashObject_(snapshot);

      const editUrl = response.getEditResponseUrl();

      const existing = records[responseId];

      if (!existing) {
        createAnnouncement_(
          registry,
          responseId,
          snapshot,
          hash,
          editUrl,
          response
        );

        return;
      }

      if (existing.lastHash === hash) return;

      updateAnnouncement_(
        registry,
        existing,
        snapshot,
        hash,
        editUrl,
        response
      );
    });

  } finally {
    lock.releaseLock();
  }
}


/************************************************************
 * EXTRACT FORM ANSWERS
 ************************************************************/

function getAnswers_(response) {
  const answers = {};

  response.getItemResponses().forEach(itemResponse => {
    const title = itemResponse.getItem().getTitle();

    answers[title] = itemResponse.getResponse();
  });

  return answers;
}


function getField_(answers, fieldName) {
  return answers[fieldName] || '';
}


function makeSnapshot_(answers) {
  return {
    club: String(getField_(answers, CONFIG.FIELDS.CLUB)),
    title: String(getField_(answers, CONFIG.FIELDS.TITLE)),
    date: formatValue_(
      getField_(answers, CONFIG.FIELDS.DATE)
    ),
    start: formatValue_(
      getField_(answers, CONFIG.FIELDS.START)
    ),
    end: formatValue_(
      getField_(answers, CONFIG.FIELDS.END)
    ),
    venue: String(getField_(answers, CONFIG.FIELDS.VENUE)),
    link: String(getField_(answers, CONFIG.FIELDS.LINK)),
    description: String(
      getField_(answers, CONFIG.FIELDS.DESCRIPTION)
    ),
    poster: getField_(answers, CONFIG.FIELDS.POSTER),
    status: String(
      getField_(answers, CONFIG.FIELDS.STATUS) || 'Scheduled'
    )
  };
}


function formatValue_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM-dd HH:mm'
    );
  }

  if (Array.isArray(value)) {
    return value.join(', ');
  }

  return String(value || '');
}


/************************************************************
 * REGISTRY
 ************************************************************/

function getRegistryRecords_(sheet) {
  const records = {};

  if (sheet.getLastRow() < 2) return records;

  const values = sheet.getRange(
    2,
    1,
    sheet.getLastRow() - 1,
    REGISTRY_HEADERS.length
  ).getValues();

  values.forEach((row, index) => {
    const responseId = String(row[0]);

    if (!responseId) return;

    records[responseId] = {
      row: index + 2,
      responseId: responseId,
      eventId: row[1],
      lastHash: row[2],
      previousSnapshot: row[3]
        ? JSON.parse(row[3])
        : {},
      announcementPath: row[4],
      updateCount: Number(row[5]) || 0,
      editUrl: row[6]
    };
  });

  return records;
}


function saveRegistryRecord_(
  sheet,
  row,
  record
) {
  const values = [
    record.responseId,
    record.eventId,
    record.lastHash,
    JSON.stringify(record.snapshot),
    record.announcementPath,
    record.updateCount,
    record.editUrl,
    new Date()
  ];

  if (row) {
    sheet.getRange(
      row,
      1,
      1,
      values.length
    ).setValues([values]);
  } else {
    sheet.appendRow(values);
  }
}


/************************************************************
 * EVENT ID
 ************************************************************/

function generateEventId_(snapshot) {
  const yearMatch = snapshot.date.match(/\d{4}/);

  const year = yearMatch
    ? yearMatch[0]
    : String(new Date().getFullYear());

  const randomPart = Utilities.getUuid()
    .replace(/-/g, '')
    .substring(0, 6)
    .toUpperCase();

  return 'QK-' + year + '-' + randomPart;
}


/************************************************************
 * CREATE NEW ANNOUNCEMENT
 ************************************************************/

function createAnnouncement_(
  registry,
  responseId,
  snapshot,
  hash,
  editUrl,
  response
) {
  const eventId = generateEventId_(snapshot);

  const yearMatch = snapshot.date.match(/\d{4}/);

  const year = yearMatch
    ? yearMatch[0]
    : String(new Date().getFullYear());

  const announcementPath =
    'announcements/' + year + '/' + eventId + '.md';

  const posterPath = uploadPoster_(
    snapshot.poster,
    eventId
  );

  const markdown = buildAnnouncementMarkdown_(
    eventId,
    snapshot,
    posterPath
  );

  githubPut_(announcementPath, markdown);

  const record = {
    responseId: responseId,
    eventId: eventId,
    lastHash: hash,
    snapshot: snapshot,
    announcementPath: announcementPath,
    updateCount: 0,
    editUrl: editUrl
  };

  saveRegistryRecord_(registry, null, record);

  // Send the convener their Event ID and edit link.
  const email = response.getRespondentEmail();

  if (email) {
    MailApp.sendEmail({
      to: email,
      subject: 'Quarks announcement received: ' + eventId,
      body:
        'Your announcement has been received.\n\n' +
        'Event ID: ' + eventId + '\n\n' +
        'You can edit your original response here:\n' +
        editUrl + '\n\n' +
        'Please use this original response link for future changes.'
    });
  }

  Logger.log('Created announcement: ' + eventId);
}


/************************************************************
 * UPDATE EXISTING ANNOUNCEMENT
 ************************************************************/

function updateAnnouncement_(
  registry,
  existing,
  snapshot,
  hash,
  editUrl,
  response
) {
  const oldSnapshot = existing.previousSnapshot;

  const posterPath = uploadPoster_(
    snapshot.poster,
    existing.eventId
  );

  // Always update the original announcement.
  const markdown = buildAnnouncementMarkdown_(
    existing.eventId,
    snapshot,
    posterPath
  );

  githubPut_(
    existing.announcementPath,
    markdown
  );

  // Significant changes get a separate historical notice.
  if (isSignificantChange_(oldSnapshot, snapshot)) {
    existing.updateCount++;

    const noticePath = buildUpdatePath_(
      existing.eventId,
      existing.updateCount,
      snapshot.status
    );

    const notice = buildUpdateMarkdown_(
      existing.eventId,
      existing.updateCount,
      oldSnapshot,
      snapshot
    );

    githubPut_(noticePath, notice);
  }

  existing.lastHash = hash;
  existing.snapshot = snapshot;
  existing.editUrl = editUrl;

  saveRegistryRecord_(
    registry,
    existing.row,
    existing
  );

  Logger.log('Updated announcement: ' + existing.eventId);
}


/************************************************************
 * SIGNIFICANT CHANGE DETECTION
 ************************************************************/

function isSignificantChange_(oldData, newData) {
  const importantFields = [
    'date',
    'start',
    'end',
    'venue',
    'status'
  ];

  return importantFields.some(field =>
    String(oldData[field] || '') !==
    String(newData[field] || '')
  );
}


function buildUpdatePath_(eventId, count, status) {
  const suffix = String(count).padStart(3, '0');

  if (status.toLowerCase() === 'cancelled') {
    return 'updates/' + eventId + '-cancelled.md';
  }

  if (status.toLowerCase() === 'postponed') {
    return 'updates/' + eventId + '-postponed-' +
      suffix + '.md';
  }

  return 'updates/' + eventId + '-update-' +
    suffix + '.md';
}


/************************************************************
 * MARKDOWN GENERATION
 ************************************************************/

function buildAnnouncementMarkdown_(
  eventId,
  data,
  posterPath
) {
  let markdown =
    '# ' + data.title + '\n\n' +
    '**Event ID:** ' + eventId + '\n\n' +
    '**Club:** ' + data.club + '\n\n' +
    '**Status:** ' + data.status + '\n\n' +
    '## Event Details\n\n' +
    '- **Date:** ' + data.date + '\n' +
    '- **Time:** ' + data.start +
      (data.end ? ' – ' + data.end : '') + '\n' +
    '- **Venue:** ' + data.venue + '\n';

  if (data.link) {
    markdown += '- **Link:** ' + data.link + '\n';
  }

  markdown += '\n## Description\n\n' +
    data.description + '\n';

  if (posterPath) {
    markdown += '\n## Poster\n\n' +
      '![' + data.title + '](https://raw.githubusercontent.com/' +
      CONFIG.GITHUB_OWNER + '/' +
      CONFIG.GITHUB_REPO + '/' +
      CONFIG.GITHUB_BRANCH + '/' +
      posterPath + ')\n';
  }

  return markdown;
}


function buildUpdateMarkdown_(
  eventId,
  count,
  oldData,
  newData
) {
  return (
    '# Event Update: ' + newData.title + '\n\n' +
    '**Event ID:** ' + eventId + '\n\n' +
    '**Update number:** ' + count + '\n\n' +
    '**Status:** ' + newData.status + '\n\n' +
    '## Previous Details\n\n' +
    '- Date: ' + oldData.date + '\n' +
    '- Time: ' + oldData.start + ' – ' + oldData.end + '\n' +
    '- Venue: ' + oldData.venue + '\n\n' +
    '## Current Details\n\n' +
    '- Date: ' + newData.date + '\n' +
    '- Time: ' + newData.start + ' – ' + newData.end + '\n' +
    '- Venue: ' + newData.venue + '\n\n' +
    'The original announcement has also been updated.\n'
  );
}


/************************************************************
 * POSTER UPLOAD
 *
 * Google Forms file-upload responses return Drive file IDs.
 * The script publishes those files to GitHub.
 ************************************************************/

function uploadPoster_(posterResponse, eventId) {
  if (!posterResponse) return '';

  let fileIds = Array.isArray(posterResponse)
    ? posterResponse
    : [posterResponse];

  if (!fileIds.length) return '';

  // This starter version publishes the first uploaded poster.
  const fileId = extractDriveFileId_(fileIds[0]);

  if (!fileId) return '';

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();

  const extension = getFileExtension_(file.getName());

  const path =
    'assets/posters/' + eventId + '-poster.' + extension;

  githubPutBinary_(path, blob);

  return path;
}


function extractDriveFileId_(value) {
  const text = String(value);

  const match = text.match(/[-\w]{25,}/);

  return match ? match[0] : '';
}


function getFileExtension_(filename) {
  const match = filename.match(/\.([a-zA-Z0-9]+)$/);

  return match ? match[1].toLowerCase() : 'jpg';
}


/************************************************************
 * GITHUB API
 ************************************************************/

function getGitHubToken_() {
  const token = PropertiesService
    .getScriptProperties()
    .getProperty('GITHUB_TOKEN');

  if (!token) {
    throw new Error('GITHUB_TOKEN is missing from Script Properties.');
  }

  return token;
}


function githubRequest_(url, method, payload) {
  const options = {
    method: method,
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + getGitHubToken_(),
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28'
    },
    muteHttpExceptions: true
  };

  if (payload) {
    options.payload = JSON.stringify(payload);
  }

  const response = UrlFetchApp.fetch(url, options);

  const code = response.getResponseCode();

  if (code < 200 || code >= 300) {
    throw new Error(
      'GitHub API error ' + code + ': ' +
      response.getContentText()
    );
  }

  return JSON.parse(response.getContentText());
}


function githubPut_(path, textContent) {
  const content = Utilities.base64Encode(
    textContent,
    Utilities.Charset.UTF_8
  );

  githubPutContent_(path, content, 'Publish announcement: ' + path);
}


function githubPutBinary_(path, blob) {
  const bytes = blob.getBytes();

  if (bytes.length > 8 * 1024 * 1024) {
    throw new Error('Poster exceeds the starter script 8 MB limit.');
  }

  const content = Utilities.base64Encode(bytes);

  githubPutContent_(path, content, 'Upload poster: ' + path);
}


function githubPutContent_(path, content, message) {
  const encodedPath = path.split('/')
    .map(encodeURIComponent)
    .join('/');

  const url =
    'https://api.github.com/repos/' +
    CONFIG.GITHUB_OWNER + '/' +
    CONFIG.GITHUB_REPO +
    '/contents/' + encodedPath;

  let existingSha = '';

  // Check whether the file already exists.
  const getResponse = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: {
      Authorization: 'Bearer ' + getGitHubToken_(),
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28'
    },
    muteHttpExceptions: true
  });

  if (getResponse.getResponseCode() === 200) {
    existingSha = JSON.parse(
      getResponse.getContentText()
    ).sha;
  } else if (getResponse.getResponseCode() !== 404) {
    throw new Error(
      'Could not check GitHub file: ' +
      getResponse.getContentText()
    );
  }

  const payload = {
    message: message,
    content: content,
    branch: CONFIG.GITHUB_BRANCH
  };

  if (existingSha) {
    payload.sha = existingSha;
  }

  githubRequest_(url, 'put', payload);
}


function hashObject_(object) {
  const text = JSON.stringify(object);

  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    text
  );

  return Utilities.base64Encode(digest);
}
