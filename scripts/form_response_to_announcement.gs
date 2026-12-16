
/************************************************************
 * QUARKS ANNOUNCEMENT AUTOMATION
 *
 * Google Form -> Event ID -> GitHub announcement
 *
 * - Detects new Form responses.
 * - Assigns permanent Event IDs.
 * - Publishes Markdown announcements.
 * - Publishes update notices for date/time/venue changes.
 * - Detects edits to original Form responses.
 * - Retries incomplete publishing operations.
 *
 * Does NOT modify Google Calendar.
 ************************************************************/


/************************************************************
 * 1. CONFIGURATION
 ************************************************************/

const CONFIG = {
  FORM_ID: 'PASTE_GOOGLE_FORM_ID_HERE',

  GITHUB_OWNER: 'YOUR_GITHUB_USERNAME_OR_ORG',
  GITHUB_REPO: 'YOUR_REPOSITORY_NAME',
  GITHUB_BRANCH: 'main',

  // Exact Google Form question titles.
  FIELDS: {
    CLUB: 'Club name',
    TITLE: 'Announcement Title',
    DATE: 'Dte',
    TIME: 'Time',
    VENUE: 'Venue',
    DESCRIPTION: 'Description',
    LINK: 'Link',
    POSTER: 'Poster'
  },

  REGISTRY_SHEET: 'Announcement Registry',

  POLL_MINUTES: 5
};


/************************************************************
 * 2. REGISTRY STRUCTURE
 ************************************************************/

const REGISTRY_HEADERS = [
  'Response ID',
  'Event ID',
  'Last Hash',
  'Snapshot',
  'Previous Snapshot',
  'Announcement Path',
  'Update Count',
  'Edit URL',
  'Processing Status',
  'Pending Notice Path',
  'Email Sent'
];


/************************************************************
 * 3. INITIAL SETUP
 *
 * Run once manually.
 ************************************************************/

function setupAnnouncementAutomation() {

  const form = FormApp.openById(CONFIG.FORM_ID);

  // This script should be bound to the response spreadsheet.
  const spreadsheet =
    SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error(
      'Bind this script to the Google Form response spreadsheet.'
    );
  }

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

  // Remove an earlier trigger for this function.
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (
      trigger.getHandlerFunction() ===
      'scanAnnouncementResponses'
    ) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Check for new responses and edits every five minutes.
  ScriptApp.newTrigger('scanAnnouncementResponses')
    .timeBased()
    .everyMinutes(CONFIG.POLL_MINUTES)
    .create();

  Logger.log(
    'Announcement automation installed for: ' +
    form.getTitle()
  );
}


/************************************************************
 * 4. MAIN SCANNER
 ************************************************************/

function scanAnnouncementResponses() {

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(20000)) {
    return;
  }

  try {

    const form = FormApp.openById(CONFIG.FORM_ID);

    const spreadsheet =
      SpreadsheetApp.getActiveSpreadsheet();

    const registry = spreadsheet.getSheetByName(
      CONFIG.REGISTRY_SHEET
    );

    if (!registry) {
      throw new Error('Registry sheet not found. Run setup first.');
    }

    const records = getRegistryRecords_(registry);

    const responses = form.getResponses();

    responses.forEach(response => {

      try {

        const responseId = response.getId();

        const answers = getAnswers_(response);

        const snapshot = makeSnapshot_(answers);

        const hash = hashObject_(snapshot);

        const editUrl = response.getEditResponseUrl();

        const existing = records[responseId];

        // New Form response.
        if (!existing) {

          const eventId = generateEventId_(snapshot);

          const year = getEventYear_(snapshot);

          const record = {
            responseId: responseId,
            eventId: eventId,
            lastHash: hash,
            snapshot: snapshot,
            previousSnapshot: {},
            announcementPath:
              'announcements/' + year + '/' +
              eventId + '.md',
            updateCount: 0,
            editUrl: editUrl,
            processingStatus: 'PROCESSING',
            pendingNoticePath: '',
            emailSent: false
          };

          // Save the record before publishing.
          // If publishing fails, the next scan can retry it.
          saveRegistryRecord_(registry, null, record);

          records[responseId] = record;

          processAnnouncement_(registry, record, response);

          return;
        }

        // Existing response has changed.
        if (existing.lastHash !== hash) {

          const previousSnapshot = existing.snapshot;

          const significant =
            isSignificantChange_(
              previousSnapshot,
              snapshot
            );

          existing.previousSnapshot = previousSnapshot;

          existing.snapshot = snapshot;
          existing.lastHash = hash;
          existing.editUrl = editUrl;

          if (significant) {

            existing.updateCount++;

            existing.pendingNoticePath =
              buildUpdatePath_(
                existing.eventId,
                existing.updateCount
              );

          } else {

            existing.pendingNoticePath = '';
          }

          existing.processingStatus = 'PROCESSING';

          saveRegistryRecord_(
            registry,
            existing.row,
            existing
          );
        }

        // Retry any unfinished publishing operation.
        if (existing.processingStatus !== 'COMPLETE') {

          processAnnouncement_(
            registry,
            existing,
            response
          );
        }

      } catch (error) {

        Logger.log(
          'Response processing failed: ' + error.message
        );

      }

    });

  } finally {

    lock.releaseLock();

  }
}


/************************************************************
 * 5. READ FORM RESPONSES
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

  return answers[fieldName] !== undefined
    ? answers[fieldName]
    : '';

}


function makeSnapshot_(answers) {

  return {

    club: String(
      getField_(answers, CONFIG.FIELDS.CLUB)
    ),

    title: String(
      getField_(answers, CONFIG.FIELDS.TITLE)
    ),

    date: formatDate_(
      getField_(answers, CONFIG.FIELDS.DATE)
    ),

    time: formatTime_(
      getField_(answers, CONFIG.FIELDS.TIME)
    ),

    venue: String(
      getField_(answers, CONFIG.FIELDS.VENUE)
    ),

    description: String(
      getField_(answers, CONFIG.FIELDS.DESCRIPTION)
    ),

    link: String(
      getField_(answers, CONFIG.FIELDS.LINK)
    ),

    poster: getField_(
      answers,
      CONFIG.FIELDS.POSTER
    )

  };
}


/************************************************************
 * 6. DATE AND TIME FORMATTING
 ************************************************************/

function formatDate_(value) {

  if (value instanceof Date) {

    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM-dd'
    );

  }

  return String(value || '');

}


function formatTime_(value) {

  if (value instanceof Date) {

    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'HH:mm'
    );

  }

  return String(value || '');

}


function getEventYear_(snapshot) {

  const match = snapshot.date.match(/\d{4}/);

  return match
    ? match[0]
    : String(new Date().getFullYear());

}


/************************************************************
 * 7. EVENT ID GENERATION
 ************************************************************/

function generateEventId_(snapshot) {

  const year = getEventYear_(snapshot);

  const randomPart = Utilities.getUuid()
    .replace(/-/g, '')
    .substring(0, 6)
    .toUpperCase();

  return 'QK-' + year + '-' + randomPart;

}


/************************************************************
 * 8. REGISTRY MANAGEMENT
 ************************************************************/

function getRegistryRecords_(sheet) {

  const records = {};

  if (sheet.getLastRow() < 2) {
    return records;
  }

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

      snapshot: row[3]
        ? JSON.parse(row[3])
        : {},

      previousSnapshot: row[4]
        ? JSON.parse(row[4])
        : {},

      announcementPath: row[5],

      updateCount: Number(row[6]) || 0,

      editUrl: row[7],

      processingStatus: row[8],

      pendingNoticePath: row[9],

      emailSent: row[10] === true

    };

  });

  return records;

}


function saveRegistryRecord_(sheet, row, record) {

  const values = [

    record.responseId,

    record.eventId,

    record.lastHash,

    JSON.stringify(record.snapshot),

    JSON.stringify(record.previousSnapshot),

    record.announcementPath,

    record.updateCount,

    record.editUrl,

    record.processingStatus,

    record.pendingNoticePath,

    record.emailSent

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

    record.row = sheet.getLastRow();

  }

}


/************************************************************
 * 9. PROCESS AN ANNOUNCEMENT
 ************************************************************/

function processAnnouncement_(
  registry,
  record,
  response
) {

  const posterPath = uploadPoster_(
    record.snapshot.poster,
    record.eventId
  );

  // Publish or update the original announcement.
  const markdown = buildAnnouncementMarkdown_(
    record.eventId,
    record.snapshot,
    posterPath
  );

  githubPut_(
    record.announcementPath,
    markdown
  );

  // Publish a separate notice if one is pending.
  if (record.pendingNoticePath) {

    const notice = buildUpdateMarkdown_(
      record.eventId,
      record.updateCount,
      record.previousSnapshot,
      record.snapshot
    );

    githubPut_(
      record.pendingNoticePath,
      notice
    );

  }

  // Send confirmation email once.
  if (!record.emailSent) {

    const email = response.getRespondentEmail();

    if (email) {

      MailApp.sendEmail({

        to: email,

        subject:
          'Quarks announcement received: ' +
          record.eventId,

        body:
          'Your Quarks announcement has been received.\n\n' +

          'Event ID: ' + record.eventId + '\n\n' +

          'You can edit your original response here:\n' +
          record.editUrl + '\n\n' +

          'Please use this original response link for ' +
          'future changes.'

      });

    } else {

      Logger.log(
        'No respondent email available for ' +
        record.eventId
      );

    }

    record.emailSent = true;

  }

  record.processingStatus = 'COMPLETE';

  record.pendingNoticePath = '';

  saveRegistryRecord_(
    registry,
    record.row,
    record
  );

  Logger.log(
    'Successfully processed: ' + record.eventId
  );

}


/************************************************************
 * 10. SIGNIFICANT CHANGE DETECTION
 ************************************************************/

function isSignificantChange_(oldData, newData) {

  const importantFields = [
    'date',
    'time',
    'venue'
  ];

  return importantFields.some(field => {

    return String(oldData[field] || '') !==
      String(newData[field] || '');

  });

}


function buildUpdatePath_(eventId, count) {

  const suffix = String(count).padStart(3, '0');

  return 'updates/' +
    eventId +
    '-update-' +
    suffix +
    '.md';

}


/************************************************************
 * 11. ANNOUNCEMENT MARKDOWN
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

    '## Event Details\n\n' +

    '- **Date:** ' + data.date + '\n' +

    '- **Time:** ' + data.time + '\n' +

    '- **Venue:** ' + data.venue + '\n';

  if (data.link) {

    markdown +=
      '- **Link:** ' + data.link + '\n';

  }

  markdown +=

    '\n## Description\n\n' +

    data.description + '\n';

  if (posterPath) {

    const posterUrl =
      'https://raw.githubusercontent.com/' +
      CONFIG.GITHUB_OWNER + '/' +
      CONFIG.GITHUB_REPO + '/' +
      CONFIG.GITHUB_BRANCH + '/' +
      posterPath;

    markdown +=

      '\n## Poster\n\n' +

      '![' + data.title + '](' + posterUrl + ')\n';

  }

  return markdown;

}


/************************************************************
 * 12. UPDATE NOTICE MARKDOWN
 ************************************************************/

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

    '## Previous Details\n\n' +

    '- Date: ' + oldData.date + '\n' +

    '- Time: ' + oldData.time + '\n' +

    '- Venue: ' + oldData.venue + '\n\n' +

    '## Updated Details\n\n' +

    '- Date: ' + newData.date + '\n' +

    '- Time: ' + newData.time + '\n' +

    '- Venue: ' + newData.venue + '\n\n' +

    'The original announcement has also been updated.\n'

  );

}


/************************************************************
 * 13. POSTER UPLOAD
 ************************************************************/

function uploadPoster_(posterResponse, eventId) {

  if (!posterResponse) return '';

  const fileIds = Array.isArray(posterResponse)
    ? posterResponse
    : [posterResponse];

  if (!fileIds.length) return '';

  // Use the first uploaded poster.
  const fileId = extractDriveFileId_(fileIds[0]);

  if (!fileId) return '';

  const file = DriveApp.getFileById(fileId);

  const blob = file.getBlob();

  if (blob.getBytes().length > 8 * 1024 * 1024) {

    throw new Error(
      'Poster exceeds the 8 MB upload limit.'
    );

  }

  const extension = getFileExtension_(
    file.getName()
  );

  const path =
    'assets/posters/' +
    eventId +
    '-poster.' +
    extension;

  githubPutBinary_(path, blob);

  return path;

}


function extractDriveFileId_(value) {

  const match = String(value).match(/[-\w]{25,}/);

  return match ? match[0] : '';

}


function getFileExtension_(filename) {

  const match = filename.match(/\.([a-zA-Z0-9]+)$/);

  return match
    ? match[1].toLowerCase()
    : 'jpg';

}


/************************************************************
 * 14. GITHUB AUTHENTICATION
 ************************************************************/

function getGitHubToken_() {

  const token = PropertiesService
    .getScriptProperties()
    .getProperty('GITHUB_TOKEN');

  if (!token) {

    throw new Error(
      'GITHUB_TOKEN is missing from Script Properties.'
    );

  }

  return token;

}


/************************************************************
 * 15. GITHUB API REQUEST
 ************************************************************/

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
      'GitHub API error ' +
      code +
      ': ' +
      response.getContentText()
    );

  }

  return JSON.parse(response.getContentText());

}


/************************************************************
 * 16. GITHUB FILE PUBLISHING
 ************************************************************/

function githubPut_(path, textContent) {

  const content = Utilities.base64Encode(
    textContent,
    Utilities.Charset.UTF_8
  );

  githubPutContent_(
    path,
    content,
    'Publish announcement: ' + path
  );

}


function githubPutBinary_(path, blob) {

  const content = Utilities.base64Encode(
    blob.getBytes()
  );

  githubPutContent_(
    path,
    content,
    'Upload poster: ' + path
  );

}


function githubPutContent_(path, content, message) {

  const encodedPath = path.split('/')
    .map(encodeURIComponent)
    .join('/');

  const baseUrl =

    'https://api.github.com/repos/' +

    CONFIG.GITHUB_OWNER + '/' +

    CONFIG.GITHUB_REPO +

    '/contents/' +

    encodedPath;

  const getUrl =
    baseUrl +
    '?ref=' +
    encodeURIComponent(CONFIG.GITHUB_BRANCH);

  let existingSha = '';

  // Check if this file already exists.
  const getResponse = UrlFetchApp.fetch(getUrl, {

    method: 'get',

    headers: {

      Authorization: 'Bearer ' + getGitHubToken_(),

      Accept: 'application/vnd.github+json',

      'X-GitHub-Api-Version': '2022-11-28'

    },

    muteHttpExceptions: true

  });

  const getCode = getResponse.getResponseCode();

  if (getCode === 200) {

    existingSha = JSON.parse(
      getResponse.getContentText()
    ).sha;

  } else if (getCode !== 404) {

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

  // GitHub requires the existing SHA when updating a file.
  if (existingSha) {

    payload.sha = existingSha;

  }

  githubRequest_(
    baseUrl,
    'put',
    payload
  );

}


/************************************************************
 * 17. HASHING
 ************************************************************/

function hashObject_(object) {

  const text = JSON.stringify(object);

  const digest = Utilities.computeDigest(

    Utilities.DigestAlgorithm.SHA_256,

    text

  );

  return Utilities.base64Encode(digest);

}
