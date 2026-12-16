
const CONFIG = {
  SHEET_NAME: 'Form Responses 1',
  CALENDAR_ID: 'primary',
  TIMEZONE: 'Asia/Kolkata',
  EVENT_DURATION_MINUTES: 60,

  // These must match your Google Form response column headers.
  FIELDS: {
    club: 'Club name',
    title: 'Announcement title',
    date: 'Date',
    link: 'Link',
    poster: 'Poster upload',
    time: 'Time',
    venue: 'Venue',
    description: 'Description'
  }
};


// Run this function ONCE to install the trigger.
function setupTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Avoid installing duplicate triggers.
  const existing = ScriptApp.getProjectTriggers();

  existing.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'onFormSubmit') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('onFormSubmit')
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();
}


// Runs automatically on every form submission.
function onFormSubmit(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();

  if (sheet.getName() !== CONFIG.SHEET_NAME) return;

  try {
    const headers = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    const values = sheet
      .getRange(row, 1, 1, sheet.getLastColumn())
      .getValues()[0];

    const displayValues = sheet
      .getRange(row, 1, 1, sheet.getLastColumn())
      .getDisplayValues()[0];

    const response = {};

    Object.entries(CONFIG.FIELDS).forEach(([key, header]) => {
      const index = headers.indexOf(header);

      if (index === -1) {
        throw new Error(`Missing form field: ${header}`);
      }

      response[key] = values[index];
    });

    response.timeDisplay =
      displayValues[headers.indexOf(CONFIG.FIELDS.time)];

    validateResponse(response);

    const event = createCalendarEvent(response);

    updateLogColumns(sheet, row, {
      eventId: event.getId(),
      status: 'SUCCESS',
      error: ''
    });

  } catch (error) {
    updateLogColumns(sheet, row, {
      eventId: '',
      status: 'FAILED',
      error: error.message
    });

    notifyAdmin(error, row);
  }
}


// Check that the submission contains valid information.
function validateResponse(data) {
  const required = [
    'club', 'title', 'date', 'time',
    'venue', 'description'
  ];

  required.forEach(field => {
    if (!data[field]) {
      throw new Error(`Missing required field: ${field}`);
    }
  });

  if (!(data.date instanceof Date) ||
      isNaN(data.date.getTime())) {
    throw new Error('Invalid event date.');
  }

  if (!data.timeDisplay) {
    throw new Error('Invalid event time.');
  }
}


// Convert form date and time into a JavaScript Date.
function getEventStart(date, timeText) {
  const match = timeText.match(
    /^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i
  );

  if (!match) {
    throw new Error('Unrecognised time format: ' + timeText);
  }

  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const meridiem = match[3]?.toUpperCase();

  if (minutes > 59 || hours > 23) {
    throw new Error('Invalid event time.');
  }

  if (meridiem) {
    if (hours < 1 || hours > 12) {
      throw new Error('Invalid 12-hour time.');
    }

    if (meridiem === 'PM' && hours !== 12) hours += 12;
    if (meridiem === 'AM' && hours === 12) hours = 0;
  }

  const start = new Date(date);
  start.setHours(hours, minutes, 0, 0);

  return start;
}


// Create the Google Calendar event.
function createCalendarEvent(data) {
  const calendar = CalendarApp.getCalendarById(
    CONFIG.CALENDAR_ID
  );

  if (!calendar) {
    throw new Error('Calendar not found or inaccessible.');
  }

  const start = getEventStart(data.date, data.timeDisplay);

  const end = new Date(
    start.getTime() +
    CONFIG.EVENT_DURATION_MINUTES * 60 * 1000
  );

  const description = [
    `Club: ${data.club}`,
    '',
    data.description,
    '',
    `Registration / event link: ${data.link || 'Not provided'}`,
    `Poster: ${data.poster || 'Not provided'}`
  ].join('\n');

  return calendar.createEvent(
    data.title,
    start,
    end,
    {
      location: data.venue,
      description: description
    }
  );
}


// Add tracking columns to the response sheet.
function updateLogColumns(sheet, row, result) {
  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getDisplayValues()[0];

  const logFields = {
    'Calendar Event ID': result.eventId,
    'Processing Status': result.status,
    'Processing Error': result.error
  };

  Object.entries(logFields).forEach(([name, value]) => {
    let index = headers.indexOf(name);

    if (index === -1) {
      index = sheet.getLastColumn();
      sheet.getRange(1, index + 1).setValue(name);
      headers.push(name);
    }

    sheet.getRange(row, index + 1).setValue(value);
  });
}


// Notify the administrator if something fails.
function notifyAdmin(error, row) {
  const adminEmail = 'YOUR_ADMIN_EMAIL';

  MailApp.sendEmail({
    to: adminEmail,
    subject: 'Quarks announcement automation failed',
    body:
      `Processing failed for response row ${row}.\n\n` +
      `Error: ${error.message}\n\n` +
      `Please check the response spreadsheet and Apps Script logs.`
  });
}
