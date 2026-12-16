
/*
 * QUARKS EVENT AUTOMATION
 * Stage 1: Configuration and response processing
 */

const CONFIG = {
  TIMEZONE: "Asia/Kolkata",

  // Replace this with the ID of your existing Google Calendar.
  CALENDAR_ID: "YOUR_CALENDAR_ID",

  // Names of the sheets in your response spreadsheet.
  RESPONSE_SHEET: "Form Responses 1",
  REGISTRY_SHEET: "Event Registry",

  // How often we check for edited form responses.
  CHECK_INTERVAL_MINUTES: 5
};


/**
 * Run this function once to initialise the project.
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error("No linked response spreadsheet found.");
  }

  let registry = ss.getSheetByName(CONFIG.REGISTRY_SHEET);

  if (!registry) {
    registry = ss.insertSheet(CONFIG.REGISTRY_SHEET);
  }

  const headers = [
    "Event ID",
    "Response ID",
    "Club",
    "Convener Email",
    "Title",
    "Calendar Event ID",
    "Announcement Path",
    "Poster Path",
    "Status",
    "Last Processed Hash",
    "Last Updated",
    "Processing Status"
  ];

  if (registry.getLastRow() === 0) {
    registry.appendRow(headers);
  }

  // Verify that the configured calendar is accessible.
  const calendar = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);

  if (!calendar) {
    throw new Error(
      "Calendar not found. Check CONFIG.CALENDAR_ID and permissions."
    );
  }

  // Remove duplicate triggers created by repeated setup runs.
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === "processNewResponses") {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Process newly submitted responses.
  ScriptApp.newTrigger("processNewResponses")
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();

  console.log("Quarks setup completed.");
}


/**
 * Stage 1: Read and inspect new form submissions.
 * We will add event creation in the next stage.
 */
function processNewResponses(e) {
  if (!e || !e.range) {
    throw new Error(
      "This function must run from the spreadsheet form-submit trigger."
    );
  }

  const sheet = e.range.getSheet();

  if (sheet.getName() !== CONFIG.RESPONSE_SHEET) {
    return;
  }

  const row = e.range.getRow();

  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  const values = sheet
    .getRange(row, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  const response = {};

  headers.forEach((header, index) => {
    response[String(header).trim()] = values[index];
  });

  console.log("New Quarks response received:");
  console.log(JSON.stringify(response));

  // Event ID generation and registry insertion
  // will be added after we confirm the actual form headers.
}


/**
 * Generate an immutable event identifier.
 */
function generateEventId() {
  const year = new Date().getFullYear();
  const randomPart = Utilities.getUuid()
    .replace(/-/g, "")
    .substring(0, 8)
    .toUpperCase();

  return `QK-${year}-${randomPart}`;
}
