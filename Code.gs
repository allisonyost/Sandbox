/**
 * Conscious-Awareness Eating Journal
 * Google Apps Script Backend
 *
 * Deploy as a Web App:
 *   Deploy > New deployment > Web app
 *   Execute as: Me
 *   Who has access: Anyone (or Anyone with Google account)
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Intuitive Eating Journal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Appends a journal entry row to Sheet1.
 * Called from the frontend via google.script.run.postEntry(data).
 *
 * @param {Object} data - Entry fields from the client.
 */
function postEntry(data) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Sheet1'); // Ensure your sheet tab is named 'Sheet1'

  // Write header row if the sheet is empty
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Timestamp',
      'Stress Level (0–10)',
      'Hunger Rating (0–10)',
      'Taste Check',
      'Why Eating',
      'Fullness Rating (0–10)',
      'Sensation Quality',
      'Noticed Last-Bites Threshold',
      'Anthropologist Notes'
    ]);
  }

  sheet.appendRow([
    new Date(),
    data.stressLevel,
    data.hungerRating,
    data.tasteCheck,
    data.whyEating,
    data.fullnessRating,
    data.sensationQuality,
    data.lastBites ? 'Yes' : 'No',
    data.notes || ''
  ]);
}
