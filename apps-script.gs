// Receives RSVPs from the invitation page and appends them to a Google Sheet.
//
// Setup (5 minutes):
// 1. Create a new Google Sheet.
// 2. Extensions > Apps Script. Replace the code with this file. Save.
// 3. Deploy > New deployment > type "Web app".
//      Execute as: Me        Who has access: Anyone
// 4. Copy the web-app URL (ends in /exec) into CONFIG.endpoint in index.html.

const HEADERS = ["Time", "Room", "Name", "People", "Coming", "Dish", "Can't eat", "Message", "Language"];

function doPost(e) {
  const p = e.parameter;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  // Leading apostrophe stops anything typed in the form from running as a formula.
  const safe = v => "'" + String(v || "").slice(0, 500);
  sheet.appendRow([
    new Date(), safe(p.room), safe(p.name), Number(p.count) || 1, safe(p.coming),
    safe(p.dish), safe(p.diet), safe(p.message), safe(p.lang)
  ]);
  return ContentService.createTextOutput("ok");
}
