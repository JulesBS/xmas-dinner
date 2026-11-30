// Receives RSVPs and visit stats from the invitation page and writes them to this Google Sheet.
// After editing: Deploy > Manage deployments > edit > Version: New version > Deploy (keeps the same URL).

const HEADERS = ["Time", "Room", "Name", "People", "Coming", "Dish", "Can't eat", "Message", "Language"];

function doPost(e) {
  const p = e.parameter;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Leading apostrophe stops anything typed in the form from running as a formula.
  const safe = v => "'" + String(v || "").slice(0, 500);

  if (p.type === "visit") {
    let v = ss.getSheetByName("Visits");
    if (!v) {
      v = ss.insertSheet("Visits");
      v.appendRow(["Time", "Source", "Language", "Repeat visit", "", "QR scans", "New visits (QR)", "Direct visits", "New visits (direct)", "Return visits", "New visits (total)"]);
      v.getRange("F2:K2").setFormulas([['=COUNTIF(B:B,"qr")', '=COUNTIFS(B:B,"qr",D:D,"no")', '=COUNTIF(B:B,"direct")', '=COUNTIFS(B:B,"direct",D:D,"no")', '=COUNTIF(D:D,"yes")', '=COUNTIF(D:D,"no")']]);
    }
    v.appendRow([new Date(), p.src === "qr" ? "qr" : "direct", safe(p.lang).slice(0, 4), p.repeat === "yes" ? "yes" : "no"]);
    return ContentService.createTextOutput("ok");
  }

  const sheet = ss.getSheets()[0];
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  sheet.appendRow([
    new Date(), safe(p.room), safe(p.name), Number(p.count) || 1, safe(p.coming),
    safe(p.dish), safe(p.diet), safe(p.message), safe(p.lang)
  ]);
  return ContentService.createTextOutput("ok");
}
