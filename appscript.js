// Deploy this in Google Apps Script as a Web App (Execute as: Me, Access: Anyone)
// Extensions → Apps Script → paste this → Deploy → New deployment → Web app

function doGet(e) {
  try {
    const ss = SpreadsheetApp.openById('1D_Lf649K2ontOFSr2NlRo3z5S6iUqIaFMo03OPLKceU');
    const sheet = ss.getSheetByName('BEAR RUNE TRACKING');
    const data = sheet.getDataRange().getValues();

    const assignments = {};

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const routeStr = (row[0] || '').toString().trim();
      const assignee = (row[1] || '').toString().trim();

      // Skip header, separator, blank, unassigned rows
      if (!assignee || assignee === 'Assigned') continue;
      if (!routeStr || routeStr.startsWith('-') || routeStr.startsWith('Step')) continue;

      // Parse: "1        960    560       (start)             0"
      const parts = routeStr.trim().split(/\s+/);
      if (parts.length < 3) continue;

      const step = parseInt(parts[0]);
      const x    = parseInt(parts[1]);
      const y    = parseInt(parts[2]);
      if (isNaN(step) || isNaN(x) || isNaN(y)) continue;

      if (!assignments[assignee]) assignments[assignee] = [];
      assignments[assignee].push({ step, x, y });
    }

    const output = ContentService
      .createTextOutput(JSON.stringify({ assignments }))
      .setMimeType(ContentService.MimeType.JSON);

    return output;

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
