/* =========================================================================
   Serves the on-call/shift roster dashboard (HtmlService) and provides
   roster data via google.script.run. No external fetch, no CORS —
   same pattern as the attendance dashboard.
   ========================================================================= */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('Shift Roster')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function normalize_(v) {
  return (typeof v === "string") ? v.trim() : v;
}

function normalizeHeaderLabel_(v) {
  if (typeof v !== "string") return v;
  return v.replace(/\s+/g, " ").trim();
}

function findColByLabel_(headerRowArr, label) {
  for (var i = 0; i < headerRowArr.length; i++) {
    if (normalizeHeaderLabel_(headerRowArr[i]).toLowerCase() === label.toLowerCase()) return i;
  }
  return -1;
}

/* Returns all shift-roster records as a flat list, or {error: "..."} */
function getRosterData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Roster");
    if (!sheet) return { error: "No tab named 'Roster' found" };

    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return { error: "Roster tab has no data rows yet" };

    var header = data[0];
    var yearCol = findColByLabel_(header, "Year");
    var quarterCol = findColByLabel_(header, "Quarter");
    var shiftCol = findColByLabel_(header, "Shift");
    var timeCol = findColByLabel_(header, "Time Range");
    var m1Col = findColByLabel_(header, "Member 1");
    var m2Col = findColByLabel_(header, "Member 2");
    var notesCol = findColByLabel_(header, "Notes");

    if (yearCol === -1 || quarterCol === -1 || shiftCol === -1) {
      return { error: "Could not find required columns (Year, Quarter, Shift) in the header row" };
    }

    var records = [];
    for (var r = 1; r < data.length; r++) {
      var row = data[r];
      var year = row[yearCol];
      var quarter = normalize_(row[quarterCol]);
      var shift = normalize_(row[shiftCol]);
      if (!year || !quarter || !shift) continue;

      records.push({
        year: Number(year),
        quarter: quarter,
        shift: shift,
        timeRange: timeCol !== -1 ? normalize_(row[timeCol]) : "",
        member1: m1Col !== -1 ? normalize_(row[m1Col]) : "",
        member2: m2Col !== -1 ? normalize_(row[m2Col]) : "",
        notes: notesCol !== -1 ? normalize_(row[notesCol]) : ""
      });
    }

    if (records.length === 0) return { error: "No valid roster rows found" };

    return JSON.parse(JSON.stringify({ records: records }));
  } catch (err) {
    return { error: "Server exception: " + (err && err.message ? err.message : String(err)) };
  }
}
