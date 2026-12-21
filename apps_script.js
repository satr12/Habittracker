const SHEET_ID = "1hyjwvVTcLQEoC-dCbECJyEb88EugED1WSwjcLiQvim4";
const SHEET_GID = 1779086482;

function doPost(request) {
  const body = JSON.parse(request.postData.contents);
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets().find(
    candidate => candidate.getSheetId() === SHEET_GID
  );

  if (!sheet) {
    return jsonResponse({ ok: false, error: "Sheet tidak ditemukan" });
  }

  const habitName = String(body.habitName || "").trim();
  const dateKey = String(body.date || "");
  const completed = Boolean(body.completed);

  if (!habitName || !/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    return jsonResponse({ ok: false, error: "Data checklist tidak valid" });
  }

  const [year, month, day] = dateKey.split("-").map(Number);
  const headerRow = findHeaderRow(sheet, "KEBIASAAN HARIAN");

  if (!headerRow) {
    return jsonResponse({ ok: false, error: "Header KEBIASAAN HARIAN tidak ditemukan" });
  }

  if (sheet.getRange(4, 3).getValue() && Number(sheet.getRange(4, 3).getValue()) !== year) {
    // The template stores the year in an existing merged section.
  }

  const numberValues = sheet.getRange(headerRow, 5, 1, 31).getValues()[0];
  const dayColumn = numberValues.findIndex(value => Number(value) === day);

  if (dayColumn < 0) {
    return jsonResponse({ ok: false, error: `Tanggal ${day} tidak ditemukan pada baris header` });
  }

  const habitNames = sheet.getRange(headerRow + 1, 4, 40, 1).getValues();
  let habitRow = -1;

  for (let index = 0; index < habitNames.length; index++) {
    if (String(habitNames[index][0]).trim() === habitName) {
      habitRow = headerRow + 1 + index;
      break;
    }
  }

  if (habitRow < 0) {
    return jsonResponse({ ok: false, error: `Habit "${habitName}" tidak ditemukan` });
  }

  sheet.getRange(habitRow, 5 + dayColumn).setValue(completed);

  return jsonResponse({ ok: true, habitName, date: dateKey, completed });
}

function findHeaderRow(sheet, text) {
  const values = sheet.getDataRange().getDisplayValues();
  for (let row = 0; row < values.length; row++) {
    if (values[row].some(value => String(value).trim() === text)) return row + 1;
  }
  return null;
}

function jsonResponse(value) {
  return ContentService
    .createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
