const SHEET_ID = "1hyjwvVTcLQEoC-dCbECJyEb88EugED1WSwjcLiQvim4";
const SHEET_GID = 1779086482;

function doPost(request) {
  const body = JSON.parse(request.postData.contents);
  return updateChecklist(String(body.habitName || "").trim(), String(body.date || ""), Boolean(body.completed));
}

function updateChecklist(habitName, dateKey, completed) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets().find(
    candidate => candidate.getSheetId() === SHEET_GID
  );

  if (!sheet) {
    return jsonResponse({ ok: false, error: "Sheet tidak ditemukan" });
  }

  if (!habitName || !/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    return jsonResponse({ ok: false, error: "Data checklist tidak valid" });
  }

  const [year, month, day] = dateKey.split("-").map(Number);
  let activeMonthYear;

  try {
    activeMonthYear = findActiveMonthYear(sheet);
  } catch (error) {
    return jsonResponse({ ok: false, error: error.message });
  }

  if (activeMonthYear.year !== year || activeMonthYear.month !== month) {
    return jsonResponse({
      ok: false,
      error: `Sheet aktif di ${activeMonthYear.year}-${String(activeMonthYear.month).padStart(2, "0")}, bukan ${dateKey}`
    });
  }

  const headerRow = findHeaderRow(sheet, "KEBIASAAN HARIAN");

  if (!headerRow) {
    return jsonResponse({ ok: false, error: "Header KEBIASAAN HARIAN tidak ditemukan" });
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

function findActiveMonthYear(sheet) {
  let year = null;
  let month = null;
  const preview = sheet.getRange(1, 1, 12, 12).getDisplayValues();

  for (const row of preview) {
    for (const value of row) {
      const text = String(value).trim();
      if (!year && /^20\d{2}$/.test(text)) year = Number(text);
    }
  }

  for (let rowIndex = 0; rowIndex < preview.length; rowIndex++) {
    for (const value of preview[rowIndex]) {
      const text = String(value).trim();
      if (/^([1-9]|1[0-2])$/.test(text)) {
        const candidate = Number(text);
        if (rowIndex >= 3 && rowIndex <= 6) {
          month = candidate;
          break;
        }
      }
    }
    if (month) break;
  }

  if (!year || !month) {
    throw new Error(`Tidak dapat membaca tahun/bulan aktif dari sheet`);
  }

  return { year, month };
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

function testSheetAccess() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets().find(candidate => candidate.getSheetId() === SHEET_GID);
  return sheet ? sheet.getName() : "Sheet not found";
}

function doGet(request) {
  const habitName = String(request.parameter.habitName || "").trim();
  const dateKey = String(request.parameter.date || "");
  const completed = String(request.parameter.completed || "false").toLowerCase() === "true";
  const result = updateChecklist(habitName, dateKey, completed);

  const callback = String(request.parameter.callback || "").replace(/[^a-zA-Z0-9_$]/g, "");
  if (callback) {
    return ContentService
      .createTextOutput(`${callback}(${JSON.stringify(result.getContent ? JSON.parse(result.getContent()) : result)})`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return result;
}
