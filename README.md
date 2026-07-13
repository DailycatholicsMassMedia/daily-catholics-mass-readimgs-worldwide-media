# daily-catholics-mass-readings-worldwide-media
Daily Catholics Mass Readings Worldwide Media. Vision: God's Word reaching every believer in their own tongue. Mission: Publishing daily Mass readings in Latin and 28+ languages for parishes and the Catholic diaspora worldwide. Motto: Dominé fac me instrumentum pacis tuae. "Lord, make me an instrument of your peace."
/**
 * DAILY CATHOLICS MASS READINGS WORLDWIDE MEDIA — BACKEND
 * ---------------------------------------------------------
 * This turns a Google Sheet into a free live database for the
 * website. Setup takes about 10 minutes, no coding needed beyond
 * pasting this file in.
 *
 * SETUP
 * 1. Go to sheets.google.com and create a new blank spreadsheet.
 *    Rename the first tab "Readings" (bottom-left tab name).
 * 2. In row 1, add these column headers exactly, one per cell:
 *    date | lang | first_citation | first_text | psalm_citation |
 *    psalm_text | gospel_citation | gospel_text | updated_at
 * 3. In the Sheet, go to Extensions > Apps Script.
 * 4. Delete any starter code in the editor, paste this whole file in.
 * 5. Click the gear icon (Project Settings) and note the Script ID
 *    is not needed — skip this step.
 * 6. Click "Deploy" > "New deployment".
 *    - Click the gear next to "Select type" and choose "Web app".
 *    - Description: anything, e.g. "readings api"
 *    - Execute as: Me
 *    - Who has access: Anyone
 *    - Click Deploy. Authorize when Google asks (it's your own script).
 * 7. Copy the "Web app URL" it gives you — looks like:
 *    https://script.google.com/macros/s/AKfycb.../exec
 * 8. Paste that URL into index.html where it says
 *    API_URL = "PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE";
 * 9. Back in this script editor, go to Project Settings > Script
 *    Properties > Add script property. Key: ADMIN_PIN, Value: your
 *    real PIN (change it from the default "2026"). Save.
 *
 * That's it — the website now reads and writes to this Sheet.
 * You can open the Sheet any time to see every reading ever
 * published, per day, per language, in plain rows.
 */

const SHEET_NAME = "Readings";

function getSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
}

function getAdminPin() {
  const stored = PropertiesService.getScriptProperties().getProperty("ADMIN_PIN");
  return stored || "2026"; // change this default via Script Properties, see setup step 9
}

/**
 * GET /exec?date=2026-07-14
 * Returns { "en": {first:{citation,text}, psalm:{...}, gospel:{...}}, "fr": {...} }
 * for every language published on that date.
 */
function doGet(e) {
  const sheet = getSheet();
  const date = (e.parameter.date || "").trim();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = {};
  headers.forEach((h, i) => (col[h] = i));

  const result = {};
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[col.date]).trim() !== date) continue;
    const lang = row[col.lang];
    result[lang] = {
      first: { citation: row[col.first_citation], text: row[col.first_text] },
      psalm: { citation: row[col.psalm_citation], text: row[col.psalm_text] },
      gospel: { citation: row[col.gospel_citation], text: row[col.gospel_text] }
    };
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * POST /exec
 * Body (JSON): { pin, date, lang, first_citation, first_text,
 *                psalm_citation, psalm_text, gospel_citation, gospel_text }
 * Validates the PIN server-side, then inserts or updates the row
 * for that date+language.
 */
function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ ok: false, error: "Bad request body" });
  }

  if (body.pin !== getAdminPin()) {
    return jsonResponse({ ok: false, error: "Incorrect PIN" });
  }
  if (!body.date || !body.lang) {
    return jsonResponse({ ok: false, error: "Missing date or language" });
  }

  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = {};
  headers.forEach((h, i) => (col[h] = i));

  let targetRow = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][col.date]).trim() === body.date && data[i][col.lang] === body.lang) {
      targetRow = i + 1; // sheet rows are 1-indexed
      break;
    }
  }

  const now = new Date().toISOString();
  const rowValues = [
    body.date,
    body.lang,
    body.first_citation || "",
    body.first_text || "",
    body.psalm_citation || "",
    body.psalm_text || "",
    body.gospel_citation || "",
    body.gospel_text || "",
    now
  ];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return jsonResponse({ ok: true });
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
