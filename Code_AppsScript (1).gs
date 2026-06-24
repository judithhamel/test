// ============================================================
//  SYSTÈME COUPONS REPAS — Google Apps Script
//  À coller dans : Extensions > Apps Script de ta Google Sheet
// ============================================================

const SHEET_NAME = "Feuille 1"; // ← Changer si ton onglet s'appelle autrement

function doGet(e) {
  const action = e.parameter.action;
  let result;

  try {
    switch (action) {
      case "getAll": result = getAll();                    break;
      case "update": result = updateRow(e.parameter);     break;
      case "add":    result = addRow(e.parameter);        break;
      case "delete": result = deleteRow(e.parameter);     break;
      case "reset":  result = resetRow(e.parameter);      break;
      default:       result = { error: "Action inconnue" };
    }
  } catch (err) {
    result = { error: err.message };
  }

  // CORS: autoriser toutes les origines via ContentService
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, ...result }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Signatures trop longues pour GET → endpoint dédié POST
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch(err) { data = {}; }

  let result;
  try {
    switch (data.action) {
      case "update": result = updateRow(data); break;
      case "add":    result = addRow(data);    break;
      default:       result = { error: "Action inconnue" };
    }
  } catch(err) {
    result = { error: err.message };
  }

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, ...result }))
    .setMimeType(ContentService.MimeType.JSON);
}

// --- Lire toutes les lignes ---
function getAll() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const rows  = sheet.getDataRange().getValues();
  const people = rows.slice(1).map((row, i) => ({
    rowIndex:  i + 2,
    nom:       String(row[0] || ""),
    prenom:    String(row[1] || ""),
    autorise:  Number(row[2]) || 0,
    recupere:  Number(row[3]) || 0,
    signature: String(row[4] || ""),
    date:      String(row[5] || "")
  }));
  return { people };
}

// --- Mettre à jour (signature + coupons) ---
function updateRow(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const row = Number(data.rowIndex);
  sheet.getRange(row, 4).setValue(Number(data.recupere) || 0);
  if (data.signature) sheet.getRange(row, 5).setValue(data.signature);
  sheet.getRange(row, 6).setValue(new Date().toLocaleString("fr-CA"));
  return { updated: row };
}

// --- Ajouter ---
function addRow(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  sheet.appendRow([data.nom, data.prenom, Number(data.autorise) || 0, 0, "", ""]);
  return { added: true };
}

// --- Supprimer ---
function deleteRow(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  sheet.deleteRow(Number(data.rowIndex));
  return { deleted: true };
}

// --- Réinitialiser ---
function resetRow(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const row = Number(data.rowIndex);
  sheet.getRange(row, 4).setValue(0);
  sheet.getRange(row, 5).setValue("");
  sheet.getRange(row, 6).setValue("");
  return { reset: row };
}
