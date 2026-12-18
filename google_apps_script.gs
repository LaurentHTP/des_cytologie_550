// À coller dans Google Sheets -> Extensions -> Apps Script
// Puis : Déployer -> Nouveau déploiement -> Application Web
// Exécuter en tant que : Moi | Qui a accès : Tout le monde (protégé par SECRET_TOKEN)

const SECRET_TOKEN = "CHANGE_ME_TOKEN_DES_2026";
const SHEET_NAME = "Annotations";

function _getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow([
      "blind_id", "blind_order", "qc_level", "cell_class", "morpho_status",
      "updated_at", "elapsed_ms", "comment", "record_json"
    ]);
  }
  return sh;
}

function _jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const token = (e && e.parameter && e.parameter.token) || "";
  if (SECRET_TOKEN && token !== SECRET_TOKEN) {
    return _jsonOut({ ok: false, error: "Unauthorized" });
  }
  const sh = _getSheet();
  const rows = sh.getDataRange().getValues();
  const latest = {};
  for (let i = 1; i < rows.length; i++) {
    const bid = rows[i][0];
    const raw = rows[i][8];
    if (bid && raw) {
      try {
        latest[bid] = JSON.parse(raw);
      } catch (err) {}
    }
  }
  return _jsonOut({ ok: true, annotations: latest });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    if (SECRET_TOKEN && payload.token !== SECRET_TOKEN) {
      return _jsonOut({ ok: false, error: "Unauthorized" });
    }
    const rec = payload.record;
    if (!rec || !rec.blind_id) {
      return _jsonOut({ ok: false, error: "Missing record" });
    }
    const sh = _getSheet();
    sh.appendRow([
      rec.blind_id,
      rec.blind_order || "",
      rec.qc_level || "",
      rec.cell_class || "",
      rec.morpho_status || "",
      rec.updated_at || new Date().toISOString(),
      rec.elapsed_ms || "",
      rec.comment || "",
      JSON.stringify(rec)
    ]);
    return _jsonOut({ ok: true, blind_id: rec.blind_id });
  } catch (err) {
    return _jsonOut({ ok: false, error: String(err) });
  }
}
