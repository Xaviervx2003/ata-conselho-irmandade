const SHEET_NAME = 'Assinaturas';
const HEADERS = ['ataId', 'memberId', 'name', 'role', 'timestamp', 'hash', 'signatureDataUrl', 'manifestacao'];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    return sheet;
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    return sheet;
  }
  const currentHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), HEADERS.length)).getValues()[0];
  if (String(currentHeaders[7] || '').trim() !== 'manifestacao') {
    sheet.getRange(1, 8).setValue('manifestacao');
  }
  return sheet;
}

function getSignaturesByAta_(sheet, ataId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const numCols = Math.max(sheet.getLastColumn(), HEADERS.length);
  const rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]) === String(ataId)) {
      list.push({
        ataId: String(r[0] || ''),
        memberId: String(r[1] || ''),
        name: String(r[2] || ''),
        role: String(r[3] || ''),
        timestamp: String(r[4] || ''),
        hash: String(r[5] || ''),
        signatureDataUrl: String(r[6] || ''),
        manifestacao: String(r[7] || '')
      });
    }
  }
  return list;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const ataId = (e && e.parameter && e.parameter.ataId) ? String(e.parameter.ataId) : 'ATA-002-2026';
    const sheet = getSheet_();
    return jsonOut_({ ok: true, ataId: ataId, signatures: getSignaturesByAta_(sheet, ataId) });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    if (body.action !== 'sign') {
      return jsonOut_({ ok: false, error: 'Ação inválida.' });
    }
    const ataId = String(body.ataId || 'ATA-002-2026');
    const memberId = String(body.memberId || '').trim();
    if (!memberId) return jsonOut_({ ok: false, error: 'memberId obrigatório.' });

    const sheet = getSheet_();
    const existing = getSignaturesByAta_(sheet, ataId);
    if (existing.some(function (s) { return s.memberId === memberId; })) {
      return jsonOut_({ ok: true, alreadySigned: true, signatures: existing });
    }

    sheet.appendRow([
      ataId,
      memberId,
      String(body.name || ''),
      String(body.role || ''),
      String(body.timestamp || ''),
      String(body.hash || ''),
      String(body.signatureDataUrl || ''),
      String(body.manifestacao || '')
    ]);

    return jsonOut_({ ok: true, alreadySigned: false, signatures: getSignaturesByAta_(sheet, ataId) });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}
