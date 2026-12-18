// À coller dans Google Sheets > Extensions > Apps Script, puis Déployer > Application Web
// (Exécuter en tant que : Moi — Qui a accès : Tout le monde)

const MOT_DE_PASSE = 'mean girls';   // le mot magique du backoffice

// Le site envoie chaque réponse ici : une ligne par clic (date, prénom, réponse)
function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Date', 'Prénom', 'Réponse']);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  const data = JSON.parse((e.postData && e.postData.contents) || '{}');
  const clean = v => {
    v = String(v || '').trim().slice(0, 60);
    return /^[=+\-@]/.test(v) ? "'" + v : v;
  };
  if (!clean(data.prenom)) return ContentService.createTextOutput('vide');
  sheet.appendRow([new Date(), clean(data.prenom), clean(data.reponse)]);
  return ContentService.createTextOutput('ok');
}

// Le backoffice lit les réponses ici, seulement avec le bon mot de passe
function doGet(e) {
  const key = String((e.parameter && e.parameter.key) || '').trim().toLowerCase();
  let out;
  if (key !== MOT_DE_PASSE) {
    out = { ok: false };
  } else {
    const rows = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues().slice(1);
    out = { ok: true, rows: rows.map(r => ({ date: r[0], prenom: r[1], reponse: r[2] })) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
