// À coller dans Google Sheets > Extensions > Apps Script, puis Déployer > Application Web
// (Exécuter en tant que : Moi — Qui a accès : Tout le monde)
//
// 🔐 Mot de passe du backoffice : il n'est PAS dans ce fichier.
// Apps Script > ⚙️ Paramètres du projet > Propriétés du script > Ajouter une propriété
//   Propriété : ADMIN_PASSWORD     Valeur : ton mot de passe

const COLONNES = ['Date', 'Prénom', 'Réponse', 'Burn Book'];

function feuille_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  sheet.getRange(1, 1, 1, COLONNES.length).setValues([COLONNES]).setFontWeight('bold');
  return sheet;
}

function propre_(v, max) {
  v = String(v || '').trim().slice(0, max);
  return /^[=+\-@]/.test(v) ? "'" + v : v;   // évite les formules injectées
}

// Le site envoie une réponse ici. Si le prénom existe déjà, sa ligne est remplacée.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse((e.postData && e.postData.contents) || '{}');
    const prenom = propre_(data.prenom, 40);
    const reponse = ['oui', 'peut-etre', 'non'].indexOf(data.reponse) >= 0 ? data.reponse : '';
    if (!prenom || !reponse) return ContentService.createTextOutput('vide');

    const sheet = feuille_();
    const ligne = [new Date(), prenom, reponse, propre_(data.burnbook, 140)];
    const last = sheet.getLastRow();
    let row = 0;
    if (last > 1) {
      const noms = sheet.getRange(2, 2, last - 1, 1).getValues();
      const cle = prenom.replace(/^'/, '').toLowerCase();
      for (let i = 0; i < noms.length; i++) {
        if (String(noms[i][0]).replace(/^'/, '').trim().toLowerCase() === cle) { row = i + 2; break; }
      }
    }
    if (row) sheet.getRange(row, 1, 1, ligne.length).setValues([ligne]);
    else sheet.appendRow(ligne);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// Le backoffice lit les réponses ici, seulement avec le bon mot de passe.
function doGet(e) {
  const attendu = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  const key = String((e.parameter && e.parameter.key) || '');
  let out = { ok: false };
  if (attendu && key === attendu) {
    const rows = feuille_().getDataRange().getValues().slice(1);
    out = { ok: true, rows: rows.map(r => ({ date: r[0], prenom: r[1], reponse: r[2], burnbook: r[3] || '' })) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
