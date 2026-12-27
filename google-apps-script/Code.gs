// Script Google Apps Script qui stocke les données de l'application.
//
// À coller dans le projet Apps Script existant, à la place de l'ancien code,
// après avoir remplacé SHEET_ID. Puis : Déployer ▸ Gérer les déploiements ▸
// ✏️ ▸ Version : Nouvelle version ▸ Déployer. L'adresse du script ne change
// pas et les données déjà présentes dans la feuille sont conservées.
//
// Par rapport à l'ancienne version :
//  - les données sont réparties sur plusieurs cellules. Une cellule Google
//    Sheets refuse plus de 50 000 caractères : au-delà, plus rien n'était
//    enregistré ;
//  - un seul appareil écrit à la fois, et une écriture préparée à partir d'une
//    version dépassée est refusée. L'application relit alors, fusionne et
//    recommence.
//
// Ce script reste ouvert à quiconque connaît son adresse.

var SHEET_ID = 'REMPLACER_PAR_L_IDENTIFIANT_DE_LA_FEUILLE';
var TROZO = 45000;

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var datos = JSON.parse(e.postData.contents);
    var actual = JSON.parse(leer_());
    // Les anciennes versions de l'application n'envoient pas « base »
    if (datos.base !== undefined && actual.rev && datos.base !== actual.rev) return texto_('CONFLICTO');
    delete datos.base;
    datos.rev = Utilities.getUuid();
    escribir_(JSON.stringify(datos));
    return texto_('OK');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return ContentService.createTextOutput(leer_()).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function hoja_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
}

// La première cellule contient le début du JSON, comme dans l'ancienne version.
// Les suivantes commencent par « | » pour que Sheets ne les prenne jamais pour
// un nombre ou une formule.
function leer_() {
  var hoja = hoja_(), filas = hoja.getLastRow();
  if (!filas) return '{}';
  return hoja.getRange(1, 1, filas, 1).getValues().map(function (f, i) {
    return i ? String(f[0]).slice(1) : String(f[0]);
  }).join('') || '{}';
}

function escribir_(json) {
  // Tout en ASCII : un emoji coupé entre deux cellules serait abîmé.
  json = json.replace(/[\u0080-\uffff]/g, function (c) {
    return '\\u' + ('0000' + c.charCodeAt(0).toString(16)).slice(-4);
  });
  var hoja = hoja_(), filas = [];
  for (var i = 0; i < json.length; i += TROZO) filas.push([(i ? '|' : '') + json.substr(i, TROZO)]);
  while (filas.length < hoja.getLastRow()) filas.push(['']);
  if (filas.length > hoja.getMaxRows()) hoja.insertRowsAfter(hoja.getMaxRows(), filas.length - hoja.getMaxRows());
  hoja.getRange(1, 1, filas.length, 1).setNumberFormat('@').setValues(filas);
}

function texto_(t) {
  return ContentService.createTextOutput(t);
}
