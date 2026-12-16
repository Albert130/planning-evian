/**
 * Planning des réservations Evian — "base de données" Google Sheet.
 *
 * Ce script est publié en "Application Web" (exécuter en tant que : moi,
 * accès : tout le monde). La page web (GitHub Pages) l'appelle pour lire
 * et enregistrer les réservations dans la Google Sheet ci-dessous.
 *
 * Les réglages (capacités, tarif, code administrateur) se modifient
 * directement dans l'onglet "Paramètres" de la Google Sheet.
 */

var SPREADSHEET_ID = '1E11m-orj0N5u8vxDRcszf-uXyXGEVT5STRXpAm8fvMw';

var SHEET_RESA = 'Réservations';
var SHEET_PARAMS = 'Paramètres';
var HEADERS = ['ID', 'Créée le', 'Espace', 'Arrivée', 'Départ', 'Personnes',
               'Famille / responsable', 'Commentaire', 'Code modif', 'Statut',
               'Modifiée le'];

var DEFAULT_PARAMS = [
  ['Paramètre', 'Valeur', 'Explication'],
  ['Capacité Appartement', 6, 'Nombre de couchages (2 lits doubles + canapé)'],
  ['Capacité Bibliothèque', 8, 'Nombre de couchages (2 lits doubles + 4 lits simples)'],
  ['Tarif par nuit et par personne (€)', 5, 'Forfait journalier'],
  ['Code administrateur', '', 'Permet de modifier ou annuler n\'importe quelle réservation'],
  ['Nom affiché', 'Evian — planning de la maison', 'Titre de la page']
];

/* ------------------------------------------------------------------ */
/* Point d'entrée : à lancer une fois depuis l'éditeur (bouton Exécuter) */
/* ------------------------------------------------------------------ */
function installer() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  ss.setSpreadsheetLocale('fr_FR');
  ss.setSpreadsheetTimeZone('Europe/Paris');

  var resa = ss.getSheetByName(SHEET_RESA);
  if (!resa) {
    resa = ss.getSheets()[0];
    if (resa.getLastRow() > 1) resa = ss.insertSheet(SHEET_RESA);
    resa.setName(SHEET_RESA);
  }
  resa.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#dbeaf7');
  resa.setFrozenRows(1);
  resa.getRange('A:K').setNumberFormat('@');
  resa.getRange('F:F').setNumberFormat('0');
  resa.setColumnWidth(7, 220);
  resa.setColumnWidth(8, 280);

  var params = ss.getSheetByName(SHEET_PARAMS);
  if (!params) {
    params = ss.insertSheet(SHEET_PARAMS);
    var rows = DEFAULT_PARAMS.map(function (r) { return r.slice(); });
    rows[4][1] = genCode_(6);
    params.getRange(1, 1, rows.length, 3).setValues(rows);
    params.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#dbeaf7');
    params.setColumnWidth(1, 260);
    params.setColumnWidth(2, 220);
    params.setColumnWidth(3, 420);
    params.getRange('B5').setNumberFormat('@');
  }
  Logger.log('Installation terminée. Code administrateur : ' + getParams_().adminCode);
}

/* ------------------------------------------------------------------ */
/* API web                                                             */
/* ------------------------------------------------------------------ */
function doGet(e) {
  try {
    return json_(publicData_());
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var res;
    if (body.action === 'add') res = add_(body);
    else if (body.action === 'update') res = update_(body);
    else if (body.action === 'cancel') res = cancel_(body);
    else if (body.action === 'check') res = checkCode_(body);
    else throw new Error('Action inconnue.');
    var out = publicData_();
    for (var k in res) out[k] = res[k];
    return json_(out);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ------------------------------------------------------------------ */
function publicData_() {
  var p = getParams_();
  var list = readAll_().filter(function (r) { return r.statut !== 'annulée'; })
    .map(function (r) {
      return { id: r.id, espace: r.espace, arrivee: r.arrivee, depart: r.depart,
               personnes: r.personnes, famille: r.famille, commentaire: r.commentaire };
    });
  return {
    ok: true,
    config: {
      titre: p.titre,
      tarif: p.tarif,
      espaces: [
        { id: 'Appartement', nom: 'Appartement', capacite: p.capAppart,
          detail: '2 lits doubles + 1 canapé' },
        { id: 'Bibliothèque', nom: 'Bibliothèque', capacite: p.capBiblio,
          detail: '2 lits doubles + 4 lits simples (dernier étage)' }
      ]
    },
    reservations: list
  };
}

function add_(b) {
  var r = validate_(b, null);
  var sh = sheet_();
  var id = 'R' + new Date().getTime().toString(36).toUpperCase();
  var code = genCode_(4);
  var now = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd HH:mm');
  sh.appendRow([id, now, r.espace, r.arrivee, r.depart, r.personnes,
                r.famille, r.commentaire, code, 'confirmée', '']);
  return { saved: { id: id, code: code } };
}

function update_(b) {
  var row = findRow_(b.id);
  authorize_(row, b.code);
  var r = validate_(b, b.id);
  var sh = sheet_();
  var now = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd HH:mm');
  sh.getRange(row.rowIndex, 3, 1, 6).setValues([[r.espace, r.arrivee, r.depart,
      r.personnes, r.famille, r.commentaire]]);
  sh.getRange(row.rowIndex, 11).setValue(now);
  return { saved: { id: b.id } };
}

function cancel_(b) {
  var row = findRow_(b.id);
  authorize_(row, b.code);
  var sh = sheet_();
  var now = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd HH:mm');
  sh.getRange(row.rowIndex, 10, 1, 2).setValues([['annulée', now]]);
  return { cancelled: b.id };
}

function checkCode_(b) {
  var row = findRow_(b.id);
  authorize_(row, b.code);
  return { codeOk: true };
}

/* ------------------------------------------------------------------ */
function validate_(b, ignoreId) {
  var p = getParams_();
  var espace = String(b.espace || '');
  var cap = espace === 'Appartement' ? p.capAppart
          : espace === 'Bibliothèque' ? p.capBiblio : 0;
  if (!cap) throw new Error('Choisissez un espace (Appartement ou Bibliothèque).');
  var arrivee = String(b.arrivee || ''), depart = String(b.depart || '');
  var re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(arrivee) || !re.test(depart)) throw new Error('Dates invalides.');
  if (depart <= arrivee) throw new Error('La date de départ doit être après la date d\'arrivée.');
  if (nights_(arrivee, depart) > 90) throw new Error('Séjour trop long (90 nuits maximum).');
  var personnes = parseInt(b.personnes, 10);
  if (!(personnes >= 1)) throw new Error('Indiquez le nombre de personnes.');
  var famille = String(b.famille || '').trim().slice(0, 120);
  if (!famille) throw new Error('Indiquez le nom de la famille ou du responsable.');
  var commentaire = String(b.commentaire || '').trim().slice(0, 500);

  // Contrôle de capacité, nuit par nuit
  var others = readAll_().filter(function (r) {
    return r.statut !== 'annulée' && r.espace === espace && r.id !== ignoreId;
  });
  var d = arrivee;
  while (d < depart) {
    var used = 0;
    for (var i = 0; i < others.length; i++) {
      if (others[i].arrivee <= d && d < others[i].depart) used += others[i].personnes;
    }
    if (used + personnes > cap) {
      throw new Error('Plus assez de place dans « ' + espace + ' » la nuit du ' +
        frDate_(d) + ' : ' + Math.max(cap - used, 0) + ' place(s) libre(s) sur ' + cap + '.');
    }
    d = addDays_(d, 1);
  }
  return { espace: espace, arrivee: arrivee, depart: depart, personnes: personnes,
           famille: famille, commentaire: commentaire };
}

function authorize_(row, code) {
  code = String(code || '').trim().toUpperCase();
  var admin = String(getParams_().adminCode || '').trim().toUpperCase();
  if (!code || (code !== String(row.code).toUpperCase() && code !== admin)) {
    throw new Error('Code de modification incorrect.');
  }
}

function findRow_(id) {
  var all = readAll_();
  for (var i = 0; i < all.length; i++) {
    if (all[i].id === id && all[i].statut !== 'annulée') return all[i];
  }
  throw new Error('Réservation introuvable.');
}

function readAll_() {
  var sh = sheet_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  var vals = sh.getRange(2, 1, n - 1, 10).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    if (!v[0]) continue;
    out.push({
      rowIndex: i + 2, id: String(v[0]), espace: String(v[2]),
      arrivee: isoDate_(v[3]), depart: isoDate_(v[4]),
      personnes: parseInt(v[5], 10) || 0, famille: String(v[6]),
      commentaire: String(v[7]), code: String(v[8]), statut: String(v[9])
    });
  }
  return out;
}

function getParams_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(SHEET_PARAMS);
  var map = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      map[String(r[0]).trim()] = r[1];
    });
  }
  function num(k, d) { var x = parseFloat(String(map[k]).replace(',', '.')); return isNaN(x) ? d : x; }
  return {
    capAppart: num('Capacité Appartement', 6),
    capBiblio: num('Capacité Bibliothèque', 8),
    tarif: num('Tarif par nuit et par personne (€)', 5),
    adminCode: map['Code administrateur'] || '',
    titre: map['Nom affiché'] || 'Evian — planning de la maison'
  };
}

function sheet_() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_RESA);
  if (!sh) throw new Error('Onglet « Réservations » introuvable : lancez installer().');
  return sh;
}

/* ------------------------------------------------------------------ */
function isoDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Europe/Paris', 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); // 15/07/2027
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s;
}
function addDays_(iso, n) {
  var d = new Date(iso + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
function nights_(a, b) {
  return Math.round((new Date(b + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 86400000);
}
function frDate_(iso) { var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function genCode_(n) {
  var chars = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', s = '';
  for (var i = 0; i < n; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
