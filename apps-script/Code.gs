/**
 * Planning des réservations Evian — "base de données" Google Sheet.
 * Version 2 (16/12/2026) : séjours sur plusieurs espaces, surbooking autorisé,
 * plus de code de modification, coordonnées bancaires dans « Paramètres ».
 *
 * Publié en "Application Web" (exécuter en tant que : moi, accès : tout le
 * monde). La page web (GitHub Pages) l'appelle pour lire et enregistrer.
 * Les réglages se modifient dans l'onglet "Paramètres" de la Google Sheet.
 */

var SPREADSHEET_ID = '1E11m-orj0N5u8vxDRcszf-uXyXGEVT5STRXpAm8fvMw';

var SHEET_RESA = 'Réservations';
var SHEET_PARAMS = 'Paramètres';
var HEADERS = ['ID', 'Créée le', 'Espace', 'Arrivée', 'Départ', 'Personnes',
               'Famille / responsable', 'Commentaire', 'Code modif', 'Statut',
               'Modifiée le', 'Séjour'];
var NCOL = HEADERS.length;

var DEFAULT_PARAMS = [
  ['Capacité Appartement', 6, 'Nombre de couchages (2 lits doubles + canapé)'],
  ['Capacité Bibliothèque', 8, 'Nombre de couchages (2 lits doubles + 4 lits simples)'],
  ['Tarif par nuit et par personne (€)', 5, 'Forfait journalier'],
  ['Code administrateur', '', '(plus utilisé)'],
  ['Nom affiché', 'Evian — planning de la maison', 'Titre de la page'],
  ['Titulaire du compte', 'VETTESE HELENE', 'Nom exact du titulaire, pour le virement'],
  ['IBAN', 'FR76 4061 8803 6300 0403 2728 117', 'Compte de l\'indivision'],
  ['BIC', 'BOUSFRPPXXX', '']
];

/* À lancer une fois depuis l'éditeur (bouton Exécuter) après chaque mise à jour */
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
  resa.getRange(1, 1, 1, NCOL).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#dbeaf7');
  resa.setFrozenRows(1);
  resa.getRange('A:L').setNumberFormat('@');
  resa.getRange('F:F').setNumberFormat('0');
  resa.setColumnWidth(7, 220);
  resa.setColumnWidth(8, 280);
  ensureParams_();
  Logger.log('Installation terminée.');
}

function ensureParams_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(SHEET_PARAMS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_PARAMS);
    sh.getRange(1, 1, 1, 3).setValues([['Paramètre', 'Valeur', 'Explication']])
      .setFontWeight('bold').setBackground('#dbeaf7');
    sh.setColumnWidth(1, 260); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 420);
  }
  var have = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
      .forEach(function (r) { have[String(r[0]).trim()] = 1; });
  }
  DEFAULT_PARAMS.forEach(function (row) {
    if (!have[row[0]]) {
      var r = sh.getLastRow() + 1;
      sh.getRange(r, 2).setNumberFormat('@');
      sh.getRange(r, 1, 1, 3).setValues([row]);
    }
  });
}

/* ------------------------------------------------------------------ */
function doGet(e) {
  try { return json_(publicData_()); }
  catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var res;
    if (body.action === 'save') res = save_(body);
    else if (body.action === 'cancel') res = cancel_(body);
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
      return { id: r.id, sejour: r.sejour, espace: r.espace, arrivee: r.arrivee,
               depart: r.depart, personnes: r.personnes, famille: r.famille,
               commentaire: r.commentaire };
    });
  return {
    ok: true,
    config: {
      titre: p.titre, tarif: p.tarif,
      paiement: { titulaire: p.titulaire, iban: p.iban, bic: p.bic },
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

/**
 * Crée ou modifie un séjour : mêmes dates, même famille, une ligne par espace.
 * body = { sejour?, arrivee, depart, famille, commentaire,
 *          items: [{ espace, personnes }] }
 */
function save_(b) {
  var v = validate_(b);
  var sh = sheet_();
  var now = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd HH:mm');
  var sejour = b.sejour ? String(b.sejour) : 'S' + new Date().getTime().toString(36).toUpperCase();
  var existing = b.sejour ? readAll_().filter(function (r) {
    return r.sejour === sejour && r.statut !== 'annulée';
  }) : [];
  if (b.sejour && !existing.length) throw new Error('Séjour introuvable (il a peut-être été annulé).');

  var byEspace = {};
  existing.forEach(function (r) { byEspace[r.espace] = r; });
  var kept = {};
  v.items.forEach(function (it, i) {
    var row = byEspace[it.espace];
    if (row) {
      sh.getRange(row.rowIndex, 3, 1, 6).setValues([[it.espace, v.arrivee, v.depart,
          it.personnes, v.famille, v.commentaire]]);
      sh.getRange(row.rowIndex, 11).setValue(now);
      kept[it.espace] = 1;
    } else {
      var id = 'R' + (new Date().getTime() + i).toString(36).toUpperCase();
      sh.appendRow([id, now, it.espace, v.arrivee, v.depart, it.personnes,
                    v.famille, v.commentaire, '', 'confirmée', '', sejour]);
    }
  });
  existing.forEach(function (r) {
    if (!kept[r.espace]) sh.getRange(r.rowIndex, 10, 1, 2).setValues([['annulée', now]]);
  });
  return { saved: { sejour: sejour } };
}

function cancel_(b) {
  var sejour = String(b.sejour || '');
  var rows = readAll_().filter(function (r) { return r.sejour === sejour && r.statut !== 'annulée'; });
  if (!rows.length) throw new Error('Séjour introuvable.');
  var sh = sheet_();
  var now = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd HH:mm');
  rows.forEach(function (r) { sh.getRange(r.rowIndex, 10, 1, 2).setValues([['annulée', now]]); });
  return { cancelled: sejour };
}

function validate_(b) {
  var arrivee = String(b.arrivee || ''), depart = String(b.depart || '');
  var re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(arrivee) || !re.test(depart)) throw new Error('Dates invalides.');
  if (depart <= arrivee) throw new Error('La date de départ doit être après la date d\'arrivée.');
  if (nights_(arrivee, depart) > 120) throw new Error('Séjour trop long (120 nuits maximum).');
  var famille = String(b.famille || '').trim().slice(0, 120);
  if (!famille) throw new Error('Indiquez le nom de la famille ou du responsable.');
  var commentaire = String(b.commentaire || '').trim().slice(0, 500);
  var seen = {}, items = [];
  (b.items || []).forEach(function (it) {
    var e = String(it.espace || '');
    if (e !== 'Appartement' && e !== 'Bibliothèque') throw new Error('Espace inconnu.');
    if (seen[e]) return; seen[e] = 1;
    var p = parseInt(it.personnes, 10);
    if (!(p >= 1 && p <= 50)) throw new Error('Indiquez le nombre de personnes pour « ' + e + ' ».');
    items.push({ espace: e, personnes: p });
  });
  if (!items.length) throw new Error('Choisissez au moins un espace.');
  // Pas de refus en cas de dépassement : la page affiche une alerte.
  return { arrivee: arrivee, depart: depart, famille: famille, commentaire: commentaire, items: items };
}

/* ------------------------------------------------------------------ */
function readAll_() {
  var sh = sheet_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  var vals = sh.getRange(2, 1, n - 1, NCOL).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    if (!v[0]) continue;
    out.push({
      rowIndex: i + 2, id: String(v[0]), espace: String(v[2]),
      arrivee: isoDate_(v[3]), depart: isoDate_(v[4]),
      personnes: parseInt(v[5], 10) || 0, famille: String(v[6]),
      commentaire: String(v[7]), statut: String(v[9]),
      sejour: String(v[11] || v[0])
    });
  }
  return out;
}

function getParams_() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_PARAMS);
  var map = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      map[String(r[0]).trim()] = r[1];
    });
  }
  var def = {};
  DEFAULT_PARAMS.forEach(function (r) { def[r[0]] = r[1]; });
  function val(k) { return (map[k] === undefined || map[k] === '') ? def[k] : map[k]; }
  function num(k) { var x = parseFloat(String(val(k)).replace(',', '.')); return isNaN(x) ? def[k] : x; }
  return {
    capAppart: num('Capacité Appartement'),
    capBiblio: num('Capacité Bibliothèque'),
    tarif: num('Tarif par nuit et par personne (€)'),
    titre: String(val('Nom affiché')),
    titulaire: String(val('Titulaire du compte')),
    iban: String(val('IBAN')),
    bic: String(val('BIC'))
  };
}

function sheet_() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_RESA);
  if (!sh) throw new Error('Onglet « Réservations » introuvable : lancez installer().');
  return sh;
}

function isoDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Europe/Paris', 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s;
}
function nights_(a, b) {
  return Math.round((new Date(b + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 86400000);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
