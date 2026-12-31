/**
 * Planning des réservations Evian — "base de données" Google Sheet.
 * Version 3 (30/12/2026) : statut payé, contact, historique des modifications,
 * onglet Infos pratiques, récapitulatif par e-mail le 1er et le 15 du mois,
 * code de paiement par séjour (à mettre dans le libellé du virement),
 * coche « Payé » automatique à partir de l'onglet « Virements ».
 *
 * Publié en "Application Web" (exécuter en tant que : moi, accès : tout le
 * monde). La page web (GitHub Pages) l'appelle pour lire et enregistrer.
 * Les réglages se modifient dans l'onglet "Paramètres" de la Google Sheet.
 */

var SPREADSHEET_ID = '1E11m-orj0N5u8vxDRcszf-uXyXGEVT5STRXpAm8fvMw';

var SHEET_RESA = 'Réservations';
var SHEET_PARAMS = 'Paramètres';
var SHEET_HISTO = 'Historique';
var SHEET_INFOS = 'Infos';
var SHEET_VIR = 'Virements';
var HEADERS = ['ID', 'Créée le', 'Espace', 'Arrivée', 'Départ', 'Personnes',
               'Famille / responsable', 'Commentaire', 'Code paiement', 'Statut',
               'Modifiée le', 'Séjour', 'Payé', 'Contact'];
var NCOL = HEADERS.length;
var COL_PAYE = 13, COL_CONTACT = 14;
var PAGE_URL = 'https://albert130.github.io/planning-evian/';

var DEFAULT_PARAMS = [
  ['Capacité Appartement', 6, 'Nombre de couchages (2 lits doubles + canapé)'],
  ['Capacité Bibliothèque', 8, 'Nombre de couchages (2 lits doubles + 4 lits simples)'],
  ['Tarif par nuit et par personne (€)', 5, 'Forfait journalier'],
  ['Code administrateur', '', '(plus utilisé)'],
  ['Nom affiché', 'Evian — planning de la maison', 'Titre de la page'],
  ['Titulaire du compte', 'Villa Duplan', 'Nom du bénéficiaire affiché pour le virement'],
  ['IBAN', 'FR76 4061 8803 6300 0403 2728 117', 'Compte de l\'indivision'],
  ['BIC', 'BOUSFRPPXXX', ''],
  ['E-mail récapitulatif', 'albert.arnulf@gmail.com', 'Reçoit le récapitulatif le 1er et le 15 du mois (plusieurs adresses : séparer par des virgules)']
];

var DEFAULT_INFOS = [
  ['Adresse', '(à compléter)'],
  ['Clés', '(où les trouver, à qui les rendre)'],
  ['Wifi', '(nom du réseau et mot de passe — attention, la page est visible par toute personne qui a le lien)'],
  ['Ménage et départ', '(draps, poubelles, chauffage, volets…)'],
  ['Contacts utiles', '(voisins, plombier, chauffagiste…)']
];

/* ------------------------------------------------------------------ */
/* À lancer depuis l'éditeur (bouton Exécuter) après chaque mise à jour */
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
  if (resa.getMaxColumns() < NCOL) resa.insertColumnsAfter(resa.getMaxColumns(), NCOL - resa.getMaxColumns());
  resa.getRange(1, 1, 1, NCOL).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#dbeaf7');
  resa.setFrozenRows(1);
  resa.getRange('A:L').setNumberFormat('@');
  resa.getRange('N:N').setNumberFormat('@');
  resa.getRange('F:F').setNumberFormat('0');
  resa.setColumnWidth(7, 220);
  resa.setColumnWidth(8, 280);
  // Colonne "Payé" en cases à cocher
  var rows = Math.max(resa.getMaxRows() - 1, 1);
  resa.getRange(2, COL_PAYE, rows, 1).insertCheckboxes();
  resa.getRange(1, COL_PAYE).setNote('Cochez quand le séjour est payé : la page affiche alors « payé ».');
  resa.getRange(1, 9).setNote('Code à rappeler dans le libellé du virement, pour retrouver qui a payé.');
  // Code de paiement pour les séjours existants
  readAll_().forEach(function (r) { resa.getRange(r.rowIndex, 9).setValue(payCode_(r.sejour)); });

  ensureParams_();

  var h = ss.getSheetByName(SHEET_HISTO);
  if (!h) {
    h = ss.insertSheet(SHEET_HISTO);
    h.getRange(1, 1, 1, 5).setValues([['Date', 'Action', 'Séjour', 'Famille', 'Détail']])
     .setFontWeight('bold').setBackground('#dbeaf7');
    h.setFrozenRows(1);
    h.getRange('A:E').setNumberFormat('@');
    h.setColumnWidth(5, 520);
  }

  var inf = ss.getSheetByName(SHEET_INFOS);
  if (!inf) {
    inf = ss.insertSheet(SHEET_INFOS);
    inf.getRange(1, 1, 1, 2).setValues([['Rubrique', 'Texte affiché sur la page']])
       .setFontWeight('bold').setBackground('#dbeaf7');
    inf.getRange(2, 1, DEFAULT_INFOS.length, 2).setValues(DEFAULT_INFOS);
    inf.setColumnWidth(1, 200); inf.setColumnWidth(2, 600);
    inf.getRange('B:B').setWrap(true);
  }

  var vir = ss.getSheetByName(SHEET_VIR);
  if (!vir) {
    vir = ss.insertSheet(SHEET_VIR);
    vir.getRange(1, 1, 1, 6).setValues([['Date', 'Libellé du virement', 'Montant (€)',
      'Code trouvé', 'Séjour', 'Résultat']]).setFontWeight('bold').setBackground('#dbeaf7');
    vir.getRange(1, 4, 1, 3).setBackground('#eeeeee');
    vir.getRange(1, 2).setNote('Collez ici les virements reçus (copie du relevé ou export CSV Boursorama) : date, libellé, montant. ' +
      'Les colonnes grises sont remplies automatiquement chaque nuit, ou via le menu Evian › Rapprocher les virements.');
    vir.setFrozenRows(1);
    vir.setColumnWidth(2, 460); vir.setColumnWidth(5, 220); vir.setColumnWidth(6, 260);
  }

  // Rapprochement automatique des virements chaque nuit vers 6 h
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'rapprocherVirements') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('rapprocherVirements').timeBased().everyDays(1).atHour(6).create();

  // Récapitulatif par e-mail le 1er et le 15 de chaque mois, vers 8 h
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'envoyerRecap') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('envoyerRecap').timeBased().onMonthDay(1).atHour(8).create();
  ScriptApp.newTrigger('envoyerRecap').timeBased().onMonthDay(15).atHour(8).create();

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
               commentaire: r.commentaire, contact: r.contact, paye: r.paye,
               code: payCode_(r.sejour) };
    });
  return {
    ok: true,
    version: 3,
    config: {
      titre: p.titre, tarif: p.tarif,
      paiement: { titulaire: p.titulaire, iban: p.iban, bic: p.bic },
      espaces: [
        { id: 'Appartement', nom: 'Appartement', capacite: p.capAppart,
          detail: '2 lits doubles + 1 canapé' },
        { id: 'Bibliothèque', nom: 'Bibliothèque', capacite: p.capBiblio,
          detail: '2 lits doubles + 4 lits simples (dernier étage)' }
      ],
      infos: readInfos_()
    },
    reservations: list,
    historique: readHisto_(40)
  };
}

/**
 * Crée ou modifie un séjour : mêmes dates, même famille, une ligne par espace.
 * body = { sejour?, arrivee, depart, famille, commentaire, contact,
 *          items: [{ espace, personnes }] }
 */
function save_(b) {
  var v = validate_(b);
  var sh = sheet_();
  var now = nowStr_();
  var sejour = b.sejour ? String(b.sejour) : 'S' + new Date().getTime().toString(36).toUpperCase();
  var existing = b.sejour ? readAll_().filter(function (r) {
    return r.sejour === sejour && r.statut !== 'annulée';
  }) : [];
  if (b.sejour && !existing.length) throw new Error('Séjour introuvable (il a peut-être été annulé).');
  var before = existing.length ? describe_(existing) : '';

  var byEspace = {};
  existing.forEach(function (r) { byEspace[r.espace] = r; });
  var kept = {};
  v.items.forEach(function (it, i) {
    var row = byEspace[it.espace];
    if (row) {
      sh.getRange(row.rowIndex, 3, 1, 6).setValues([[it.espace, v.arrivee, v.depart,
          it.personnes, v.famille, v.commentaire]]);
      sh.getRange(row.rowIndex, 11).setValue(now);
      sh.getRange(row.rowIndex, COL_CONTACT).setValue(v.contact);
      kept[it.espace] = 1;
    } else {
      var id = 'R' + (new Date().getTime() + i).toString(36).toUpperCase();
      var paye = existing.length ? existing[0].paye : false;
      sh.appendRow([id, now, it.espace, v.arrivee, v.depart, it.personnes,
                    v.famille, v.commentaire, payCode_(sejour), 'confirmée', '', sejour, paye, v.contact]);
      sh.getRange(sh.getLastRow(), COL_PAYE).insertCheckboxes();
      if (paye) sh.getRange(sh.getLastRow(), COL_PAYE).check();
    }
  });
  existing.forEach(function (r) {
    if (!kept[r.espace]) sh.getRange(r.rowIndex, 10, 1, 2).setValues([['annulée', now]]);
  });
  var after = describe_(v.items.map(function (it) {
    return { espace: it.espace, personnes: it.personnes, arrivee: v.arrivee, depart: v.depart };
  }));
  log_(existing.length ? 'Modification' : 'Nouvelle réservation', sejour, v.famille,
       existing.length ? (before === after ? 'Commentaire/contact modifiés' : before + '  →  ' + after) : after);
  return { saved: { sejour: sejour } };
}

function cancel_(b) {
  var sejour = String(b.sejour || '');
  var rows = readAll_().filter(function (r) { return r.sejour === sejour && r.statut !== 'annulée'; });
  if (!rows.length) throw new Error('Séjour introuvable.');
  var sh = sheet_();
  var now = nowStr_();
  rows.forEach(function (r) { sh.getRange(r.rowIndex, 10, 1, 2).setValues([['annulée', now]]); });
  log_('Annulation', sejour, rows[0].famille, describe_(rows));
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
  var contact = String(b.contact || '').trim().slice(0, 120);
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
  return { arrivee: arrivee, depart: depart, famille: famille, commentaire: commentaire,
           contact: contact, items: items };
}

/* ------------------------------------------------------------------ */
/* Menu dans la Google Sheet                                           */
/* ------------------------------------------------------------------ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Evian')
    .addItem('Rapprocher les virements', 'rapprocherVirements')
    .addItem('Envoyer le récapitulatif maintenant', 'envoyerRecap')
    .addToUi();
}

/* ------------------------------------------------------------------ */
/* Rapprochement : codes EVxxxxx trouvés dans l'onglet « Virements »    */
/* ------------------------------------------------------------------ */
function rapprocherVirements() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var vir = ss.getSheetByName(SHEET_VIR);
  if (!vir || vir.getLastRow() < 2) return;
  var p = getParams_();
  var rows = readAll_().filter(function (r) { return r.statut !== 'annulée'; });
  var stays = groupStays_(rows), byCode = {};
  stays.forEach(function (s) { s.code = payCode_(s.sejour); s.du = amount_(s, p.tarif); s.recu = 0; byCode[s.code] = s; });

  var n = vir.getLastRow() - 1;
  var vals = vir.getRange(2, 1, n, 3).getValues();
  var out = [], found = [];
  vals.forEach(function (v, i) {
    var lib = String(v[1] || '');
    var amt = parseAmount_(v[2]);
    if (!lib && !v[2]) { out.push(['', '', '']); return; }
    var flat = lib.toUpperCase().replace(/[\s\-_.]/g, ''), re = /EV[A-HJ-NP-Z2-9]{5}/g, m, cands = [];
    while ((m = re.exec(flat))) { cands.push(m[0]); re.lastIndex = m.index + 1; }
    if (!cands.length) { out.push(['', '', 'pas de code']); return; }
    var known = cands.filter(function (c) { return byCode[c]; });
    var code = known.length ? known[0] : cands[0], s = byCode[code];
    if (!s) { out.push([code, '', 'code inconnu (séjour annulé ?)']); return; }
    s.recu += amt; found.push({ i: i, s: s });
    out.push([code, s.famille + ' ' + frDate_(s.arrivee), '']);
  });
  found.forEach(function (f) {
    var s = f.s;
    out[f.i][2] = s.recu + 0.005 >= s.du ? 'payé (' + fmtEur_(s.recu) + ' / ' + fmtEur_(s.du) + ')'
                                         : 'partiel : ' + fmtEur_(s.recu) + ' / ' + fmtEur_(s.du);
  });
  vir.getRange(2, 4, n, 3).setValues(out);

  // Coche « Payé » (ne décoche jamais : une coche manuelle reste valable)
  var sh = sheet_(), now = nowStr_();
  stays.forEach(function (s) {
    if (s.recu > 0 && s.recu + 0.005 >= s.du && !s.paye) {
      rows.filter(function (r) { return r.sejour === s.sejour; })
          .forEach(function (r) { sh.getRange(r.rowIndex, COL_PAYE).check(); });
      log_('Paiement reçu', s.sejour, s.famille, fmtEur_(s.recu) + ' reçus pour ' + fmtEur_(s.du) + ' dus (code ' + s.code + ')');
    }
  });
}

function parseAmount_(v) {
  if (typeof v === 'number') return Math.abs(v);
  var t = String(v || '').replace(/\s|€/g, '');
  if (/,\d{1,2}$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
  var x = parseFloat(t);
  return isNaN(x) ? 0 : Math.abs(x);
}

/* ------------------------------------------------------------------ */
/* Récapitulatif par e-mail (déclenché le 1er et le 15 du mois)         */
/* ------------------------------------------------------------------ */
function envoyerRecap() {
  try { rapprocherVirements(); } catch (e) {}
  var p = getParams_();
  if (!p.email) return;
  var props = PropertiesService.getScriptProperties();
  var since = props.getProperty('dernierRecap') || '2000-01-01 00:00';
  var today = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd');

  var changes = readHisto_(1000).filter(function (h) { return h.date > since; }).reverse();
  var stays = groupStays_(readAll_().filter(function (r) { return r.statut !== 'annulée'; }));
  var upcoming = stays.filter(function (s) { return s.depart >= today; })
    .sort(function (a, b) { return a.arrivee < b.arrivee ? -1 : 1; });
  var unpaid = stays.filter(function (s) { return !s.paye && s.arrivee <= today; });

  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1d2733">';
  html += '<h2 style="color:#1f4e79">Evian — récapitulatif du ' + frDate_(today) + '</h2>';
  html += '<h3>Modifications depuis le dernier récapitulatif (' + changes.length + ')</h3>';
  html += changes.length ? '<ul>' + changes.map(function (h) {
    return '<li><b>' + esc_(h.action) + '</b> — ' + esc_(h.famille) + ' : ' + esc_(h.detail) +
           ' <span style="color:#888">(' + esc_(h.date) + ')</span></li>';
  }).join('') + '</ul>' : '<p>Aucune.</p>';
  html += '<h3>Séjours à venir (' + upcoming.length + ')</h3>';
  html += upcoming.length ? '<ul>' + upcoming.map(function (s) {
    return '<li>' + frDate_(s.arrivee) + ' → ' + frDate_(s.depart) + ' : <b>' + esc_(s.famille) + '</b> — ' +
           s.items.map(function (i) { return i.espace + ' ' + i.personnes + ' pers.'; }).join(' + ') +
           ' — ' + fmtEur_(amount_(s, p.tarif)) + (s.paye ? ' ✓ payé' : ' (à régler, code ' + payCode_(s.sejour) + ')') + '</li>';
  }).join('') + '</ul>' : '<p>Aucun.</p>';
  html += '<h3>Séjours commencés ou passés non marqués payés (' + unpaid.length + ')</h3>';
  html += unpaid.length ? '<ul>' + unpaid.map(function (s) {
    return '<li>' + frDate_(s.arrivee) + ' → ' + frDate_(s.depart) + ' : <b>' + esc_(s.famille) + '</b> — ' +
           fmtEur_(amount_(s, p.tarif)) + ' — code <b>' + payCode_(s.sejour) + '</b></li>';
  }).join('') + '</ul>' : '<p>Aucun.</p>';
  html += '<p><a href="' + PAGE_URL + '">Ouvrir le planning</a> · ' +
          '<a href="https://docs.google.com/spreadsheets/d/' + SPREADSHEET_ID + '/edit">Ouvrir la Google Sheet</a></p></div>';

  MailApp.sendEmail({ to: p.email, subject: 'Evian — récapitulatif des réservations (' + frDate_(today) + ')',
                      htmlBody: html });
  props.setProperty('dernierRecap', nowStr_());
}

/* ------------------------------------------------------------------ */
function readAll_() {
  var sh = sheet_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  var width = Math.min(NCOL, sh.getMaxColumns());
  var vals = sh.getRange(2, 1, n - 1, width).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    if (!v[0]) continue;
    var pv = v[COL_PAYE - 1];
    out.push({
      rowIndex: i + 2, id: String(v[0]), espace: String(v[2]),
      arrivee: isoDate_(v[3]), depart: isoDate_(v[4]),
      personnes: parseInt(v[5], 10) || 0, famille: String(v[6]),
      commentaire: String(v[7]), statut: String(v[9]),
      sejour: String(v[11] || v[0]),
      paye: pv === true || /^(oui|true|x|payé|paye)$/i.test(String(pv || '').trim()),
      contact: String(v[COL_CONTACT - 1] || '')
    });
  }
  return out;
}

function groupStays_(rows) {
  var m = {}, out = [];
  rows.forEach(function (r) {
    if (!m[r.sejour]) {
      m[r.sejour] = { sejour: r.sejour, arrivee: r.arrivee, depart: r.depart, famille: r.famille,
                      items: [], paye: true };
      out.push(m[r.sejour]);
    }
    m[r.sejour].items.push({ espace: r.espace, personnes: r.personnes });
    if (!r.paye) m[r.sejour].paye = false;
  });
  return out;
}

function readHisto_(max) {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_HISTO);
  if (!sh || sh.getLastRow() < 2) return [];
  var n = sh.getLastRow() - 1, start = Math.max(2, sh.getLastRow() - max + 1);
  var vals = sh.getRange(start, 1, sh.getLastRow() - start + 1, 5).getValues();
  return vals.map(function (v) {
    return { date: String(v[0]), action: String(v[1]), sejour: String(v[2]),
             famille: String(v[3]), detail: String(v[4]) };
  }).reverse();
}

function readInfos_() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_INFOS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .filter(function (r) { return String(r[0]).trim() && String(r[1]).trim() && !/^\(.*\)$/.test(String(r[1]).trim()); })
    .map(function (r) { return { titre: String(r[0]), texte: String(r[1]) }; });
}

function log_(action, sejour, famille, detail) {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_HISTO);
  if (!sh) return;
  sh.appendRow([nowStr_(), action, sejour, famille, detail]);
}

function describe_(rows) {
  if (!rows.length) return '';
  var a = rows[0].arrivee, d = rows[0].depart;
  return frDate_(a) + ' → ' + frDate_(d) + ', ' +
    rows.map(function (r) { return r.espace + ' ' + r.personnes + ' pers.'; }).join(' + ');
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
    bic: String(val('BIC')),
    email: String(val('E-mail récapitulatif') || '')
  };
}

function sheet_() {
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_RESA);
  if (!sh) throw new Error('Onglet « Réservations » introuvable : lancez installer().');
  return sh;
}

function amount_(s, tarif) {
  var n = nights_(s.arrivee, s.depart);
  return s.items.reduce(function (a, i) { return a + n * i.personnes * tarif; }, 0);
}
/** Code de paiement court et stable, calculé à partir de l'identifiant du séjour
 *  (même calcul que sur la page web). */
function payCode_(id) {
  var A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', h = 2166136261;
  id = String(id);
  for (var i = 0; i < id.length; i++) { h ^= id.charCodeAt(i); h = Math.imul(h, 16777619) >>> 0; }
  var c = '';
  for (var j = 0; j < 5; j++) { c += A.charAt(h % 32); h = Math.floor(h / 32); }
  return 'EV' + c;
}
function fmtEur_(x) { return (Math.round(x * 100) / 100).toString().replace('.', ',') + ' €'; }
function nowStr_() { return Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd HH:mm'); }
function frDate_(iso) { var p = String(iso).split('-'); return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : iso; }
function esc_(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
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
