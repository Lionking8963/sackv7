/**
 * SacTrack — Google Apps Script (backend tableur)
 * =================================================================
 * Reçoit les événements de l'app SacTrack (PWA) et les consigne dans
 * Google Sheets. Robuste : verrou anti-concurrence, création auto des
 * feuilles, réponses JSON, tolérant aux champs manquants.
 *
 * INSTALLATION (5 min) :
 *   1. Google Sheets > crée une feuille vide.
 *   2. Menu Extensions > Apps Script.
 *   3. Colle ce code (remplace tout), puis Enregistre (💾).
 *   4. Exécute une fois la fonction "setup" (menu ▶, autorise l'accès).
 *   5. Déployer > Nouveau déploiement > type "Application Web".
 *        - Exécuter en tant que : Moi
 *        - Qui a accès : Tout le monde
 *   6. Copie l'URL ".../exec" → colle-la dans SacTrack > ⚙️ > Webhook.
 *   7. Dans l'app : "🧪 Tester la connexion" → doit afficher ✓.
 *
 * FEUILLES GÉRÉES :
 *   - "Sacs"          : journal brut (load / unload / label / delete)
 *   - "Stats"         : snapshots envoyés depuis l'écran 📊
 *   - "Stats_Horaire" : détail chargé/déchargé par heure (par snapshot)
 *   - "Dashboard"     : synthèse live (formules, se met à jour seule)
 */

// ── Noms de feuilles ─────────────────────────────────────────────
var SHEET_SACS    = 'Sacs';
var SHEET_STATS   = 'Stats';
var SHEET_HORAIRE = 'Stats_Horaire';
var SHEET_DASH    = 'Dashboard';

// ── En-têtes ─────────────────────────────────────────────────────
var HEAD_SACS = ['Date/Heure', 'Événement', 'BagID', 'Région', 'Couleur',
                 'Mur', 'Étiquette', 'Appareil', 'Statut', 'Reçu le'];
var HEAD_STATS = ['Date/Heure', 'Appareil', 'En stock', 'Chargés 24h',
                  'Déchargés 24h', 'Chargés 3j', 'Déchargés 3j',
                  'Heure de pointe', 'Pic chargés/h', 'Répartition régions'];
var HEAD_HORAIRE = ['Date/Heure', 'Appareil', 'Heure', 'Chargés', 'Déchargés'];

var TZ = Session.getScriptTimeZone() || 'Europe/Paris';

// ═══════════════════════════════════════════════════════════════
//  POINT D'ENTRÉE HTTP
// ═══════════════════════════════════════════════════════════════
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return json({ ok: false, error: 'no_body' });
    }
    var data = JSON.parse(e.postData.contents);

    // 1) Test de connexion
    if (data.test === true) {
      return json({ ok: true, message: 'SacTrack connecté', time: now_() });
    }

    // 2) Réinitialisation des données
    if (data.action === 'reset') {
      return withLock_(function () {
        resetData_();
        return json({ ok: true, message: 'Données réinitialisées' });
      });
    }

    // 3) Lot d'événements
    if (data.events && data.events.length) {
      return withLock_(function () {
        var res = processEvents_(data.events);
        return json({ ok: true, processed: res.count, stats: res.stats });
      });
    }

    return json({ ok: true, message: 'rien à traiter' });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doGet() {
  return json({ ok: true, message: 'SacTrack API active. Utilise POST.' });
}

// ═══════════════════════════════════════════════════════════════
//  TRAITEMENT DES ÉVÉNEMENTS
// ═══════════════════════════════════════════════════════════════
function processEvents_(events) {
  var sacsRows = [];
  var statsRows = [];
  var horaireRows = [];
  var statsCount = 0;

  for (var i = 0; i < events.length; i++) {
    var ev = events[i] || {};
    var type = ev.event || '';

    if (type === 'stats_snapshot') {
      statsCount++;
      var when = toDate_(ev.timestamp);
      var perRegion = '';
      if (ev.regionBreakdown && ev.regionBreakdown.length) {
        perRegion = ev.regionBreakdown.map(function (r) {
          return r.name + ':' + (r.count || 0);
        }).join(', ');
      }
      statsRows.push([
        when, ev.device || '', num_(ev.totalBags),
        num_(ev.loads24h), num_(ev.unloads24h),
        num_(ev.loads3d), num_(ev.unloads3d),
        ev.peakHour || '', num_(ev.peakLoads), perRegion
      ]);
      // détail horaire
      var lph = ev.loadsPerHour || [];
      var uph = ev.unloadsPerHour || [];
      for (var h = 0; h < 24; h++) {
        if ((lph[h] || 0) === 0 && (uph[h] || 0) === 0) continue;
        horaireRows.push([when, ev.device || '', (h + 1) + 'h sur 24', num_(lph[h]), num_(uph[h])]);
      }
    } else {
      // Événements de sacs : load / unload / label_added / delete
      sacsRows.push([
        toDate_(ev.timestamp),
        type,
        ev.bagId != null ? ev.bagId : '',
        ev.regionName || '',
        ev.regionColor || '',
        ev.wall != null ? ev.wall : (ev.wallNumber != null ? ev.wallNumber : ''),
        ev.hasLabel ? 'oui' : 'non',
        ev.device || '',
        ev.status || 'valid',
        toDate_(ev.eventTime || Date.now())
      ]);
    }
  }

  if (sacsRows.length)    appendRows_(ensureSheet_(SHEET_SACS, HEAD_SACS), sacsRows);
  if (statsRows.length)   appendRows_(ensureSheet_(SHEET_STATS, HEAD_STATS), statsRows);
  if (horaireRows.length) appendRows_(ensureSheet_(SHEET_HORAIRE, HEAD_HORAIRE), horaireRows);

  ensureDashboard_(); // (re)pose les formules si besoin

  return { count: events.length, stats: statsCount };
}

// ═══════════════════════════════════════════════════════════════
//  FEUILLES
// ═══════════════════════════════════════════════════════════════
function ensureSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  // (Re)pose l'en-tête si la 1re cellule est vide
  if (sh.getRange(1, 1).getValue() === '') {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function appendRows_(sh, rows) {
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

function resetData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [ [SHEET_SACS, HEAD_SACS], [SHEET_STATS, HEAD_STATS], [SHEET_HORAIRE, HEAD_HORAIRE] ]
    .forEach(function (pair) {
      var sh = ss.getSheetByName(pair[0]);
      if (sh && sh.getLastRow() > 1) {
        sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
      } else if (!sh) {
        ensureSheet_(pair[0], pair[1]);
      }
    });
  ensureDashboard_();
}

// Tableau de bord live (formules → se met à jour automatiquement)
function ensureDashboard_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_DASH);
  if (sh) return; // déjà créé, on ne réécrit pas (préserve d'éventuelles personnalisations)
  sh = ss.insertSheet(SHEET_DASH, 0);

  sh.getRange('A1').setValue('📊 SacTrack — Tableau de bord')
    .setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setFormula('="Dernière activité : "&IFERROR(TEXT(MAX(Sacs!A2:A),"dd/mm/yyyy hh:mm"),"—")')
    .setFontColor('#64748b');

  var rows = [
    ['Indicateur', 'Valeur'],
    ['Total chargements',   '=COUNTIF(Sacs!B:B,"load")'],
    ['Total déchargements', '=COUNTIF(Sacs!B:B,"unload")'],
    ['Total suppressions',  '=COUNTIF(Sacs!B:B,"delete")'],
    ['En stock (estimé)',   '=COUNTIF(Sacs!B:B,"load")-COUNTIF(Sacs!B:B,"unload")-COUNTIF(Sacs!B:B,"delete")'],
    ['Étiquettes ajoutées', '=COUNTIF(Sacs!B:B,"label_added")']
  ];
  sh.getRange(4, 1, rows.length, 2).setValues(rows);
  sh.getRange(4, 1, 1, 2).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');

  // Stock par région (load - unload - delete, par nom de région)
  sh.getRange('A12').setValue('Stock par région').setFontWeight('bold');
  sh.getRange('A13').setValue('Région'); sh.getRange('B13').setValue('En stock');
  sh.getRange('A13:B13').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  sh.getRange('A14').setFormula('=IFERROR(SORT(UNIQUE(FILTER(Sacs!D2:D,Sacs!D2:D<>""))),"")');
  sh.getRange('B14').setFormula(
    '=IFERROR(ARRAYFORMULA(IF(A14:A<>"",' +
    'COUNTIFS(Sacs!D:D,A14:A,Sacs!B:B,"load")-' +
    'COUNTIFS(Sacs!D:D,A14:A,Sacs!B:B,"unload")-' +
    'COUNTIFS(Sacs!D:D,A14:A,Sacs!B:B,"delete"),"")),"")'
  );

  sh.setColumnWidth(1, 220);
  sh.setColumnWidth(2, 140);
}

// ═══════════════════════════════════════════════════════════════
//  OUTILS
// ═══════════════════════════════════════════════════════════════
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // 20 s max d'attente (rafales à 20 sacs/min)
  } catch (e) {
    return json({ ok: false, error: 'busy' });
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function toDate_(ms) {
  var n = Number(ms);
  if (!n || isNaN(n)) return new Date();
  return new Date(n);
}
function num_(v) { var n = Number(v); return isNaN(n) ? 0 : n; }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ═══════════════════════════════════════════════════════════════
//  SETUP MANUEL (à exécuter une fois depuis l'éditeur)
// ═══════════════════════════════════════════════════════════════
function setup() {
  ensureSheet_(SHEET_SACS, HEAD_SACS);
  ensureSheet_(SHEET_STATS, HEAD_STATS);
  ensureSheet_(SHEET_HORAIRE, HEAD_HORAIRE);
  ensureDashboard_();
  SpreadsheetApp.getActiveSpreadsheet().toast('SacTrack : feuilles prêtes ✅');
}

// Menu pratique à l'ouverture de la feuille
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('SacTrack')
    .addItem('⚙️ Initialiser les feuilles', 'setup')
    .addItem('🗑️ Réinitialiser les données', 'resetData_')
    .addToUi();
}
