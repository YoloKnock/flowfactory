// ============================================================
// Setup.gs — Initialisation et chargement des données réelles
// Exécuter setupAndLoad() une seule fois depuis l'éditeur Apps Script.
// Données issues de : 01_Planning_Production.xlsx,
//                     02_Presences_ETP.xlsx,
//                     03_Parametrage_Stations.xlsx
// ============================================================

var EFFECTIFS_MOIS = [
  '2025-12','2026-01','2026-02','2026-03','2026-04','2026-05',
  '2026-06','2026-07','2026-08','2026-09','2026-10','2026-11','2026-12','2027-01'
];

var SHEET_SCHEMAS = {
  Config:       ['cle', 'valeur'],
  UAPs:         ['id', 'nom', 'ordre'],
  ECs:          ['id', 'nom', 'couleur', 'ordre', 'uap_id'],
  Stations:     ['id', 'ec_id', 'nb_batis', 'mode_fonctionnement', 'nb_pers_max_bati_quart', 'temps_effectif_quart_h', 'temps_cycle_h', 'couleur', 'actif', 'jours_travail'],
  Dependances:  ['station_id', 'station_precedente_id'],
  MSN:          ['id', 'date_entree', 'date_sortie_finition_prev', 'date_livraison_prev', 'priorite', 'statut', 'commentaire', 'uap_id', 'compagnie'],
  Planning:     ['id', 'msn_id', 'station_id', 'date_debut_ppr', 'heure_debut_ppr', 'date_fin_ppr', 'heure_fin_ppr', 'date_debut_ppa', 'heure_debut_ppa', 'date_fin_ppa', 'heure_fin_ppa', 'date_debut_reelle', 'heure_debut_reelle', 'date_fin_reelle', 'heure_fin_reelle', 'statut', 'valide_par', 'notes'],
  Calendrier:   ['date', 'type', 'description'],
  ETP:          ['mois', 'ec_id', 'etp'],
  Incidents:    ['id', 'date', 'msn_id', 'station_id', 'description', 'impact_h', 'statut', 'priorite', 'cree_par'],
  TS:           ['id', 'date', 'msn_id', 'station_id', 'description', 'type', 'impact_h', 'statut', 'priorite', 'cree_par'],
  Roles:        ['id', 'nom', 'permissions'],
  Utilisateurs: ['email', 'role_id', 'ecs_assignes'],
  Effectifs:    ['id', 'nom', 'prenom', 'taux_dispo', 'ec_id', 'reap', 'tuteur', 'type', 'quart'].concat(EFFECTIFS_MOIS),
  FermeturesBatis: ['id', 'station_id', 'date_debut', 'date_fin', 'nb_batis_actifs', 'notes'],
  Conges:          ['id', 'ec_id', 'date_debut', 'date_fin', 'nb_personnes', 'personnes_ids', 'type', 'motif'],
  Affectations:    ['id', 'personne_id', 'msn_id', 'station_id', 'date_debut', 'date_fin', 'heures_jour', 'notes']
};

var ALL_PERMISSIONS = [
  'voir_dashboard','voir_gantt','voir_stations','voir_incidents','voir_planning','voir_etp',
  'voir_effectifs','voir_ts','voir_queue','voir_equipe','voir_pilotage',
  'editer_stations','editer_planning','editer_incidents','editer_etp','editer_effectifs','editer_ts','editer_affectations',
  'valider_passages','configurer_site','gerer_roles','gerer_utilisateurs'
];

// ─── Point d'entrée principal ────────────────────────────────

/**
 * Crée les feuilles ET charge toutes les données réelles.
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script (Exécuter → setupAndLoad).
 */
function setupAndLoad() {
  setupSheets();
  loadRealData();
  Logger.log('=== Setup et chargement terminés. ===');
  Logger.log('URL du Spreadsheet : ' + getSpreadsheet().getUrl());
}

// ─── Création des feuilles ───────────────────────────────────

/**
 * Crée toutes les feuilles avec leurs en-têtes si elles n'existent pas.
 * Ne touche pas aux données existantes.
 */
function setupSheets() {
  var ss = getSpreadsheet();

  // Migrer le Planning vers le nouveau schéma 13 colonnes AVANT de réécrire les en-têtes
  _migratePlanningSchemaIfNeeded(ss);

  Object.keys(SHEET_SCHEMAS).forEach(function(name) {
    var headers = SHEET_SCHEMAS[name];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.setFrozenRows(1);
      Logger.log('Feuille créée : ' + name);
    }
    // Toujours mettre à jour les en-têtes pour refléter le schéma actuel
    var hRange = sheet.getRange(1, 1, 1, headers.length);
    hRange.setValues([headers]);
    hRange.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  });

  // Force le format Texte brut sur les colonnes de mois d'Effectifs
  // (sinon Sheets convertit "2025-12" en date automatiquement)
  var effSheet = ss.getSheetByName('Effectifs');
  if (effSheet) {
    var moisStartCol = SHEET_SCHEMAS['Effectifs'].indexOf(EFFECTIFS_MOIS[0]) + 1;
    if (moisStartCol > 0) {
      effSheet.getRange(1, moisStartCol, effSheet.getMaxRows(), EFFECTIFS_MOIS.length)
        .setNumberFormat('@');
    }
  }

  // Supprime la feuille vide par défaut "Feuille 1" si elle existe
  var defSheet = ss.getSheetByName('Feuille 1') || ss.getSheetByName('Sheet1');
  if (defSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defSheet);
  }
}

// ─── Chargement des données réelles ─────────────────────────

/**
 * Insère toutes les données réelles dans les feuilles Sheets.
 * Vide d'abord le contenu (sauf en-têtes) pour éviter les doublons.
 */
function loadRealData() {
  var ss = getSpreadsheet();
  _loadConfig(ss);
  _loadRoles(ss);
  _loadUAPs(ss);
  _loadECs(ss);
  _loadStations(ss);
  _loadDependances(ss);
  _loadMSN(ss);
  _loadPlanning(ss);
  _loadETP(ss);
  _loadUtilisateurs(ss);
  _simulateRealDates();
  _addSimulatedIncidents(ss);
  Logger.log('Données chargées avec succès.');
}

// ─── Helpers ────────────────────────────────────────────────

function _clearSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) return null;
  var lastRow = sheet.getLastRow();
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  if (lastRow > 1) {
    // clearContent évite l'erreur "impossible de supprimer toutes les lignes non figées"
    // (Google Sheets exige au moins 1 ligne non figée — deleteRows échoue si on vide tout)
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }
  return sheet;
}

/**
 * Détecte et corrige les désalignements du schéma Planning.
 * Gère 3 cas :
 *   Cas 1 — anciens en-têtes 10-col (date_debut_prev…) → migration vers 13-col
 *   Cas 2 — nouveaux en-têtes 13-col mais colonne statut corrompue (ex: emails) → effacement
 *   Cas 3 — nouveaux en-têtes 13-col mais données encore en 10-col désalignées → remapping
 * À appeler AVANT setupSheets() pour ne pas casser les données existantes.
 */
function _migratePlanningSchemaIfNeeded(ss) {
  var sheet = ss.getSheetByName('Planning');
  if (!sheet || sheet.getLastRow() < 2) return;

  var lastCol = sheet.getLastColumn();
  var lastRow  = sheet.getLastRow();
  var allData  = sheet.getRange(1, 1, lastRow, Math.max(lastCol, 18)).getValues();
  var hdrs     = allData[0].map(function(h) { return String(h).trim(); });

  var hIdx = {};
  hdrs.forEach(function(h, i) { hIdx[h] = i; });

  // Schéma 18-col courant (PPR + PPA + Réel avec heures début et fin)
  var has18ColHeaders = hIdx['heure_debut_ppr'] !== undefined && hIdx['heure_debut_reelle'] !== undefined;
  // Schéma 13-col intermédiaire (heure_fin_reelle seule)
  var has13ColHeaders = !has18ColHeaders &&
                        hIdx['date_debut_ppr'] !== undefined &&
                        hIdx['date_debut_ppa'] !== undefined &&
                        hIdx['heure_fin_reelle'] !== undefined;

  var VALID_STATUTS = { 'planifié':1,'en_cours':1,'terminé':1,'bloqué':1,'annulé':1,'':1 };

  function getCell(row, h) { return hIdx[h] !== undefined ? row[hIdx[h]] : ''; }

  // ── Cas 1 : anciens en-têtes (<13-col) → conversion directe vers 18-col ───
  if (!has13ColHeaders && !has18ColHeaders) {
    Logger.log('Migration Planning (cas 1) : anciens en-têtes → conversion 18-col...');
    var rows1 = [];
    for (var i = 1; i < allData.length; i++) {
      var r1 = allData[i];
      if (!r1[0]) continue;
      var ppr0 = getCell(r1,'date_debut_ppr') || getCell(r1,'date_debut_prev') || '';
      var ppr1 = getCell(r1,'date_fin_ppr')   || getCell(r1,'date_fin_prev')   || '';
      rows1.push([
        getCell(r1,'id'), getCell(r1,'msn_id'), getCell(r1,'station_id'),
        ppr0, '', ppr1, '',    // date_debut_ppr, heure_debut_ppr, date_fin_ppr, heure_fin_ppr
        ppr0, '', ppr1, '',    // date_debut_ppa, heure_debut_ppa, date_fin_ppa, heure_fin_ppa
        getCell(r1,'date_debut_reelle'), '', // date_debut_reelle, heure_debut_reelle
        getCell(r1,'date_fin_reelle'),   '', // date_fin_reelle, heure_fin_reelle
        getCell(r1,'statut') || 'planifié', getCell(r1,'valide_par'), getCell(r1,'notes')
      ]);
    }
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 18)).clearContent();
    if (rows1.length) sheet.getRange(2, 1, rows1.length, 18).setValues(rows1);
    Logger.log('Migration (cas 1) terminée : ' + rows1.length + ' lignes.');
    return;
  }

  // ── Cas 4 : schéma 13-col → migration vers 18-col ─────────────────────────
  // Mapping 13-col : id(0),msn_id(1),station_id(2),date_debut_ppr(3),date_fin_ppr(4),
  //   date_debut_ppa(5),date_fin_ppa(6),date_debut_reelle(7),date_fin_reelle(8),
  //   heure_fin_reelle(9),statut(10),valide_par(11),notes(12)
  if (has13ColHeaders) {
    Logger.log('Migration Planning (cas 4) : schéma 13-col → conversion 18-col...');
    var rows4 = [];
    for (var j = 1; j < allData.length; j++) {
      var r4 = allData[j];
      if (!r4[0]) continue;
      rows4.push([
        r4[0], r4[1], r4[2],
        r4[3], '', r4[4], '',   // date_debut_ppr, heure(vide), date_fin_ppr, heure(vide)
        r4[5], '', r4[6], '',   // date_debut_ppa, heure(vide), date_fin_ppa, heure(vide)
        r4[7], '',              // date_debut_reelle, heure_debut_reelle(vide)
        r4[8], r4[9],           // date_fin_reelle, heure_fin_reelle (préservé)
        r4[10], r4[11], r4[12]  // statut, valide_par, notes
      ]);
    }
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 18)).clearContent();
    if (rows4.length) sheet.getRange(2, 1, rows4.length, 18).setValues(rows4);
    Logger.log('Migration Planning (cas 4) terminée : ' + rows4.length + ' lignes migrées vers 18-col.');
    return;
  }

  // ── En-têtes déjà 18-col : vérifier l'alignement réel des données ─────────
  var newStatutIdx = hIdx['statut']; // doit être 15 (index 0-based) dans le schéma 18-col
  var sampled          = 0;
  var allStatutEmpty   = true;
  var hasInvalidStatut = false;

  for (var k = 1; k < allData.length && sampled < 15; k++) {
    if (!allData[k] || !allData[k][0]) continue;
    sampled++;
    var sv = String(allData[k][newStatutIdx] || '').trim().toLowerCase();
    if (sv !== '') allStatutEmpty = false;
    if (sv && !VALID_STATUTS[sv]) hasInvalidStatut = true;
  }

  // ── Cas 2 : colonne statut contient des valeurs invalides (emails, dates…) ─
  if (hasInvalidStatut) {
    Logger.log('Migration Planning (cas 2) : colonne statut corrompue → effacement des données.');
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 18)).clearContent();
    Logger.log('Planning vidé. Relancez setupAndLoad() puis simulateProd().');
    return;
  }

  // ── Cas 3 : 18-col en-têtes mais données 13-col dessous ──────────────────
  // (statut à l'index 10 dans les données, mais newStatutIdx=15 est vide partout)
  if (allStatutEmpty && sampled > 0) {
    var hasOldStatut = false;
    for (var m = 1; m < allData.length && m < 10; m++) {
      if (!allData[m][0]) continue;
      var ov = String(allData[m][10] || '').trim().toLowerCase(); // position statut en 13-col
      if (VALID_STATUTS[ov] && ov !== '') { hasOldStatut = true; break; }
    }
    if (hasOldStatut) {
      Logger.log('Migration Planning (cas 3) : données 13-col sous en-têtes 18-col → remapping...');
      var rows3 = [];
      for (var n = 1; n < allData.length; n++) {
        var r3 = allData[n];
        if (!r3[0]) continue;
        var st3 = String(r3[10] || '').trim().toLowerCase();
        if (!VALID_STATUTS[st3]) st3 = 'planifié';
        rows3.push([
          r3[0], r3[1], r3[2],
          r3[3], '', r3[4], '',
          r3[5], '', r3[6], '',
          r3[7], '',
          r3[8], r3[9],       // date_fin_reelle, heure_fin_reelle (préservé)
          st3, r3[11], r3[12]
        ]);
      }
      if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 18)).clearContent();
      if (rows3.length) sheet.getRange(2, 1, rows3.length, 18).setValues(rows3);
      Logger.log('Migration Planning (cas 3) terminée : ' + rows3.length + ' lignes remappées.');
      return;
    }
  }

  // ── En-têtes et données cohérents → rien à faire ─────────────────────────
  Logger.log('Planning déjà à jour (schéma 18-col, données alignées).');
}

function _addWorkingDays(dateStr, days) {
  var d = new Date(dateStr);
  var added = 0;
  while (added < days) {
    d.setDate(d.getDate() + 1);
    var dow = d.getDay();
    if (dow !== 0 && dow !== 6) added++;
  }
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

// Calcule le nombre de jours ouvrés d'une station
function _calcJours(tempsCycleH, mode, tempsEffectifH) {
  var nbQuarts = parseInt(mode.split('/')[0]);
  return Math.ceil(tempsCycleH / (nbQuarts * tempsEffectifH));
}

// ─── Config ─────────────────────────────────────────────────

function _loadConfig(ss) {
  var sheet = _clearSheet(ss, 'Config');
  if (!sheet) return;
  sheet.getRange(2, 1, 5, 2).setValues([
    ['nom_site',                   'Méaulte · Airbus Atlantic'],
    ['programme',                  'A320 Family'],
    ['nb_jours_alerte_livraison',  '30'],
    ['fuseau_horaire',             'Europe/Paris'],
    ['label_msn',                  'MSN']
  ]);
  Logger.log('Config chargée.');
}

// ─── Rôles ──────────────────────────────────────────────────

function _loadRoles(ss) {
  var sheet = _clearSheet(ss, 'Roles');
  if (!sheet) return;
  var permAll    = JSON.stringify(ALL_PERMISSIONS);
  var permResp   = JSON.stringify(['voir_dashboard','voir_gantt','voir_stations','voir_incidents','voir_planning','voir_etp','voir_ts','voir_queue','editer_planning','editer_incidents','editer_ts','valider_passages']);
  var permChef   = JSON.stringify(['voir_gantt','voir_stations','voir_incidents','voir_planning','voir_ts','voir_queue','editer_incidents','editer_ts','valider_passages']);
  var permOp     = JSON.stringify(['voir_gantt','voir_planning','valider_passages']);
  var permLecure = JSON.stringify(['voir_dashboard','voir_gantt','voir_planning']);
  var permReap   = JSON.stringify(['voir_dashboard','voir_gantt','voir_stations','voir_planning','voir_etp','voir_incidents']);
  sheet.getRange(2, 1, 6, 3).setValues([
    ['r1', 'Directeur',              permAll   ],
    ['r2', 'Responsable production', permResp  ],
    ['r3', 'Chef EC',                permChef  ],
    ['r4', 'Opérateur',              permOp    ],
    ['r5', 'Lecture seule',          permLecure],
    ['r6', 'REAP',                   permReap  ]
  ]);
  Logger.log('Rôles chargés.');
}

/**
 * Met à jour les permissions des rôles existants pour y ajouter les nouvelles
 * permissions de ALL_PERMISSIONS manquantes. Ne réinitialise PAS les données.
 * À appeler depuis l'éditeur Apps Script quand de nouvelles permissions sont ajoutées.
 */
function updateRolePermissions() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  if (!sheet || sheet.getLastRow() < 2) {
    Logger.log('Aucun rôle à mettre à jour.');
    return;
  }
  var lastRow = sheet.getLastRow();
  var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  var updated = 0;

  // Nouvelles permissions ajoutées après la création initiale des rôles
  var RESP_EXTRA  = ['voir_ts','voir_queue','editer_ts'];
  var CHEF_EXTRA  = ['voir_ts','voir_queue','editer_ts'];

  data.forEach(function(row, i) {
    var roleNom  = String(row[1] || '');
    var permsStr = String(row[2] || '[]');
    var perms;
    try { perms = JSON.parse(permsStr); } catch(e) { perms = []; }
    if (!Array.isArray(perms)) perms = [];

    var toAdd = [];
    if (roleNom === 'Directeur') {
      // Le Directeur a toutes les permissions
      toAdd = ALL_PERMISSIONS;
    } else if (roleNom === 'Responsable production') {
      toAdd = RESP_EXTRA;
    } else if (roleNom === 'Chef EC') {
      toAdd = CHEF_EXTRA;
    }

    var changed = false;
    toAdd.forEach(function(p) {
      if (perms.indexOf(p) === -1) { perms.push(p); changed = true; }
    });

    if (changed) {
      sheet.getRange(i + 2, 3).setValue(JSON.stringify(perms));
      updated++;
      Logger.log('Rôle "' + roleNom + '" mis à jour.');
    }
  });

  Logger.log('updateRolePermissions() terminé : ' + updated + ' rôle(s) mis à jour.');
}

// ─── Utilisateurs ────────────────────────────────────────────

function _loadUtilisateurs(ss) {
  var sheet = _clearSheet(ss, 'Utilisateurs');
  if (!sheet) return;
  // Ajoute l'utilisateur courant comme Directeur
  var email = Session.getActiveUser().getEmail();
  if (email) {
    sheet.appendRow([email, 'r1', 'tous']);
    Logger.log('Utilisateur admin ajouté : ' + email);
  }
}

// ─── ECs ────────────────────────────────────────────────────

function _loadUAPs(ss) {
  var sheet = _clearSheet(ss, 'UAPs');
  if (!sheet) return;
  sheet.getRange(2, 1, 2, 3).setValues([
    ['u1', 'T11',    2],
    ['u2', 'Barque', 1]
  ]);
  Logger.log('UAPs chargés.');
}

function _loadECs(ss) {
  var sheet = _clearSheet(ss, 'ECs');
  if (!sheet) return;
  // Toujours écrire les en-têtes (garantit la présence de uap_id même si le schéma a évolué)
  var hdrs = SHEET_SCHEMAS['ECs'];
  sheet.getRange(1, 1, 1, hdrs.length).setValues([hdrs])
    .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  var data = [
    // Barque
    ['LS',   'Lower Shell',         '#10B981', 1,'u2'],
    ['GSE',  'Global Sous Ensemble','#F59E0B', 2,'u2'],
    ['LU',   'Lower Unit',          '#F97316', 3,'u2'],
    // T11
    ['PAV',  'Pavillon',            '#3B82F6', 1,'u1'],
    ['FBB',  'Fond Bombé',          '#6366F1', 2,'u1'],
    ['LA',   'Lower Assy',          '#8B5CF6', 3,'u1'],
    ['CKP',  'Cockpit',             '#A855F7', 4,'u1'],
    ['GT11', 'Global T11',          '#EC4899', 5,'u1']
  ];
  sheet.getRange(2, 1, data.length, hdrs.length).setValues(data);
  Logger.log('ECs chargés.');
}

// ─── Stations (source : 03_Parametrage_Stations.xlsx) ───────

function _loadStations(ss) {
  var sheet = _clearSheet(ss, 'Stations');
  if (!sheet) return;
  // id | ec_id | nb_batis | mode | nb_pers_max | temps_effectif_h | temps_cycle_h | couleur | actif | jours_travail
  // Temps de cycle réels (heures) — PAV=170h, FBB+LA=330h, CKP=300h, GT11=620h, LS=270h, LU=641h
  var rows = [
    // T11 — Pavillon (total 170h)
    ['PAV-10','PAV',2,'2/8',3,6.5, 80,'#3B82F6',true,'lun,mar,mer,jeu,ven'], // Structure
    ['PAV-20','PAV',1,'2/8',3,6.5, 60,'#3B82F6',true,'lun,mar,mer,jeu,ven'], // Finition
    ['PAV-30','PAV',1,'1/8',2,7.0, 30,'#3B82F6',true,'lun,mar,mer,jeu,ven'], // Mesure
    // T11 — Fond Bombé (total ~200h, FBB+LA=330h)
    ['FBB-10','FBB',1,'2/8',3,6.5, 30,'#6366F1',true,'lun,mar,mer,jeu,ven'], // C1
    ['FBB-20','FBB',2,'2/8',4,6.5, 55,'#6366F1',true,'lun,mar,mer,jeu,ven'], // Panneau
    ['FBB-30','FBB',1,'2/8',3,6.5, 30,'#6366F1',true,'lun,mar,mer,jeu,ven'], // C6
    ['FBB-40','FBB',2,'2/8',4,6.5, 60,'#6366F1',true,'lun,mar,mer,jeu,ven'], // Structure
    ['FBB-50','FBB',1,'2/8',3,6.5, 25,'#6366F1',true,'lun,mar,mer,jeu,ven'], // Finition
    // T11 — Lower Assy (total ~130h, FBB+LA=330h)
    ['LA-10','LA',1,'2/8',3,6.5, 60,'#8B5CF6',true,'lun,mar,mer,jeu,ven'],   // Équipement Cadre
    ['LA-20','LA',2,'2/8',4,6.5, 70,'#8B5CF6',true,'lun,mar,mer,jeu,ven'],   // Structure/Finition
    // T11 — Cockpit (total 300h)
    ['CKP-10','CKP',1,'2/8',3,6.5, 35,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Encadrements Frontaux
    ['CKP-20','CKP',1,'2/8',3,6.5, 25,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Bavette
    ['CKP-30','CKP',1,'2/8',3,6.5, 35,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Encadrements Latéraux
    ['CKP-40','CKP',2,'2/8',4,6.5, 55,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Structure 1
    ['CKP-50','CKP',2,'2/8',4,6.5, 55,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Structure 2
    ['CKP-60','CKP',1,'2/8',2,6.5, 40,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Robot
    ['CKP-70','CKP',1,'2/8',3,6.5, 30,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Finition
    ['CKP-80','CKP',1,'1/8',2,7.0, 25,'#A855F7',true,'lun,mar,mer,jeu,ven'], // Mesure
    // T11 — Global T11 (Structure 330h + Finition 290h + Mesure ~21h)
    ['GT11-10','GT11',2,'2/8',4,6.5,330,'#EC4899',true,'lun,mar,mer,jeu,ven'], // Structure
    ['GT11-20','GT11',1,'1/8',2,7.0, 21,'#EC4899',true,'lun,mar,mer,jeu,ven'], // Mesure
    ['GT11-30','GT11',1,'2/8',3,6.5,290,'#EC4899',true,'lun,mar,mer,jeu,ven'], // Finition
    // Barque — Lower Shell (total 270h)
    ['LS-S0','LS',1,'2/8',3,6.5, 30,'#10B981',true,'lun,mar,mer,jeu,ven'], // Stade 0
    ['LS-S1','LS',1,'2/8',3,6.5, 50,'#10B981',true,'lun,mar,mer,jeu,ven'], // Stade 1
    ['LS-R1','LS',1,'2/8',2,6.5, 40,'#10B981',true,'lun,mar,mer,jeu,ven'], // Robot 1
    ['LS-S2','LS',1,'2/8',3,6.5, 50,'#10B981',true,'lun,mar,mer,jeu,ven'], // Stade 2
    ['LS-R2','LS',1,'2/8',2,6.5, 40,'#10B981',true,'lun,mar,mer,jeu,ven'], // Robot 2
    ['LS-S3','LS',1,'2/8',3,6.5, 60,'#10B981',true,'lun,mar,mer,jeu,ven'], // Stade 3
    // Barque — Global Sous Ensemble (estimé)
    ['GSE-10','GSE',1,'2/8',4,6.5,52,'#F59E0B',true,'lun,mar,mer,jeu,ven'], // Structure
    ['GSE-20','GSE',1,'2/8',3,6.5,39,'#F59E0B',true,'lun,mar,mer,jeu,ven'], // Préparation
    // Barque — Lower Unit (Structure 300h + Finition 240h + Équipement Poutre ~80h + SFX ~21h)
    ['LU-10','LU',1,'2/8',3,6.5,300,'#F97316',true,'lun,mar,mer,jeu,ven'], // Structure
    ['LU-20','LU',1,'2/8',3,6.5, 80,'#F97316',true,'lun,mar,mer,jeu,ven'], // Équipement Poutre
    ['LU-30','LU',1,'2/8',3,6.5,240,'#F97316',true,'lun,mar,mer,jeu,ven'], // Finition
    ['LU-40','LU',1,'1/8',2,7.0, 21,'#F97316',true,'lun,mar,mer,jeu,ven']  // Équipement SFX
  ];
  sheet.getRange(2, 1, rows.length, 10).setValues(rows);
  Logger.log('Stations chargées : ' + rows.length);
}

// ─── Dépendances (source : 03_Parametrage_Stations.xlsx) ────

function _loadDependances(ss) {
  var sheet = _clearSheet(ss, 'Dependances');
  if (!sheet) return;
  var rows = [
    // T11 — PAV→FBB→LA→CKP→GT11 en série
    ['PAV-20','PAV-10'],['PAV-30','PAV-20'],
    ['FBB-10','PAV-30'],['FBB-20','FBB-10'],['FBB-30','FBB-20'],['FBB-40','FBB-30'],['FBB-50','FBB-40'],
    ['LA-10','FBB-50'],['LA-20','LA-10'],
    ['CKP-10','LA-20'],['CKP-20','CKP-10'],['CKP-30','CKP-20'],['CKP-40','CKP-30'],
    ['CKP-50','CKP-40'],['CKP-60','CKP-50'],['CKP-70','CKP-60'],['CKP-80','CKP-70'],
    ['GT11-10','CKP-80'],['GT11-20','GT11-10'],['GT11-30','GT11-20'],
    // Barque — LS→GSE→LU en série
    ['LS-S1','LS-S0'],['LS-R1','LS-S1'],['LS-S2','LS-R1'],['LS-R2','LS-S2'],['LS-S3','LS-R2'],
    ['GSE-10','LS-S3'],['GSE-20','GSE-10'],
    ['LU-10','GSE-20'],['LU-20','LU-10'],['LU-30','LU-20'],['LU-40','LU-30']
  ];
  sheet.getRange(2, 1, rows.length, 2).setValues(rows);
  Logger.log('Dépendances chargées : ' + rows.length);
}

// ─── MSN (source : 01_Planning_Production.xlsx) ─────────────

function _loadMSN(ss) {
  var sheet = _clearSheet(ss, 'MSN');
  if (!sheet) return;
  var hdrs = SHEET_SCHEMAS['MSN'];
  sheet.getRange(1, 1, 1, hdrs.length).setValues([hdrs])
    .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  // id | date_entree | date_sortie_finition_prev | date_livraison_prev | priorite | statut | commentaire | uap_id
  // id | date_entree | date_sortie_finition_prev | date_livraison_prev | priorite | statut | commentaire | uap_id | compagnie
  // Entrées décalées pour simuler des MSN à DIFFÉRENTES étapes de la ligne au 23/03/2026.
  // T11 : 127 jours ouvrés (~178 j cal.) | Barque : 84 jours ouvrés (~118 j cal.)
  // Takt T11 ~21 jours ouvrés | Takt Barque ~17 jours ouvrés
  // date_sortie_finition_prev = date_entree + cycle complet | date_livraison_prev = sortie + 30 j
  var rows = [
    // Barque (u2) — MSN 706 le plus avancé (LU-30), 710 le plus récent (LS)
    ['MSN 706','2025-12-15','2026-04-12','2026-05-12','haute',  'en_cours','MSN prioritaire — en Finition Lower Unit, livraison Q2 2026','u2','Air France'],
    ['MSN 707','2026-01-05','2026-05-03','2026-06-02','haute',  'en_cours','Suivi hebdomadaire requis','u2','Lufthansa'],
    ['MSN 708','2026-01-26','2026-05-24','2026-06-23','normale','en_cours','','u2','easyJet'],
    ['MSN 709','2026-02-12','2026-06-10','2026-07-10','normale','en_cours','Risque retard voilure — traçabilité matière','u2','Ryanair'],
    ['MSN 710','2026-03-02','2026-06-28','2026-07-28','basse',  'en_cours','Programme standard — entrée récente','u2','Iberia'],
    // T11 (u1) — MSN 700 le plus avancé (GT11), 705 le plus récent (PAV)
    ['MSN 700','2025-10-13','2026-04-09','2026-05-09','haute',  'en_cours','Client prioritaire — en Global T11 Finition','u1','Air France'],
    ['MSN 701','2025-11-03','2026-04-30','2026-05-30','haute',  'en_cours','Commande urgente — suivi hebdomadaire requis','u1','Lufthansa'],
    ['MSN 702','2025-11-24','2026-05-21','2026-06-20','normale','en_cours','','u1','easyJet'],
    ['MSN 703','2025-12-15','2026-06-11','2026-07-11','normale','en_cours','Risque retard fournisseur','u1','Ryanair'],
    ['MSN 704','2026-01-12','2026-07-09','2026-08-08','basse',  'en_cours','Programme standard','u1','Iberia'],
    ['MSN 705','2026-02-02','2026-07-30','2026-08-29','normale','en_cours','Entrée récente — en Pavillon','u1','Vueling']
  ];
  sheet.getRange(2, 1, rows.length, 9).setValues(rows);
  Logger.log('MSN chargés : ' + rows.length);
}

// ─── Planning (source : 01_Planning_Production.xlsx) ────────

/**
 * Durées en jours ouvrés par station (calculées depuis temps_cycle_h et mode).
 * Formule : ceil(temps_cycle_h / (nb_quarts × temps_effectif_h))
 * STATION_JOURS est défini avant cette fonction dans le fichier.
 */
// ceil(temps_cycle_h / (nb_quarts × temps_effectif_h))
// 2/8 → diviseur 13 (2×6.5h) | 1/8 → diviseur 7 (1×7h)
var STATION_JOURS = {
  // T11 — Pavillon (total 170h)
  'PAV-10':7,'PAV-20':5,'PAV-30':5,
  // T11 — Fond Bombé (200h) + Lower Assy (130h) = 330h
  'FBB-10':3,'FBB-20':5,'FBB-30':3,'FBB-40':5,'FBB-50':2,
  'LA-10':5,'LA-20':6,
  // T11 — Cockpit (300h)
  'CKP-10':3,'CKP-20':2,'CKP-30':3,'CKP-40':5,'CKP-50':5,'CKP-60':4,'CKP-70':3,'CKP-80':4,
  // T11 — Global T11 (Structure 330h + Mesure 21h + Finition 290h)
  'GT11-10':26,'GT11-20':3,'GT11-30':23,
  // Barque — Lower Shell (270h)
  'LS-S0':3,'LS-S1':4,'LS-R1':4,'LS-S2':4,'LS-R2':4,'LS-S3':5,
  // Barque — Global Sous Ensemble (estimé)
  'GSE-10':4,'GSE-20':3,
  // Barque — Lower Unit (Structure 300h + Équipement Poutre 80h + Finition 240h + SFX 21h)
  'LU-10':24,'LU-20':7,'LU-30':19,'LU-40':3
};

// Heure de fin du dernier quart selon mode_fonctionnement.
// 1/8 = quart du matin uniquement → fin 14:00
// 2/8 = deux quarts (matin + après-midi) → fin 22:00
// Toutes les stations commencent à 06:00.
// Stations en mode 1/8 (un seul quart) finissent à 14:00 ; les autres 2/8 → 22:00
var STATION_HEURE_FIN = {
  'PAV-30':'14:00',
  'CKP-80':'14:00',
  'GT11-20':'14:00',
  'LU-40':'14:00'
};

function _loadPlanning(ss) {
  var sheet = _clearSheet(ss, 'Planning');
  if (!sheet) return;

  // Séquences : [station_id, offset_jours_ouvrés_depuis_début_MSN]
  // Offsets = jours ouvrés cumulés depuis l'entrée MSN (= somme des STATION_JOURS précédents)
  var T11_SEQ = [
    // Pavillon (total 17 jours)
    ['PAV-10',  0],['PAV-20',  7],['PAV-30', 12],
    // Fond Bombé (total 18 jours)
    ['FBB-10', 17],['FBB-20', 20],['FBB-30', 25],['FBB-40', 28],['FBB-50', 33],
    // Lower Assy (total 11 jours)
    ['LA-10',  35],['LA-20',  40],
    // Cockpit (total 29 jours)
    ['CKP-10', 46],['CKP-20', 49],['CKP-30', 51],['CKP-40', 54],
    ['CKP-50', 59],['CKP-60', 64],['CKP-70', 68],['CKP-80', 71],
    // Global T11 (total 52 jours)
    ['GT11-10', 75],['GT11-20',101],['GT11-30',104]
  ];

  var BARQUE_SEQ = [
    // Lower Shell (total 24 jours)
    ['LS-S0',  0],['LS-S1',  3],['LS-R1',  7],['LS-S2', 11],['LS-R2', 15],['LS-S3', 19],
    // Global Sous Ensemble (total 7 jours)
    ['GSE-10', 24],['GSE-20', 28],
    // Lower Unit (total 53 jours)
    ['LU-10',  31],['LU-20',  55],['LU-30',  62],['LU-40',  81]
  ];

  // Bases = date_entree MSN → chaque MSN démarre PAV-10 / LS-S0 dès son entrée en ligne.
  // Takt T11 ~21 j.o. | Takt Barque ~17 j.o. → progression réaliste au 23/03/2026.
  var T11_MSNS = [
    {id:'MSN 700', base:'2025-10-13'}, // GT11-30 Finition (~j.117/127) au 23/03
    {id:'MSN 701', base:'2025-11-03'}, // GT11-20 Mesure   (~j.101/127) au 23/03
    {id:'MSN 702', base:'2025-11-24'}, // GT11-10 Structure (~j.86/127) au 23/03
    {id:'MSN 703', base:'2025-12-15'}, // CKP-70  Finition CKP (~j.69/127) au 23/03
    {id:'MSN 704', base:'2026-01-12'}, // CKP-30  Structure CKP (~j.51/127) au 23/03
    {id:'MSN 705', base:'2026-02-02'}  // LA-10   Lower Assy    (~j.36/127) au 23/03
  ];

  var BARQUE_MSNS = [
    {id:'MSN 706', base:'2025-12-15'}, // LU-30 Finition LU (~j.69/84) au 23/03
    {id:'MSN 707', base:'2026-01-05'}, // LU-20 Équip. Poutre (~j.56/84) au 23/03
    {id:'MSN 708', base:'2026-01-26'}, // LU-10 Structure LU (~j.41/84) — bloqué
    {id:'MSN 709', base:'2026-02-12'}, // GSE-20 Global SE   (~j.28/84) au 23/03
    {id:'MSN 710', base:'2026-03-02'}  // LS-R2  Lower Shell  (~j.16/84) au 23/03
  ];

  var rows = [];
  var id = 1;

  function addRows(msnList, seq) {
    msnList.forEach(function(msn) {
      seq.forEach(function(s) {
        var stId  = s[0];
        var debut = _addWorkingDays(msn.base, s[1]);
        var fin   = _addWorkingDays(debut, STATION_JOURS[stId] || 3);
        var hdeb  = '06:00';
        var hfin  = STATION_HEURE_FIN[stId] || '22:00';
        rows.push([
          id++, msn.id, stId,
          debut, hdeb, fin, hfin,   // PPR début/heure fin/heure
          debut, hdeb, fin, hfin,   // PPA (identique au PPR à l'init)
          '', '', '', '',            // réel début/heure fin/heure
          'planifié', '', ''
        ]);
      });
    });
  }

  addRows(BARQUE_MSNS, BARQUE_SEQ);
  addRows(T11_MSNS, T11_SEQ);

  sheet.getRange(2, 1, rows.length, 18).setValues(rows);
  Logger.log('Planning chargé : ' + rows.length + ' lignes.');
}

// ─── ETP (source : 02_Presences_ETP.xlsx) ───────────────────

function _loadETP(ss) {
  var sheet = _clearSheet(ss, 'ETP');
  if (!sheet) return;
  // mois | ec_id | etp — 18 mois × 8 ECs = 144 lignes
  // Ordre ECs : PAV, FBB, LA, CKP, GT11 (T11) | LS, GSE, LU (Barque)
  // NB : valeurs ETP estimées à remplacer par les données réelles (02_Presences_ETP.xlsx)
  var moisData = [
    //                     PAV   FBB   LA    CKP  GT11 |  LS   GSE   LU
    ['2026-01',[12.0, 14.0, 10.0, 18.0, 10.0,  22.0, 12.0, 14.0]],
    ['2026-02',[12.5, 14.5, 10.5, 18.5, 10.5,  23.0, 12.5, 14.5]],
    ['2026-03',[13.0, 15.0, 11.0, 19.0, 11.0,  23.5, 13.0, 15.0]],
    ['2026-04',[12.0, 14.0, 10.0, 18.0, 10.0,  22.5, 12.0, 14.0]],
    ['2026-05',[12.5, 14.5, 10.5, 18.5, 10.5,  23.0, 12.5, 14.5]],
    ['2026-06',[13.0, 15.0, 11.0, 19.0, 11.0,  23.5, 13.0, 15.0]],
    ['2026-07',[ 9.5, 11.0,  8.0, 14.0,  8.0,  21.0, 10.0, 12.0]],
    ['2026-08',[ 5.5,  7.0,  5.0,  9.0,  5.0,  13.0,  6.0,  7.0]],
    ['2026-09',[12.5, 14.5, 10.5, 18.5, 10.5,  23.0, 12.5, 14.5]],
    ['2026-10',[12.0, 14.0, 10.0, 18.0, 10.0,  22.5, 12.0, 14.0]],
    ['2026-11',[13.0, 15.0, 11.0, 19.0, 11.0,  24.0, 13.0, 15.0]],
    ['2026-12',[ 9.5, 11.0,  8.0, 14.0,  8.0,  21.0, 10.0, 12.0]],
    ['2027-01',[12.0, 14.0, 10.0, 18.0, 10.0,  22.0, 12.0, 14.0]],
    ['2027-02',[12.0, 14.0, 10.0, 18.0, 10.0,  22.5, 12.0, 14.0]],
    ['2027-03',[13.0, 15.0, 11.0, 19.0, 11.0,  23.5, 13.0, 15.0]],
    ['2027-04',[12.0, 14.0, 10.0, 18.0, 10.0,  22.0, 12.0, 14.0]],
    ['2027-05',[12.5, 14.5, 10.5, 18.5, 10.5,  23.0, 12.5, 14.5]],
    ['2027-06',[12.0, 14.0, 10.0, 18.0, 10.0,  22.5, 12.0, 14.0]]
  ];
  var ecs = ['PAV','FBB','LA','CKP','GT11','LS','GSE','LU'];
  var rows = [];
  moisData.forEach(function(m) {
    ecs.forEach(function(ec, i) { rows.push([m[0], ec, m[1][i]]); });
  });
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  Logger.log('ETP chargés : ' + rows.length + ' lignes.');
}

// ============================================================
// Import PPR / PPA depuis onglets de saisie
// ============================================================

/**
 * Crée les onglets Import_PPR et Import_PPA dans le Spreadsheet.
 * Format : msn_id | station_id | date_debut | heure_debut | date_fin | heure_fin
 * À exécuter une seule fois pour préparer les onglets de saisie.
 */
function createImportSheets() {
  var ss = getSpreadsheet();
  var headers = ['msn_id', 'station_id', 'date_debut', 'heure_debut', 'date_fin', 'heure_fin'];

  ['Import_PPR', 'Import_PPA'].forEach(function(name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.setFrozenRows(1);
    }
    var hRange = sheet.getRange(1, 1, 1, 6);
    hRange.setValues([headers]);
    hRange.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    // Format date ISO sur les colonnes date_debut (col 3) et date_fin (col 5)
    sheet.getRange(2, 3, sheet.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(2, 5, sheet.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd');
    // Format heure sur les colonnes heure_debut (col 4) et heure_fin (col 6)
    sheet.getRange(2, 4, sheet.getMaxRows() - 1, 1).setNumberFormat('hh:mm');
    sheet.getRange(2, 6, sheet.getMaxRows() - 1, 1).setNumberFormat('hh:mm');
    Logger.log('Onglet ' + name + ' prêt.');
  });

  Logger.log('Colle tes données PPR dans Import_PPR et PPA dans Import_PPA, puis lance loadFromImportSheets().');
}

/**
 * Charge le Planning depuis les onglets Import_PPR et Import_PPA.
 * Jointure sur (msn_id, station_id) → 1 ligne Planning par couple.
 * Statut automatique : planifié / en_cours / terminé selon dates PPR vs aujourd'hui.
 * Les dates réelles (colonnes réel) restent vides — à remplir via l'interface.
 *
 * Pré-requis : avoir lancé createImportSheets() et collé les données.
 */
function loadFromImportSheets() {
  var ss    = getSpreadsheet();
  var today = new Date(); today.setHours(0, 0, 0, 0);

  var pprSheet = ss.getSheetByName('Import_PPR');
  var ppaSheet = ss.getSheetByName('Import_PPA');
  if (!pprSheet && !ppaSheet) {
    throw new Error('Aucun onglet Import_PPR ou Import_PPA. Lance d\'abord createImportSheets().');
  }

  // Lit un onglet import → map { "msn_id|station_id" : {msn_id, station_id, date_debut, heure_debut, date_fin, heure_fin} }
  function readImport(sheet) {
    var map = {};
    if (!sheet || sheet.getLastRow() < 2) return map;
    var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    data.forEach(function(row) {
      var msnId = String(row[0] || '').trim();
      var stId  = String(row[1] || '').trim();
      if (!msnId || !stId) return;
      // Normalise la date : objet Date GAS ou string ISO
      function toIso(v) {
        if (!v) return '';
        var d = (v instanceof Date) ? v : new Date(v);
        return isNaN(d.getTime()) ? String(v).substring(0, 10) : _simStr(d);
      }
      // Normalise l'heure : objet Date GAS (fraction de jour) ou string "HH:MM"
      function toHeure(v) {
        if (!v) return '';
        if (v instanceof Date) {
          var h = v.getUTCHours(); var m = v.getUTCMinutes();
          return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m;
        }
        return String(v).trim();
      }
      map[msnId + '|' + stId] = {
        msn_id:     msnId,
        station_id: stId,
        date_debut: toIso(row[2]),
        heure_debut: toHeure(row[3]) || '06:00',
        date_fin:   toIso(row[4]),
        heure_fin:  toHeure(row[5]) || '22:00'
      };
    });
    return map;
  }

  var pprMap = readImport(pprSheet);
  var ppaMap = readImport(ppaSheet);

  // Union des clés présentes dans l'un ou l'autre
  var allKeys = {};
  Object.keys(pprMap).forEach(function(k) { allKeys[k] = true; });
  Object.keys(ppaMap).forEach(function(k) { allKeys[k] = true; });

  if (!Object.keys(allKeys).length) {
    Logger.log('Aucune donnée trouvée dans Import_PPR / Import_PPA.');
    return;
  }

  // Vide le Planning existant et recharge avec les données importées
  var planSheet = _clearSheet(ss, 'Planning');
  if (!planSheet) throw new Error('Feuille Planning introuvable.');

  var rows = [];
  var id   = 1;

  // Tri par msn_id puis station_id pour un ordre cohérent
  Object.keys(allKeys).sort().forEach(function(key) {
    var ppr = pprMap[key] || {};
    var ppa = ppaMap[key] || {};
    var msnId = ppr.msn_id  || ppa.msn_id;
    var stId  = ppr.station_id || ppa.station_id;

    // Statut automatique basé sur les dates PPR vs aujourd'hui
    var statut = 'planifié';
    if (ppr.date_debut && ppr.date_fin) {
      var deb = new Date(ppr.date_debut);
      var fin = new Date(ppr.date_fin);
      if (!isNaN(fin.getTime()) && fin < today)         statut = 'terminé';
      else if (!isNaN(deb.getTime()) && deb <= today)   statut = 'en_cours';
    }

    rows.push([
      id++, msnId, stId,
      ppr.date_debut  || '', ppr.heure_debut || '', ppr.date_fin  || '', ppr.heure_fin  || '',   // PPR
      ppa.date_debut  || '', ppa.heure_debut || '', ppa.date_fin  || '', ppa.heure_fin  || '',   // PPA
      '', '', '', '',   // Réel (vide — à saisir via l'interface)
      statut, '', ''
    ]);
  });

  planSheet.getRange(2, 1, rows.length, 18).setValues(rows);
  Logger.log('Planning importé : ' + rows.length + ' lignes (' +
    Object.keys(pprMap).length + ' PPR, ' + Object.keys(ppaMap).length + ' PPA).');
}

// ============================================================
// Outils de diagnostic et de reset — à exécuter manuellement
// ============================================================

/**
 * Affiche l'état exact du Planning dans les logs Apps Script.
 * Exécuter en cas de problème pour comprendre ce qui se passe.
 */
function diagnosePlanning() {
  var ss    = getSpreadsheet();
  var sheet = ss.getSheetByName('Planning');
  if (!sheet) { Logger.log('[DIAG] Feuille Planning ABSENTE'); return; }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  Logger.log('[DIAG] Planning : ' + lastRow + ' lignes, ' + lastCol + ' colonnes');
  if (lastRow < 2) { Logger.log('[DIAG] Planning vide — aucune donnée'); return; }

  var data = sheet.getRange(1, 1, Math.min(lastRow, 4), lastCol).getValues();
  Logger.log('[DIAG] En-têtes  : ' + JSON.stringify(data[0]));
  Logger.log('[DIAG] Ligne 2   : ' + JSON.stringify(data[1]));
  if (data[2]) Logger.log('[DIAG] Ligne 3   : ' + JSON.stringify(data[2]));
  if (data[3]) Logger.log('[DIAG] Ligne 4   : ' + JSON.stringify(data[3]));

  // Vérifier la cohérence : la colonne "statut" devrait être à l'index 10
  var hdrs = data[0].map(function(h) { return String(h).trim(); });
  var statutIdx = hdrs.indexOf('statut');
  Logger.log('[DIAG] Index colonne statut dans les en-têtes : ' + statutIdx + ' (attendu : 10)');
  if (lastRow >= 2 && statutIdx >= 0) {
    Logger.log('[DIAG] Valeur statut ligne 2 : "' + String(data[1][statutIdx] || '') + '"');
  }
}

/**
 * RÉINITIALISATION COMPLÈTE du Planning — bypasse toute migration.
 * À utiliser si setupSheets() ou la migration n'ont pas corrigé les données.
 * Recharge les 290 lignes propres (13 colonnes) + simulation de production.
 */
function resetPlanningAndSimulate() {
  var ss    = getSpreadsheet();
  var sheet = ss.getSheetByName('Planning');
  Logger.log('=== resetPlanningAndSimulate : début ===');

  // 1. Créer la feuille si elle n'existe pas
  if (!sheet) {
    sheet = ss.insertSheet('Planning');
    sheet.setFrozenRows(1);
    Logger.log('Feuille Planning créée.');
  }

  // 2. Forcer les en-têtes 13-col corrects
  var hdrs   = SHEET_SCHEMAS['Planning'];
  var hRange = sheet.getRange(1, 1, 1, hdrs.length);
  hRange.setValues([hdrs]);
  hRange.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  Logger.log('En-têtes mis à jour : ' + hdrs.join(', '));

  // 3. Effacer toutes les données (lignes 2+)
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), hdrs.length)).clearContent();
  }
  Logger.log('Données effacées.');

  // 4. Charger les 290 lignes propres (statut = "planifié", 13 colonnes)
  _loadPlanning(ss);

  // 5. Appliquer la simulation de production (dates réelles + statuts)
  _simulateRealDates();
  _addSimulatedIncidents(ss);

  Logger.log('=== resetPlanningAndSimulate : terminé ===');
}

// ============================================================
// Simulation de production — données réalistes
// Exécuter simulateProd() depuis l'éditeur Apps Script.
// ============================================================

/**
 * Remplit le planning avec des dates réelles simulées et crée des incidents.
 * À exécuter après setupAndLoad().
 */
function simulateProd() {
  var ss = getSpreadsheet();
  Logger.log('=== Début simulation production ===');
  _simulateRealDates();
  _addSimulatedIncidents(ss);
  Logger.log('=== Simulation terminée. URL : ' + ss.getUrl());
}

// ─── Utilitaires simulation ───────────────────────────────

function _simStr(d) {
  if (!d) return '';
  if (d instanceof Date) return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
  return String(d).substring(0, 10);
}

// Hash déterministe d'une chaîne → entier 0-99
function _simHash(s) {
  var h = 0;
  for (var i = 0; i < s.length; i++) h = ((h * 31) + s.charCodeAt(i)) & 0x7fffffff;
  return h % 100;
}

// ─── Simulation des dates réelles ────────────────────────

function _simulateRealDates() {
  var ss    = getSpreadsheet();
  var sheet = ss.getSheetByName('Planning');
  var today = new Date(); today.setHours(0, 0, 0, 0);

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) { Logger.log('Planning vide.'); return; }

  var data    = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = data[0].map(function(h) { return String(h).trim(); });

  // Index des colonnes
  var idx = {};
  headers.forEach(function(h, i) { idx[h] = i; });

  // Ancienneté des MSN : 700/706 les plus avancés → délais les plus courts
  var msnDelay = {
    'MSN 700':0,'MSN 701':1,'MSN 702':2,'MSN 703':3,'MSN 704':4,'MSN 705':5,
    'MSN 706':0,'MSN 707':1,'MSN 708':2,'MSN 709':3,'MSN 710':4
  };

  // Cases bloquées : station en_cours avec incident actif [msn_id, station_id]
  // MSN 700 → GT11-30 (Finition Global T11, station actuelle au 23/03/2026)
  // MSN 708 → LU-10  (Structure Lower Unit, station actuelle au 23/03/2026)
  var blocked = [
    ['MSN 700','GT11-30'],
    ['MSN 708','LU-10']
  ];

  function isBlocked(msn, st) {
    return blocked.some(function(b) { return b[0] === msn && b[1] === st; });
  }

  var updated = [data[0]]; // ligne d'en-têtes inchangée

  for (var i = 1; i < data.length; i++) {
    var row     = data[i].slice();
    var msnId   = String(row[idx['msn_id']]);
    var stId    = String(row[idx['station_id']]);

    var debPrevRaw = row[idx['date_debut_ppr']];
    var finPrevRaw = row[idx['date_fin_ppr']];
    if (!debPrevRaw || !finPrevRaw) { updated.push(row); continue; }

    var debPrev = debPrevRaw instanceof Date ? debPrevRaw : new Date(debPrevRaw);
    var finPrev = finPrevRaw instanceof Date ? finPrevRaw : new Date(finPrevRaw);
    debPrev.setHours(0, 0, 0, 0);
    finPrev.setHours(0, 0, 0, 0);

    var delayClass = msnDelay[msnId] !== undefined ? msnDelay[msnId] : 3;
    var seed       = _simHash(msnId + stId);

    // Réinitialisation
    row[idx['date_debut_reelle']]  = '';
    row[idx['heure_debut_reelle']] = '';
    row[idx['date_fin_reelle']]    = '';
    row[idx['heure_fin_reelle']]   = '';
    row[idx['valide_par']]         = '';
    row[idx['notes']]              = '';

    // Heures PPR / PPA depuis le mode_fonctionnement
    var hdeb = '06:00';
    var hfin = STATION_HEURE_FIN[stId] || '22:00';
    if (idx['heure_debut_ppr'] !== undefined) {
      row[idx['heure_debut_ppr']] = hdeb;
      row[idx['heure_fin_ppr']]   = hfin;
      row[idx['heure_debut_ppa']] = hdeb;
      row[idx['heure_fin_ppa']]   = hfin;
    }

    if (finPrev <= today) {
      // ── Station terminée ──────────────────────────────────
      var debOff = (seed % 3) - 1;  // -1 à +1 j

      // Calcul du retard de fin selon la classe et le seed
      var maxDelay = [2, 4, 6, 9, 12, 15][Math.min(delayClass, 5)];
      var finOff;
      if (seed < 20) {
        finOff = -1;                         // en avance
      } else if (seed < 55) {
        finOff = seed % Math.max(maxDelay, 3); // retard modéré
      } else {
        finOff = Math.floor(maxDelay * 0.6) + seed % Math.ceil(maxDelay * 0.5); // retard plus important
      }

      row[idx['statut']]             = 'terminé';
      row[idx['date_debut_reelle']]  = _addWorkingDays(_simStr(debPrev), debOff);
      row[idx['heure_debut_reelle']] = hdeb;
      row[idx['date_fin_reelle']]    = _addWorkingDays(_simStr(finPrev), finOff);
      row[idx['heure_fin_reelle']]   = hfin;
      row[idx['valide_par']]         = 'mhugo@airbusatlantic.com';
      if (finOff > 5) {
        row[idx['notes']] = 'Retard constaté (' + finOff + ' j). Cause : ' +
          ['attente pièce', 'retouche qualité', 'indisponibilité gabarit', 'NCR en cours', 'surcharge bâti'][seed % 5];
      }

    } else if (debPrev <= today) {
      // ── Station en cours ──────────────────────────────────
      var debOff2 = (seed % 3) - 1;
      if (isBlocked(msnId, stId)) {
        row[idx['statut']]             = 'bloqué';
        row[idx['date_debut_reelle']]  = _addWorkingDays(_simStr(debPrev), debOff2);
        row[idx['heure_debut_reelle']] = hdeb;
        row[idx['notes']]              = 'Bloqué — en attente de résolution (cf. incident)';
      } else {
        row[idx['statut']]             = 'en_cours';
        row[idx['date_debut_reelle']]  = _addWorkingDays(_simStr(debPrev), debOff2);
        row[idx['heure_debut_reelle']] = hdeb;
      }

    } else {
      // ── Planifié ──────────────────────────────────────────
      row[idx['statut']] = 'planifié';
    }

    updated.push(row);
  }

  sheet.getRange(1, 1, updated.length, lastCol).setValues(updated);
  Logger.log('Planning mis à jour : ' + (updated.length - 1) + ' lignes.');
}

// ─── Incidents simulés ────────────────────────────────────

function _addSimulatedIncidents(ss) {
  var sheet = ss.getSheetByName('Incidents');
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);

  var incidents = [
    // ── T11 — incidents passés résolus ─────────────────────────────────────
    [generateId(),'2026-01-15','MSN 700','PAV-10','Outil de pose rivets manquant sur structure Pavillon — commande urgente déclenchée',8,'résolu','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-01-28','MSN 700','PAV-20','Déformation hors tolérance en finition Pavillon — retouche effectuée',16,'résolu','critique','mhugo@airbusatlantic.com'],
    [generateId(),'2026-02-05','MSN 701','PAV-10','Référencement initial non conforme sur bâti 2 — recalage gabarit',6,'résolu','moyenne','mhugo@airbusatlantic.com'],
    [generateId(),'2026-02-10','MSN 700','FBB-10','Panne banc de positionnement C1 bâti 1 — maintenance corrective',24,'résolu','critique','mhugo@airbusatlantic.com'],
    [generateId(),'2026-02-18','MSN 701','PAV-30','Retard livraison fixations Ti lot 4412 — fournisseur Lisi Aerospace',20,'résolu','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-02-26','MSN 700','FBB-40','Non-conformité dimensionnelle structure Fond Bombé — expertise BE requise',32,'résolu','critique','mhugo@airbusatlantic.com'],
    [generateId(),'2026-03-03','MSN 702','PAV-20','Accès zone finition Pavillon non libéré — coordination inter-UE',6,'résolu','basse','mhugo@airbusatlantic.com'],
    [generateId(),'2026-03-05','MSN 700','LA-10','Retouche soudure spot sur nervure cadre Lower Assy — expertise soudage',12,'résolu','haute','mhugo@airbusatlantic.com'],
    // ── T11 — incidents actifs (stations en cours au 23/03/2026) ────────────
    [generateId(),'2026-03-17','MSN 700','GT11-30','Blocage accès zone Finition Global T11 — NCR surface hors tolérance',16,'en_cours','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-03-14','MSN 701','GT11-10','Déformation cadre structure GT11 — expertise BE en attente, décision retouche ou remplacement',24,'ouvert','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-03-18','MSN 703','CKP-40','Écart mesure bâti Structure 1 Cockpit — vérification métrologie en attente',4,'ouvert','moyenne','mhugo@airbusatlantic.com'],
    // ── Barque — incidents passés résolus ──────────────────────────────────
    [generateId(),'2026-01-12','MSN 706','LS-S0','Documentation DI-42B manquante en Stade 0 — blocage émission OT',4,'résolu','moyenne','mhugo@airbusatlantic.com'],
    [generateId(),'2026-01-22','MSN 706','LS-S2','Lot matière Stade 2 non conforme — retour fournisseur Stelia',24,'résolu','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-02-04','MSN 707','LS-S1','Défaut de surface panneau latéral gauche Stade 1 — traitement surface refait',8,'résolu','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-02-12','MSN 706','GSE-10','Panne outillage de pose cadres Global Sous Ensemble — maintenance corrective',16,'résolu','critique','mhugo@airbusatlantic.com'],
    // ── Barque — incidents actifs (stations en cours au 23/03/2026) ─────────
    [generateId(),'2026-03-16','MSN 706','LU-30','Anomalie revêtement Finition Lower Unit — contrôle qualité KO, retouche en cours',8,'en_cours','haute','mhugo@airbusatlantic.com'],
    [generateId(),'2026-03-18','MSN 708','LU-10','Attente livraison pièce structure lot S4-07 Lower Unit — fournisseur Stelia',48,'en_cours','critique','mhugo@airbusatlantic.com']
  ];
  sheet.getRange(2, 1, incidents.length, 9).setValues(incidents);
  Logger.log('Incidents créés : ' + incidents.length);
}

// ============================================================
// Guard automatique — appelé à chaque getAppConfig()
// Vérifie en une lecture si la migration est nécessaire,
// puis l'exécute seulement si besoin (idempotent, < 100 ms après).
// ============================================================

function _ensureUAPs() {
  var ss = getSpreadsheet();

  // ── 1. UAPs sheet doit exister et avoir des données ──────────
  var uapSheet = ss.getSheetByName('UAPs');
  if (!uapSheet) {
    uapSheet = ss.insertSheet('UAPs');
    var hdrs = SHEET_SCHEMAS['UAPs'];
    var hRange = uapSheet.getRange(1, 1, 1, hdrs.length);
    hRange.setValues([hdrs]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    uapSheet.setFrozenRows(1);
  }
  if (uapSheet.getLastRow() <= 1) {
    uapSheet.getRange(2, 1, 2, 3).setValues([
      ['u1', 'T11',    2],
      ['u2', 'Barque', 1]
    ]);
    Logger.log('_ensureUAPs: UAPs initialisés.');
  }

  // ── 2. ECs doivent avoir uap_id avec données réelles ─────────
  var ecSheet = ss.getSheetByName('ECs');
  if (!ecSheet || ecSheet.getLastRow() <= 1) return;

  var lastRow = ecSheet.getLastRow();
  var lastCol = ecSheet.getLastColumn();
  var data    = ecSheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = data[0].map(function(h) { return String(h).trim(); });
  var uapColIdx = headers.indexOf('uap_id'); // -1 si absent

  // Vérifier que la colonne existe ET que des données sont présentes
  var hasData = uapColIdx !== -1 && data.slice(1).some(function(row) {
    return row[uapColIdx] !== '' && row[uapColIdx] !== null && row[uapColIdx] !== undefined;
  });
  if (hasData) return; // Fast path — déjà migré et données présentes

  // Mapping EC id → uap_id
  var EC_UAP_MAP = {
    'PAV':'u1','FBB':'u1','LA':'u1','CKP':'u1','GT11':'u1',
    'LS':'u2','GSE':'u2','LU':'u2'
  };

  // Ajouter l'en-tête si absent
  if (uapColIdx === -1) {
    uapColIdx = lastCol; // 0-based : pointe sur la nouvelle colonne
    var newCol = lastCol + 1;
    ecSheet.getRange(1, newCol).setValue('uap_id')
      .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    Logger.log('_ensureUAPs: en-tête uap_id ajouté en colonne ' + newCol + '.');
  }

  // Écrire les valeurs uap_id pour chaque ligne EC
  var ecRows = data.slice(1);
  var uapVals = ecRows.map(function(row) {
    return [EC_UAP_MAP[String(row[0])] || ''];
  });
  if (uapVals.length > 0) {
    ecSheet.getRange(2, uapColIdx + 1, uapVals.length, 1).setValues(uapVals);
    Logger.log('_ensureUAPs: uap_id renseigné pour ' + uapVals.length + ' EC(s).');
  }
}

// ============================================================
// Migration v2.31 — Ajout UAPs sans toucher aux données métier
// Exécuter migrateUAPs() depuis l'éditeur Apps Script.
// Ne supprime PAS Planning, Incidents, MSN, ETP existants.
// ============================================================

/**
 * Migration ciblée :
 *  1. Crée la feuille UAPs si absente et la peuple (T11 / Barque)
 *  2. Ajoute la colonne uap_id dans ECs si absente et mappe PA/FC → u1, VL/EM → u2
 *  3. Ajoute le rôle REAP dans Roles si absent
 * Ne touche pas à Planning, MSN, Incidents, ETP, Utilisateurs.
 */
function migrateUAPs() {
  var ss = getSpreadsheet();

  // ── 1. Feuille UAPs ──────────────────────────────────────
  var uapSheet = ss.getSheetByName('UAPs');
  if (!uapSheet) {
    uapSheet = ss.insertSheet('UAPs');
    var hdrs = SHEET_SCHEMAS['UAPs'];
    var hRange = uapSheet.getRange(1, 1, 1, hdrs.length);
    hRange.setValues([hdrs]);
    hRange.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    uapSheet.setFrozenRows(1);
    Logger.log('Feuille UAPs créée.');
  }
  // Vide et recharge — clearContent évite l'erreur "impossible de supprimer toutes les lignes non figées"
  var uapLastRow = uapSheet.getLastRow();
  if (uapLastRow > 1) uapSheet.getRange(2, 1, uapLastRow - 1, 3).clearContent();
  uapSheet.getRange(2, 1, 2, 3).setValues([
    ['u1', 'T11',    1],
    ['u2', 'Barque', 2]
  ]);
  Logger.log('UAPs : T11 (u1), Barque (u2) chargés.');

  // ── 2. Colonne uap_id dans ECs ────────────────────────────
  var ecSheet = ss.getSheetByName('ECs');
  if (!ecSheet) { Logger.log('Erreur : feuille ECs introuvable.'); return; }

  var lastCol = ecSheet.getLastColumn();
  var headerRow = ecSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var uapColIdx = headerRow.indexOf('uap_id'); // -1 si absente

  if (uapColIdx === -1) {
    // Ajouter l'en-tête en colonne lastCol+1
    var newCol = lastCol + 1;
    ecSheet.getRange(1, newCol).setValue('uap_id')
      .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    uapColIdx = newCol - 1; // 0-based pour la suite
    Logger.log('Colonne uap_id ajoutée dans ECs (col ' + newCol + ').');
  } else {
    Logger.log('Colonne uap_id déjà présente dans ECs (col ' + (uapColIdx + 1) + ').');
  }

  // Mapping EC id → uap_id
  var EC_UAP_MAP = {
    'PAV':'u1','FBB':'u1','LA':'u1','CKP':'u1','GT11':'u1',
    'LS':'u2','GSE':'u2','LU':'u2'
  };

  var lastRow = ecSheet.getLastRow();
  if (lastRow > 1) {
    var ecIds = ecSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var uapVals = ecIds.map(function(row) {
      return [EC_UAP_MAP[String(row[0])] || ''];
    });
    ecSheet.getRange(2, uapColIdx + 1, uapVals.length, 1).setValues(uapVals);
    Logger.log('uap_id renseigné pour ' + uapVals.length + ' EC(s).');
  }

  // ── 3. Rôle REAP dans Roles ───────────────────────────────
  var rolesSheet = ss.getSheetByName('Roles');
  if (rolesSheet && rolesSheet.getLastRow() >= 2) {
    var rolesData = rolesSheet.getRange(2, 1, rolesSheet.getLastRow() - 1, 2).getValues();
    var hasReap = rolesData.some(function(r) {
      return String(r[0]) === 'r6' || String(r[1]) === 'REAP';
    });
    if (!hasReap) {
      var permReap = JSON.stringify([
        'voir_dashboard','voir_gantt','voir_stations',
        'voir_planning','voir_etp','voir_incidents'
      ]);
      rolesSheet.appendRow(['r6', 'REAP', permReap]);
      Logger.log('Rôle REAP ajouté.');
    } else {
      Logger.log('Rôle REAP déjà présent.');
    }
  }

  Logger.log('=== Migration UAPs terminée. ===');
  Logger.log('URL Sheet : ' + ss.getUrl());
}

// ============================================================
// Migration v2.4 — UAP isolation : uap_id sur MSN
// Exécuter migrateUapMSN() depuis l'éditeur Apps Script.
// ============================================================

/**
 * Recharge complètement toutes les données avec la nouvelle structure
 * UAPs T11/Barque + ECs UE1-UE7/LS/SB/FB.
 * ATTENTION : efface et recrée toutes les données.
 */
function migrateUapMSN() {
  var ss = getSpreadsheet();
  Logger.log('=== Début migration UAP MSN v2.5 ===');
  // Synchronise TOUS les en-têtes avant d'écrire les données
  // (indispensable si l'ancien schéma avait moins de colonnes, ex. ECs sans uap_id)
  setupSheets();
  _loadUAPs(ss);
  _loadECs(ss);
  _loadStations(ss);
  _loadDependances(ss);
  _loadMSN(ss);
  _loadPlanning(ss);
  _simulateRealDates();
  _loadETP(ss);
  _addSimulatedIncidents(ss);
  Logger.log('=== Migration v2.5 terminée ===');
  Logger.log('URL : ' + getSpreadsheet().getUrl());
}

/**
 * S'assure que la colonne uap_id existe dans la feuille MSN.
 * Idempotente — appel rapide si déjà faite.
 */
function _ensureUAPOnMSN() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('MSN');
  if (!sheet || sheet.getLastRow() < 2) return;

  var lastCol = sheet.getLastColumn();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });
  var uapIdx = headers.indexOf('uap_id');

  // Fast path — colonne existe et données présentes
  if (uapIdx !== -1) {
    var vals = sheet.getRange(2, uapIdx + 1, sheet.getLastRow() - 1, 1).getValues();
    var hasData = vals.some(function(r){ return r[0] !== '' && r[0] !== null; });
    if (hasData) return;
  }

  // Ajouter la colonne si absente
  if (uapIdx === -1) {
    var newCol = lastCol + 1;
    sheet.getRange(1, newCol).setValue('uap_id')
      .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    uapIdx = newCol - 1;
  }

  // Mapper les MSNs existants à leur UAP
  var MSN_UAP_MAP = {
    'MSN 700':'u1','MSN 701':'u1','MSN 702':'u1','MSN 703':'u1','MSN 704':'u1','MSN 705':'u1',
    'MSN 706':'u2','MSN 707':'u2','MSN 708':'u2','MSN 709':'u2','MSN 710':'u2'
  };

  var lastRow = sheet.getLastRow();
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var uapVals = ids.map(function(r){ return [MSN_UAP_MAP[String(r[0])] || '']; });
  sheet.getRange(2, uapIdx + 1, uapVals.length, 1).setValues(uapVals);
  Logger.log('_ensureUAPOnMSN: uap_id renseigné pour ' + uapVals.length + ' MSN(s).');
}

/**
 * S'assure que la colonne compagnie existe dans la feuille MSN.
 * Idempotente — appel rapide si déjà faite.
 */
function _ensureMSNCompagnie() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('MSN');
  if (!sheet || sheet.getLastRow() < 1) return;

  var lastCol = sheet.getLastColumn();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });
  if (headers.indexOf('compagnie') !== -1) return; // déjà présente

  var newCol = lastCol + 1;
  sheet.getRange(1, newCol).setValue('compagnie')
    .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  Logger.log('_ensureMSNCompagnie: colonne compagnie ajoutée en colonne ' + newCol + '.');
}

// ─── Effectifs — initialisation des données de démonstration ─

/**
 * Crée et peuple la feuille Effectifs avec ~190 personnes fictives.
 * 70 Barque (LS/GSE/LU) + 120 T11 (PAV/FBB/LA/CKP/GT11).
 * Formation uniquement en début de cursus (mois consécutifs depuis le début).
 * À exécuter depuis l'éditeur Apps Script après setupSheets().
 */
function initEffectifs() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Effectifs');
  if (!sheet) throw new Error('Feuille Effectifs introuvable. Exécutez setupSheets() d\'abord.');

  _clearSheet(ss, 'Effectifs');

  var MOIS = EFFECTIFS_MOIS;

  var NOMS = [
    'Martin','Bernard','Dubois','Thomas','Robert','Richard','Petit','Durand',
    'Leroy','Moreau','Simon','Laurent','Lefebvre','Michel','Garcia','David',
    'Bertrand','Roux','Vincent','Fournier','Morel','Girard','Andre','Mercier',
    'Dupont','Lambert','Bonnet','Francois','Martinez','Legrand','Garnier','Faure',
    'Rousseau','Blanc','Guerin','Henry','Roussel','Nicolas','Perrin','Morin',
    'Mathieu','Clement','Gauthier','Dumont','Lopez','Fontaine','Chevalier','Robin',
    'Masson','Sanchez','Gerard','Nguyen','Boyer','Denis','Lemaire','Lecomte',
    'Dupuis','Joly','Gautier','Roger','Roy','Carre','Renard','Schmitt','Colin',
    'Vidal','Dufour','Lucas','Marchand','Barbier','Fernandez','Blanchard',
    'Renaud','Girault','Perez','Olivier','Baron','Leclerc','Renault','Picard',
    'Riviere','Millet','Adam','Meyer','Marty','Brunet','Daniel','Marin',
    'Bourgeois','Hubert','Arnaud','Aubert','Lacroix','Thibault','Dumas',
    'Chauveau','Paquin','Tremblay','Gagnon','Beaulieu','Bergeron','Cote'
  ];

  var PRENOMS = [
    'Thomas','Nicolas','Antoine','Pierre','Julien','Guillaume','Maxime',
    'Alexandre','Romain','Florian','Etienne','Sebastien','Kevin','David',
    'Clement','Baptiste','Adrien','Mathieu','Lucas','Alexis','Victor','Hugo',
    'Theo','Raphael','Nathan','Arthur','Louis','Leo','Simon','Patrick',
    'Michel','Jean','Andre','Philippe','Bernard','Claude','Francois','Marc',
    'Laurent','Christophe','Xavier','Stephane','Vincent','Eric','Frederic',
    'Thierry','Bruno','Pascal','Sylvain','Olivier'
  ];

  var TUTEURS = [
    'Leclerc Henri','Bouchard Serge','Perret Daniel','Favre Michel',
    'Morin Jacques','Leblanc Andre','Peltier Louis','Renaud Thierry',
    'Collet Gerard','Arnaud Philippe','Couture Yves','Lepage Robert'
  ];

  // 2 REAPs Barque (Matin / Après-midi)
  // T11 : équipe A = PAV/FBB/LA, équipe B = CKP/GT11
  function getReap(type, ec, quart) {
    if (type === 'Barque') {
      return quart === 'Matin' ? 'Dupont Michel' : 'Martin Jean';
    }
    var equipeA = ['PAV','FBB','LA'].indexOf(ec) !== -1;
    if (equipeA) return quart === 'Matin' ? 'Moreau Patrick' : 'Lambert Christine';
    else         return quart === 'Matin' ? 'Girard Paul'    : 'Rousseau Marc';
  }

  // Barque → ECs LS / GSE / LU  (70 personnes)
  // T11    → ECs PAV / FBB / LA / CKP / GT11  (120 personnes)
  var GROUPES = [
    { ec: 'LS',   type: 'Barque', count: 30 },
    { ec: 'GSE',  type: 'Barque', count: 20 },
    { ec: 'LU',   type: 'Barque', count: 20 },
    { ec: 'PAV',  type: 'T11',   count: 20 },
    { ec: 'FBB',  type: 'T11',   count: 26 },
    { ec: 'LA',   type: 'T11',   count: 16 },
    { ec: 'CKP',  type: 'T11',   count: 40 },
    { ec: 'GT11', type: 'T11',   count: 18 }
  ];

  var TAUX_OPTIONS = [1.0, 1.0, 1.0, 1.0, 0.8, 0.8, 1.0, 1.0, 0.5, 1.0];

  var rows = [];
  var seq  = 0;

  GROUPES.forEach(function(grp) {
    for (var i = 0; i < grp.count; i++) {
      seq++;
      var nom    = NOMS[(seq * 3)    % NOMS.length];
      var prenom = PRENOMS[(seq * 7) % PRENOMS.length];
      var taux   = TAUX_OPTIONS[seq  % TAUX_OPTIONS.length];
      var tuteur = '';

      // 2×8 : première moitié Matin, deuxième moitié Après-midi
      var quart = (i < Math.floor(grp.count / 2)) ? 'Matin' : 'Après-midi';
      var reap  = getReap(grp.type, grp.ec, quart);

      // Nouveaux arrivants : dernier 20% du groupe
      var isNew = (i >= Math.floor(grp.count * 0.80));

      // Formation uniquement en début de cursus (mois consécutifs depuis le 1er mois).
      // Durée : 3 ou 4 mois selon le salarié (jamais au milieu, jamais de "trou").
      // Les autres salariés sont directement affectés à leur EC sur toute la période.
      var formDuration = isNew ? ((seq % 2 === 0) ? 4 : 3) : 0;
      if (isNew) tuteur = TUTEURS[seq % TUTEURS.length];

      var moisVals = MOIS.map(function(m, mIdx) {
        return mIdx < formDuration ? 'Formation' : grp.ec;
      });

      var idStr = 'EFF-' + (seq < 10 ? '00' : seq < 100 ? '0' : '') + seq;
      rows.push([idStr, nom, prenom, taux, grp.ec, reap, tuteur, grp.type, quart].concat(moisVals));
    }
  });

  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  Logger.log('initEffectifs : ' + rows.length + ' effectifs insérés.');
}

// ─── Migration : ajout des permissions Effectifs aux rôles ───

/**
 * Ajoute voir_effectifs + editer_effectifs aux rôles existants.
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 */
function migrateEffectifsPermission() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  if (!sheet || sheet.getLastRow() < 2) {
    Logger.log('Feuille Roles introuvable ou vide.');
    return;
  }

  // Rôles qui doivent voir + éditer les effectifs
  var EDIT_ROLES  = ['Directeur', 'Responsable production'];
  var VIEW_ROLES  = ['Directeur', 'Responsable production', 'Chef EC', 'REAP'];

  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();

  data.forEach(function(row, i) {
    var nom  = String(row[1] || '');
    var perms;
    try { perms = JSON.parse(row[2] || '[]'); } catch(e) { perms = []; }

    var changed = false;

    if (VIEW_ROLES.indexOf(nom) !== -1 && perms.indexOf('voir_effectifs') === -1) {
      perms.push('voir_effectifs');
      changed = true;
    }
    if (EDIT_ROLES.indexOf(nom) !== -1 && perms.indexOf('editer_effectifs') === -1) {
      perms.push('editer_effectifs');
      changed = true;
    }

    if (changed) {
      sheet.getRange(i + 2, 3).setValue(JSON.stringify(perms));
      Logger.log('Rôle "' + nom + '" mis à jour avec permissions effectifs.');
    }
  });

  Logger.log('migrateEffectifsPermission terminé.');
}

// ─── Migration Planning prev → ppr/ppa ───────────────────────

/**
 * Renomme les colonnes date_debut_prev/date_fin_prev en date_debut_ppr/date_fin_ppr
 * dans la feuille Planning et ajoute les colonnes date_debut_ppa/date_fin_ppa.
 * Fonction à exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 */
function migratePlanningPprPpa() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Planning');
  if (!sheet) { Logger.log('Feuille Planning introuvable'); return; }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 1) return;

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });

  // Renommage des colonnes existantes
  var prevDebIdx = headers.indexOf('date_debut_prev');
  var prevFinIdx = headers.indexOf('date_fin_prev');
  if (prevDebIdx !== -1) { sheet.getRange(1, prevDebIdx + 1).setValue('date_debut_ppr'); Logger.log('Renommé date_debut_prev → date_debut_ppr'); }
  if (prevFinIdx !== -1) { sheet.getRange(1, prevFinIdx + 1).setValue('date_fin_ppr');   Logger.log('Renommé date_fin_prev → date_fin_ppr'); }

  // Ajout des colonnes PPA si absentes (après date_fin_ppr, avant date_debut_reelle)
  // Recalcule les headers après renommage
  headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });
  var hasPpaDeb = headers.indexOf('date_debut_ppa') !== -1;
  var hasPpaFin = headers.indexOf('date_fin_ppa') !== -1;

  if (!hasPpaDeb || !hasPpaFin) {
    // Insérer 2 colonnes après date_fin_ppr
    var pprFinCol = headers.indexOf('date_fin_ppr');
    if (pprFinCol !== -1) {
      sheet.insertColumnsAfter(pprFinCol + 1, 2);
      sheet.getRange(1, pprFinCol + 2).setValue('date_debut_ppa');
      sheet.getRange(1, pprFinCol + 3).setValue('date_fin_ppa');
      Logger.log('Colonnes date_debut_ppa et date_fin_ppa ajoutées après date_fin_ppr.');
    } else {
      Logger.log('ERREUR : date_fin_ppr introuvable — vérifiez le schéma.');
    }
  } else {
    Logger.log('Colonnes PPA déjà présentes — aucun changement.');
  }

  // Appliquer le style en-tête aux nouvelles colonnes
  var newLastCol = sheet.getLastColumn();
  var hRange = sheet.getRange(1, 1, 1, newLastCol);
  hRange.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');

  Logger.log('Migration Planning ppr/ppa terminée. Colonnes : ' + sheet.getRange(1, 1, 1, newLastCol).getValues()[0].join(', '));
}

// ─── Chargement calendrier jours fermés ─────────────────────

/**
 * Remplit la feuille Calendrier avec les jours fériés français (2025-2027)
 * et les périodes de fermeture Airbus Atlantic (Méaulte).
 * Exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Les données existantes sont conservées (upsert sur la date).
 */
function loadCalendrier() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Calendrier');
  if (!sheet) {
    sheet = ss.insertSheet('Calendrier');
    sheet.setFrozenRows(1);
    var h = ['date', 'type', 'description'];
    var hr = sheet.getRange(1, 1, 1, h.length);
    hr.setValues([h]);
    hr.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }

  var jours = [
    // ── Jours fériés 2025 ──
    ['2025-01-01', 'ferie',        'Jour de l\'An'],
    ['2025-04-21', 'ferie',        'Lundi de Pâques'],
    ['2025-05-01', 'ferie',        'Fête du Travail'],
    ['2025-05-08', 'ferie',        'Victoire 1945'],
    ['2025-05-29', 'ferie',        'Ascension'],
    ['2025-06-09', 'ferie',        'Lundi de Pentecôte'],
    ['2025-07-14', 'ferie',        'Fête Nationale'],
    ['2025-08-15', 'ferie',        'Assomption'],
    ['2025-11-01', 'ferie',        'Toussaint'],
    ['2025-11-11', 'ferie',        'Armistice'],
    ['2025-12-25', 'ferie',        'Noël'],

    // ── Jours fériés 2026 ──
    ['2026-01-01', 'ferie',        'Jour de l\'An'],
    ['2026-04-06', 'ferie',        'Lundi de Pâques'],
    ['2026-05-01', 'ferie',        'Fête du Travail'],
    ['2026-05-08', 'ferie',        'Victoire 1945'],
    ['2026-05-14', 'ferie',        'Ascension'],
    ['2026-05-25', 'ferie',        'Lundi de Pentecôte'],
    ['2026-07-14', 'ferie',        'Fête Nationale'],
    ['2026-08-15', 'ferie',        'Assomption'],
    ['2026-11-01', 'ferie',        'Toussaint'],
    ['2026-11-11', 'ferie',        'Armistice'],
    ['2026-12-25', 'ferie',        'Noël'],

    // ── Jours fériés 2027 ──
    ['2027-01-01', 'ferie',        'Jour de l\'An'],
    ['2027-03-29', 'ferie',        'Lundi de Pâques'],
    ['2027-05-01', 'ferie',        'Fête du Travail'],
    ['2027-05-08', 'ferie',        'Victoire 1945'],
    ['2027-05-06', 'ferie',        'Ascension'],
    ['2027-05-17', 'ferie',        'Lundi de Pentecôte'],
    ['2027-07-14', 'ferie',        'Fête Nationale'],
    ['2027-08-15', 'ferie',        'Assomption'],
    ['2027-11-01', 'ferie',        'Toussaint'],
    ['2027-11-11', 'ferie',        'Armistice'],
    ['2027-12-25', 'ferie',        'Noël'],

    // ── Fermeture estivale 2025 (semaine 32-33, ~04-15 août) ──
    ['2025-08-04', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-05', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-06', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-07', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-08', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-11', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-12', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-13', 'exceptionnel', 'Fermeture estivale'],
    ['2025-08-14', 'exceptionnel', 'Fermeture estivale'],

    // ── Fermeture Noël 2025-2026 (26 déc → 2 jan) ──
    ['2025-12-26', 'exceptionnel', 'Fermeture Noël'],
    ['2025-12-29', 'exceptionnel', 'Fermeture Noël'],
    ['2025-12-30', 'exceptionnel', 'Fermeture Noël'],
    ['2025-12-31', 'exceptionnel', 'Fermeture Noël'],
    ['2026-01-02', 'exceptionnel', 'Fermeture Noël'],

    // ── Fermeture estivale 2026 (semaine 32-33, ~03-14 août) ──
    ['2026-08-03', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-04', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-05', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-06', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-07', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-10', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-11', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-12', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-13', 'exceptionnel', 'Fermeture estivale'],
    ['2026-08-14', 'exceptionnel', 'Fermeture estivale'],

    // ── Fermeture Noël 2026-2027 (28 déc → 2 jan) ──
    ['2026-12-28', 'exceptionnel', 'Fermeture Noël'],
    ['2026-12-29', 'exceptionnel', 'Fermeture Noël'],
    ['2026-12-30', 'exceptionnel', 'Fermeture Noël'],
    ['2026-12-31', 'exceptionnel', 'Fermeture Noël'],
    ['2027-01-04', 'exceptionnel', 'Fermeture Noël']
  ];

  // Lecture des dates existantes pour éviter les doublons
  var lastRow = sheet.getLastRow();
  var existing = {};
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function(r) {
      if (r[0]) existing[String(r[0]).substring(0, 10)] = true;
    });
  }

  var toAdd = jours.filter(function(j) { return !existing[j[0]]; });
  if (toAdd.length > 0) {
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, toAdd.length, 3).setValues(toAdd);
  }

  // Trier par date
  if (sheet.getLastRow() > 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).sort(1);
  }

  Logger.log('Calendrier chargé : ' + toAdd.length + ' jours ajoutés (' + jours.length + ' au total).');
}
