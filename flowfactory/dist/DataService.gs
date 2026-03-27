// ============================================================
// DataService.gs — Toutes les opérations CRUD sur Google Sheets
// Ce fichier est le seul point d'accès aux données
// ============================================================

// ─── Utilitaires ────────────────────────────────────────────

/**
 * Retourne le Spreadsheet de l'app.
 * Utilise l'ID stocké dans les propriétés du script (défini par setup()).
 * Si aucun ID n'est enregistré, crée un nouveau Spreadsheet automatiquement.
 */
function getSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');

  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      Logger.log('Spreadsheet introuvable avec l\'ID : ' + id + ' — recréation.');
      props.deleteProperty('SPREADSHEET_ID');
    }
  }

  // Crée un nouveau Spreadsheet et enregistre son ID
  var ss = SpreadsheetApp.create('FlowFactory - Base de données');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  Logger.log('Nouveau Spreadsheet créé : ' + ss.getUrl());
  return ss;
}

/**
 * Convertit un tableau de lignes en tableau d'objets en utilisant la première ligne comme clés.
 */
function rowsToObjects(rows) {
  if (rows.length < 2) return [];
  var headers = rows[0];
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    // Ignore les lignes vides
    if (!row[0] && !row[1]) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      var val = row[j];
      // Convertit les dates en ISO string pour la sérialisation JSON
      if (val instanceof Date) {
        obj[headers[j]] = val.toISOString().split('T')[0];
      } else {
        obj[headers[j]] = val;
      }
    }
    result.push(obj);
  }
  return result;
}

/**
 * Génère un nouvel ID auto-incrémenté pour une feuille.
 */
function getNextId(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return 1;
  var maxId = 0;
  for (var i = 1; i < data.length; i++) {
    var id = parseInt(data[i][0]);
    if (!isNaN(id) && id > maxId) maxId = id;
  }
  return maxId + 1;
}

// ─── Initialisation ─────────────────────────────────────────

/**
 * Crée toutes les feuilles avec les bons en-têtes si elles n'existent pas.
 * À appeler une seule fois lors du premier déploiement.
 */
function initSheets() {
  var ss = getSpreadsheet();

  var schemas = {
    'Config': ['cle', 'valeur'],
    'Agences': ['id', 'nom', 'couleur'],
    'Ateliers': ['id', 'nom', 'temps_previsionnel_jours', 'equipe', 'effectif', 'couleur', 'position_x', 'position_y', 'jours_travail', 'agence_id'],
    'Liens': ['atelier_source_id', 'atelier_destination_id', 'temps_transfert_jours'],
    'Produits': ['id', 'numero_serie', 'variante', 'date_entree', 'date_livraison_prevue', 'priorite'],
    'Suivi': ['id', 'produit_id', 'atelier_id', 'date_debut', 'date_fin', 'statut', 'valide_par', 'notes'],
    'Incidents': ['id', 'date', 'produit_id', 'atelier_id', 'description', 'impact_jours', 'statut', 'priorite', 'cree_par'],
    'Roles': ['id', 'nom', 'permissions'],
    'Utilisateurs': ['email', 'role_id', 'ateliers_assignes']
  };

  for (var sheetName in schemas) {
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, schemas[sheetName].length).setValues([schemas[sheetName]]);
      // Style de l'en-tête
      sheet.getRange(1, 1, 1, schemas[sheetName].length)
        .setBackground('#1e293b')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      Logger.log('Feuille créée : ' + sheetName);
    }
  }

  return { success: true, message: 'Toutes les feuilles sont initialisées.' };
}

/**
 * Migre les feuilles existantes pour ajouter les nouvelles colonnes manquantes.
 * Ne touche pas aux données existantes.
 */
function migrateSheets() {
  var ss = getSpreadsheet();

  // Agences : créer la feuille si absente
  var agencesSheet = ss.getSheetByName('Agences');
  if (!agencesSheet) {
    agencesSheet = ss.insertSheet('Agences');
    agencesSheet.getRange(1, 1, 1, 3).setValues([['id', 'nom', 'couleur']]);
    agencesSheet.getRange(1, 1, 1, 3)
      .setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  }

  // Ateliers : ajouter agence_id (col 10) si absente
  var ateliersSheet2 = ss.getSheetByName('Ateliers');
  if (ateliersSheet2 && ateliersSheet2.getLastColumn() < 10) {
    ateliersSheet2.getRange(1, 10).setValue('agence_id');
  }
  // Assigner les ateliers sans agence_id à la première agence
  if (ateliersSheet2 && agencesSheet.getLastRow() >= 2) {
    var firstAgenceId = agencesSheet.getRange(2, 1).getValue();
    var atRows = ateliersSheet2.getDataRange().getValues();
    for (var ai = 1; ai < atRows.length; ai++) {
      if (!atRows[ai][9]) {
        ateliersSheet2.getRange(ai + 1, 10).setValue(firstAgenceId);
      }
    }
  }

  // Produits : ajouter date_livraison_prevue (col 5) et priorite (col 6)
  var produitsSheet = ss.getSheetByName('Produits');
  if (produitsSheet) {
    var lastCol = produitsSheet.getLastColumn();
    if (lastCol < 5) {
      produitsSheet.getRange(1, 5).setValue('date_livraison_prevue');
      produitsSheet.getRange(1, 6).setValue('priorite');
    } else if (lastCol < 6) {
      produitsSheet.getRange(1, 6).setValue('priorite');
    }
  }

  // Suivi : ajouter notes (col 8)
  var suiviSheet = ss.getSheetByName('Suivi');
  if (suiviSheet) {
    if (suiviSheet.getLastColumn() < 8) {
      suiviSheet.getRange(1, 8).setValue('notes');
    }
  }

  return { success: true, message: 'Migration effectuée.' };
}

/**
 * Charge un jeu de données de simulation réaliste pour tester l'app.
 * Scénario : Méaulte · Airbus Atlantic — 10 MSN en cours ou terminés,
 * incidents bloquants, retards en cascade, livraisons sous pression.
 * Efface les données existantes et les remplace.
 */
function loadDemoData() {
  var ss = getSpreadsheet();

  // Vide toutes les feuilles (sauf en-têtes)
  var sheetsToReset = ['Config', 'Agences', 'Ateliers', 'Liens', 'Produits', 'Suivi', 'Incidents', 'Roles', 'Utilisateurs'];
  sheetsToReset.forEach(function(name) {
    var sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      sheet.deleteRows(2, sheet.getLastRow() - 1);
    }
  });

  // ── Agences ───────────────────────────────────────────────
  var agencesSheet2 = ss.getSheetByName('Agences');
  if (!agencesSheet2) { agencesSheet2 = ss.insertSheet('Agences'); agencesSheet2.getRange(1,1,1,3).setValues([['id','nom','couleur']]); }
  agencesSheet2.getRange(2, 1, 1, 3).setValues([
    [1, 'Méaulte · Airbus Atlantic', '#3B82F6']
  ]);

  // ── Config ────────────────────────────────────────────────
  var configSheet = ss.getSheetByName('Config');
  configSheet.getRange(2, 1, 5, 2).setValues([
    ['nom_usine',          'Méaulte · Airbus Atlantic'],
    ['type_produit',       'Fuselage Section 19'],
    ['label_numero_serie', 'MSN'],
    ['timezone',           'Europe/Paris'],
    ['unite_temps',        'h']
  ]);

  // ── Ateliers ──────────────────────────────────────────────
  // flux : Réception → Tôlerie → [Assemblage ‖ Câblage] → Intégration → Peinture → Contrôle
  var ateliersSheet = ss.getSheetByName('Ateliers');
  // jours_travail : clés 0=dim 1=lun 2=mar 3=mer 4=jeu 5=ven 6=sam, valeur = shift ou "" si repos
  var JT_ALL_3x8  = '{"0":"3/8","1":"3/8","2":"3/8","3":"3/8","4":"3/8","5":"3/8","6":"3/8"}';
  var JT_MON_SAT  = '{"0":"","1":"2/8","2":"2/8","3":"2/8","4":"2/8","5":"2/8","6":"2/8"}';
  var JT_MON_FRI_2= '{"0":"","1":"2/8","2":"2/8","3":"2/8","4":"2/8","5":"2/8","6":""}';
  var JT_MON_FRI_1= '{"0":"","1":"1/8","2":"1/8","3":"1/8","4":"1/8","5":"1/8","6":""}';
  ateliersSheet.getRange(2, 1, 7, 10).setValues([
    [1, 'Réception matières',   2, '3/8', 4,  '#64748b', 60,   200, JT_ALL_3x8,   1],
    [2, 'Tôlerie',              5, '2/8', 12, '#3B82F6', 260,  100, JT_MON_SAT,   1],
    [3, 'Assemblage structure', 8, '2/8', 20, '#10B981', 480,  60,  JT_MON_FRI_2, 1],
    [4, 'Câblage',              6, '1/8', 8,  '#F59E0B', 480,  230, JT_MON_FRI_1, 1],
    [5, 'Intégration',          4, '1/8', 6,  '#8B5CF6', 700,  140, JT_MON_FRI_1, 1],
    [6, 'Peinture',             3, '1/8', 4,  '#EC4899', 890,  140, JT_MON_FRI_1, 1],
    [7, 'Contrôle qualité',     2, '1/8', 4,  '#EF4444', 1060, 140, JT_MON_FRI_1, 1]
  ]);

  // ── Liens ─────────────────────────────────────────────────
  var liensSheet = ss.getSheetByName('Liens');
  liensSheet.getRange(2, 1, 7, 3).setValues([
    [1, 2, 0.5],  // Réception → Tôlerie
    [2, 3, 0.5],  // Tôlerie → Assemblage
    [2, 4, 0.5],  // Tôlerie → Câblage (parallèle)
    [3, 5, 0.5],  // Assemblage → Intégration
    [4, 5, 0.5],  // Câblage → Intégration
    [5, 6, 0.5],  // Intégration → Peinture
    [6, 7, 0.5]   // Peinture → Contrôle qualité
  ]);

  // ── Produits ──────────────────────────────────────────────
  var produitsSheet = ss.getSheetByName('Produits');
  produitsSheet.getRange(2, 1, 10, 6).setValues([
    [1,  'MSN-0395', 'Long-range',  '2026-01-05', '2026-02-10', 'haute'  ],
    [2,  'MSN-0396', 'Standard',    '2026-01-19', '2026-03-10', 'moyenne'],
    [3,  'MSN-0397', 'Cargo mod.',  '2026-02-02', '2026-03-20', 'moyenne'],
    [4,  'MSN-0398', 'Long-range',  '2026-01-26', '2026-03-05', 'haute'  ],
    [5,  'MSN-0399', 'Standard',    '2026-02-09', '2026-03-12', 'haute'  ],
    [6,  'MSN-0400', 'Cargo',       '2026-03-02', '2026-04-05', 'basse'  ],
    [7,  'MSN-0401', 'Standard',    '2026-03-05', '2026-04-15', 'moyenne'],
    [8,  'MSN-0402', 'Long-range',  '2026-03-06', '2026-04-20', 'basse'  ],
    [9,  'MSN-0403', 'Standard',    '2026-02-23', '2026-03-28', 'haute'  ],
    [10, 'MSN-0404', 'Freighter',   '2026-02-09', '2026-04-10', 'moyenne']
  ]);

  // ── Suivi (37 entrées) ────────────────────────────────────
  // Situations clés :
  //   MSN-0395 : terminé dans les temps, livré
  //   MSN-0396 : contrôle qualité en cours (livraison dans 3j !)
  //   MSN-0397 : peinture bloquée — contamination cabine
  //   MSN-0398 : intégration bloquée depuis 17j (incident critique) — livraison DÉPASSÉE
  //   MSN-0399 : assemblage + câblage parallèles, câblage en retard (livraison dans 5j)
  //   MSN-0400 : tôlerie, vient de démarrer
  //   MSN-0401 : réception bloquée, documentation manquante
  //   MSN-0402 : planifié, pas encore entré en production
  //   MSN-0403 : tôlerie en retard (10j/5j prévus) — fissure panneau
  //   MSN-0404 : assemblage, dans les temps (gap = attente fasteners)
  var suiviSheet = ss.getSheetByName('Suivi');
  suiviSheet.getRange(2, 1, 37, 8).setValues([
    // MSN-0395 — TERMINÉ complet (livré 06/02, dans les temps)
    [1,  1, 1, '2026-01-05', '2026-01-07', 'terminé',  'jean.martin@airbus.com',  ''],
    [2,  1, 2, '2026-01-07', '2026-01-14', 'terminé',  'jean.martin@airbus.com',  ''],
    [3,  1, 3, '2026-01-14', '2026-01-26', 'terminé',  'paul.durand@airbus.com',  ''],
    [4,  1, 4, '2026-01-14', '2026-01-22', 'terminé',  'sophie.klein@airbus.com', ''],
    [5,  1, 5, '2026-01-26', '2026-01-30', 'terminé',  'sophie.klein@airbus.com', ''],
    [6,  1, 6, '2026-01-30', '2026-02-04', 'terminé',  'sophie.klein@airbus.com', ''],
    [7,  1, 7, '2026-02-04', '2026-02-06', 'terminé',  'jean.martin@airbus.com',  ''],
    // MSN-0396 — CONTRÔLE QUALITÉ en cours (livraison dans 3j — sous pression !)
    [8,  2, 1, '2026-01-19', '2026-01-21', 'terminé',  'jean.martin@airbus.com',  ''],
    [9,  2, 2, '2026-01-21', '2026-01-28', 'terminé',  'paul.durand@airbus.com',  ''],
    [10, 2, 3, '2026-01-28', '2026-02-09', 'terminé',  'paul.durand@airbus.com',  ''],
    [11, 2, 4, '2026-01-28', '2026-02-05', 'terminé',  'sophie.klein@airbus.com', ''],
    [12, 2, 5, '2026-02-09', '2026-02-13', 'terminé',  'sophie.klein@airbus.com', ''],
    [13, 2, 6, '2026-02-13', '2026-02-19', 'terminé',  'sophie.klein@airbus.com', 'Retard +2j — contamination cabine BAT-02'],
    [14, 2, 7, '2026-03-04', '',           'en_cours', '',                        'Litige PV contrôle dimensionnel — validation BQ en attente'],
    // MSN-0397 — PEINTURE bloquée (contamination cabine, retard visible)
    [15, 3, 1, '2026-02-02', '2026-02-04', 'terminé',  'jean.martin@airbus.com',  ''],
    [16, 3, 2, '2026-02-04', '2026-02-11', 'terminé',  'paul.durand@airbus.com',  ''],
    [17, 3, 3, '2026-02-11', '2026-02-23', 'terminé',  'paul.durand@airbus.com',  ''],
    [18, 3, 4, '2026-02-11', '2026-02-19', 'terminé',  'sophie.klein@airbus.com', ''],
    [19, 3, 5, '2026-02-23', '2026-02-27', 'terminé',  'sophie.klein@airbus.com', ''],
    [20, 3, 6, '2026-03-04', '',           'en_cours', '',                        'Retard contamination cabine BAT-02 — recertification en cours'],
    // MSN-0398 — INTÉGRATION BLOQUÉE (livraison 05/03 déjà DÉPASSÉE de 2j !)
    [21, 4, 1, '2026-01-26', '2026-01-28', 'terminé',  'jean.martin@airbus.com',  ''],
    [22, 4, 2, '2026-01-28', '2026-02-04', 'terminé',  'jean.martin@airbus.com',  ''],
    [23, 4, 3, '2026-02-04', '2026-02-18', 'terminé',  'paul.durand@airbus.com',  'Retard +3j — reprise longeron gauche (incident #6)'],
    [24, 4, 4, '2026-02-04', '2026-02-12', 'terminé',  'sophie.klein@airbus.com', ''],
    [25, 4, 5, '2026-02-18', '',           'en_cours', '',                        'BLOQUÉ — dérive géométrique caisson central, investigation BQ #2847'],
    // MSN-0399 — ASSEMBLAGE + CÂBLAGE parallèles (livraison dans 5j, câblage en retard !)
    [26, 5, 1, '2026-02-09', '2026-02-11', 'terminé',  'jean.martin@airbus.com',  ''],
    [27, 5, 2, '2026-02-11', '2026-02-19', 'terminé',  'paul.durand@airbus.com',  ''],
    [28, 5, 3, '2026-02-27', '',           'en_cours', '',                        ''],
    [29, 5, 4, '2026-02-27', '',           'en_cours', '',                        'Harness 47821-L non conforme — attente remplacement fournisseur Souriau'],
    // MSN-0400 — TÔLERIE (jour 3/5j, dans les temps)
    [30, 6, 1, '2026-03-02', '2026-03-04', 'terminé',  'jean.martin@airbus.com',  ''],
    [31, 6, 2, '2026-03-04', '',           'en_cours', '',                        ''],
    // MSN-0401 — RÉCEPTION bloquée (documentation manquante, jour 2/2j)
    [32, 7, 1, '2026-03-05', '',           'en_cours', '',                        'Documentation technique manquante — bureau des méthodes sollicité'],
    // MSN-0403 — TÔLERIE EN RETARD (jour 10/5j prévus — fissure panneau)
    [33, 9, 1, '2026-02-23', '2026-02-25', 'terminé',  'jean.martin@airbus.com',  ''],
    [34, 9, 2, '2026-02-25', '',           'en_cours', '',                        'Fissure panneau 12B — expertise NDT en cours'],
    // MSN-0404 — ASSEMBLAGE (jour 5/8j, dans les temps — gap = attente fasteners)
    [35, 10, 1, '2026-02-09', '2026-02-11', 'terminé', 'jean.martin@airbus.com',  ''],
    [36, 10, 2, '2026-02-11', '2026-02-19', 'terminé', 'paul.durand@airbus.com',  ''],
    [37, 10, 3, '2026-03-02', '',           'en_cours', '',                        '']
  ]);

  // ── Incidents ─────────────────────────────────────────────
  // 7 ouverts (dont 2 critiques) + 3 résolus = 33.5j d'impact cumulé
  var incidentsSheet = ss.getSheetByName('Incidents');
  incidentsSheet.getRange(2, 1, 10, 9).setValues([
    [1,  '2026-02-18', 4,  5, 'Dérive géométrique majeure caisson central — investigation bureau qualité dossier #2847',      15,  'en_cours', 'critique', 'paul.durand@airbus.com' ],
    [2,  '2026-03-01', 5,  4, 'Harness 47821-L non conforme — retour fournisseur Souriau, délai 5j',                         3,   'en_cours', 'haute',    'sophie.klein@airbus.com'],
    [3,  '2026-02-28', 9,  2, 'Fissure détectée panneau 12B — contrôle NDT requis, zone consignée',                          4,   'en_cours', 'haute',    'jean.martin@airbus.com' ],
    [4,  '2026-03-04', 2,  7, 'Litige PV contrôle dimensionnel cote 47.3 hors tolérance — validation BQ requise',            1,   'en_cours', 'moyenne',  'sophie.klein@airbus.com'],
    [5,  '2026-03-05', 3,  6, 'Contamination cabine peinture BAT-02 — décontamination et recertification requises',          2,   'en_cours', 'critique', 'jean.martin@airbus.com' ],
    [6,  '2026-02-05', 4,  3, 'Côte longeron gauche hors tolérance (−0.8 mm) — reprise outillage FAB-07',                   3,   'résolu',   'haute',    'paul.durand@airbus.com' ],
    [7,  '2026-02-19', 6,  2, 'Panne presse hydraulique PAH-03 — maintenance corrective 4h',                                 0.5, 'résolu',   'moyenne',  'jean.martin@airbus.com' ],
    [8,  '2026-01-16', 1,  4, 'Non-conformité câblage VHF/NAV — remplacement harness complet',                               1,   'résolu',   'haute',    'sophie.klein@airbus.com'],
    [9,  '2026-03-03', 10, 3, 'Rupture stock fasteners titane AN3-4A — commande urgente émise, délai 10j',                   2,   'en_cours', 'haute',    'jean.martin@airbus.com' ],
    [10, '2026-03-02', 7,  1, 'Documentation technique manquante — bureau des méthodes sollicité',                           1,   'en_cours', 'moyenne',  'paul.durand@airbus.com' ]
  ]);

  // ── Rôles ─────────────────────────────────────────────────
  var rolesSheet = ss.getSheetByName('Roles');
  rolesSheet.getRange(2, 1, 4, 3).setValues([
    [1, 'Directeur',          JSON.stringify(['voir_dashboard','voir_gantt','voir_ateliers','voir_incidents','voir_produits','editer_ateliers','editer_produits','editer_incidents','valider_passages','configurer_usine','gerer_roles','gerer_utilisateurs'])],
    [2, 'Responsable prod.',  JSON.stringify(['voir_dashboard','voir_gantt','voir_ateliers','voir_incidents','voir_produits','editer_incidents','valider_passages'])],
    [3, 'Qualité',            JSON.stringify(['voir_dashboard','voir_incidents','voir_produits','editer_incidents'])],
    [4, 'Opérateur',          JSON.stringify(['voir_gantt','voir_ateliers','voir_produits','valider_passages'])]
  ]);

  // ── Utilisateurs ──────────────────────────────────────────
  var utilisateursSheet = ss.getSheetByName('Utilisateurs');
  utilisateursSheet.getRange(2, 1, 5, 3).setValues([
    ['jean.martin@airbus.com',  1, 'tous'                     ],
    ['paul.durand@airbus.com',  2, JSON.stringify([3,4,5])    ],
    ['sophie.klein@airbus.com', 3, 'tous'                     ],
    ['marc.lebrun@airbus.com',  4, JSON.stringify([1,2])      ],
    ['lea.dupont@airbus.com',   2, JSON.stringify([1,2,6,7])  ]
  ]);

  return { success: true, message: 'Simulation chargée : 10 MSN · 37 opérations · 10 incidents (7 ouverts dont 2 critiques).' };
}

/**
 * Ajoute l'email donné comme Directeur (rôle 1) lors du premier démarrage.
 * Appelé uniquement par getAppConfig() au bootstrap — pas de vérification de permission.
 */
function bootstrapAdmin(email) {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Utilisateurs');
  if (!sheet) return;

  // Ne rien faire si l'email est déjà présent (ex: il était dans les données de démo)
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === email) return;
  }

  // Ajoute comme Directeur (ID 1) avec accès à tous les ateliers
  sheet.appendRow([email, 1, 'tous']);
  Logger.log('Admin ajouté : ' + email);
}

// ─── Config ─────────────────────────────────────────────────

function getConfig() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Config');
  // Si la feuille n'existe pas encore, retourne une config vide
  if (!sheet) return { nom_usine: 'FlowFactory', label_numero_serie: 'MSN' };
  var rows = sheet.getDataRange().getValues();
  var config = {};
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0]) config[rows[i][0]] = rows[i][1];
  }
  return config;
}

function updateConfig(key, value) {
  requirePermission('configurer_usine');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Config');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return { success: true };
    }
  }
  // Clé inexistante : on l'ajoute
  sheet.appendRow([key, value]);
  return { success: true };
}

function saveConfig(configObj) {
  requirePermission('configurer_usine');
  for (var key in configObj) {
    updateConfig(key, configObj[key]);
  }
  return { success: true };
}

// ─── Agences ────────────────────────────────────────────────

function getAgences() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Agences');
  if (!sheet) return [];
  return rowsToObjects(sheet.getDataRange().getValues());
}

function addAgence(agence) {
  requirePermission('configurer_usine');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Agences');
  if (!sheet) throw new Error('Feuille Agences manquante. Cliquez sur "Initialiser les feuilles".');
  var id = getNextId(sheet);
  sheet.appendRow([id, agence.nom, agence.couleur || '#3B82F6']);
  return { success: true, id: id };
}

function updateAgence(agence) {
  requirePermission('configurer_usine');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Agences');
  if (!sheet) throw new Error('Feuille Agences manquante.');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(agence.id)) {
      sheet.getRange(i + 1, 1, 1, 3).setValues([[agence.id, agence.nom, agence.couleur || '#3B82F6']]);
      return { success: true };
    }
  }
  throw new Error('Agence introuvable : ' + agence.id);
}

function deleteAgence(id) {
  requirePermission('configurer_usine');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Agences');
  if (!sheet) throw new Error('Feuille Agences manquante.');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Agence introuvable : ' + id);
}

// ─── Ateliers ───────────────────────────────────────────────

function getAteliers() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Ateliers');
  if (!sheet) return [];
  var ateliers = rowsToObjects(sheet.getDataRange().getValues());

  // Résout l'agence_id par défaut côté serveur (1ère agence du classeur)
  // pour que le client n'ait jamais à muter les données du cache.
  var agencesSheet = ss.getSheetByName('Agences');
  var firstAgenceId = null;
  if (agencesSheet && agencesSheet.getLastRow() > 1) {
    firstAgenceId = agencesSheet.getRange(2, 1).getValue();
  }
  if (firstAgenceId) {
    ateliers.forEach(function(a) {
      if (!a.agence_id && a.agence_id !== 0) a.agence_id = firstAgenceId;
    });
  }
  return ateliers;
}

function addAtelier(atelier) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Ateliers');
  var id = getNextId(sheet);
  sheet.appendRow([
    id,
    atelier.nom,
    atelier.temps_previsionnel_jours || 1,
    atelier.equipe || '1/8',
    atelier.effectif || 1,
    atelier.couleur || '#3B82F6',
    atelier.position_x || 100,
    atelier.position_y || 100,
    atelier.jours_travail || '{"1":"1/8","2":"1/8","3":"1/8","4":"1/8","5":"1/8","6":"","0":""}',
    atelier.agence_id || ''
  ]);
  return { success: true, id: id };
}

function updateAtelier(atelier) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Ateliers');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(atelier.id)) {
      // Préserve agence_id existant si non fourni
      var agenceId = atelier.agence_id !== undefined ? atelier.agence_id : (rows[i][9] || '');
      sheet.getRange(i + 1, 1, 1, 10).setValues([[
        atelier.id,
        atelier.nom,
        atelier.temps_previsionnel_jours,
        atelier.equipe,
        atelier.effectif,
        atelier.couleur,
        atelier.position_x,
        atelier.position_y,
        atelier.jours_travail || '{"1":"1/8","2":"1/8","3":"1/8","4":"1/8","5":"1/8","6":"","0":""}',
        agenceId
      ]]);
      return { success: true };
    }
  }
  throw new Error('Atelier introuvable : ' + atelier.id);
}

function deleteAtelier(id) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Ateliers');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.deleteRow(i + 1);
      // Supprime aussi les liens associés
      deleteLiensByAtelier(id);
      return { success: true };
    }
  }
  throw new Error('Atelier introuvable : ' + id);
}

function updateAtelierPosition(id, x, y) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Ateliers');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.getRange(i + 1, 7, 1, 2).setValues([[x, y]]);
      return { success: true };
    }
  }
  throw new Error('Atelier introuvable : ' + id);
}

// ─── Liens ──────────────────────────────────────────────────

function getLiens() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Liens');
  return rowsToObjects(sheet.getDataRange().getValues());
}

function addLien(lien) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Liens');
  // Évite les doublons
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(lien.atelier_source_id) &&
        parseInt(rows[i][1]) === parseInt(lien.atelier_destination_id)) {
      return { success: false, message: 'Ce lien existe déjà.' };
    }
  }
  sheet.appendRow([
    parseInt(lien.atelier_source_id),
    parseInt(lien.atelier_destination_id),
    parseFloat(lien.temps_transfert_jours) || 0
  ]);
  return { success: true };
}

function deleteLien(sourceId, destId) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Liens');
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (parseInt(rows[i][0]) === parseInt(sourceId) &&
        parseInt(rows[i][1]) === parseInt(destId)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, message: 'Lien introuvable.' };
}

/**
 * Modifie le temps de transfert d'un lien existant.
 */
function updateLienTransfert(sourceId, destId, temps) {
  requirePermission('editer_ateliers');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Liens');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(sourceId) &&
        parseInt(rows[i][1]) === parseInt(destId)) {
      sheet.getRange(i + 1, 3).setValue(parseFloat(temps) || 0);
      return { success: true };
    }
  }
  return { success: false, message: 'Lien introuvable.' };
}

function deleteLiensByAtelier(atelierId) {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Liens');
  var rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (parseInt(rows[i][0]) === parseInt(atelierId) ||
        parseInt(rows[i][1]) === parseInt(atelierId)) {
      sheet.deleteRow(i + 1);
    }
  }
}

// ─── Produits ───────────────────────────────────────────────

function getProduits() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Produits');
  return rowsToObjects(sheet.getDataRange().getValues());
}

function addProduit(produit) {
  requirePermission('editer_produits');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Produits');
  var id = getNextId(sheet);
  sheet.appendRow([
    id,
    produit.numero_serie,
    produit.variante || '',
    produit.date_entree || new Date().toISOString().split('T')[0],
    produit.date_livraison_prevue || '',
    produit.priorite || 'moyenne'
  ]);
  return { success: true, id: id };
}

function updateProduit(produit) {
  requirePermission('editer_produits');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Produits');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(produit.id)) {
      sheet.getRange(i + 1, 1, 1, 6).setValues([[
        produit.id,
        produit.numero_serie,
        produit.variante || '',
        produit.date_entree || '',
        produit.date_livraison_prevue || '',
        produit.priorite || 'moyenne'
      ]]);
      return { success: true };
    }
  }
  throw new Error('Produit introuvable : ' + produit.id);
}

function deleteProduit(id) {
  requirePermission('editer_produits');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Produits');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Produit introuvable : ' + id);
}

// ─── Suivi ──────────────────────────────────────────────────

function getSuivi() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Suivi');
  return rowsToObjects(sheet.getDataRange().getValues());
}

function getSuiviByProduit(produitId) {
  var all = getSuivi();
  return all.filter(function(s) { return parseInt(s.produit_id) === parseInt(produitId); });
}

function addSuivi(suivi) {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Suivi');
  var id = getNextId(sheet);
  sheet.appendRow([
    id,
    suivi.produit_id,
    suivi.atelier_id,
    suivi.date_debut || new Date().toISOString().split('T')[0],
    suivi.date_fin || '',
    suivi.statut || 'planifié',
    suivi.valide_par || '',
    suivi.notes || ''
  ]);
  return { success: true, id: id };
}

/**
 * Met à jour une ligne de suivi existante (date_fin, statut, notes, valide_par).
 */
function updateSuivi(suivi) {
  requirePermission('valider_passages');
  var email = getCurrentUser();
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Suivi');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(suivi.id)) {
      sheet.getRange(i + 1, 1, 1, 8).setValues([[
        suivi.id,
        rows[i][1],  // produit_id inchangé
        rows[i][2],  // atelier_id inchangé
        suivi.date_debut || rows[i][3],
        suivi.date_fin || rows[i][4],
        suivi.statut || rows[i][5],
        suivi.valide_par !== undefined ? suivi.valide_par : (rows[i][6] || email),
        suivi.notes !== undefined ? suivi.notes : rows[i][7]
      ]]);
      return { success: true };
    }
  }
  throw new Error('Suivi introuvable : ' + suivi.id);
}

/**
 * Ajoute manuellement une entrée de suivi (chef de prod peut forcer un statut).
 * Nécessite valider_passages.
 */
function addSuiviManuel(suivi) {
  requirePermission('valider_passages');
  var email = getCurrentUser();
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Suivi');
  var id = getNextId(sheet);
  sheet.appendRow([
    id,
    suivi.produit_id,
    suivi.atelier_id,
    suivi.date_debut || new Date().toISOString().split('T')[0],
    suivi.date_fin || '',
    suivi.statut || 'en_cours',
    suivi.valide_par || email,
    suivi.notes || ''
  ]);
  return { success: true, id: id };
}

/**
 * Valide manuellement le passage avec une date et des notes optionnelles (chef de prod).
 */
function validerPassageManuel(data) {
  requirePermission('valider_passages');
  var email = getCurrentUser();
  var ss = getSpreadsheet();
  var suiviSheet = ss.getSheetByName('Suivi');
  var rows = suiviSheet.getDataRange().getValues();

  var atelierId = null;
  var produitId = null;
  var dateFin = data.date_fin || new Date().toISOString().split('T')[0];

  // Ferme l'opération avec la date choisie et les notes
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(data.suivi_id)) {
      atelierId = parseInt(rows[i][2]);
      produitId = parseInt(rows[i][1]);
      suiviSheet.getRange(i + 1, 5).setValue(dateFin);
      suiviSheet.getRange(i + 1, 6).setValue('terminé');
      suiviSheet.getRange(i + 1, 7).setValue(email);
      if (data.notes) suiviSheet.getRange(i + 1, 8).setValue(data.notes);
      break;
    }
  }

  if (!atelierId || !produitId) {
    throw new Error('Suivi introuvable : ' + data.suivi_id);
  }

  // Ouvre les ateliers suivants si demandé
  if (data.ouvrir_suivants !== false) {
    var liens = getLiens();
    var suivants = liens
      .filter(function(l) { return parseInt(l.atelier_source_id) === atelierId; })
      .map(function(l) { return parseInt(l.atelier_destination_id); });

    suivants.forEach(function(nextAtelierId) {
      addSuivi({
        produit_id: produitId,
        atelier_id: nextAtelierId,
        date_debut: dateFin,
        date_fin: '',
        statut: 'en_cours',
        valide_par: '',
        notes: ''
      });
    });

    return {
      success: true,
      ateliers_ouverts: suivants,
      message: suivants.length > 0
        ? 'Passage validé le ' + dateFin + '. ' + suivants.length + ' opération(s) ouvertes.'
        : 'Passage validé. Produit en fin de flux.'
    };
  }

  return { success: true, message: 'Passage validé le ' + dateFin + '.' };
}

/**
 * Valide le passage d'un produit : ferme l'opération en cours et ouvre les suivantes selon le flux.
 */
function validerPassage(suiviId) {
  requirePermission('valider_passages');
  var email = getCurrentUser();
  var ss = getSpreadsheet();
  var suiviSheet = ss.getSheetByName('Suivi');
  var rows = suiviSheet.getDataRange().getValues();

  var atelierId = null;
  var produitId = null;

  // Ferme l'opération en cours
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(suiviId)) {
      atelierId = parseInt(rows[i][2]);
      produitId = parseInt(rows[i][1]);
      var today = new Date().toISOString().split('T')[0];
      suiviSheet.getRange(i + 1, 5).setValue(today);
      suiviSheet.getRange(i + 1, 6).setValue('terminé');
      suiviSheet.getRange(i + 1, 7).setValue(email);
      break;
    }
  }

  if (!atelierId || !produitId) {
    throw new Error('Suivi introuvable : ' + suiviId);
  }

  // Trouve les ateliers suivants dans le flux
  var liens = getLiens();
  var suivants = liens
    .filter(function(l) { return parseInt(l.atelier_source_id) === atelierId; })
    .map(function(l) { return parseInt(l.atelier_destination_id); });

  // Ouvre une nouvelle opération pour chaque atelier suivant
  var today = new Date().toISOString().split('T')[0];
  suivants.forEach(function(nextAtelierId) {
    addSuivi({
      produit_id: produitId,
      atelier_id: nextAtelierId,
      date_debut: today,
      date_fin: '',
      statut: 'en_cours',
      valide_par: ''
    });
  });

  return {
    success: true,
    ateliers_ouverts: suivants,
    message: suivants.length > 0
      ? 'Passage validé. ' + suivants.length + ' opération(s) ouvertes.'
      : 'Passage validé. Produit en fin de flux.'
  };
}

// ─── Incidents ──────────────────────────────────────────────

function getIncidents() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Incidents');
  return rowsToObjects(sheet.getDataRange().getValues());
}

function addIncident(incident) {
  requirePermission('editer_incidents');
  var email = getCurrentUser();
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Incidents');
  var id = getNextId(sheet);
  sheet.appendRow([
    id,
    incident.date || new Date().toISOString().split('T')[0],
    incident.produit_id,
    incident.atelier_id,
    incident.description,
    incident.impact_jours || 0,
    incident.statut || 'en_cours',
    incident.priorite || 'moyenne',
    email
  ]);
  return { success: true, id: id };
}

function updateIncidentStatut(id, statut) {
  requirePermission('editer_incidents');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Incidents');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.getRange(i + 1, 7).setValue(statut);
      return { success: true };
    }
  }
  throw new Error('Incident introuvable : ' + id);
}

/**
 * Met à jour tous les champs d'un incident (édition complète).
 */
function updateIncident(incident) {
  requirePermission('editer_incidents');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Incidents');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(incident.id)) {
      sheet.getRange(i + 1, 1, 1, 9).setValues([[
        incident.id,
        incident.date || rows[i][1],
        incident.produit_id || rows[i][2],
        incident.atelier_id || rows[i][3],
        incident.description || rows[i][4],
        incident.impact_jours !== undefined ? incident.impact_jours : rows[i][5],
        incident.statut || rows[i][6],
        incident.priorite || rows[i][7],
        rows[i][8]  // cree_par inchangé
      ]]);
      return { success: true };
    }
  }
  throw new Error('Incident introuvable : ' + incident.id);
}

function deleteIncident(id) {
  requirePermission('editer_incidents');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Incidents');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Incident introuvable : ' + id);
}

// ─── Rôles ──────────────────────────────────────────────────

function getRoles() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  return rowsToObjects(sheet.getDataRange().getValues());
}

function addRole(role) {
  requirePermission('gerer_roles');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  var id = getNextId(sheet);
  sheet.appendRow([
    id,
    role.nom,
    JSON.stringify(role.permissions || [])
  ]);
  return { success: true, id: id };
}

function updateRole(role) {
  requirePermission('gerer_roles');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(role.id)) {
      sheet.getRange(i + 1, 1, 1, 3).setValues([[
        role.id,
        role.nom,
        JSON.stringify(role.permissions || [])
      ]]);
      return { success: true };
    }
  }
  throw new Error('Rôle introuvable : ' + role.id);
}

function deleteRole(id) {
  requirePermission('gerer_roles');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (parseInt(rows[i][0]) === parseInt(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Rôle introuvable : ' + id);
}

// ─── Utilisateurs ────────────────────────────────────────────

function getUtilisateurs() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Utilisateurs');
  return rowsToObjects(sheet.getDataRange().getValues());
}

function addUtilisateur(user) {
  requirePermission('gerer_utilisateurs');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Utilisateurs');
  // Vérifie si l'email existe déjà
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === user.email) {
      return updateUtilisateur(user);
    }
  }
  sheet.appendRow([
    user.email,
    user.role_id,
    JSON.stringify(user.ateliers_assignes) || 'tous'
  ]);
  return { success: true };
}

function updateUtilisateur(user) {
  requirePermission('gerer_utilisateurs');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Utilisateurs');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === user.email) {
      sheet.getRange(i + 1, 1, 1, 3).setValues([[
        user.email,
        user.role_id,
        typeof user.ateliers_assignes === 'string'
          ? user.ateliers_assignes
          : JSON.stringify(user.ateliers_assignes)
      ]]);
      return { success: true };
    }
  }
  throw new Error('Utilisateur introuvable : ' + user.email);
}

function deleteUtilisateur(email) {
  requirePermission('gerer_utilisateurs');
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Utilisateurs');
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === email) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Utilisateur introuvable : ' + email);
}

// ─── Export rapport ──────────────────────────────────────────

/**
 * Génère un rapport complet dans un nouveau Google Sheets.
 * Onglets : Résumé · Produits · Suivi · Incidents · Ateliers
 * Retourne l'URL du fichier créé.
 */
function generateReport() {
  requirePermission('voir_dashboard');

  var config    = getConfig();
  var nomUsine  = config.nom_usine || 'FlowFactory';
  var labelSN   = config.label_numero_serie || 'N° Série';
  var tz        = config.timezone || Session.getScriptTimeZone();
  var today     = new Date();
  var todayMs   = today.getTime();
  var dateLabel = Utilities.formatDate(today, tz, "dd/MM/yyyy 'à' HH'h'mm");

  // ── Récupération des données ──────────────────────────────
  var agences   = getAgences();
  var ateliers  = getAteliers();
  var liens     = getLiens();
  var produits  = getProduits();
  var suiviAll  = getSuivi();
  var incidents = getIncidents();

  // Index pour jointures
  var agenceById  = {};
  agences.forEach(function(a)  { agenceById[String(a.id)]  = a; });
  var atelierById = {};
  ateliers.forEach(function(a) { atelierById[String(a.id)] = a; });
  var produitById = {};
  produits.forEach(function(p) { produitById[String(p.id)] = p; });

  // Statut global par produit
  var statutByProduit = {};
  suiviAll.forEach(function(s) {
    var pid = String(s.produit_id);
    if (s.statut === 'en_cours') {
      statutByProduit[pid] = 'en_cours';
    } else if (s.statut === 'terminé' && statutByProduit[pid] !== 'en_cours') {
      statutByProduit[pid] = 'terminé';
    } else if (!statutByProduit[pid]) {
      statutByProduit[pid] = 'planifié';
    }
  });

  // Dernier poste en_cours par produit (le plus récent)
  var posteActuel = {};
  suiviAll.forEach(function(s) {
    if (s.statut !== 'en_cours') return;
    var pid = String(s.produit_id);
    if (!posteActuel[pid] || s.id > posteActuel[pid].id) posteActuel[pid] = s;
  });

  // MSN en cours par atelier
  var enCoursByAtelier = {};
  suiviAll.forEach(function(s) {
    if (s.statut === 'en_cours') {
      var aid = String(s.atelier_id);
      enCoursByAtelier[aid] = (enCoursByAtelier[aid] || 0) + 1;
    }
  });

  // Postes suivants par atelier (via liens)
  var suivantsByAtelier = {};
  liens.forEach(function(l) {
    var src = String(l.atelier_source_id);
    if (!suivantsByAtelier[src]) suivantsByAtelier[src] = [];
    suivantsByAtelier[src].push(String(l.atelier_destination_id));
  });

  // ── KPIs résumé ───────────────────────────────────────────
  var nbEnCours   = 0, nbTermine = 0, nbPlanifie = 0, nbRetard = 0;
  produits.forEach(function(p) {
    var stat = statutByProduit[String(p.id)] || 'planifié';
    if (stat === 'en_cours')   nbEnCours++;
    else if (stat === 'terminé') nbTermine++;
    else nbPlanifie++;
  });
  Object.keys(posteActuel).forEach(function(pid) {
    var s = posteActuel[pid];
    var at = atelierById[String(s.atelier_id)];
    if (!at || !s.date_debut) return;
    var temps = parseFloat(at.temps_previsionnel_jours) || 1;
    var finPrev = new Date(new Date(s.date_debut).getTime() + temps * 86400000);
    if (finPrev < today) nbRetard++;
  });
  var incOuverts   = incidents.filter(function(i) { return i.statut !== 'résolu'; }).length;
  var incCritiques = incidents.filter(function(i) { return i.statut !== 'résolu' && i.priorite === 'critique'; }).length;
  var incHaute     = incidents.filter(function(i) { return i.statut !== 'résolu' && i.priorite === 'haute'; }).length;
  var incResolus   = incidents.filter(function(i) { return i.statut === 'résolu'; }).length;

  // ── Création du Sheets ────────────────────────────────────
  var report = SpreadsheetApp.create(
    nomUsine + ' — Rapport ' + Utilities.formatDate(today, tz, 'dd-MM-yyyy')
  );

  // Couleurs
  var C_DARK   = '#1e293b';
  var C_TITLE  = '#0f172a';
  var C_WHITE  = '#ffffff';
  var C_GRAY   = '#f1f5f9';
  var C_GREEN  = '#dcfce7';
  var C_RED    = '#fee2e2';
  var C_YELLOW = '#fef9c3';
  var C_BLUE   = '#dbeafe';
  var C_ORANGE = '#ffedd5';

  function fmtHeader(range) {
    range.setBackground(C_DARK).setFontColor(C_WHITE).setFontWeight('bold').setFontSize(10);
  }
  function fmtSection(range, color) {
    range.setBackground(color || '#e2e8f0').setFontWeight('bold').setFontSize(10);
  }
  function stripeRow(sheet, row, numCols, isEven) {
    sheet.getRange(row, 1, 1, numCols).setBackground(isEven ? C_GRAY : C_WHITE);
  }

  // ── Onglet 1 : Résumé ─────────────────────────────────────
  var shR = report.getSheets()[0];
  shR.setName('Résumé');
  shR.setColumnWidth(1, 220);
  [2,3,4,5,6].forEach(function(c) { shR.setColumnWidth(c, 120); });

  var rData = [
    [nomUsine + ' — Rapport de production', '', '', '', ''],
    ['Généré le ' + dateLabel + '  ·  ' + produits.length + ' produits  ·  ' + agences.length + ' agence(s)', '', '', '', ''],
    ['', '', '', '', ''],
    ['PRODUCTION', 'En cours', 'Terminés', 'Planifiés', 'En retard'],
    ['', nbEnCours, nbTermine, nbPlanifie, nbRetard],
    ['', '', '', '', ''],
    ['INCIDENTS', 'Ouverts', 'Critiques', 'Haute prior.', 'Résolus'],
    ['', incOuverts, incCritiques, incHaute, incResolus],
    ['', '', '', '', ''],
    ['ATELIERS', 'Total postes', 'Agences', '', ''],
    ['', ateliers.length, agences.length, '', '']
  ];
  shR.getRange(1, 1, rData.length, 5).setValues(rData);
  shR.getRange(1, 1, 1, 5).merge()
    .setBackground(C_TITLE).setFontColor(C_WHITE).setFontWeight('bold').setFontSize(16);
  shR.getRange(2, 1, 1, 5).merge()
    .setBackground('#1e293b').setFontColor('#94a3b8').setFontSize(10);
  fmtSection(shR.getRange(4, 1, 1, 5), '#dbeafe');
  fmtSection(shR.getRange(7, 1, 1, 5), '#fee2e2');
  fmtSection(shR.getRange(10, 1, 1, 5), '#dcfce7');
  shR.getRange(5, 5).setBackground(nbRetard > 0 ? C_RED : C_GREEN).setFontWeight('bold');
  shR.getRange(8, 3).setBackground(incCritiques > 0 ? C_RED : C_WHITE).setFontWeight('bold');
  shR.setFrozenRows(1);

  // ── Onglet 2 : Produits ───────────────────────────────────
  var shP = report.insertSheet('Produits');
  var hP = [labelSN, 'Variante', 'Priorité', 'Date entrée', 'Date liv. prévue', 'Agence', 'Poste actuel', 'Jours au poste', 'Retard (j)', 'Statut'];
  var dP = [hP];

  produits.forEach(function(p) {
    var stat     = statutByProduit[String(p.id)] || 'planifié';
    var sv       = posteActuel[String(p.id)];
    var atNom    = '', agNom = '', joursPoste = '', retardJ = 0;
    if (sv) {
      var at = atelierById[String(sv.atelier_id)];
      atNom  = at ? at.nom : '—';
      var ag = at ? agenceById[String(at.agence_id)] : null;
      agNom  = ag ? ag.nom : '—';
      if (sv.date_debut) {
        var debut = new Date(sv.date_debut);
        joursPoste = Math.round((todayMs - debut.getTime()) / 86400000);
        if (at) {
          var temps  = parseFloat(at.temps_previsionnel_jours) || 1;
          var finPrv = new Date(debut.getTime() + temps * 86400000);
          retardJ = finPrv < today ? Math.round((todayMs - finPrv.getTime()) / 86400000) : 0;
        }
      }
    } else if (stat === 'terminé') {
      atNom = 'Terminé';
    }
    dP.push([p.numero_serie, p.variante || '', p.priorite || '', p.date_entree || '',
             p.date_livraison_prevue || '', agNom, atNom, joursPoste, retardJ, stat]);
  });

  shP.getRange(1, 1, dP.length, hP.length).setValues(dP);
  fmtHeader(shP.getRange(1, 1, 1, hP.length));
  for (var rp = 2; rp <= dP.length; rp++) {
    stripeRow(shP, rp, hP.length, rp % 2 === 0);
    var row = dP[rp - 1];
    if (row[9] === 'terminé')      shP.getRange(rp, 10).setBackground(C_GREEN);
    else if (row[8] > 0)           shP.getRange(rp, 1, 1, hP.length).setBackground(C_RED);
    else if (row[9] === 'en_cours') shP.getRange(rp, 10).setBackground(C_BLUE);
    if (row[2] === 'critique')     shP.getRange(rp, 3).setBackground(C_RED).setFontWeight('bold');
    else if (row[2] === 'haute')   shP.getRange(rp, 3).setBackground(C_ORANGE);
  }
  [130, 90, 80, 90, 110, 160, 150, 80, 75, 80].forEach(function(w, i) { shP.setColumnWidth(i+1, w); });
  shP.setFrozenRows(1);

  // ── Onglet 3 : Suivi ──────────────────────────────────────
  var shS = report.insertSheet('Suivi');
  var hS = [labelSN, 'Variante', 'Agence', 'Poste', 'Date début', 'Date fin', 'Durée réelle (j)', 'Statut', 'Validé par', 'Notes'];
  var dS = [hS];

  suiviAll.forEach(function(s) {
    var p  = produitById[String(s.produit_id)];
    var at = atelierById[String(s.atelier_id)];
    var ag = at ? agenceById[String(at.agence_id)] : null;
    var duree = '';
    if (s.date_debut && s.date_fin) {
      duree = Math.round((new Date(s.date_fin).getTime() - new Date(s.date_debut).getTime()) / 86400000);
    }
    dS.push([
      p ? p.numero_serie : ('ID ' + s.produit_id),
      p ? (p.variante || '') : '',
      ag ? ag.nom : '—',
      at ? at.nom : ('Poste ' + s.atelier_id),
      s.date_debut || '', s.date_fin || '', duree,
      s.statut || '', s.valide_par || '', s.notes || ''
    ]);
  });

  shS.getRange(1, 1, dS.length, hS.length).setValues(dS);
  fmtHeader(shS.getRange(1, 1, 1, hS.length));
  for (var rs = 2; rs <= dS.length; rs++) {
    stripeRow(shS, rs, hS.length, rs % 2 === 0);
    var statS = dS[rs - 1][7];
    if (statS === 'terminé')  shS.getRange(rs, 8).setBackground(C_GREEN);
    else if (statS === 'en_cours') shS.getRange(rs, 8).setBackground(C_BLUE);
  }
  [130, 80, 150, 150, 90, 90, 80, 80, 170, 250].forEach(function(w, i) { shS.setColumnWidth(i+1, w); });
  shS.setFrozenRows(1);

  // ── Onglet 4 : Incidents ──────────────────────────────────
  var shI = report.insertSheet('Incidents');
  var hI = ['Date', labelSN, 'Agence', 'Poste', 'Description', 'Impact (j)', 'Priorité', 'Statut', 'Créé par'];
  var dI = [hI];

  incidents.forEach(function(inc) {
    var p  = produitById[String(inc.produit_id)];
    var at = atelierById[String(inc.atelier_id)];
    var ag = at ? agenceById[String(at.agence_id)] : null;
    dI.push([
      inc.date || '',
      p ? p.numero_serie : ('ID ' + inc.produit_id),
      ag ? ag.nom : '—',
      at ? at.nom : ('Poste ' + inc.atelier_id),
      inc.description || '',
      inc.impact_jours || 0,
      inc.priorite || '',
      inc.statut || '',
      inc.cree_par || ''
    ]);
  });

  shI.getRange(1, 1, dI.length, hI.length).setValues(dI);
  fmtHeader(shI.getRange(1, 1, 1, hI.length));
  for (var ri = 2; ri <= dI.length; ri++) {
    stripeRow(shI, ri, hI.length, ri % 2 === 0);
    var prio = dI[ri - 1][6], stI = dI[ri - 1][7];
    if (stI === 'résolu')         shI.getRange(ri, 8).setBackground(C_GREEN);
    else if (prio === 'critique') shI.getRange(ri, 1, 1, hI.length).setBackground(C_RED);
    else if (prio === 'haute')    shI.getRange(ri, 1, 1, hI.length).setBackground(C_YELLOW);
  }
  [90, 120, 150, 150, 360, 70, 85, 80, 170].forEach(function(w, i) { shI.setColumnWidth(i+1, w); });
  shI.setFrozenRows(1);

  // ── Onglet 5 : Ateliers ───────────────────────────────────
  var shA = report.insertSheet('Ateliers');
  var hA = ['Agence', 'Poste', 'Temps prévu (j)', 'Équipe', 'Effectif', 'MSN en cours', 'Postes suivants'];
  var dA = [hA];

  var atelSorted = ateliers.slice().sort(function(a, b) {
    return String(a.agence_id || '').localeCompare(String(b.agence_id || ''));
  });
  atelSorted.forEach(function(at) {
    var ag  = agenceById[String(at.agence_id)];
    var svts = (suivantsByAtelier[String(at.id)] || [])
      .map(function(id) { return atelierById[id] ? atelierById[id].nom : id; })
      .join(', ');
    dA.push([
      ag ? ag.nom : '—', at.nom,
      at.temps_previsionnel_jours || 0, at.equipe || '', at.effectif || 0,
      enCoursByAtelier[String(at.id)] || 0, svts
    ]);
  });

  shA.getRange(1, 1, dA.length, hA.length).setValues(dA);
  fmtHeader(shA.getRange(1, 1, 1, hA.length));
  for (var ra = 2; ra <= dA.length; ra++) {
    stripeRow(shA, ra, hA.length, ra % 2 === 0);
    if (parseInt(dA[ra - 1][5]) > 0) shA.getRange(ra, 6).setBackground(C_BLUE).setFontWeight('bold');
  }
  [170, 150, 100, 70, 70, 90, 220].forEach(function(w, i) { shA.setColumnWidth(i+1, w); });
  shA.setFrozenRows(1);

  // Supprime la feuille vide par défaut si elle reste (Apps Script en crée parfois une)
  SpreadsheetApp.flush();
  return { success: true, url: report.getUrl() };
}
