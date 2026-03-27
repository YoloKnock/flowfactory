// ============================================================
// Code.gs — Point d'entrée principal de l'application Apps Script
// Sert le SPA et expose getAppConfig() pour le bootstrap initial.
// ============================================================

/**
 * Point d'entrée HTTP — sert la page HTML principale du SPA.
 * Apps Script appelle cette fonction pour chaque requête GET sur la webapp.
 * @param {Object} e — événement HTTP Apps Script
 * @returns {HtmlOutput}
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('FlowFactory')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper pour inclure d'autres fichiers HTML (CSS, JS) dans le template principal.
 * Utilisé dans index.html avec <?= include('css_styles') ?>.
 * @param {string} filename — nom du fichier HTML sans extension
 * @returns {string} contenu brut du fichier
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Retourne toutes les données nécessaires au bootstrap du SPA.
 * Appelée une seule fois au chargement de l'application via google.script.run.
 * Inclut les données de l'utilisateur, la configuration du site, et les référentiels.
 *
 * @returns {{
 *   user: {email: string, role_id: string, role_nom: string, permissions: string[], ecs_assignes: string|string[]},
 *   config: Object,
 *   ecs: Object[],
 *   stations: Object[],
 *   dependances: Object[],
 *   roles: Object[]
 * }}
 */
function getAppConfig() {
  try {
    // Initialisation de l'admin si c'est le premier accès
    var email = getCurrentUser();
    bootstrapAdmin(email);

    // Migrations idempotentes — exécutées une seule fois, résultat mémorisé dans Properties.
    // Changer la clé (ex. 'mig_v2_53') pour forcer une ré-exécution après évolution du schéma.
    var _migProps = PropertiesService.getScriptProperties();
    if (!_migProps.getProperty('mig_v2_52')) {
      _ensureUAPs();
      _ensureUAPOnMSN();
      _ensureMSNCompagnie();
      _migProps.setProperty('mig_v2_52', '1');
    }
    if (!_migProps.getProperty('mig_v2_53')) {
      try {
        _ensureAffectationsSheet();
      } catch (migErr) {
        Logger.log('mig_v2_53 ignorée : ' + migErr.message);
      }
      _migProps.setProperty('mig_v2_53', '1');
    }
    // mig_v2_54 — restaure les permissions Directeur (correctif mig_v2_53 défectueuse)
    if (!_migProps.getProperty('mig_v2_54')) {
      try {
        _ensureDirecteurPermissions();
      } catch (migErr) {
        Logger.log('mig_v2_54 ignorée : ' + migErr.message);
      }
      _migProps.setProperty('mig_v2_54', '1');
    }
    // mig_v2_55 — ajoute les nouvelles permissions (voir_equipe, voir_pilotage, editer_affectations…)
    if (!_migProps.getProperty('mig_v2_55')) {
      try {
        _ensureDirecteurPermissions();
      } catch (migErr) {
        Logger.log('mig_v2_55 ignorée : ' + migErr.message);
      }
      _migProps.setProperty('mig_v2_55', '1');
    }
    // mig_v2_56 — corrige le format CSV → JSON pour les permissions Directeur
    if (!_migProps.getProperty('mig_v2_56')) {
      try {
        _ensureDirecteurPermissions();
      } catch (migErr) {
        Logger.log('mig_v2_56 ignorée : ' + migErr.message);
      }
      _migProps.setProperty('mig_v2_56', '1');
    }

    // Récupération des données utilisateur
    var user = getUserWithRole();

    // Correctif permanent : si le Directeur ne possède pas TOUTES les permissions connues,
    // on les restaure immédiatement (seuil = taille réelle d'ALL_PERMISSIONS).
    if (user && user.role_nom === 'Directeur' &&
        (!user.permissions || user.permissions.length < ALL_PERMISSIONS.length)) {
      user.permissions = ALL_PERMISSIONS.slice();
      try { _ensureDirecteurPermissions(); } catch(e) { Logger.log('repair permissions: ' + e.message); }
    }

    // Récupération de la configuration du site
    var config = getConfig();

    // Récupération des référentiels (ECs, stations, dépendances, rôles)
    // Ces données sont nécessaires pour le rendu initial de toutes les pages
    var uaps = getUAPs();
    var ecs = getECs();
    var stations = getStations();
    var dependances = getDependances();
    var roles = getRoles();

    // Mapping statique EC id → uap_id (fallback si colonne absente du sheet)
    var EC_UAP_FALLBACK = {
      'UE1':'u1','UE2':'u1','UE3':'u1','UE4':'u1','UE5':'u1','UE6':'u1','UE7':'u1',
      'LS':'u2','SB':'u2','FB':'u2'
    };
    // Garantit uap_id sur chaque EC et construit le mapping explicite uap_id → [ec_ids]
    var uapEcsMap = {};
    ecs.forEach(function(ec) {
      if (!ec.uap_id) ec.uap_id = EC_UAP_FALLBACK[String(ec.id)] || '';
      var u = String(ec.uap_id);
      if (u) {
        if (!uapEcsMap[u]) uapEcsMap[u] = [];
        uapEcsMap[u].push(String(ec.id));
      }
    });

    return {
      user: user,
      config: config,
      uaps: uaps,
      ecs: ecs,
      uap_ecs: uapEcsMap,
      stations: stations,
      dependances: dependances,
      roles: roles
    };
  } catch (e) {
    throw new Error('getAppConfig : ' + e.message);
  }
}

/**
 * Retourne en un seul appel toutes les données nécessaires au dashboard.
 * Réduit 4 appels google.script.run à 1, les lectures Sheets sont partagées via cache GAS.
 * @param {string|null} uapId
 * @returns {{kpis, charge, planning, incidents}}
 */
// ─── Migrations v2.53 ─────────────────────────────────────────

/**
 * Crée la feuille Affectations si elle est absente.
 */
function _ensureAffectationsSheet() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Affectations');
  if (!sheet) {
    sheet = ss.insertSheet('Affectations');
    sheet.setFrozenRows(1);
    var headers = SHEET_SCHEMAS['Affectations'];
    var hRange = sheet.getRange(1, 1, 1, headers.length);
    hRange.setValues([headers]);
    hRange.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    Logger.log('_ensureAffectationsSheet: feuille Affectations créée.');
  }
}

/**
 * S'assure que le rôle Directeur possède TOUTES les permissions (ALL_PERMISSIONS).
 * Corrige aussi le cas où une migration précédente aurait écrasé les permissions existantes.
 */
function _ensureDirecteurPermissions() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Roles');
  if (!sheet || sheet.getLastRow() < 2) return;

  var lastRow  = sheet.getLastRow();
  var lastCol  = Math.max(sheet.getLastColumn(), 3);
  var data     = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers  = data[0].map(function(h){ return String(h).trim(); });
  var nomCol   = headers.indexOf('nom');
  var permCol  = headers.indexOf('permissions');

  // Colonnes introuvables → schéma inattendu, on abandonne sans modifier
  if (nomCol < 0 || permCol < 0) {
    Logger.log('_ensureDirecteurPermissions: colonnes nom/permissions introuvables.');
    return;
  }

  for (var i = 1; i < data.length; i++) {
    var nom = String(data[i][nomCol] || '');
    if (nom !== 'Directeur') continue;

    // Toujours écrire l'intégralité des permissions en JSON (format attendu par getUserWithRole)
    sheet.getRange(i + 1, permCol + 1).setValue(JSON.stringify(ALL_PERMISSIONS));
    Logger.log('_ensureDirecteurPermissions: ' + ALL_PERMISSIONS.length + ' permissions écrites (JSON) pour Directeur.');
    break;
  }
}

// ─── Dashboard consolidé ──────────────────────────────────────

function getDashboardData(uapId) {
  try {
    var planArgs = uapId ? { uap_id: uapId } : {};
    return {
      kpis:      getKPIs(uapId || null),
      charge:    getChargeVsCapacite(uapId || null),
      planning:  getPlanning(planArgs),
      incidents: getIncidents(planArgs)
    };
  } catch(e) {
    throw new Error('getDashboardData : ' + e.message);
  }
}
