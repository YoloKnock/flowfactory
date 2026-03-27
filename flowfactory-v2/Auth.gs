// ============================================================
// Auth.gs — Authentification et gestion des permissions
// Toutes les vérifications de droits passent par ce fichier.
// ============================================================

// ─── Cache runtime du Spreadsheet ────────────────────────────────────────────
// Évite de relire PropertiesService + SpreadsheetApp.openById() à chaque appel.
// La variable persiste pendant toute la durée de vie du runtime GAS (~30 min).
var _ssCache = null;

/**
 * Retourne le Spreadsheet de l'app.
 * Utilise l'ID stocké dans les propriétés du script.
 * Si aucun ID n'est enregistré, crée automatiquement un nouveau Spreadsheet.
 * @returns {Spreadsheet}
 */
function getSpreadsheet() {
  if (_ssCache) {
    try { _ssCache.getId(); return _ssCache; } catch(e) { _ssCache = null; }
  }
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    try {
      _ssCache = SpreadsheetApp.openById(id);
      return _ssCache;
    } catch (e) {
      Logger.log('Spreadsheet introuvable (id=' + id + '), recréation.');
      props.deleteProperty('SPREADSHEET_ID');
      _ssCache = null;
    }
  }
  _ssCache = SpreadsheetApp.create('FlowFactory v2 — Données');
  props.setProperty('SPREADSHEET_ID', _ssCache.getId());
  Logger.log('Nouveau Spreadsheet créé : ' + _ssCache.getUrl());
  return _ssCache;
}

/**
 * Retourne l'adresse email de l'utilisateur courant.
 * @returns {string}
 */
function getCurrentUser() {
  var email = Session.getActiveUser().getEmail();
  if (!email) {
    throw new Error('Impossible de récupérer l\'email de l\'utilisateur. Vérifiez les autorisations du script.');
  }
  return email;
}

/**
 * Retourne les informations complètes de l'utilisateur courant :
 * email, role_id, nom du rôle, liste de permissions, ecs_assignes.
 * @returns {{email: string, role_id: string, role_nom: string, permissions: string[], ecs_assignes: string|string[]}}
 */
function getUserWithRole() {
  try {
    var email = getCurrentUser();
    var ss = getSpreadsheet();

    // Lecture de la feuille Utilisateurs
    var usersSheet = ss.getSheetByName('Utilisateurs');
    var users = rowsToObjects(usersSheet);
    var userRow = users.find(function(u) {
      return u.email && u.email.toLowerCase() === email.toLowerCase();
    });

    if (!userRow) {
      // L'utilisateur n'est pas dans la liste — accès minimal
      return {
        email: email,
        role_id: null,
        role_nom: null,
        permissions: [],
        ecs_assignes: []
      };
    }

    // Lecture de la feuille Roles
    var rolesSheet = ss.getSheetByName('Roles');
    var roles = rowsToObjects(rolesSheet);
    var role = roles.find(function(r) { return r.id === userRow.role_id; });

    var permissions = [];
    var roleNom = null;
    if (role) {
      roleNom = role.nom;
      try {
        permissions = JSON.parse(role.permissions || '[]');
      } catch (e) {
        permissions = [];
      }
    }

    // Parsing des ECs assignés (JSON array ou chaîne "tous")
    var ecsAssignes;
    try {
      ecsAssignes = userRow.ecs_assignes === 'tous'
        ? 'tous'
        : JSON.parse(userRow.ecs_assignes || '[]');
    } catch (e) {
      ecsAssignes = [];
    }

    return {
      email: email,
      role_id: userRow.role_id || null,
      role_nom: roleNom,
      permissions: permissions,
      ecs_assignes: ecsAssignes
    };
  } catch (e) {
    throw new Error('getUserWithRole : ' + e.message);
  }
}

/**
 * Vérifie si l'utilisateur courant possède la permission donnée.
 * @param {string} perm — identifiant de la permission
 * @returns {boolean}
 */
function hasPermission(perm) {
  try {
    var user = getUserWithRole();
    return Array.isArray(user.permissions) && user.permissions.indexOf(perm) !== -1;
  } catch (e) {
    return false;
  }
}

/**
 * Lève une exception si l'utilisateur courant ne possède pas la permission.
 * À appeler en tête de chaque fonction CRUD sensible.
 * @param {string} perm — identifiant de la permission requise
 * @throws {Error} si permission refusée
 */
function requirePermission(perm) {
  if (!hasPermission(perm)) {
    throw new Error('Permission refusée : ' + perm + '. Vous n\'avez pas les droits nécessaires pour cette action.');
  }
}

/**
 * Ajoute l'email donné comme Directeur si la feuille Utilisateurs est vide.
 * Utilisé au démarrage de l'application pour garantir un accès initial.
 * @param {string} email
 */
function bootstrapAdmin(email) {
  if (!email) return;

  try {
    var ss = getSpreadsheet();
    var usersSheet = ss.getSheetByName('Utilisateurs');
    if (!usersSheet) return;

    var users = rowsToObjects(usersSheet);

    // Si des utilisateurs existent déjà, on ne touche à rien
    if (users.length > 0) return;

    // Récupération de l'id du rôle Directeur
    var rolesSheet = ss.getSheetByName('Roles');
    var roles = rowsToObjects(rolesSheet);
    var directeurRole = roles.find(function(r) { return r.nom === 'Directeur'; });

    if (!directeurRole) {
      // Sécurité : le rôle n'existe pas encore, on ne peut pas ajouter l'utilisateur
      Logger.log('bootstrapAdmin : rôle Directeur introuvable, impossible d\'ajouter l\'admin.');
      return;
    }

    usersSheet.appendRow([email, directeurRole.id, 'tous']);
    Logger.log('Administrateur initial créé : ' + email);
  } catch (e) {
    // Ne pas faire échouer le chargement de l'app si le bootstrap échoue
    Logger.log('bootstrapAdmin erreur : ' + e.message);
  }
}

// ============================================================
// Utilitaire partagé — conversion lignes Sheets → objets JS
// Placé ici car utilisé par Auth.gs en premier dans l'ordre de chargement.
// Disponible globalement pour tous les autres fichiers .gs.
// ============================================================

/**
 * Convertit les données brutes d'une feuille (getValues()) en tableau d'objets JS.
 * La première ligne est utilisée comme clés.
 * Les cellules vides en fin de ligne sont ignorées.
 * Les dates Google Sheets sont converties en chaîne ISO.
 * @param {Sheet} sheet — feuille Google Sheets
 * @returns {Object[]}
 */
function rowsToObjects(sheet) {
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = data[0].map(function(h) { return String(h).trim(); });

  var results = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    // Ignorer les lignes entièrement vides
    if (row.every(function(cell) { return cell === '' || cell === null || cell === undefined; })) {
      continue;
    }
    var obj = {};
    headers.forEach(function(header, idx) {
      var val = row[idx];
      // Conversion des dates Sheets en ISO string (timezone du script pour éviter le décalage UTC)
      if (val instanceof Date) {
        // Les cellules de date vides renvoient l'époque Sheets (serial 0 = 1899-12-30)
        if (val.getFullYear() < 2000) {
          obj[header] = '';
        } else {
          obj[header] = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        }
      } else {
        obj[header] = (val === null || val === undefined) ? '' : val;
      }
    });
    results.push(obj);
  }
  return results;
}

/**
 * Trouve la ligne (numéro 1-based) d'une valeur dans une colonne donnée d'une feuille.
 * Retourne -1 si non trouvé.
 * @param {Sheet} sheet
 * @param {number} colIndex — index de colonne 0-based
 * @param {*} value — valeur à chercher
 * @returns {number}
 */
function findRowIndex(sheet, colIndex, value) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  var data = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][colIndex]) === String(value)) {
      return i + 1; // numéro de ligne 1-based
    }
  }
  return -1;
}

/**
 * Génère un identifiant unique basé sur timestamp + aléatoire.
 * Déclarée ici pour être accessible à tous les fichiers .gs.
 * @returns {string}
 */
function generateId() {
  return Date.now().toString(36) + Math.random().toString(36).substr(2, 5);
}

// ─── Cache GAS (CacheService) — lectures fréquentes ─────────────────────────
// TTL par feuille (secondes). Données transactionnelles : 2 min. Référentiels : 10 min.
var _GS_TTL = {
  Planning: 120, MSN: 120, Incidents: 120, TS: 120,
  Stations: 600, ECs: 600, Config: 600, ETP: 300, UAPs: 600
};

/** Lit une entrée du cache script. Retourne null si absente ou expirée. */
function _cacheGet(key) {
  try { var v = CacheService.getScriptCache().get(key); return v ? JSON.parse(v) : null; }
  catch(e) { return null; }
}

/** Écrit une entrée dans le cache script (ignore si > 90 KB). */
function _cachePut(key, data, ttl) {
  try {
    var s = JSON.stringify(data);
    if (s.length < 90000) CacheService.getScriptCache().put(key, s, ttl || 120);
  } catch(e) {}
}

/** Supprime des entrées du cache script. */
function _cacheRemove(keys) {
  try { CacheService.getScriptCache().removeAll(keys); } catch(e) {}
}

/**
 * Lit une feuille entière avec mise en cache GAS.
 * Retourne le tableau d'objets depuis le cache si disponible, sinon lit Sheets et met en cache.
 * @param {string} name — nom exact de la feuille
 * @returns {Object[]}
 */
function _getRawSheet(name) {
  var key = 'raw_' + name;
  var hit = _cacheGet(key);
  if (hit) return hit;
  var sheet = getSpreadsheet().getSheetByName(name);
  var data  = rowsToObjects(sheet);
  _cachePut(key, data, _GS_TTL[name] || 120);
  return data;
}

/**
 * Convertit une valeur en chaîne de date ISO (YYYY-MM-DD) ou chaîne vide.
 * @param {*} val
 * @returns {string}
 */
function toISODate(val) {
  if (!val || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  // Déjà une chaîne — on la retourne telle quelle (les 10 premiers chars = YYYY-MM-DD)
  return String(val).substring(0, 10);
}
