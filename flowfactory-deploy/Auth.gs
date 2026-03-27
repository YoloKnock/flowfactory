// ============================================================
// Auth.gs — Gestion des rôles et permissions
// Toutes les vérifications d'accès passent par ce fichier
// ============================================================

/**
 * Retourne l'email de l'utilisateur connecté via Google Workspace.
 */
function getCurrentUser() {
  return Session.getActiveUser().getEmail();
}

/**
 * Récupère le rôle complet d'un utilisateur avec ses permissions et ateliers assignés.
 * Si l'email n'est pas dans la table Utilisateurs, lève une erreur ACCESS_DENIED.
 */
function getUserWithRole(email) {
  var ss = getSpreadsheet();

  // Cherche l'utilisateur dans la feuille Utilisateurs
  var usersSheet = ss.getSheetByName('Utilisateurs');
  if (!usersSheet) {
    // La feuille n'existe pas encore — le bootstrap n'a pas encore tourné
    throw new Error('ACCESS_DENIED:' + email);
  }
  var users = usersSheet.getDataRange().getValues();

  var userRow = null;
  for (var i = 1; i < users.length; i++) {
    if (users[i][0] === email) {
      userRow = users[i];
      break;
    }
  }

  // Email non autorisé : accès refusé
  if (!userRow) {
    Logger.log('Accès refusé pour : ' + email);
    throw new Error('ACCESS_DENIED:' + email);
  }

  var roleId = userRow[1];
  var ateliersAssignes = userRow[2];

  // Cherche le rôle correspondant
  var rolesSheet = ss.getSheetByName('Roles');
  if (!rolesSheet) {
    throw new Error('Feuille Roles introuvable. Veuillez lancer initSheets() depuis l\'éditeur Apps Script.');
  }
  var roles = rolesSheet.getDataRange().getValues();

  var roleRow = null;
  for (var j = 1; j < roles.length; j++) {
    if (roles[j][0] === roleId) {
      roleRow = roles[j];
      break;
    }
  }

  if (!roleRow) {
    throw new Error('Rôle introuvable pour l\'email : ' + email);
  }

  var permissions = [];
  try {
    permissions = JSON.parse(roleRow[2]);
  } catch (e) {
    Logger.log('Erreur parsing permissions pour rôle ' + roleId);
  }

  var ateliers = 'tous';
  try {
    ateliers = JSON.parse(ateliersAssignes);
  } catch (e) {
    ateliers = ateliersAssignes || 'tous';
  }

  // Lecture de usines_assignees (colonne 4, optionnelle)
  var usinesAssignees = 'toutes';
  if (userRow.length > 3 && userRow[3] !== '' && userRow[3] !== null && userRow[3] !== undefined) {
    try {
      usinesAssignees = JSON.parse(userRow[3]);
    } catch (e) {
      usinesAssignees = userRow[3] || 'toutes';
    }
  }

  return {
    email: email,
    role_id: roleId,
    role_nom: roleRow[1],
    permissions: permissions,
    ateliers_assignes: ateliers,
    usines_assignees: usinesAssignees,
    is_dev_fallback: false
  };
}

/**
 * Vérifie si un utilisateur a une permission donnée.
 * Utilisé avant chaque action sensible côté serveur.
 */
function hasPermission(email, permission) {
  var userInfo = getUserWithRole(email);
  return userInfo.permissions.indexOf(permission) !== -1;
}

/**
 * Lève une erreur si l'utilisateur n'a pas la permission requise.
 * À appeler en début de chaque fonction CRUD sensible.
 */
function requirePermission(permission) {
  var email = getCurrentUser();
  if (!hasPermission(email, permission)) {
    throw new Error('Permission refusée : ' + permission + ' requis pour ' + email);
  }
}

/**
 * Retourne la liste complète de toutes les permissions disponibles.
 * Utilisé pour le fallback dev et la page de gestion des rôles.
 */
function getAllPermissions() {
  return [
    'voir_dashboard',
    'voir_gantt',
    'voir_ateliers',
    'voir_incidents',
    'voir_produits',
    'editer_ateliers',
    'editer_produits',
    'editer_incidents',
    'valider_passages',
    'configurer_usine',
    'gerer_roles',
    'gerer_utilisateurs'
  ];
}
