// ============================================================
// Code.gs — Point d'entrée de FlowFactory
// Gère le routing HTTP et l'assemblage des fichiers HTML
// ============================================================

/**
 * Fonction principale appelée à chaque requête HTTP GET.
 * Sert l'app en mode IFRAME pour permettre l'exécution JS moderne.
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('FlowFactory')
    .setSandboxMode(HtmlService.SandboxMode.IFRAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Inclut le contenu d'un fichier HTML dans un template.
 * Utilisé dans les templates avec <?!= include('nom') ?>
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Retourne la configuration initiale de l'app pour le client.
 * Appelé au démarrage pour connaître l'utilisateur et ses droits.
 * Retourne { error: 'ACCESS_DENIED' } si l'email n'est pas autorisé.
 */
function getAppConfig() {
  var email = '';
  try {
    email = getCurrentUser();

    // Premier démarrage : aucune feuille Config → on initialise tout
    var ss = getSpreadsheet();
    if (!ss.getSheetByName('Config')) {
      Logger.log('Premier démarrage — initialisation des feuilles...');
      initSheets();
      loadDemoData();
      // Le déployeur devient automatiquement Directeur
      bootstrapAdmin(email);
      Logger.log('Admin bootstrap : ' + email);
    }

    // Migration multi-agences (si Usines n'existe pas encore)
    if (!ss.getSheetByName('Usines')) {
      migrateForUsines();
    }

    var userInfo = getUserWithRole(email);
    var config = getConfig();

    // Charge les agences accessibles à l'utilisateur
    var allUsines = getUsines();
    var usinesAssignees = userInfo.usines_assignees;
    var usines;
    if (!usinesAssignees || usinesAssignees === 'toutes') {
      usines = allUsines;
    } else {
      var ids = Array.isArray(usinesAssignees) ? usinesAssignees
                : (typeof usinesAssignees === 'string' ? JSON.parse(usinesAssignees) : []);
      usines = allUsines.filter(function(u) {
        return ids.indexOf(parseInt(u.id)) !== -1 || ids.indexOf(String(u.id)) !== -1;
      });
    }

    return {
      user: userInfo,
      config: config,
      usines: usines,
      timestamp: new Date().toISOString()
    };
  } catch (e) {
    // Accès refusé : on retourne un objet d'erreur propre (pas de crash)
    if (e.message && e.message.indexOf('ACCESS_DENIED') === 0) {
      var deniedEmail = e.message.split(':')[1] || email;
      // Si c'est le déployeur lui-même qui est bloqué (ex. après réinitialisation),
      // on le ré-inscrit automatiquement en tant qu'admin et on recharge
      try {
        if (deniedEmail && deniedEmail === Session.getEffectiveUser().getEmail()) {
          Logger.log('Auto-recovery admin : ' + deniedEmail);
          bootstrapAdmin(deniedEmail);
          var userInfo = getUserWithRole(deniedEmail);
          var config = getConfig();
          return { user: userInfo, config: config, timestamp: new Date().toISOString() };
        }
      } catch (e2) {
        Logger.log('Auto-recovery échoué : ' + e2.message);
      }
      Logger.log('Accès refusé pour : ' + deniedEmail);
      return { error: 'ACCESS_DENIED', email: deniedEmail };
    }
    Logger.log('Erreur getAppConfig: ' + e.message);
    throw new Error('Impossible de charger la configuration : ' + e.message);
  }
}
