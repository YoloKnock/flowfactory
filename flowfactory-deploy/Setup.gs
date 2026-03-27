// ============================================================
// Setup.gs — Initialisation unique de FlowFactory
// À exécuter UNE SEULE FOIS après le premier déploiement
// ============================================================

/**
 * Fonction de configuration initiale.
 * - Crée automatiquement le Google Spreadsheet
 * - Initialise toutes les feuilles avec leurs en-têtes
 * - Charge les données de démonstration
 *
 * Comment l'exécuter :
 * 1. Ouvrir l'éditeur Apps Script (script.google.com)
 * 2. Sélectionner "setup" dans le menu déroulant des fonctions
 * 3. Cliquer "Exécuter"
 * 4. Autoriser les permissions demandées
 */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var existingId = props.getProperty('SPREADSHEET_ID');

  var ss;
  if (existingId) {
    // Réutilise le Spreadsheet existant
    try {
      ss = SpreadsheetApp.openById(existingId);
      Logger.log('Spreadsheet existant réutilisé : ' + ss.getUrl());
    } catch (e) {
      existingId = null;
    }
  }

  if (!existingId) {
    // Crée un nouveau Spreadsheet dans Google Drive
    ss = SpreadsheetApp.create('FlowFactory - Base de données');
    props.setProperty('SPREADSHEET_ID', ss.getId());
    Logger.log('Nouveau Spreadsheet créé : ' + ss.getUrl());
  }

  // Initialise les feuilles avec les en-têtes
  initSheets();
  Logger.log('Feuilles initialisées.');

  // Charge les données de démo
  loadDemoData();
  Logger.log('Données de démonstration chargées.');

  Logger.log('=== Setup terminé ! ===');
  Logger.log('Spreadsheet : ' + ss.getUrl());
  Logger.log('Vous pouvez maintenant utiliser l\'application.');
}

/**
 * Réinitialise SEULEMENT les données (sans recréer le Spreadsheet).
 * Utile pour repartir d'un jeu de données propre.
 */
function resetDemoData() {
  loadDemoData();
  Logger.log('Données de démonstration réinitialisées.');
}
