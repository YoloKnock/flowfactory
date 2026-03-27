// ============================================================
// ExportService.gs — Export CSV des données de production
// Retourne des chaînes CSV téléchargeables côté client
// ============================================================

/**
 * Exporte le suivi de production en CSV (Produit + Atelier + Statut + Dates).
 * options = { date_debut: 'YYYY-MM-DD', date_fin: 'YYYY-MM-DD' }
 */
function exportProduction(options) {
  requirePermission('voir_produits');
  options = options || {};

  var produits = getProduits();
  var suivi    = getSuivi();
  var ateliers = getAteliers();

  var rows = [[
    'MSN', 'Variante', 'Priorité', 'Date entrée', 'Date livraison prévue',
    'Atelier', 'Statut opération', 'Date début', 'Date fin', 'Validé par', 'Notes'
  ]];

  suivi.forEach(function(s) {
    var p = produits.find(function(x) { return parseInt(x.id) === parseInt(s.produit_id); });
    var a = ateliers.find(function(x) { return parseInt(x.id) === parseInt(s.atelier_id); });
    if (!p || !a) return;

    // Filtre par période (sur date_debut de l'opération)
    if (options.date_debut && s.date_debut && s.date_debut < options.date_debut) return;
    if (options.date_fin   && s.date_debut && s.date_debut > options.date_fin)   return;

    rows.push([
      p.numero_serie,
      p.variante              || '',
      p.priorite              || '',
      p.date_entree           || '',
      p.date_livraison_prevue || '',
      a.nom,
      s.statut                || '',
      s.date_debut            || '',
      s.date_fin              || '',
      s.valide_par            || '',
      s.notes                 || ''
    ]);
  });

  return _toCSV(rows);
}

/**
 * Exporte les incidents en CSV.
 * options = { statut: '' | 'en_cours' | 'résolu' }
 */
function exportIncidents(options) {
  requirePermission('voir_incidents');
  options = options || {};

  var incidents = getIncidents();
  var produits  = getProduits();
  var ateliers  = getAteliers();

  var rows = [['ID', 'Date', 'MSN', 'Atelier', 'Description', 'Impact (j)', 'Priorité', 'Statut', 'Créé par']];

  incidents.forEach(function(inc) {
    if (options.statut && inc.statut !== options.statut) return;

    var p = produits.find(function(x) { return parseInt(x.id) === parseInt(inc.produit_id); });
    var a = ateliers.find(function(x) { return parseInt(x.id) === parseInt(inc.atelier_id); });

    rows.push([
      inc.id,
      inc.date              || '',
      p ? p.numero_serie    : inc.produit_id,
      a ? a.nom             : inc.atelier_id,
      inc.description       || '',
      inc.impact_jours      || 0,
      inc.priorite          || '',
      inc.statut            || '',
      inc.cree_par          || ''
    ]);
  });

  return _toCSV(rows);
}

/**
 * Retourne l'URL du Google Spreadsheet lié à l'app.
 */
function getSpreadsheetUrl() {
  return getSpreadsheet().getUrl();
}

/**
 * Convertit un tableau 2D en chaîne CSV (RFC 4180).
 */
function _toCSV(rows) {
  return rows.map(function(row) {
    return row.map(function(cell) {
      var s = String(cell === null || cell === undefined ? '' : cell);
      // Encapsule si virgule, guillemet ou saut de ligne
      if (s.indexOf(',') !== -1 || s.indexOf('"') !== -1 || s.indexOf('\n') !== -1) {
        return '"' + s.replace(/"/g, '""') + '"';
      }
      return s;
    }).join(',');
  }).join('\n');
}
