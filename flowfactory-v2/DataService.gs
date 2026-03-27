// ============================================================
// DataService.gs — CRUD complet pour toutes les feuilles Sheets
// Chaque fonction de modification vérifie les permissions côté serveur.
// Toutes les lectures utilisent getValues() en batch (jamais cellule par cellule).
// ============================================================

// ─────────────────────────────────────────────
// CONFIG
// ─────────────────────────────────────────────

/**
 * Retourne la configuration du site sous forme d'objet clé/valeur.
 * @returns {Object}
 */
function getConfig() {
  try {
    var rows = _getRawSheet('Config');
    var config = {};
    rows.forEach(function(row) { if (row.cle) config[row.cle] = row.valeur; });
    return config;
  } catch (e) {
    throw new Error('getConfig : ' + e.message);
  }
}

/**
 * Sauvegarde un objet de configuration (upsert sur chaque clé).
 * @param {Object} configObj — objet {cle: valeur, ...}
 * @returns {{success: boolean}}
 */
function saveConfig(configObj) {
  try {
    requirePermission('configurer_site');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Config');
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();

    // Lecture de l'état actuel
    var existing = {};
    var rowMap = {}; // clé → numéro de ligne 1-based
    if (lastRow >= 2) {
      var data = sheet.getRange(1, 1, lastRow, 2).getValues();
      for (var i = 1; i < data.length; i++) {
        var k = String(data[i][0]).trim();
        if (k) {
          existing[k] = data[i][1];
          rowMap[k] = i + 1;
        }
      }
    }

    // Mise à jour ou insertion de chaque clé
    Object.keys(configObj).forEach(function(key) {
      if (rowMap[key]) {
        sheet.getRange(rowMap[key], 2).setValue(configObj[key]);
      } else {
        sheet.appendRow([key, configObj[key]]);
      }
    });

    _cacheRemove(['raw_Config']);
    return { success: true };
  } catch (e) {
    throw new Error('saveConfig : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// ECs (Équipes / Centres)
// ─────────────────────────────────────────────

/**
 * Retourne la liste de tous les ECs.
 * @returns {Object[]}
 */
function getECs() {
  try {
    var ss = getSpreadsheet();
    return rowsToObjects(ss.getSheetByName('ECs'));
  } catch (e) {
    throw new Error('getECs : ' + e.message);
  }
}

/**
 * Crée ou met à jour un EC.
 * @param {{id?: string, nom: string, couleur: string, ordre: number}} data
 * @returns {{success: boolean, id: string}}
 */
function saveEC(data) {
  try {
    requirePermission('editer_stations');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('ECs');

    if (data.id) {
      // Mise à jour
      var rowNum = findRowIndex(sheet, 0, data.id);
      if (rowNum === -1) throw new Error('EC introuvable : ' + data.id);
      sheet.getRange(rowNum, 1, 1, 5).setValues([[
        data.id,
        data.nom || '',
        data.couleur || '',
        data.ordre !== undefined ? data.ordre : '',
        data.uap_id || ''
      ]]);
      return { success: true, id: data.id };
    } else {
      // Création
      var newId = generateId();
      sheet.appendRow([newId, data.nom || '', data.couleur || '', data.ordre !== undefined ? data.ordre : '', data.uap_id || '']);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveEC : ' + e.message);
  }
}

/**
 * Supprime un EC par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteEC(id) {
  try {
    requirePermission('editer_stations');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('ECs');
    var rowNum = findRowIndex(sheet, 0, id);
    if (rowNum === -1) throw new Error('EC introuvable : ' + id);
    sheet.deleteRow(rowNum);
    _cacheRemove(['raw_ECs']);
    return { success: true };
  } catch (e) {
    throw new Error('deleteEC : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// UAPs (Unités Autonomes de Production)
// ─────────────────────────────────────────────

/**
 * Retourne la liste de tous les UAPs.
 * @returns {Object[]}
 */
function getUAPs() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('UAPs');
    if (!sheet) return [];
    return rowsToObjects(sheet);
  } catch (e) {
    throw new Error('getUAPs : ' + e.message);
  }
}

/**
 * Crée ou met à jour un UAP.
 * @param {{id?: string, nom: string, ordre: number}} data
 * @returns {{success: boolean, id: string}}
 */
function saveUAP(data) {
  try {
    requirePermission('configurer_site');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('UAPs');
    if (data.id) {
      var rowNum = findRowIndex(sheet, 0, data.id);
      if (rowNum === -1) throw new Error('UAP introuvable : ' + data.id);
      sheet.getRange(rowNum, 1, 1, 3).setValues([[data.id, data.nom || '', data.ordre !== undefined ? data.ordre : '']]);
      return { success: true, id: data.id };
    } else {
      var newId = generateId();
      sheet.appendRow([newId, data.nom || '', data.ordre !== undefined ? data.ordre : '']);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveUAP : ' + e.message);
  }
}

/**
 * Supprime un UAP par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteUAP(id) {
  try {
    requirePermission('configurer_site');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('UAPs');
    var rowNum = findRowIndex(sheet, 0, id);
    if (rowNum === -1) throw new Error('UAP introuvable : ' + id);
    sheet.deleteRow(rowNum);
    return { success: true };
  } catch (e) {
    throw new Error('deleteUAP : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// STATIONS
// ─────────────────────────────────────────────

/**
 * Sauvegarde la position libre d'une station sur le canvas flux.
 * Stocké dans PropertiesService (pas dans Sheets) pour éviter les migrations de schéma.
 */
function saveStationPosition(data) {
  try {
    requirePermission('editer_stations');
    PropertiesService.getScriptProperties().setProperty(
      'spos_' + String(data.id),
      JSON.stringify({ x: data.pos_x, y: data.pos_y })
    );
    return { success: true };
  } catch (e) {
    throw new Error('saveStationPosition : ' + e.message);
  }
}

/**
 * Efface les positions sauvegardées pour toutes les stations d'un EC.
 */
function resetStationPositions(data) {
  try {
    requirePermission('editer_stations');
    var ecId = String(data.ec_id);
    var ss   = getSpreadsheet();
    var stations = rowsToObjects(ss.getSheetByName('Stations'))
      .filter(function(s){ return String(s.ec_id) === ecId; })
      .map(function(s){ return String(s.id); });
    var props = PropertiesService.getScriptProperties();
    stations.forEach(function(sid){ props.deleteProperty('spos_' + sid); });
    return { success: true };
  } catch (e) {
    throw new Error('resetStationPositions : ' + e.message);
  }
}

/**
 * Retourne toutes les positions sauvegardées des stations.
 * @returns {Object} — { stationId: {x, y}, ... }
 */
function getStationPositions() {
  try {
    var all = PropertiesService.getScriptProperties().getProperties();
    var result = {};
    Object.keys(all).forEach(function(k) {
      if (k.indexOf('spos_') === 0) {
        try { result[k.substring(5)] = JSON.parse(all[k]); } catch(e) {}
      }
    });
    return result;
  } catch (e) {
    throw new Error('getStationPositions : ' + e.message);
  }
}

/**
 * Retourne la liste de toutes les stations.
 * @returns {Object[]}
 */
function getStations() {
  try {
    var ss       = getSpreadsheet();
    var stations = rowsToObjects(ss.getSheetByName('Stations'));
    // Normaliser mode_fonctionnement si Sheets a sérialisé la cellule comme date ISO
    stations.forEach(function (st) {
      var mode = String(st.mode_fonctionnement || '');
      if (/^\d{4}-\d{2}-\d{2}/.test(mode)) {
        st.mode_fonctionnement = '1/8';
      }
    });
    return stations;
  } catch (e) {
    throw new Error('getStations : ' + e.message);
  }
}

/**
 * Crée ou met à jour une station.
 * @param {Object} data
 * @returns {{success: boolean, id: string}}
 */
function saveStation(data) {
  try {
    requirePermission('editer_stations');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Stations');

    var row = [
      data.id || '',
      data.ec_id || '',
      data.nb_batis !== undefined ? data.nb_batis : '',
      data.mode_fonctionnement || '',
      data.nb_pers_max_bati_quart !== undefined ? data.nb_pers_max_bati_quart : '',
      data.temps_effectif_quart_h !== undefined ? data.temps_effectif_quart_h : '',
      data.temps_cycle_h !== undefined ? data.temps_cycle_h : '',
      data.couleur || '',
      data.actif !== undefined ? data.actif : true,
      data.jours_travail || 'lun,mar,mer,jeu,ven'
    ];

    if (data.id) {
      var rowNum = findRowIndex(sheet, 0, data.id);
      if (rowNum === -1) throw new Error('Station introuvable : ' + data.id);
      sheet.getRange(rowNum, 1, 1, 10).setValues([row]);
      _cacheRemove(['raw_Stations']);
      return { success: true, id: data.id };
    } else {
      var newId = generateId();
      row[0] = newId;
      sheet.appendRow(row);
      _cacheRemove(['raw_Stations']);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveStation : ' + e.message);
  }
}

/**
 * Supprime une station par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteStation(id) {
  try {
    requirePermission('editer_stations');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Stations');
    var rowNum = findRowIndex(sheet, 0, id);
    if (rowNum === -1) throw new Error('Station introuvable : ' + id);
    sheet.deleteRow(rowNum);
    _cacheRemove(['raw_Stations']);
    return { success: true };
  } catch (e) {
    throw new Error('deleteStation : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// DÉPENDANCES
// ─────────────────────────────────────────────

/**
 * Retourne toutes les dépendances entre stations.
 * @returns {{station_id: string, station_precedente_id: string}[]}
 */
function getDependances() {
  try {
    var ss = getSpreadsheet();
    return rowsToObjects(ss.getSheetByName('Dependances'));
  } catch (e) {
    throw new Error('getDependances : ' + e.message);
  }
}

/**
 * Ajoute une dépendance (station_id dépend de station_precedente_id).
 * @param {string} stationId
 * @param {string} precId
 * @returns {{success: boolean}}
 */
function saveDependance(stationIdOrObj, precId) {
  try {
    requirePermission('editer_stations');
    // Accepte un objet {station_id, station_precedente_id} ou deux args séparés
    var stationId = stationIdOrObj;
    if (stationIdOrObj && typeof stationIdOrObj === 'object') {
      stationId = stationIdOrObj.station_id;
      precId    = stationIdOrObj.station_precedente_id;
    }
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Dependances');

    var existing = rowsToObjects(sheet);
    var alreadyExists = existing.some(function(d) {
      return String(d.station_id) === String(stationId) &&
             String(d.station_precedente_id) === String(precId);
    });
    if (alreadyExists) return { success: true };

    sheet.appendRow([stationId, precId]);
    return { success: true };
  } catch (e) {
    throw new Error('saveDependance : ' + e.message);
  }
}

/**
 * Supprime une dépendance spécifique.
 * @param {string} stationId
 * @param {string} precId
 * @returns {{success: boolean}}
 */
function deleteDependance(stationIdOrObj, precId) {
  try {
    requirePermission('editer_stations');
    var stationId = stationIdOrObj;
    if (stationIdOrObj && typeof stationIdOrObj === 'object') {
      stationId = stationIdOrObj.station_id;
      precId    = stationIdOrObj.station_precedente_id;
    }
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Dependances');
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true };

    var data = sheet.getRange(1, 1, lastRow, 2).getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]) === String(stationId) && String(data[i][1]) === String(precId)) {
        sheet.deleteRow(i + 1);
      }
    }
    return { success: true };
  } catch (e) {
    throw new Error('deleteDependance : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// MSN
// ─────────────────────────────────────────────

/**
 * Retourne la liste des MSN avec avancement calculé et indicateur de retard.
 * @param {string|null} uapId — si fourni, restreint aux MSNs de cet UAP
 * @returns {Object[]}
 */
function getMSNList(uapId) {
  try {
    var msns         = _getRawSheet('MSN').slice();
    var planningLines = _getRawSheet('Planning');
    var today = new Date();
    today.setHours(0, 0, 0, 0);

    // Filtre UAP : garder seulement les MSNs de cet UAP
    if (uapId) {
      msns = msns.filter(function(m) { return String(m.uap_id) === String(uapId); });
    }

    // Index planning par MSN
    var planByMsn = {};
    planningLines.forEach(function(l) {
      var id = String(l.msn_id);
      if (!planByMsn[id]) planByMsn[id] = [];
      planByMsn[id].push(l);
    });

    return msns.map(function(msn) {
      var msnLines = planByMsn[String(msn.id)] || [];
      var total = msnLines.length;
      var termines = msnLines.filter(function(p) { return p.statut === 'terminé'; }).length;
      var avancement = total > 0 ? Math.round((termines / total) * 100) : 0;
      var en_retard = msnLines.some(function(p) {
        if (p.statut === 'terminé' && p.date_fin_reelle && p.date_fin_ppr) {
          return new Date(p.date_fin_reelle) > new Date(p.date_fin_ppr);
        }
        if (p.statut === 'en_cours' && p.date_fin_ppr) {
          return new Date(p.date_fin_ppr) < today;
        }
        return false;
      });
      return Object.assign({}, msn, { avancement_pct: avancement, en_retard: en_retard });
    });
  } catch (e) {
    throw new Error('getMSNList : ' + e.message);
  }
}

/**
 * Crée ou met à jour un MSN.
 * @param {Object} data
 * @returns {{success: boolean, id: string}}
 */
function saveMSN(data) {
  try {
    requirePermission('editer_planning');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('MSN');

    var row = [
      data.id || '',
      data.date_entree || '',
      data.date_sortie_finition_prev || '',
      data.date_livraison_prev || '',
      data.priorite || '',
      data.statut || 'en_cours',
      data.commentaire || '',
      data.uap_id || '',
      data.compagnie || ''
    ];

    if (data.id) {
      var rowNum = findRowIndex(sheet, 0, data.id);
      if (rowNum === -1) {
        // Nouvel MSN avec identifiant personnalisé
        sheet.appendRow(row);
        return { success: true, id: data.id };
      }
      sheet.getRange(rowNum, 1, 1, row.length).setValues([row]);
      _cacheRemove(['raw_MSN', 'raw_Planning']);
      return { success: true, id: data.id };
    } else {
      var newId = generateId();
      row[0] = newId;
      sheet.appendRow(row);
      _cacheRemove(['raw_MSN', 'raw_Planning']);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveMSN : ' + e.message);
  }
}

/**
 * Supprime un MSN par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteMSN(id) {
  try {
    requirePermission('editer_planning');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('MSN');
    var rowNum = findRowIndex(sheet, 0, id);
    if (rowNum === -1) throw new Error('MSN introuvable : ' + id);
    sheet.deleteRow(rowNum);
    _cacheRemove(['raw_MSN', 'raw_Planning']);
    return { success: true };
  } catch (e) {
    throw new Error('deleteMSN : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// PLANNING
// ─────────────────────────────────────────────

/**
 * Retourne les lignes de planning, filtrées selon les critères fournis.
 * @param {{msn_id?: string, station_id?: string, ec_id?: string, statut?: string}} filters
 * @returns {Object[]}
 */
function getPlanning(filters) {
  try {
    filters = filters || {};
    // Lectures via cache GAS — chaque feuille est relue au plus une fois par TTL
    var lines = _getRawSheet('Planning').slice();

    if (filters.msn_id) {
      lines = lines.filter(function(l) { return String(l.msn_id) === String(filters.msn_id); });
    }
    if (filters.station_id) {
      lines = lines.filter(function(l) { return String(l.station_id) === String(filters.station_id); });
    }
    if (filters.statut) {
      lines = lines.filter(function(l) { return l.statut === filters.statut; });
    }
    if (filters.ec_id) {
      var stations = _getRawSheet('Stations');
      var stationIdsForEc = stations
        .filter(function(s) { return String(s.ec_id) === String(filters.ec_id); })
        .map(function(s) { return String(s.id); });
      lines = lines.filter(function(l) { return stationIdsForEc.indexOf(String(l.station_id)) !== -1; });
    }
    if (filters.station_ids && filters.station_ids.length) {
      var stSet = {};
      filters.station_ids.forEach(function(id) { stSet[String(id)] = true; });
      lines = lines.filter(function(l) { return stSet[String(l.station_id)]; });
    }
    if (filters.uap_id) {
      var msns = _getRawSheet('MSN');
      var msnUapMap = {};
      msns.forEach(function(m) { msnUapMap[String(m.id)] = String(m.uap_id || ''); });
      lines = lines.filter(function(l) { return msnUapMap[String(l.msn_id)] === String(filters.uap_id); });
    }

    // Enrichissement incidents actifs → impact_h_incidents
    var allIncidents = _getRawSheet('Incidents');
    var incIndex = {};
    allIncidents.forEach(function(inc) {
      if (inc.statut !== 'ouvert' && inc.statut !== 'en_cours') return;
      var h = parseFloat(inc.impact_h) || 0;
      if (!h) return;
      var key = String(inc.msn_id) + '|' + String(inc.station_id);
      incIndex[key] = (incIndex[key] || 0) + h;
    });

    // Enrichissement TS actifs → impact_h_ts
    var allTS = _getRawSheet('TS');
    var tsIndex = {};
    allTS.forEach(function(t) {
      if (t.statut === 'termine') return;
      var h = parseFloat(t.impact_h) || 0;
      if (!h) return;
      var key = String(t.msn_id) + '|' + String(t.station_id);
      tsIndex[key] = (tsIndex[key] || 0) + h;
    });

    lines = lines.map(function(l) {
      var key = String(l.msn_id) + '|' + String(l.station_id);
      l.impact_h_incidents = incIndex[key] || 0;
      l.impact_h_ts        = tsIndex[key]  || 0;
      return l;
    });

    return lines;
  } catch (e) {
    throw new Error('getPlanning : ' + e.message);
  }
}

/**
 * Insère une nouvelle ligne de planning.
 * @param {Object} data
 * @returns {{success: boolean, id: string}}
 */
function savePlanningLine(data) {
  try {
    requirePermission('editer_planning');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Planning');
    var newId = generateId();

    var row = [
      newId,
      data.msn_id || '',
      data.station_id || '',
      data.date_debut_prev || '',
      data.date_fin_prev || '',
      data.date_debut_reelle || '',
      data.date_fin_reelle || '',
      data.statut || 'planifié',
      data.valide_par || '',
      data.notes || ''
    ];
    sheet.appendRow(row);
    _cacheRemove(['raw_Planning']);
    return { success: true, id: newId };
  } catch (e) {
    throw new Error('savePlanningLine : ' + e.message);
  }
}

/**
 * Met à jour une ligne de planning existante (identifiée par data.id).
 * @param {Object} data
 * @returns {{success: boolean}}
 */
function updatePlanningLine(data) {
  try {
    requirePermission('editer_planning');
    if (!data.id) throw new Error('id requis pour updatePlanningLine');

    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Planning');
    var rowNum = findRowIndex(sheet, 0, data.id);
    if (rowNum === -1) throw new Error('Ligne planning introuvable : ' + data.id);

    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });
    function setCell(name, value) {
      var col = headers.indexOf(name);
      if (col >= 0 && value !== undefined) sheet.getRange(rowNum, col + 1).setValue(value);
    }

    setCell('date_debut_ppr',     data.date_debut_ppr);
    setCell('heure_debut_ppr',    data.heure_debut_ppr);
    setCell('date_fin_ppr',       data.date_fin_ppr);
    setCell('heure_fin_ppr',      data.heure_fin_ppr);
    setCell('date_debut_ppa',     data.date_debut_ppa);
    setCell('heure_debut_ppa',    data.heure_debut_ppa);
    setCell('date_fin_ppa',       data.date_fin_ppa);
    setCell('heure_fin_ppa',      data.heure_fin_ppa);
    setCell('date_debut_reelle',  data.date_debut_reelle);
    setCell('heure_debut_reelle', data.heure_debut_reelle);
    setCell('date_fin_reelle',    data.date_fin_reelle);
    setCell('heure_fin_reelle',   data.heure_fin_reelle);
    setCell('statut',             data.statut);
    setCell('valide_par',         data.valide_par);
    setCell('notes',              data.notes);

    _cacheRemove(['raw_Planning']);
    return { success: true };
  } catch (e) {
    throw new Error('updatePlanningLine : ' + e.message);
  }
}

/**
 * Valide le passage d'un MSN d'une station à la/les suivante(s).
 * Ferme la ligne courante et ouvre les lignes des stations suivantes
 * dont tous les prédécesseurs sont terminés.
 * @param {{planning_id: string, date_fin: string, notes: string}} data
 * @returns {{success: boolean, message: string, ateliers_ouverts: string[]}}
 */
function validerPassage(data) {
  try {
    requirePermission('valider_passages');
    if (!data.planning_id) throw new Error('planning_id requis');

    var ss = getSpreadsheet();
    var planningSheet = ss.getSheetByName('Planning');
    var stationsSheet = ss.getSheetByName('Stations');
    var dependancesSheet = ss.getSheetByName('Dependances');

    var allLines = rowsToObjects(planningSheet);
    var stations = rowsToObjects(stationsSheet);
    var dependances = rowsToObjects(dependancesSheet);
    var currentUser = getCurrentUser();

    // Trouver la ligne courante
    var currentLine = allLines.find(function(l) { return String(l.id) === String(data.planning_id); });
    if (!currentLine) throw new Error('Ligne planning introuvable : ' + data.planning_id);

    var dateFin        = data.date_fin  || toISODate(new Date());
    var heureFinReelle = data.heure_fin || '';
    var msnId          = currentLine.msn_id;
    var currentStationId = currentLine.station_id;

    // Lire les en-têtes dynamiquement (robuste aux ajouts de colonnes)
    var lastCol = planningSheet.getLastColumn();
    var headers = planningSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });

    function setCell(rowN, name, value) {
      var col = headers.indexOf(name);
      if (col >= 0) planningSheet.getRange(rowN, col + 1).setValue(value);
    }

    // 1. Fermeture de la ligne courante
    var currentRowNum = findRowIndex(planningSheet, 0, data.planning_id);
    setCell(currentRowNum, 'date_fin_reelle',  dateFin);
    setCell(currentRowNum, 'heure_fin_reelle', heureFinReelle);
    setCell(currentRowNum, 'statut',           'terminé');
    setCell(currentRowNum, 'valide_par',       currentUser);
    if (data.notes) setCell(currentRowNum, 'notes', data.notes);

    // 2. Recherche des stations suivantes (celles qui dépendent de la station courante)
    var nextStationIds = dependances
      .filter(function(d) { return String(d.station_precedente_id) === String(currentStationId); })
      .map(function(d) { return String(d.station_id); });

    // Relecture du planning mis à jour pour les vérifications de prédécesseurs
    var updatedLines = rowsToObjects(planningSheet);
    var ateliersOuverts = [];

    nextStationIds.forEach(function(nextStId) {
      // Vérifier que tous les prédécesseurs de nextStId sont terminés pour ce MSN
      var predecessorIds = dependances
        .filter(function(d) { return String(d.station_id) === nextStId; })
        .map(function(d) { return String(d.station_precedente_id); });

      var allPredecessorsDone = predecessorIds.every(function(predId) {
        var predLine = updatedLines.find(function(l) {
          return String(l.msn_id) === String(msnId) && String(l.station_id) === String(predId);
        });
        return predLine && predLine.statut === 'terminé';
      });

      if (!allPredecessorsDone) return; // Ce successeur doit attendre

      // Si déjà en cours → rien à faire
      var alreadyEnCours = updatedLines.some(function(l) {
        return String(l.msn_id) === String(msnId) &&
               String(l.station_id) === String(nextStId) &&
               l.statut === 'en_cours';
      });
      if (alreadyEnCours) return;

      // Ligne planifiée existante (planning pré-généré) → la transitionner en_cours
      var existingPlanifie = updatedLines.find(function(l) {
        return String(l.msn_id) === String(msnId) &&
               String(l.station_id) === String(nextStId) &&
               l.statut === 'planifié';
      });

      if (existingPlanifie) {
        var existingRowNum = findRowIndex(planningSheet, 0, existingPlanifie.id);
        setCell(existingRowNum, 'date_debut_reelle', dateFin);
        setCell(existingRowNum, 'statut', 'en_cours');
        ateliersOuverts.push(nextStId);
        return;
      }

      // Aucune ligne existante → calculer les dates et créer
      var station = stations.find(function(s) { return String(s.id) === String(nextStId); });
      var dateDebutPrev = dateFin;
      var dateFinPrev = '';
      if (station && station.mode_fonctionnement && station.temps_effectif_quart_h && station.temps_cycle_h) {
        dateFinPrev = toISODate(addWorkingDays(new Date(dateDebutPrev), _calcJoursOuvres(station)));
      }

      // Création de la nouvelle ligne en_cours (colonnes mappées dynamiquement)
      var newId = generateId();
      var newRow = headers.map(function(h) {
        if (h === 'id')                return newId;
        if (h === 'msn_id')            return msnId;
        if (h === 'station_id')        return nextStId;
        if (h === 'date_debut_ppr')    return dateDebutPrev;
        if (h === 'date_fin_ppr')      return dateFinPrev;
        if (h === 'date_debut_reelle') return dateFin;
        if (h === 'statut')            return 'en_cours';
        return '';
      });
      planningSheet.appendRow(newRow);
      ateliersOuverts.push(nextStId);
    });

    _cacheRemove(['raw_Planning']);
    var msg = 'Passage validé. ' + ateliersOuverts.length + ' atelier(s) ouvert(s).';
    return { success: true, message: msg, ateliers_ouverts: ateliersOuverts };
  } catch (e) {
    throw new Error('validerPassage : ' + e.message);
  }
}

/**
 * Calcule le nombre de jours ouvrés nécessaires pour une station.
 * @param {Object} station
 * @returns {number}
 */
function _calcJoursOuvres(station) {
  var nbQuartsParJour = parseInt(String(station.mode_fonctionnement).split('/')[0], 10) || 1;
  var hParJour = nbQuartsParJour * parseFloat(station.temps_effectif_quart_h);
  if (hParJour <= 0) return 0;
  return Math.ceil(parseFloat(station.temps_cycle_h) / hParJour);
}

// ─────────────────────────────────────────────
// ETP
// ─────────────────────────────────────────────

/**
 * Calcule les ETP réels à partir des données Effectifs.
 * Règles :
 *  - Formation mois 1 = 20 %, mois 2 = 40 %, mois 3 = 60 %, mois 4 = 80 %
 *  - Assigné à un EC = 100 %
 *  - Personne en formation → contribution affectée à l'EC du tuteur
 * @returns {{mois:string, ec_id:string, etp:number, source:'effectifs'}[]}
 */
function _calcEtpFromEffectifs() {
  var MOIS = [
    '2025-12','2026-01','2026-02','2026-03','2026-04','2026-05',
    '2026-06','2026-07','2026-08','2026-09','2026-10','2026-11','2026-12','2027-01'
  ];

  var effectifs;
  try { effectifs = getEffectifs(); } catch (e) { return []; }
  if (!Array.isArray(effectifs) || !effectifs.length) return [];

  // Construire le mapping tuteur → ec_id depuis les effectifs eux-mêmes
  // Le tuteur est stocké comme "Nom Prénom" — on teste les deux ordres
  var tutorEcMap = {};
  effectifs.forEach(function(r) {
    if (!r.ec_id) return;
    var n1 = (String(r.nom||'') + ' ' + String(r.prenom||'')).trim();
    var n2 = (String(r.prenom||'') + ' ' + String(r.nom||'')).trim();
    if (n1) tutorEcMap[n1] = r.ec_id;
    if (n2) tutorEcMap[n2] = r.ec_id;
  });

  // Agréger les contributions ETP par EC × mois
  var etpMap = {}; // "ecId::mois" → valeur

  effectifs.forEach(function(r) {
    var taux = parseFloat(r.taux_dispo) || 1.0;

    // Compter les mois de formation consécutifs depuis le début
    var formDuration = 0;
    for (var fi = 0; fi < MOIS.length; fi++) {
      if (String(r[MOIS[fi]] || '') === 'Formation') formDuration = fi + 1;
      else break;
    }

    MOIS.forEach(function(m, mIdx) {
      var val = String(r[m] || '');
      if (!val) return;

      var ecId, effectivity;

      if (val === 'Formation') {
        // Numéro du mois de formation (1-indexé, commence à 1)
        var fNum = mIdx + 1;
        effectivity = Math.min(fNum * 0.20, 0.80); // 20 % → 80 %
        // EC = celui du tuteur, sinon fallback sur l'EC assigné de la personne
        ecId = (r.tuteur && tutorEcMap[r.tuteur]) ? tutorEcMap[r.tuteur] : r.ec_id;
      } else {
        ecId = val;
        effectivity = 1.0;
      }

      if (!ecId) return;
      var key = ecId + '::' + m;
      etpMap[key] = (etpMap[key] || 0) + taux * effectivity;
    });
  });

  // Convertir en tableau
  return Object.keys(etpMap).map(function(key) {
    var sep   = key.indexOf('::');
    var ecId  = key.substring(0, sep);
    var mois  = key.substring(sep + 2);
    return { mois: mois, ec_id: ecId, etp: Math.round(etpMap[key] * 100) / 100, source: 'effectifs' };
  });
}

/**
 * Retourne les ETP.
 * Source prioritaire : calcul depuis les Effectifs réels (formation + assignés).
 * Override manuel : si l'admin a explicitement saisi une valeur via l'UI (source='manuel'
 * dans la feuille ETP, colonne optionnelle), elle remplace la valeur calculée.
 * Si aucune donnée Effectifs n'est disponible, fallback sur les entrées de la feuille ETP.
 * @returns {{mois: string, ec_id: string, etp: number, source: 'effectifs'|'manuel'}[]}
 */
function getETP() {
  try {
    // 1. Base calculée depuis effectifs (source de vérité)
    var calculated = _calcEtpFromEffectifs();

    // 2. Fallback : si les effectifs sont vides (feuille non peuplée), utiliser la feuille ETP
    if (!calculated.length) {
      var ss = getSpreadsheet();
      var manualRows = rowsToObjects(ss.getSheetByName('ETP'));
      manualRows.forEach(function(row) {
        if (row.mois) row.mois = _dateToMois(row.mois) || String(row.mois).substring(0, 7);
      });
      return manualRows
        .filter(function(row) { return row.mois && row.ec_id; })
        .map(function(row) {
          return { mois: row.mois, ec_id: row.ec_id, etp: parseFloat(row.etp) || 0, source: 'manuel' };
        });
    }

    // 3. Overrides manuels explicites : seulement les lignes dont source='manuel'
    //    dans la feuille ETP (colonne optionnelle ajoutée par saveETP).
    //    Les anciennes lignes sans cette colonne sont ignorées (sample data de _loadETP).
    var ss2 = getSpreadsheet();
    var etpSheet = ss2.getSheetByName('ETP');
    var manualMap = {};
    if (etpSheet && etpSheet.getLastRow() >= 2) {
      var headers = etpSheet.getRange(1, 1, 1, etpSheet.getLastColumn()).getValues()[0]
        .map(function(h) { return String(h).trim(); });
      var sourceColIdx = headers.indexOf('source');
      if (sourceColIdx !== -1) {
        // Only if the sheet has a 'source' column do we apply manual overrides
        var allRows = etpSheet.getRange(2, 1, etpSheet.getLastRow() - 1, etpSheet.getLastColumn()).getValues();
        allRows.forEach(function(row) {
          var mois   = _dateToMois(row[0]) || String(row[0]).substring(0, 7);
          var ecId   = String(row[1] || '');
          var etp    = parseFloat(row[2]) || 0;
          var source = String(row[sourceColIdx] || '');
          if (mois && ecId && source === 'manuel') {
            manualMap[ecId + '::' + mois] = etp;
          }
        });
      }
    }

    // 4. Appliquer les overrides manuels sur la base calculée
    return calculated.map(function(r) {
      var key = r.ec_id + '::' + r.mois;
      if (manualMap[key] !== undefined) {
        return { mois: r.mois, ec_id: r.ec_id, etp: manualMap[key], source: 'manuel' };
      }
      return r;
    });

  } catch (e) {
    throw new Error('getETP : ' + e.message);
  }
}

/**
 * Upsert d'un ETP : met à jour si la combinaison (mois, ec_id) existe, sinon insère.
 * @param {{mois: string, ecId: string, etp: number}} data
 * @returns {{success: boolean}}
 */
function saveETP(data) {
  try {
    requirePermission('editer_etp');
    var mois  = String(data.mois);
    var ecId  = String(data.ecId);
    var etp   = parseFloat(data.etp);
    var ss    = getSpreadsheet();
    var sheet = ss.getSheetByName('ETP');

    // S'assurer que la colonne 'source' existe en en-tête (colonne 4)
    var hdrs = sheet.getRange(1, 1, 1, 4).getValues()[0];
    if (String(hdrs[3]).trim() !== 'source') {
      sheet.getRange(1, 4).setValue('source');
    }

    function normMois(v) {
      if (v instanceof Date) {
        var y = v.getFullYear(), m = v.getMonth() + 1;
        return y + '-' + (m < 10 ? '0' : '') + m;
      }
      return String(v).substring(0, 7);
    }

    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var rows = sheet.getRange(1, 1, lastRow, 4).getValues();
      for (var i = 1; i < rows.length; i++) {
        if (normMois(rows[i][0]) === mois && String(rows[i][1]) === ecId) {
          sheet.getRange(i + 1, 3).setValue(etp);
          sheet.getRange(i + 1, 4).setValue('manuel');
          return { success: true };
        }
      }
    }

    // Insertion d'une nouvelle ligne avec source='manuel'
    sheet.appendRow([mois, ecId, etp, 'manuel']);
    _cacheRemove(['raw_ETP']);
    return { success: true };
  } catch (e) {
    throw new Error('saveETP : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// EFFECTIFS
// ─────────────────────────────────────────────

/**
 * Retourne tous les effectifs avec leurs positions mensuelles.
 * Les en-têtes de mois peuvent être des dates Sheets → on les normalise en YYYY-MM.
 * @returns {Object[]}
 */
function getEffectifs() {
  try {
    var ss    = getSpreadsheet();
    var sheet = ss.getSheetByName('Effectifs');
    if (!sheet || sheet.getLastRow() < 2) return [];

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    var data    = sheet.getRange(1, 1, lastRow, lastCol).getValues();

    // Normalise les en-têtes : les colonnes de mois peuvent revenir comme Date
    var headers = data[0].map(function(h) {
      if (h instanceof Date) return _dateToMois(h) || String(h);
      return String(h).trim();
    });

    var results = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (row.every(function(c) { return c === '' || c === null || c === undefined; })) continue;
      var obj = {};
      headers.forEach(function(header, idx) {
        var val = row[idx];
        if (val instanceof Date) {
          obj[header] = _dateToMois(val) || val.toISOString();
        } else {
          obj[header] = (val === null || val === undefined) ? '' : val;
        }
      });
      results.push(obj);
    }
    return results;
  } catch (e) {
    throw new Error('getEffectifs : ' + e.message);
  }
}

/**
 * Met à jour n'importe quel champ d'un effectif (colonne fixe ou mois).
 * @param {{id: string, field: string, valeur: string}} data
 */
function saveEffectifField(data) {
  try {
    requirePermission('editer_etp');
    var id     = String(data.id);
    var field  = String(data.field);
    var valeur = data.valeur !== undefined ? data.valeur : '';

    var ss    = getSpreadsheet();
    var sheet = ss.getSheetByName('Effectifs');
    if (!sheet) throw new Error('Feuille Effectifs introuvable.');

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow < 2) throw new Error('Aucune donnée dans Effectifs.');

    var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var headers = headerRow.map(function(h) {
      if (h instanceof Date) return _dateToMois(h) || String(h);
      return String(h).trim();
    });

    var fieldCol = headers.indexOf(field) + 1; // 1-based
    var idCol    = headers.indexOf('id')   + 1;
    if (fieldCol < 1) throw new Error('Colonne "' + field + '" introuvable.');
    if (idCol    < 1) throw new Error('Colonne id introuvable.');

    var ids = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === id) {
        var cellVal = (field === 'taux_dispo') ? (parseFloat(valeur) || 0) : String(valeur);
        sheet.getRange(i + 2, fieldCol).setValue(cellVal);
        return { success: true };
      }
    }
    throw new Error('Effectif ' + id + ' introuvable.');
  } catch (e) {
    throw new Error('saveEffectifField : ' + e.message);
  }
}

/**
 * Ajoute un nouvel effectif (nouvelle ligne) dans la feuille Effectifs.
 * @param {{nom,prenom,ec_id,type,quart,taux_dispo,reap,tuteur}} data
 */
function addEffectif(data) {
  try {
    requirePermission('editer_etp');
    var ss    = getSpreadsheet();
    var sheet = ss.getSheetByName('Effectifs');
    if (!sheet) throw new Error('Feuille Effectifs introuvable.');

    var lastCol = sheet.getLastColumn();
    var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var headers = headerRow.map(function(h) {
      if (h instanceof Date) return _dateToMois(h) || String(h);
      return String(h).trim();
    });

    // Génère un ID unique
    var idCol = headers.indexOf('id') + 1;
    var lastRow = sheet.getLastRow();
    var maxNum = 0;
    if (idCol > 0 && lastRow > 1) {
      sheet.getRange(2, idCol, lastRow - 1, 1).getValues().forEach(function(r) {
        var m = String(r[0]).match(/^e(\d+)$/);
        if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
      });
    }
    var newId = 'e' + String(maxNum + 1).padStart(3, '0');

    var row = headers.map(function(h) {
      if (h === 'id')         return newId;
      if (h === 'taux_dispo') return parseFloat(data.taux_dispo) || 1;
      return data[h] !== undefined && data[h] !== null ? String(data[h]) : '';
    });

    sheet.appendRow(row);
    return { success: true, id: newId };
  } catch (e) {
    throw new Error('addEffectif : ' + e.message);
  }
}

/**
 * Supprime un effectif par son ID.
 * @param {{id: string}} data
 */
function deleteEffectif(data) {
  try {
    requirePermission('editer_etp');
    var id    = String(data.id);
    var ss    = getSpreadsheet();
    var sheet = ss.getSheetByName('Effectifs');
    if (!sheet) throw new Error('Feuille Effectifs introuvable.');

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('Aucune donnée.');

    var headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var headers   = headerRow.map(function(h) { return String(h).trim(); });
    var idCol     = headers.indexOf('id') + 1;
    if (idCol < 1) throw new Error('Colonne id introuvable.');

    var ids = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === id) {
        sheet.deleteRow(i + 2);
        return { success: true };
      }
    }
    throw new Error('Effectif ' + id + ' introuvable.');
  } catch (e) {
    throw new Error('deleteEffectif : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// INCIDENTS
// ─────────────────────────────────────────────

/**
 * Retourne les incidents, filtrés selon les critères fournis.
 * @param {{msn_id?: string, station_id?: string, statut?: string, priorite?: string}} filters
 * @returns {Object[]}
 */
function getIncidents(filters) {
  try {
    filters = filters || {};
    var incidents = _getRawSheet('Incidents').slice();

    if (filters.msn_id)    incidents = incidents.filter(function(i) { return String(i.msn_id)     === String(filters.msn_id);    });
    if (filters.station_id) incidents = incidents.filter(function(i) { return String(i.station_id) === String(filters.station_id); });
    if (filters.statut)    incidents = incidents.filter(function(i) { return i.statut   === filters.statut;   });
    if (filters.priorite)  incidents = incidents.filter(function(i) { return i.priorite === filters.priorite; });

    if (filters.uap_id) {
      var msns = _getRawSheet('MSN');
      var msnUapMap = {};
      msns.forEach(function(m) { msnUapMap[String(m.id)] = String(m.uap_id || ''); });
      incidents = incidents.filter(function(i) {
        if (!i.msn_id) return true;
        return msnUapMap[String(i.msn_id)] === String(filters.uap_id);
      });
    }

    return incidents;
  } catch (e) {
    throw new Error('getIncidents : ' + e.message);
  }
}

/**
 * Crée un nouvel incident.
 * @param {Object} data
 * @returns {{success: boolean, id: string}}
 */
function saveIncident(data) {
  try {
    requirePermission('editer_incidents');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Incidents');
    var newId = generateId();
    var currentUser = getCurrentUser();

    var row = [
      newId,
      data.date || toISODate(new Date()),
      data.msn_id || '',
      data.station_id || '',
      data.description || '',
      data.impact_h !== undefined ? data.impact_h : '',
      data.statut || 'ouvert',
      data.priorite || 'normale',
      currentUser
    ];
    sheet.appendRow(row);
    _cacheRemove(['raw_Incidents', 'raw_Planning']);
    return { success: true, id: newId };
  } catch (e) {
    throw new Error('saveIncident : ' + e.message);
  }
}

/**
 * Met à jour un incident existant.
 * @param {Object} data — doit contenir data.id
 * @returns {{success: boolean}}
 */
function updateIncident(data) {
  try {
    requirePermission('editer_incidents');
    if (!data.id) throw new Error('id requis pour updateIncident');

    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Incidents');
    var rowNum = findRowIndex(sheet, 0, data.id);
    if (rowNum === -1) throw new Error('Incident introuvable : ' + data.id);

    var row = [
      data.id,
      data.date || '',
      data.msn_id || '',
      data.station_id || '',
      data.description || '',
      data.impact_h !== undefined ? data.impact_h : '',
      data.statut || '',
      data.priorite || '',
      data.cree_par || ''
    ];
    sheet.getRange(rowNum, 1, 1, 9).setValues([row]);
    _cacheRemove(['raw_Incidents', 'raw_Planning']);
    return { success: true };
  } catch (e) {
    throw new Error('updateIncident : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// TRAVAUX SUPPLÉMENTAIRES (TS)
// ─────────────────────────────────────────────

/**
 * Retourne la liste des Travaux Supplémentaires.
 * @param {Object} filters — msn_id, station_id, statut, type, uap_id
 */
function getTS(filters) {
  try {
    filters = filters || {};
    var rows = _getRawSheet('TS').slice();

    if (filters.msn_id)     rows = rows.filter(function(r){ return String(r.msn_id)     === String(filters.msn_id);     });
    if (filters.station_id) rows = rows.filter(function(r){ return String(r.station_id) === String(filters.station_id); });
    if (filters.statut)     rows = rows.filter(function(r){ return r.statut             === filters.statut;             });
    if (filters.type)       rows = rows.filter(function(r){ return r.type               === filters.type;               });

    if (filters.uap_id) {
      var msns = _getRawSheet('MSN');
      var msnUapMap = {};
      msns.forEach(function(m){ msnUapMap[String(m.id)] = String(m.uap_id || ''); });
      rows = rows.filter(function(r){
        if (!r.msn_id) return true;
        return msnUapMap[String(r.msn_id)] === String(filters.uap_id);
      });
    }
    return rows;
  } catch (e) {
    throw new Error('getTS : ' + e.message);
  }
}

/**
 * Crée un nouveau Travail Supplémentaire.
 * @param {Object} data
 */
function saveTS(data) {
  try {
    requirePermission('editer_ts');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('TS');
    if (!sheet) throw new Error('Feuille TS introuvable — lancez setupSheets()');
    var newId = generateId();
    var currentUser = getCurrentUser();
    var row = [
      newId,
      data.date       || toISODate(new Date()),
      data.msn_id     || '',
      data.station_id || '',
      data.description || '',
      data.type       || 'autre',
      data.impact_h !== undefined ? data.impact_h : '',
      data.statut     || 'en_attente',
      data.priorite   || 'normale',
      currentUser
    ];
    sheet.appendRow(row);
    _cacheRemove(['raw_TS', 'raw_Planning']);
    return { success: true, id: newId };
  } catch (e) {
    throw new Error('saveTS : ' + e.message);
  }
}

/**
 * Met à jour un TS existant (identifié par data.id).
 * @param {Object} data
 */
function updateTS(data) {
  try {
    requirePermission('editer_ts');
    if (!data.id) throw new Error('id requis pour updateTS');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('TS');
    if (!sheet) throw new Error('Feuille TS introuvable');
    var rowNum = findRowIndex(sheet, 0, data.id);
    if (rowNum === -1) throw new Error('TS introuvable : ' + data.id);
    var row = [
      data.id,
      data.date        || '',
      data.msn_id      || '',
      data.station_id  || '',
      data.description || '',
      data.type        || '',
      data.impact_h !== undefined ? data.impact_h : '',
      data.statut      || '',
      data.priorite    || '',
      data.cree_par    || ''
    ];
    sheet.getRange(rowNum, 1, 1, 10).setValues([row]);
    _cacheRemove(['raw_TS', 'raw_Planning']);
    return { success: true };
  } catch (e) {
    throw new Error('updateTS : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// ROLES
// ─────────────────────────────────────────────

/**
 * Retourne la liste de tous les rôles.
 * @returns {Object[]}
 */
function getRoles() {
  try {
    var ss = getSpreadsheet();
    var roles = rowsToObjects(ss.getSheetByName('Roles'));
    // Parsing de permissions (JSON string → array)
    return roles.map(function(r) {
      try {
        r.permissions = JSON.parse(r.permissions || '[]');
      } catch (e) {
        r.permissions = [];
      }
      return r;
    });
  } catch (e) {
    throw new Error('getRoles : ' + e.message);
  }
}

/**
 * Crée ou met à jour un rôle.
 * @param {{id?: string, nom: string, permissions: string[]}} data
 * @returns {{success: boolean, id: string}}
 */
function saveRole(data) {
  try {
    requirePermission('gerer_roles');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Roles');
    var permsJson = JSON.stringify(Array.isArray(data.permissions) ? data.permissions : []);

    if (data.id) {
      var rowNum = findRowIndex(sheet, 0, data.id);
      if (rowNum === -1) throw new Error('Rôle introuvable : ' + data.id);
      sheet.getRange(rowNum, 1, 1, 3).setValues([[data.id, data.nom || '', permsJson]]);
      return { success: true, id: data.id };
    } else {
      var newId = generateId();
      sheet.appendRow([newId, data.nom || '', permsJson]);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveRole : ' + e.message);
  }
}

/**
 * Supprime un rôle par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteRole(id) {
  try {
    requirePermission('gerer_roles');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Roles');
    var rowNum = findRowIndex(sheet, 0, id);
    if (rowNum === -1) throw new Error('Rôle introuvable : ' + id);
    sheet.deleteRow(rowNum);
    return { success: true };
  } catch (e) {
    throw new Error('deleteRole : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// UTILISATEURS
// ─────────────────────────────────────────────

/**
 * Retourne la liste de tous les utilisateurs.
 * @returns {Object[]}
 */
function getUtilisateurs() {
  try {
    requirePermission('gerer_utilisateurs');
    var ss = getSpreadsheet();
    var users = rowsToObjects(ss.getSheetByName('Utilisateurs'));
    // Parsing de ecs_assignes
    return users.map(function(u) {
      if (u.ecs_assignes !== 'tous') {
        try {
          u.ecs_assignes = JSON.parse(u.ecs_assignes || '[]');
        } catch (e) {
          u.ecs_assignes = [];
        }
      }
      return u;
    });
  } catch (e) {
    throw new Error('getUtilisateurs : ' + e.message);
  }
}

/**
 * Crée ou met à jour un utilisateur (upsert sur email).
 * @param {{email: string, role_id: string, ecs_assignes: string|string[]}} data
 * @returns {{success: boolean}}
 */
function saveUtilisateur(data) {
  try {
    requirePermission('gerer_utilisateurs');
    if (!data.email) throw new Error('email requis');

    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Utilisateurs');
    var ecsJson = data.ecs_assignes === 'tous'
      ? 'tous'
      : JSON.stringify(Array.isArray(data.ecs_assignes) ? data.ecs_assignes : []);

    var rowNum = findRowIndex(sheet, 0, data.email);
    var row = [data.email, data.role_id || '', ecsJson];

    if (rowNum !== -1) {
      sheet.getRange(rowNum, 1, 1, 3).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return { success: true };
  } catch (e) {
    throw new Error('saveUtilisateur : ' + e.message);
  }
}

/**
 * Supprime un utilisateur par son email.
 * @param {string} email
 * @returns {{success: boolean}}
 */
function deleteUtilisateur(email) {
  try {
    requirePermission('gerer_utilisateurs');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Utilisateurs');
    var rowNum = findRowIndex(sheet, 0, email);
    if (rowNum === -1) throw new Error('Utilisateur introuvable : ' + email);
    sheet.deleteRow(rowNum);
    return { success: true };
  } catch (e) {
    throw new Error('deleteUtilisateur : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// CALENDRIER (jours fermés)
// ─────────────────────────────────────────────

/**
 * Retourne tous les jours fermés (fériés + exceptionnels).
 * @returns {Object[]} [{date, type, description}]
 */
function getCalendrier() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Calendrier');
    if (!sheet) return [];
    return rowsToObjects(sheet);
  } catch (e) {
    throw new Error('getCalendrier : ' + e.message);
  }
}

/**
 * Ajoute ou met à jour un jour fermé.
 * @param {{date: string, type: string, description: string}} data
 * @returns {{success: boolean}}
 */
function saveJourFerie(data) {
  try {
    requirePermission('configurer_site');
    if (!data || !data.date) throw new Error('date requise');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Calendrier');
    if (!sheet) throw new Error('Feuille Calendrier introuvable — exécutez setupSheets()');

    var dateStr = String(data.date).substring(0, 10);
    var type    = String(data.type || 'ferie');
    var desc    = String(data.description || '');

    // Upsert : si la date existe déjà, mise à jour ; sinon ajout
    var rowNum = findRowIndex(sheet, 0, dateStr);
    if (rowNum !== -1) {
      sheet.getRange(rowNum, 1, 1, 3).setValues([[dateStr, type, desc]]);
    } else {
      sheet.appendRow([dateStr, type, desc]);
    }
    return { success: true };
  } catch (e) {
    throw new Error('saveJourFerie : ' + e.message);
  }
}

/**
 * Ajoute plusieurs jours fermés d'un coup (période vacances, fermeture…).
 * @param {{dates: string[], type: string, description: string}} data
 * @returns {{success: boolean, added: number}}
 */
function savePeriodeFermee(data) {
  try {
    requirePermission('configurer_site');
    if (!data || !Array.isArray(data.dates) || !data.dates.length) throw new Error('dates[] requises');
    var ss    = getSpreadsheet();
    var sheet = ss.getSheetByName('Calendrier');
    if (!sheet) throw new Error('Feuille Calendrier introuvable — exécutez setupSheets()');
    var type  = String(data.type || 'ferie');
    var desc  = String(data.description || '');
    var added = 0;
    data.dates.forEach(function(d) {
      var dateStr = String(d).substring(0, 10);
      if (!dateStr) return;
      var rowNum = findRowIndex(sheet, 0, dateStr);
      if (rowNum !== -1) {
        sheet.getRange(rowNum, 1, 1, 3).setValues([[dateStr, type, desc]]);
      } else {
        sheet.appendRow([dateStr, type, desc]);
        added++;
      }
    });
    return { success: true, added: added };
  } catch (e) {
    throw new Error('savePeriodeFermee : ' + e.message);
  }
}

/**
 * Supprime un jour fermé par sa date.
 * @param {{date: string}} data
 * @returns {{success: boolean}}
 */
function deleteJourFerie(data) {
  try {
    requirePermission('configurer_site');
    if (!data || !data.date) throw new Error('date requise');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Calendrier');
    if (!sheet) return { success: true }; // rien à supprimer
    var dateStr = String(data.date).substring(0, 10);
    var rowNum = findRowIndex(sheet, 0, dateStr);
    if (rowNum === -1) throw new Error('Jour introuvable : ' + dateStr);
    sheet.deleteRow(rowNum);
    return { success: true };
  } catch (e) {
    throw new Error('deleteJourFerie : ' + e.message);
  }
}

/**
 * Met à jour les colonnes PPA d'une ligne de planning.
 * @param {{id: string, date_debut_ppa: string, date_fin_ppa: string}} data
 * @returns {{success: boolean}}
 */
function savePlanningPpa(data) {
  try {
    requirePermission('editer_planning');
    if (!data || !data.id) throw new Error('id requis');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Planning');
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('Planning vide');

    var rawData = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
    var headers = rawData[0].map(function(h){ return String(h).trim(); });
    var idIdx       = headers.indexOf('id');
    var ppaDébIdx   = headers.indexOf('date_debut_ppa');
    var ppaFinIdx   = headers.indexOf('date_fin_ppa');
    if (ppaDébIdx === -1 || ppaFinIdx === -1) throw new Error('Colonnes PPA absentes — exécutez migratePlanningPprPpa()');

    for (var i = 1; i < rawData.length; i++) {
      if (String(rawData[i][idIdx]) === String(data.id)) {
        sheet.getRange(i + 1, ppaDébIdx + 1).setValue(data.date_debut_ppa || '');
        sheet.getRange(i + 1, ppaFinIdx  + 1).setValue(data.date_fin_ppa  || '');
        _cacheRemove(['raw_Planning']);
        return { success: true };
      }
    }
    throw new Error('Ligne planning introuvable : ' + data.id);
  } catch (e) {
    throw new Error('savePlanningPpa : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// FERMETURES BATIS
// ─────────────────────────────────────────────

/**
 * Retourne toutes les fermetures de bâtis.
 * @returns {Object[]}
 */
function getFermeturesBatis() {
  try {
    var sheet = getSpreadsheet().getSheetByName('FermeturesBatis');
    if (!sheet) return [];
    return rowsToObjects(sheet);
  } catch (e) {
    throw new Error('getFermeturesBatis : ' + e.message);
  }
}

/**
 * Crée ou met à jour une fermeture de bâtis (upsert sur data.id).
 * @param {Object} data — {id?, station_id, date_debut, date_fin, nb_batis_actifs, notes}
 * @returns {{success: boolean, id: string}}
 */
function saveFermetureBati(data) {
  try {
    requirePermission('editer_etp');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('FermeturesBatis');
    if (!sheet) throw new Error('Feuille FermeturesBatis absente — exécutez setupSheets()');
    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });

    if (data.id) {
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) throw new Error('Aucune donnée');
      var rawData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      var idIdx = headers.indexOf('id');
      for (var i = 0; i < rawData.length; i++) {
        if (String(rawData[i][idIdx]) === String(data.id)) {
          var row = headers.map(function(h) {
            if (h === 'id') return data.id;
            return data[h] !== undefined ? data[h] : rawData[i][headers.indexOf(h)];
          });
          sheet.getRange(i + 2, 1, 1, lastCol).setValues([row]);
          return { success: true, id: data.id };
        }
      }
      throw new Error('Fermeture introuvable : ' + data.id);
    } else {
      var newId = generateId();
      var newRow = headers.map(function(h) {
        if (h === 'id') return newId;
        return data[h] !== undefined ? data[h] : '';
      });
      sheet.appendRow(newRow);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveFermetureBati : ' + e.message);
  }
}

/**
 * Supprime une fermeture de bâtis par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteFermetureBati(id) {
  try {
    requirePermission('editer_etp');
    var sheet = getSpreadsheet().getSheetByName('FermeturesBatis');
    if (!sheet) return { success: true };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true };
    var col1 = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < col1.length; i++) {
      if (String(col1[i][0]) === String(id)) {
        sheet.deleteRow(i + 2);
        return { success: true };
      }
    }
    return { success: true };
  } catch (e) {
    throw new Error('deleteFermetureBati : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// CONGÉS
// ─────────────────────────────────────────────

/**
 * Retourne tous les congés planifiés.
 * @returns {Object[]}
 */
function getConges() {
  try {
    var sheet = getSpreadsheet().getSheetByName('Conges');
    if (!sheet) return [];
    return rowsToObjects(sheet);
  } catch (e) {
    throw new Error('getConges : ' + e.message);
  }
}

/**
 * Crée ou met à jour un congé planifié (upsert sur data.id).
 * @param {Object} data — {id?, ec_id, date_debut, date_fin, nb_personnes, type, motif}
 * @returns {{success: boolean, id: string}}
 */
function saveConge(data) {
  try {
    requirePermission('editer_etp');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Conges');
    if (!sheet) throw new Error('Feuille Conges absente — exécutez setupSheets()');
    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });

    if (data.id) {
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) throw new Error('Aucune donnée');
      var rawData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      var idIdx = headers.indexOf('id');
      for (var i = 0; i < rawData.length; i++) {
        if (String(rawData[i][idIdx]) === String(data.id)) {
          var row = headers.map(function(h) {
            if (h === 'id') return data.id;
            return data[h] !== undefined ? data[h] : rawData[i][headers.indexOf(h)];
          });
          sheet.getRange(i + 2, 1, 1, lastCol).setValues([row]);
          return { success: true, id: data.id };
        }
      }
      throw new Error('Congé introuvable : ' + data.id);
    } else {
      var newId = generateId();
      var newRow = headers.map(function(h) {
        if (h === 'id') return newId;
        return data[h] !== undefined ? data[h] : '';
      });
      sheet.appendRow(newRow);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveConge : ' + e.message);
  }
}

/**
 * Supprime un congé planifié par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteConge(id) {
  try {
    requirePermission('editer_etp');
    var sheet = getSpreadsheet().getSheetByName('Conges');
    if (!sheet) return { success: true };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true };
    var col1 = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < col1.length; i++) {
      if (String(col1[i][0]) === String(id)) {
        sheet.deleteRow(i + 2);
        return { success: true };
      }
    }
    return { success: true };
  } catch (e) {
    throw new Error('deleteConge : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// AFFECTATIONS
// ─────────────────────────────────────────────

/**
 * Retourne les affectations (personnes → MSN/station) avec filtres optionnels.
 * @param {{msn_id?: string, station_id?: string, personne_id?: string, date?: string}} filters
 * @returns {Object[]}
 */
function getAffectations(filters) {
  try {
    filters = filters || {};
    var sheet = getSpreadsheet().getSheetByName('Affectations');
    if (!sheet || sheet.getLastRow() < 2) return [];
    var rows = rowsToObjects(sheet);

    if (filters.msn_id) {
      rows = rows.filter(function(r) { return String(r.msn_id) === String(filters.msn_id); });
    }
    if (filters.station_id) {
      rows = rows.filter(function(r) { return String(r.station_id) === String(filters.station_id); });
    }
    if (filters.personne_id) {
      rows = rows.filter(function(r) { return String(r.personne_id) === String(filters.personne_id); });
    }
    // Filtre par date : ne retourne que les affectations actives à cette date
    if (filters.date) {
      rows = rows.filter(function(r) {
        var d  = String(filters.date);
        var d1 = String(r.date_debut || '');
        var d2 = String(r.date_fin   || '');
        return (!d1 || d1 <= d) && (!d2 || d2 >= d);
      });
    }
    return rows;
  } catch (e) {
    throw new Error('getAffectations : ' + e.message);
  }
}

/**
 * Crée ou met à jour une affectation (upsert sur data.id).
 * @param {Object} data — {id?, personne_id, msn_id, station_id, date_debut, date_fin, heures_jour, notes?}
 * @returns {{success: boolean, id: string}}
 */
function saveAffectation(data) {
  try {
    requirePermission('editer_affectations');
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Affectations');
    if (!sheet) {
      sheet = ss.insertSheet('Affectations');
      sheet.setFrozenRows(1);
      var hdrs = SHEET_SCHEMAS['Affectations'];
      var hr = sheet.getRange(1, 1, 1, hdrs.length);
      hr.setValues([hdrs]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    }
    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });

    if (data.id) {
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) throw new Error('Aucune donnée');
      var rawData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      var idIdx = headers.indexOf('id');
      for (var i = 0; i < rawData.length; i++) {
        if (String(rawData[i][idIdx]) === String(data.id)) {
          var row = headers.map(function(h) {
            if (h === 'id') return data.id;
            return data[h] !== undefined ? data[h] : rawData[i][headers.indexOf(h)];
          });
          sheet.getRange(i + 2, 1, 1, lastCol).setValues([row]);
          return { success: true, id: data.id };
        }
      }
      throw new Error('Affectation introuvable : ' + data.id);
    } else {
      var newId = generateId();
      var newRow = headers.map(function(h) {
        if (h === 'id') return newId;
        return data[h] !== undefined ? data[h] : '';
      });
      sheet.appendRow(newRow);
      return { success: true, id: newId };
    }
  } catch (e) {
    throw new Error('saveAffectation : ' + e.message);
  }
}

/**
 * Supprime une affectation par son id.
 * @param {string} id
 * @returns {{success: boolean}}
 */
function deleteAffectation(id) {
  try {
    requirePermission('editer_affectations');
    var sheet = getSpreadsheet().getSheetByName('Affectations');
    if (!sheet) return { success: true };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true };
    var col1 = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < col1.length; i++) {
      if (String(col1[i][0]) === String(id)) {
        sheet.deleteRow(i + 2);
        return { success: true };
      }
    }
    return { success: true };
  } catch (e) {
    throw new Error('deleteAffectation : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// MOTEUR DE SUGGESTION
// ─────────────────────────────────────────────

/**
 * Calcule les besoins en personnel pour chaque station active d'un MSN.
 * Compare les heures nécessaires (temps_cycle + incidents + TS) aux heures
 * déjà affectées pour déterminer le manque.
 *
 * @param {string} msnId
 * @returns {Object[]} — [{station_id, station_nom, statut, date_fin_ppr, heures_totales,
 *                          heures_par_jour_necessaires, personnes_necessaires,
 *                          personnes_affectees, personnes_manquantes, ec_id}]
 */
function calculerBesoins(msnId) {
  try {
    var planningLines = getPlanning({ msn_id: msnId });
    var stations      = _getRawSheet('Stations');
    var affectations  = getAffectations({ msn_id: msnId });
    var today         = toISODate(new Date());

    // Index affectations actives par station_id → total heures_jour
    var affIndex = {};
    affectations.forEach(function(a) {
      var d1 = String(a.date_debut || '');
      var d2 = String(a.date_fin   || '');
      // N'inclure que les affectations actives aujourd'hui ou dans le futur
      if (d2 && d2 < today) return;
      var sid = String(a.station_id);
      affIndex[sid] = (affIndex[sid] || 0) + (parseFloat(a.heures_jour) || 0);
    });

    var result = [];
    planningLines.forEach(function(line) {
      if (line.statut !== 'en_cours' && line.statut !== 'planifié') return;

      var st = stations.find(function(s){ return String(s.id) === String(line.station_id); });
      if (!st) return;

      var nbQ    = parseInt(String(st.mode_fonctionnement || '1').split('/')[0], 10) || 1;
      var tEff   = parseFloat(st.temps_effectif_quart_h) || 0;
      var hJBase = nbQ * tEff;

      var hTotales = (parseFloat(st.temps_cycle_h)        || 0)
                   + (parseFloat(line.impact_h_incidents) || 0)
                   + (parseFloat(line.impact_h_ts)        || 0);

      // Jours calendaires restants jusqu'à la fin PPR
      var finPpr = String(line.date_fin_ppr || '');
      var jRestants = 1;
      if (finPpr && finPpr >= today) {
        jRestants = Math.max(1, Math.round(
          (new Date(finPpr) - new Date(today)) / 86400000
        ));
      }

      var hJNecessaires = hTotales / jRestants;
      var pNecessaires  = tEff > 0 ? Math.ceil(hJNecessaires / tEff) : 1;
      var pAffectes     = affIndex[String(line.station_id)] || 0;
      var pManquants    = Math.max(0, pNecessaires - pAffectes);

      result.push({
        planning_id:              String(line.id),
        station_id:               String(line.station_id),
        ec_id:                    String(st.ec_id),
        statut:                   line.statut,
        date_fin_ppr:             finPpr,
        heures_totales:           hTotales,
        heures_par_jour_necessaires: Math.round(hJNecessaires * 10) / 10,
        personnes_necessaires:    pNecessaires,
        personnes_affectees:      pAffectes,
        personnes_manquantes:     pManquants,
        en_retard:                (finPpr && finPpr < today) || pManquants > 0
      });
    });

    return result;
  } catch (e) {
    throw new Error('calculerBesoins : ' + e.message);
  }
}

/**
 * Suggère des affectations pour combler les manques identifiés par calculerBesoins().
 * Pour chaque station en déficit, cherche dans Effectifs les personnes disponibles
 * de l'EC correspondant qui ne sont pas déjà affectées sur la même période.
 *
 * @param {string} msnId
 * @returns {{besoins: Object[], suggestions: Object[]}}
 *   suggestions: [{personne_id, personne_nom, station_id, ec_id, date_debut, date_fin,
 *                  heures_jour, motif}]
 */
function suggererAffectations(msnId) {
  try {
    var besoins      = calculerBesoins(msnId);
    var effectifs    = _getRawSheet('Effectifs');
    var allAffect    = getAffectations({});
    var today        = toISODate(new Date());
    var suggestions  = [];

    besoins.forEach(function(besoin) {
      if (besoin.personnes_manquantes <= 0) return;

      // Chercher des effectifs libres dans le bon EC
      var candidats = effectifs.filter(function(e) {
        return String(e.ec_id) === String(besoin.ec_id) && e.id;
      });

      var debutPeriode = today;
      var finPeriode   = besoin.date_fin_ppr || today;

      // Exclure les personnes déjà affectées sur cette période et cette station
      var occupes = {};
      allAffect.forEach(function(a) {
        if (String(a.station_id) !== String(besoin.station_id)) return;
        var d1 = String(a.date_debut || '');
        var d2 = String(a.date_fin   || '');
        // Chevauchement avec la période cible ?
        if (d2 && d2 < debutPeriode) return;
        if (d1 && d1 > finPeriode)   return;
        occupes[String(a.personne_id)] = true;
      });

      var libres = candidats.filter(function(e){ return !occupes[String(e.id)]; });
      var nbASuggerer = Math.min(besoin.personnes_manquantes, libres.length);

      for (var i = 0; i < nbASuggerer; i++) {
        var p = libres[i];
        suggestions.push({
          personne_id:  String(p.id),
          personne_nom: (p.prenom || '') + ' ' + (p.nom || ''),
          msn_id:       String(msnId),
          station_id:   besoin.station_id,
          planning_id:  besoin.planning_id,
          ec_id:        besoin.ec_id,
          date_debut:   debutPeriode,
          date_fin:     finPeriode,
          heures_jour:  parseFloat(p.taux_dispo) > 0
                          ? Math.round(parseFloat(p.taux_dispo) * 8 * 10) / 10
                          : 8,
          motif:        'Besoin calculé : ' + besoin.personnes_manquantes + ' pers. manquante(s)'
        });
      }

      // Si pas assez de libres, alerter sur le déficit résiduel
      if (libres.length < besoin.personnes_manquantes) {
        besoin.alerte = 'Seulement ' + libres.length + ' candidat(s) disponible(s) sur '
                      + besoin.personnes_manquantes + ' nécessaire(s)';
      }
    });

    return { besoins: besoins, suggestions: suggestions };
  } catch (e) {
    throw new Error('suggererAffectations : ' + e.message);
  }
}
