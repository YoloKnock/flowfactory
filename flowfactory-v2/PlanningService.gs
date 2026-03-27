// ============================================================
// PlanningService.gs — Génération et recalcul du planning
// Logique métier de calcul des dates prévisionnelles.
// ============================================================

/**
 * Génère les lignes de planning en tenant compte de la charge existante et des ETP.
 * Pour chaque station (ordre topologique), cherche le premier mois où la capacité
 * disponible (ETP * 160h) est suffisante compte tenu des MSNs déjà planifiés.
 * Si aucune donnée ETP n'est disponible, bascule sur le calcul automatique classique.
 * @param {string} msnId
 * @returns {{success: boolean, count: number}}
 */
/**
 * Calcule les suggestions de planning pour un MSN sans sauvegarder.
 * Retourne un tableau de suggestions par station (avec dates proposées).
 * @param {{msnId: string, ecIds?: string[], dateEntree?: string}} data
 * @returns {{suggestions: Array}}
 */
function calculerSuggestionsPlanning(data) {
  try {
    requirePermission('editer_planning');
    var msnId     = String(data.msnId || '');
    var ecFilter  = Array.isArray(data.ecIds) && data.ecIds.length > 0 ? data.ecIds : null;
    var ss        = getSpreadsheet();

    // Date d'entrée : depuis le MSN si dispo, sinon depuis data.dateEntree
    var dateEntree = new Date();
    if (data.dateEntree) {
      dateEntree = new Date(data.dateEntree + 'T12:00:00');
    } else if (msnId) {
      var msn = rowsToObjects(ss.getSheetByName('MSN')).find(function(m) {
        return String(m.id) === String(msnId);
      });
      if (msn && msn.date_entree) dateEntree = new Date(msn.date_entree + 'T12:00:00');
    }

    var allStations  = rowsToObjects(ss.getSheetByName('Stations')).filter(function(s) {
      if (!(s.actif === true || s.actif === 'true' || s.actif === 1 || s.actif === '1')) return false;
      if (ecFilter && ecFilter.indexOf(String(s.ec_id)) === -1) return false;
      return true;
    });
    var allEcs       = rowsToObjects(ss.getSheetByName('ECs') || ss.getSheetByName('EC') || { getLastRow: function(){return 0;} });
    var ecNomMap     = {};
    allEcs.forEach(function(e) { ecNomMap[String(e.id)] = e.nom || e.id; });

    var dependances  = rowsToObjects(ss.getSheetByName('Dependances'));
    var etpData      = rowsToObjects(ss.getSheetByName('ETP'));

    var TEMPS_EFFECTIF_QUART_H = 7 + 10/60; // 7h10 par quart, ateliers 2/8
    var etpIndex = {};
    etpData.forEach(function(row) {
      if (!row.ec_id || !row.mois) return;
      var k = String(row.ec_id);
      if (!etpIndex[k]) etpIndex[k] = {};
      var mk = String(row.mois).substring(0, 7);
      var mkParts = mk.split('-');
      var joursM = _joursOuvresMois(parseInt(mkParts[0], 10), parseInt(mkParts[1], 10) - 1);
      etpIndex[k][mk] = (parseFloat(row.etp) || 0) * TEMPS_EFFECTIF_QUART_H * joursM;
    });

    var existingLines = rowsToObjects(ss.getSheetByName('Planning')).filter(function(l) {
      return String(l.msn_id) !== String(msnId) && (l.date_debut_ppr || l.date_debut_prev) && (l.date_fin_ppr || l.date_fin_prev);
    });
    // compat: accepte les deux noms de colonnes pendant la migration
    existingLines.forEach(function(l) {
      if (!l.date_debut_ppr && l.date_debut_prev) l.date_debut_ppr = l.date_debut_prev;
      if (!l.date_fin_ppr   && l.date_fin_prev)   l.date_fin_ppr   = l.date_fin_prev;
    });

    var stationEcMap = {};
    allStations.forEach(function(s) { stationEcMap[String(s.id)] = String(s.ec_id || ''); });

    var chargeIndex = {};
    function _addCharge(ecId, d1Str, d2Str, h) {
      if (!d1Str || !d2Str || !h) return;
      var d1 = new Date(d1Str + 'T12:00:00'), d2 = new Date(d2Str + 'T12:00:00');
      var totalDays = Math.max(1, Math.round((d2 - d1) / 86400000));
      var cur = new Date(d1), dpm = {};
      while (cur <= d2) {
        var mk = cur.getFullYear() + '-' + ('0'+(cur.getMonth()+1)).slice(-2);
        dpm[mk] = (dpm[mk] || 0) + 1;
        cur.setDate(cur.getDate() + 1);
      }
      Object.keys(dpm).forEach(function(mk) {
        if (!chargeIndex[ecId]) chargeIndex[ecId] = {};
        chargeIndex[ecId][mk] = (chargeIndex[ecId][mk] || 0) + h * (dpm[mk] / totalDays);
      });
    }

    existingLines.forEach(function(l) {
      var ecId = stationEcMap[String(l.station_id)];
      if (!ecId) return;
      var st = allStations.find(function(s) { return String(s.id) === String(l.station_id); });
      if (!st) return;
      var nbPersS = Math.max(1, parseInt(st.nb_pers_max_bati_quart) || 1);
      _addCharge(ecId, String(l.date_debut_ppr).substring(0,10), String(l.date_fin_ppr).substring(0,10), (parseFloat(st.temps_cycle_h)||0) * nbPersS);
    });

    // Slots bâtis occupés par autres MSNs
    var slotMapC = {};
    existingLines.forEach(function(l) {
      var sid = String(l.station_id);
      if (!slotMapC[sid]) slotMapC[sid] = [];
      var d1 = String(l.date_debut_ppr).substring(0,10);
      var d2 = (l.statut === 'terminé' && l.date_fin_reelle) ? String(l.date_fin_reelle).substring(0,10) : String(l.date_fin_ppr).substring(0,10);
      if (d1 && d2) slotMapC[sid].push({ debut: new Date(d1+'T12:00:00'), fin: new Date(d2+'T12:00:00') });
    });
    function countOverlapC(sid, start, end) {
      return (slotMapC[sid]||[]).filter(function(s){ return s.debut < end && s.fin > start; }).length;
    }

    var orderedStations = _topologicalSort(allStations, dependances);
    var dateFinMap = {};
    var suggestions = [];

    orderedStations.forEach(function(station) {
      var stationId   = String(station.id);
      var ecId        = stationEcMap[stationId];
      var tempsCycle  = parseFloat(station.temps_cycle_h) || 0;
      var nbBatisC    = Math.max(1, parseInt(station.nb_batis) || 1);
      var nbPersC     = Math.max(1, parseInt(station.nb_pers_max_bati_quart) || 1);
      var personHC    = tempsCycle * nbPersC;
      var joursOuvres = _calcJoursOuvresStation(station);

      var predecessorIds = dependances
        .filter(function(d) { return String(d.station_id) === stationId; })
        .map(function(d) { return String(d.station_precedente_id); });

      var earliest = new Date(dateEntree);
      predecessorIds.forEach(function(pid) {
        if (dateFinMap[pid] && new Date(dateFinMap[pid]) > earliest) earliest = new Date(dateFinMap[pid]);
      });

      var schedStart = new Date(earliest);

      // Contrainte ETP (personne-heures)
      if (ecId && personHC > 0) {
        for (var a = 0; a < 24; a++) {
          var mk = schedStart.getFullYear() + '-' + ('0'+(schedStart.getMonth()+1)).slice(-2);
          var avail = (etpIndex[ecId] && etpIndex[ecId][mk]) ? etpIndex[ecId][mk] : 0;
          var used  = (chargeIndex[ecId] && chargeIndex[ecId][mk]) ? chargeIndex[ecId][mk] : 0;
          if (avail === 0 || (avail - used) >= personHC) break;
          schedStart = new Date(schedStart.getFullYear(), schedStart.getMonth() + 1, 1);
        }
      }

      // Contrainte bâtis : attendre un slot libre
      for (var sc = 0; sc < 500; sc++) {
        var dfC = addWorkingDays(new Date(schedStart), joursOuvres);
        if (countOverlapC(stationId, schedStart, dfC) < nbBatisC) break;
        schedStart = addWorkingDays(schedStart, 1);
      }

      var dateFin = addWorkingDays(new Date(schedStart), joursOuvres);
      dateFinMap[stationId] = dateFin;

      // Réserver slot et charge
      if (!slotMapC[stationId]) slotMapC[stationId] = [];
      slotMapC[stationId].push({ debut: new Date(schedStart), fin: new Date(dateFin) });
      if (ecId && personHC > 0) _addCharge(ecId, toISODate(schedStart), toISODate(dateFin), personHC);

      suggestions.push({
        station_id:      stationId,
        station_nom:     String(station.id),
        ec_id:           ecId || '',
        ec_nom:          ecNomMap[ecId] || ecId || '',
        date_debut_ppr:  toISODate(schedStart),
        date_fin_ppr:    toISODate(dateFin),
        jours_ouvres:    joursOuvres
      });
    });

    return { suggestions: suggestions };
  } catch (e) {
    throw new Error('calculerSuggestionsPlanning : ' + e.message);
  }
}

/**
 * Génère les lignes de planning en tenant compte de la charge existante et des ETP.
 * @param {string|{msnId:string, ecIds?:string[]}} args — msnId (string) ou objet {msnId, ecIds}
 */
function genererPlanningMSNOptimise(args) {
  try {
    requirePermission('editer_planning');
    var msnId    = typeof args === 'string' ? args : String((args && args.msnId) || '');
    var ecFilter = (args && typeof args === 'object' && Array.isArray(args.ecIds) && args.ecIds.length > 0) ? args.ecIds : null;
    if (!msnId) throw new Error('msnId requis');

    var ss = getSpreadsheet();
    var msn = rowsToObjects(ss.getSheetByName('MSN')).find(function(m) {
      return String(m.id) === String(msnId);
    });
    if (!msn) throw new Error('MSN introuvable : ' + msnId);

    var allStations  = rowsToObjects(ss.getSheetByName('Stations')).filter(function(s) {
      if (!(s.actif === true || s.actif === 'true' || s.actif === 1 || s.actif === '1')) return false;
      if (ecFilter && ecFilter.indexOf(String(s.ec_id)) === -1) return false;
      return true;
    });
    var dependances  = rowsToObjects(ss.getSheetByName('Dependances'));
    var etpData      = rowsToObjects(ss.getSheetByName('ETP'));
    var planningSheet = ss.getSheetByName('Planning');

    // Planning existant (autres MSNs) — pour calculer la charge déjà utilisée
    var allLines = rowsToObjects(planningSheet);
    var existingLines = allLines.filter(function(l) {
      return String(l.msn_id) !== String(msnId) && (l.date_debut_ppr || l.date_debut_prev) && (l.date_fin_ppr || l.date_fin_prev);
    });
    // compat: accepte les deux noms de colonnes pendant la migration
    existingLines.forEach(function(l) {
      if (!l.date_debut_ppr && l.date_debut_prev) l.date_debut_ppr = l.date_debut_prev;
      if (!l.date_fin_ppr   && l.date_fin_prev)   l.date_fin_ppr   = l.date_fin_prev;
    });
    var alreadyPlanned = allLines
      .filter(function(l) { return String(l.msn_id) === String(msnId); })
      .map(function(l) { return String(l.station_id); });

    // Index ETP : ec_id → { 'YYYY-MM' : heures_disponibles }
    // 1 ETP = temps_effectif_quart_h × jours_ouvres_mois (ateliers 2/8, quart = 7h10)
    var TEMPS_EFFECTIF_QUART_H = 7 + 10/60;
    var etpIndex = {};
    etpData.forEach(function(row) {
      if (!row.ec_id || !row.mois) return;
      var k = String(row.ec_id);
      if (!etpIndex[k]) etpIndex[k] = {};
      var mk = _dateToMois(row.mois) || String(row.mois).substring(0, 7);
      var mkParts = mk.split('-');
      var joursM = _joursOuvresMois(parseInt(mkParts[0], 10), parseInt(mkParts[1], 10) - 1);
      etpIndex[k][mk] = (parseFloat(row.etp) || 0) * TEMPS_EFFECTIF_QUART_H * joursM;
    });

    // Map station → ec_id
    var stationEcMap = {};
    allStations.forEach(function(s) { stationEcMap[String(s.id)] = String(s.ec_id || ''); });

    // Charge utilisée : ec_id → { 'YYYY-MM' : heures_utilisées }
    // On répartit le temps de cycle proportionnellement sur les mois couverts
    var chargeIndex = {};
    function addCharge(ecId, dateDebut, dateFin, tempsCycleH) {
      if (!dateDebut || !dateFin || !tempsCycleH) return;
      var d1 = new Date(dateDebut), d2 = new Date(dateFin);
      var totalDays = Math.max(1, Math.round((d2 - d1) / 86400000));
      var cur = new Date(d1);
      var daysPerMonth = {};
      while (cur <= d2) {
        var mk = cur.getFullYear() + '-' + ('0' + (cur.getMonth() + 1)).slice(-2);
        daysPerMonth[mk] = (daysPerMonth[mk] || 0) + 1;
        cur.setDate(cur.getDate() + 1);
      }
      Object.keys(daysPerMonth).forEach(function(mk) {
        var ratio = daysPerMonth[mk] / totalDays;
        if (!chargeIndex[ecId]) chargeIndex[ecId] = {};
        chargeIndex[ecId][mk] = (chargeIndex[ecId][mk] || 0) + tempsCycleH * ratio;
      });
    }

    // Charge ETP en personne-heures (nb_pers × temps_cycle)
    existingLines.forEach(function(l) {
      var ecId = stationEcMap[String(l.station_id)];
      if (!ecId) return;
      var st = allStations.find(function(s) { return String(s.id) === String(l.station_id); });
      if (!st) return;
      var nbPers = Math.max(1, parseInt(st.nb_pers_max_bati_quart) || 1);
      var personH = (parseFloat(st.temps_cycle_h) || 0) * nbPers;
      addCharge(ecId, l.date_debut_ppr, l.date_fin_ppr, personH);
    });

    // Slots bâtis occupés par station (autres MSNs) — [{debut, fin}]
    // Pour les stations terminées, utilise date_fin_reelle (slot libéré plus tôt si avance)
    var slotMap = {};
    existingLines.forEach(function(l) {
      var sid = String(l.station_id);
      if (!slotMap[sid]) slotMap[sid] = [];
      var d1 = String(l.date_debut_ppr).substring(0, 10);
      var d2 = (l.statut === 'terminé' && l.date_fin_reelle) ? String(l.date_fin_reelle).substring(0, 10) : String(l.date_fin_ppr).substring(0, 10);
      if (d1 && d2) slotMap[sid].push({ debut: new Date(d1 + 'T12:00:00'), fin: new Date(d2 + 'T12:00:00') });
    });
    function countOverlapOpt(sid, start, end) {
      return (slotMap[sid] || []).filter(function(s) { return s.debut < end && s.fin > start; }).length;
    }

    var orderedStations = _topologicalSort(allStations, dependances);
    var _de2 = msn.date_entree ? String(msn.date_entree).substring(0, 10) : '';
    var dateEntree = _de2 ? new Date(_de2 + 'T12:00:00') : new Date();
    var dateFinMap = {};
    var newRows = [];

    orderedStations.forEach(function(station) {
      var stationId   = String(station.id);
      var ecId        = stationEcMap[stationId];
      var tempsCycle  = parseFloat(station.temps_cycle_h) || 0;
      var nbBatis     = Math.max(1, parseInt(station.nb_batis) || 1);
      var nbPers      = Math.max(1, parseInt(station.nb_pers_max_bati_quart) || 1);
      var personH     = tempsCycle * nbPers; // charge ETP réelle (personne-heures)
      var joursOuvres = _calcJoursOuvresStation(station);

      // Date de début au plus tôt (après prédécesseurs)
      var predecessorIds = dependances
        .filter(function(d) { return String(d.station_id) === stationId; })
        .map(function(d) { return String(d.station_precedente_id); });

      var earliestStart = new Date(dateEntree);
      predecessorIds.forEach(function(pid) {
        if (dateFinMap[pid] && new Date(dateFinMap[pid]) > earliestStart) {
          earliestStart = new Date(dateFinMap[pid]);
        }
      });

      var scheduleStart = new Date(earliestStart);

      // 1. Contrainte ETP : chercher le premier mois avec assez de personne-heures disponibles
      if (ecId && personH > 0) {
        for (var attempt = 0; attempt < 24; attempt++) {
          var mk = scheduleStart.getFullYear() + '-' + ('0' + (scheduleStart.getMonth() + 1)).slice(-2);
          var avail = (etpIndex[ecId] && etpIndex[ecId][mk]) ? etpIndex[ecId][mk] : 0;
          var used  = (chargeIndex[ecId] && chargeIndex[ecId][mk]) ? chargeIndex[ecId][mk] : 0;
          if (avail === 0 || (avail - used) >= personH) break;
          scheduleStart = new Date(scheduleStart.getFullYear(), scheduleStart.getMonth() + 1, 1);
        }
      }

      // 2. Contrainte bâtis : avancer jour par jour jusqu'à qu'un slot soit libre
      //    nb_batis = nombre de MSNs simultanés possibles sur cette station
      for (var slotTry = 0; slotTry < 500; slotTry++) {
        var dfCheck = addWorkingDays(new Date(scheduleStart), joursOuvres);
        if (countOverlapOpt(stationId, scheduleStart, dfCheck) < nbBatis) break;
        scheduleStart = addWorkingDays(scheduleStart, 1);
      }

      var dateFin = addWorkingDays(new Date(scheduleStart), joursOuvres);
      dateFinMap[stationId] = dateFin;

      // Réserver le slot bâti et la charge ETP
      if (!slotMap[stationId]) slotMap[stationId] = [];
      slotMap[stationId].push({ debut: new Date(scheduleStart), fin: new Date(dateFin) });
      if (ecId && personH > 0) addCharge(ecId, toISODate(scheduleStart), toISODate(dateFin), personH);

      if (alreadyPlanned.indexOf(stationId) !== -1) return;

      newRows.push([
        generateId(), msnId, stationId,
        toISODate(scheduleStart), '', toISODate(dateFin), '',
        '', '', '', '',
        '', '', '', '',
        'planifié', '', ''
      ]);
    });

    if (newRows.length > 0) {
      var lastRow = planningSheet.getLastRow();
      planningSheet.getRange(lastRow + 1, 1, newRows.length, 18).setValues(newRows);
    }

    return { success: true, count: newRows.length };
  } catch (e) {
    throw new Error('genererPlanningMSNOptimise : ' + e.message);
  }
}

/**
 * Enregistre en lot les lignes de planning saisies manuellement.
 * Chaque item doit avoir { station_id, date_debut_ppr, date_fin_ppr }.
 * Les lignes existantes pour ce MSN sont d'abord supprimées.
 * @param {string} msnId
 * @param {Object[]} lignes — [{station_id, date_debut_ppr, date_fin_ppr}]
 */
function savePlanningManuel(data) {
  try {
    requirePermission('editer_planning');
    // Accepte {msnId, lignes} ou (msnId, lignes) pour rétro-compatibilité
    var msnId = typeof data === 'string' ? data : String((data && data.msnId) || '');
    var lignes = (data && data.lignes) ? data.lignes : [];
    if (!msnId) throw new Error('msnId requis');
    if (!lignes || !lignes.length) throw new Error('lignes requises');

    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Planning');
    var allRows = rowsToObjects(sheet);

    // Supprimer les lignes existantes pour ce MSN (non encore commencées)
    // On supprime de bas en haut pour ne pas décaler les index
    var toDelete = [];
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === String(msnId) && !data[i][5] && !data[i][6]) {
        toDelete.push(i + 1); // +1 pour index 1-based Google Sheets
      }
    }
    for (var j = toDelete.length - 1; j >= 0; j--) {
      sheet.deleteRow(toDelete[j]);
    }

    // Insérer les nouvelles lignes
    var newRows = lignes.map(function(l) {
      // Compat : accepte date_debut_prev/date_fin_prev (ancien nom) ou date_debut_ppr/date_fin_ppr
      var dPpr = l.date_debut_ppr || l.date_debut_prev || '';
      var fPpr = l.date_fin_ppr   || l.date_fin_prev   || '';
      return [
        generateId(), msnId, l.station_id || '',
        dPpr, '', fPpr, '',
        l.date_debut_ppa || '', '', l.date_fin_ppa || '', '',
        '', '', '', '',
        'planifié', '', ''
      ];
    });

    if (newRows.length > 0) {
      var lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, newRows.length, 18).setValues(newRows);
    }

    _cacheRemove(['raw_Planning']);
    return { success: true, count: newRows.length };
  } catch (e) {
    throw new Error('savePlanningManuel : ' + e.message);
  }
}

/**
 * Génère les lignes de planning pour toutes les stations d'un MSN.
 * Crée une ligne "planifié" par station active, en respectant les dépendances
 * pour calculer les dates de début prévisionnelles.
 * Si des lignes existent déjà pour ce MSN, elles ne sont pas écrasées.
 * @param {string} msnId
 * @returns {{success: boolean, count: number}}
 */
function genererPlanningMSN(args) {
  try {
    requirePermission('editer_planning');
    var msnId    = typeof args === 'string' ? args : String((args && args.msnId) || '');
    var ecFilter = (args && typeof args === 'object' && Array.isArray(args.ecIds) && args.ecIds.length > 0) ? args.ecIds : null;
    if (!msnId) throw new Error('msnId requis');

    var ss = getSpreadsheet();
    var msnSheet = ss.getSheetByName('MSN');
    var stationsSheet = ss.getSheetByName('Stations');
    var dependancesSheet = ss.getSheetByName('Dependances');
    var planningSheet = ss.getSheetByName('Planning');

    // Récupération du MSN
    var msns = rowsToObjects(msnSheet);
    var msn = msns.find(function(m) { return String(m.id) === String(msnId); });
    if (!msn) throw new Error('MSN introuvable : ' + msnId);

    // Récupération des stations actives triées par ordre (filtrées par EC si UAP sélectionné)
    var allStations = rowsToObjects(stationsSheet);
    var stations = allStations.filter(function(s) {
      if (!(s.actif === true || s.actif === 'true' || s.actif === 1 || s.actif === '1')) return false;
      if (ecFilter && ecFilter.indexOf(String(s.ec_id)) === -1) return false;
      return true;
    });

    // Récupération des dépendances
    var dependances = rowsToObjects(dependancesSheet);

    // Toutes les lignes planning (autres MSNs) pour le suivi des slots bâtis
    var allPlanningLines = rowsToObjects(planningSheet);
    var existingLines = allPlanningLines.filter(function(l) {
      return String(l.msn_id) === String(msnId);
    });
    var alreadyPlannedStationIds = existingLines.map(function(l) { return String(l.station_id); });

    // Slots bâtis occupés par les autres MSNs
    var slotMapS = {};
    allPlanningLines.filter(function(l) {
      var d1 = l.date_debut_ppr || l.date_debut_prev;
      var d2 = l.date_fin_ppr   || l.date_fin_prev;
      return String(l.msn_id) !== String(msnId) && d1 && d2;
    }).forEach(function(l) {
        var sid = String(l.station_id);
        if (!slotMapS[sid]) slotMapS[sid] = [];
        var d1 = String(l.date_debut_ppr || l.date_debut_prev).substring(0, 10);
        var d2 = String(l.date_fin_ppr   || l.date_fin_prev).substring(0, 10);
        slotMapS[sid].push({ debut: new Date(d1 + 'T12:00:00'), fin: new Date(d2 + 'T12:00:00') });
      });
    function countOverlapS(sid, start, end) {
      return (slotMapS[sid] || []).filter(function(s) { return s.debut < end && s.fin > start; }).length;
    }

    // Date d'entrée du MSN = point de départ du calcul en chaîne
    var _de = msn.date_entree ? String(msn.date_entree).substring(0, 10) : '';
    var dateEntree = _de ? new Date(_de + 'T12:00:00') : new Date();

    var orderedStations = _topologicalSort(stations, dependances);
    var dateFinMap = {};
    var newRows = [];

    orderedStations.forEach(function(station) {
      var stationId   = String(station.id);
      var nbBatis     = Math.max(1, parseInt(station.nb_batis) || 1);
      var joursOuvres = _calcJoursOuvresStation(station);

      var predecessorIds = dependances
        .filter(function(d) { return String(d.station_id) === stationId; })
        .map(function(d) { return String(d.station_precedente_id); });

      var dateDebut = new Date(dateEntree);
      predecessorIds.forEach(function(predId) {
        if (dateFinMap[predId] && new Date(dateFinMap[predId]) > dateDebut) dateDebut = new Date(dateFinMap[predId]);
      });

      // Avancer jusqu'à qu'un slot bâti soit libre
      for (var slotTry = 0; slotTry < 500; slotTry++) {
        var dfCheck = addWorkingDays(new Date(dateDebut), joursOuvres);
        if (countOverlapS(stationId, dateDebut, dfCheck) < nbBatis) break;
        dateDebut = addWorkingDays(dateDebut, 1);
      }

      var dateFin = addWorkingDays(new Date(dateDebut), joursOuvres);
      dateFinMap[stationId] = dateFin;

      // Réserver le slot pour ce MSN (impacte les stations suivantes du même MSN)
      if (!slotMapS[stationId]) slotMapS[stationId] = [];
      slotMapS[stationId].push({ debut: new Date(dateDebut), fin: new Date(dateFin) });

      if (alreadyPlannedStationIds.indexOf(stationId) !== -1) return;

      newRows.push([
        generateId(), msnId, stationId,
        toISODate(dateDebut), '', toISODate(dateFin), '',
        '', '', '', '',
        '', '', '', '',
        'planifié', '', ''
      ]);
    });

    // Écriture en batch de toutes les nouvelles lignes
    if (newRows.length > 0) {
      var lastRow = planningSheet.getLastRow();
      planningSheet.getRange(lastRow + 1, 1, newRows.length, 18).setValues(newRows);
    }

    _cacheRemove(['raw_Planning']);
    return { success: true, count: newRows.length };
  } catch (e) {
    throw new Error('genererPlanningMSN : ' + e.message);
  }
}

/**
 * Recalcule les dates_fin_prev de toutes les lignes de planning
 * au statut "planifié" ou "en_cours", en se basant sur les données actuelles des Stations.
 * @returns {{success: boolean, count: number}}
 */
function recalculerDatesFin() {
  try {
    requirePermission('editer_planning');
    var ss = getSpreadsheet();
    var planningSheet = ss.getSheetByName('Planning');
    var stationsSheet = ss.getSheetByName('Stations');

    var allLines = rowsToObjects(planningSheet);
    var stations = rowsToObjects(stationsSheet);
    var stationMap = {};
    stations.forEach(function(s) { stationMap[String(s.id)] = s; });

    var lastRow = planningSheet.getLastRow();
    if (lastRow < 2) return { success: true, count: 0 };

    // Relecture des données brutes pour mise à jour par index
    var rawData = planningSheet.getRange(1, 1, lastRow, planningSheet.getLastColumn()).getValues();
    var headers = rawData[0].map(function(h) { return String(h).trim(); });
    // Supporte les deux noms de colonnes pendant la migration
    var dateFinPrevIdx   = headers.indexOf('date_fin_ppr')   !== -1 ? headers.indexOf('date_fin_ppr')   : headers.indexOf('date_fin_prev');
    var dateDebutPrevIdx = headers.indexOf('date_debut_ppr') !== -1 ? headers.indexOf('date_debut_ppr') : headers.indexOf('date_debut_prev');
    var statutIdx = headers.indexOf('statut');
    var stationIdIdx = headers.indexOf('station_id');

    var count = 0;
    // Collecte des lignes à modifier
    var updates = []; // {rowNum, dateFinPrev}

    for (var i = 1; i < rawData.length; i++) {
      var statut = String(rawData[i][statutIdx]);
      if (statut !== 'planifié' && statut !== 'en_cours') continue;

      var stationId = String(rawData[i][stationIdIdx]);
      var station = stationMap[stationId];
      if (!station) continue;

      var dateDebutRaw = rawData[i][dateDebutPrevIdx];
      if (!dateDebutRaw) continue;

      var dateDebut = dateDebutRaw instanceof Date ? dateDebutRaw : new Date(dateDebutRaw);
      if (isNaN(dateDebut.getTime())) continue;

      var joursOuvres = _calcJoursOuvresStation(station);
      var newDateFin = addWorkingDays(new Date(dateDebut), joursOuvres);

      updates.push({ rowNum: i + 1, dateFinPrev: toISODate(newDateFin), colIdx: dateFinPrevIdx + 1 });
      count++;
    }

    // Écriture des mises à jour (une cellule à la fois, mais les lignes à modifier sont limitées)
    updates.forEach(function(u) {
      planningSheet.getRange(u.rowNum, u.colIdx).setValue(u.dateFinPrev);
    });

    _cacheRemove(['raw_Planning']);
    return { success: true, count: count };
  } catch (e) {
    throw new Error('recalculerDatesFin : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────

// Cache du Calendrier (jours fermés) — rechargé une fois par appel serveur
var _closedDaysCache = null;

function _getClosedDays() {
  if (_closedDaysCache !== null) return _closedDaysCache;
  try {
    var sheet = getSpreadsheet().getSheetByName('Calendrier');
    if (!sheet) { _closedDaysCache = {}; return _closedDaysCache; }
    var rows = rowsToObjects(sheet);
    _closedDaysCache = {};
    rows.forEach(function(r) {
      if (r.date) _closedDaysCache[String(r.date).substring(0, 10)] = true;
    });
  } catch(e) {
    _closedDaysCache = {};
  }
  return _closedDaysCache;
}

/**
 * Ajoute un nombre de jours ouvrés (hors week-ends et jours fermés du Calendrier) à une date.
 * @param {Date} date — date de départ
 * @param {number} days — nombre de jours ouvrés à ajouter
 * @returns {Date}
 */
function addWorkingDays(date, days) {
  if (days <= 0) return new Date(date);
  var closed = _getClosedDays();
  var result = new Date(date);
  var added = 0;
  while (added < days) {
    result.setDate(result.getDate() + 1);
    var day = result.getDay(); // 0=dimanche, 6=samedi
    if (day !== 0 && day !== 6) {
      var iso = Utilities.formatDate(result, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (!closed[iso]) added++;
    }
  }
  return result;
}

/**
 * Calcule le nombre de jours ouvrés nécessaires pour traiter une station.
 * Formule : nb_quarts_par_jour = premier chiffre de mode_fonctionnement ("2/3/4")
 *           h_par_jour = nb_quarts_par_jour * temps_effectif_quart_h
 *           jours = ceil(temps_cycle_h / h_par_jour)
 * @param {Object} station
 * @returns {number}
 */
function _calcJoursOuvresStation(station) {
  try {
    var modeFonc = String(station.mode_fonctionnement || '1');
    var nbQuartsParJour = parseInt(modeFonc.split('/')[0], 10) || 1;
    var tempsEffectif = parseFloat(station.temps_effectif_quart_h) || 0;
    var tempsCycle = parseFloat(station.temps_cycle_h) || 0;

    var hParJour = nbQuartsParJour * tempsEffectif;
    if (hParJour <= 0 || tempsCycle <= 0) return 1;

    return Math.ceil(tempsCycle / hParJour);
  } catch (e) {
    return 1;
  }
}

/**
 * Tri topologique des stations selon les dépendances.
 * Retourne les stations dans l'ordre d'exécution (les premières en tête).
 * Utilise l'algorithme de Kahn.
 * @param {Object[]} stations — liste des stations actives
 * @param {Object[]} dependances — liste des dépendances
 * @returns {Object[]} stations triées
 */
function _topologicalSort(stations, dependances) {
  var stationIds = stations.map(function(s) { return String(s.id); });
  var stationMap = {};
  stations.forEach(function(s) { stationMap[String(s.id)] = s; });

  // Comptage des prédécesseurs pour chaque station
  var inDegree = {};
  stationIds.forEach(function(id) { inDegree[id] = 0; });

  // Adjacence : station_precedente_id → [station_ids qui en dépendent]
  var adj = {};
  stationIds.forEach(function(id) { adj[id] = []; });

  dependances.forEach(function(d) {
    var from = String(d.station_precedente_id);
    var to = String(d.station_id);
    if (inDegree[to] !== undefined) inDegree[to]++;
    if (adj[from]) adj[from].push(to);
  });

  // File de départ : stations sans prédécesseur
  var queue = stationIds.filter(function(id) { return inDegree[id] === 0; });
  var sorted = [];

  while (queue.length > 0) {
    var current = queue.shift();
    sorted.push(stationMap[current]);
    (adj[current] || []).forEach(function(nextId) {
      inDegree[nextId]--;
      if (inDegree[nextId] === 0) queue.push(nextId);
    });
  }

  // Si des stations n'ont pas pu être triées (cycle), on les ajoute à la fin
  if (sorted.length < stations.length) {
    var sortedIds = sorted.map(function(s) { return String(s.id); });
    stations.forEach(function(s) {
      if (sortedIds.indexOf(String(s.id)) === -1) sorted.push(s);
    });
  }

  return sorted;
}
