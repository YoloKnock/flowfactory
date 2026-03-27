// ============================================================
// KpiService.gs — Calcul des indicateurs de performance (KPIs)
// Toutes les métriques sont calculées à la volée depuis les données Sheets.
// ============================================================

/**
 * Retourne le tableau de bord KPI principal de l'application.
 * @returns {{
 *   msn_en_cours: number,
 *   msn_termines: number,
 *   msn_en_retard: number,
 *   otd_pct: number,
 *   incidents_ouverts: number,
 *   incidents_critiques: number,
 *   retard_moyen_j: number,
 *   alertes_livraison: Object[],
 *   avancement_par_msn: Object[]
 * }}
 */
function getKPIs(uapId) {
  try {
    var msns          = _getRawSheet('MSN');
    var planningLines = _getRawSheet('Planning');
    var incidents     = _getRawSheet('Incidents');
    var config        = getConfig(); // lit depuis _getRawSheet('Config')

    // Filtrage UAP : garder les MSNs de cet UAP
    // Fallback si uap_id absent : mapping statique MSN → UAP
    var MSN_UAP_FALLBACK = {
      'MSN 700':'u1','MSN 701':'u1','MSN 702':'u1','MSN 703':'u1','MSN 704':'u1','MSN 705':'u1',
      'MSN 706':'u2','MSN 707':'u2','MSN 708':'u2','MSN 709':'u2','MSN 710':'u2'
    };
    if (uapId) {
      msns = msns.filter(function(m) {
        var uap = m.uap_id || MSN_UAP_FALLBACK[String(m.id)] || '';
        return String(uap) === String(uapId);
      });
      // Garder les lignes planning pour ces MSNs
      var msnIds = {};
      msns.forEach(function(m) { msnIds[String(m.id)] = true; });
      planningLines = planningLines.filter(function(l) { return msnIds[String(l.msn_id)]; });
      incidents = incidents.filter(function(i) { return !i.msn_id || msnIds[String(i.msn_id)]; });
    }

    var today = new Date();
    today.setHours(0, 0, 0, 0);

    // Nombre de jours avant livraison déclenchant une alerte (configurable)
    var nbJoursAlerte = parseInt(config.nb_jours_alerte_livraison || '7', 10);

    // ─── Comptages MSN ───────────────────────────────────────────────────────

    var msnEnCours = 0;
    var msnTermines = 0;
    var msnEnRetard = 0;
    var totalRetardJours = 0;
    var nbMsnRetardes = 0;
    var alertesLivraison = [];
    var avancementParMsn = [];

    // Index des lignes planning par MSN pour éviter les itérations répétées
    var planningByMsn = {};
    planningLines.forEach(function(line) {
      var msnId = String(line.msn_id);
      if (!planningByMsn[msnId]) planningByMsn[msnId] = [];
      planningByMsn[msnId].push(line);
    });

    msns.forEach(function(msn) {
      var msnId = String(msn.id);
      var statutMsn = msn.statut || 'en_cours';
      var lines = planningByMsn[msnId] || [];

      // Comptage avancement
      var total = lines.length;
      var termines = lines.filter(function(l) { return l.statut === 'terminé'; }).length;
      var avancement = total > 0 ? Math.round((termines / total) * 100) : 0;

      // Détection de retard
      var enRetard = lines.some(function(l) {
        var finPpr = l.date_fin_ppr || l.date_fin_prev; // compat migration
        if (l.statut === 'terminé' && l.date_fin_reelle && finPpr) {
          return new Date(l.date_fin_reelle) > new Date(finPpr);
        }
        if (l.statut === 'en_cours' && finPpr) {
          return new Date(finPpr) < today;
        }
        return false;
      });

      // Calcul du retard en jours (basé sur la date de livraison prévue)
      var retardJours = 0;
      if (msn.date_livraison_prev && statutMsn !== 'livré') {
        var dateLivPrev = new Date(msn.date_livraison_prev);
        if (!isNaN(dateLivPrev.getTime()) && dateLivPrev < today && statutMsn !== 'terminé') {
          retardJours = Math.round((today - dateLivPrev) / (1000 * 60 * 60 * 24));
        }
      }

      // Compteurs par statut
      if (statutMsn === 'terminé' || statutMsn === 'livré') {
        msnTermines++;
      } else {
        msnEnCours++;
      }

      if (enRetard) {
        msnEnRetard++;
        if (retardJours > 0) {
          totalRetardJours += retardJours;
          nbMsnRetardes++;
        }
      }

      // Alertes livraison : MSN dont la date de livraison est dans moins de nbJoursAlerte jours
      if (msn.date_livraison_prev && statutMsn !== 'terminé' && statutMsn !== 'livré') {
        var dateLiv = new Date(msn.date_livraison_prev);
        if (!isNaN(dateLiv.getTime())) {
          var joursRestants = Math.round((dateLiv - today) / (1000 * 60 * 60 * 24));
          if (joursRestants <= nbJoursAlerte && joursRestants >= 0) {
            alertesLivraison.push({
              msn_id: msnId,
              date_livraison_prev: msn.date_livraison_prev,
              jours_restants: joursRestants
            });
          }
        }
      }

      // Tableau d'avancement par MSN
      avancementParMsn.push({
        id: msnId,
        statut: statutMsn,
        avancement_pct: avancement,
        retard_j: retardJours,
        en_retard: enRetard,
        priorite: msn.priorite || '',
        date_livraison_prev: msn.date_livraison_prev || '',
        compagnie: msn.compagnie || ''
      });
    });

    // ─── OTD (On Time Delivery) ──────────────────────────────────────────────
    // % de MSN actifs (en_cours + planifié + terminé) sans retard détecté
    // Un MSN est "en retard" si une de ses lignes de planning a date_fin_prev dépassée
    // ou si terminé avec date_fin_reelle > date_fin_prev
    var totalMsns = avancementParMsn.length;
    var msnsSansRetard = avancementParMsn.filter(function(a) { return !a.en_retard; }).length;
    var otdPct = totalMsns > 0
      ? Math.round((msnsSansRetard / totalMsns) * 100)
      : 100;

    // ─── Incidents ───────────────────────────────────────────────────────────
    var incidentsOuverts = incidents.filter(function(i) { return i.statut === 'ouvert'; }).length;
    var incidentsCritiques = incidents.filter(function(i) {
      return i.statut === 'ouvert' && i.priorite === 'critique';
    }).length;

    // ─── Retard moyen ────────────────────────────────────────────────────────
    var retardMoyenJ = nbMsnRetardes > 0 ? Math.round(totalRetardJours / nbMsnRetardes) : 0;

    // Tri des alertes par urgence (jours restants croissant)
    alertesLivraison.sort(function(a, b) { return a.jours_restants - b.jours_restants; });

    return {
      msn_en_cours: msnEnCours,
      msn_termines: msnTermines,
      msn_en_retard: msnEnRetard,
      otd_pct: otdPct,
      incidents_ouverts: incidentsOuverts,
      incidents_critiques: incidentsCritiques,
      retard_moyen_j: retardMoyenJ,
      alertes_livraison: alertesLivraison,
      msns: avancementParMsn
    };
  } catch (e) {
    throw new Error('getKPIs : ' + e.message);
  }
}

/**
 * Retourne la charge de travail vs la capacité disponible, par mois et par EC.
 * - charge_h : somme des temps_cycle_h des lignes planning en_cours ou planifié pour ce mois
 * - capacite_h : ETP * nb_jours_ouvres_mois * h_par_jour_travail (calculé depuis Stations de l'EC)
 * - ratio : charge_h / capacite_h (peut dépasser 1.0 = surcharge)
 * @returns {{mois: string, ec_id: string, ec_nom: string, capacite_h: number, charge_h: number, ratio: number}[]}
 */
function getChargeVsCapacite(uapId) {
  try {
    var planningLines = _getRawSheet('Planning');
    var stations      = _getRawSheet('Stations');
    var ecs           = _getRawSheet('ECs');
    var etpRows       = _getRawSheet('ETP');

    // Filtre UAP : garder uniquement les ECs de cet UAP
    // Fallback : si uap_id absent des données ECs, on utilise le mapping statique des préfixes
    var EC_UAP_FALLBACK = {
      'UE1':'u1','UE2':'u1','UE3':'u1','UE4':'u1','UE5':'u1','UE6':'u1','UE7':'u1',
      'LS':'u2','SB':'u2','FB':'u2'
    };
    var ecIds = {};
    if (uapId) {
      ecs = ecs.filter(function(ec) {
        var uap = ec.uap_id || EC_UAP_FALLBACK[String(ec.id)] || '';
        return String(uap) === String(uapId);
      });
      ecs.forEach(function(ec) { ecIds[String(ec.id)] = true; });
      etpRows = etpRows.filter(function(e) { return ecIds[String(e.ec_id)]; });
    }

    // Index : station_id → station
    var stationMap = {};
    stations.forEach(function(s) { stationMap[String(s.id)] = s; });

    // Index : ec_id → ec
    var ecMap = {};
    ecs.forEach(function(ec) { ecMap[String(ec.id)] = ec; });

    // Index ETP : "YYYY-MM_ecId" → etp
    // e.mois peut être string "2026-01" ou ISO date "2026-01-01T00:00:00.000Z" selon Sheets
    var etpMap = {};
    etpRows.forEach(function(e) {
      var mk = _dateToMois(e.mois) || String(e.mois).substring(0, 7);
      etpMap[mk + '_' + String(e.ec_id)] = parseFloat(e.etp) || 0;
    });

    // Accumulateur : {mois_ecId} → {charge_h, mois, ec_id}
    var chargeMap = {};

    // Lignes planning actives (planifié ou en_cours)
    planningLines.forEach(function(line) {
      if (line.statut !== 'planifié' && line.statut !== 'en_cours') return;
      var debutPpr = line.date_debut_ppr || line.date_debut_prev; // compat migration
      if (!debutPpr) return;

      var station = stationMap[String(line.station_id)];
      if (!station) return;

      var ecId = String(station.ec_id);
      // Filtre UAP : ne conserver que les lignes appartenant aux ECs de cet UAP
      if (uapId && !ecIds[ecId]) return;

      // Mois de référence = mois de début prévu (date peut être un objet Date GAS)
      var mois = _dateToMois(debutPpr);
      if (!mois) return;
      var key = mois + '_' + ecId;

      if (!chargeMap[key]) {
        chargeMap[key] = { mois: mois, ec_id: ecId, charge_h: 0 };
      }
      // Charge réelle = nb_pers_max_bati_quart × temps_cycle_h (personne-heures)
      var nbPersKpi = Math.max(1, parseInt(station.nb_pers_max_bati_quart) || 1);
      chargeMap[key].charge_h += (parseFloat(station.temps_cycle_h) || 0) * nbPersKpi;
    });

    // Construction du résultat avec capacité calculée
    var result = [];
    var processedKeys = {};

    // Traitement des clés avec charge
    Object.keys(chargeMap).forEach(function(key) {
      var entry = chargeMap[key];
      var mois = entry.mois;
      var ecId = entry.ec_id;
      var ec = ecMap[ecId];

      var capacite = _calcCapaciteMois(mois, ecId, stations, etpMap);
      var ratio = capacite > 0 ? Math.round((entry.charge_h / capacite) * 100) / 100 : null;

      result.push({
        mois: mois,
        ec_id: ecId,
        ec_nom: ec ? ec.nom : ecId,
        capacite_h: Math.round(capacite * 100) / 100,
        charge_h: Math.round(entry.charge_h * 100) / 100,
        ratio: ratio
      });
      processedKeys[key] = true;
    });

    // Ajout des ECs avec ETP définis mais sans charge (capacité non utilisée)
    etpRows.forEach(function(etp) {
      var mk = _dateToMois(etp.mois) || String(etp.mois).substring(0, 7);
      var key = mk + '_' + String(etp.ec_id);
      if (processedKeys[key]) return;
      var ec = ecMap[String(etp.ec_id)];
      var capacite = _calcCapaciteMois(mk, String(etp.ec_id), stations, etpMap);

      result.push({
        mois: mk,
        ec_id: String(etp.ec_id),
        ec_nom: ec ? ec.nom : etp.ec_id,
        capacite_h: Math.round(capacite * 100) / 100,
        charge_h: 0,
        ratio: 0
      });
    });

    // Tri par mois puis par EC
    result.sort(function(a, b) {
      if (a.mois !== b.mois) return a.mois < b.mois ? -1 : 1;
      return a.ec_nom < b.ec_nom ? -1 : 1;
    });

    return result;
  } catch (e) {
    throw new Error('getChargeVsCapacite : ' + e.message);
  }
}

/**
 * Retourne la capacité vs charge en ETP, par mois et par EC.
 * Intègre les congés planifiés (feuille Conges) pour calculer le surplus réel.
 * @returns {{mois, ec_id, ec_nom, etp_disponible, etp_necessaire, conges_fte, surplus}[]}
 */
function getCapaciteEtp(uapId) {
  try {
    var planningLines = _getRawSheet('Planning');
    var stations      = _getRawSheet('Stations');
    var ecs           = _getRawSheet('ECs');
    var etpRows       = _getRawSheet('ETP');
    var congesRows    = _getRawSheet('Conges');

    var EC_UAP_FALLBACK = {
      'UE1':'u1','UE2':'u1','UE3':'u1','UE4':'u1','UE5':'u1','UE6':'u1','UE7':'u1',
      'LS':'u2','SB':'u2','FB':'u2'
    };
    var ecIds = {};
    if (uapId) {
      ecs = ecs.filter(function(ec) {
        var uap = ec.uap_id || EC_UAP_FALLBACK[String(ec.id)] || '';
        return String(uap) === String(uapId);
      });
      ecs.forEach(function(ec) { ecIds[String(ec.id)] = true; });
      etpRows    = etpRows.filter(function(e) { return ecIds[String(e.ec_id)]; });
      congesRows = congesRows.filter(function(c) { return ecIds[String(c.ec_id)]; });
    }

    var stationMap = {};
    stations.forEach(function(s) { stationMap[String(s.id)] = s; });
    var ecMap = {};
    ecs.forEach(function(ec) { ecMap[String(ec.id)] = ec; });
    var etpMap = {};
    etpRows.forEach(function(e) {
      var mk = _dateToMois(e.mois) || String(e.mois).substring(0, 7);
      etpMap[mk + '_' + String(e.ec_id)] = parseFloat(e.etp) || 0;
    });

    // Fermetures bâtis
    var fermeturesMap2 = _buildFermeturesMap(_getRawSheet('FermeturesBatis'));

    // Charge en heures par mois+EC + ratio bâtis actifs pondéré par la charge
    var chargeMap     = {};
    var batisRatioMap = {}; // key → {totalW, weightedRatio}
    planningLines.forEach(function(line) {
      if (line.statut !== 'planifié' && line.statut !== 'en_cours') return;
      var debutPpr = line.date_debut_ppr || line.date_debut_prev;
      if (!debutPpr) return;
      var station = stationMap[String(line.station_id)];
      if (!station) return;
      var ecId = String(station.ec_id);
      if (uapId && !ecIds[ecId]) return;
      var mois = _dateToMois(debutPpr);
      if (!mois) return;
      var key = mois + '_' + ecId;

      var nbPers       = Math.max(1, parseInt(station.nb_pers_max_bati_quart) || 1);
      var nbBatisTotal = parseInt(station.nb_batis) || 1;
      var batisFactor  = _getBatisFactor(fermeturesMap2, String(line.station_id), mois, nbBatisTotal);
      var w            = (parseFloat(station.temps_cycle_h) || 0) * nbPers;

      // Charge : non modifiée (le travail par avion est constant)
      if (!chargeMap[key]) chargeMap[key] = { mois: mois, ec_id: ecId, charge_h: 0 };
      chargeMap[key].charge_h += w;

      // Ratio bâtis : batisFactor = nb_batis_actifs/nb_batis, pondéré par la charge
      if (!batisRatioMap[key]) batisRatioMap[key] = { totalW: 0, weightedRatio: 0 };
      batisRatioMap[key].totalW        += w;
      batisRatioMap[key].weightedRatio += batisFactor * w;
    });

    // Congés en ETP-mois par mois+EC
    var congesMap = {};
    congesRows.forEach(function(c) {
      if (!c.ec_id || !c.date_debut || !c.date_fin) return;
      var ecId = String(c.ec_id);
      var deb = c.date_debut instanceof Date ? c.date_debut : new Date(c.date_debut);
      var fin = c.date_fin   instanceof Date ? c.date_fin   : new Date(c.date_fin);
      if (isNaN(deb.getTime()) || isNaN(fin.getTime())) return;
      var cur = new Date(deb.getFullYear(), deb.getMonth(), 1);
      while (cur <= fin) {
        var y = cur.getFullYear(), mo = cur.getMonth();
        var mois = y + '-' + (mo + 1 < 10 ? '0' : '') + (mo + 1);
        var mStart = new Date(y, mo, 1);
        var mEnd   = new Date(y, mo + 1, 0);
        var oStart = deb > mStart ? deb : mStart;
        var oEnd   = fin < mEnd   ? fin : mEnd;
        var overlapDays = _workingDaysBetweenIncl(oStart, oEnd);
        var jo = _joursOuvresMois(y, mo);
        if (jo > 0) {
          var key = mois + '_' + ecId;
          congesMap[key] = (congesMap[key] || 0) + (parseInt(c.nb_personnes) || 1) * overlapDays / jo;
        }
        cur.setMonth(cur.getMonth() + 1);
      }
    });

    var H_PAR_JOUR = 7;
    var result = [];
    var done = {};

    function addEntry(mois, ecId, charge_h) {
      var key = mois + '_' + ecId;
      if (done[key]) return;
      done[key] = true;
      var parts = mois.split('-');
      var jo = _joursOuvresMois(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1);
      var etp_dispo = etpMap[key] || 0;
      var etp_nec   = jo > 0 ? Math.round(charge_h / (jo * H_PAR_JOUR) * 100) / 100 : 0;
      var conges    = Math.round((congesMap[key] || 0) * 100) / 100;

      // Ratio bâtis actifs (pondéré par la charge de chaque station)
      // Fermer 1 bâti sur 2 → batis_actifs_ratio = 0.5 → etp_disponible effectif réduit de 50%
      var bEntry     = batisRatioMap[key];
      var batisRatio = (bEntry && bEntry.totalW > 0) ? bEntry.weightedRatio / bEntry.totalW : 1;
      batisRatio     = Math.round(batisRatio * 100) / 100;
      var etp_dispo_eff = Math.round(etp_dispo * batisRatio * 100) / 100;

      result.push({
        mois: mois,
        ec_id: ecId,
        ec_nom: (ecMap[ecId] || {}).nom || ecId,
        etp_disponible: etp_dispo,
        batis_actifs_ratio: batisRatio,
        etp_necessaire: etp_nec,
        conges_fte: conges,
        surplus: Math.round((etp_dispo_eff - etp_nec - conges) * 100) / 100
      });
    }

    Object.keys(chargeMap).forEach(function(k) {
      addEntry(chargeMap[k].mois, chargeMap[k].ec_id, chargeMap[k].charge_h);
    });
    etpRows.forEach(function(e) {
      var mk = _dateToMois(e.mois) || String(e.mois).substring(0, 7);
      var ch = chargeMap[mk + '_' + String(e.ec_id)];
      addEntry(mk, String(e.ec_id), ch ? ch.charge_h : 0);
    });
    Object.keys(congesMap).forEach(function(k) {
      var mois = k.substring(0, 7);
      var ecId = k.substring(8);
      var ch = chargeMap[k];
      addEntry(mois, ecId, ch ? ch.charge_h : 0);
    });

    result.sort(function(a, b) {
      if (a.mois !== b.mois) return a.mois < b.mois ? -1 : 1;
      return (a.ec_nom < b.ec_nom) ? -1 : 1;
    });
    return result;
  } catch (e) {
    throw new Error('getCapaciteEtp : ' + e.message);
  }
}

// ─────────────────────────────────────────────
// Helpers internes
// ─────────────────────────────────────────────

/** Nombre de jours ouvrés entre deux dates incluses */
function _workingDaysBetweenIncl(dateA, dateB) {
  var a = new Date(dateA); a.setHours(0,0,0,0);
  var b = new Date(dateB); b.setHours(0,0,0,0);
  if (a > b) return 0;
  var count = 0;
  var cur = new Date(a);
  while (cur <= b) {
    var dow = cur.getDay();
    if (dow !== 0 && dow !== 6) count++;
    cur.setDate(cur.getDate() + 1);
  }
  return count;
}

/**
 * Calcule la capacité totale en heures pour un EC sur un mois donné.
 * Formule : ETP * nb_jours_ouvres_mois * h_par_jour_moyen (calculé depuis la conf des stations de l'EC)
 * @param {string} mois — format YYYY-MM
 * @param {string} ecId
 * @param {Object[]} stations
 * @param {Object} etpMap — clé "YYYY-MM_ecId" → valeur ETP
 * @returns {number} capacité en heures
 */
function _calcCapaciteMois(mois, ecId, stations, etpMap) {
  var etp = etpMap[mois + '_' + ecId] || 0;
  if (etp <= 0) return 0;

  // Calcul du nombre de jours ouvrés du mois
  var parts = mois.split('-');
  var year = parseInt(parts[0], 10);
  var month = parseInt(parts[1], 10) - 1; // 0-based
  var joursOuvres = _joursOuvresMois(year, month);

  // Ateliers 2/8, temps effectif par quart = 7h10 → 7h10 par personne et par jour ouvré
  var H_PAR_JOUR_ETP = 7 + 10/60;

  return etp * joursOuvres * H_PAR_JOUR_ETP;
}

/**
 * Convertit une date (objet Date GAS ou string ISO) en format "YYYY-MM".
 * Nécessaire car GAS retourne les dates Sheets comme des objets Date JS, pas des strings.
 */
function _dateToMois(d) {
  if (!d) return null;
  var dt = (d instanceof Date) ? d : new Date(d);
  if (isNaN(dt.getTime())) return null;
  var y = dt.getFullYear();
  var m = dt.getMonth() + 1;
  return y + '-' + (m < 10 ? '0' : '') + m;
}

/**
 * Compte le nombre de jours ouvrés (hors samedi et dimanche) dans un mois.
 * @param {number} year — année (ex: 2025)
 * @param {number} month — mois 0-based (0=janvier)
 * @returns {number}
 */
function _joursOuvresMois(year, month) {
  var count = 0;
  // Dernier jour du mois
  var lastDay = new Date(year, month + 1, 0).getDate();
  for (var d = 1; d <= lastDay; d++) {
    var day = new Date(year, month, d).getDay();
    if (day !== 0 && day !== 6) count++; // 0=dimanche, 6=samedi
  }
  return count;
}

/**
 * Construit un index des fermetures bâtis par station_id.
 * @param {Object[]} rows — lignes de la feuille FermeturesBatis
 * @returns {Object} map station_id → [{debut, fin, nb_batis_actifs}]
 */
function _buildFermeturesMap(rows) {
  var map = {};
  rows.forEach(function(f) {
    var sid = String(f.station_id);
    if (!sid || sid === 'undefined') return;
    if (!map[sid]) map[sid] = [];
    var debut = f.date_debut instanceof Date ? f.date_debut : new Date(f.date_debut);
    var fin   = f.date_fin   instanceof Date ? f.date_fin   : new Date(f.date_fin);
    if (isNaN(debut.getTime()) || isNaN(fin.getTime())) return;
    map[sid].push({
      debut: debut,
      fin:   fin,
      nb_batis_actifs: Math.max(1, parseInt(f.nb_batis_actifs) || 1)
    });
  });
  return map;
}

/**
 * Retourne le facteur de débit bâtis pour une station sur un mois donné.
 * Facteur = nb_batis_actifs / nb_batis_total (ex: 0.5 si 1 bâti fermé sur 2).
 * La charge effective = charge_base / facteur (charge double si facteur = 0.5).
 * @param {Object} fermeturesMap — retourné par _buildFermeturesMap
 * @param {string} stationId
 * @param {string} mois — format "YYYY-MM"
 * @param {number} nbBatisTotal — nb_batis de la station dans Sheets
 * @returns {number} facteur entre 0 (exclu) et 1
 */
function _getBatisFactor(fermeturesMap, stationId, mois, nbBatisTotal) {
  if (!nbBatisTotal || nbBatisTotal <= 1) return 1; // 1 seul bâti → pas de réduction possible
  var ferms = fermeturesMap[stationId];
  if (!ferms || !ferms.length) return 1;

  var parts  = mois.split('-');
  var y      = parseInt(parts[0], 10);
  var mo     = parseInt(parts[1], 10) - 1;
  var mStart = new Date(y, mo, 1);
  var mEnd   = new Date(y, mo + 1, 0); // dernier jour du mois

  // Retenir le minimum de bâtis actifs sur toutes les fermetures qui chevauchent ce mois
  var minActifs = nbBatisTotal;
  ferms.forEach(function(f) {
    if (f.fin >= mStart && f.debut <= mEnd) {
      minActifs = Math.min(minActifs, f.nb_batis_actifs);
    }
  });

  return minActifs / nbBatisTotal; // ex: 1/2 = 0.5 → charge ×2
}
