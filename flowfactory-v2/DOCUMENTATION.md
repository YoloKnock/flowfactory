# FlowFactory v2 — Documentation complète

> Dernière mise à jour : 2026-03-18
> Version déployée : @78
> Deployment ID : `AKfycbxFO8zr6VqF5J1LKiLK49kypy7YELGjqo29peWRIG1F9BQNPcbGMFGZ-MI4fqscsgn_`

---

## 1. Vue d'ensemble

FlowFactory v2 est une **Single Page Application (SPA)** développée en **Google Apps Script (GAS)**. Elle tourne entièrement dans le navigateur et s'appuie sur un **Google Spreadsheet** comme base de données.

### Stack technique
- **Backend** : Google Apps Script (`.gs`), sans framework
- **Frontend** : HTML/CSS/JS vanilla, inclus via `HtmlService`
- **Base de données** : Google Spreadsheet (une feuille = une table)
- **Déploiement** : `clasp push` + `clasp deploy` vers un Deployment ID fixe
- **Build** : `bash deploy.sh` — aplatie `src/` → `dist/`, puis `clasp push`

### Structure des fichiers source
```
flowfactory-v2/
├── deploy.sh               Script de build + push
├── appsscript.json         Config GAS (timezone, scopes)
├── Code.gs                 Point d'entrée HTTP (doGet, getAppConfig)
├── Auth.gs                 Auth, permissions, rowsToObjects, toISODate
├── DataService.gs          CRUD sur toutes les feuilles
├── PlanningService.gs      Génération et calcul des plannings
├── KpiService.gs           KPIs, charge vs capacité
├── Setup.gs                Init feuilles + données de démo
├── index.html              Shell HTML du SPA
├── css/styles.html         Thème dark, variables CSS
└── js/
    ├── app.html            Moteur SPA (App.call, routing, cache, sidebar)
    ├── components.html     UI.showModal, UI.toast, UI.emptyState…
    ├── page-dashboard.html Tableau de bord KPIs
    ├── page-stations.html  Vue stations + flux + vue globale UAP
    ├── page-planning.html  Liste MSN + détail planning + Gantt inline
    ├── page-gantt.html     Vue Gantt globale
    ├── page-effectifs.html Effectifs réels (table éditable mensuelle)
    ├── page-etp.html       Grille ETP par EC et par mois
    ├── page-incidents.html Incidents par MSN/station
    └── page-admin.html     Gestion utilisateurs, rôles, config
```

---

## 2. Architecture SPA

### Bootstrap
1. `doGet()` sert `index.html`
2. `index.html` charge CSS + JS via `<?= include('...') ?>`
3. `App.init()` appelle `google.script.run.getAppConfig()` une seule fois
4. `getAppConfig()` retourne : user, config, uaps, ecs, uap_ecs, stations, dependances, roles
5. L'app monte la sidebar et navigue vers la page initiale

### Routage (js/app.html)
- `App.navigate(page)` remplace le contenu du `#main-content`
- Pages disponibles : `dashboard`, `stations`, `planning`, `gantt`, `effectifs`, `etp`, `incidents`, `admin`
- `App._currentPage` trace la page active pour re-render lors d'un changement UAP

### App.call — communication backend
```javascript
App.call('nomFonction', payload, successCallback, errorCallback)
// → google.script.run.withSuccessHandler(...).nomFonction(payload)
```
- **Cache côté client** : résultats mis en cache avec TTL 5 min
- **Invalidation** : les mutations invalident les caches liés (ex: `saveEffectifField` → invalide `getEffectifs`)
- **Préchargement silencieux** : certaines données sont préchargées en background au démarrage

### Filtre UAP
- `App.activeUap` : `null` (tout) ou un uap_id (`'u1'`, `'u2'`)
- `App.getActiveUapEcIds()` : retourne les EC IDs de l'UAP actif
- Changement UAP → `App.setActiveUap(id)` → re-render de la page courante
- Sélecteur UAP dans la sidebar (haut gauche) : "Tout", "T11", "Barque"

---

## 3. Base de données (Spreadsheet)

### Feuilles et schémas

| Feuille | Colonnes |
|---------|----------|
| **Config** | cle, valeur |
| **UAPs** | id, nom, ordre |
| **ECs** | id, nom, couleur, ordre, uap_id |
| **Stations** | id, ec_id, nb_batis, mode_fonctionnement, nb_pers_max_bati_quart, temps_effectif_quart_h, temps_cycle_h, couleur, actif, jours_travail |
| **Dependances** | station_id, station_precedente_id |
| **MSN** | id, date_entree, date_sortie_finition_prev, date_livraison_prev, priorite, statut, commentaire, uap_id, compagnie |
| **Planning** | id, msn_id, station_id, date_debut_prev, date_fin_prev, date_debut_reelle, date_fin_reelle, statut, valide_par, notes |
| **ETP** | mois, ec_id, etp, source |
| **Incidents** | id, date, msn_id, station_id, description, impact_h, statut, priorite, cree_par |
| **Roles** | id, nom, permissions (JSON array) |
| **Utilisateurs** | email, role_id, ecs_assignes |
| **Effectifs** | id, nom, prenom, taux_dispo, ec_id, reap, tuteur, type, quart, [2025-12 … 2027-01] |

### Conventions dates
- Toutes les dates sont stockées en **YYYY-MM-DD** (string)
- `rowsToObjects()` convertit les Date GAS avec `Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd')` pour éviter le décalage UTC
- Les calculs de planning initialisent les dates à `T12:00:00` (midi) pour être insensibles au fuseau

---

## 4. UAPs et ECs

### Structure
- **UAP u1 = T11** : ECs UE1, UE2, UE3, UE4, UE5, UE6, UE7
- **UAP u2 = Barque** : ECs LS (Lower Shell), SB (Structure), FB (Finition)

### Mapping
- Stocké en feuille ECs (colonne `uap_id`)
- Fallback statique dans `Code.gs` : `EC_UAP_FALLBACK = {UE1:'u1', ..., LS:'u2', ...}`
- `uap_ecs` transmis au client dans `getAppConfig()` : `{u1: ['UE1',...], u2: ['LS','SB','FB']}`

---

## 5. Stations

### Champs clés
| Champ | Description |
|-------|-------------|
| `nb_batis` | Nombre de MSNs pouvant être traités **simultanément** sur cette station |
| `nb_pers_max_bati_quart` | Nombre max de personnes travaillant sur **1 bâti (1 MSN)** par quart |
| `mode_fonctionnement` | Organisation du travail : `1/8`, `2/8`, `3/8` (nb quarts / 8h) |
| `temps_effectif_quart_h` | Heures effectives de travail par quart (ex: 6.5h) |
| `temps_cycle_h` | Durée totale (heures écoulées) d'un MSN sur cette station |
| `jours_travail` | Jours ouvrés : `lun,mar,mer,jeu,ven` (+ sam, dim optionnels) |
| `actif` | Boolean — station visible dans le planning |

### Capacité station
- **Simultanéité MSN** : `nb_batis` MSNs en parallèle
- **Personnel total par quart** : `nb_batis × nb_pers_max_bati_quart`
- **Heures-personne par jour** : `nb_batis × nb_pers_max_bati_quart × nb_quarts × temps_effectif_quart_h`
- **Durée d'un MSN** (jours ouvrés) : `ceil(temps_cycle_h / (nb_quarts × temps_effectif_quart_h))`

### Dépendances
- Table `Dependances` : `station_id` doit attendre que `station_precedente_id` soit terminée
- Tri topologique (`_topologicalSort`) pour l'ordre de génération du planning
- Visualisé dans la vue Flux (SVG avec flèches)

---

## 6. MSN (Missions)

### Cycle de vie
```
Créé → planifié → en_cours → terminé
                  └→ bloqué
```

### Champs
| Champ | Description |
|-------|-------------|
| `id` | Identifiant libre (ex: "MSN 710") |
| `date_entree` | Date d'entrée atelier = point de départ du planning |
| `date_sortie_finition_prev` | Date de sortie finition prévisionnelle |
| `date_livraison_prev` | Date de livraison au client |
| `priorite` | `haute` / `normale` / `basse` |
| `statut` | `en_cours` / `terminé` / `bloqué` |
| `uap_id` | UAP associé (peut être vide = tous) |
| `compagnie` | Compagnie aérienne cliente |

### Planning d'un MSN
Chaque MSN génère des **lignes Planning** (une par station assignée) :
- `date_debut_prev` / `date_fin_prev` : dates prévisionnelles calculées
- `date_debut_reelle` / `date_fin_reelle` : dates réelles (saisies manuellement)
- `statut` : `planifié` / `en_cours` / `terminé` / `bloqué`

---

## 7. Génération du planning

### Modes disponibles (modal "Nouveau MSN")
1. **Automatique (optimisé)** → `genererPlanningMSNOptimise()`
2. **Manuel avec suggestions** → `calculerSuggestionsPlanning()` + `savePlanningManuel()`
3. **Sans planning** → MSN créé vide

### Sélection UAP dans le modal
- L'utilisateur coche les UAPs concernés → seules les stations de ces ECs sont incluses
- Si aucun UAP coché → toutes les stations actives

### Algorithme `genererPlanningMSNOptimise`
Pour chaque station (ordre topologique) :

1. **Date au plus tôt** = max(date_fin des prédécesseurs, date_entree MSN)
2. **Contrainte ETP** : cherche le premier mois où la capacité disponible (en personne-heures) est suffisante. Charge = `temps_cycle_h × nb_pers_max_bati_quart`. Avance mois par mois (max 24 mois).
3. **Contrainte bâtis** : compte les MSNs qui se chevauchent sur cette station. Si `>= nb_batis` slots occupés → avance d'un jour ouvré (max 500 tentatives).
4. **Date fin** = `addWorkingDays(debut, joursOuvres)`
5. **Réservation** : slot ajouté à `slotMap[stationId]`, charge ajoutée à `chargeIndex[ecId]`

### `genererPlanningMSN` (version simple)
Même logique mais sans contrainte ETP — uniquement contrainte bâtis + dépendances.

### Calcul `_calcJoursOuvresStation`
```
jours = ceil(temps_cycle_h / (nb_quarts_par_jour × temps_effectif_quart_h))
```

---

## 8. ETP (Équivalents Temps Plein)

### Deux sources
1. **Calculé depuis Effectifs** (`_calcEtpFromEffectifs`) — source primaire
   - Pour chaque personne × chaque mois : `taux_dispo × effectivité`
   - En formation : effectivité progressive (mois 1→4 = 20%→40%→60%→80%), ETP imputé à l'EC du tuteur
   - Assigné à un EC : effectivité = 100%, ETP imputé à l'EC de la personne
2. **Manuel** — override explicite, uniquement si colonne `source='manuel'` dans la feuille ETP

### Affichage (page ETP)
- Grille : mois en colonnes, ECs en lignes
- Cellules bleues = calculé automatiquement (badge "auto")
- Cellules blanches = saisi manuellement
- Sauvegarde d'une cellule → tag `source='manuel'` en feuille

### Constante
- `ETP_H_PER_MONTH = 160h` (20j ouvrés × 8h) dans les calculs de capacité planning

---

## 9. Effectifs réels

### Structure
- Table mensuelle : colonnes fixes + 14 mois (`2025-12` → `2027-01`)
- Chaque cellule mois = EC assigné (ex: `UE1`) ou `Formation`

### Champs fixes
| Champ | Description |
|-------|-------------|
| `id` | Identifiant unique (ex: `e001`) |
| `nom` / `prenom` | Identité |
| `taux_dispo` | Taux de disponibilité (0.5, 0.8, 1.0) |
| `ec_id` | EC d'affectation principale |
| `type` | `Barque` ou `T11` |
| `quart` | Quart de base stocké : `Matin`, `Après-midi`, `Soirée` |
| `reap` | Nom du REAP responsable |
| `tuteur` | Tuteur (pour les personnes en formation) |

### Quart rotatif
- Les équipes alternent **Matin ↔ Après-midi** chaque semaine (ISO)
- Référence : **semaine 12/2026 (16-22 mars) = semaine paire = inversé**
- Règle : semaine paire → Matin stocké = réellement Après-midi (et vice-versa)
- Soirée ne tourne pas
- Affiché en temps réel dans la colonne sticky "Quart"

### REAPs (6 au total)
| REAP | Équipe | Quart |
|------|--------|-------|
| Dupont Michel | Barque | Matin |
| Martin Jean | Barque | Après-midi |
| Moreau Patrick | T11 équipeA (UE1-UE4) | Matin |
| Lambert Christine | T11 équipeA (UE1-UE4) | Après-midi |
| Girard Paul | T11 équipeB (UE5-UE7) | Matin |
| Rousseau Marc | T11 équipeB (UE5-UE7) | Après-midi |

### Formation
- Uniquement en **début de cursus** (mois consécutifs depuis le 1er mois)
- Durée : 3 ou 4 mois pour les nouveaux (dernier 20% de chaque groupe)
- Pas de "trou" : une fois affecté à un EC, il y reste
- ETP de formation imputé à l'EC du **tuteur**
- Effectivité : 20% / 40% / 60% / 80% (mois 1 à 4)

### Filtres
- Recherche nom/prénom
- Quart (filtre sur le quart actuel calculé)
- REAP
- Type (Barque/T11) — pills cliquables, OR forcé par le filtre UAP
- Bouton "+ Ajouter" → modal avec champs obligatoires (Nom, Prénom, EC)
- Icône poubelle par ligne → suppression avec confirmation

### Effets colonne Quart sticky
- 4 colonnes sticky : Nom (left:0), Prénom (left:90px), EC (left:190px), Quart (left:250px)

---

## 10. Rôles et permissions

### Rôles par défaut
| Rôle | Permissions |
|------|-------------|
| Directeur | Toutes |
| Responsable production | Tout sauf configurer_site, gerer_roles |
| Chef EC | voir_*, editer_planning, editer_incidents, valider_passages |
| REAP | voir_*, editer_incidents |
| Viewer | voir_* uniquement |

### Permissions disponibles
```
voir_dashboard, voir_gantt, voir_stations, voir_incidents, voir_planning,
voir_etp, voir_effectifs,
editer_stations, editer_planning, editer_incidents, editer_etp, editer_effectifs,
valider_passages, configurer_site, gerer_roles, gerer_utilisateurs
```

### Bootstrap admin
Au premier accès, si aucun utilisateur en base : l'email courant reçoit automatiquement le rôle Directeur.

---

## 11. Vue Stations

### Deux sous-vues
1. **Vue Liste** (`vue=liste`) : tableau de toutes les stations de l'UAP actif, avec détail par station (cliquable)
2. **Vue Flux** (`vue=flux`) : SVG interactif avec boxes EC + flèches de dépendances, drag & drop des positions
3. **Vue Globale** (`vue=globale`) : cards SVG par UAP avec barres Avancement + Charge ETP

### Avancement (vue globale)
- % de missions (MSN) **terminées** parmi toutes les missions assignées à cet EC
- Vert 100% = terminé, Bleu X% = en cours, Rouge = bloqué, Gris = en attente

### Charge ETP (vue globale)
- `charge_h` = somme `temps_cycle_h × nb_pers_max_bati_quart` pour chaque ligne planning active
- `capacite_h` = ETP × jours ouvrés du mois × h/jour moyen des stations de l'EC
- Ratio = charge / capacité (rouge > 100%, orange > 80%, vert sinon)

### Goulot
- Calculé dans `calcBesoinPersonnes()` : nb personnes nécessaires vs capacité max de la station
- `goulot = true` si `brut > nb_batis × nb_pers_max_bati_quart`

---

## 12. KPIs (Dashboard)

Appelé via `getKPIs()`. Retourne :
- `msns_actifs` : count MSNs en_cours
- `incidents_ouverts` : incidents non résolus
- `retards` : lignes planning dépassant date_fin_prev et non terminées
- `taux_on_time` : % lignes terminées dans les délais
- `charge_vs_capacite` : ratio global sur le mois courant

---

## 13. Incidents

Champs : id, date, msn_id, station_id, description, impact_h (heures perdues), statut, priorite, cree_par

Statuts : `ouvert` / `en_cours` / `résolu`
Priorités : `critique` / `haute` / `normale` / `basse`

---

## 14. Initialisation / Setup

### Procédure initiale (une seule fois)
Depuis l'éditeur Apps Script :
1. `setupSheets()` — crée les feuilles avec les bons en-têtes
2. `loadRealData()` — charge UAPs, ECs, Config (ou `setupAndLoad()` fait les deux)
3. `initEffectifs()` — génère 200 effectifs de démo (70 Barque + 130 T11)
4. `initStations()` — génère les stations de démo avec dépendances

### Après une modification du schéma
Toujours relancer `setupSheets()` avant `initEffectifs()` pour que les en-têtes soient corrects.

### Sources de données réelles prévues
- `01_Planning_Production.xlsx`
- `02_Presences_ETP.xlsx`
- `03_Parametrage_Stations.xlsx`

---

## 15. Déploiement

```bash
# Build + push vers Apps Script
bash deploy.sh

# Créer une nouvelle version sur le deployment fixe
cd dist
clasp deploy --deploymentId "AKfycbxFO8zr6VqF5J1LKiLK49kypy7YELGjqo29peWRIG1F9BQNPcbGMFGZ-MI4fqscsgn_" --description "description"
```

Le `deploy.sh` :
1. Nettoie `dist/`
2. Copie les `.gs` et `appsscript.json`
3. Aplatit les chemins `include('js/xxx')` → `include('js_xxx')` dans `index.html`
4. Copie `css/styles.html` → `css_styles.html`, `js/*.html` → `js_*.html`
5. `clasp push` depuis `dist/`

---

## 16. Points techniques importants

### Dates — bug timezone corrigé
- `rowsToObjects()` utilisait `val.toISOString()` → décalage UTC (ex: 17/03 stocké → lu comme 16/03)
- Corrigé : `Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd')`
- `toISODate()` idem
- Calculs de planning : dates initialisées à `T12:00:00` pour être insensibles au fuseau

### Filtre UAP T11 vide — bug corrigé
- Cause : `_filters.type='Barque'` persistait entre renders. En vue T11 + filtre Barque → 0 résultats
- Corrigé dans `_getFiltered()` : si `uapType` actif, ignore `_filters.type` (priorité exclusive)

### ETP priorité — calculé > manuel
- L'ETP calculé depuis Effectifs est la **source primaire**
- L'ETP manuel (feuille ETP) n'override que si colonne `source='manuel'`
- Anciennes données sans colonne source sont ignorées (évite l'override involontaire)

### Cache invalidation (app.html)
Carte mutation → caches à invalider :
```javascript
'saveEffectifField'  → ['getEffectifs']
'addEffectif'        → ['getEffectifs']
'deleteEffectif'     → ['getEffectifs']
'savePlanningManuel' → ['getPlanning']
'saveMSN'            → ['getMSNs']
// etc.
```

### Appel GAS unique paramètre
`google.script.run.maFonction(args)` n'accepte qu'**un seul argument**.
Pour passer plusieurs valeurs → utiliser un objet : `{msnId, ecIds, dateEntree, ...}`
Les fonctions backend acceptent souvent `args` en string OU objet pour rétro-compatibilité.

---

## 17. Améliorations futures connues

- **ETP → Effectifs réels** : le lien est fait mais les stations/ECs de Barque (LS/SB/FB) correspondent aux stations physiques, remplacer les ETP manuels par les calculs automatiques en production
- **REAP data** : après chaque `initEffectifs()`, vérifier que les 6 REAPs sont bien présents
- **Quart dans mauvaise colonne** : si la colonne `quart` apparaît dans le mois Dec 2025 → relancer `setupSheets()` puis `initEffectifs()`
- **Sources réelles** : intégrer les fichiers Excel de production (Planning, Présences, Paramétrage)
- **Passage de statut** : la permission `valider_passages` est prévue mais la logique n'est pas encore implémentée
