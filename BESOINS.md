# FlowFactory v2 — Cahier des besoins
> Application de pilotage de production — Airbus Atlantic, site de Méaulte
> Basé sur les fichiers réels de production (testbus/)

---

## 0. Principe fondamental — Sheets = Source de vérité unique

> **L'application ne stocke aucune donnée en dehors de Google Sheets.**
> L'interface web est uniquement un outil de lecture et de saisie confortable.
> Toute action dans l'interface écrit immédiatement dans le Sheet correspondant.
> Toute modification directe dans le Sheet est reflétée dans l'app au prochain chargement.

Ce principe s'applique à **tout** :
- La configuration des stations, ECs, bâtis → feuille `Stations` et `ECs`
- Le planning prévisionnel et réel → feuille `Planning`
- Les ETP mensuels → feuille `ETP`
- Les incidents → feuille `Incidents`
- Les rôles et utilisateurs → feuilles `Roles` et `Utilisateurs`

**Conséquences concrètes :**
- Un chef d'EC peut modifier les temps de cycle directement dans le Sheet `Stations` — l'app les lit à la prochaine ouverture
- Un responsable peut coller les données du planning Excel directement dans le Sheet `Planning` — l'app les affiche sans manipulation
- Il n'y a **aucune donnée hardcodée** dans le code de l'application
- Il n'y a **pas de base de données interne** : les Sheets sont la base de données
- Le bouton "Initialiser" en admin crée les feuilles vides avec les bons en-têtes — rien de plus

---

## 1. Contexte

FlowFactory est une application web interne construite sur **Google Apps Script**.
Elle lit et écrit dans un **Google Sheets dédié** qui sert de base de données.

**Problème résolu :** le planning est actuellement dans un Excel statique (`01_Planning_Production.xlsx`),
les ETP dans un autre (`02_Presences_ETP.xlsx`), le paramétrage des stations dans un troisième
(`03_Parametrage_Stations.xlsx`). Aucune vue consolidée, pas de suivi des écarts planifié/réel,
pas de traçabilité des incidents.

**Solution :** un Google Sheets unique contient toutes ces données. L'application web
est une interface de visualisation et de saisie sur ce Sheets. Les utilisateurs qui préfèrent
travailler directement dans Sheets peuvent le faire — l'app reflétera leurs modifications.

**Utilisateurs :** responsables de production, chefs d'EC, opérateurs. Interface simple, dark mode.

---

## 2. Terminologie métier (vocabulaire réel)

| Terme | Définition |
|-------|-----------|
| **MSN** | Numéro de série de l'avion (ex: MSN 700, MSN 701…) |
| **EC** | Ensemble de Construction — grand sous-ensemble de l'avion. 4 ECs : Pointe avant, Fuselage central, Voilure, Empennage |
| **Station** | Poste de travail au sein d'un EC. Ex: PA-500, FC-520, VL-560. Un MSN passe par toutes les stations de chaque EC |
| **Bâti** | Poste de travail physique dans une station. Une station peut avoir plusieurs bâtis (ex : FC-500 a 3 bâtis) — permet de traiter plusieurs MSN en parallèle |
| **ETP** | Équivalent Temps Plein — effectif mensuel présent par EC |
| **Temps de cycle** | Durée théorique d'une station pour 1 MSN, exprimée en **heures** |
| **Mode de fonctionnement** | Équipe(s) de travail : 1/8 (journée), 2/8 (2×8h), 3/8 (3×8h) |
| **Station précédente** | Dépendance : une station ne peut démarrer que quand ses prédécesseurs sont terminés (peut être multiple) |
| **Date sortie finition** | Date prévisionnelle où le MSN sort de la dernière station de finition |
| **Date livraison** | Date contractuelle de livraison du MSN au client |

---

## 3. Données réelles (source : fichiers testbus/)

Ces données servent de **référence pour remplir les Sheets** au démarrage.
Elles ne sont pas intégrées dans le code — elles sont copiées dans les Sheets,
soit manuellement, soit via le script `Setup.gs`.

### 3.1 MSNs en production (10 avions)
| MSN | Première station | Sortie finition (prév.) | Livraison (prév.) |
|-----|-----------------|------------------------|-------------------|
| MSN 700 | PA-500 : 07/01/2026 | 14/09/2026 | 26/10/2026 |
| MSN 701 | PA-500 : 10/02/2026 | 19/10/2026 | 30/11/2026 |
| MSN 702 | PA-500 : 17/03/2026 | 23/11/2026 | 04/01/2027 |
| MSN 703 | PA-500 : 23/04/2026 | 28/12/2026 | 08/02/2027 |
| MSN 704 | PA-500 : 26/05/2026 | 01/02/2027 | 15/03/2027 |
| MSN 705 | PA-500 : 01/07/2026 | 08/03/2027 | 19/04/2027 |
| MSN 706 | PA-500 : 04/08/2026 | 12/04/2027 | 24/05/2027 |
| MSN 707 | PA-500 : 08/09/2026 | 17/05/2027 | 28/06/2027 |
| MSN 708 | PA-500 : 13/10/2026 | 21/06/2027 | 02/08/2027 |
| MSN 709 | PA-500 : 18/11/2026 | 26/07/2027 | 06/09/2027 |

### 3.2 Stations par EC (29 stations au total)

Ces paramètres sont stockés dans la feuille `Stations` du Google Sheets.
Ils peuvent être modifiés directement dans le Sheet ou via la page "Stations" de l'app.

#### Pointe avant (PA) — 8 stations
| Station | Bâtis | Mode | Pers./bâti/quart | Cycle (h) | Stations précédentes |
|---------|-------|------|------------------|-----------|----------------------|
| PA-500 | 2 | 2/8 | 3 | 48 | — |
| PA-510 | 2 | 1/8 | 2 | 24 | PA-500 |
| PA-520 | 1 | 2/8 | 2 | 16 | PA-510 |
| PA-540 | 1 | 2/8 | 3 | 32 | — |
| PA-560 | 2 | 2/8 | 4 | 56 | PA-520, PA-540 |
| PA-570 | 1 | 1/8 | 2 | 20 | PA-560 |
| PA-600 | 1 | 2/8 | 3 | 36 | PA-570 |
| PA-650 | 1 | 1/8 | 2 | 12 | PA-600 |

#### Fuselage central (FC) — 8 stations
| Station | Bâtis | Mode | Pers./bâti/quart | Cycle (h) | Stations précédentes |
|---------|-------|------|------------------|-----------|----------------------|
| FC-500 | 3 | 2/8 | 4 | 64 | — |
| FC-505 | 2 | 2/8 | 4 | 60 | — |
| FC-520 | 2 | 3/8 | 3 | 72 | FC-500, FC-505 |
| FC-530 | 1 | 2/8 | 2 | 28 | — |
| FC-550 | 2 | 2/8 | 3 | 40 | FC-520, FC-530 |
| FC-570 | 1 | 2/8 | 4 | 48 | FC-550 |
| FC-600 | 1 | 2/8 | 3 | 32 | FC-570 |
| FC-650 | 1 | 1/8 | 2 | 16 | FC-600 |

#### Voilure (VL) — 8 stations
| Station | Bâtis | Mode | Pers./bâti/quart | Cycle (h) | Stations précédentes |
|---------|-------|------|------------------|-----------|----------------------|
| VL-500 | 2 | 3/8 | 4 | 80 | — |
| VL-505 | 2 | 3/8 | 4 | 76 | — |
| VL-510 | 2 | 2/8 | 3 | 36 | VL-500 |
| VL-515 | 2 | 2/8 | 3 | 36 | VL-505 |
| VL-540 | 1 | 2/8 | 3 | 40 | — |
| VL-560 | 2 | 3/8 | 5 | 96 | VL-510, VL-515, VL-540 |
| VL-600 | 1 | 2/8 | 3 | 32 | VL-560 |
| VL-650 | 1 | 2/8 | 3 | 28 | VL-560 |

#### Empennage (EM) — 5 stations
| Station | Bâtis | Mode | Pers./bâti/quart | Cycle (h) | Stations précédentes |
|---------|-------|------|------------------|-----------|----------------------|
| EM-500 | 1 | 2/8 | 3 | 32 | — |
| EM-510 | 1 | 1/8 | 2 | 18 | EM-500 |
| EM-530 | 1 | 2/8 | 2 | 24 | — |
| EM-550 | 1 | 2/8 | 3 | 36 | EM-510, EM-530 |
| EM-600 | 1 | 1/8 | 2 | 14 | EM-550 |

### 3.3 ETP mensuels par EC (stockés dans la feuille `ETP`)
| Mois | Pointe avant | Fuselage central | Voilure | Empennage |
|------|-------------|-----------------|---------|-----------|
| Janv. 2026 | 10,9 | 18,6 | 23,7 | 9,4 |
| Févr. 2026 | 13,2 | 19,5 | 24,0 | 10,9 |
| Mars 2026 | 13,1 | 16,6 | 24,0 | 9,3 |
| Avr. 2026 | 11,2 | 16,6 | 23,7 | 9,6 |
| Mai 2026 | 13,1 | 17,6 | 20,1 | 10,8 |
| … | … | … | … | … |
| (18 mois de janv. 2026 à juin 2027) | | | | |

---

## 4. Architecture données Google Sheets

Chaque feuille est une "table". L'app lit et écrit **uniquement** sur ces feuilles.
Un utilisateur peut aussi modifier les feuilles directement — l'app s'adapte.

---

### Feuille `Config`
Configuration générale du site. Clés/valeurs éditables via l'interface admin ou directement dans le Sheet.

| Colonne | Type | Exemple |
|---------|------|---------|
| cle | texte | nom_site |
| valeur | texte | Méaulte · Airbus Atlantic |

Clés prévues : `nom_site`, `programme`, `timezone`, `jours_feries` (JSON liste de dates)

---

### Feuille `ECs`
Les Ensembles de Construction. Renseignée au démarrage, modifiable via l'interface ou directement.

| Colonne | Type | Exemple |
|---------|------|---------|
| id | texte | PA |
| nom | texte | Pointe avant |
| couleur | texte | #3B82F6 |
| ordre | nombre | 1 |

---

### Feuille `Stations`
Le paramétrage complet de chaque station. **C'est la feuille clé de configuration.**
Tout ce qui est dans `03_Parametrage_Stations.xlsx` vit ici.
Modifiable via la page "Stations" de l'app **ou directement dans le Sheet**.

| Colonne | Type | Exemple |
|---------|------|---------|
| id | texte | PA-500 |
| ec_id | texte | PA |
| nb_batis | nombre | 2 |
| mode_fonctionnement | texte | 2/8 |
| nb_pers_max_bati_quart | nombre | 3 |
| temps_effectif_quart_h | nombre | 6,5 |
| temps_cycle_h | nombre | 48 |
| couleur | texte | #3B82F6 |
| actif | booléen | true |

> **Exemple de workflow direct Sheets :** un chef d'EC change le temps de cycle d'une station de 48h à 52h
> directement dans le Sheet `Stations` → le Gantt recalcule automatiquement les dates de fin prévisionnelles
> au prochain chargement de la page.

---

### Feuille `Dependances`
Les liens entre stations (une ligne par dépendance).
Modifiable via la vue flux de la page "Stations" ou directement dans le Sheet.

| Colonne | Type | Exemple |
|---------|------|---------|
| station_id | texte | PA-560 |
| station_precedente_id | texte | PA-520 |

PA-560 ayant 2 prédécesseurs : 2 lignes dans cette feuille (PA-520 et PA-540).

---

### Feuille `MSN`
Un MSN par ligne. Tout ce qui est dans `01_Planning_Production.xlsx` (colonne MSN) vit ici.
Ajout possible via l'interface ou directement dans le Sheet.

| Colonne | Type | Exemple |
|---------|------|---------|
| id | texte | MSN 700 |
| date_entree | date | 07/01/2026 |
| date_sortie_finition_prev | date | 14/09/2026 |
| date_livraison_prev | date | 26/10/2026 |
| priorite | texte | haute / normale / basse |
| statut | texte | en_cours / terminé / livré |
| commentaire | texte | (libre) |

---

### Feuille `Planning`
**C'est la feuille centrale** — une ligne par couple (MSN × Station).
Contient les dates prévisionnelles (issues du fichier Excel) et les dates réelles (saisies au fil de la production).
Peut être préremplie en collant directement les données de `01_Planning_Production.xlsx`.

| Colonne | Type | Exemple |
|---------|------|---------|
| id | nombre | 1 |
| msn_id | texte | MSN 700 |
| station_id | texte | PA-500 |
| date_debut_prev | date | 07/01/2026 |
| date_fin_prev | date | 11/01/2026 |
| date_debut_reelle | date | 09/01/2026 *(vide si pas encore démarré)* |
| date_fin_reelle | date | *(vide si pas encore terminé)* |
| statut | texte | planifié / en_cours / terminé / bloqué |
| valide_par | texte | email |
| notes | texte | |

> `date_fin_prev` est calculée par l'app à partir de `date_debut_prev` + `temps_cycle_h`
> de la station, selon son mode de fonctionnement. Elle peut aussi être saisie/écrasée directement dans le Sheet.

> **Workflow direct Sheets possible :** coller les 290 lignes de `01_Planning_Production.xlsx`
> dans cette feuille (en ajustant les noms de colonnes) → l'app affiche immédiatement le Gantt complet.

---

### Feuille `ETP`
Les effectifs mensuels par EC. Correspond à `02_Presences_ETP.xlsx`.
Saisie via la page "ETP" de l'app ou directement dans le Sheet (coller depuis Excel).

| Colonne | Type | Exemple |
|---------|------|---------|
| mois | texte | 2026-01 |
| ec_id | texte | PA |
| etp | nombre | 10,9 |

---

### Feuille `Incidents`
Déclarations d'incidents. Toujours écrit via l'interface (mais lisible/modifiable dans le Sheet).

| Colonne | Type | Exemple |
|---------|------|---------|
| id | nombre | 1 |
| date | date | 2026-03-10 |
| msn_id | texte | MSN 700 |
| station_id | texte | PA-560 |
| description | texte | Pièce non conforme |
| impact_h | nombre | 8 |
| statut | texte | ouvert / en_cours / résolu |
| priorite | texte | critique / haute / moyenne / basse |
| cree_par | texte | email |

---

### Feuille `Roles`
| Colonne | Type | Exemple |
|---------|------|---------|
| id | nombre | 1 |
| nom | texte | Responsable production |
| permissions | JSON | ["voir_dashboard","valider_passages",...] |

---

### Feuille `Utilisateurs`
| Colonne | Type | Exemple |
|---------|------|---------|
| email | texte | hugo@airbus.com |
| role_id | nombre | 1 |
| ecs_assignes | texte | ["PA","FC"] ou "tous" |

---

## 5. Fonctionnalités par module

### Module 1 — Dashboard KPI
**Lit depuis :** `Planning`, `MSN`, `ETP`, `Incidents`, `Stations`

- Nombre de MSN en cours / terminés / en retard
- **Avancement par MSN** : barre de progression (nb stations terminées / total)
- **Retards** : MSN dont la date réelle dépasse la date prévisionnelle
- **OTD** (On Time Delivery) : % MSN livrés dans les délais
- **Incidents ouverts** par criticité
- **Alertes** : MSN bloqués, livraisons < 30 jours
- Incidents récents (5 derniers)

---

### Module 2 — Gantt de production
**Lit depuis :** `Planning`, `Stations`, `MSN`, `ECs`, `Incidents`
**Écrit vers :** `Planning` (statut, dates réelles, notes)

Le Gantt est entièrement piloté par ce qui est dans le Sheet `Planning`.
Si quelqu'un colle des données dans le Sheet, le Gantt se met à jour.

#### Vues
- **Vue par MSN** : toutes les stations d'un seul MSN sur une ligne de temps
- **Vue par Station** : tous les MSN sur une station donnée (lecture de la charge)
- **Vue globale** : tous les MSN, groupés par EC

#### Barres
- **Barre grise** : planifié (`date_debut_prev` → `date_fin_prev`)
- **Barre colorée** : réel (`date_debut_reelle` → `date_fin_reelle` ou aujourd'hui)
  - Vert : dans les temps
  - Orange : retard < 5 jours
  - Rouge : retard ≥ 5 jours ou statut "bloqué"
- **Ligne "aujourd'hui"** : trait vertical
- **Icône alerte** sur les stations avec incident ouvert

#### Interactions (chaque action écrit dans le Sheet)
- Clic sur une barre → fiche de l'opération
- Depuis la fiche : saisir la date de début réelle → écrit `date_debut_reelle` dans `Planning`
- Valider la fin d'une station → écrit `date_fin_reelle` + `statut = terminé` + `valide_par` dans `Planning`
- Marquer comme bloqué → écrit `statut = bloqué` dans `Planning`
- Ajouter une note → écrit `notes` dans `Planning`
- Filtres : par MSN, par EC, par station, par statut, par période
- Zoom : semaine / mois / trimestre

#### Calcul de la date de fin prévisionnelle
```
temps_cycle_h / (nb_quarts_par_jour × temps_effectif_quart_h) = nb_jours_ouvrés
```
Exemple PA-500 en 2/8 : 48 h / (2 × 6,5 h) ≈ 3,7 jours

Ce calcul est fait **à partir des données lues dans la feuille `Stations`** — si le temps
de cycle change dans le Sheet, le calcul change automatiquement.

---

### Module 3 — Stations (configuration des ateliers)
**Lit depuis :** `Stations`, `ECs`, `Dependances`
**Écrit vers :** `Stations`, `ECs`, `Dependances`

L'interface est une façade sur les feuilles `Stations`, `ECs` et `Dependances`.
**Toute modification dans l'interface écrit immédiatement dans le Sheet.**
Un utilisateur peut aussi modifier ces feuilles directement — l'app le reflète.

#### Page liste
- Stations groupées par EC, avec tous leurs paramètres lus depuis le Sheet
- Bouton "Modifier" → formulaire qui écrit dans `Stations`
- Bouton "Ajouter" → formulaire qui ajoute une ligne dans `Stations`
- Bouton "Supprimer" → supprime la ligne dans `Stations`

#### Vue flux (graphe de dépendances)
- Graphe orienté par EC : boîtes (stations) + flèches (dépendances)
- Données lues depuis `Stations` + `Dependances`
- Ajouter/supprimer un lien → écrit/supprime une ligne dans `Dependances`
- Le graphe reflète toujours l'état du Sheet

#### Paramètres modifiables par station (via formulaire ou directement dans le Sheet)
- Nombre de bâtis
- Mode de fonctionnement (1/8, 2/8, 3/8)
- Nombre de personnes max / bâti / quart
- Temps effectif par quart (h)
- Temps de cycle (h)
- Couleur d'affichage
- Stations précédentes (dépendances)

---

### Module 4 — Planning MSN
**Lit depuis :** `MSN`, `Planning`, `Stations`, `Dependances`
**Écrit vers :** `MSN`, `Planning`

#### Liste des MSN
- Lue depuis le Sheet `MSN`
- Statut calculé à partir du Sheet `Planning`
- Ajout d'un nouveau MSN → écrit dans `MSN` + génère les lignes vides dans `Planning`

#### Fiche MSN
- Tableau de toutes les stations avec les dates prév. / réelles lues depuis `Planning`
- Saisie d'une date de début réelle → écrit dans `Planning`
- Validation de passage → met à jour `Planning` (date_fin_reelle, statut, valide_par)
  et ouvre les stations suivantes (selon `Dependances`) en écrivant de nouvelles lignes dans `Planning`

---

### Module 5 — ETP / Capacité
**Lit depuis :** `ETP`, `ECs`, `Planning`, `Stations`
**Écrit vers :** `ETP`

#### Tableau de saisie ETP
- Grille mois × EC
- Chaque cellule est lue depuis la feuille `ETP`
- Modification d'une cellule → écrit dans `ETP`
- Possibilité de coller plusieurs cellules depuis Excel directement dans le Sheet `ETP`

#### Graphe charge / capacité par EC et par mois
- **Capacité disponible** : lu depuis `ETP` (ETP × jours ouvrés × h/quart)
- **Charge théorique** : calculée depuis `Planning` + `Stations` (temps de cycle des opérations actives)
- Visualisation saturation / sous-charge

---

### Module 6 — Incidents
**Lit depuis :** `Incidents`, `MSN`, `Stations`
**Écrit vers :** `Incidents`

- Formulaire de déclaration → ajoute une ligne dans `Incidents`
- Liste filtrée lue depuis `Incidents`
- Résolution d'un incident → met à jour la ligne dans `Incidents`
- Lien Gantt : l'app lit les incidents ouverts et affiche des alertes sur les barres concernées

---

### Module 7 — Administration
**Lit depuis :** `Roles`, `Utilisateurs`, `Config`, `ECs`
**Écrit vers :** `Roles`, `Utilisateurs`, `Config`

- Gestion des rôles (matrice de permissions) → écrit dans `Roles`
- Gestion des utilisateurs → écrit dans `Utilisateurs`
- Configuration du site → écrit dans `Config`
- **Initialisation du Sheets** : crée les feuilles vides avec les bons en-têtes (une seule fois, au démarrage)
  → ne pré-remplit aucune donnée, les feuilles sont ensuite remplies via l'interface ou via copier-coller depuis les Excel

---

## 6. Système de rôles et permissions

### Rôles prévus
| Rôle | Profil |
|------|--------|
| Directeur | Vue complète, toutes modifications, admin |
| Responsable production | Valide les passages, crée incidents, voit les KPIs |
| Chef EC | Idem responsable, limité à ses ECs assignés |
| Opérateur | Saisit les dates réelles, consulte son EC |
| Lecture seule | Consultation uniquement (Gantt, Dashboard) |

### Permissions disponibles
**Consultation :** `voir_dashboard`, `voir_gantt`, `voir_stations`, `voir_incidents`, `voir_planning`, `voir_etp`

**Édition :** `editer_stations`, `editer_planning`, `editer_incidents`, `editer_etp`

**Action :** `valider_passages`

**Admin :** `configurer_site`, `gerer_roles`, `gerer_utilisateurs`

> Les permissions sont vérifiées **côté serveur** (dans les fichiers .gs) à chaque appel.
> L'interface masque les boutons non autorisés, mais ce n'est pas la garantie — c'est le serveur.

---

## 7. Ce qui change par rapport à la v1

| Aspect | v1 (générique) | v2 (Airbus réel) |
|--------|---------------|-----------------|
| Principe | App avec données de démo hardcodées | **Sheets = source de vérité, app = interface** |
| Données initiales | Bouton "Charger démo" (données dans le code) | **Initialisation vide + saisie ou copier-coller Excel** |
| Unité de temps | Jours | **Heures** (temps de cycle) |
| Structure | Ateliers plats | **EC → Stations** (hiérarchie 2 niveaux) |
| Postes physiques | Non | **Bâtis** (1 station = N bâtis en parallèle) |
| Dépendances | 1 prédécesseur max | **N prédécesseurs** (ex: VL-560 ← VL-510, VL-515, VL-540) |
| Capacité | Non | **ETP mensuels par EC** |
| MSN | "Produits" génériques | MSN 700-709… |
| Dates produit | date_entree | **date_sortie_finition + date_livraison** |
| Config ateliers | Interface uniquement | **Interface OU directement dans le Sheet** |
| Multi-sites | Oui (Usines) | Non requis (site unique Méaulte) |

---

## 8. Structure des fichiers Apps Script (v2)

```
flowfactory-v2/
├── Code.gs                    # doGet(), routing, bootstrap
├── Auth.gs                    # Authentification et permissions
├── DataService.gs             # CRUD : lit et écrit sur toutes les feuilles Sheets
│                              # Aucune donnée n'est stockée ailleurs que dans Sheets
├── PlanningService.gs         # Calculs : dates fin prév. (depuis Stations), retards, avancement
├── KpiService.gs              # KPIs : OTD, charge vs capacité (depuis ETP + Planning)
├── ExportService.gs           # Export du contenu des Sheets en Excel
├── Setup.gs                   # Création des feuilles vides (exécuté une seule fois)
│
├── index.html                 # Shell SPA
├── css/
│   └── styles.html            # Dark theme industriel
├── js/
│   ├── app.html               # Routeur SPA
│   ├── components.html        # Composants réutilisables
│   ├── page-dashboard.html    # Dashboard KPI (lecture Planning + ETP + Incidents)
│   ├── page-gantt.html        # Gantt interactif (lecture + écriture Planning)
│   ├── page-stations.html     # Stations + flux visuel (lecture + écriture Stations/Dependances)
│   ├── page-planning.html     # Planning MSN, saisie dates réelles (lecture + écriture Planning)
│   ├── page-etp.html          # ETP / capacité (lecture + écriture ETP)
│   ├── page-incidents.html    # Incidents (lecture + écriture Incidents)
│   └── page-admin.html        # Rôles, utilisateurs, config (lecture + écriture Roles/Utilisateurs/Config)
```

---

## 9. Mise en route — comment peupler les Sheets

### Option A — Via copier-coller direct dans les Sheets (recommandé pour le démarrage)
1. Exécuter `Setup.gs` → crée les feuilles vides avec les bons en-têtes
2. Copier les données de `03_Parametrage_Stations.xlsx` dans la feuille `Stations`
3. Copier les données de `01_Planning_Production.xlsx` dans la feuille `Planning` (ajuster les noms de colonnes)
4. Copier les données de `02_Presences_ETP.xlsx` dans la feuille `ETP`
5. Créer les ECs (PA, FC, VL, EM) dans la feuille `ECs`
6. L'app est opérationnelle

### Option B — Via l'interface de l'app
1. Exécuter `Setup.gs` → crée les feuilles vides
2. Dans "Administration" → créer les ECs
3. Dans "Stations" → saisir station par station les paramètres
4. Dans "Planning" → ajouter les MSN et les dates

### Les deux modes sont combinables
Démarrer par Option A pour les données de volume (les 290 lignes de planning),
utiliser Option B au quotidien pour les mises à jour.

---

## 10. Charte graphique

- **Thème** : dark mode (fond `#0f172a`, cartes `#1e293b`)
- **Accents** : sky-500 `#0ea5e9`, emerald-500 `#10b981`, red-500 `#ef4444`, amber-500 `#f59e0b`
- **Police** : DM Sans (Google Fonts) ou system-ui
- **Border-radius** : 12-16px
- **Badges statuts** :
  - Planifié → gris
  - En cours → bleu
  - Terminé → vert
  - Bloqué → rouge
  - En retard → orange

---

## 11. Contraintes techniques

- Apps Script : pas d'import ES6, pas de framework, pas de localStorage
- `google.script.run` pour tous les appels backend (asynchrone, timeout 6 min)
- Lectures Sheets en batch (`getDataRange().getValues()`), jamais cellule par cellule
- Vérification des permissions **côté serveur** (dans les .gs), jamais côté client uniquement
- Cache `CacheService` pour les données de configuration statiques (Stations, ECs) — expire 6h
- **Invalidation du cache** à chaque écriture : si l'interface modifie une station, le cache est vidé

---

## 12. Plan de développement suggéré

### Phase 1 — Fondations
1. `Setup.gs` : crée les feuilles vides avec bons en-têtes
2. `DataService.gs` : fonctions CRUD pour chaque feuille (lire, écrire, modifier, supprimer)
3. `Auth.gs` : récupération de l'utilisateur, vérification des permissions depuis la feuille `Roles`
4. `Code.gs` : routing et shell
5. `index.html` + navigation

### Phase 2 — Stations & Planning
6. `page-stations.html` : liste lue depuis `Stations`, formulaire d'édition qui écrit dans `Stations`, flux visuel depuis `Dependances`
7. `PlanningService.gs` : calcul `date_fin_prev` depuis `Stations`, détection retards
8. `page-planning.html` : fiche MSN lue depuis `Planning`, saisie dates réelles qui écrit dans `Planning`

### Phase 3 — Gantt
9. `page-gantt.html` : rendu Gantt lu entièrement depuis `Planning` + `Stations`, actions qui écrivent dans `Planning`

### Phase 4 — KPI & ETP
10. `KpiService.gs` : calculs lus depuis `Planning`, `ETP`, `Stations`
11. `page-dashboard.html` : dashboard
12. `page-etp.html` : grille ETP lue et écrite dans `ETP`

### Phase 5 — Incidents & Admin
13. `page-incidents.html` : liste depuis `Incidents`, formulaire qui écrit dans `Incidents`
14. `page-admin.html` : gestion rôles/utilisateurs qui écrit dans `Roles`/`Utilisateurs`
15. `ExportService.gs` : export du contenu des Sheets
