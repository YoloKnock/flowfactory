# CLAUDE.md — FlowFactory v2

## Projet

Application web de pilotage de production industrielle pour Airbus Atlantic (site Méaulte).
Tourne sur **Google Apps Script** + **Google Sheets** (source de vérité unique).
L'interface lit et écrit dans Sheets — comme un Power BI interactif.

> Pour les détails métier complets (terminologie, structure Sheets, données MSN/stations, fonctionnalités par module), lire `BESOINS.md`.

---

## Stack

- **Frontend** : HTML + CSS + JS vanilla — pas de framework (Apps Script ne le supporte pas)
- **Backend** : Google Apps Script (fichiers `.gs`)
- **BDD** : Google Sheets — 10 feuilles : `ECs, Stations, Dependances, MSN, Planning, ETP, Incidents, Roles, Utilisateurs, Config`
- **Auth** : `Session.getActiveUser().getEmail()` → lookup feuille `Roles`/`Utilisateurs`
- **Déploiement** : `bash deploy.sh` depuis `flowfactory-v2/` puis `clasp deploy` depuis `dist/`
- Script ID : `18r0iGlhhoOaVPukOW_LfStObjlMEPb9OJqW2nJmHve1SeH2osCHn1z4o`

---

## Architecture fichiers (`flowfactory-v2/`)

```
Code.gs              → doGet(), include(), getAppConfig() (bootstrap unique)
Auth.gs              → getCurrentUser(), getUserWithRole(), hasPermission(), requirePermission(), bootstrapAdmin()
DataService.gs       → CRUD sur les 10 feuilles Sheets (26 fonctions)
PlanningService.gs   → genererPlanningMSN() (tri topo Kahn), recalculerDatesFin(), addWorkingDays()
KpiService.gs        → getKPIs(), getChargeVsCapacite()
Setup.gs             → crée les 10 feuilles vides avec en-têtes + rôle Directeur par défaut

index.html           → Shell SPA (sidebar + #page-content + modal + toasts)
css/styles.html      → Dark theme complet
js/app.html          → App.state, App.call(), App.navigate(), utilitaires dates
js/components.html   → UI.badge(), UI.table(), UI.showModal(), UI.confirm(), UI.icon()
js/page-dashboard.html   → KPIs + avancement MSN + alertes livraison
js/page-gantt.html       → Gantt interactif planifié/réel, validation passage
js/page-planning.html    → Liste MSN + fiche station par station
js/page-stations.html    → Liste + flux SVG par EC
js/page-etp.html         → Grille ETP éditable + charge vs capacité
js/page-incidents.html   → Déclaration et suivi incidents
js/page-admin.html       → Rôles, utilisateurs, configuration
```

---

## Terminologie métier

| Terme | Définition |
|-------|-----------|
| **MSN** | Numéro de série avion (MSN 700–709) |
| **EC** | Ensemble de Construction (PA, FC, VL, EM) |
| **Station** | Poste de travail au sein d'un EC (PA-500, FC-520…) |
| **Bâti** | Poste physique dans une station (1 station peut avoir N bâtis) |
| **Temps de cycle** | En **heures** (pas en jours) |

---

## Permissions (v2)

```
voir_dashboard, voir_gantt, voir_stations, voir_incidents, voir_planning, voir_etp
editer_stations, editer_planning, editer_incidents, editer_etp
valider_passages, configurer_site, gerer_roles, gerer_utilisateurs
```

---

## Conventions de code

- Variables et fonctions en **anglais**, commentaires en **français**
- `camelCase` JS, `snake_case` colonnes Sheets
- `requirePermission()` côté serveur avant **chaque** écriture

---

## Règles Google Apps Script

- Les fichiers frontend sont des `.html` (même le JS et CSS)
- Inclusion : `<?!= include('nom-fichier') ?>`
- Appel backend : `App.call(fnName, args, onSuccess, onError)` — wrapper `google.script.run`
- `doGet()` → `HtmlService.SandboxMode.IFRAME`
- **Interdit** : localStorage, npm, import ES6 côté client
- Lectures Sheets en **batch** (`getDataRange().getValues()`), jamais cellule par cellule
- `google.script.run` est **asynchrone**, timeout 6 min

---

## Design

- Dark mode : fond `#0f172a`, cartes `#1e293b`
- Accents : sky-500 `#0ea5e9`, emerald-500 `#10b981`, red-500 `#ef4444`, amber-500 `#f59e0b`
- Font : DM Sans ou system-ui — Border-radius : 12–16px
- Badges statuts : planifié → gris, en_cours → bleu, terminé → vert, bloqué → rouge, retard → orange

---

## Processus de travail

### 1. Planifier avant de coder
Pour toute tâche non triviale (3+ étapes ou décision d'architecture) : planifier d'abord.
Si quelque chose dérape → STOP et re-planifier. Ne pas s'entêter.

### 2. Vérifier avant de valider
Ne jamais marquer une tâche comme terminée sans prouver qu'elle fonctionne.
Sur GAS : vérifier la logique, les colonnes Sheets, les permissions côté serveur.

### 3. Élégance (avec mesure)
Pour les changements non triviaux : pause — "y a-t-il une solution plus simple ?"
Sauter cette étape pour les corrections simples et évidentes.

### 4. Autonomie sur les bugs
Rapport de bug → corriger directement, sans demander à être guidé.
Zéro changement de contexte requis de la part de l'utilisateur.

### 5. Leçons apprises
Après toute correction : mettre à jour `tasks/lessons.md` avec le pattern identifié.
Relire `tasks/lessons.md` en début de session pour ne pas répéter les mêmes erreurs.
