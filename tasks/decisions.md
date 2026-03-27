# Décisions d'architecture — FlowFactory v2

> Ce fichier documente les décisions structurantes déjà prises.
> Objectif : éviter de remettre en question ces choix sans bonne raison.

---

## D1 — Google Sheets = source de vérité unique

**Décision :** Toutes les données vivent dans Sheets. L'app est une interface de lecture/écriture.
Aucune donnée n'est stockée côté app (pas de DB interne, pas de localStorage).

**Pourquoi :**
- Environnement Airbus : pas de serveur externe, pas d'accès Power BI connecté
- Les responsables peuvent modifier les données directement dans Sheets si besoin
- Un utilisateur peut coller les 290 lignes du fichier Excel directement dans la feuille Planning
- Pas de synchronisation à gérer : ce que Sheets contient = ce que l'app affiche

**Implications :**
- Toute modification de l'interface → écriture immédiate dans Sheets
- Pas de "brouillon" côté client
- Le schéma des colonnes Sheets est contractuel : le changer casse l'app

---

## D2 — SPA avec un seul doGet()

**Décision :** L'app est une Single Page Application. Un seul `doGet()` sert `index.html`.
Les pages sont chargées dynamiquement dans `#main-content` via `App.navigate()`.

**Pourquoi :**
- GAS ne gère pas le routage URL (pas de router natif, pas de params d'URL persistants)
- Chaque navigation vers une nouvelle URL GAS rechargerait complètement l'app
- Le bootstrap (`getAppConfig()`) est coûteux : le faire une seule fois au chargement

**Implications :**
- L'URL ne change pas lors de la navigation → pas de lien direct vers une page
- Le bouton "précédent" du navigateur ne fonctionne pas comme attendu
- `App._currentPage` doit être maintenu pour savoir quelle page re-rendre lors d'un changement de filtre UAP

---

## D3 — JS vanilla, zéro framework

**Décision :** HTML/CSS/JS vanilla uniquement. Pas de React, Vue, Angular ou autre framework.

**Pourquoi :**
- `HtmlService` d'Apps Script ne supporte pas les modules ES6 ni le bundling
- Pas de `npm`, pas de build step complexe (juste un `deploy.sh` qui aplatit les chemins)
- La complexité d'un framework est injustifiée pour une app interne de cette taille
- Plus lisible pour quelqu'un qui reprend le projet sans background dev

**Implications :**
- Pas d'import/export ES6 côté client
- Tout est dans des fichiers `.html` inclus via `<?!= include('...') ?>`
- Les composants sont des fonctions dans `js/components.html` (pas des Web Components)

---

## D4 — Cache client 5 min avec invalidation explicite

**Décision :** Les données lues depuis le backend sont mises en cache côté client (TTL 5 min).
Les mutations invalident explicitement les caches concernés.

**Pourquoi :**
- `google.script.run` a une latence de 1-3s par appel
- Sans cache, chaque navigation recharge tout depuis Sheets
- 5 min = compromis acceptable pour une app de suivi (les données ne changent pas à la seconde)

**Carte d'invalidation actuelle :**
- `saveEffectifField` / `addEffectif` / `deleteEffectif` → invalide `getEffectifs`
- `savePlanningManuel` → invalide `getPlanning`
- `saveMSN` → invalide `getMSNs`

**Risque :** si une mutation oublie d'invalider son cache, l'utilisateur voit des données périmées.
Toujours mettre à jour la carte d'invalidation dans `app.html` lors d'une nouvelle mutation.

---

## D5 — Un seul paramètre objet pour les appels GAS

**Décision :** Les fonctions backend n'acceptent qu'un seul argument (objet `args`).
`google.script.run.maFonction({param1, param2, ...})`

**Pourquoi :**
- Limitation GAS : `google.script.run.fn(a, b)` — un seul paramètre est réellement sûr
- Un objet unique est extensible sans casser la signature

**Implications :**
- Toujours passer un objet, jamais plusieurs paramètres séparés
- Certaines fonctions acceptent `args` en string OU objet pour rétrocompatibilité (à éviter pour les nouvelles)

---

## D6 — Dates stockées en YYYY-MM-DD (string), calculs à T12:00:00

**Décision :** Toutes les dates sont des strings `YYYY-MM-DD` dans Sheets.
Les calculs de planning initialisent les dates à `new Date('YYYY-MM-DDT12:00:00')`.

**Pourquoi :**
- Bug historique : `val.toISOString()` convertissait en UTC → décalage d'un jour pour les fuseaux EU
- `Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd')` est la seule méthode fiable
- Initialiser à midi rend les calculs insensibles au fuseau (pas de glissement minuit → J-1)

**Ne jamais faire :**
- `new Date(dateString)` sans midi → bug timezone potentiel
- `val.toISOString().split('T')[0]` → renvoie la date UTC, pas la date locale

---

## D7 — ETP calculé depuis Effectifs (source primaire)

**Décision :** L'ETP affiché dans la grille ETP est calculé automatiquement depuis la table Effectifs.
La saisie manuelle dans la feuille ETP n'est un override que si `source='manuel'`.

**Pourquoi :**
- Les effectifs réels (taux_dispo, formation, EC assigné) sont plus précis que les ETP manuels
- Évite la double saisie : on renseigne les personnes une fois, l'ETP se calcule seul
- Formation incluse avec effectivité progressive (20/40/60/80%) imputée à l'EC du tuteur

**Implications :**
- Si l'ETP calculé semble faux → vérifier la table Effectifs (taux_dispo, EC assigné, formation)
- Ne pas mettre de données manuelles dans la feuille ETP sauf cas exceptionnels

---

## D8 — UAP comme dimension principale de filtrage

**Décision :** Le filtre UAP (T11 / Barque / Tout) est le filtre de premier niveau.
Il est persistent dans la sidebar et propage aux pages courantes via `App.setActiveUap()`.

**Pourquoi :**
- L'organisation réelle est en deux UAPs distincts avec des équipes différentes (REAPs séparés)
- Un chef d'UAP ne veut voir que ses données, sans avoir à filtrer à chaque page
- Le filtre UAP est stocké dans `App.activeUap` et force le type (Barque/T11) sur certaines pages

**Implications :**
- Si filtre UAP actif → le filtre `type` de la page Effectifs est ignoré (priorité exclusive)
- `App.getActiveUapEcIds()` retourne les EC IDs de l'UAP actif (à utiliser dans les requêtes)
- Changer l'UAP → re-render de la page courante via `App._currentPage`
