# Backlog — FlowFactory v2

> Priorisation : P0 = bloquant, P1 = haute valeur, P2 = amélioration, P3 = nice-to-have

---

## P0 — Bloquant (core use case cassé)

### Validation des passages
La permission `valider_passages` existe mais la logique n'est pas implémentée.
C'est le flux central de l'app : sans ça, les dates réelles ne sont jamais saisies
et le Gantt reste entièrement prévisionnel.

Flux attendu :
1. Opérateur clique "Démarrer" sur une station → écrit `date_debut_reelle` dans Planning
2. Chef EC clique "Valider" → écrit `date_fin_reelle` + `statut = terminé` + `valide_par`
3. Les stations suivantes (selon Dependances) passent en `planifié` / `disponible`
4. Le Gantt affiche les barres réelles vs prévisionnelles

À implémenter dans : `page-planning.html` (fiche MSN), `page-gantt.html` (clic barre)

---

### Intégration des données réelles de production
L'app tourne encore sur données de démo (`initStations()`, `initEffectifs()`).
Les 3 fichiers de référence ne sont pas encore chargés :
- `01_Planning_Production.xlsx` → feuille Planning (290 lignes : 10 MSN × 29 stations)
- `02_Presences_ETP.xlsx` → feuille ETP (ou recalcul depuis Effectifs réels)
- `03_Parametrage_Stations.xlsx` → feuille Stations

---

## P1 — Haute valeur

### Gantt interactif complet
La vue Gantt existe mais il faut vérifier/implémenter :
- Barres grises (planifié) + barres colorées (réel) sur le même axe
- Clic sur une barre → fiche opération (dates prév/réel, statut, notes)
- Depuis la fiche : saisir `date_debut_reelle`, valider fin, marquer bloqué
- Icône alerte sur les stations avec incident ouvert
- Ligne "aujourd'hui" bien visible
- Filtres : par MSN, par EC, par statut

### Alertes de risque livraison (Dashboard)
Le dashboard montre des KPIs froids mais pas les vrais signaux de risque.
Ajouter une section "Alertes" :
- MSNs dont la livraison est dans < 30 jours ET en retard (rouge)
- MSNs avec statut `bloqué` (rouge)
- ECs en surcharge (charge > 100% de la capacité)
- Incidents critiques ouverts > 48h

### Recalcul du planning en cascade
Quand une date réelle s'écarte du prévisionnel, les stations suivantes sont potentiellement
décalées. Il faut un bouton "Recalculer depuis cette station" qui repropage les dates
prévisionnelles des stations suivantes d'un MSN (en gardant les dates réelles déjà saisies).

---

## P2 — Amélioration

### Responsive / tablette
Les opérateurs utilisent probablement des tablettes en atelier.
La page Effectifs avec ses colonnes sticky est difficilement utilisable sur petit écran.
Minima : que la validation de passage fonctionne bien sur tablette.

### Vue planning par REAP
Un REAP veut voir uniquement ses équipes : qui travaille sur quoi cette semaine.
Vue dédiée ou filtre REAP sur la page Effectifs + croisement avec Planning.

### Export reporting
Management veut des slides pour les réunions hebdo.
- Export PDF du Gantt (screenshot ou génération)
- Export Excel du planning (MSN × stations, dates prév vs réel, retards)
- Export Excel des incidents du mois

### Historique des modifications (audit trail)
Qui a validé quoi, quand. Essentiel pour la traçabilité en contexte aéronautique.
À stocker dans une feuille `Historique` : date, user, action, msn_id, station_id, avant, après.

---

## P3 — Nice-to-have

### Notifications email
Alertes automatiques (via `MailApp.sendEmail`) :
- MSN bloqué → email au chef EC concerné
- Livraison dans < 7 jours et retard → email au responsable production
- Nécessite une clé de config pour activer/désactiver

### Vue hebdomadaire de charge
Par EC, pour la semaine en cours : qui fait quoi, combien d'heures prévues vs capacité.
Croisement Effectifs (quart calculé) + Planning (stations actives cette semaine).

### Indicateur goulot en temps réel
La logique `calcBesoinPersonnes()` est là mais pas suffisamment exposée.
Afficher sur chaque station dans la vue liste : "goulot !" si besoin > capacité max.

---

## Bugs connus

| Bug | Impact | Statut |
|-----|--------|--------|
| `valider_passages` non implémenté | Bloquant | ✅ Corrigé |
| ETP Barque (LS/SB/FB) : lien auto/manuel à vérifier en prod | Moyen | À investiguer |
| Après `initEffectifs()` : vérifier que les 6 REAPs sont bien présents | Faible | À vérifier |
| Si colonne `quart` dans Dec 2025 : relancer `setupSheets()` + `initEffectifs()` | Moyen | Connu |
