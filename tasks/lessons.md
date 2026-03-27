# Leçons apprises — FlowFactory v2

> Ce fichier capture les patterns d'erreurs récurrentes et les bonnes pratiques validées.
> À mettre à jour après chaque correction. À relire en début de session.

---

<!-- Exemple de format :
## [Date] Titre du pattern
**Erreur :** ce qui a mal tourné
**Cause :** pourquoi ça a mal tourné
**Règle :** ce qu'il faut faire à la place
-->

---

## [2026-03] validerPassage — ne pas skipper les lignes `planifié`

**Erreur :** La fonction `validerPassage` skippait les stations suivantes parce qu'elle testait
`statut === 'en_cours' || statut === 'planifié'` pour déterminer si une station était "déjà ouverte".
Résultat : quand le planning était pré-généré, les stations suivantes (en `planifié`) n'étaient jamais
transitionnées en `en_cours`.

**Cause :** Confusion entre "déjà en traitement" (skip légitime) et "déjà planifié mais pas encore démarré"
(doit être transitionné).

**Règle :** Traiter les 3 cas séparément :
1. `en_cours` → skip (déjà actif)
2. `planifié` → transitionner en `en_cours` + écrire `date_debut_reelle`
3. absent → créer la ligne (comportement original)

---

## [2026-03] ETP — ne pas utiliser de constante plate pour les heures/mois

**Erreur :** `ETP_H_PER_MONTH = 160` (flat) utilisé dans PlanningService.gs. Valeur incorrecte.

**Cause :** 160h ≈ 20j × 8h, mais les ateliers sont en 2/8 avec `temps_effectif_quart = 7h10`.
Résultat : capacité ETP surestimée, les stations ne se bloquent pas assez tôt.

**Règle :** Calculer dynamiquement : `etp × TEMPS_EFFECTIF_QUART_H × _joursOuvresMois(year, month)`
avec `TEMPS_EFFECTIF_QUART_H = 7 + 10/60`. Idem dans `_calcCapaciteMois` (KpiService).

---

## [2026-03] Bâtis — utiliser `date_fin_reelle` pour les lignes terminées

**Erreur :** Le slotMap de génération de planning utilisait `date_fin_ppr` même pour les lignes `terminé`.

**Cause :** Si un MSN termine une station en avance, le slot bâti est libéré plus tôt, mais le code
continuait à le bloquer jusqu'à `date_fin_ppr`.

**Règle :** Dans le slotMap : `d2 = (statut === 'terminé' && date_fin_reelle) ? date_fin_reelle : date_fin_ppr`
