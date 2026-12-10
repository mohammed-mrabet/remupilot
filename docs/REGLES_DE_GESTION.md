# Règles de gestion

Toutes les valeurs sont des **paramètres** de la feuille `Parametres` : rien n'est écrit en dur dans les formules.

## Paie (Maroc, 2026)

| Élément | Règle | Source |
|---|---|---|
| CNSS salariale | 4,48 % du brut, plafonné à 6 000 MAD/mois | CNSS |
| AMO salariale | 2,26 % du brut, sans plafond | CNSS |
| Frais professionnels | 35 % du brut si le brut annuel ≤ 78 000 MAD, sinon 25 % ; 35 000 MAD/an au plus | CGI, art. 59 |
| Revenu net imposable | brut − CNSS − AMO − frais professionnels | CGI |
| IR | barème mensuel 0 / 10 / 20 / 30 / 34 / 37 % (loi de finances 2025), moins 50 MAD par personne à charge (6 au plus), jamais négatif | CGI, art. 73 et 74 |
| Net | brut − CNSS − AMO − IR | |
| Coût employeur | brut + CNSS 8,98 % (plafonnée) + allocations familiales 6,4 % + AMO 4,11 % + formation professionnelle 1,6 % | CNSS |
| Prime d'ancienneté | 5 % après 2 ans, 10 % après 5, 15 % après 12, 20 % après 20, 25 % après 25 | Code du travail, art. 350 |
| SMIG | 17,92 MAD/h × 191 h = 3 422,72 MAD/mois | Décret n° 2.25.983 (1er janvier 2026) |

Hors périmètre : CIMR, mutuelle, heures supplémentaires, avantages en nature, régularisation annuelle de l'IR.

## Campagne

1. **Contrôles.** Doublon de matricule, grade inconnu, note absente ou hors 1–5, date d'entrée absente ou postérieure
   à la campagne : **bloquant**, le salarié est exclu des calculs et des budgets jusqu'à correction.
   Salaire sous le SMIG, département vide, nouveau salaire au-dessus du maximum du grade : **alerte**.
2. **Position dans la fourchette.** Compa-ratio = salaire de base / point médian du grade.
   Bande 1 : < 0,90 ; bande 2 : 0,90 à 1,10 ; bande 3 : > 1,10.
3. **Augmentation théorique** = matrice (note × bande). Une note haute et une position basse donnent la plus forte hausse.
4. **Respect du budget.** Si la somme des augmentations théoriques dépasse le budget (% de la masse salariale de base
   des salariés inclus), toutes les augmentations sont réduites du même coefficient. Le budget n'est jamais dépassé.
5. **Plafond individuel** appliqué après le coefficient.
6. **SMIG.** Un nouveau salaire sous le SMIG est porté au SMIG. Ce rattrapage est une obligation légale :
   il est affiché à part et n'entre pas dans la consommation du budget de mérite.
7. **Bonus** = base × 12 × bonus cible du grade × multiplicateur de la note × facteur de performance de l'entreprise,
   réduit par un coefficient si le budget bonus est dépassé.
8. **Coût du bonus** : versé en une fois ; CNSS patronale sur la part sous le plafond, autres cotisations sur le total.
9. **Équité.** Écart de salaire moyen femmes / hommes par grade ; alerte au-delà de 5 % avec au moins 3 personnes
   de chaque côté. Un écart signale un point à expliquer (ancienneté, performance), pas une discrimination prouvée.
