# RemuPilot – Campagne d'augmentations et de bonus

[![CI](https://github.com/mohammed-mrabet/remupilot/actions/workflows/ci.yml/badge.svg)](https://github.com/mohammed-mrabet/remupilot/actions/workflows/ci.yml)
![Excel](https://img.shields.io/badge/Excel-formules-217346?logo=microsoftexcel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-macros-217346)
![Power BI](https://img.shields.io/badge/Power%20BI-DAX-F2C811?logo=powerbi&logoColor=black)
![Licence MIT](https://img.shields.io/badge/licence-MIT-green)

**Outil Excel / VBA / Power BI de contrôle de gestion sociale.** Il simule la campagne annuelle d'augmentations et de bonus : augmentations selon la performance et la position dans la fourchette, respect des budgets, impact sur le **net** de chaque salarié et sur le **coût employeur**, selon les règles de paie marocaines 2026.

> Société et salariés **fictifs** (150 personnes générées par `python/generer_donnees.py`). Aucune donnée réelle.

## Le problème

Une campagne d'augmentations se prépare souvent dans des fichiers Excel copiés d'une année à l'autre. Les risques sont connus : taux écrits en dur dans les formules, budget dépassé sans que personne le voie, doublons ou notes manquantes dans l'export de la paie, aucune vision du coût chargé ni du net réellement perçu.

## Ce que fait l'outil

| Étape | Où | Détail |
|---|---|---|
| Paramètres | feuille `Parametres` | budgets, plafond, matrice d'augmentation, fourchettes par grade, bonus cible, taux de paie, barème IR. Tout est modifiable, rien n'est écrit en dur |
| Import | macro `ImporterEmployes` | charge un export CSV (UTF-8), vérifie l'en-tête, signale les lignes mal formées |
| Contrôles de cohérence | feuille `Controles`, macro `ListerAnomalies` | doublons, grade inconnu, note manquante, date d'entrée, salaire sous le SMIG, dépassement du maximum du grade. Les cas **bloquants** sont exclus jusqu'à correction |
| Simulation | feuille `Simulation` | compa-ratio, augmentation par la matrice, ajustement au budget, plafond, rattrapage au SMIG, bonus, puis **brut → CNSS → AMO → frais professionnels → IR → net** et coût employeur, avant et après |
| Synthèse | feuille `Synthese` | consommation des budgets, coefficients d'ajustement, résultats par département, coût supplémentaire de la campagne, graphique |
| Équité | feuille `Equite` | écart de salaire femmes / hommes par grade, avec alerte |
| Scénarios | macro `SimulerScenarios` | 3 budgets × 3 facteurs de performance, paramètres d'origine toujours restaurés |
| Net ↔ brut | feuille `Simulateur`, fonctions `NetDepuisBrut`, `BrutDepuisNet` | du net visé au brut nécessaire (dichotomie) |
| Power BI | macro `ExporterPowerBI`, dossier `powerbi/` | tables CSV du modèle, mesures DAX et plan du tableau de bord |

Les règles détaillées et leurs sources (CGI, CNSS, Code du travail, décret SMIG) sont dans [docs/REGLES_DE_GESTION.md](docs/REGLES_DE_GESTION.md).

## Fiabilité : comment les calculs sont vérifiés

Un outil de paie faux coûte cher. Les formules du classeur sont donc vérifiées automatiquement :

- **Implémentation de référence** en Python ([python/regles.py](python/regles.py)), testée sur des cas calculés à la main et sur les exemples publiés du barème 2026 (10 000 MAD brut → IR 601,56 MAD, net 8 903,64 MAD).
- **Test différentiel** : le classeur est recalculé par LibreOffice, puis **chaque cellule de calcul de chaque salarié** est comparée à la référence Python (23 colonnes × 150 salariés), ainsi que la synthèse, les contrôles et l'export Power BI.
- **Test de mutation** : des erreurs ont été introduites volontairement dans les formules (plafond CNSS oublié, mauvaise bande de compa-ratio, recherche de l'ancienneté inversée, personnes à charge non plafonnées). Chacune est détectée par les tests. La dernière a révélé un cas absent des données (plus de 6 personnes à charge), ajouté depuis.
- **Zéro erreur de formule** (#N/A, #DIV/0!…) sur près de 20 000 formules.
- Le tout tourne dans **GitHub Actions** à chaque modification.

## Utilisation

1. Ouvrir `CampagneRemuneration.xlsx` dans Excel.
2. **Ajouter les macros** : `Alt+F11` → *Fichier > Importer un fichier* → `vba/modPaie.bas` puis `vba/modCampagne.bas`.
3. *Fichier > Enregistrer sous* → **Classeur Excel prenant en charge les macros (.xlsm)**.
4. Lancer les macros avec `Alt+F8`, ou les rattacher à des boutons (*Insertion > Formes*, clic droit > *Affecter une macro*).
5. Modifier les paramètres en bleu sur fond jaune : tout se recalcule.

Régénérer les fichiers (Python 3.10+, LibreOffice pour les tests du classeur) :

```bash
pip install -r requirements.txt
python python/generer_donnees.py      # data/employes.csv
python python/construire_classeur.py  # CampagneRemuneration.xlsx
python python/exporter_powerbi.py     # powerbi/donnees/*.csv
python -m pytest -v                   # 28 tests
```

## Structure

```
CampagneRemuneration.xlsx   classeur (formules, mises en forme, validations, graphique)
vba/                        modPaie.bas (fonctions de paie), modCampagne.bas (import, contrôles, scénarios, export)
python/                     référence, génération des données, construction du classeur, export Power BI
powerbi/                    données CSV, mesures DAX, guide du rapport
tests/                      règles de paie et test différentiel du classeur
docs/                       règles de gestion et sources
```

## Limites

- Paie simplifiée : hors CIMR, mutuelle, heures supplémentaires, avantages en nature et régularisation annuelle de l'IR.
- Taux 2026 : à mettre à jour à chaque loi de finances (une seule feuille à modifier).
- Les macros VBA s'exécutent dans Excel sous Windows ; elles ne sont pas testées par la CI, qui ne dispose pas d'Excel.

---

Projet conçu avec l'aide d'un assistant IA (Claude, Anthropic). Licence MIT.
