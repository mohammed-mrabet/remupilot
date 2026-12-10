# Tableau de bord Power BI

Le rapport `.pbix` se construit dans Power BI Desktop (Windows) à partir des CSV de `powerbi/donnees/`,
produits par `python/exporter_powerbi.py` ou par la macro `ExporterPowerBI` du classeur (mêmes colonnes).

## 1. Charger les données

1. **Obtenir les données > Texte/CSV** : `fait_campagne.csv`, `dim_grade.csv`, `parametres.csv`, `anomalies.csv`.
2. Dans Power Query : séparateur **point-virgule**, encodage **UTF-8 (65001)**.
3. Les nombres utilisent le **point décimal**. Si Windows est en français, pour chaque colonne numérique :
   *Modifier le type > À l'aide des paramètres régionaux… > Nombre décimal, Anglais (États-Unis)*.
4. Relations : `dim_grade[Grade]` (1) → `fait_campagne[Grade]` (*) ; `fait_campagne[Matricule]` (1) → `anomalies[Matricule]` (*).

## 2. Mesures

Copier les mesures de [mesures.dax](mesures.dax) dans une table de mesures (*Accueil > Entrer des données*, table vide « Mesures »).

## 3. Pages proposées

| Page | Visuels |
|---|---|
| **Budget** | cartes : Masse de base, Augmentations, % d'augmentation, Bonus accordés ; jauge : Consommation du budget (cible 100 %) ; barres : % d'augmentation par Departement |
| **Répartition** | matrice Note × Bande (valeur : % d'augmentation moyen) ; nuage de points SalaireBase × CompaRatio par Grade ; segments Departement et Grade |
| **Coût employeur** | cartes : Coût supplémentaire, Hausse du coût employeur ; cascade : coût avant → augmentations → bonus → coût après |
| **Équité F/H** | histogramme groupé : Salaire moyen F et H par Grade ; carte : Écart F/H ; mise en forme conditionnelle au-delà de 5 % |
| **Qualité des données** | carte : Salariés exclus ; table `anomalies` (Matricule, Anomalie, Bloquant) |

## 4. Vérification

Les totaux du rapport doivent être égaux à ceux de la feuille **Synthese** du classeur
(masse de base, augmentations, bonus, coût supplémentaire). Ajouter une capture du rapport dans `docs/`.
