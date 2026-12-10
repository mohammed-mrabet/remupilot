"""Écrit powerbi/donnees/*.csv depuis l'implémentation de référence.

Mêmes fichiers et mêmes colonnes que la macro VBA ExporterPowerBI : on peut
construire le rapport Power BI sans Excel, puis le rebrancher sur l'export du classeur.
"""
import csv
from pathlib import Path

import oracle_donnees
import regles as R

DOSSIER = Path(__file__).resolve().parent.parent / "powerbi" / "donnees"
LIBELLES = {"DOUBLON": "Matricule en double", "GRADE_INCONNU": "Grade inconnu",
            "NOTE_INVALIDE": "Note de performance manquante ou invalide",
            "DATE_ENTREE": "Date d'entrée manquante ou après la campagne",
            "SOUS_SMIG": "Salaire de base inférieur au SMIG", "DEPARTEMENT_VIDE": "Département vide"}


def n(x):
    return f"{round(x, 6):.6f}".rstrip("0").rstrip(".") if isinstance(x, float) else str(x)


def main():
    DOSSIER.mkdir(parents=True, exist_ok=True)
    res = R.campagne(oracle_donnees.charger())
    with (DOSSIER / "fait_campagne.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";", lineterminator="\n")
        w.writerow(["Matricule", "Sexe", "Departement", "Grade", "Anciennete", "Note", "CompaRatio", "Bande",
                    "Exclu", "NbAnomalies", "SalaireBase", "NouvelleBase", "Augmentation", "PctFinal", "Bonus",
                    "NetAvant", "NetApres", "GainNet", "CoutAnnuelAvant", "CoutAnnuelApres"])
        for l in res["lignes"]:
            e = l["e"]
            w.writerow([e.matricule, e.sexe, e.departement, e.grade, l["anciennete"],
                        "" if e.note is None else e.note, n(float(l["compa"])), l["bande"], int(l["exclu"]),
                        len(l["anos"]),
                        n(float(l["base"])), n(l["nouvelle_base"]), n(l["augmentation"]), n(l["pct_final"]),
                        n(l["bonus"]), n(l["avant"].net), n(l["apres"].net), n(l["gain_net"]),
                        n(l["cout_annuel_avant"]), n(l["cout_annuel_apres"])])
    with (DOSSIER / "dim_grade.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";", lineterminator="\n")
        w.writerow(["Grade", "Minimum", "PointMedian", "Maximum", "BonusCible"])
        for g, (mi, md, ma, bc) in R.GRADES.items():
            w.writerow([g, mi, md, ma, n(bc)])
    with (DOSSIER / "parametres.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";", lineterminator="\n")
        w.writerow(["Parametre", "Valeur"])
        for k, v in [("BudgetAug", R.BUDGET_AUG), ("PlafondAug", R.PLAFOND_AUG), ("BudgetBonus", R.BUDGET_BONUS),
                     ("FacteurEntreprise", R.FACTEUR_ENTREPRISE), ("SMIG", R.SMIG)]:
            w.writerow([k, n(float(v))])
    with (DOSSIER / "anomalies.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";", lineterminator="\n")
        w.writerow(["Matricule", "Anomalie", "Bloquant"])
        for l in res["lignes"]:
            for a in l["anos"]:
                w.writerow([l["e"].matricule, LIBELLES[a], "Oui" if a in R.BLOQUANTES else "Non"])
    print(f"Export Power BI : {DOSSIER}")


if __name__ == "__main__":
    main()
