"""Génère data/employes.csv : 150 salariés FICTIFS d'une société fictive.

Graine fixe : le fichier est reproductible. Cinq anomalies sont introduites
volontairement pour montrer les contrôles de cohérence (voir ANOMALIES).
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(2027)
PRENOMS_F = ["Salma", "Imane", "Kawtar", "Hiba", "Sara", "Nadia", "Meryem", "Yasmine", "Ghita", "Houda", "Asmae", "Loubna"]
PRENOMS_H = ["Youssef", "Omar", "Hamza", "Mehdi", "Anas", "Karim", "Reda", "Ayoub", "Othmane", "Ilyas", "Adil", "Hicham"]
NOMS = ["Alaoui", "Bennani", "Tazi", "Idrissi", "Berrada", "Chraibi", "El Fassi", "Lahlou", "Amrani", "Sefrioui",
        "Kettani", "Ouazzani", "Benjelloun", "Filali", "Naciri", "Zniber", "Belkadi", "Squalli", "Rami", "Haddad"]
DEPARTEMENTS = ["Audit", "Conseil", "Fiscalité", "Financial Advisory", "Fonctions support"]
REPARTITION = [("Assistant", 30), ("Consultant", 50), ("Senior", 38), ("Manager", 22), ("Directeur", 10)]
FOURCHETTES = {"Assistant": (4500, 7500), "Consultant": (7000, 12000), "Senior": (11000, 18000),
               "Manager": (17000, 27000), "Directeur": (26000, 42000)}
ANCIENNETE_MAX = {"Assistant": 8, "Consultant": 6, "Senior": 12, "Manager": 18, "Directeur": 28}
ANOMALIES = {
    "E0007": "doublon de matricule (repris sur la ligne suivante)",
    "E0023": "salaire de base sous le SMIG",
    "E0041": "note de performance manquante",
    "E0077": "grade inconnu (« Stagiaire »)",
    "E0102": "date d'entrée postérieure à la date de campagne",
}


def main():
    lignes, n = [], 0
    for grade, effectif in REPARTITION:
        for _ in range(effectif):
            n += 1
            sexe = random.choice("FH")
            prenom = random.choice(PRENOMS_F if sexe == "F" else PRENOMS_H)
            lo, hi = FOURCHETTES[grade]
            base = round(random.uniform(lo * 0.92, hi * 1.05) / 50) * 50
            entree = date(2026, 12, 31) - timedelta(days=random.randint(90, 365 * ANCIENNETE_MAX[grade]))
            note = random.choices([1, 2, 3, 4, 5], weights=[4, 12, 48, 26, 10])[0]
            lignes.append([f"E{n:04d}", random.choice(NOMS), prenom, sexe, random.choice(DEPARTEMENTS), grade,
                           entree.isoformat(), base, note, random.choices(range(5), weights=[40, 20, 20, 15, 5])[0]])
    par_mat = {l[0]: l for l in lignes}
    par_mat["E0050"][9] = 7  # cas limite légal : au-delà de 6 personnes à charge, la réduction d'IR est plafonnée
    par_mat["E0023"][7] = 3200
    par_mat["E0041"][8] = ""
    par_mat["E0077"][5] = "Stagiaire"
    par_mat["E0102"][6] = "2027-03-01"
    i = lignes.index(par_mat["E0007"])
    lignes[i + 1][0] = "E0007"
    sortie = Path(__file__).resolve().parent.parent / "data" / "employes.csv"
    with sortie.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Matricule", "Nom", "Prenom", "Sexe", "Departement", "Grade", "DateEntree",
                    "SalaireBase", "NotePerformance", "PersonnesACharge"])
        w.writerows(lignes)
    print(f"{len(lignes)} salariés fictifs -> {sortie}")


if __name__ == "__main__":
    main()
