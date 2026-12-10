"""Lit data/employes.csv et lance la campagne avec l'implémentation de référence."""
import csv
from datetime import date
from pathlib import Path

import regles as R

RACINE = Path(__file__).resolve().parent.parent


def charger(chemin: Path = RACINE / "data" / "employes.csv") -> list[R.Employe]:
    with chemin.open(encoding="utf-8") as f:
        return [R.Employe(l["Matricule"], l["Nom"], l["Prenom"], l["Sexe"], l["Departement"], l["Grade"],
                          date.fromisoformat(l["DateEntree"]) if l["DateEntree"] else None,
                          float(l["SalaireBase"]) if l["SalaireBase"] else None,
                          int(l["NotePerformance"]) if l["NotePerformance"] else None,
                          int(l["PersonnesACharge"] or 0))
                for l in csv.DictReader(f, delimiter=";")]
