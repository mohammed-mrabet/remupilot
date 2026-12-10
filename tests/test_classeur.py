"""Test différentiel : les formules du classeur, recalculées par LibreOffice,
doivent donner exactement les résultats de l'implémentation Python, salarié par salarié.

Nécessite LibreOffice (soffice). Le test est ignoré s'il n'est pas installé.
"""
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

import oracle_donnees
import regles as R
from recalculer import recalculer

RACINE = Path(__file__).resolve().parent.parent
pytestmark = pytest.mark.skipif(not (shutil.which("soffice") or shutil.which("libreoffice")),
                                reason="LibreOffice absent")

# colonne de la feuille Simulation -> fonction qui lit la valeur attendue dans le résultat Python
COLONNES = {
    "O": lambda l: int(l["exclu"]), "P": lambda l: len(l["anos"]), "Q": lambda l: l["anciennete"],
    "R": lambda l: l["taux_anc"], "S": lambda l: l["compa"], "T": lambda l: l["bande"],
    "U": lambda l: l["pct_th"], "W": lambda l: l["pct_final"], "X": lambda l: l["nouvelle_base"],
    "Y": lambda l: l["augmentation"], "AA": lambda l: l["bonus"],
    "AB": lambda l: l["avant"].brut, "AG": lambda l: l["avant"].ir, "AH": lambda l: l["avant"].net,
    "AI": lambda l: l["avant"].cout_employeur, "AJ": lambda l: l["apres"].brut,
    "AF": lambda l: l["avant"].net_imposable, "AO": lambda l: l["apres"].ir, "AP": lambda l: l["apres"].net,
    "AR": lambda l: l["gain_net"], "AW": lambda l: l["rattrapage_smig"], "AS": lambda l: l["cout_bonus"], "AU": lambda l: l["cout_annuel_apres"],
}


@pytest.fixture(scope="module")
def classeur():
    subprocess.run([sys.executable, str(RACINE / "python" / "construire_classeur.py")], check=True, capture_output=True)
    return load_workbook(recalculer(RACINE / "CampagneRemuneration.xlsx"), data_only=True)


@pytest.fixture(scope="module")
def attendu():
    return R.campagne(oracle_donnees.charger())


def test_aucune_erreur_de_formule(classeur):
    erreurs = [f"{ws.title}!{c.coordinate}={c.value}" for ws in classeur.worksheets for row in ws.iter_rows()
               for c in row if isinstance(c.value, str) and c.value.startswith("#")]
    assert erreurs == []


def test_chaque_salarie_identique_a_l_oracle(classeur, attendu):
    s = classeur["Simulation"]
    ecarts = []
    for i, ligne in enumerate(attendu["lignes"], start=2):
        assert s[f"A{i}"].value == ligne["e"].matricule
        for col, f in COLONNES.items():
            obtenu, voulu = s[f"{col}{i}"].value, f(ligne)
            if obtenu is None or abs(float(obtenu) - float(voulu)) > 0.005:
                ecarts.append(f"{ligne['e'].matricule} {col}: classeur={obtenu} python={voulu}")
    assert ecarts == [], "\n".join(ecarts[:20])


def test_lignes_vides_apres_les_donnees(classeur, attendu):
    s = classeur["Simulation"]
    n = len(attendu["lignes"])
    assert s[f"A{n + 2}"].value in (None, "") and s[f"AU{n + 2}"].value in (None, "")


def test_synthese(classeur, attendu):
    sy = classeur["Synthese"]
    lignes = attendu["lignes"]
    assert sy["B4"].value == len(lignes)
    assert sy["B5"].value == sum(l["exclu"] for l in lignes)
    assert sy["B6"].value == pytest.approx(attendu["masse"])
    assert sy["B9"].value == pytest.approx(attendu["coef"])
    assert sy["B16"].value == pytest.approx(attendu["coef_bonus"])
    assert sy["B10"].value == pytest.approx(sum(l["augmentation"] for l in lignes if not l["exclu"]))
    assert sy["B20"].value == pytest.approx(sum(l["cout_annuel_apres"] for l in lignes))
    assert sy["J10"].value == "OK"
    # budget plus petit que la matrice : le mérite consomme exactement le budget, le SMIG s'y ajoute
    assert attendu["coef"] < 1
    assert sy["B11"].value == pytest.approx(1.0)
    e23 = next(l for l in lignes if l["e"].matricule == "E0023")  # base 3 200 MAD, sous le SMIG
    assert sy["B23"].value == pytest.approx(R.SMIG - 3200 * (1 + e23["pct_final"]))


def test_controles_detectent_les_anomalies_introduites(classeur):
    co = classeur["Controles"]
    nombres = {co[f"A{i}"].value: co[f"B{i}"].value for i in range(5, 12)}
    assert nombres["Matricule en double"] == 2      # les deux lignes E0007
    assert nombres["Grade inconnu"] == 1             # E0077
    assert nombres["Note de performance manquante ou invalide"] == 1  # E0041
    assert nombres["Date d'entrée manquante ou après la campagne"] == 1  # E0102
    assert nombres["Salaire de base inférieur au SMIG"] == 1  # E0023


def test_simulateur(classeur):
    si = classeur["Simulateur"]
    assert si["B12"].value == pytest.approx(R.paie(10000).net)
    assert si["B13"].value == pytest.approx(R.paie(10000).cout_employeur)


def test_export_power_bi_identique_au_classeur(classeur):
    """Le CSV fourni pour Power BI contient les mêmes nombres que le classeur (colonnes de la macro ExporterPowerBI)."""
    import csv
    s = classeur["Simulation"]
    cols = {"CompaRatio": "S", "Bande": "T", "Exclu": "O", "NbAnomalies": "P", "NouvelleBase": "X",
            "Augmentation": "Y", "Bonus": "AA", "NetApres": "AP", "CoutAnnuelApres": "AU"}
    with (RACINE / "powerbi" / "donnees" / "fait_campagne.csv").open(encoding="utf-8") as f:
        for i, ligne in enumerate(csv.DictReader(f, delimiter=";"), start=2):
            assert ligne["Matricule"] == s[f"A{i}"].value
            for nom, col in cols.items():
                assert float(ligne[nom]) == pytest.approx(float(s[f"{col}{i}"].value), abs=1e-4), (ligne["Matricule"], nom)
