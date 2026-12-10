"""Règles de paie et de campagne, vérifiées sur des cas calculés à la main."""
from datetime import date

import pytest

import regles as R


@pytest.mark.parametrize("brut, charges, cnss, amo, fp, ir, net", [
    # 10 000 MAD : CNSS plafonnée, frais pro 25 %, tranche à 30 % (exemple des barèmes publiés)
    (10000, 0, 268.80, 226.00, 2500.00, 601.56, 8903.64),
    # même salaire, 3 personnes à charge : 601,56 - 150
    (10000, 3, 268.80, 226.00, 2500.00, 451.56, 9053.64),
    # 4 000 MAD : frais pro 35 %, revenu imposable sous le seuil d'exonération
    (4000, 0, 179.20, 90.40, 1400.00, 0.00, 3730.40),
    # 25 000 MAD : frais pro plafonnés à 35 000 / 12, tranche à 37 % (IR annuel publié : 66 947,91)
    (25000, 0, 268.80, 565.00, 2916.67, 5579.00, 18587.20),
])
def test_paie_cas_de_reference(brut, charges, cnss, amo, fp, ir, net):
    p = R.paie(brut, charges)
    assert (round(p.cnss, 2), round(p.amo, 2), round(p.frais_pro, 2)) == (cnss, amo, fp)
    assert round(p.ir, 2) == ir
    assert round(p.net, 2) == net


def test_bareme_continu_aux_bornes():
    """Aux bornes du barème, les deux tranches voisines donnent le même impôt (au centime près)."""
    for (b, t1, d1), (_, t0, d0) in zip(R.BAREME_IR[1:], R.BAREME_IR):
        assert abs((b * t1 - d1) - (b * t0 - d0)) < 0.01


def test_personnes_a_charge_plafonnees_et_ir_jamais_negatif():
    assert R.paie(20000, 9).ir == R.paie(20000, 6).ir
    assert R.paie(4500, 6).ir == 0


def test_cout_employeur():
    # 10 000 : CNSS 8,98 % x 6 000 + (6,4 + 4,11 + 1,6) % x 10 000
    assert round(R.paie(10000).cout_employeur, 2) == 11749.80


@pytest.mark.parametrize("net", [3500, 8000, 9053.64, 15000, 40000])
def test_brut_depuis_net_est_l_inverse_du_calcul(net):
    assert R.paie(R.brut_depuis_net(net, 2), 2).net == pytest.approx(net, abs=0.01)


@pytest.mark.parametrize("entree, ans, taux", [
    (date(2026, 1, 2), 0, 0.0), (date(2025, 1, 1), 2, 0.05), (date(2022, 1, 2), 4, 0.05),
    (date(2022, 1, 1), 5, 0.10), (date(2001, 6, 1), 25, 0.25),
])
def test_prime_anciennete(entree, ans, taux):
    assert R.anciennete(entree) == ans
    assert R.taux_anciennete(ans) == taux


def test_bonus_sous_le_plafond_cnss():
    # brut 4 000 + bonus 5 000 : CNSS patronale sur 2 000 seulement (plafond 6 000)
    attendu = 5000 + 0.0898 * 2000 + 5000 * (0.064 + 0.0411 + 0.016)
    assert R.cout_bonus(4000, 5000) == pytest.approx(attendu)
    assert R.cout_bonus(9000, 0) == 0


def _emp(mat="E1", grade="Consultant", base=9500, note=3, entree=date(2020, 1, 1)):
    return R.Employe(mat, "N", "P", "F", "Audit", grade, entree, base, note, 0)


def test_anomalies_bloquantes_excluent_de_la_campagne():
    res = R.campagne([_emp("E1"), _emp("E1"), _emp("E2", grade="Stagiaire"), _emp("E3", note=None),
                      _emp("E4", entree=date(2027, 6, 1)), _emp("E5", base=3000), _emp("E6")])
    exclus = {l["e"].matricule for l in res["lignes"] if l["exclu"]}
    assert exclus == {"E1", "E2", "E3", "E4"}
    sous_smig = next(l for l in res["lignes"] if l["e"].matricule == "E5")
    assert "SOUS_SMIG" in sous_smig["anos"] and sous_smig["nouvelle_base"] >= R.SMIG


def test_budget_jamais_depasse_hors_rattrapage_smig():
    employes = [_emp(f"E{i}", note=5, base=6000) for i in range(10)]
    res = R.campagne(employes)
    accorde = sum(l["augmentation"] for l in res["lignes"])
    assert res["coef"] < 1
    assert accorde == pytest.approx(R.BUDGET_AUG * res["masse"])


def test_matrice_favorise_les_bas_de_fourchette():
    for note in range(2, 6):
        b1, b2, b3 = R.MATRICE[note]
        assert b1 >= b2 >= b3
    for b in range(3):
        assert [R.MATRICE[n][b] for n in range(1, 6)] == sorted(R.MATRICE[n][b] for n in range(1, 6))
