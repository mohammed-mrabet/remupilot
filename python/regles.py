"""Règles de paie (Maroc, 2026) et règles de la campagne.

Implémentation de référence en Python : elle sert d'oracle pour vérifier,
cellule par cellule, les formules du classeur Excel (tests/test_classeur.py).
Les mêmes valeurs figurent dans la feuille « Parametres » du classeur.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date

# --- Paie (valeurs 2026, à revoir à chaque loi de finances) ------------------
CNSS_SAL, PLAFOND_CNSS, AMO_SAL = 0.0448, 6000.0, 0.0226
SEUIL_FP, TAUX_FP_BAS, TAUX_FP_HAUT, PLAFOND_FP = 6500.0, 0.35, 0.25, 35000 / 12
DED_CHARGE, MAX_CHARGES = 50.0, 6
CNSS_PAT, AF_PAT, AMO_PAT, TFP = 0.0898, 0.064, 0.0411, 0.016
# Barème mensuel de l'IR : (borne basse du revenu net imposable, taux, somme à déduire)
BAREME_IR = [(0, 0.0, 0.0), (3333.33, 0.10, 333.33), (5000, 0.20, 833.33),
             (6666.67, 0.30, 1500.0), (8333.33, 0.34, 1833.33), (15000, 0.37, 2283.33)]
# Prime d'ancienneté (Code du travail, art. 350) : (années minimum, taux)
PRIME_ANCIENNETE = [(0, 0.0), (2, 0.05), (5, 0.10), (12, 0.15), (20, 0.20), (25, 0.25)]
SMIG_HORAIRE, HEURES_MOIS = 17.92, 191
SMIG = SMIG_HORAIRE * HEURES_MOIS

# --- Campagne ---------------------------------------------------------------
DATE_CAMPAGNE = date(2027, 1, 1)
BUDGET_AUG, PLAFOND_AUG = 0.03, 0.10     # % de la masse salariale de base ; plafond individuel
BUDGET_BONUS, FACTEUR_ENTREPRISE = 0.12, 1.0  # % de la masse salariale annuelle ; performance de l'entreprise
GRADES = {  # grade: (minimum, point médian, maximum, bonus cible)
    "Assistant": (4500, 6000, 7500, 0.05),
    "Consultant": (7000, 9500, 12000, 0.08),
    "Senior": (11000, 14500, 18000, 0.10),
    "Manager": (17000, 22000, 27000, 0.15),
    "Directeur": (26000, 34000, 42000, 0.20),
}
# Matrice d'augmentation : note de performance (1 à 5) x position dans la fourchette
#   bande 1 : compa-ratio < 0,90 ; bande 2 : 0,90 à 1,10 ; bande 3 : > 1,10
MATRICE = {5: (0.08, 0.06, 0.04), 4: (0.06, 0.045, 0.03), 3: (0.04, 0.03, 0.015),
           2: (0.02, 0.01, 0.0), 1: (0.0, 0.0, 0.0)}
MULT_BONUS = {1: 0.0, 2: 0.5, 3: 1.0, 4: 1.25, 5: 1.5}


def _palier(table, valeur):
    choix = table[0]
    for ligne in table:
        if valeur >= ligne[0]:
            choix = ligne
    return choix


def anciennete(entree: date, ref: date = DATE_CAMPAGNE) -> int:
    if entree > ref:
        return 0
    ans = ref.year - entree.year
    if (ref.month, ref.day) < (entree.month, entree.day):
        ans -= 1
    return ans


def taux_anciennete(annees: int) -> float:
    return _palier(PRIME_ANCIENNETE, annees)[1]


@dataclass
class Paie:
    brut: float
    cnss: float
    amo: float
    frais_pro: float
    net_imposable: float
    ir: float
    net: float
    cout_employeur: float


def paie(brut: float, charges: int = 0) -> Paie:
    cnss = min(brut, PLAFOND_CNSS) * CNSS_SAL
    amo = brut * AMO_SAL
    fp = min(brut * (TAUX_FP_BAS if brut <= SEUIL_FP else TAUX_FP_HAUT), PLAFOND_FP)
    ni = brut - cnss - amo - fp
    _, taux, ded = _palier(BAREME_IR, ni)
    ir = max(0.0, ni * taux - ded - DED_CHARGE * min(charges, MAX_CHARGES))
    cout = brut + min(brut, PLAFOND_CNSS) * CNSS_PAT + brut * (AF_PAT + AMO_PAT + TFP)
    return Paie(brut, cnss, amo, fp, ni, ir, brut - cnss - amo - ir, cout)


def brut_depuis_net(net_vise: float, charges: int = 0) -> float:
    """Brut qui donne le net visé, par dichotomie (même méthode que la macro VBA)."""
    bas, haut = net_vise, net_vise * 2 + 1000
    for _ in range(100):
        milieu = (bas + haut) / 2
        if paie(milieu, charges).net < net_vise:
            bas = milieu
        else:
            haut = milieu
    return round(haut, 2)


def cout_bonus(brut: float, bonus: float) -> float:
    """Coût employeur d'un bonus versé en une fois, le mois où le salaire est `brut`."""
    if bonus <= 0:
        return 0.0
    return bonus + CNSS_PAT * (min(brut + bonus, PLAFOND_CNSS) - min(brut, PLAFOND_CNSS)) \
        + bonus * (AF_PAT + AMO_PAT + TFP)


@dataclass
class Employe:
    matricule: str
    nom: str
    prenom: str
    sexe: str
    departement: str
    grade: str
    entree: date | None
    base: float | None
    note: int | None
    charges: int


def anomalies(e: Employe, matricules: list[str]) -> list[str]:
    """Contrôles de cohérence. Les quatre premiers excluent la personne de la campagne."""
    a = []
    if matricules.count(e.matricule) > 1:
        a.append("DOUBLON")
    if e.grade not in GRADES:
        a.append("GRADE_INCONNU")
    if e.note not in MULT_BONUS:
        a.append("NOTE_INVALIDE")
    if e.entree is None or e.entree > DATE_CAMPAGNE:
        a.append("DATE_ENTREE")
    if e.base is None or e.base < SMIG:
        a.append("SOUS_SMIG")
    if not e.departement:
        a.append("DEPARTEMENT_VIDE")
    return a


BLOQUANTES = {"DOUBLON", "GRADE_INCONNU", "NOTE_INVALIDE", "DATE_ENTREE"}


def bande(compa: float) -> int:
    return 1 if compa < 0.9 else (2 if compa <= 1.1 else 3)


def campagne(employes: list[Employe]) -> dict:
    """Calcule toute la campagne. Retourne les lignes et les coefficients d'ajustement."""
    mats = [e.matricule for e in employes]
    lignes = []
    for e in employes:
        anos = anomalies(e, mats)
        exclu = bool(BLOQUANTES & set(anos))
        base = e.base or 0.0
        ans = anciennete(e.entree) if e.entree else 0
        t_anc = taux_anciennete(ans)
        if exclu:
            compa, b, pct, bonus_th = 0.0, 0, 0.0, 0.0
        else:
            mini, mid, maxi, cible = GRADES[e.grade]
            compa = base / mid
            b = bande(compa)
            pct = MATRICE[e.note][b - 1]
            bonus_th = base * 12 * cible * MULT_BONUS[e.note] * FACTEUR_ENTREPRISE
        lignes.append(dict(e=e, anos=anos, exclu=exclu, base=base, anciennete=ans, taux_anc=t_anc,
                           compa=compa, bande=b, pct_th=pct, aug_th=base * pct, bonus_th=bonus_th))
    inclus = [l for l in lignes if not l["exclu"]]
    masse = sum(l["base"] for l in inclus)
    total_aug = sum(l["aug_th"] for l in inclus)
    coef = min(1.0, BUDGET_AUG * masse / total_aug) if total_aug else 1.0
    total_bonus = sum(l["bonus_th"] for l in inclus)
    coef_bonus = min(1.0, BUDGET_BONUS * masse * 12 / total_bonus) if total_bonus else 1.0
    for l in lignes:
        pct = min(l["pct_th"] * coef, PLAFOND_AUG)
        nouvelle = l["base"] if l["exclu"] else max(l["base"] * (1 + pct), SMIG)
        l.update(pct_final=pct, nouvelle_base=nouvelle, augmentation=nouvelle - l["base"],
                 rattrapage_smig=0.0 if l["exclu"] else nouvelle - l["base"] * (1 + pct),
                 bonus=l["bonus_th"] * coef_bonus)
        avant = paie(l["base"] * (1 + l["taux_anc"]), l["e"].charges)
        apres = paie(nouvelle * (1 + l["taux_anc"]), l["e"].charges)
        l.update(avant=avant, apres=apres, gain_net=apres.net - avant.net,
                 cout_bonus=cout_bonus(apres.brut, l["bonus"]),
                 cout_annuel_avant=12 * avant.cout_employeur,
                 cout_annuel_apres=12 * apres.cout_employeur + cout_bonus(apres.brut, l["bonus"]))
    return dict(lignes=lignes, masse=masse, coef=coef, coef_bonus=coef_bonus,
                total_aug_th=total_aug, total_bonus_th=total_bonus)
