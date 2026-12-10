"""Construit CampagneRemuneration.xlsx : paramètres, données, formules, synthèse.

Tout est calculé par des FORMULES Excel (aucune valeur figée) : le classeur se
recalcule quand on change un paramètre ou les données. Les macros VBA (dossier
vba/) s'importent ensuite dans Excel (voir README).
"""
import csv
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

sys.path.insert(0, str(Path(__file__).resolve().parent))
import regles as R  # noqa: E402

RACINE = Path(__file__).resolve().parent.parent
MAXR = 401  # lignes de données 2 à 401 : 400 salariés au plus
F = "Arial"
BLEU, NOIR, VERT = "0000FF", "000000", "008000"
JAUNE = PatternFill("solid", fgColor="FFF2CC")
ENTETE = PatternFill("solid", fgColor="1F3864")
GRIS = PatternFill("solid", fgColor="F2F2F2")
fin = Side(style="thin", color="BFBFBF")
BORD = Border(left=fin, right=fin, top=fin, bottom=fin)
MAD = '#,##0.00;-#,##0.00;"-"'
MAD0 = '#,##0;-#,##0;"-"'
PCT = '0.0%;-0.0%;"-"'
PCT2 = '0.00%;-0.00%;"-"'

wb = Workbook()


def nom(n, ref):
    wb.defined_names[n] = DefinedName(n, attr_text=ref)


def titre(ws, texte, sous=None):
    ws["A1"] = texte
    ws["A1"].font = Font(name=F, size=14, bold=True, color="1F3864")
    if sous:
        ws["A2"] = sous
        ws["A2"].font = Font(name=F, size=9, italic=True, color="595959")


def entetes(ws, ligne, valeurs, col=1):
    for i, v in enumerate(valeurs):
        c = ws.cell(ligne, col + i, v)
        c.font = Font(name=F, bold=True, color="FFFFFF", size=9)
        c.fill = ENTETE
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = BORD


def ecrire(ws, ref, valeur, fmt=None, couleur=NOIR, gras=False, fond=None):
    c = ws[ref]
    c.value = valeur
    c.font = Font(name=F, color=couleur, bold=gras, size=10)
    if fmt:
        c.number_format = fmt
    if fond:
        c.fill = fond
    return c


# ---------------------------------------------------------------- Accueil
acc = wb.active
acc.title = "Accueil"
titre(acc, "Campagne annuelle d'augmentations et de bonus",
      "Outil de démonstration – société et salariés FICTIFS – règles de paie marocaines 2026")
texte = [
    ("Objectif", "Simuler la campagne annuelle : augmentations selon la performance et la position dans la fourchette "
                 "de salaire, bonus, respect des budgets, impact sur le net des salariés et sur le coût employeur."),
    ("1. Paramètres", "Feuille Parametres : budgets, plafond, matrice d'augmentation, fourchettes, taux de paie. "
                      "Seules les cellules en bleu sur fond jaune se modifient."),
    ("2. Données", "Feuille Employes : une ligne par salarié. Macro ImporterEmployes pour charger un fichier CSV."),
    ("3. Contrôles", "Feuille Controles : anomalies détectées (doublons, grade inconnu, note manquante, date, SMIG). "
                     "Macro ListerAnomalies pour le détail. Les cas bloquants sont exclus de la campagne."),
    ("4. Simulation", "Feuille Simulation : calcul ligne par ligne, du brut au net et au coût employeur, avant et après."),
    ("5. Résultats", "Feuilles Synthese (budget, départements) et Equite (écarts femmes / hommes par grade)."),
    ("6. Scénarios", "Macro SimulerScenarios : compare plusieurs budgets et facteurs de performance."),
    ("7. Power BI", "Macro ExporterPowerBI : exporte les tables du modèle en CSV pour le tableau de bord."),
    ("Macros", "Alt+F11 > Fichier > Importer : vba/modPaie.bas, vba/modCampagne.bas ; puis enregistrer en .xlsm. "
               "Lancer avec Alt+F8."),
    ("Légende", "Bleu sur fond jaune : paramètre à saisir. Noir : formule. Vert : lien vers une autre feuille."),
    ("Limites", "Paie simplifiée : hors CIMR, mutuelle, heures supplémentaires et avantages en nature. "
                "Taux 2026 à revoir à chaque loi de finances."),
]
for i, (k, v) in enumerate(texte, start=4):
    ecrire(acc, f"A{i}", k, gras=True)
    ecrire(acc, f"B{i}", v)
    acc[f"B{i}"].alignment = Alignment(wrap_text=True, vertical="top")
    acc.row_dimensions[i].height = 30
acc.column_dimensions["A"].width = 16
acc.column_dimensions["B"].width = 110

# ---------------------------------------------------------------- Parametres
p = wb.create_sheet("Parametres")
titre(p, "Paramètres de la campagne et de la paie", "Bleu sur fond jaune : à saisir. Sources en colonne C.")
p.column_dimensions["A"].width = 46
p.column_dimensions["B"].width = 14
p.column_dimensions["C"].width = 70
params = [
    # (ligne, libellé, nom, valeur, format, source)
    (4, "Date de la campagne", "DateCampagne", R.DATE_CAMPAGNE, "dd/mm/yyyy", "Date d'effet des augmentations"),
    (5, "Budget augmentations (% de la masse salariale)", "BudgetAug", R.BUDGET_AUG, PCT, "Décision de la direction"),
    (6, "Plafond d'augmentation individuelle", "PlafondAug", R.PLAFOND_AUG, PCT, "Décision de la direction"),
    (7, "Budget bonus (% de la masse salariale annuelle)", "BudgetBonus", R.BUDGET_BONUS, PCT, "Décision de la direction"),
    (8, "Facteur de performance de l'entreprise", "FacteurEntreprise", R.FACTEUR_ENTREPRISE, PCT, "100 % = objectifs atteints"),
    (9, "SMIG horaire (MAD)", "SMIG_Horaire", R.SMIG_HORAIRE, MAD, "Décret n° 2.25.983, en vigueur au 1er janvier 2026"),
    (10, "Heures par mois", "HeuresMois", R.HEURES_MOIS, "0", "Base mensuelle usuelle (191 h)"),
    (13, "CNSS salariale (prestations sociales)", "CNSS_Sal", R.CNSS_SAL, PCT2, "CNSS : 4,48 %, plafonnée"),
    (14, "Plafond mensuel CNSS (MAD)", "PlafondCNSS", R.PLAFOND_CNSS, MAD0, "CNSS : 6 000 MAD par mois"),
    (15, "AMO salariale", "AMO_Sal", R.AMO_SAL, PCT2, "AMO : 2,26 %, sans plafond"),
    (16, "Seuil mensuel des frais professionnels (MAD)", "SeuilFP", R.SEUIL_FP, MAD0, "CGI art. 59 : 78 000 MAD par an"),
    (17, "Frais professionnels jusqu'au seuil", "TauxFPBas", R.TAUX_FP_BAS, PCT, "CGI art. 59"),
    (18, "Frais professionnels au-delà du seuil", "TauxFPHaut", R.TAUX_FP_HAUT, PCT, "CGI art. 59"),
    (19, "Plafond mensuel des frais professionnels (MAD)", "PlafondFP", None, MAD, "CGI art. 59 : 35 000 MAD par an"),
    (20, "Réduction d'IR par personne à charge (MAD/mois)", "DedCharge", R.DED_CHARGE, MAD0, "CGI art. 74"),
    (21, "Personnes à charge prises en compte, au plus", "MaxCharges", R.MAX_CHARGES, "0", "CGI art. 74"),
    (24, "CNSS patronale (prestations sociales, plafonnée)", "CNSS_Pat", R.CNSS_PAT, PCT2, "CNSS"),
    (25, "Allocations familiales", "AF_Pat", R.AF_PAT, PCT2, "CNSS"),
    (26, "AMO patronale (participation comprise)", "AMO_Pat", R.AMO_PAT, PCT2, "CNSS"),
    (27, "Taxe de formation professionnelle", "TFP_Pat", R.TFP, PCT2, "CNSS"),
]
for ligne, lib, n, val, fmt, src in params:
    ecrire(p, f"A{ligne}", lib)
    if n == "PlafondFP":
        ecrire(p, f"B{ligne}", "=35000/12", fmt)
    else:
        ecrire(p, f"B{ligne}", val, fmt, BLEU, fond=JAUNE)
    ecrire(p, f"C{ligne}", src)
    p[f"C{ligne}"].font = Font(name=F, size=9, color="595959")
    nom(n, f"Parametres!$B${ligne}")
ecrire(p, "A11", "SMIG mensuel (MAD)")
ecrire(p, "B11", "=SMIG_Horaire*HeuresMois", MAD)
nom("SMIG", "Parametres!$B$11")
for ligne, t in [(3, "Campagne"), (12, "Paie – part salariale (2026)"), (23, "Paie – part patronale (2026)")]:
    ecrire(p, f"A{ligne}", t, gras=True, fond=GRIS)

# Barème IR
ecrire(p, "E3", "Barème mensuel de l'IR (CGI art. 73, loi de finances 2025)", gras=True, fond=GRIS)
entetes(p, 4, ["Revenu net imposable à partir de", "Taux", "Somme à déduire"], col=5)
for i, (borne, taux, ded) in enumerate(R.BAREME_IR, start=5):
    ecrire(p, f"E{i}", borne, MAD, BLEU, fond=JAUNE)
    ecrire(p, f"F{i}", taux, PCT, BLEU, fond=JAUNE)
    ecrire(p, f"G{i}", ded, MAD, BLEU, fond=JAUNE)
nom("IR_Bornes", "Parametres!$E$5:$E$10")
nom("IR_Taux", "Parametres!$F$5:$F$10")
nom("IR_Ded", "Parametres!$G$5:$G$10")
# Prime d'ancienneté
ecrire(p, "E13", "Prime d'ancienneté (Code du travail, art. 350)", gras=True, fond=GRIS)
entetes(p, 14, ["Ancienneté (années) à partir de", "Taux"], col=5)
for i, (ans, taux) in enumerate(R.PRIME_ANCIENNETE, start=15):
    ecrire(p, f"E{i}", ans, "0", BLEU, fond=JAUNE)
    ecrire(p, f"F{i}", taux, PCT, BLEU, fond=JAUNE)
nom("Anc_Annees", "Parametres!$E$15:$E$20")
nom("Anc_Taux", "Parametres!$F$15:$F$20")
# Fourchettes
ecrire(p, "E23", "Fourchettes de salaire de base mensuel par grade (MAD) et bonus cible", gras=True, fond=GRIS)
entetes(p, 24, ["Grade", "Minimum", "Point médian", "Maximum", "Bonus cible (% annuel)"], col=5)
for i, (g, (mi, md, ma, bc)) in enumerate(R.GRADES.items(), start=25):
    ecrire(p, f"E{i}", g, couleur=BLEU, fond=JAUNE)
    for col, v, fmt in [("F", mi, MAD0), ("G", md, MAD0), ("H", ma, MAD0), ("I", bc, PCT)]:
        ecrire(p, f"{col}{i}", v, fmt, BLEU, fond=JAUNE)
nom("Grades", "Parametres!$E$25:$E$29")
nom("Grade_Min", "Parametres!$F$25:$F$29")
nom("Grade_Mid", "Parametres!$G$25:$G$29")
nom("Grade_Max", "Parametres!$H$25:$H$29")
nom("Grade_Bonus", "Parametres!$I$25:$I$29")
# Matrice
ecrire(p, "E32", "Matrice d'augmentation : note de performance × position dans la fourchette", gras=True, fond=GRIS)
entetes(p, 33, ["Note", "Compa-ratio < 0,90", "0,90 à 1,10", "> 1,10", "Multiplicateur de bonus"], col=5)
for i, note in enumerate(range(1, 6), start=34):
    ecrire(p, f"E{i}", note, "0", BLEU, fond=JAUNE)
    for col, v in zip("FGH", R.MATRICE[note]):
        ecrire(p, f"{col}{i}", v, PCT, BLEU, fond=JAUNE)
    ecrire(p, f"I{i}", R.MULT_BONUS[note], "0.00", BLEU, fond=JAUNE)
nom("Notes", "Parametres!$E$34:$E$38")
nom("Matrice", "Parametres!$F$34:$H$38")
nom("MultBonus", "Parametres!$I$34:$I$38")
p["F33"].comment = Comment("Compa-ratio = salaire de base / point médian du grade. "
                           "Sous le point médian, l'augmentation est plus forte pour rattraper le marché.", "RemuPilot")
for col in "EFGHI":
    p.column_dimensions[col].width = 17

# ---------------------------------------------------------------- Employes
emp = wb.create_sheet("Employes")
cols_emp = ["Matricule", "Nom", "Prénom", "Sexe", "Département", "Grade", "Date d'entrée",
            "Salaire de base mensuel (MAD)", "Note de performance (1-5)", "Personnes à charge"]
entetes(emp, 1, cols_emp)
with (RACINE / "data" / "employes.csv").open(encoding="utf-8") as f:
    donnees = list(csv.reader(f, delimiter=";"))[1:]
for r, l in enumerate(donnees, start=2):
    vals = [l[0], l[1], l[2], l[3], l[4], l[5], date.fromisoformat(l[6]) if l[6] else None,
            float(l[7]) if l[7] else None, int(l[8]) if l[8] else None, int(l[9]) if l[9] else 0]
    for c, v in enumerate(vals, start=1):
        cell = emp.cell(r, c, v)
        cell.font = Font(name=F, color=BLEU, size=10)
    emp.cell(r, 7).number_format = "dd/mm/yyyy"
    emp.cell(r, 8).number_format = MAD0
for c, w in zip("ABCDEFGHIJ", [10, 14, 12, 6, 18, 12, 12, 14, 12, 11]):
    emp.column_dimensions[c].width = w
emp.freeze_panes = "B2"
emp.row_dimensions[1].height = 42
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True,
                    error="La note doit être un entier de 1 à 5.", errorTitle="Note invalide")
emp.add_data_validation(dv)
dv.add(f"I2:I{MAXR}")
dvg = DataValidation(type="list", formula1="=Grades", allow_blank=True)
emp.add_data_validation(dvg)
dvg.add(f"F2:F{MAXR}")

# ---------------------------------------------------------------- Simulation
s = wb.create_sheet("Simulation")
COLS = [  # (lettre, en-tête, formule avec {r}, format)
    ("A", "Matricule", '=IF(Employes!A{r}="","",Employes!A{r})', None),
    ("B", "Nom", '=IF($A{r}="","",Employes!B{r}&" "&Employes!C{r})', None),
    ("C", "Sexe", '=IF($A{r}="","",Employes!D{r})', None),
    ("D", "Département", '=IF($A{r}="","",Employes!E{r}&"")', None),
    ("E", "Grade", '=IF($A{r}="","",Employes!F{r}&"")', None),
    ("F", "Salaire de base", '=IF($A{r}="","",N(Employes!H{r}))', MAD),
    ("G", "Note", '=IF($A{r}="","",IF(Employes!I{r}="","",Employes!I{r}))', "0"),
    ("H", "Pers. à charge", '=IF($A{r}="","",N(Employes!J{r}))', "0"),
    ("I", "Doublon", '=IF($A{r}="","",IF(COUNTIF(Employes!$A$2:$A$' + str(MAXR) + ',$A{r})>1,1,0))', "0"),
    ("J", "Grade inconnu", '=IF($A{r}="","",IF(ISNA(MATCH($E{r},Grades,0)),1,0))', "0"),
    ("K", "Note invalide", '=IF($A{r}="","",IF(ISNA(MATCH($G{r},Notes,0)),1,0))', "0"),
    ("L", "Date d'entrée", '=IF($A{r}="","",IF(OR(Employes!G{r}="",Employes!G{r}>DateCampagne),1,0))', "0"),
    ("M", "Sous le SMIG", '=IF($A{r}="","",IF($F{r}<SMIG,1,0))', "0"),
    ("N", "Département vide", '=IF($A{r}="","",IF($D{r}="",1,0))', "0"),
    ("O", "Exclu", '=IF($A{r}="","",IF($I{r}+$J{r}+$K{r}+$L{r}>0,1,0))', "0"),
    ("P", "Nb anomalies", '=IF($A{r}="","",SUM($I{r}:$N{r}))', "0"),
    ("Q", "Ancienneté (ans)", '=IF($A{r}="","",IF($L{r}=1,0,DATEDIF(Employes!G{r},DateCampagne,"y")))', "0"),
    ("R", "Prime ancienneté", '=IF($A{r}="","",INDEX(Anc_Taux,MATCH($Q{r},Anc_Annees,1)))', PCT),
    ("S", "Compa-ratio", '=IF($A{r}="","",IF($O{r}=1,0,$F{r}/INDEX(Grade_Mid,MATCH($E{r},Grades,0))))', "0.00"),
    ("T", "Bande", '=IF($A{r}="","",IF($O{r}=1,0,IF($S{r}<0.9,1,IF($S{r}<=1.1,2,3))))', "0"),
    ("U", "% théorique", '=IF($A{r}="","",IF($O{r}=1,0,INDEX(Matrice,$G{r},$T{r})))', PCT2),
    ("V", "Augm. théorique", '=IF($A{r}="","",$F{r}*$U{r})', MAD),
    ("W", "% final", '=IF($A{r}="","",MIN($U{r}*CoefAug,PlafondAug))', PCT2),
    ("X", "Nouvelle base", '=IF($A{r}="","",IF($O{r}=1,$F{r},MAX($F{r}*(1+$W{r}),SMIG)))', MAD),
    ("Y", "Augmentation (MAD/mois)", '=IF($A{r}="","",$X{r}-$F{r})', MAD),
    ("Z", "Bonus théorique (annuel)", '=IF($A{r}="","",IF($O{r}=1,0,$F{r}*12*INDEX(Grade_Bonus,MATCH($E{r},Grades,0))'
                                     '*INDEX(MultBonus,MATCH($G{r},Notes,0))*FacteurEntreprise))', MAD),
    ("AA", "Bonus final", '=IF($A{r}="","",$Z{r}*CoefBonus)', MAD),
]


def bloc_paie(brut, cnss, amo, fp, ni, ir, net, cout, sfx):
    b = f"${brut}{{r}}"
    return [
        (brut, f"Brut {sfx}", "", MAD),
        (cnss, f"CNSS {sfx}", f'=IF($A{{r}}="","",MIN({b},PlafondCNSS)*CNSS_Sal)', MAD),
        (amo, f"AMO {sfx}", f'=IF($A{{r}}="","",{b}*AMO_Sal)', MAD),
        (fp, f"Frais pro {sfx}", f'=IF($A{{r}}="","",MIN({b}*IF({b}<=SeuilFP,TauxFPBas,TauxFPHaut),PlafondFP))', MAD),
        (ni, f"Net imposable {sfx}", f'=IF($A{{r}}="","",{b}-${cnss}{{r}}-${amo}{{r}}-${fp}{{r}})', MAD),
        (ir, f"IR {sfx}", f'=IF($A{{r}}="","",MAX(0,${ni}{{r}}*INDEX(IR_Taux,MATCH(MAX(0,${ni}{{r}}),IR_Bornes,1))'
                          f'-INDEX(IR_Ded,MATCH(MAX(0,${ni}{{r}}),IR_Bornes,1))-DedCharge*MIN($H{{r}},MaxCharges)))', MAD),
        (net, f"Net {sfx}", f'=IF($A{{r}}="","",{b}-${cnss}{{r}}-${amo}{{r}}-${ir}{{r}})', MAD),
        (cout, f"Coût employeur {sfx}", f'=IF($A{{r}}="","",{b}+MIN({b},PlafondCNSS)*CNSS_Pat+{b}*(AF_Pat+AMO_Pat+TFP_Pat))', MAD),
    ]


av = bloc_paie("AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "avant")
av[0] = ("AB", "Brut avant", '=IF($A{r}="","",$F{r}*(1+$R{r}))', MAD)
ap = bloc_paie("AJ", "AK", "AL", "AM", "AN", "AO", "AP", "AQ", "après")
ap[0] = ("AJ", "Brut après", '=IF($A{r}="","",$X{r}*(1+$R{r}))', MAD)
COLS += av + ap + [
    ("AR", "Gain net mensuel", '=IF($A{r}="","",$AP{r}-$AH{r})', MAD),
    ("AS", "Coût employeur du bonus", '=IF($A{r}="","",IF($AA{r}<=0,0,$AA{r}+CNSS_Pat*(MIN($AJ{r}+$AA{r},PlafondCNSS)'
                                      '-MIN($AJ{r},PlafondCNSS))+$AA{r}*(AF_Pat+AMO_Pat+TFP_Pat)))', MAD),
    ("AT", "Coût annuel avant", '=IF($A{r}="","",12*$AI{r})', MAD0),
    ("AU", "Coût annuel après", '=IF($A{r}="","",12*$AQ{r}+$AS{r})', MAD0),
    ("AV", "Au-dessus du maximum", '=IF($A{r}="","",IF($O{r}=1,0,IF($X{r}>INDEX(Grade_Max,MATCH($E{r},Grades,0)),1,0)))', "0"),
    ("AW", "Dont rattrapage SMIG", '=IF($A{r}="","",IF($O{r}=1,0,$X{r}-$F{r}*(1+$W{r})))', MAD),
]
entetes(s, 1, [c[1] for c in COLS])
s.row_dimensions[1].height = 45
for r in range(2, MAXR + 1):
    for lettre, _, formule, fmt in COLS:
        c = s[f"{lettre}{r}"]
        c.value = formule.format(r=r)
        c.font = Font(name=F, size=9, color=VERT if lettre in "ABCDEFGH" else NOIR)
        if fmt:
            c.number_format = fmt
for lettre, *_ in COLS:
    s.column_dimensions[lettre].width = 11
s.column_dimensions["B"].width = 20
s.column_dimensions["D"].width = 16
s.freeze_panes = "C2"
s.conditional_formatting.add(f"A2:B{MAXR}", FormulaRule(formula=["$O2=1"], fill=PatternFill("solid", fgColor="F8CBAD")))
s.conditional_formatting.add(f"A2:B{MAXR}", FormulaRule(formula=["AND($O2=0,$P2>0)"], fill=PatternFill("solid", fgColor="FFE699")))

rng = lambda col: f"Simulation!${col}$2:${col}${MAXR}"  # noqa: E731

# ---------------------------------------------------------------- Synthese
sy = wb.create_sheet("Synthese", 2)
titre(sy, "Synthèse de la campagne", "Montants en MAD. Les salariés exclus (anomalie bloquante) ne sont pas dans les budgets.")
kpi = [
    (4, "Effectif importé", f'=COUNTIF({rng("A")},"?*")', "0", None),
    (5, "Salariés exclus (à régulariser)", f'=SUM({rng("O")})', "0", None),
    (6, "Masse salariale de base mensuelle (inclus)", f'=SUMIFS({rng("F")},{rng("O")},0)', MAD0, "MasseBase"),
    (7, "Budget d'augmentation mensuel", "=BudgetAug*MasseBase", MAD0, None),
    (8, "Augmentations théoriques (matrice)", f'=SUMIFS({rng("V")},{rng("O")},0)', MAD0, "TotalAugTh"),
    (9, "Coefficient d'ajustement au budget", "=IF(TotalAugTh=0,1,MIN(1,BudgetAug*MasseBase/TotalAugTh))", "0.0000", "CoefAug"),
    (10, "Augmentations accordées (mensuel)", f'=SUMIFS({rng("Y")},{rng("O")},0)', MAD0, None),
    (11, "Consommation du budget (hors rattrapage SMIG)", "=IF(B7=0,0,(B10-B23)/B7)", PCT, None),
    (12, "Augmentation moyenne de la masse", "=IF(MasseBase=0,0,B10/MasseBase)", PCT2, None),
    (14, "Budget bonus annuel", "=BudgetBonus*MasseBase*12", MAD0, None),
    (15, "Bonus théoriques", f'=SUMIFS({rng("Z")},{rng("O")},0)', MAD0, "TotalBonusTh"),
    (16, "Coefficient d'ajustement des bonus", "=IF(TotalBonusTh=0,1,MIN(1,BudgetBonus*MasseBase*12/TotalBonusTh))", "0.0000", "CoefBonus"),
    (17, "Bonus accordés", f'=SUMIFS({rng("AA")},{rng("O")},0)', MAD0, None),
    (19, "Coût employeur annuel des salaires actuels (sans bonus)", f'=SUM({rng("AT")})', MAD0, None),
    (20, "Coût employeur annuel après (bonus compris)", f'=SUM({rng("AU")})', MAD0, None),
    (21, "Coût supplémentaire de la campagne", "=B20-B19", MAD0, None),
    (22, "Hausse du coût employeur", "=IF(B19=0,0,B21/B19)", PCT2, None),
    (23, "Rattrapage au SMIG inclus dans les augmentations (obligation légale)", f'=SUMIFS({rng("AW")},{rng("O")},0)', MAD, None),
]
for ligne, lib, f_, fmt, n in kpi:
    ecrire(sy, f"A{ligne}", lib)
    ecrire(sy, f"B{ligne}", f_, fmt, gras=True)
    if n:
        nom(n, f"Synthese!$B${ligne}")
for ligne, t in [(3, "Augmentations"), (13, "Bonus"), (18, "Coût employeur")]:
    ecrire(sy, f"A{ligne}", t, gras=True, fond=GRIS)
sy.conditional_formatting.add("B11", FormulaRule(formula=["B11>1.0001"], font=Font(color="C00000", bold=True)))
sy.column_dimensions["A"].width = 58
sy.column_dimensions["B"].width = 16
entetes(sy, 3, ["Département", "Effectif inclus", "Masse de base", "Augmentations", "% d'augmentation",
                "Bonus", "Coût suppl. annuel"], col=4)
for i, dep in enumerate(["Audit", "Conseil", "Fiscalité", "Financial Advisory", "Fonctions support"], start=4):
    d = f"$D{i}"
    ecrire(sy, f"D{i}", dep, couleur=BLEU)
    ecrire(sy, f"E{i}", f'=COUNTIFS({rng("D")},{d},{rng("O")},0)', "0")
    ecrire(sy, f"F{i}", f'=SUMIFS({rng("F")},{rng("D")},{d},{rng("O")},0)', MAD0)
    ecrire(sy, f"G{i}", f'=SUMIFS({rng("Y")},{rng("D")},{d},{rng("O")},0)', MAD0)
    ecrire(sy, f"H{i}", f"=IF(F{i}=0,0,G{i}/F{i})", PCT2)
    ecrire(sy, f"I{i}", f'=SUMIFS({rng("AA")},{rng("D")},{d},{rng("O")},0)', MAD0)
    ecrire(sy, f"J{i}", f'=SUMIFS({rng("AU")},{rng("D")},{d})-SUMIFS({rng("AT")},{rng("D")},{d})', MAD0)
ecrire(sy, "D9", "Total", gras=True)
for col in "EFGIJ":
    ecrire(sy, f"{col}9", f"=SUM({col}4:{col}8)", MAD0 if col != "E" else "0", gras=True)
ecrire(sy, "H9", "=IF(F9=0,0,G9/F9)", PCT2, gras=True)
ecrire(sy, "D10", "Contrôle : total des départements = total général", couleur="595959")
ecrire(sy, "J10", '=IF(ABS(G9-B10)<0.01,"OK","ÉCART")', gras=True)
for col, w in zip("DEFGHIJ", [20, 10, 14, 14, 12, 14, 16]):
    sy.column_dimensions[col].width = w
ch = BarChart()
ch.type = "bar"
ch.title = "Augmentation moyenne par département"
ch.y_axis.title = "% de la masse de base"
ch.add_data(Reference(sy, min_col=8, min_row=3, max_row=8), titles_from_data=True)
ch.set_categories(Reference(sy, min_col=4, min_row=4, max_row=8))
ch.legend = None
ch.roundedCorners = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.y_axis.numFmt = "0.0%"
ch.height, ch.width = 9, 16
sy.add_chart(ch, "D13")

# ---------------------------------------------------------------- Controles
co = wb.create_sheet("Controles", 3)
titre(co, "Contrôles de cohérence des données",
      "Une anomalie bloquante exclut le salarié de la campagne jusqu'à correction. Macro ListerAnomalies : détail par salarié.")
entetes(co, 4, ["Contrôle", "Nombre", "Bloquant", "Action attendue"])
controles = [
    ("Matricule en double", "I", "Oui", "Vérifier l'export de la paie et supprimer le doublon"),
    ("Grade inconnu", "J", "Oui", "Rattacher le salarié à un grade de la grille"),
    ("Note de performance manquante ou invalide", "K", "Oui", "Obtenir la note du manager (1 à 5)"),
    ("Date d'entrée manquante ou après la campagne", "L", "Oui", "Corriger la date dans le SIRH"),
    ("Salaire de base inférieur au SMIG", "M", "Non", "Le salaire est porté au SMIG ; vérifier le contrat"),
    ("Département vide", "N", "Non", "Compléter le département"),
    ("Nouveau salaire au-dessus du maximum du grade", "AV", "Non", "Valider l'exception avec la direction"),
]
for i, (lib, col, bloq, action) in enumerate(controles, start=5):
    ecrire(co, f"A{i}", lib)
    ecrire(co, f"B{i}", f"=SUM({rng(col)})", "0", gras=True)
    ecrire(co, f"C{i}", bloq)
    ecrire(co, f"D{i}", action)
co.conditional_formatting.add("B5:B11", FormulaRule(formula=["B5>0"], fill=PatternFill("solid", fgColor="F8CBAD")))
ecrire(co, "A13", "Détail des anomalies (rempli par la macro ListerAnomalies)", gras=True, fond=GRIS)
entetes(co, 14, ["Matricule", "Nom", "Anomalie", "Bloquant"])
for c, w in zip("ABCD", [44, 22, 44, 60]):
    co.column_dimensions[c].width = w

# ---------------------------------------------------------------- Equite
eq = wb.create_sheet("Equite", 4)
titre(eq, "Équité salariale femmes / hommes par grade (salaire de base, avant campagne)",
      "Alerte si l'écart dépasse le seuil avec au moins 3 personnes de chaque côté. Un écart à expliquer n'est pas forcément une discrimination.")
ecrire(eq, "A3", "Seuil d'alerte")
ecrire(eq, "B3", 0.05, PCT, BLEU, fond=JAUNE)
entetes(eq, 5, ["Grade", "Femmes", "Salaire moyen F", "Hommes", "Salaire moyen H", "Écart (H-F)/H", "Alerte"])
for i, g in enumerate(R.GRADES, start=6):
    ecrire(eq, f"A{i}", f"=INDEX(Grades,{i - 5})", couleur=VERT)
    for sexe, cn, cm in [("F", "B", "C"), ("H", "D", "E")]:
        ecrire(eq, f"{cn}{i}", f'=COUNTIFS({rng("E")},$A{i},{rng("C")},"{sexe}",{rng("O")},0)', "0")
        ecrire(eq, f"{cm}{i}", f'=IF({cn}{i}=0,0,SUMIFS({rng("F")},{rng("E")},$A{i},{rng("C")},"{sexe}",{rng("O")},0)/{cn}{i})', MAD0)
    ecrire(eq, f"F{i}", f"=IF(OR(C{i}=0,E{i}=0),0,(E{i}-C{i})/E{i})", PCT)
    ecrire(eq, f"G{i}", f'=IF(AND(B{i}>=3,D{i}>=3,ABS(F{i})>$B$3),"À analyser","")', gras=True)
for c, w in zip("ABCDEFG", [14, 9, 15, 9, 15, 13, 12]):
    eq.column_dimensions[c].width = w

# ---------------------------------------------------------------- Scenarios
sc = wb.create_sheet("Scenarios", 5)
titre(sc, "Comparaison de scénarios", "Rempli par la macro SimulerScenarios : budgets et facteurs saisis ci-dessous.")
ecrire(sc, "A4", "Budgets d'augmentation à tester")
for col, v in zip("BCD", [0.03, 0.04, 0.05]):
    ecrire(sc, f"{col}4", v, PCT, BLEU, fond=JAUNE)
ecrire(sc, "A5", "Facteurs de performance à tester")
for col, v in zip("BCD", [0.8, 1.0, 1.2]):
    ecrire(sc, f"{col}5", v, PCT, BLEU, fond=JAUNE)
entetes(sc, 7, ["Budget augm.", "Facteur perf.", "Augmentations (mensuel)", "Bonus accordés",
                "Coût suppl. annuel", "Hausse du coût", "Gain net moyen"])
sc.column_dimensions["A"].width = 34
for c in "BCDEFG":
    sc.column_dimensions[c].width = 16

# ---------------------------------------------------------------- Simulateur
si = wb.create_sheet("Simulateur", 6)
titre(si, "Simulateur de paie individuel", "Du brut au net (formules). Du net au brut : macro CalculerBrutDepuisNet.")
ecrire(si, "A4", "Salaire brut mensuel (MAD)")
ecrire(si, "B4", 10000, MAD, BLEU, fond=JAUNE)
ecrire(si, "A5", "Personnes à charge")
ecrire(si, "B5", 0, "0", BLEU, fond=JAUNE)
lignes_sim = [
    (7, "CNSS salariale", "=MIN(B4,PlafondCNSS)*CNSS_Sal"),
    (8, "AMO salariale", "=B4*AMO_Sal"),
    (9, "Frais professionnels", "=MIN(B4*IF(B4<=SeuilFP,TauxFPBas,TauxFPHaut),PlafondFP)"),
    (10, "Revenu net imposable", "=B4-B7-B8-B9"),
    (11, "IR", "=MAX(0,B10*INDEX(IR_Taux,MATCH(MAX(0,B10),IR_Bornes,1))-INDEX(IR_Ded,MATCH(MAX(0,B10),IR_Bornes,1))-DedCharge*MIN(B5,MaxCharges))"),
    (12, "Salaire net", "=B4-B7-B8-B11"),
    (13, "Coût employeur", "=B4+MIN(B4,PlafondCNSS)*CNSS_Pat+B4*(AF_Pat+AMO_Pat+TFP_Pat)"),
]
for ligne, lib, f_ in lignes_sim:
    ecrire(si, f"A{ligne}", lib, gras=ligne in (12, 13))
    ecrire(si, f"B{ligne}", f_, MAD, gras=ligne in (12, 13))
ecrire(si, "A16", "Net mensuel visé (MAD)")
ecrire(si, "B16", 9000, MAD, BLEU, fond=JAUNE)
ecrire(si, "A17", "Brut nécessaire (macro CalculerBrutDepuisNet)")
ecrire(si, "B17", None, MAD, gras=True)
si.column_dimensions["A"].width = 44
si.column_dimensions["B"].width = 16

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = ws.title in ("Employes", "Simulation")
sortie = RACINE / "CampagneRemuneration.xlsx"
wb.save(sortie)
print(sortie)
