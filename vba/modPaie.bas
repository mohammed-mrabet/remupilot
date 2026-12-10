Attribute VB_Name = "modPaie"
'==============================================================================
' modPaie - Fonctions de paie marocaine (2026), utilisables dans les cellules.
' Les taux sont lus dans la feuille Parametres (noms definis) : aucun taux en dur.
'   =NetDepuisBrut(10000;0)     -> 8 903,64
'   =BrutDepuisNet(8903,64;0)   -> 10 000,00
'   =CoutEmployeur(10000)       -> 11 749,80
'==============================================================================
Option Explicit

Private Function P(ByVal nom As String) As Double
    P = ThisWorkbook.Names(nom).RefersToRange.Value
End Function

' Impot sur le revenu mensuel, apres reduction pour charges de famille.
Public Function IR_Mensuel(ByVal netImposable As Double, Optional ByVal charges As Long = 0) As Double
    Dim bornes As Variant, taux As Variant, deds As Variant, i As Long, k As Long
    bornes = ThisWorkbook.Names("IR_Bornes").RefersToRange.Value
    taux = ThisWorkbook.Names("IR_Taux").RefersToRange.Value
    deds = ThisWorkbook.Names("IR_Ded").RefersToRange.Value
    k = 1
    For i = 1 To UBound(bornes, 1)
        If netImposable >= bornes(i, 1) Then k = i
    Next i
    If charges > P("MaxCharges") Then charges = P("MaxCharges")
    IR_Mensuel = netImposable * taux(k, 1) - deds(k, 1) - P("DedCharge") * charges
    If IR_Mensuel < 0 Then IR_Mensuel = 0
End Function

Private Function Min2(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Min2 = a Else Min2 = b
End Function

Public Function NetDepuisBrut(ByVal brut As Double, Optional ByVal charges As Long = 0) As Double
    Dim cnss As Double, amo As Double, fp As Double, ni As Double
    cnss = Min2(brut, P("PlafondCNSS")) * P("CNSS_Sal")
    amo = brut * P("AMO_Sal")
    If brut <= P("SeuilFP") Then fp = brut * P("TauxFPBas") Else fp = brut * P("TauxFPHaut")
    fp = Min2(fp, P("PlafondFP"))
    ni = brut - cnss - amo - fp
    NetDepuisBrut = brut - cnss - amo - IR_Mensuel(ni, charges)
End Function

Public Function CoutEmployeur(ByVal brut As Double) As Double
    CoutEmployeur = brut + Min2(brut, P("PlafondCNSS")) * P("CNSS_Pat") _
                  + brut * (P("AF_Pat") + P("AMO_Pat") + P("TFP_Pat"))
End Function

' Brut qui donne le net vise, par dichotomie : le net augmente avec le brut.
Public Function BrutDepuisNet(ByVal netVise As Double, Optional ByVal charges As Long = 0) As Double
    Dim bas As Double, haut As Double, milieu As Double, i As Long
    bas = netVise
    haut = netVise * 2 + 1000
    For i = 1 To 100
        milieu = (bas + haut) / 2
        If NetDepuisBrut(milieu, charges) < netVise Then bas = milieu Else haut = milieu
    Next i
    BrutDepuisNet = Round(haut, 2)
End Function

' Bouton de la feuille Simulateur : net vise (B16) -> brut necessaire (B17).
Public Sub CalculerBrutDepuisNet()
    With ThisWorkbook.Worksheets("Simulateur")
        If Not IsNumeric(.Range("B16").Value) Or .Range("B16").Value <= 0 Then
            MsgBox "Saisir un net mensuel positif en B16.", vbExclamation
            Exit Sub
        End If
        .Range("B17").Value = BrutDepuisNet(.Range("B16").Value, CLng(.Range("B5").Value))
        .Range("B4").Value = .Range("B17").Value   ' le detail du calcul s'affiche au-dessus
    End With
End Sub
