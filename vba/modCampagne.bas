Attribute VB_Name = "modCampagne"
'==============================================================================
' modCampagne - Automatisation de la campagne d'augmentations et de bonus.
'   ImporterEmployes   : charge un CSV (UTF-8, separateur ;) dans la feuille Employes
'   ListerAnomalies    : detail des controles de coherence dans la feuille Controles
'   SimulerScenarios   : compare des budgets et des facteurs de performance
'   ExporterPowerBI    : exporte les tables du modele en CSV pour Power BI
' Les calculs restent dans les formules : les macros ne font que charger,
' piloter et exporter. Toute erreur est signalee, jamais ignoree.
'==============================================================================
Option Explicit

Private Const PREMIERE As Long = 2
Private Const DERNIERE As Long = 401          ' 400 salaries au plus
Private Const ENTETE_CSV As String = "Matricule;Nom;Prenom;Sexe;Departement;Grade;DateEntree;SalaireBase;NotePerformance;PersonnesACharge"

Private Function Feuille(ByVal nom As String) As Worksheet
    Set Feuille = ThisWorkbook.Worksheets(nom)
End Function

Private Function LireTexteUtf8(ByVal chemin As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile chemin
    LireTexteUtf8 = st.ReadText
    st.Close
End Function

Private Sub EcrireTexteUtf8(ByVal chemin As String, ByVal texte As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText texte
    st.SaveToFile chemin, 2
    st.Close
End Sub

' Nombre au format CSV international (point decimal), quelle que soit la langue de Windows.
Private Function Num(ByVal v As Variant) As String
    ' Une cellule vide ou une formule qui renvoie "" donne un champ vide (pas de comparaison nombre/texte).
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(v) = 0 Then Exit Function
    End If
    Num = Trim$(Str$(Round(CDbl(v), 6)))
End Function

Private Function DateIso(ByVal texte As String) As Variant
    ' "2019-05-29" -> date ; vide ou invalide -> Empty (le controle "Date d'entree" le signalera)
    If texte Like "####-##-##" Then
        DateIso = DateSerial(CInt(Left$(texte, 4)), CInt(Mid$(texte, 6, 2)), CInt(Right$(texte, 2)))
    Else
        DateIso = Empty
    End If
End Function

Public Sub ImporterEmployes()
    Dim chemin As Variant, lignes() As String, champs() As String
    Dim i As Long, r As Long, nbIgnorees As Long
    chemin = Application.GetOpenFilename("Fichier CSV (*.csv), *.csv", , "Choisir l'export des salaries")
    If VarType(chemin) = vbBoolean Then Exit Sub
    lignes = Split(Replace(LireTexteUtf8(CStr(chemin)), vbCr, ""), vbLf)
    If Replace(lignes(0), ChrW(&HFEFF), "") <> ENTETE_CSV Then
        MsgBox "En-tete inattendu. Colonnes attendues :" & vbLf & ENTETE_CSV, vbCritical
        Exit Sub
    End If
    If UBound(lignes) > DERNIERE Then
        MsgBox "Le fichier depasse " & (DERNIERE - 1) & " salaries.", vbCritical
        Exit Sub
    End If
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Fin
    With Feuille("Employes")
        .Range(.Cells(PREMIERE, 1), .Cells(DERNIERE, 10)).ClearContents
        r = PREMIERE
        For i = 1 To UBound(lignes)
            If Len(Trim$(lignes(i))) > 0 Then
                champs = Split(lignes(i), ";")
                If UBound(champs) <> 9 Then
                    nbIgnorees = nbIgnorees + 1
                Else
                    .Cells(r, 1).NumberFormat = "@"
                    .Cells(r, 1).Value = champs(0)
                    .Cells(r, 2).Value = champs(1)
                    .Cells(r, 3).Value = champs(2)
                    .Cells(r, 4).Value = champs(3)
                    .Cells(r, 5).Value = champs(4)
                    .Cells(r, 6).Value = champs(5)
                    .Cells(r, 7).Value = DateIso(champs(6))
                    If Len(champs(7)) > 0 Then .Cells(r, 8).Value = Val(champs(7))
                    If Len(champs(8)) > 0 Then .Cells(r, 9).Value = Val(champs(8))
                    .Cells(r, 10).Value = Val(champs(9))
                    r = r + 1
                End If
            End If
        Next i
    End With
Fin:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Import interrompu ligne " & i & " : " & Err.Description, vbCritical
    Else
        MsgBox (r - PREMIERE) & " salaries importes." & IIf(nbIgnorees > 0, vbLf & nbIgnorees & _
               " ligne(s) mal formee(s) ignoree(s).", ""), vbInformation
        ListerAnomalies
    End If
End Sub

Public Sub ListerAnomalies()
    Dim s As Worksheet, c As Worksheet, r As Long, k As Long, j As Long, sortie As Long
    Dim cols As Variant, libelles As Variant, bloquant As Variant
    cols = Array("I", "J", "K", "L", "M", "N", "AV")
    libelles = Array("Matricule en double", "Grade inconnu", "Note de performance manquante ou invalide", _
                     "Date d'entree manquante ou apres la campagne", "Salaire de base inferieur au SMIG", _
                     "Departement vide", "Nouveau salaire au-dessus du maximum du grade")
    bloquant = Array("Oui", "Oui", "Oui", "Oui", "Non", "Non", "Non")
    Set s = Feuille("Simulation")
    Set c = Feuille("Controles")
    Application.Calculate
    c.Range("A15:D2000").ClearContents
    sortie = 15
    For r = PREMIERE To DERNIERE
        If s.Cells(r, "A").Value <> "" Then
            For j = 0 To UBound(cols)
                If s.Range(cols(j) & r).Value = 1 Then
                    c.Cells(sortie, 1).Value = s.Cells(r, "A").Value
                    c.Cells(sortie, 2).Value = s.Cells(r, "B").Value
                    c.Cells(sortie, 3).Value = libelles(j)
                    c.Cells(sortie, 4).Value = bloquant(j)
                    sortie = sortie + 1
                    k = k + 1
                End If
            Next j
        End If
    Next r
    If k = 0 Then c.Cells(15, 1).Value = "Aucune anomalie."
    c.Activate
    c.Range("A13").Select
End Sub

Private Function EstNombre(ByVal v As Variant) As Boolean
    ' IsNumeric(Empty) vaut True en VBA : on exclut explicitement les cellules vides.
    If IsEmpty(v) Then Exit Function
    EstNombre = IsNumeric(v)
End Function

Public Sub SimulerScenarios()
    Dim sc As Worksheet, sy As Worksheet, s As Worksheet
    Dim budgetInitial As Double, facteurInitial As Double, i As Long, j As Long, r As Long
    Set sc = Feuille("Scenarios"): Set sy = Feuille("Synthese"): Set s = Feuille("Simulation")
    budgetInitial = ThisWorkbook.Names("BudgetAug").RefersToRange.Value
    facteurInitial = ThisWorkbook.Names("FacteurEntreprise").RefersToRange.Value
    Application.ScreenUpdating = False
    On Error GoTo Fin
    sc.Range("A8:G100").ClearContents
    r = 8
    For i = 2 To 4
        For j = 2 To 4
            If EstNombre(sc.Cells(4, i).Value) And EstNombre(sc.Cells(5, j).Value) Then
                ThisWorkbook.Names("BudgetAug").RefersToRange.Value = sc.Cells(4, i).Value
                ThisWorkbook.Names("FacteurEntreprise").RefersToRange.Value = sc.Cells(5, j).Value
                Application.Calculate
                sc.Cells(r, 1).Value = sc.Cells(4, i).Value
                sc.Cells(r, 2).Value = sc.Cells(5, j).Value
                sc.Cells(r, 3).Value = sy.Range("B10").Value
                sc.Cells(r, 4).Value = sy.Range("B17").Value
                sc.Cells(r, 5).Value = sy.Range("B21").Value
                sc.Cells(r, 6).Value = sy.Range("B22").Value
                sc.Cells(r, 7).Value = Application.WorksheetFunction.AverageIfs( _
                    s.Range("AR2:AR401"), s.Range("O2:O401"), 0)
                r = r + 1
            End If
        Next j
    Next i
    sc.Range("A8:B" & r).NumberFormat = "0.0%"
    sc.Range("C8:E" & r).NumberFormat = "#,##0"
    sc.Range("F8:F" & r).NumberFormat = "0.00%"
    sc.Range("G8:G" & r).NumberFormat = "#,##0.00"
Fin:
    ' Les parametres d'origine sont toujours remis, meme en cas d'erreur.
    ThisWorkbook.Names("BudgetAug").RefersToRange.Value = budgetInitial
    ThisWorkbook.Names("FacteurEntreprise").RefersToRange.Value = facteurInitial
    Application.Calculate
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then MsgBox "Simulation interrompue : " & Err.Description, vbCritical Else sc.Activate
End Sub

Public Sub ExporterPowerBI()
    Dim dossier As String, s As Worksheet, p As Worksheet, r As Long, t As String, i As Long
    Dim cols As Variant, noms As Variant
    dossier = ThisWorkbook.Path & Application.PathSeparator & "export_powerbi"
    If Dir(dossier, vbDirectory) = "" Then MkDir dossier
    Application.Calculate
    Set s = Feuille("Simulation")
    ' Table de faits : une ligne par salarie (memes colonnes que powerbi/donnees/fait_campagne.csv)
    noms = Array("Matricule", "Sexe", "Departement", "Grade", "Anciennete", "Note", "CompaRatio", "Bande", _
                 "Exclu", "NbAnomalies", "SalaireBase", "NouvelleBase", "Augmentation", "PctFinal", "Bonus", _
                 "NetAvant", "NetApres", "GainNet", "CoutAnnuelAvant", "CoutAnnuelApres")
    cols = Array("A", "C", "D", "E", "Q", "G", "S", "T", "O", "P", "F", "X", "Y", "W", "AA", _
                 "AH", "AP", "AR", "AT", "AU")
    t = Join(noms, ";") & vbLf
    For r = PREMIERE To DERNIERE
        If s.Cells(r, "A").Value <> "" Then
            For i = 0 To UBound(cols)
                If i <= 3 Then
                    t = t & s.Range(cols(i) & r).Value
                Else
                    t = t & Num(s.Range(cols(i) & r).Value)
                End If
                t = t & IIf(i < UBound(cols), ";", vbLf)
            Next i
        End If
    Next r
    EcrireTexteUtf8 dossier & Application.PathSeparator & "fait_campagne.csv", t
    ' Dimension grade
    Set p = Feuille("Parametres")
    t = "Grade;Minimum;PointMedian;Maximum;BonusCible" & vbLf
    For r = 25 To 29
        t = t & p.Cells(r, "E").Value & ";" & Num(p.Cells(r, "F").Value) & ";" & Num(p.Cells(r, "G").Value) & ";" & _
            Num(p.Cells(r, "H").Value) & ";" & Num(p.Cells(r, "I").Value) & vbLf
    Next r
    EcrireTexteUtf8 dossier & Application.PathSeparator & "dim_grade.csv", t
    ' Parametres de la campagne
    noms = Array("BudgetAug", "PlafondAug", "BudgetBonus", "FacteurEntreprise", "SMIG")
    t = "Parametre;Valeur" & vbLf
    For i = 0 To UBound(noms)
        t = t & noms(i) & ";" & Num(ThisWorkbook.Names(noms(i)).RefersToRange.Value) & vbLf
    Next i
    EcrireTexteUtf8 dossier & Application.PathSeparator & "parametres.csv", t
    MsgBox "Export termine dans :" & vbLf & dossier, vbInformation
End Sub
