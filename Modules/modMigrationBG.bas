Attribute VB_Name = "modMigrationBG"
' ============================================================
' modMigrationBG.bas
' Script de migration ponctuel des formules referencant BG! suite a la
' refonte de la structure de l'onglet BG (voir Prompt_VBC_Refonte_Mapping_BG.md, S5).
'
' Perimetre : BS, ACTIF, PASSIF, CDR, SIG, CAF, BFR, TFT.
' Volontairement EXCLU : 'Synthese bilan' / 'Synthese SIG', dont les formules
' referencent deja BG!$S (SYNTH) selon la nouvelle structure - les y appliquer
' corromprait leurs references (S y "vaut" deja SYNTH, pas l'ancien BFR).
'
' Utilisation :
'   1. MigrateBGFormulas_DryRun  -> genere l'onglet "BG_Migration_Report"
'      (Onglet / Cellule / Ancienne formule / Nouvelle formule), AUCUNE
'      formule n'est modifiee.
'   2. Relire le rapport.
'   3. MigrateBGFormulas_Apply   -> reapplique la meme detection et ecrit
'      effectivement les nouvelles formules.
' ============================================================
Option Explicit

Private Function GetMigrationTargetSheets() As Variant
    GetMigrationTargetSheets = Array(SH_BS, "ACTIF", "PASSIF", "CDR", SH_SIG, "CAF", "BFR", "TFT")
End Function

' Table de substitution des lettres de colonne BG (ancienne -> nouvelle), cf. spec S5.1.
Private Function GetColumnMigrationMap() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbBinaryCompare
    d("I") = "J"
    d("O") = "N"
    d("Q") = "P"
    d("R") = "Q"
    d("S") = "R"
    Set GetColumnMigrationMap = d
End Function

Public Sub MigrateBGFormulas_DryRun()
    RunBGFormulaMigration applyChanges:=False
End Sub

Public Sub MigrateBGFormulas_Apply()
    RunBGFormulaMigration applyChanges:=True
End Sub

Private Sub RunBGFormulaMigration(ByVal applyChanges As Boolean)
    Dim colMap As Object
    Set colMap = GetColumnMigrationMap()

    Dim targetSheets As Variant
    targetSheets = GetMigrationTargetSheets()

    Dim report As Collection
    Set report = New Collection

    Dim s As Long
    For s = LBound(targetSheets) To UBound(targetSheets)
        Dim ws As Worksheet
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(targetSheets(s)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            ScanSheetForBGRefs ws, colMap, report, applyChanges
        End If
    Next s

    WriteMigrationReport report, applyChanges

    MsgBox IIf(applyChanges, "Migration appliquee.", "Analyse terminee (aucune formule modifiee).") & vbCrLf & _
           CStr(report.count) & " formule(s) concernee(s). Voir l'onglet 'BG_Migration_Report'.", vbInformation
End Sub

Private Sub ScanSheetForBGRefs(ByVal ws As Worksheet, ByVal colMap As Object, ByVal report As Collection, ByVal applyChanges As Boolean)
    Dim lastRow As Long, lastCol As Long
    lastRow = GetLastUsedRowSafe(ws)
    lastCol = GetLastUsedColSafe(ws)
    If lastRow < 1 Or lastCol < 1 Then Exit Sub

    Dim rng As Range
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))

    Dim formulaCells As Range
    On Error Resume Next
    Set formulaCells = rng.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If formulaCells Is Nothing Then Exit Sub

    Dim cell As Range
    For Each cell In formulaCells.Cells
        Dim oldF As String, newF As String
        oldF = cell.Formula
        If InStr(1, oldF, "BG!", vbBinaryCompare) > 0 Then
            newF = MigrateFormulaBGRefs(oldF, colMap)
            If newF <> oldF Then
                report.Add Array(ws.Name, cell.Address(False, False), oldF, newF)
                If applyChanges Then cell.Formula = newF
            End If
        End If
    Next cell
End Sub

' Remplace, en une seule passe (pas de substitutions en chaine), chaque reference
' BG! dont la colonne figure dans colMap, par sa nouvelle colonne.
Private Function MigrateFormulaBGRefs(ByVal f As String, ByVal colMap As Object) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = False
    re.Pattern = "BG!\$?[A-Za-z]+\$?\d*(?::\$?[A-Za-z]+\$?\d*)?"

    Dim mc As Object
    Set mc = re.Execute(f)
    If mc.count = 0 Then
        MigrateFormulaBGRefs = f
        Exit Function
    End If

    Dim outStr As String, lastPos As Long
    lastPos = 1
    Dim m As Object
    For Each m In mc
        outStr = outStr & Mid$(f, lastPos, m.FirstIndex + 1 - lastPos)
        outStr = outStr & MigrateOneBGSpan(m.Value, colMap)
        lastPos = m.FirstIndex + m.Length + 1
    Next m
    outStr = outStr & Mid$(f, lastPos)

    MigrateFormulaBGRefs = outStr
End Function

' span : une reference BG! isolee, ex. "BG!$I:$I", "BG!$I2", "BG!I2:I45".
' Toutes les lettres de colonne d'un meme span designent la MEME colonne
' (verifie sur le classeur reel) : on peut donc les substituer sans risque
' de collision, une lettre source a la fois, dans ce span isole uniquement.
Private Function MigrateOneBGSpan(ByVal span As String, ByVal colMap As Object) As String
    Dim afterBG As String
    afterBG = Mid$(span, 4)  ' retire "BG!"

    Dim p As Long
    p = 1
    If p <= Len(afterBG) And Mid$(afterBG, p, 1) = "$" Then p = p + 1
    Dim letterStart As Long
    letterStart = p
    Do While p <= Len(afterBG) And Mid$(afterBG, p, 1) Like "[A-Za-z]"
        p = p + 1
    Loop
    Dim srcLetter As String
    srcLetter = UCase$(Mid$(afterBG, letterStart, p - letterStart))

    If Len(srcLetter) <> 1 Then
        MigrateOneBGSpan = span   ' colonnes multi-lettres (AA...) : hors perimetre de cette migration
        Exit Function
    End If
    If Not colMap.Exists(srcLetter) Then
        MigrateOneBGSpan = span
        Exit Function
    End If

    Dim tgtLetter As String
    tgtLetter = CStr(colMap(srcLetter))

    Dim rebuilt As String, i As Long, ch As String
    For i = 1 To Len(afterBG)
        ch = Mid$(afterBG, i, 1)
        If UCase$(ch) = srcLetter Then
            rebuilt = rebuilt & tgtLetter
        Else
            rebuilt = rebuilt & ch
        End If
    Next i

    MigrateOneBGSpan = "BG!" & rebuilt
End Function

Private Sub WriteMigrationReport(ByVal report As Collection, ByVal applied As Boolean)
    Application.DisplayAlerts = False
    modDA_BG.DeleteSheetIfExists ThisWorkbook, "BG_Migration_Report"
    Application.DisplayAlerts = True

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
    ws.Name = "BG_Migration_Report"
    ws.Range("A1:E1").Value = Array("Onglet", "Cellule", "Ancienne formule", "Nouvelle formule", "Statut")
    ws.rows(1).Font.Bold = True

    Dim r As Long, item As Variant
    r = 1
    For Each item In report
        r = r + 1
        ws.Cells(r, 1).Value = item(0)
        ws.Cells(r, 2).Value = item(1)
        ws.Cells(r, 3).Value = "'" & item(2)
        ws.Cells(r, 4).Value = "'" & item(3)
        ws.Cells(r, 5).Value = IIf(applied, "Appliquee", "A valider")
    Next item

    ws.Columns("A:E").AutoFit
    ws.Visible = xlSheetVisible
    ws.Activate
End Sub
