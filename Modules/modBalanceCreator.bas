Attribute VB_Name = "modBalanceCreator"
' ============================================================
' modBalanceCreator.bas
' Module unique de creation et normalisation de balances
' Fusionne : BalanceMapping + BGCompil + BGtoBG + FecBG + TransfoBG
' Remplace ces 5 modules - supprimer les .bas originals du projet
' ============================================================
Option Explicit

' ============================================================
' 1. DETECTION FORMAT BALANCE
' ============================================================

Public Function DetectBalanceFormat(ByVal ws As Worksheet) As eBalanceFormat
    Dim fmt As eBalanceFormat
    Dim bHdr As Boolean
    Dim accCol As Long, lblCol As Long, sldCol As Long, dbtCol As Long, crdCol As Long
    Dim lRow As Long, lCol As Long
    DetectColumns_ByRef ws, fmt, bHdr, accCol, lblCol, sldCol, dbtCol, crdCol, lRow, lCol
    DetectBalanceFormat = fmt
End Function

Public Function DetectBalanceFormat_FromPath(ByVal filePath As String) As eBalanceFormat
    Dim wb As Workbook
    Dim ws As Worksheet

    On Error GoTo EH

    Set wb = OpenWorkbookQuiet(filePath)
    Set ws = GetFirstNonEmptySheet(wb)
    If ws Is Nothing Then GoTo CleanExit

    DetectBalanceFormat_FromPath = DetectBalanceFormat(ws)

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function
EH:
    DetectBalanceFormat_FromPath = bfUnknown
    Resume CleanExit
End Function


' ============================================================
' 2. CHARGEMENT BALANCE DEPUIS FICHIER
' ============================================================

Public Function LoadBalanceArray_FromExcelPath(ByVal path As String) As Variant
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim arr As Variant

    On Error GoTo EH

    Set wb = OpenWorkbookQuiet(path)
    Set ws = GetFirstNonEmptySheet(wb)

    If ws Is Nothing Then GoTo CleanExit

    arr = TransformSheetToBalanceArray(ws)

    If IsEmpty(arr) Or Not IsArray(arr) Then
        LoadBalanceArray_FromExcelPath = Empty
    Else
        LoadBalanceArray_FromExcelPath = Normalize3Cols(arr)
    End If

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function
EH:
    LoadBalanceArray_FromExcelPath = Empty
    Resume CleanExit
End Function

Public Function BalanceExcel_ToBalanceArray_FromPath(ByVal filePath As String, Optional ByRef outInfo As String) As Variant
    Dim arr As Variant
    ' NOTE: fmt est de type eBalanceFormat (Enum global) pour eviter "Type defini par l'utilisateur non defini"
    Dim fmt As eBalanceFormat

    fmt = DetectBalanceFormat_FromPath(filePath)
    arr = LoadBalanceArray_FromExcelPath(filePath)

    If IsEmpty(arr) Or Not IsArray(arr) Then
        outInfo = "Format non reconnu: colonnes compte/libelle/solde introuvables"
        BalanceExcel_ToBalanceArray_FromPath = Empty
        Exit Function
    End If

    Select Case fmt
        Case bf3ColsSolde
            outInfo = "CAS A: 3 colonnes (solde direct) - aucun recalcul debit/credit"
        Case bf4ColsDebitCredit
            outInfo = "CAS B: 4 colonnes debit/credit - solde calcule"
        Case bfHeuristicMapped
            outInfo = "CAS C: mapping heuristique applique"
        Case Else
            outInfo = "Format detecte partiellement"
    End Select

    BalanceExcel_ToBalanceArray_FromPath = arr
End Function

Public Function ExcelBalance_ToBalanceArray_FromPath(ByVal pathXls As String) As Variant
    ExcelBalance_ToBalanceArray_FromPath = BalanceExcel_ToBalanceArray_FromPath(pathXls)
End Function

' MODIF: outInfo (optionnel) = diagnostic ou cause d'echec explicite.
' MODIF: outStats (optionnel) = Array(encodage, delimiteur, lignes lues hors en-tete, lignes exploitees,
'        total debit, total credit, comptes distincts CompteNum, comptes produits) - utilise par Test_ImportFEC_LF.
Public Function FEC_ToBalanceArray_FromPath(ByVal pathTxt As String, Optional ByRef outInfo As String, Optional ByRef outStats As Variant) As Variant
    Const PROC As String = "FEC_ToBalanceArray_FromPath"                       ' MODIF: nom pour les traces.
    Dim lines As Variant                                                       ' MODIF: lignes lues par modImportUnified.ReadTextFileLines.
    Dim encoding As String                                                     ' MODIF: encodage detecte.
    Dim hdrIdx As Long                                                         ' MODIF: index de la ligne d'en-tete.
    Dim li As Long                                                             ' MODIF: index de ligne courante.
    Dim linesRead As Long                                                      ' MODIF: lignes non vides lues hors en-tete.
    Dim linesUsed As Long                                                      ' MODIF: lignes avec un compte exploitable.
    Dim totalDebit As Double                                                   ' MODIF: controle Total Debit.
    Dim totalCredit As Double                                                  ' MODIF: controle Total Credit.
    Dim dbt As Double                                                          ' MODIF: debit de la ligne.
    Dim crd As Double                                                          ' MODIF: credit de la ligne.
    Dim dictRawAcc As Object                                                   ' MODIF: comptes CompteNum distincts (controle).
    Dim rawAccCount As Long                                                    ' MODIF: nb comptes distincts (outStats).
    Dim outCount As Long                                                       ' MODIF: nb comptes produits (outStats).
    Dim succeeded As Boolean                                                   ' MODIF: balance produite.
    Dim lineText As String
    Dim delim As String
    Dim headers() As String
    Dim idxCompte As Long
    Dim idxLib As Long
    Dim idxDebit As Long
    Dim idxCredit As Long
    Dim idxCompAuxNum As Long           ' index de CompAuxNum (-1 si absent)
    Dim dict As Object
    Dim dict401aux As Object            ' soldes cumules par auxiliaire 401 (option A ou B)
    Dim dict411aux As Object            ' soldes cumules par auxiliaire 411
    Dim parts() As String
    Dim acc As String
    Dim lib As String
    Dim solde As Double
    Dim rec As Variant
    Dim keys As Variant
    Dim outArr() As Variant
    Dim i As Long
    Dim outRow As Long
    Dim maxIdx As Long
    Dim compAux As String               ' valeur brute de CompAuxNum
    Dim auxKey As String                ' cle de regroupement du tiers

    On Error GoTo EH

    outInfo = vbNullString                                                     ' MODIF
    If Len(Trim$(pathTxt)) = 0 Then
        outInfo = "Chemin FEC vide"                                            ' MODIF: cause explicite.
        GoTo CleanExit                                                         ' MODIF: passe par CleanExit pour renseigner outStats.
    End If
    modKETrace.LogKE "START | path=" & pathTxt, PROC                           ' MODIF: trace.

    lines = modImportUnified.ReadTextFileLines(pathTxt, encoding)              ' MODIF: lecture binaire (LF/CRLF/CR, BOM, UTF-8/ANSI) au lieu de Line Input.
    hdrIdx = modImportUnified.ImportUnified_FirstNonEmptyLineIndex(lines)      ' MODIF: premiere ligne non vide = en-tete.
    If hdrIdx < 0 Then                                                         ' MODIF
        outInfo = "Fichier FEC illisible ou vide"                              ' MODIF: cause explicite.
        GoTo CleanExit                                                         ' MODIF
    End If                                                                     ' MODIF
    lineText = CStr(lines(hdrIdx))                                             ' MODIF: remplace Line Input d'en-tete.

    If Not modImportUnified.ImportUnified_HeaderLineIsSane(lineText, PROC) Then ' MODIF: garde-fou (en-tete > 2000 car. ou CR/LF residuels).
        outInfo = "Fins de ligne non decoupees"                                ' MODIF: cause explicite.
        GoTo CleanExit                                                         ' MODIF
    End If                                                                     ' MODIF

    delim = DetectDelimiter2(lineText)
    If Len(delim) = 0 Then
        outInfo = "Delimiteur non detecte"                                     ' MODIF: cause explicite.
        GoTo CleanExit
    End If
    modKETrace.LogKE "encodage=" & encoding & " | delim=" & modImportUnified.ImportUnified_DelimiterLabel(delim) & _
                     " | lignes fichier=" & CStr(UBound(lines) + 1), PROC      ' MODIF: trace encodage / delimiteur.

    headers = Split(lineText, delim)
    headers(LBound(headers)) = StripUtf8Bom(headers(LBound(headers)))
    FindFecColumns headers, idxCompte, idxLib, idxDebit, idxCredit
    If idxCompte < 0 Or idxLib < 0 Or idxDebit < 0 Or idxCredit < 0 Then
        outInfo = "En-tete FEC non reconnu (CompteNum / CompteLib / Debit / Credit)" ' MODIF: cause explicite.
        GoTo CleanExit
    End If
    FindFecAuxColumns headers, idxCompAuxNum        ' detection de CompAuxNum (option B)

    maxIdx = idxCompte
    If idxLib > maxIdx Then maxIdx = idxLib
    If idxDebit > maxIdx Then maxIdx = idxDebit
    If idxCredit > maxIdx Then maxIdx = idxCredit
    If idxCompAuxNum >= 0 And idxCompAuxNum > maxIdx Then maxIdx = idxCompAuxNum

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare
    Set dict401aux = CreateObject("Scripting.Dictionary")
    dict401aux.CompareMode = vbBinaryCompare
    Set dict411aux = CreateObject("Scripting.Dictionary")
    dict411aux.CompareMode = vbBinaryCompare
    Set dictRawAcc = CreateObject("Scripting.Dictionary")                      ' MODIF: controle des comptes distincts.
    dictRawAcc.CompareMode = vbBinaryCompare                                   ' MODIF

    For li = hdrIdx + 1 To UBound(lines)                                       ' MODIF: boucle sur le tableau (remplace Do While Not EOF).
        lineText = CStr(lines(li))                                             ' MODIF: remplace Line Input.
        If Len(Trim$(lineText)) = 0 Then GoTo NextLine
        linesRead = linesRead + 1                                              ' MODIF: controle lignes lues.

        parts = Split(lineText, delim)
        If UBound(parts) < maxIdx Then GoTo NextLine

        acc = KeepDigits3(GetField(parts, idxCompte))
        If Len(acc) = 0 Then GoTo NextLine

        lib = SanitizeLabel3(GetField(parts, idxLib))
        dbt = ParseDoubleFR3(GetField(parts, idxDebit))                        ' MODIF: debit isole pour le controle (meme parsing qu'avant).
        crd = ParseDoubleFR3(GetField(parts, idxCredit))                       ' MODIF: credit isole pour le controle (meme parsing qu'avant).
        solde = dbt - crd                                                      ' MODIF: calcul identique a l'existant (Debit - Credit).
        linesUsed = linesUsed + 1                                              ' MODIF
        totalDebit = totalDebit + dbt                                          ' MODIF
        totalCredit = totalCredit + crd                                        ' MODIF
        If Not dictRawAcc.Exists(acc) Then dictRawAcc.Add acc, True            ' MODIF

        ' Comptes 401/411 : routage vers les dicts auxiliaires pour classification par tiers.
        ' Option A : CompteNum contient deja l'auxiliaire (ex. "401001234", Len > 3).
        ' Option B : CompteNum est la racine ("401") et CompAuxNum identifie le tiers.
        ' Les deux options peuvent coexister dans le meme FEC.
        If Left$(acc, 3) = "401" Or Left$(acc, 3) = "411" Then
            If Len(acc) > 3 Then
                auxKey = acc                            ' Option A
            ElseIf idxCompAuxNum >= 0 Then
                compAux = Trim$(GetField(parts, idxCompAuxNum))
                If Len(compAux) > 0 Then
                    auxKey = acc & "||" & compAux       ' Option B : cle composite
                Else
                    auxKey = acc                        ' CompAuxNum vide : cle = racine
                End If
            Else
                auxKey = acc                            ' Pas de colonne CompAuxNum
            End If
            If Left$(acc, 3) = "401" Then
                Fec_Accumulate dict401aux, auxKey, lib, solde
            Else
                Fec_Accumulate dict411aux, auxKey, lib, solde
            End If
            GoTo NextLine
        End If

        Fec_Accumulate dict, acc, lib, solde
NextLine:
    Next li                                                                    ' MODIF: fin de boucle sur le tableau.

    ' Classification des auxiliaires en quatre comptes synthetiques, ajout dans dict
    Aux_Classify401_411ToDict dict401aux, dict411aux, dict

    If dict.Count = 0 Then
        outInfo = "0 ecriture exploitable (" & CStr(linesRead) & " ligne(s) lue(s))" ' MODIF: cause explicite.
        GoTo CleanExit
    End If

    keys = dict.keys
    SortStringArray3 keys

    ReDim outArr(1 To dict.Count, 1 To 3)
    For i = LBound(keys) To UBound(keys)
        outRow = (i - LBound(keys)) + 1
        rec = dict(keys(i))
        outArr(outRow, 1) = CStr(keys(i))
        outArr(outRow, 2) = CStr(rec(0))
        outArr(outRow, 3) = CDbl(rec(1))
    Next i

    FEC_ToBalanceArray_FromPath = outArr
    succeeded = True                                                           ' MODIF
    outInfo = CStr(linesUsed) & " ecritures, " & CStr(dict.Count) & " comptes, encodage " & encoding & _
              ", delimiteur " & modImportUnified.ImportUnified_DelimiterLabel(delim)   ' MODIF: diagnostic succes.
    modKETrace.LogKE "OK | lignes lues=" & CStr(linesRead) & " | exploitees=" & CStr(linesUsed) & _
                     " | debit=" & Format$(totalDebit, "0.00") & " | credit=" & Format$(totalCredit, "0.00") & _
                     " | comptes FEC=" & CStr(dictRawAcc.Count) & " | comptes produits=" & CStr(dict.Count), PROC ' MODIF: trace.

CleanExit:
    On Error Resume Next                                                       ' MODIF: plus de fichier ouvert (lecture en une fois).
    If Not dictRawAcc Is Nothing Then rawAccCount = dictRawAcc.Count           ' MODIF
    If Not dict Is Nothing Then outCount = dict.Count                          ' MODIF
    outStats = Array(encoding, modImportUnified.ImportUnified_DelimiterLabel(delim), linesRead, linesUsed, _
                     totalDebit, totalCredit, rawAccCount, outCount)           ' MODIF: statistiques, meme en cas d'echec.
    If Not succeeded Then modKETrace.LogKE "ECHEC | " & outInfo, PROC          ' MODIF: trace de la cause.
    On Error GoTo 0
    Exit Function

EH:
    modKETrace.LogKE "ERROR " & Err.Number & " : " & Err.Description, PROC      ' MODIF: trace.
    outInfo = "Erreur lecture FEC : " & Err.Description                        ' MODIF: cause explicite.
    FEC_ToBalanceArray_FromPath = Empty
    Resume CleanExit
End Function

Public Function FEC_ToBalanceArray_FromExcelPath(ByVal pathXls As String, Optional ByRef outInfo As String) As Variant
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim dict As Object
    Dim parsedRows As Long
    Dim parsedSheets As Long
    Dim keys As Variant
    Dim rec As Variant
    Dim outArr() As Variant
    Dim i As Long
    Dim outRow As Long
    Dim sheetRows As Long

    On Error GoTo EH

    If Len(Trim$(pathXls)) = 0 Then
        outInfo = "Chemin FEC Excel vide."                         ' MODIF: message clair si chemin absent.
        Exit Function
    End If

    Set wb = OpenWorkbookQuiet(pathXls) ' MODIF: ouverture Excel conservee pour les FEC .xlsx.

    Dim dict401aux As Object            ' auxiliaires 401 cumules sur toutes les feuilles
    Dim dict411aux As Object            ' auxiliaires 411 cumules sur toutes les feuilles

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare
    Set dict401aux = CreateObject("Scripting.Dictionary")
    dict401aux.CompareMode = vbBinaryCompare
    Set dict411aux = CreateObject("Scripting.Dictionary")
    dict411aux.CompareMode = vbBinaryCompare

    For Each ws In wb.Worksheets
        sheetRows = 0
        If Fec_ReadWorksheetToDict(ws, dict, sheetRows, dict401aux, dict411aux) Then
            parsedRows = parsedRows + sheetRows
            parsedSheets = parsedSheets + 1
        End If
    Next ws

    ' Classification des auxiliaires 401/411 en quatre comptes synthetiques
    Aux_Classify401_411ToDict dict401aux, dict411aux, dict

    If dict.Count = 0 Then
        outInfo = "FEC Excel non detecte : en-tetes CompteNum/CompteLib/Debit/Credit introuvables ou aucune ligne exploitable." ' MODIF: message clair si .xlsx non FEC.
        GoTo CleanExit
    End If

    keys = dict.keys
    SortStringArray3 keys

    ReDim outArr(1 To dict.Count, 1 To 3)
    For i = LBound(keys) To UBound(keys)
        outRow = (i - LBound(keys)) + 1
        rec = dict(keys(i))
        outArr(outRow, 1) = CStr(keys(i))
        outArr(outRow, 2) = CStr(rec(0))
        outArr(outRow, 3) = CDbl(rec(1))
    Next i

    outInfo = "FEC Excel detecte : " & CStr(parsedRows) & " lignes, " & CStr(dict.Count) & " comptes, " & CStr(parsedSheets) & " feuille(s)" ' MODIF: diagnostic import FEC Excel.
    FEC_ToBalanceArray_FromExcelPath = outArr

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function
EH:
    FEC_ToBalanceArray_FromExcelPath = Empty
    outInfo = "Erreur lecture FEC Excel : " & Err.Description        ' MODIF: message clair si ouverture/lecture impossible.
    Resume CleanExit
End Function

Private Function Fec_ReadWorksheetToDict(ByVal ws As Worksheet, ByVal dict As Object, ByRef parsedRows As Long, _
    Optional ByVal dict401aux As Object, Optional ByVal dict411aux As Object) As Boolean
    Dim lastRow As Long
    Dim lastCol As Long
    Dim headerRow As Long
    Dim idxCompte As Long
    Dim idxLib As Long
    Dim idxDebit As Long
    Dim idxCredit As Long
    Dim idxCompAuxNum As Long           ' index 0-base de CompAuxNum (-1 si absent)
    Dim maxIdx As Long
    Dim delim As String
    Dim r As Long
    Dim c As Long
    Dim parts() As String
    Dim hdrParts() As String            ' en-tetes delimitees pour detection CompAuxNum
    Dim acc As String
    Dim lib As String
    Dim solde As Double
    Dim compAux As String
    Dim auxKey As String
    Dim useAux As Boolean               ' True si les dicts auxiliaires sont fournis

    On Error GoTo EH
    If ws Is Nothing Then Exit Function

    useAux = (Not dict401aux Is Nothing) And (Not dict411aux Is Nothing)

    lastRow = Fec_LastUsedRow(ws)
    lastCol = Fec_LastUsedCol(ws)
    If lastRow < 2 Or lastCol < 1 Then Exit Function

    If lastCol = 1 Then
        headerRow = Fec_FindDelimitedHeaderRow(ws, lastRow, delim, idxCompte, idxLib, idxDebit, idxCredit)
        If headerRow = 0 Then Exit Function

        ' Detection de CompAuxNum dans les en-tetes delimitees (option B)
        hdrParts = Split(CStr(ws.Cells(headerRow, 1).Value2), delim)
        FindFecAuxColumns hdrParts, idxCompAuxNum

        maxIdx = idxCompte
        If idxLib > maxIdx Then maxIdx = idxLib
        If idxDebit > maxIdx Then maxIdx = idxDebit
        If idxCredit > maxIdx Then maxIdx = idxCredit
        If idxCompAuxNum >= 0 And idxCompAuxNum > maxIdx Then maxIdx = idxCompAuxNum

        For r = headerRow + 1 To lastRow
            If Len(Trim$(CStr(ws.Cells(r, 1).Value2))) = 0 Then GoTo NextR_OneCol
            parts = Split(CStr(ws.Cells(r, 1).Value2), delim)
            If UBound(parts) < maxIdx Then GoTo NextR_OneCol

            acc = KeepDigits3(GetField(parts, idxCompte))
            If Len(acc) = 0 Then GoTo NextR_OneCol

            lib = SanitizeLabel3(GetField(parts, idxLib))
            solde = ParseDoubleFR3(GetField(parts, idxDebit)) - ParseDoubleFR3(GetField(parts, idxCredit))
            parsedRows = parsedRows + 1

            ' Routage 401/411 vers dicts auxiliaires
            If useAux And (Left$(acc, 3) = "401" Or Left$(acc, 3) = "411") Then
                If Len(acc) > 3 Then
                    auxKey = acc
                ElseIf idxCompAuxNum >= 0 Then
                    compAux = Trim$(GetField(parts, idxCompAuxNum))
                    If Len(compAux) > 0 Then auxKey = acc & "||" & compAux Else auxKey = acc
                Else
                    auxKey = acc
                End If
                If Left$(acc, 3) = "401" Then
                    Fec_Accumulate dict401aux, auxKey, lib, solde
                Else
                    Fec_Accumulate dict411aux, auxKey, lib, solde
                End If
                GoTo NextR_OneCol
            End If

            Fec_Accumulate dict, acc, lib, solde
NextR_OneCol:
        Next r
    Else
        headerRow = Fec_FindHeaderRow(ws, lastRow, lastCol, idxCompte, idxLib, idxDebit, idxCredit)
        If headerRow = 0 Then Exit Function

        ' Detection de CompAuxNum dans les en-tetes cellule par cellule (option B)
        idxCompAuxNum = -1
        For c = 1 To lastCol
            If NormalizeHeader3(CStr(ws.Cells(headerRow, c).Value2)) = "compauxnum" Then
                idxCompAuxNum = c - 1   ' 0-base pour coherence avec les autres idx
                Exit For
            End If
        Next c

        For r = headerRow + 1 To lastRow
            acc = KeepDigits3(CStr(ws.Cells(r, idxCompte + 1).Value2))
            If Len(acc) = 0 Then GoTo NextR_Normal

            lib = SanitizeLabel3(CStr(ws.Cells(r, idxLib + 1).Value2))
            solde = ParseDoubleFR3(ws.Cells(r, idxDebit + 1).Value2) - ParseDoubleFR3(ws.Cells(r, idxCredit + 1).Value2)
            parsedRows = parsedRows + 1

            ' Routage 401/411 vers dicts auxiliaires
            If useAux And (Left$(acc, 3) = "401" Or Left$(acc, 3) = "411") Then
                If Len(acc) > 3 Then
                    auxKey = acc
                ElseIf idxCompAuxNum >= 0 Then
                    compAux = Trim$(CStr(ws.Cells(r, idxCompAuxNum + 1).Value2))
                    If Len(compAux) > 0 Then auxKey = acc & "||" & compAux Else auxKey = acc
                Else
                    auxKey = acc
                End If
                If Left$(acc, 3) = "401" Then
                    Fec_Accumulate dict401aux, auxKey, lib, solde
                Else
                    Fec_Accumulate dict411aux, auxKey, lib, solde
                End If
                GoTo NextR_Normal
            End If

            Fec_Accumulate dict, acc, lib, solde
NextR_Normal:
        Next r
    End If

    Fec_ReadWorksheetToDict = (parsedRows > 0)
    Exit Function
EH:
    Fec_ReadWorksheetToDict = False
End Function

Private Function Fec_FindHeaderRow(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long, ByRef idxCompte As Long, ByRef idxLib As Long, ByRef idxDebit As Long, ByRef idxCredit As Long) As Long
    Dim r As Long
    Dim c As Long
    Dim headers() As String
    Dim scanLastRow As Long

    scanLastRow = WorksheetFunction.Min(lastRow, 50)                       ' MODIF: cherche les en-tetes FEC dans les 50 premieres lignes utiles.
    For r = 1 To scanLastRow
        ReDim headers(0 To lastCol - 1)
        For c = 1 To lastCol
            headers(c - 1) = CStr(ws.Cells(r, c).Value2)
        Next c
        headers(LBound(headers)) = StripUtf8Bom(headers(LBound(headers)))

        FindFecColumns headers, idxCompte, idxLib, idxDebit, idxCredit
        If idxCompte >= 0 And idxLib >= 0 And idxDebit >= 0 And idxCredit >= 0 And Fec_HeaderHasFecSignature(headers) Then ' MODIF: evite de confondre une balance Debit/Credit avec un FEC Excel.
            Fec_FindHeaderRow = r
            Exit Function
        End If
    Next r
End Function

Private Function Fec_FindDelimitedHeaderRow(ByVal ws As Worksheet, ByVal lastRow As Long, ByRef delim As String, ByRef idxCompte As Long, ByRef idxLib As Long, ByRef idxDebit As Long, ByRef idxCredit As Long) As Long
    Dim r As Long
    Dim headerLine As String
    Dim headers() As String
    Dim tryDelim As String
    Dim scanLastRow As Long

    scanLastRow = WorksheetFunction.Min(lastRow, 50)                       ' MODIF: cherche les en-tetes FEC mono-colonne dans les 50 premieres lignes.
    For r = 1 To scanLastRow
        headerLine = StripUtf8Bom(CStr(ws.Cells(r, 1).Value2))
        If Len(Trim$(headerLine)) = 0 Then GoTo NextR

        tryDelim = DetectDelimiter2(headerLine)
        If Len(tryDelim) = 0 Then GoTo NextR

        headers = Split(headerLine, tryDelim)
        headers(LBound(headers)) = StripUtf8Bom(headers(LBound(headers)))
        FindFecColumns headers, idxCompte, idxLib, idxDebit, idxCredit
        If idxCompte >= 0 And idxLib >= 0 And idxDebit >= 0 And idxCredit >= 0 And Fec_HeaderHasFecSignature(headers) Then ' MODIF: evite de confondre une balance Debit/Credit mono-colonne avec un FEC.
            delim = tryDelim
            Fec_FindDelimitedHeaderRow = r
            Exit Function
        End If
NextR:
    Next r
End Function
Private Function Fec_HeaderHasFecSignature(ByRef headers() As String) As Boolean
    Dim i As Long
    Dim h As String
    Dim score As Long

    For i = LBound(headers) To UBound(headers)
        h = NormalizeHeader3(headers(i))
        Select Case h
            Case "journalcode", "journallib", "ecriturenum", "ecrituredate", _
                 "compauxnum", "compauxlib", "pieceref", "piecedate", _
                 "ecriturelib", "validdate", "montantdevise", "idevise", _
                 "datelet", "lettrage", "etablissementcode"
                score = score + 1
        End Select
        If score >= 2 Then                                                 ' MODIF: signature structurelle FEC minimale, au-dela de Compte/Debit/Credit.
            Fec_HeaderHasFecSignature = True
            Exit Function
        End If
    Next i
End Function
Public Function ImporterFECtoBG(Optional ByRef outSelectedPath As String, Optional ByVal pathTxt As String = vbNullString) As Variant
    Dim vPath As Variant
    Dim filePath As String
    Dim arr As Variant

    On Error GoTo EH

    filePath = Trim$(pathTxt)
    If Len(filePath) = 0 Then
        vPath = Application.GetOpenFilename("Fichiers texte (*.txt;*.csv;*.dat),*.txt;*.csv;*.dat", , "Selectionner le fichier FEC")
        If VarType(vPath) = vbBoolean Then
            ImporterFECtoBG = Empty
            GoTo CleanExit
        End If
        filePath = Trim$(CStr(vPath))
    End If

    If Len(filePath) = 0 Then
        ImporterFECtoBG = Empty
        GoTo CleanExit
    End If

    outSelectedPath = filePath

    arr = FEC_ToBalanceArray_FromPath(filePath)
    If Not FecBG_ArrayHasRows(arr) Then
        Err.Raise vbObjectError + 2301, "modBalanceCreator.ImporterFECtoBG", "Aucune donnee exploitable detectee dans le FEC."
    End If

    ImporterFECtoBG = arr
    GoTo CleanExit

EH:
    Debug.Print "ImporterFECtoBG error " & Err.Number & " : " & Err.Description
    Err.Raise Err.Number, "modBalanceCreator.ImporterFECtoBG", Err.Description
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Public Function Balance_LoadFromExcelPath(ByVal path As String) As Variant
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim dataStartRow As Long
    Dim colAccount As Long
    Dim colLabel As Long
    Dim colSolde As Long
    Dim colDebit As Long
    Dim colCredit As Long
    Dim arrData As Variant
    Dim i As Long
    Dim rawAcc As String
    Dim key As String
    Dim lib As String
    Dim amount As Double
    Dim dict As Object
    Dim rec As Variant
    Dim keys As Variant
    Dim outArr() As Variant

    On Error GoTo EH

    Set wb = OpenWorkbookQuiet(path)
    Set ws = GetFirstNonEmptySheet(wb)
    If ws Is Nothing Then GoTo CleanExit

    lastRow = GetLastUsedRow(ws)
    lastCol = GetLastUsedCol(ws)
    If lastRow = 0 Or lastCol = 0 Then GoTo CleanExit

    DetectBalanceColumns ws, lastCol, dataStartRow, colAccount, colLabel, colSolde, colDebit, colCredit
    If colAccount = 0 Then colAccount = 1
    If colLabel = 0 Then colLabel = 2
    If colAccount > lastCol Then colAccount = 1
    If colLabel > lastCol Then colLabel = IIf(lastCol >= 2, 2, 1)
    If colSolde > lastCol Then colSolde = 0
    If colDebit > lastCol Then colDebit = 0
    If colCredit > lastCol Then colCredit = 0

    If lastRow < dataStartRow Then GoTo CleanExit

    arrData = ws.Range(ws.Cells(dataStartRow, 1), ws.Cells(lastRow, lastCol)).Value2
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare

    For i = 1 To UBound(arrData, 1)
        rawAcc = CStr(Nz2(arrData(i, colAccount), ""))
        key = modUtils.KeepDigits(rawAcc)
        If Len(key) = 0 Then GoTo NextI

        lib = SanitizeLabel2(CStr(Nz2(arrData(i, colLabel), "")))

        If colSolde > 0 Then
            amount = ParseDoubleFR2(arrData(i, colSolde))
        ElseIf colDebit > 0 And colCredit > 0 Then
            amount = ParseDoubleFR2(arrData(i, colDebit)) - ParseDoubleFR2(arrData(i, colCredit))
        ElseIf lastCol >= 3 Then
            amount = ParseDoubleFR2(arrData(i, 3))
        Else
            amount = 0#
        End If

        If dict.Exists(key) Then
            rec = dict(key)
            If Len(CStr(rec(0))) = 0 And Len(lib) > 0 Then rec(0) = lib
            rec(1) = CDbl(rec(1)) + amount
            dict(key) = rec
        Else
            dict.Add key, Array(lib, amount)
        End If
NextI:
    Next i

    If dict.Count = 0 Then GoTo CleanExit

    keys = dict.keys
    ReDim outArr(1 To dict.Count, 1 To 3)
    For i = 0 To dict.Count - 1
        rec = dict(keys(i))
        outArr(i + 1, 1) = CStr(keys(i))
        outArr(i + 1, 2) = CStr(rec(0))
        outArr(i + 1, 3) = CDbl(rec(1))
    Next i

    Balance_LoadFromExcelPath = outArr

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function

EH:
    Balance_LoadFromExcelPath = Empty
    Resume CleanExit
End Function

Public Function Balance_LoadFromFecPath(ByVal pathTxt As String) As Variant
    Balance_LoadFromFecPath = FEC_ToBalanceArray_FromPath(pathTxt)
End Function


' ============================================================
' 3. TRANSFORMATION ET NORMALISATION
' ============================================================

Public Function TransformerBG_Array(ByVal arrIn As Variant) As Variant
    Dim n As Long
    Dim i As Long
    Dim outArr() As Variant
    Dim maxLen As Long
    Dim accDigits As String
    Dim lib As String
    Dim vN As Double
    Dim vN1 As Double

    On Error GoTo EH

    If IsEmpty(arrIn) Or Not IsArray(arrIn) Then
        TransformerBG_Array = Empty
        GoTo CleanExit
    End If

    n = UBound(arrIn, 1)
    If n <= 0 Then
        TransformerBG_Array = Empty
        GoTo CleanExit
    End If

    ReDim outArr(1 To n, 1 To 4)

    For i = 1 To n
        accDigits = modUtils.KeepDigits(CStr(NzAny(arrIn(i, 1), "")))
        If Len(accDigits) = 0 Then GoTo NextI
        If Len(accDigits) > maxLen Then maxLen = Len(accDigits)

        lib = SanitizeLabel_FR(CStr(NzAny(arrIn(i, 2), "")))
        vN = Round2(ParseDoubleFR_Safe(NzAny(arrIn(i, 3), 0#)))
        vN1 = Round2(ParseDoubleFR_Safe(NzAny(arrIn(i, 4), 0#)))

        outArr(i, 1) = accDigits
        outArr(i, 2) = lib
        outArr(i, 3) = vN
        outArr(i, 4) = vN1
NextI:
    Next i

    If maxLen < 1 Then maxLen = 1

    For i = 1 To n
        If Len(CStr(NzAny(outArr(i, 1), ""))) > 0 Then
            outArr(i, 1) = PadRightZeros(CStr(outArr(i, 1)), maxLen)
            outArr(i, 1) = AccountToNumberIfDigits(CStr(outArr(i, 1)))
        End If
    Next i

    TransformerBG_Array = RemoveEmptyAccountRows(outArr)
    GoTo CleanExit
EH:
    Debug.Print "TransformerBG_Array error " & Err.Number & " : " & Err.Description
    TransformerBG_Array = Empty
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Public Sub TransformerBG(ByRef arrBalance As Variant, Optional ByVal wsTarget As Worksheet)
    Dim arrOut As Variant
    Dim n As Long

    arrOut = TransformerBG_Array(arrBalance)
    If IsEmpty(arrOut) Or Not IsArray(arrOut) Then Exit Sub

    arrBalance = arrOut

    If Not wsTarget Is Nothing Then
        n = UBound(arrOut, 1)
        wsTarget.Range("A1:D1").value = Array("Compte", "Libelle", "Solde N", "Solde N-1")
        wsTarget.Columns("A").NumberFormat = "@"
        wsTarget.Range("A2").Resize(n, 4).value = arrOut
        wsTarget.Range("C2:D" & n + 1).NumberFormat = "0.00"
    End If
End Sub

Public Function NormalizeTo4Cols(ByVal arrBalance As Variant, ByVal mode As String, Optional ByVal fillN1WithZero As Boolean = True) As Variant
    Dim n As Long
    Dim m As Long
    Dim i As Long
    Dim outArr() As Variant
    Dim useMode As String

    On Error GoTo EH

    If IsEmpty(arrBalance) Or Not IsArray(arrBalance) Then
        NormalizeTo4Cols = Empty
        GoTo CleanExit
    End If

    n = UBound(arrBalance, 1)
    m = UBound(arrBalance, 2)

    If n <= 0 Then
        NormalizeTo4Cols = Empty
        GoTo CleanExit
    End If

    useMode = UCase$(Trim$(mode))
    ReDim outArr(1 To n, 1 To 4)

    For i = 1 To n
        outArr(i, 1) = NzAny(arrBalance(i, 1), vbNullString)
        If m >= 2 Then outArr(i, 2) = NzAny(arrBalance(i, 2), vbNullString)

        If m >= 4 And (useMode = "DIRECT" Or useMode = "AUTO") Then
            outArr(i, 3) = NzAny(arrBalance(i, 3), 0#)
            outArr(i, 4) = NzAny(arrBalance(i, 4), 0#)
        ElseIf useMode = "N-1" Or useMode = "N1" Then
            outArr(i, 3) = 0#
            If m >= 3 Then
                outArr(i, 4) = NzAny(arrBalance(i, 3), 0#)
            Else
                outArr(i, 4) = 0#
            End If
        Else
            If m >= 3 Then
                outArr(i, 3) = NzAny(arrBalance(i, 3), 0#)
            Else
                outArr(i, 3) = 0#
            End If

            If m >= 4 And Not fillN1WithZero Then
                outArr(i, 4) = NzAny(arrBalance(i, 4), 0#)
            Else
                outArr(i, 4) = 0#
            End If
        End If
    Next i

    NormalizeTo4Cols = TransformerBG_Array(outArr)
    GoTo CleanExit
EH:
    Debug.Print "NormalizeTo4Cols error " & Err.Number & " : " & Err.Description
    NormalizeTo4Cols = Empty
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Public Function TransformSheetToBalanceArray(ByVal ws As Worksheet) As Variant
    Dim fmt As eBalanceFormat
    Dim bHdr As Boolean
    Dim accCol As Long, lblCol As Long, sldCol As Long, dbtCol As Long, crdCol As Long
    Dim lRow As Long, lCol As Long
    Dim src As Variant
    Dim outArr() As Variant
    Dim i As Long
    Dim o As Long
    Dim startRow As Long
    Dim accRaw As String
    Dim accDigits As String
    Dim lib As String
    Dim solde As Double

    On Error GoTo EH

    If ws Is Nothing Then GoTo CleanExit

    DetectColumns_ByRef ws, fmt, bHdr, accCol, lblCol, sldCol, dbtCol, crdCol, lRow, lCol

    If fmt = bfUnknown Then
        MsgBox "Format non reconnu: colonnes compte/libelle/solde introuvables.", vbExclamation
        GoTo CleanExit
    End If

    If lRow < 1 Or lCol < 1 Then
        GoTo CleanExit
    End If

    src = ws.Range(ws.Cells(1, 1), ws.Cells(lRow, lCol)).Value2

    startRow = IIf(bHdr, 2, 1)
    If startRow > UBound(src, 1) Then
        GoTo CleanExit
    End If

    ReDim outArr(1 To UBound(src, 1) - startRow + 1, 1 To 3)

    For i = startRow To UBound(src, 1)
        accRaw = CStr(NzAny(src(i, accCol), vbNullString))
        accDigits = modUtils.KeepDigits(accRaw)
        If Len(accDigits) = 0 Then GoTo NextI

        lib = vbNullString
        If lblCol > 0 Then lib = CStr(NzAny(src(i, lblCol), vbNullString))

        Select Case fmt
            Case bf4ColsDebitCredit
                solde = ParseDoubleFR_Safe(NzAny(src(i, dbtCol), 0#)) - ParseDoubleFR_Safe(NzAny(src(i, crdCol), 0#))
            Case Else
                solde = ParseDoubleFR_Safe(NzAny(src(i, sldCol), 0#))
        End Select

        o = o + 1
        outArr(o, 1) = accDigits
        outArr(o, 2) = SanitizeLabel_FR(lib)
        outArr(o, 3) = Round2(solde)
NextI:
    Next i

    If o = 0 Then
        GoTo CleanExit
    End If

    If o < UBound(outArr, 1) Then
        TransformSheetToBalanceArray = ShrinkRows3(outArr, o)
    Else
        TransformSheetToBalanceArray = outArr
    End If
    GoTo CleanExit
CleanExit:
    Exit Function
EH:
    TransformSheetToBalanceArray = Empty
    Resume CleanExit
End Function

Public Function TransformerBG_FromPath(ByVal pathBalance As String, Optional ByVal pathComparatif As String = "") As Variant
    Dim arrN As Variant
    Dim arrN1 As Variant
    Dim arrN4 As Variant
    Dim arrN14 As Variant
    Dim arrCompil As Variant

    arrN = LoadBalanceArray_FromExcelPath(pathBalance)
    If IsEmpty(arrN) Or Not IsArray(arrN) Then
        TransformerBG_FromPath = Empty
        Exit Function
    End If

    arrN4 = NormalizeTo4Cols(arrN, "N", True)

    If Len(Trim$(pathComparatif)) = 0 Then
        TransformerBG_FromPath = arrN4
        Exit Function
    End If

    arrN1 = LoadBalanceArray_FromExcelPath(pathComparatif)
    If IsEmpty(arrN1) Or Not IsArray(arrN1) Then
        TransformerBG_FromPath = Empty
        Exit Function
    End If

    arrN14 = NormalizeTo4Cols(arrN1, "N-1", True)
    arrCompil = BGcompil.BGCompil_FromBalanceArrays(arrN4, arrN14)

    TransformerBG_FromPath = TransformerBG_Array(arrCompil)
End Function

Public Sub ApplyFormattingBalanceSheet(ByVal ws As Worksheet, ByVal detectedFormat As eBalanceFormat)
    Dim lastRow As Long
    If ws Is Nothing Then Exit Sub

    lastRow = GetLastUsedRow(ws)

    ws.Cells(1, 1).value = "Compte"
    ws.Cells(1, 2).value = "Libelle"
    ws.Cells(1, 3).value = "Solde"

    ws.Columns(1).NumberFormat = "@"
    If lastRow >= 2 Then ws.Range(ws.Cells(2, 3), ws.Cells(lastRow, 3)).NumberFormat = "0.00"

    ws.rows(1).Font.Bold = True
    ws.Columns("A:C").AutoFit
End Sub

Public Function Balance_Normalize(ByVal arr As Variant) As Variant
    Dim dict As Object
    Dim i As Long
    Dim n As Long
    Dim acc As String
    Dim lib As String
    Dim amount As Double
    Dim rec As Variant
    Dim keys As Variant
    Dim outArr() As Variant
    Dim maxLen As Long
    Dim outRow As Long
    ' --- Dictionnaires par auxiliaire : chaque cle = CompteNum d'un auxiliaire 401 ou 411 ---
    Dim dict401 As Object       ' cle = CompteNum auxiliaire, valeur = Array(lib, solde cumule)
    Dim dict411 As Object       ' cle = CompteNum auxiliaire, valeur = Array(lib, solde cumule)
    Dim keys401 As Variant
    Dim keys411 As Variant
    Dim auxSolde As Double
    ' --- Accumulateurs des quatre categories comptables ---
    Dim sum4010 As Double       ' Fournisseurs - centralisateur  (soldes auxiliaires < 0)
    Dim sum4011 As Double       ' Fournisseurs debiteurs         (soldes auxiliaires > 0)
    Dim sum4110 As Double       ' Clients - centralisateur       (soldes auxiliaires > 0)
    Dim sum4111 As Double       ' Clients crediteurs             (soldes auxiliaires < 0)
    Dim has4010 As Boolean, has4011 As Boolean
    Dim has4110 As Boolean, has4111 As Boolean
    Dim padLen As Long
    Dim c4010 As String, c4011 As String, c4110 As String, c4111 As String
    ' Tolerance : ecart < 0,005 (demi-centime) => solde auxiliaire considere nul, exclu
    Const TOLERANCE As Double = 0.005

    On Error GoTo EH

    If Not BGCompil_ArrayHasRows(arr) Then
        Balance_Normalize = Empty
        Exit Function
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare
    ' Initialisation des dictionnaires par auxiliaire 401 et 411
    Set dict401 = CreateObject("Scripting.Dictionary")
    dict401.CompareMode = vbBinaryCompare
    Set dict411 = CreateObject("Scripting.Dictionary")
    dict411.CompareMode = vbBinaryCompare

    n = UBound(arr, 1)

    ' === PHASE 1 : Accumulation des soldes par compte/auxiliaire ===
    For i = 1 To n
        acc = modUtils.KeepDigits(CStr(Nz2(arr(i, 1), "")))
        If Len(acc) = 0 Then GoTo NextI

        If Len(acc) > maxLen Then maxLen = Len(acc)

        lib = SanitizeLabel2(CStr(Nz2(arr(i, 2), "")))
        amount = ParseDoubleFR2(Nz2(arr(i, 3), 0#))

        ' Comptes auxiliaires 401 (longueur > 3).
        ' Si synthetique (4010...0, 4011...0 deja genere par le lecteur FEC ou une
        ' execution precedente) : transmis au dict principal sans re-classification.
        ' Sinon : accumule dans dict401 pour classification ulterieure.
        If Left$(acc, 3) = "401" And Len(acc) > 3 Then
            If Aux_IsSynthetic401_411(acc) Then
                Fec_Accumulate dict, acc, lib, amount
            Else
                Fec_Accumulate dict401, acc, lib, amount
            End If
            GoTo NextI
        End If

        ' Comptes auxiliaires 411 (longueur > 3) : meme logique.
        If Left$(acc, 3) = "411" And Len(acc) > 3 Then
            If Aux_IsSynthetic401_411(acc) Then
                Fec_Accumulate dict, acc, lib, amount
            Else
                Fec_Accumulate dict411, acc, lib, amount
            End If
            GoTo NextI
        End If

        ' Tous les autres comptes : logique inchangee
        If dict.Exists(acc) Then
            rec = dict(acc)
            If Len(CStr(rec(0))) = 0 And Len(lib) > 0 Then rec(0) = lib
            rec(1) = CDbl(rec(1)) + amount
            dict(acc) = rec
        Else
            dict.Add acc, Array(lib, amount)
        End If
NextI:
    Next i

    If maxLen < 3 Then maxLen = 3

    ' === PHASE 2 : Classification des auxiliaires 401 en deux categories ===
    ' Convention comptable : solde = debit - credit
    '   solde <  0  => crediteur => Fournisseurs - centralisateur (compte 4010...)
    '   solde >  0  => debiteur  => Fournisseurs debiteurs        (compte 4011...)
    '   |solde| < TOLERANCE      => solde nul, exclu des deux categories
    If dict401.Count > 0 Then
        keys401 = dict401.keys
        For i = LBound(keys401) To UBound(keys401)
            rec = dict401(keys401(i))
            auxSolde = CDbl(rec(1))
            If Abs(auxSolde) < TOLERANCE Then GoTo NextAux401
            If auxSolde < 0 Then
                sum4010 = sum4010 + auxSolde    ' crediteur : Fournisseurs - centralisateur
                has4010 = True
            ElseIf auxSolde > 0 Then
                sum4011 = sum4011 + auxSolde    ' debiteur : Fournisseurs debiteurs
                has4011 = True
            End If
NextAux401:
        Next i
    End If

    ' === PHASE 2 : Classification des auxiliaires 411 en deux categories ===
    '   solde >  0  => debiteur  => Clients - centralisateur (compte 4110...)
    '   solde <  0  => crediteur => Clients crediteurs        (compte 4111...)
    '   |solde| < TOLERANCE      => solde nul, exclu des deux categories
    If dict411.Count > 0 Then
        keys411 = dict411.keys
        For i = LBound(keys411) To UBound(keys411)
            rec = dict411(keys411(i))
            auxSolde = CDbl(rec(1))
            If Abs(auxSolde) < TOLERANCE Then GoTo NextAux411
            If auxSolde > 0 Then
                sum4110 = sum4110 + auxSolde    ' debiteur : Clients - centralisateur
                has4110 = True
            ElseIf auxSolde < 0 Then
                sum4111 = sum4111 + auxSolde    ' crediteur : Clients crediteurs
                has4111 = True
            End If
NextAux411:
        Next i
    End If

    ' === PHASE 3 : Creation des quatre comptes synthetiques ===
    ' Le prefixe fait 4 chiffres ; on complete par des zeros jusqu'a maxLen.
    ' Si maxLen < 4 (cas improbable), padLen = 0 et le numero est le prefixe seul.
    padLen = maxLen - 4
    If padLen < 0 Then padLen = 0

    ' 4010...0 : Fournisseurs - centralisateur (solde negatif conserve)
    If has4010 Then
        c4010 = "4010" & String$(padLen, "0")
        If dict.Exists(c4010) Then
            rec = dict(c4010)
            rec(1) = CDbl(rec(1)) + sum4010
            dict(c4010) = rec
        Else
            dict.Add c4010, Array("Fournisseurs - centralisateur", sum4010)
        End If
    End If

    ' 4011...0 : Fournisseurs debiteurs (solde positif conserve)
    If has4011 Then
        c4011 = "4011" & String$(padLen, "0")
        If dict.Exists(c4011) Then
            rec = dict(c4011)
            rec(1) = CDbl(rec(1)) + sum4011
            dict(c4011) = rec
        Else
            dict.Add c4011, Array("Fournisseurs debiteurs", sum4011)
        End If
    End If

    ' 4110...0 : Clients - centralisateur (solde positif conserve)
    If has4110 Then
        c4110 = "4110" & String$(padLen, "0")
        If dict.Exists(c4110) Then
            rec = dict(c4110)
            rec(1) = CDbl(rec(1)) + sum4110
            dict(c4110) = rec
        Else
            dict.Add c4110, Array("Clients - centralisateur", sum4110)
        End If
    End If

    ' 4111...0 : Clients crediteurs (solde negatif conserve)
    If has4111 Then
        c4111 = "4111" & String$(padLen, "0")
        If dict.Exists(c4111) Then
            rec = dict(c4111)
            rec(1) = CDbl(rec(1)) + sum4111
            dict(c4111) = rec
        Else
            dict.Add c4111, Array("Clients crediteurs", sum4111)
        End If
    End If

    If dict.Count = 0 Then
        Balance_Normalize = Empty
        Exit Function
    End If

    keys = dict.keys
    SortStringArray keys

    ReDim outArr(1 To dict.Count, 1 To 3)
    outRow = 0
    For i = LBound(keys) To UBound(keys)
        outRow = outRow + 1
        rec = dict(keys(i))
        outArr(outRow, 1) = CStr(keys(i))
        outArr(outRow, 2) = CStr(rec(0))
        outArr(outRow, 3) = CDbl(rec(1))
    Next i

    Balance_Normalize = outArr
    Exit Function

EH:
    Balance_Normalize = Empty
End Function


' ============================================================
' 4. MAPPING COLONNES BALANCE
' ============================================================

Public Function Balance_DetectHeaderRow(ByVal arrSrc As Variant) As Boolean
    Dim m As Long
    Dim j As Long
    Dim h As String

    On Error GoTo EH

    If IsEmpty(arrSrc) Or Not IsArray(arrSrc) Then Exit Function

    m = UBound(arrSrc, 2)
    For j = 1 To m
        h = NormalizeHeaderMap(CStr(ReadCellSafe(arrSrc, 1, j, vbNullString)))
        Select Case h
            Case "compte", "comptenum", "comptenumero", "comptelib", "libelle", "solde", "solden", "solden1", "debit", "credit", "totaldebit", "totalcredit"
                Balance_DetectHeaderRow = True
                Exit Function
        End Select
    Next j
    Exit Function
EH:
    Balance_DetectHeaderRow = False
End Function

Public Function Balance_GuessColumns( _
    ByVal arrSrc As Variant, _
    ByRef idxCompte As Long, _
    ByRef idxLib As Long, _
    ByRef idxSoldeN As Long, _
    ByRef idxSoldeN1 As Long) As Boolean

    Dim m As Long
    Dim j As Long
    Dim h As String
    Dim hasHeader As Boolean

    On Error GoTo EH

    If IsEmpty(arrSrc) Or Not IsArray(arrSrc) Then Exit Function
    m = UBound(arrSrc, 2)
    If m <= 0 Then Exit Function

    idxCompte = 0
    idxLib = 0
    idxSoldeN = 0
    idxSoldeN1 = 0

    hasHeader = Balance_DetectHeaderRow(arrSrc)

    If hasHeader Then
        For j = 1 To m
            h = NormalizeHeaderMap(CStr(ReadCellSafe(arrSrc, 1, j, vbNullString)))
            Select Case h
                Case "compte", "comptenum", "comptenumero"
                    If idxCompte = 0 Then idxCompte = j
                Case "comptelib", "libelle"
                    If idxLib = 0 Then idxLib = j
                Case "solden1", "solden-1", "soldenmoins1", "n1", "soldeanterior"
                    If idxSoldeN1 = 0 Then idxSoldeN1 = j
                Case "solde", "solden"
                    If idxSoldeN = 0 Then idxSoldeN = j
                Case "debit", "credit", "totaldebit", "totalcredit"
                    If idxSoldeN = 0 Then idxSoldeN = j
            End Select
        Next j
    End If

    If idxCompte = 0 Then idxCompte = 1
    If idxLib = 0 And m >= 2 Then idxLib = 2

    If idxSoldeN = 0 Then
        If m = 3 Then
            idxSoldeN = 3
        ElseIf m >= 4 Then
            idxSoldeN = 3
        End If
    End If

    If idxSoldeN1 = 0 Then
        If m >= 4 Then
            idxSoldeN1 = 4
        Else
            idxSoldeN1 = 0
        End If
    End If

    Balance_GuessColumns = (idxCompte > 0 And idxSoldeN > 0)
    Exit Function
EH:
    Balance_GuessColumns = False
End Function

Public Function Balance_MapTo4Cols( _
    ByVal arrSrc As Variant, _
    ByVal idxCompte As Long, _
    ByVal idxLib As Long, _
    ByVal idxSoldeN As Long, _
    ByVal idxSoldeN1 As Long) As Variant

    Dim hasHeader As Boolean
    Dim startRow As Long
    Dim srcRows As Long
    Dim outRows As Long
    Dim m As Long
    Dim i As Long
    Dim r As Long
    Dim outArr() As Variant

    On Error GoTo EH

    If IsEmpty(arrSrc) Or Not IsArray(arrSrc) Then
        Balance_MapTo4Cols = Empty
        Exit Function
    End If

    srcRows = UBound(arrSrc, 1)
    m = UBound(arrSrc, 2)
    If srcRows <= 0 Or m <= 0 Then
        Balance_MapTo4Cols = Empty
        Exit Function
    End If

    hasHeader = Balance_DetectHeaderRow(arrSrc)
    startRow = IIf(hasHeader, 2, 1)

    If startRow > srcRows Then
        Balance_MapTo4Cols = Empty
        Exit Function
    End If

    outRows = srcRows - startRow + 1
    ReDim outArr(1 To outRows, 1 To 4)

    r = 0
    For i = startRow To srcRows
        r = r + 1

        outArr(r, 1) = ReadCellSafe(arrSrc, i, idxCompte, vbNullString)

        If idxLib > 0 Then
            outArr(r, 2) = ReadCellSafe(arrSrc, i, idxLib, vbNullString)
        Else
            outArr(r, 2) = vbNullString
        End If

        If idxSoldeN > 0 Then
            outArr(r, 3) = ReadCellSafe(arrSrc, i, idxSoldeN, 0#)
        Else
            outArr(r, 3) = 0#
        End If

        If idxSoldeN1 > 0 Then
            outArr(r, 4) = ReadCellSafe(arrSrc, i, idxSoldeN1, 0#)
        Else
            outArr(r, 4) = 0#
        End If
    Next i

    Balance_MapTo4Cols = outArr
    Exit Function
EH:
    Balance_MapTo4Cols = Empty
End Function


' ============================================================
' 5. COMPILATION BALANCE N / N-1
' ============================================================

Public Function BGCompil_FromBalanceArrays( _
    ByVal balN As Variant, _
    ByVal balN1 As Variant, _
    Optional ByRef outMaxLen As Long, _
    Optional ByRef outInfo As String) As Variant

    Dim arrN3 As Variant
    Dim arrN13 As Variant
    Dim arrOut As Variant

    arrN3 = ConvertTo3ColsForCompile(balN, 3)
    arrN13 = ConvertTo3ColsForCompile(balN1, 4)
    arrOut = BGCompil_Compile(arrN3, arrN13)

    If BGCompil_ArrayHasRows(arrOut) Then
        outMaxLen = modOrchestrator.ComputeMaxAccountLen(arrOut)
        outInfo = "Compilation OK (" & CStr(UBound(arrOut, 1)) & " lignes)"
    Else
        outMaxLen = 0
        outInfo = "Compilation vide"
    End If

    BGCompil_FromBalanceArrays = arrOut
End Function

Public Function BGCompil_CompileFromBalances(ByVal arrN As Variant, ByVal arrN1 As Variant) As Variant
    BGCompil_CompileFromBalances = BGCompil_FromBalanceArrays(arrN, arrN1)
End Function

Public Function BGCompil_Compile(ByVal arrN As Variant, ByVal arrN1 As Variant) As Variant
    Dim nN As Variant
    Dim nN1 As Variant
    Dim dict As Object
    Dim i As Long
    Dim key As String
    Dim rec As Variant
    Dim keys As Variant
    Dim outArr() As Variant
    Dim outRow As Long
    Dim maxLen As Long
    Dim libN As String
    Dim libN1 As String

    On Error GoTo EH

    ' --- ETAPE 1 : Normalisation individuelle de chaque balance (digits bruts, sans padding) ---
    nN = Balance_Normalize(arrN)
    nN1 = Balance_Normalize(arrN1)

    ' --- ETAPE 2 : Calcul de maxLen sur N ET N-1 AVANT fusion ---
    ' Correctif structurel : la longueur cible est determinee en observant les deux
    ' balances simultanement. Ainsi un compte "101300" (N) et "1013000000" (N-1)
    ' produisent la meme cle padde "1013000000" avant insertion dans le dictionnaire.
    maxLen = 0
    If BGCompil_ArrayHasRows(nN) Then
        For i = 1 To UBound(nN, 1)
            If Len(CStr(nN(i, 1))) > maxLen Then maxLen = Len(CStr(nN(i, 1)))
        Next i
    End If
    If BGCompil_ArrayHasRows(nN1) Then
        For i = 1 To UBound(nN1, 1)
            If Len(CStr(nN1(i, 1))) > maxLen Then maxLen = Len(CStr(nN1(i, 1)))
        Next i
    End If
    If maxLen < 1 Then maxLen = 1

    ' --- ETAPE 3 : Compilation avec cles paddees a maxLen avant insertion ---
    ' Le padding est applique ICI, pas a la sortie. Un meme compte logique produit
    ' donc toujours la meme cle dans le dictionnaire, quelle que soit la longueur
    ' d'origine dans la balance source (N ou N-1).
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare

    If BGCompil_ArrayHasRows(nN) Then
        For i = 1 To UBound(nN, 1)
            key = PadRightZeros(CStr(nN(i, 1)), maxLen)
            If Len(key) = 0 Then GoTo NextN
            rec = Array(vbNullString, 0#, vbNullString, 0#)
            rec(0) = CStr(Nz2(nN(i, 2), ""))
            rec(1) = ParseDoubleFR2(Nz2(nN(i, 3), 0#))
            dict(key) = rec
NextN:
        Next i
    End If

    If BGCompil_ArrayHasRows(nN1) Then
        For i = 1 To UBound(nN1, 1)
            key = PadRightZeros(CStr(nN1(i, 1)), maxLen)
            If Len(key) = 0 Then GoTo NextN1

            If dict.Exists(key) Then
                rec = dict(key)
            Else
                rec = Array(vbNullString, 0#, vbNullString, 0#)
            End If

            rec(2) = CStr(Nz2(nN1(i, 2), ""))
            rec(3) = ParseDoubleFR2(Nz2(nN1(i, 3), 0#))
            dict(key) = rec
NextN1:
        Next i
    End If

    If dict.Count = 0 Then
        BGCompil_Compile = Empty
        Exit Function
    End If

    keys = dict.keys
    SortStringArray keys

    ' --- ETAPE 4 : Restitution ---
    ' Les cles sont deja paddees a maxLen : pas de PadRightZeros2 supplementaire.
    ' Libelle : priorite N, fallback N-1. Soldes : col 3 = N, col 4 = N-1.
    ' Les lignes ou SoldeN = 0 ET SoldeN-1 = 0 sont exclues de l'output.
    ReDim outArr(1 To dict.Count, 1 To 4)
    outRow = 0

    For i = LBound(keys) To UBound(keys)
        rec = dict(keys(i))

        Dim vSoldeN As Double, vSoldeN1 As Double
        vSoldeN = CDbl(Nz2(rec(1), 0#))
        vSoldeN1 = CDbl(Nz2(rec(3), 0#))

        ' Exclusion des comptes a double solde nul
        If vSoldeN = 0# And vSoldeN1 = 0# Then GoTo NextKey

        outRow = outRow + 1
        libN = CStr(Nz2(rec(0), ""))
        libN1 = CStr(Nz2(rec(2), ""))

        outArr(outRow, 1) = CStr(keys(i))
        If Len(libN) > 0 Then
            outArr(outRow, 2) = libN
        Else
            outArr(outRow, 2) = libN1
        End If
        outArr(outRow, 3) = vSoldeN
        outArr(outRow, 4) = vSoldeN1
NextKey:
    Next i

    If outRow = 0 Then
        BGCompil_Compile = Empty
        Exit Function
    End If

    BGCompil_Compile = ShrinkRows4(outArr, outRow)
    Exit Function

EH:
    BGCompil_Compile = Empty
End Function

Public Function BGCompil_ArrayHasRows(ByVal arr As Variant) As Boolean
    On Error GoTo EH
    BGCompil_ArrayHasRows = IsArray(arr) And UBound(arr, 1) >= 1 And UBound(arr, 2) >= 3
    Exit Function
EH:
    BGCompil_ArrayHasRows = False
End Function


' ============================================================
' 6. UTILITAIRES PRIVES (version unique consolidee)
' ============================================================

Private Sub DetectColumns_ByRef(ByVal ws As Worksheet, _
    ByRef outFormat As eBalanceFormat, _
    ByRef outHasHeader As Boolean, _
    ByRef outAccountCol As Long, _
    ByRef outLabelCol As Long, _
    ByRef outSoldeCol As Long, _
    ByRef outDebitCol As Long, _
    ByRef outCreditCol As Long, _
    ByRef outLastRow As Long, _
    ByRef outLastCol As Long)

    Dim c As Long, startDataRow As Long, h As String
    Dim numScore() As Double, txtScore() As Double

    outFormat     = bfUnknown
    outHasHeader  = False
    outAccountCol = 0: outLabelCol  = 0
    outSoldeCol   = 0: outDebitCol  = 0: outCreditCol = 0
    outLastRow    = 0: outLastCol   = 0

    On Error GoTo EH

    outLastRow = GetLastUsedRow(ws)
    outLastCol = GetLastUsedCol(ws)
    If outLastRow = 0 Or outLastCol = 0 Then GoTo CleanExit

    ReDim numScore(1 To outLastCol)
    ReDim txtScore(1 To outLastCol)

    ' Detection entete
    outHasHeader = False
    For c = 1 To outLastCol
        h = NormalizeHeader_FR(CStr(NzAny(ws.Cells(1, c).Value2, "")))
        Select Case h
            Case "compte", "comptenum", "comptenumero", "comptelib", "libelle", _
                 "solde", "solden", "solden1", "debit", "credit", _
                 "totaldebit", "totalcredit", "soldedebit", "soldecredit"
                outHasHeader = True
                Exit For
        End Select
    Next c

    startDataRow = IIf(outHasHeader, 2, 1)

    If outHasHeader Then
        For c = 1 To outLastCol
            h = NormalizeHeader_FR(CStr(NzAny(ws.Cells(1, c).Value2, "")))
            Select Case h
                Case "compte", "comptenum", "comptenumero"
                    If outAccountCol = 0 Then outAccountCol = c
                Case "comptelib", "libelle"
                    If outLabelCol = 0 Then outLabelCol = c
                Case "solde", "solden", "solden1"
                    If outSoldeCol = 0 Then outSoldeCol = c
                Case "debit", "totaldebit", "soldedebit"
                    If outDebitCol = 0 Then outDebitCol = c
                Case "credit", "totalcredit", "soldecredit"
                    If outCreditCol = 0 Then outCreditCol = c
            End Select
        Next c
    End If

    Dim lim As Long
    lim = WorksheetFunction.Min(outLastRow, startDataRow + 200)
    For c = 1 To outLastCol
        numScore(c) = ColumnNumericScore(ws, c, startDataRow, lim)
        txtScore(c) = ColumnTextScore(ws, c, startDataRow, lim)
    Next c

    If outAccountCol = 0 Then outAccountCol = GuessAccountCol(ws, startDataRow, outLastRow, outLastCol)
    If outLabelCol  = 0 Then outLabelCol  = GuessLabelCol(outLastCol, outAccountCol, txtScore)

    If outSoldeCol = 0 And outDebitCol = 0 And outCreditCol = 0 Then
        If outLastCol = 3 Then
            outSoldeCol = 3
        Else
            GuessAmountCols outLastCol, outAccountCol, outLabelCol, numScore, outSoldeCol, outDebitCol, outCreditCol
        End If
    End If

    If outDebitCol > 0 And outCreditCol > 0 Then
        outFormat = bf4ColsDebitCredit
    ElseIf outSoldeCol > 0 Then
        If outLastCol = 3 Then
            outFormat = bf3ColsSolde
        Else
            outFormat = bfHeuristicMapped
        End If
    Else
        outFormat = bfUnknown
    End If

CleanExit:
    Exit Sub
EH:
    outFormat = bfUnknown
    Resume CleanExit
End Sub

Private Sub GuessAmountCols(ByVal lastCol As Long, ByVal accountCol As Long, ByVal labelCol As Long, ByRef numScore() As Double, ByRef soldeCol As Long, ByRef debitCol As Long, ByRef creditCol As Long)
    Dim c As Long
    Dim best1 As Long, best2 As Long
    Dim s1 As Double, s2 As Double

    For c = 1 To lastCol
        If c <> accountCol And c <> labelCol Then
            If numScore(c) > s1 Then
                s2 = s1: best2 = best1
                s1 = numScore(c): best1 = c
            ElseIf numScore(c) > s2 Then
                s2 = numScore(c): best2 = c
            End If
        End If
    Next c

    If best1 > 0 And best2 > 0 And s1 >= 0.5 And s2 >= 0.5 Then
        debitCol = best1
        creditCol = best2
    ElseIf best1 > 0 Then
        soldeCol = best1
    End If
End Sub

Private Function GuessAccountCol(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal lastCol As Long) As Long
    Dim c As Long
    Dim score As Double
    Dim best As Double

    For c = 1 To lastCol
        score = ColumnAccountLikeScore(ws, c, r1, WorksheetFunction.Min(r2, r1 + 200))
        If score > best Then
            best = score
            GuessAccountCol = c
        End If
    Next c

    If GuessAccountCol = 0 Then GuessAccountCol = 1
End Function

Private Function GuessLabelCol(ByVal lastCol As Long, ByVal accountCol As Long, ByRef txtScore() As Double) As Long
    Dim c As Long
    Dim best As Double

    For c = 1 To lastCol
        If c <> accountCol Then
            If txtScore(c) > best Then
                best = txtScore(c)
                GuessLabelCol = c
            End If
        End If
    Next c

    If GuessLabelCol = 0 Then
        If lastCol >= 2 Then GuessLabelCol = 2 Else GuessLabelCol = 1
    End If
End Function

Private Function ColumnAccountLikeScore(ByVal ws As Worksheet, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As Double
    Dim r As Long
    Dim n As Long
    Dim ok As Long
    Dim s As String

    For r = r1 To r2
        s = modUtils.KeepDigits(CStr(NzAny(ws.Cells(r, col).Value2, "")))
        If Len(s) > 0 Then
            n = n + 1
            If Len(s) >= 3 Then ok = ok + 1
        End If
    Next r

    If n > 0 Then ColumnAccountLikeScore = ok / n
End Function

Private Function ColumnNumericScore(ByVal ws As Worksheet, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As Double
    Dim r As Long
    Dim n As Long
    Dim ok As Long
    Dim v As Variant

    For r = r1 To r2
        v = ws.Cells(r, col).Value2
        If Len(Trim$(CStr(NzAny(v, "")))) > 0 Then
            n = n + 1
            If IsLikelyNumeric(v) Then ok = ok + 1
        End If
    Next r

    If n > 0 Then ColumnNumericScore = ok / n
End Function

Private Function ColumnTextScore(ByVal ws As Worksheet, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As Double
    Dim r As Long
    Dim n As Long
    Dim ok As Long
    Dim v As Variant
    Dim s As String

    For r = r1 To r2
        v = ws.Cells(r, col).Value2
        s = Trim$(CStr(NzAny(v, "")))
        If Len(s) > 0 Then
            n = n + 1
            If Not IsLikelyNumeric(v) Then ok = ok + 1
        End If
    Next r

    If n > 0 Then ColumnTextScore = ok / n
End Function

Private Function IsLikelyNumeric(ByVal v As Variant) As Boolean
    If IsNumeric(v) Then
        IsLikelyNumeric = True
    Else
        IsLikelyNumeric = (ParseDoubleFR_Safe(v) <> 0# Or InStr(1, CStr(v), "0", vbBinaryCompare) > 0)
    End If
End Function

Private Function RemoveEmptyAccountRows(ByVal arr As Variant) As Variant
    Dim n As Long
    Dim i As Long
    Dim o As Long
    Dim outArr() As Variant

    On Error GoTo EH

    n = UBound(arr, 1)
    ReDim outArr(1 To n, 1 To 4)

    For i = 1 To n
        If Len(CStr(NzAny(arr(i, 1), ""))) > 0 Then
            o = o + 1
            outArr(o, 1) = arr(i, 1)
            outArr(o, 2) = arr(i, 2)
            outArr(o, 3) = arr(i, 3)
            outArr(o, 4) = arr(i, 4)
        End If
    Next i

    If o = 0 Then
        RemoveEmptyAccountRows = Empty
        GoTo CleanExit
    End If

    RemoveEmptyAccountRows = ShrinkRows4(outArr, o)
    GoTo CleanExit
EH:
    Debug.Print "RemoveEmptyAccountRows error " & Err.Number & " : " & Err.Description
    RemoveEmptyAccountRows = Empty
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Private Function Normalize3Cols(ByVal arr As Variant) As Variant
    Dim n As Long
    Dim i As Long
    Dim outArr() As Variant

    On Error GoTo EH

    n = UBound(arr, 1)
    ReDim outArr(1 To n, 1 To 3)

    For i = 1 To n
        outArr(i, 1) = modUtils.KeepDigits(CStr(NzAny(arr(i, 1), "")))
        outArr(i, 2) = SanitizeLabel_FR(CStr(NzAny(arr(i, 2), "")))
        outArr(i, 3) = Round2(ParseDoubleFR_Safe(NzAny(arr(i, 3), 0#)))
    Next i

    Normalize3Cols = RemoveEmptyAccountRows3(outArr)
    GoTo CleanExit
EH:
    Debug.Print "Normalize3Cols error " & Err.Number & " : " & Err.Description
    Normalize3Cols = Empty
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Private Function RemoveEmptyAccountRows3(ByVal arr As Variant) As Variant
    Dim n As Long
    Dim i As Long
    Dim o As Long
    Dim outArr() As Variant

    On Error GoTo EH

    n = UBound(arr, 1)
    ReDim outArr(1 To n, 1 To 3)

    For i = 1 To n
        If Len(CStr(NzAny(arr(i, 1), ""))) > 0 Then
            o = o + 1
            outArr(o, 1) = arr(i, 1)
            outArr(o, 2) = arr(i, 2)
            outArr(o, 3) = arr(i, 3)
        End If
    Next i

    If o = 0 Then
        RemoveEmptyAccountRows3 = Empty
    Else
        RemoveEmptyAccountRows3 = ShrinkRows3(outArr, o)
    End If
    GoTo CleanExit
EH:
    Debug.Print "RemoveEmptyAccountRows3 error " & Err.Number & " : " & Err.Description
    RemoveEmptyAccountRows3 = Empty
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Private Function ShrinkRows3(ByVal arr As Variant, ByVal nOut As Long) As Variant
    Dim r As Long
    Dim c As Long
    Dim outArr() As Variant

    ReDim outArr(1 To nOut, 1 To 3)
    For r = 1 To nOut
        For c = 1 To 3
            outArr(r, c) = arr(r, c)
        Next c
    Next r
    ShrinkRows3 = outArr
End Function

Private Function ShrinkRows4(ByVal arr As Variant, ByVal nOut As Long) As Variant
    Dim r As Long
    Dim c As Long
    Dim outArr() As Variant

    ReDim outArr(1 To nOut, 1 To 4)
    For r = 1 To nOut
        For c = 1 To 4
            outArr(r, c) = arr(r, c)
        Next c
    Next r
    ShrinkRows4 = outArr
End Function

Private Function AccountToNumberIfDigits(ByVal s As String) As Variant
    Dim i As Long
    Dim ch As String

    If Len(s) = 0 Then
        AccountToNumberIfDigits = vbNullString
        Exit Function
    End If

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then
            AccountToNumberIfDigits = s
            Exit Function
        End If
    Next i

    If Len(s) <= 15 Then
        AccountToNumberIfDigits = CDbl(s)
    Else
        AccountToNumberIfDigits = s
    End If
End Function

Private Sub DetectBalanceColumns(ByVal ws As Worksheet, ByVal lastCol As Long, ByRef dataStartRow As Long, ByRef colAccount As Long, ByRef colLabel As Long, ByRef colSolde As Long, ByRef colDebit As Long, ByRef colCredit As Long)
    Dim hasHeader As Boolean
    Dim c As Long
    Dim h As String

    hasHeader = False
    For c = 1 To lastCol
        h = NormalizeHeader2(CStr(Nz2(ws.Cells(1, c).Value2, "")))
        Select Case h
            Case "compte", "comptenum", "comptenumero", "comptelib", "libelle", "solde", "debit", "credit", "totaldebit", "totalcredit"
                hasHeader = True
                Exit For
        End Select
    Next c

    If hasHeader Then
        dataStartRow = 2
    Else
        dataStartRow = 1
    End If

    For c = 1 To lastCol
        h = NormalizeHeader2(CStr(Nz2(ws.Cells(1, c).Value2, "")))
        Select Case h
            Case "compte", "comptenum", "comptenumero"
                If colAccount = 0 Then colAccount = c
            Case "comptelib", "libelle"
                If colLabel = 0 Then colLabel = c
            Case "solde"
                If colSolde = 0 Then colSolde = c
            Case "debit", "totaldebit"
                If colDebit = 0 Then colDebit = c
            Case "credit", "totalcredit"
                If colCredit = 0 Then colCredit = c
        End Select
    Next c

    If colAccount = 0 Then colAccount = 1
    If colLabel = 0 Then colLabel = 2

    If colSolde = 0 Then
        If colDebit = 0 Then colDebit = 3
        If colCredit = 0 Then colCredit = 4
    End If
End Sub

Private Function ConvertTo3ColsForCompile(ByVal arrIn As Variant, ByVal preferredAmountCol As Long) As Variant
    Dim n As Long
    Dim m As Long
    Dim i As Long
    Dim amountCol As Long
    Dim outArr() As Variant

    On Error GoTo EH

    If Not IsArray(arrIn) Then
        ConvertTo3ColsForCompile = Empty
        Exit Function
    End If

    n = UBound(arrIn, 1)
    m = UBound(arrIn, 2)
    If n <= 0 Or m < 3 Then
        ConvertTo3ColsForCompile = Empty
        Exit Function
    End If

    amountCol = 3
    If m >= 4 Then
        If preferredAmountCol = 4 Then
            amountCol = 4
        Else
            amountCol = 3
        End If
    End If

    ReDim outArr(1 To n, 1 To 3)
    For i = 1 To n
        outArr(i, 1) = arrIn(i, 1)
        outArr(i, 2) = arrIn(i, 2)
        outArr(i, 3) = arrIn(i, amountCol)
    Next i

    ConvertTo3ColsForCompile = outArr
    Exit Function
EH:
    ConvertTo3ColsForCompile = Empty
End Function

Private Function Nz2(ByVal v As Variant, Optional ByVal fallback As Variant = "") As Variant
    If IsError(v) Then
        Nz2 = fallback
    ElseIf IsNull(v) Then
        Nz2 = fallback
    ElseIf IsEmpty(v) Then
        Nz2 = fallback
    Else
        Nz2 = v
    End If
End Function

Private Function ReadCellSafe(ByVal arr As Variant, ByVal r As Long, ByVal c As Long, ByVal fallback As Variant) As Variant
    On Error GoTo EH
    If c <= 0 Then
        ReadCellSafe = fallback
    Else
        ReadCellSafe = arr(r, c)
        If IsError(ReadCellSafe) Or IsNull(ReadCellSafe) Or IsEmpty(ReadCellSafe) Then
            ReadCellSafe = fallback
        End If
    End If
    Exit Function
EH:
    ReadCellSafe = fallback
End Function

Private Function NormalizeHeaderMap(ByVal s As String) As String
    Dim t As String

    t = LCase$(Trim$(CStr(s)))
    t = Replace(t, Chr$(160), vbNullString)
    t = Replace(t, " ", vbNullString)
    t = Replace(t, "_", vbNullString)
    t = Replace(t, "-", vbNullString)

    t = Replace(t, ChrW$(233), "e")
    t = Replace(t, ChrW$(232), "e")
    t = Replace(t, ChrW$(234), "e")
    t = Replace(t, ChrW$(235), "e")
    t = Replace(t, ChrW$(224), "a")
    t = Replace(t, ChrW$(226), "a")
    t = Replace(t, ChrW$(228), "a")
    t = Replace(t, ChrW$(238), "i")
    t = Replace(t, ChrW$(239), "i")
    t = Replace(t, ChrW$(244), "o")
    t = Replace(t, ChrW$(246), "o")
    t = Replace(t, ChrW$(249), "u")
    t = Replace(t, ChrW$(251), "u")
    t = Replace(t, ChrW$(252), "u")
    t = Replace(t, ChrW$(231), "c")

    NormalizeHeaderMap = t
End Function

Private Function BuildModifPath(ByVal srcPath As String) As String
    Dim dotPos As Long
    Dim basePath As String
    Dim ext As String

    dotPos = InStrRev(srcPath, ".")
    If dotPos > 0 Then
        basePath = Left$(srcPath, dotPos - 1)
        ext = Mid$(srcPath, dotPos + 1)
        BuildModifPath = basePath & "_MODIF." & ext
    Else
        BuildModifPath = srcPath & "_MODIF.xlsx"
    End If
End Function

Private Function GetFileFormatFromPath(ByVal filePath As String) As XlFileFormat
    Dim ext As String
    ext = LCase$(Mid$(filePath, InStrRev(filePath, ".") + 1))

    Select Case ext
        Case "xlsm"
            GetFileFormatFromPath = xlOpenXMLWorkbookMacroEnabled
        Case "xls"
            GetFileFormatFromPath = xlExcel8
        Case Else
            GetFileFormatFromPath = xlOpenXMLWorkbook
    End Select
End Function

Private Sub FindFecColumns(ByRef headers() As String, ByRef idxCompte As Long, ByRef idxLib As Long, ByRef idxDebit As Long, ByRef idxCredit As Long)
    Dim i As Long
    Dim h As String

    idxCompte = -1
    idxLib = -1
    idxDebit = -1
    idxCredit = -1

    For i = LBound(headers) To UBound(headers)
        h = NormalizeHeader3(headers(i))
        Select Case h
            Case "comptenum", "compte", "comptenumero"
                If idxCompte < 0 Then idxCompte = i
            Case "comptelib", "libelle"
                If idxLib < 0 Then idxLib = i
            Case "debit"
                If idxDebit < 0 Then idxDebit = i
            Case "credit"
                If idxCredit < 0 Then idxCredit = i
        End Select
    Next i
End Sub

Private Function DetectDelimiter2(ByVal headerLine As String) As String
    Dim candidates As Variant
    Dim i As Long
    Dim d As String
    Dim colCount As Long
    Dim bestCols As Long
    Dim parts As Variant

    candidates = Array(vbTab, ";", "|", ",")

    For i = LBound(candidates) To UBound(candidates)
        d = CStr(candidates(i))
        parts = Split(headerLine, d)
        colCount = UBound(parts) - LBound(parts) + 1
        If colCount > bestCols Then
            bestCols = colCount
            DetectDelimiter2 = d
        End If
    Next i

    If bestCols <= 1 Then DetectDelimiter2 = vbNullString
End Function

Private Function StripUtf8Bom(ByVal s As String) As String
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = 65279 Then
            StripUtf8Bom = Mid$(s, 2)
            Exit Function
        End If
    End If
    If Left$(s, 3) = ChrW$(239) & ChrW$(187) & ChrW$(191) Then                 ' MODIF: BOM UTF-8 lu en ANSI (3 caracteres), ex. FEC Excel mono-colonne.
        StripUtf8Bom = Mid$(s, 4)                                              ' MODIF
        Exit Function                                                          ' MODIF
    End If                                                                     ' MODIF
    StripUtf8Bom = s
End Function

Private Function GetField(ByRef parts() As String, ByVal idx As Long) As String
    If idx < LBound(parts) Or idx > UBound(parts) Then
        GetField = vbNullString
    Else
        GetField = CStr(parts(idx))
    End If
End Function

Private Sub Fec_Accumulate(ByVal dict As Object, ByVal acc As String, ByVal lib As String, ByVal solde As Double)
    Dim rec As Variant
    If dict.Exists(acc) Then
        rec = dict(acc)
        If Len(CStr(rec(0))) = 0 And Len(lib) > 0 Then rec(0) = lib
        rec(1) = CDbl(rec(1)) + solde
        dict(acc) = rec
    Else
        dict.Add acc, Array(lib, solde)
    End If
End Sub

Private Function Fec_FirstNonEmptySheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If Fec_LastUsedRow(ws) > 0 And Fec_LastUsedCol(ws) > 0 Then
            Set Fec_FirstNonEmptySheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function Fec_LastUsedRow(ByVal ws As Worksheet) As Long
    Dim r As Range
    On Error Resume Next
    Set r = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If r Is Nothing Then
        Fec_LastUsedRow = 0
    Else
        Fec_LastUsedRow = r.Row
    End If
End Function

Private Function Fec_LastUsedCol(ByVal ws As Worksheet) As Long
    Dim r As Range
    On Error Resume Next
    Set r = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If r Is Nothing Then
        Fec_LastUsedCol = 0
    Else
        Fec_LastUsedCol = r.Column
    End If
End Function


' ============================================================
' 7. HELPERS STRING ET PARSE (version canonique + aliases)
' ============================================================

Private Function GetFirstNonEmptySheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If GetLastUsedRow(ws) > 0 And GetLastUsedCol(ws) > 0 Then
            Set GetFirstNonEmptySheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function GetLastUsedRow(ByVal ws As Worksheet) As Long
    Dim r As Range
    On Error Resume Next
    Set r = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If r Is Nothing Then
        GetLastUsedRow = 0
    Else
        GetLastUsedRow = r.Row
    End If
End Function

Private Function GetLastUsedCol(ByVal ws As Worksheet) As Long
    Dim r As Range
    On Error Resume Next
    Set r = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If r Is Nothing Then
        GetLastUsedCol = 0
    Else
        GetLastUsedCol = r.Column
    End If
End Function

Private Function PadRightZeros(ByVal s As String, ByVal targetLen As Long) As String
    Dim t As String
    t = CStr(s)
    If targetLen < 1 Then targetLen = 1
    If Len(t) < targetLen Then t = t & String$(targetLen - Len(t), "0")
    PadRightZeros = t
End Function

Private Function PadRightZeros2(ByVal s As String, ByVal targetLen As Long) As String
    PadRightZeros2 = PadRightZeros(s, targetLen)
End Function

Private Function ParseDoubleFR_Safe(ByVal v As Variant) As Double
    Dim s As String
    Dim neg As Boolean
    Dim posComma As Long
    Dim posDot As Long
    Dim posDec As Long
    Dim decSep As String
    Dim intPart As String
    Dim fracPart As String
    Dim norm As String
    Dim digitsAfter As Long

    On Error GoTo EH

    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then
        ParseDoubleFR_Safe = CDbl(v)
        GoTo CleanExit
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function

    s = Replace(s, Chr$(160), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, " ", vbNullString)
    s = Replace(s, "'", vbNullString)

    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
        neg = True
        s = Mid$(s, 2, Len(s) - 2)
    End If

    posComma = InStrRev(s, ",")
    posDot = InStrRev(s, ".")

    If posComma > 0 And posDot > 0 Then
        If posComma > posDot Then decSep = "," Else decSep = "."
    ElseIf posComma > 0 Then
        digitsAfter = Len(s) - posComma
        If digitsAfter = 3 And InStr(1, s, ",", vbBinaryCompare) = posComma Then decSep = vbNullString Else decSep = ","
    ElseIf posDot > 0 Then
        digitsAfter = Len(s) - posDot
        If digitsAfter = 3 And InStr(1, s, ".", vbBinaryCompare) = posDot Then decSep = vbNullString Else decSep = "."
    Else
        decSep = vbNullString
    End If

    If Len(decSep) > 0 Then
        posDec = InStrRev(s, decSep)
        intPart = Left$(s, posDec - 1)
        fracPart = Mid$(s, posDec + 1)
        intPart = Replace(intPart, ",", vbNullString)
        intPart = Replace(intPart, ".", vbNullString)
        fracPart = Replace(fracPart, ",", vbNullString)
        fracPart = Replace(fracPart, ".", vbNullString)
        norm = intPart & "." & fracPart
    Else
        norm = Replace(s, ",", vbNullString)
        norm = Replace(norm, ".", vbNullString)
    End If

    If neg And Left$(norm, 1) <> "-" Then norm = "-" & norm

    If Len(norm) = 0 Or norm = "-" Then
        ParseDoubleFR_Safe = 0#
    ElseIf IsNumeric(norm) Then
        ParseDoubleFR_Safe = CDbl(norm)
    End If
    GoTo CleanExit
EH:
    Debug.Print "ParseDoubleFR_Safe error " & Err.Number & " : " & Err.Description
    ParseDoubleFR_Safe = 0#
    Resume CleanExit
CleanExit:
    Exit Function
End Function

Private Function ParseDoubleFR2(ByVal v As Variant) As Double
    ParseDoubleFR2 = ParseDoubleFR_Safe(v)
End Function
Private Function ParseDoubleFR3(ByVal v As Variant) As Double
    ParseDoubleFR3 = ParseDoubleFR_Safe(v)
End Function

Public Function NormalizeHeader_FR(ByVal s As String) As String
    Dim t As String

    t = LCase$(Trim$(CStr(s)))
    t = ReplaceAccents_FR(t)
    t = Replace(t, Chr$(160), vbNullString)
    t = Replace(t, " ", vbNullString)
    t = Replace(t, "_", vbNullString)
    t = Replace(t, "-", vbNullString)

    NormalizeHeader_FR = t
End Function

Private Function NormalizeHeader2(ByVal s As String) As String
    NormalizeHeader2 = NormalizeHeader_FR(s)
End Function
Private Function NormalizeHeader3(ByVal s As String) As String
    NormalizeHeader3 = NormalizeHeader_FR(s)
End Function

Private Function ReplaceAccents_FR(ByVal s As String) As String
    Dim t As String
    t = s

    t = Replace(t, ChrW$(233), "e")
    t = Replace(t, ChrW$(232), "e")
    t = Replace(t, ChrW$(234), "e")
    t = Replace(t, ChrW$(235), "e")
    t = Replace(t, ChrW$(201), "E")
    t = Replace(t, ChrW$(200), "E")
    t = Replace(t, ChrW$(202), "E")
    t = Replace(t, ChrW$(203), "E")

    t = Replace(t, ChrW$(224), "a")
    t = Replace(t, ChrW$(226), "a")
    t = Replace(t, ChrW$(228), "a")
    t = Replace(t, ChrW$(192), "A")
    t = Replace(t, ChrW$(194), "A")
    t = Replace(t, ChrW$(196), "A")

    t = Replace(t, ChrW$(238), "i")
    t = Replace(t, ChrW$(239), "i")
    t = Replace(t, ChrW$(206), "I")
    t = Replace(t, ChrW$(207), "I")

    t = Replace(t, ChrW$(244), "o")
    t = Replace(t, ChrW$(246), "o")
    t = Replace(t, ChrW$(212), "O")
    t = Replace(t, ChrW$(214), "O")

    t = Replace(t, ChrW$(249), "u")
    t = Replace(t, ChrW$(251), "u")
    t = Replace(t, ChrW$(252), "u")
    t = Replace(t, ChrW$(217), "U")
    t = Replace(t, ChrW$(219), "U")
    t = Replace(t, ChrW$(220), "U")

    t = Replace(t, ChrW$(231), "c")
    t = Replace(t, ChrW$(199), "C")

    ReplaceAccents_FR = t
End Function

Private Function ReplaceAccents2(ByVal s As String) As String
    ReplaceAccents2 = ReplaceAccents_FR(s)
End Function
Private Function ReplaceAccents3(ByVal s As String) As String
    ReplaceAccents3 = ReplaceAccents_FR(s)
End Function

Private Function SanitizeLabel_FR(ByVal s As String) As String
    Dim t As String
    Dim i As Long
    Dim ch As String
    Dim code As Long

    t = ReplaceAccents_FR(CStr(s))
    t = Replace(t, "@", "")

    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        code = AscW(ch)
        If code >= 0 And code < 32 Then Mid$(t, i, 1) = " "
    Next i

    Do While InStr(1, t, "  ", vbBinaryCompare) > 0
        t = Replace(t, "  ", " ")
    Loop

    SanitizeLabel_FR = Trim$(t)
End Function

Private Function SanitizeLabel2(ByVal s As String) As String
    SanitizeLabel2 = SanitizeLabel_FR(s)
End Function
Private Function SanitizeLabel3(ByVal s As String) As String
    SanitizeLabel3 = SanitizeLabel_FR(s)
End Function

Private Sub SortStringArray(ByRef arr As Variant)
    Dim i As Long
    Dim j As Long
    Dim tmp As String

    On Error GoTo EH
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If CStr(arr(j)) < CStr(arr(i)) Then
                tmp = CStr(arr(i))
                arr(i) = CStr(arr(j))
                arr(j) = tmp
            End If
        Next j
    Next i
    Exit Sub
EH:
End Sub

Private Sub SortStringArray3(ByRef arr As Variant)
    SortStringArray arr
End Sub

Private Function KeepDigits3(ByVal s As String) As String
    KeepDigits3 = modUtils.KeepDigits(s)
End Function

Private Function FecBG_ArrayHasRows(ByVal arr As Variant) As Boolean
    FecBG_ArrayHasRows = BGCompil_ArrayHasRows(arr)
End Function

Private Function NzAny(ByVal v As Variant, ByVal fallback As Variant) As Variant
    If IsError(v) Then
        NzAny = fallback
    ElseIf IsNull(v) Then
        NzAny = fallback
    ElseIf IsEmpty(v) Then
        NzAny = fallback
    Else
        NzAny = v
    End If
End Function

Private Function Round2(ByVal d As Double) As Double
    Round2 = VBA.Round(d, 2)
End Function

' ============================================================
' 8. HELPERS CLASSIFICATION 401/411
' ============================================================

Private Sub FindFecAuxColumns(ByRef headers() As String, ByRef idxCompAuxNum As Long)
    ' Detecte l'index 0-base de la colonne CompAuxNum dans un tableau d'en-tetes.
    ' Retourne -1 si la colonne est absente.
    Dim i As Long
    idxCompAuxNum = -1
    For i = LBound(headers) To UBound(headers)
        If NormalizeHeader3(headers(i)) = "compauxnum" Then
            idxCompAuxNum = i
            Exit For
        End If
    Next i
End Sub

Private Sub Aux_Classify401_411ToDict(ByVal dict401aux As Object, ByVal dict411aux As Object, ByVal dictOut As Object)
    ' Parcourt les soldes cumules par auxiliaire (dict401aux, dict411aux) et les classe
    ' dans quatre comptes synthetiques ajoutes a dictOut.
    ' Convention : solde = debit - credit (positif = debiteur, negatif = crediteur).
    ' 401 crediteur (< 0) -> "4010" : Fournisseurs - centralisateur
    ' 401 debiteur  (> 0) -> "4011" : Fournisseurs debiteurs
    ' 411 debiteur  (> 0) -> "4110" : Clients - centralisateur
    ' 411 crediteur (< 0) -> "4111" : Clients crediteurs
    ' Les auxiliaires a solde nul (dans la tolerance) sont exclus.
    Const TOLERANCE As Double = 0.005
    Dim k As Variant
    Dim rec As Variant
    Dim auxSolde As Double
    Dim sum4010 As Double, sum4011 As Double
    Dim sum4110 As Double, sum4111 As Double
    Dim has4010 As Boolean, has4011 As Boolean
    Dim has4110 As Boolean, has4111 As Boolean

    On Error GoTo EH

    If Not dict401aux Is Nothing Then
        For Each k In dict401aux.keys
            rec = dict401aux(k)
            auxSolde = CDbl(rec(1))
            If Abs(auxSolde) >= TOLERANCE Then
                If auxSolde < 0 Then
                    sum4010 = sum4010 + auxSolde : has4010 = True
                ElseIf auxSolde > 0 Then
                    sum4011 = sum4011 + auxSolde : has4011 = True
                End If
            End If
        Next k
    End If

    If Not dict411aux Is Nothing Then
        For Each k In dict411aux.keys
            rec = dict411aux(k)
            auxSolde = CDbl(rec(1))
            If Abs(auxSolde) >= TOLERANCE Then
                If auxSolde > 0 Then
                    sum4110 = sum4110 + auxSolde : has4110 = True
                ElseIf auxSolde < 0 Then
                    sum4111 = sum4111 + auxSolde : has4111 = True
                End If
            End If
        Next k
    End If

    ' Injection des quatre comptes synthetiques dans le dict de sortie.
    ' Les cles "4010"/"4011"/"4110"/"4111" seront paddees a maxLen en aval
    ' par BGCompil_Compile via PadRightZeros.
    If has4010 Then Fec_Accumulate dictOut, "4010", "Fournisseurs - centralisateur", sum4010
    If has4011 Then Fec_Accumulate dictOut, "4011", "Fournisseurs debiteurs", sum4011
    If has4110 Then Fec_Accumulate dictOut, "4110", "Clients - centralisateur", sum4110
    If has4111 Then Fec_Accumulate dictOut, "4111", "Clients crediteurs", sum4111
    Exit Sub
EH:
    Debug.Print "Aux_Classify401_411ToDict error " & Err.Number & " : " & Err.Description
End Sub

Private Function Aux_IsSynthetic401_411(ByVal acc As String) As Boolean
    ' Retourne True si le compte est un synthetique genere par Balance_Normalize
    ' lors d'une execution precedente : prefixe 4010, 4011, 4110 ou 4111
    ' suivi uniquement de zeros (ou aucun caractere si longueur = 4).
    ' Cela evite qu'un compte synthetique soit reintegre comme auxiliaire
    ' et provoque un double comptage lors d'une reexecution.
    Dim prefix4 As String
    If Len(acc) < 4 Then Exit Function
    prefix4 = Left$(acc, 4)
    Select Case prefix4
        Case "4010", "4011", "4110", "4111"
            Aux_IsSynthetic401_411 = Aux_IsAllZeros(Mid$(acc, 5))
    End Select
End Function

Private Function Aux_IsAllZeros(ByVal s As String) As Boolean
    ' Retourne True si la chaine est vide ou ne contient que des '0'.
    ' Utilise par Aux_IsSynthetic401_411 pour identifier le suffixe d'un compte synthetique.
    Dim i As Long
    If Len(s) = 0 Then
        Aux_IsAllZeros = True
        Exit Function
    End If
    For i = 1 To Len(s)
        If Mid$(s, i, 1) <> "0" Then Exit Function
    Next i
    Aux_IsAllZeros = True
End Function
