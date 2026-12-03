Attribute VB_Name = "modDetailsBuilder"
' ============================================================
' modDetailsBuilder.bas
' Generation des onglets detailles dans wbOut
' Les montants proviennent du BG du wbOut (deja en valeurs, deja divises si KE)
' Meme traitement (BuildDetailFromBase) pour chaque feuille de base :
'   BS     -> BS_detail       ACTIF  -> ACTIF_detail    PASSIF -> PASSIF_detail
'   CDR    -> CDR_detail      SIG    -> SIG_detail
' Mise en page BS / ACTIF   : N en col E, N-1 en col F, Variation en col G
' Mise en page SIG          : N en col C, N-1 en col E, Variation en col G
' Mise en page PASSIF / CDR : N en col C, N-1 en col D, Variation en col E
' Le PDF part de ces onglets detailles (modExportPDF) : aucun onglet propre au PDF ici.
' ============================================================
Option Explicit

' Couleur des languettes des onglets detailles : Accentuation 2, plus clair 80 %.
Private Const DETAIL_TAB_TINT As Double = 0.8

Public Sub EnsureDetailedTabsGenerated(ByVal wbOut As Workbook)
    Build_Details_V5 wbOut
    ' Figer les valeurs des onglets detail (ConvertUsedRangeToValues)
    ConvertDetailToValues wbOut, "BS_detail"
    ConvertDetailToValues wbOut, "ACTIF_detail"
    ConvertDetailToValues wbOut, "PASSIF_detail"
    ConvertDetailToValues wbOut, "CDR_detail"
    ConvertDetailToValues wbOut, "SIG_detail"
End Sub

Private Sub ConvertDetailToValues(ByVal wbOut As Workbook, ByVal sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wbOut.Worksheets(sheetName)
    On Error GoTo 0
    If Not ws Is Nothing Then ConvertUsedRangeToValues ws
End Sub

' Titre de section du BS : "ACTIF", "ACTIF - en euros" ou "ACTIF" + saut de ligne + unite
' (formule ="ACTIF"&CHAR(10)&Param!B7). Seule la 1re ligne du texte est comparee.
Private Function FindBSSectionMarkerRow(ByVal ws As Worksheet, ByVal markerLabel As String) As Long
    Dim cell As Range
    Dim normalizedMarker As String
    Dim normalizedValue As String
    Dim normalizedFormula As String

    If ws Is Nothing Then Exit Function
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then Exit Function

    normalizedMarker = NormalizeBSSectionText(markerLabel)
    For Each cell In ws.UsedRange.Cells
        normalizedValue = NormalizeBSSectionText(CStr(cell.value))
        If normalizedValue = normalizedMarker _
           Or Left$(normalizedValue, Len(normalizedMarker & " - ")) = normalizedMarker & " - " _
           Or NormalizeBSSectionText(FirstTextLine(CStr(cell.value))) = normalizedMarker Then
            FindBSSectionMarkerRow = cell.Row
            Exit Function
        End If

        normalizedFormula = NormalizeBSSectionText(CStr(cell.Formula))
        If Len(normalizedFormula) > 0 Then
            If InStr(1, normalizedFormula, normalizedMarker, vbTextCompare) > 0 _
               And InStr(1, normalizedFormula, "PARAM!", vbTextCompare) > 0 _
               And InStr(1, normalizedFormula, "B7", vbTextCompare) > 0 Then
                FindBSSectionMarkerRow = cell.Row
                Exit Function
            End If
        End If
    Next cell
End Function

Private Function NormalizeBSSectionText(ByVal rawText As String) As String
    Dim txt As String

    txt = UCase$(Trim$(rawText))
    txt = Replace(txt, vbCr, " ")
    txt = Replace(txt, vbLf, " ")
    txt = Replace(txt, "'", "")
    txt = Replace(txt, ChrW$(160), " ")
    txt = Replace(txt, ChrW$(8239), " ")
    txt = Replace(txt, ChrW$(8364), "E")
    txt = Replace(txt, ChrW$(201), "E")
    txt = Replace(txt, ChrW$(200), "E")
    txt = Replace(txt, ChrW$(202), "E")
    txt = Replace(txt, ChrW$(203), "E")
    txt = Replace(txt, ChrW$(192), "A")
    txt = Replace(txt, ChrW$(194), "A")
    txt = Replace(txt, ChrW$(196), "A")
    txt = Replace(txt, ChrW$(206), "I")
    txt = Replace(txt, ChrW$(207), "I")
    txt = Replace(txt, ChrW$(212), "O")
    txt = Replace(txt, ChrW$(214), "O")
    txt = Replace(txt, ChrW$(217), "U")
    txt = Replace(txt, ChrW$(219), "U")
    txt = Replace(txt, ChrW$(220), "U")
    txt = Replace(txt, ChrW$(199), "C")

    Do While InStr(txt, "  ") > 0
        txt = Replace(txt, "  ", " ")
    Loop

    NormalizeBSSectionText = txt
End Function

' Premiere ligne d'un texte multi-lignes (coupe au 1er CR ou LF).
' Publique : egalement utilisee par modExportEngine.FindBSMarkerCell.
Public Function FirstTextLine(ByVal rawText As String) As String
    Dim p As Long
    p = InStr(1, rawText, vbLf)
    If InStr(1, rawText, vbCr) > 0 And (p = 0 Or InStr(1, rawText, vbCr) < p) Then p = InStr(1, rawText, vbCr)
    If p > 0 Then FirstTextLine = Left$(rawText, p - 1) Else FirstTextLine = rawText
End Function

Public Sub Build_Details_V5(ByVal wbOut As Workbook)
    Set gDetailRowRanges = CreateObject("Scripting.Dictionary")

    Dim wsBG As Worksheet
    On Error Resume Next
    Set wsBG = wbOut.Worksheets(SH_BG)
    On Error GoTo 0
    If wsBG Is Nothing Then Exit Sub

    Dim lastR As Long
    lastR = wsBG.Cells(wsBG.rows.count, "A").End(xlUp).Row
    If lastR < 2 Then Exit Sub

    Dim bgArr As Variant
    bgArr = wsBG.Range("A1:S" & lastR).value

    Dim mapBS As Object, mapSIG As Object
    Set mapBS = CreateObject("Scripting.Dictionary")
    Set mapSIG = CreateObject("Scripting.Dictionary")
    BuildPosteMaps bgArr, mapBS, mapSIG

    If SheetExists(wbOut, SH_BS) Then
        BuildDetailFromBase wbOut, SH_BS, "BS_detail", mapBS, True, LayoutBS()
    End If
    ' ACTIF / PASSIF / CDR : meme mise en page et meme mapping (Lvl3) que BS, mais une
    ' seule section par feuille : le signe est celui de la section correspondante du BS
    ' (Actif inchange, Passif et Compte de resultat x -1).
    If SheetExists(wbOut, "ACTIF") Then
        BuildDetailFromBase wbOut, "ACTIF", "ACTIF_detail", mapBS, True, LayoutBS(), ""
    End If
    ' PASSIF / CDR n'ont pas les colonnes Brut / Amort. : mise en page compacte.
    If SheetExists(wbOut, "PASSIF") Then
        BuildDetailFromBase wbOut, "PASSIF", "PASSIF_detail", mapBS, True, LayoutCompactFS(), "NEG1"
    End If
    If SheetExists(wbOut, "CDR") Then
        BuildDetailFromBase wbOut, "CDR", "CDR_detail", mapBS, True, LayoutCompactFS(), "NEG1"
    End If
    If SheetExists(wbOut, SH_SIG) Then
        BuildDetailFromBase wbOut, SH_SIG, "SIG_detail", mapSIG, False, LayoutSIG()
    End If
End Sub

' Colonnes des lignes comptes inserees : Array(col N, col N-1, col Variation).
Private Function LayoutBS() As Variant        ' BS, ACTIF : N en E, N-1 en F, Variation en G
    LayoutBS = Array(5, 6, 7)
End Function

Private Function LayoutSIG() As Variant       ' SIG : N en C, N-1 en E, Variation en G
    LayoutSIG = Array(3, 5, 7)
End Function

Private Function LayoutCompactFS() As Variant ' PASSIF, CDR : N en C, N-1 en D, Variation en E
    LayoutCompactFS = Array(3, 4, 5)
End Function

Private Sub BuildPosteMaps(ByVal bgArr As Variant, ByVal mapBS As Object, ByVal mapSIG As Object)
    ' Colonnes BG : A=Compte, B=Libelle, C=Solde N, D=Solde N-1
    ' Postes resolus par nom d'en-tete (ligne 1 de bgArr) : Lvl3 = N, Lvl3 = N1, SIG.
    Dim colLvl3N As Long, colLvl3N1 As Long, colSIG As Long
    colLvl3N = FindBGArrHeaderCol(bgArr, "Lvl3 = N")
    colLvl3N1 = FindBGArrHeaderCol(bgArr, "Lvl3 = N1")
    colSIG = FindBGArrHeaderCol(bgArr, "SIG")

    Dim r As Long
    Dim compte As String, lib As String
    Dim soldeN As Variant, soldeN1 As Variant
    Dim posteK As String, posteO As String, posteQ As String

    For r = 2 To UBound(bgArr, 1)
        compte = Trim$(CStr(bgArr(r, 1)))
        lib = Trim$(CStr(bgArr(r, 2)))
        soldeN = bgArr(r, 3)
        soldeN1 = bgArr(r, 4)
        posteK = Trim$(CStr(bgArr(r, colLvl3N)))
        posteO = Trim$(CStr(bgArr(r, colLvl3N1)))
        posteQ = Trim$(CStr(bgArr(r, colSIG)))

        If Len(posteK) > 0 Then AddMapEntry mapBS, posteK, compte, lib, soldeN, Empty, True, False
        If Len(posteO) > 0 Then AddMapEntry mapBS, posteO, compte, lib, Empty, soldeN1, False, True
        If Len(posteQ) > 0 Then AddMapEntry mapSIG, posteQ, compte, lib, soldeN, soldeN1, True, True
    Next r
End Sub

' Resout une colonne de l'onglet BG par nom d'en-tete (ligne 1 de bgArr = A1:S1).
Private Function FindBGArrHeaderCol(ByVal bgArr As Variant, ByVal headerName As String) As Long
    Dim c As Long, target As String
    target = modBalanceCreator.NormalizeHeader_FR(headerName)
    For c = 1 To UBound(bgArr, 2)
        If modBalanceCreator.NormalizeHeader_FR(CStr(bgArr(1, c))) = target Then
            FindBGArrHeaderCol = c
            Exit Function
        End If
    Next c
    Err.Raise vbObjectError + 160, "FindBGArrHeaderCol", _
        "En-tete BG '" & headerName & "' introuvable (A1:" & UBound(bgArr, 2) & "1)."
End Function

Private Sub AddMapEntry(ByVal mapPoste As Object, ByVal poste As String, _
                        ByVal compte As String, ByVal lib As String, _
                        ByVal nVal As Variant, ByVal n1Val As Variant, _
                        ByVal setN As Boolean, ByVal setN1 As Boolean)
    Dim key As String
    key = compte & "|" & lib
    Dim dict As Object
    If Not mapPoste.Exists(poste) Then
        Set dict = CreateObject("Scripting.Dictionary")
        mapPoste.Add poste, dict
    Else
        Set dict = mapPoste(poste)
    End If
    Dim entry As Variant
    If dict.Exists(key) Then
        entry = dict(key)
    Else
        entry = Array(compte, lib, Empty, Empty)
    End If
    If setN Then entry(2) = nVal
    If setN1 Then entry(3) = n1Val
    dict(key) = entry
End Sub

' layout : colonnes des lignes comptes (LayoutBS / LayoutSIG / LayoutCompactFS).
' fixedSignMode (optionnel, mise en page BS uniquement) : signe applique a toute la feuille
' au lieu d'etre deduit des sections ACTIF / PASSIF / COMPTE DE RESULTAT du BS.
Private Sub BuildDetailFromBase(ByVal wbOut As Workbook, ByVal baseSheetName As String, _
                                ByVal detailName As String, ByVal mapPoste As Object, ByVal isBS As Boolean, _
                                ByVal layout As Variant, Optional ByVal fixedSignMode As Variant)
    Dim wsBase As Worksheet, wsDetail As Worksheet
    Dim lastRow As Long, r As Long
    Dim poste As String
    Dim dictPoste As Object
    Dim signMode As String
    Dim rowPassif As Long, rowCDR As Long

    On Error Resume Next
    Set wsBase = wbOut.Worksheets(baseSheetName)
    On Error GoTo 0
    If wsBase Is Nothing Or mapPoste Is Nothing Then Exit Sub

    Application.DisplayAlerts = False
    DeleteSheetIfExists wbOut, detailName
    Application.DisplayAlerts = True

    wsBase.Copy After:=wbOut.Worksheets(wbOut.Worksheets.count)
    Set wsDetail = wbOut.Worksheets(wbOut.Worksheets.count)
    wsDetail.Name = detailName
    wsDetail.Cells.ClearOutline

    ' Figer les montants/soldes existants avant toute insertion de lignes detail.
    ' Les formules du modele copie ne seront plus recalculees lors des insertions ;
    ' les formules de variation ne seront appliquees qu'aux lignes inserees.
    ConvertUsedRangeToValues wsDetail

    ' Pour BS : pre-calculer les lignes de section AVANT toute insertion.
    ' Les marqueurs sont au-dessus de leurs postes ; les insertions (en dessous
    ' du poste courant) ne les decalent jamais. La comparaison reste valide
    ' tout au long de la boucle descendante.
    If isBS And IsMissing(fixedSignMode) Then
        rowPassif = FindBSSectionMarkerRow(wsDetail, "PASSIF")
        rowCDR = FindBSSectionMarkerRow(wsDetail, "COMPTE DE RESULTAT")
        If rowPassif = 0 Or rowCDR = 0 Then
            modKETrace.LogKE "WARN | sections PASSIF / COMPTE DE RESULTAT introuvables : signes Passif/CDR non inverses", _
                             "BuildDetailFromBase", detailName, wbOut.Name
        End If
    End If

    lastRow = wsDetail.Cells(wsDetail.rows.count, "B").End(xlUp).Row
    If lastRow < 1 Then Exit Sub

    For r = lastRow To 1 Step -1
        poste = Trim$(CStr(wsDetail.Cells(r, "B").value))
        If Len(poste) > 0 And mapPoste.Exists(poste) Then
            Set dictPoste = Nothing
            On Error Resume Next
            Set dictPoste = mapPoste(poste)
            On Error GoTo 0
            If Not dictPoste Is Nothing Then
                signMode = ""
                If isBS And Not IsMissing(fixedSignMode) Then
                    signMode = CStr(fixedSignMode)
                ElseIf isBS Then
                    If rowPassif > 0 And rowCDR > 0 Then
                        If r >= rowPassif And r < rowCDR Then
                            signMode = "NEG1"
                        ElseIf r >= rowCDR Then
                            signMode = "NEG1"
                        End If
                    End If
                Else
                    signMode = "NEG1"
                End If
                InsertDetailBlock wsDetail, r, dictPoste, layout, signMode
            End If
        End If
    Next r
End Sub

Private Sub InsertDetailBlock(ByVal ws As Worksheet, ByVal posteRow As Long, _
                              ByVal dict As Object, ByVal layout As Variant, _
                              Optional ByVal signMode As String = "")
    Dim cnt      As Long
    Dim firstRow As Long, lastRow As Long
    Dim outArr() As Variant
    Dim i As Long, k As Variant, entry As Variant
    Dim colN As Long, colN1 As Long, colVar As Long, outCols As Long

    If ws Is Nothing Or dict Is Nothing Then Exit Sub
    cnt = dict.count
    If cnt <= 0 Then Exit Sub
    colN = CLng(layout(0))
    colN1 = CLng(layout(1))
    colVar = CLng(layout(2))
    outCols = 6                                ' A:F, comme avant l'ajout des mises en page
    If colN > outCols Then outCols = colN
    If colN1 > outCols Then outCols = colN1

    On Error GoTo InsertEH
    firstRow = posteRow + 1
    lastRow = posteRow + cnt

    ' Sauvegarder la bordure superieure du sous-total AVANT insertion.
    ' Avant insertion, le sous-total est a firstRow. Apres, il sera a lastRow+1.
    ' On sauvegarde aussi la bordure basse du poste (separateur potentiel herite).
    Dim stStyle  As Variant, stColor As Long, stWeight As Variant
    On Error Resume Next
    stStyle = ws.rows(firstRow).Borders(xlEdgeTop).LineStyle
    stColor = ws.rows(firstRow).Borders(xlEdgeTop).Color
    stWeight = ws.rows(firstRow).Borders(xlEdgeTop).Weight
    On Error GoTo InsertEH

    ws.rows(firstRow & ":" & lastRow).Insert Shift:=xlDown
    ' Apres insertion : sous-total est desormais a lastRow+1

    ReDim outArr(1 To cnt, 1 To outCols)
    i = 0
    For Each k In dict.keys
        i = i + 1
        entry = dict(k)
        outArr(i, 2) = CStr(entry(0)) & " - " & CStr(entry(1))
        outArr(i, colN) = ApplySignMode(entry(2), signMode)
        outArr(i, colN1) = ApplySignMode(entry(3), signMode)
    Next k

    ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, outCols)).value = outArr
    ApplyDetailVariationFormulas ws, firstRow, lastRow, colN, colN1, colVar

    ' Nettoyer les bordures des lignes comptes inserees
    ' (ne touche pas la bordure basse de la derniere ligne inseree)
    ClearInsertedAccountRowBorders ws, firstRow, lastRow

    ' Restaurer la bordure superieure du sous-total (maintenant a lastRow+1)
    On Error Resume Next
    If Not IsError(stStyle) And CLng(stStyle) <> xlNone Then
        With ws.rows(lastRow + 1).Borders(xlEdgeTop)
            .LineStyle = stStyle
            .Color = stColor
            .Weight = stWeight
        End With
    End If
    On Error GoTo InsertEH

    ' Police des comptes inseres : 11,5 (le PDF pose ses propres tailles, voir modExportPDF).
    ws.rows(firstRow & ":" & lastRow).Font.Size = 11.5
    ws.rows(firstRow & ":" & lastRow).Font.Italic = True
    ' Decalage visuel : col B legèrement indentee par rapport au poste parent
    ws.Range(ws.Cells(firstRow, "B"), ws.Cells(lastRow, "B")).IndentLevel = 2
    ' Libelle de compte sur une seule ligne (le renvoi a la ligne herite du poste est retire).
    ws.Range(ws.Cells(firstRow, "B"), ws.Cells(lastRow, "B")).WrapText = False
    RegisterDetailRange ws, firstRow, lastRow
    ws.rows(firstRow & ":" & lastRow).Group
    Exit Sub

InsertEH:
    modKETrace.LogKE "WARN | sheet=" & ws.Name & " | row=" & posteRow & " | Err=" & Err.Number & " | " & Err.Description, "InsertDetailBlock"
    Err.Clear
End Sub

' Variation = N - N-1 (ex. BS : G = E - F ; SIG : G = C - E ; PASSIF / CDR : E = C - D).
Private Sub ApplyDetailVariationFormulas(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                                         ByVal colN As Long, ByVal colN1 As Long, ByVal colVar As Long)
    If ws Is Nothing Then Exit Sub
    If firstRow <= 0 Or lastRow < firstRow Then Exit Sub

    ws.Range(ws.Cells(firstRow, colVar), ws.Cells(lastRow, colVar)).FormulaR1C1 = _
        "=RC[" & CStr(colN - colVar) & "]-RC[" & CStr(colN1 - colVar) & "]"
End Sub

Private Sub ClearInsertedAccountRowBorders(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long)
    ' Efface les bordures des lignes de comptes inserees.
    ' Principe :
    '   - Supprime la bordure haute du bloc (haut de firstRow)
    '   - Supprime les separations internes entre lignes comptes (xlInsideHorizontal)
    '   - NE TOUCHE PAS xlEdgeBottom de lastRow : c est le separateur visuel
    '     avec le sous-total situe en dessous. Le restaurer explicitement est
    '     gere par InsertDetailBlock via la sauvegarde/restauration.
    On Error Resume Next
    ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 26)).Borders(xlEdgeTop).LineStyle = xlNone
    ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 26)).Borders(xlInsideHorizontal).LineStyle = xlNone
    On Error GoTo 0
End Sub

' Libelles des comptes detailles inseres (colonne B, forme "<numero> - <libelle>") sur une
' seule ligne : renvoi a la ligne retire puis hauteur de ligne reajustee. Agit sur les
' onglets "_detail" uniquement. Appelee par modExportEngine (avant repli des groupes).
' Retourne le nombre de libelles traites.
Public Function UnwrapDetailAccountLabels(ByVal ws As Worksheet) As Long
    Dim lastRow As Long
    Dim r As Long
    Dim arr As Variant
    Dim cell As Range

    If ws Is Nothing Then Exit Function
    If Len(ws.Name) <= Len(LEAD_DETAIL_SUFFIX) Then Exit Function
    If StrComp(Right$(ws.Name, Len(LEAD_DETAIL_SUFFIX)), LEAD_DETAIL_SUFFIX, vbTextCompare) <> 0 Then Exit Function

    On Error GoTo EH
    lastRow = ws.Cells(ws.rows.count, "B").End(xlUp).Row
    If lastRow < 1 Then Exit Function
    arr = ws.Range(ws.Cells(1, "B"), ws.Cells(lastRow, "B")).value
    If Not IsArray(arr) Then Exit Function

    For r = 1 To lastRow
        If IsDetailAccountLabel(arr(r, 1)) Then
            Set cell = ws.Cells(r, "B")
            If cell.WrapText <> False Then cell.WrapText = False
            If Not cell.EntireRow.Hidden Then cell.EntireRow.AutoFit
            UnwrapDetailAccountLabels = UnwrapDetailAccountLabels + 1
        End If
    Next r
    Exit Function
EH:
    modKETrace.LogKE "Erreur libelles sur une ligne : " & Err.Number & " - " & Err.Description, "UnwrapDetailAccountLabels", ws.Name, ws.Parent.Name
End Function

' "<compte> - <texte>" : forme ecrite par InsertDetailBlock / InsertLeadDetailBlock.
' Le numero de compte commence par un chiffre et ne contient pas d'espace (401, 401FOUR...).
Private Function IsDetailAccountLabel(ByVal v As Variant) As Boolean
    Dim s As String
    Dim p As Long

    If IsError(v) Or IsEmpty(v) Then Exit Function
    s = Trim$(CStr(v))
    p = InStr(1, s, " - ")
    If p <= 1 Then Exit Function
    If InStr(1, Left$(s, p - 1), " ") > 0 Then Exit Function
    IsDetailAccountLabel = (Left$(s, 1) Like "#")
End Function

Private Sub RegisterDetailRange(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    If gDetailRowRanges Is Nothing Then Set gDetailRowRanges = CreateObject("Scripting.Dictionary")
    Dim col As Collection
    If gDetailRowRanges.Exists(ws.Name) Then
        Set col = gDetailRowRanges(ws.Name)
    Else
        Set col = New Collection
        gDetailRowRanges.Add ws.Name, col
    End If
    col.Add Array(r1, r2)
End Sub

Private Function ApplySignMode(ByVal v As Variant, ByVal signMode As String) As Variant
    ' Applique la convention de signe au moment de l'ecriture dans outArr.
    ' "NEG1" = x -1 (Passif, SIG), "ABS" = valeur absolue (CDR), "" = inchange (Actif).
    If IsNumeric(v) And Not IsEmpty(v) Then
        Select Case signMode
            Case "NEG1": ApplySignMode = -CDbl(v)
            Case "ABS":  ApplySignMode = Abs(CDbl(v))
            Case Else:   ApplySignMode = v
        End Select
    Else
        ApplySignMode = v
    End If
End Function

Public Sub Finalize_DetailSheets(ByVal wbOut As Workbook)
    PlaceDetailSheetAfter wbOut, "BS_detail", SH_BS
    PlaceDetailSheetAfter wbOut, "SIG_detail", SH_SIG
    HideSheetByNameCI wbOut, SH_MAP
    ApplyDetailTabColors wbOut
End Sub

' Languette des onglets detailles generes. Seule la languette est modifiee.
'   - etats financiers (BS/ACTIF/PASSIF/CDR/SIG_detail) : Accentuation 2, eclaircie de 80 %.
'   - leads A..I : couleur du lead de base (vert olive, Accentuation 3 eclaircie de 80 %) ;
'     cette meme couleur est posee par defaut si le lead de base n'en a pas.
Private Sub ApplyDetailTabColors(ByVal wbOut As Workbook)
    Dim ws As Worksheet
    Dim nm As String

    If wbOut Is Nothing Then Exit Sub
    For Each ws In wbOut.Worksheets
        nm = UCase$(Trim$(ws.Name))
        Select Case nm
            Case "BS_DETAIL", "ACTIF_DETAIL", "PASSIF_DETAIL", "CDR_DETAIL", "SIG_DETAIL"
                SetDetailTabColor ws, xlThemeColorAccent2
            Case Else
                If IsLeadDetailSheetName(ws.Name) Then SetLeadDetailTabColor wbOut, ws
        End Select
    Next ws
End Sub

Private Sub SetLeadDetailTabColor(ByVal wbOut As Workbook, ByVal wsDetail As Worksheet)
    Dim ws As Worksheet
    Dim baseName As String

    baseName = Left$(Trim$(wsDetail.Name), Len(Trim$(wsDetail.Name)) - Len(LEAD_DETAIL_SUFFIX))
    For Each ws In wbOut.Worksheets
        If StrComp(Trim$(ws.Name), baseName, vbTextCompare) = 0 Then
            If ws.Tab.ColorIndex <> xlColorIndexNone Then
                CopySheetTabColor ws, wsDetail
                Exit Sub
            End If
            Exit For
        End If
    Next ws
    SetDetailTabColor wsDetail, xlThemeColorAccent3
End Sub

Private Sub SetDetailTabColor(ByVal ws As Worksheet, ByVal themeColor As XlThemeColor)
    On Error GoTo EH
    ws.Tab.ThemeColor = themeColor
    ws.Tab.TintAndShade = DETAIL_TAB_TINT
    Exit Sub
EH:
    modKETrace.LogKE "Couleur d'onglet impossible : " & Err.Number & " - " & Err.Description, "SetDetailTabColor", ws.Name, ws.Parent.Name
End Sub

Private Sub PlaceDetailSheetAfter(ByVal wbOut As Workbook, ByVal detailName As String, ByVal afterName As String)
    Dim wsDetail As Worksheet, wsAfter As Worksheet
    On Error Resume Next
    Set wsDetail = wbOut.Worksheets(detailName)
    Set wsAfter = wbOut.Worksheets(afterName)
    On Error GoTo 0
    If wsDetail Is Nothing Or wsAfter Is Nothing Then Exit Sub
    wsDetail.Move After:=wsAfter
End Sub
