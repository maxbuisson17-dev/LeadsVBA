Attribute VB_Name = "modLeadsDetailBuilder"
' ============================================================
' modLeadsDetailBuilder.bas
' Generation des onglets detailles A_detail .. I_detail dans wbOut,
' sur le meme principe que modDetailsBuilder (BS_detail / SIG_detail).
'
' Rattachement compte -> onglet lead : colonne SYNTH du BG.
' La valeur SYNTH est le libelle du poste ; on l'apparie avec la
' colonne B de chaque onglet lead A..I. Un onglet ne recupere donc
' que les postes qu'il contient reellement : aucune lettre n'est
' codee en dur, la repartition vient des modeles eux-memes.
'
' Disposition des lignes comptes inserees :
'   B = "compte - libelle"
'   C = Solde N
'   D = Solde N-1
'   E = variation      (formule = C - D)
'   F = variation %    (formule = E / D)
'
' Les montants proviennent du BG du wbOut (deja en valeurs) et sont repris
' tels quels (aucune division propre aux leads). Seul traitement propre aux
' leads (ni BS_detail ni SIG_detail ne sont concernes) :
'   - signe selon la classe du compte : voir GetAccountSignFactor
' ============================================================
Option Explicit

' Nom de la colonne BG qui porte le poste lead. Resolue par en-tete,
' jamais par lettre (cf. regle en tete de modDA_BG.bas).
Private Const LEAD_POSTE_HEADER As String = "SYNTH"

' Le suffixe des onglets detailles vit dans modGlobals (LEAD_DETAIL_SUFFIX) :
' il est partage avec les predicats de categorie utilises par modExportEngine.

' ============================================================
' CONVENTION DE SIGNE PAR CLASSE DE COMPTE (1er chiffre du numero)
' Le BG porte des soldes signes : debiteur positif, crediteur negatif.
' Les leads presentent tout en positif, donc :
'   classe 1 (capitaux)  : crediteur par nature -> * -1
'   classe 7 (produits)  : crediteur par nature -> * -1
'   classe 6 (charges)   : deja positif         -> inchange
'   autres classes (2,3,4,5) : inchangees, faute de regle definie.
' ============================================================
Private Function GetAccountSignFactor(ByVal compte As String) As Double
    Select Case Left$(Trim$(compte), 1)
        Case "1", "7"
            GetAccountSignFactor = -1#
        Case Else
            GetAccountSignFactor = 1#
    End Select
End Function

' ============================================================
' POINT D'ENTREE
' A appeler sur wbOut, apres EnsureDetailedTabsGenerated.
' ============================================================
Public Sub EnsureLeadDetailTabsGenerated(ByVal wbOut As Workbook)
    Dim wsBG    As Worksheet
    Dim bgArr   As Variant
    Dim mapLead As Object
    Dim ws      As Worksheet
    Dim targets As Collection
    Dim nm      As Variant

    If wbOut Is Nothing Then Exit Sub

    On Error Resume Next
    Set wsBG = wbOut.Worksheets(SH_BG)
    On Error GoTo 0
    If wsBG Is Nothing Then
        modKETrace.LogKE "WARN | onglet " & SH_BG & " absent de wbOut : aucun lead detaille genere.", _
                         "EnsureLeadDetailTabsGenerated"
        Exit Sub
    End If

    bgArr = ReadBGArray(wsBG)
    If IsEmpty(bgArr) Then Exit Sub

    Set mapLead = BuildLeadPosteMap(bgArr)
    If mapLead Is Nothing Then Exit Sub
    If mapLead.count = 0 Then
        modKETrace.LogKE "WARN | colonne " & LEAD_POSTE_HEADER & " vide dans BG : aucun lead detaille genere.", _
                         "EnsureLeadDetailTabsGenerated"
        Exit Sub
    End If

    ' Figer la liste des onglets lead AVANT de creer les copies,
    ' sinon la boucle For Each verrait les nouveaux onglets apparaitre.
    Set targets = New Collection
    For Each ws In wbOut.Worksheets
        If IsLeadLetterSheetName(ws.Name) Then targets.Add ws.Name
    Next ws

    If targets.count = 0 Then
        modKETrace.LogKE "WARN | aucun onglet lead A..I trouve dans wbOut.", _
                         "EnsureLeadDetailTabsGenerated"
        Exit Sub
    End If

    For Each nm In targets
        BuildOneLeadDetail wbOut, CStr(nm), mapLead
    Next nm
End Sub

' ============================================================
' LECTURE BG
' Borne dynamique sur la derniere colonne d'en-tete (pas de "A1:S" fige).
' ============================================================
Private Function ReadBGArray(ByVal wsBG As Worksheet) As Variant
    Dim lastR As Long, lastC As Long

    lastR = wsBG.Cells(wsBG.rows.count, "A").End(xlUp).Row
    If lastR < 2 Then Exit Function

    lastC = wsBG.Cells(1, wsBG.Columns.count).End(xlToLeft).Column
    If lastC < 1 Then Exit Function

    ReadBGArray = wsBG.Range(wsBG.Cells(1, 1), wsBG.Cells(lastR, lastC)).value
End Function

' ============================================================
' CARTE poste SYNTH -> { "compte|libelle" -> Array(compte, libelle, N, N-1) }
' ============================================================
Private Function BuildLeadPosteMap(ByVal bgArr As Variant) As Object
    Dim colSynth As Long
    Dim mapLead  As Object
    Dim r        As Long
    Dim poste    As String, compte As String, lib As String

    colSynth = FindBGArrHeaderCol(bgArr, LEAD_POSTE_HEADER)
    If colSynth = 0 Then
        modKETrace.LogKE "WARN | en-tete BG '" & LEAD_POSTE_HEADER & "' introuvable.", "BuildLeadPosteMap"
        Exit Function
    End If

    Set mapLead = CreateObject("Scripting.Dictionary")

    For r = 2 To UBound(bgArr, 1)
        compte = SafeStr(bgArr(r, 1))
        lib = SafeStr(bgArr(r, 2))
        poste = SafeStr(bgArr(r, colSynth))
        If Len(poste) > 0 And Len(compte) > 0 Then
            AddLeadEntry mapLead, poste, compte, lib, bgArr(r, 3), bgArr(r, 4)
        End If
    Next r

    Set BuildLeadPosteMap = mapLead
End Function

Private Sub AddLeadEntry(ByVal mapLead As Object, ByVal poste As String, _
                         ByVal compte As String, ByVal lib As String, _
                         ByVal nVal As Variant, ByVal n1Val As Variant)
    Dim dict As Object
    Dim key  As String

    If Not mapLead.Exists(poste) Then
        Set dict = CreateObject("Scripting.Dictionary")
        mapLead.Add poste, dict
    Else
        Set dict = mapLead(poste)
    End If

    key = compte & "|" & lib
    dict(key) = Array(compte, lib, NumOrEmpty(nVal), NumOrEmpty(n1Val))
End Sub

' Resout une colonne BG par nom d'en-tete normalise. 0 si absente.
Private Function FindBGArrHeaderCol(ByVal bgArr As Variant, ByVal headerName As String) As Long
    Dim c As Long, target As String

    target = modBalanceCreator.NormalizeHeader_FR(headerName)
    For c = 1 To UBound(bgArr, 2)
        If modBalanceCreator.NormalizeHeader_FR(SafeStr(bgArr(1, c))) = target Then
            FindBGArrHeaderCol = c
            Exit Function
        End If
    Next c
End Function

' CStr defensif : une cellule en erreur (#VALEUR! ...) ne doit jamais
' faire tomber la generation, elle est traitee comme une chaine vide.
Private Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    SafeStr = Trim$(CStr(v))
End Function

Private Function NumOrEmpty(ByVal v As Variant) As Variant
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then NumOrEmpty = CDbl(v)
End Function

' ============================================================
' CONSTRUCTION D'UN ONGLET LEAD DETAILLE
' ============================================================
Private Sub BuildOneLeadDetail(ByVal wbOut As Workbook, ByVal leadName As String, ByVal mapLead As Object)
    Dim wsBase   As Worksheet, wsDetail As Worksheet
    Dim detailNm As String
    Dim lastRow  As Long, r As Long
    Dim poste    As String
    Dim dictPoste As Object

    On Error GoTo EH

    Set wsBase = wbOut.Worksheets(leadName)
    detailNm = BuildDetailSheetName(leadName)

    Application.DisplayAlerts = False
    DeleteSheetIfExists wbOut, detailNm
    Application.DisplayAlerts = True

    wsBase.Copy After:=wbOut.Worksheets(wbOut.Worksheets.count)
    Set wsDetail = wbOut.Worksheets(wbOut.Worksheets.count)
    wsDetail.name = detailNm
    wsDetail.Cells.ClearOutline

    ' Figer les montants du modele avant toute insertion : les formules
    ' existantes ne doivent pas se recalculer au fil des decalages de lignes.
    ConvertUsedRangeToValues wsDetail

    lastRow = wsDetail.Cells(wsDetail.rows.count, "B").End(xlUp).Row
    If lastRow < 1 Then GoTo CleanExit

    ' Parcours descendant : les insertions ne decalent jamais les lignes
    ' encore a traiter.
    For r = lastRow To 1 Step -1
        poste = Trim$(CStr(wsDetail.Cells(r, "B").value))
        If Len(poste) > 0 Then
            If mapLead.Exists(poste) Then
                Set dictPoste = Nothing
                On Error Resume Next
                Set dictPoste = mapLead(poste)
                On Error GoTo EH
                If Not dictPoste Is Nothing Then
                    InsertLeadDetailBlock wsDetail, r, dictPoste
                End If
            End If
        End If
    Next r

    PlaceSheetAfter wbOut, detailNm, leadName

CleanExit:
    Exit Sub
EH:
    modKETrace.LogKE "WARN | lead=" & leadName & " | Err=" & Err.Number & " | " & Err.Description, _
                     "BuildOneLeadDetail"
    Err.Clear
    Resume CleanExit
End Sub

' ============================================================
' INSERTION DU BLOC DE COMPTES SOUS UN POSTE
' ============================================================
Private Sub InsertLeadDetailBlock(ByVal ws As Worksheet, ByVal posteRow As Long, _
                                  ByVal dict As Object)
    Dim cnt      As Long
    Dim firstRow As Long, lastRow As Long
    Dim outArr() As Variant
    Dim i        As Long
    Dim k        As Variant, entry As Variant
    Dim signFactor As Double
    Dim stStyle  As Variant, stColor As Long, stWeight As Variant

    If ws Is Nothing Or dict Is Nothing Then Exit Sub
    cnt = dict.count
    If cnt <= 0 Then Exit Sub

    On Error GoTo InsertEH

    firstRow = posteRow + 1
    lastRow = posteRow + cnt

    ' Sauvegarde de la bordure haute du sous-total (a firstRow avant insertion,
    ' a lastRow + 1 apres).
    On Error Resume Next
    stStyle = ws.rows(firstRow).Borders(xlEdgeTop).LineStyle
    stColor = ws.rows(firstRow).Borders(xlEdgeTop).Color
    stWeight = ws.rows(firstRow).Borders(xlEdgeTop).Weight
    On Error GoTo InsertEH

    ws.rows(firstRow & ":" & lastRow).Insert Shift:=xlDown

    ' B:D = libelle, Solde N, Solde N-1
    ReDim outArr(1 To cnt, 1 To 3)
    i = 0
    For Each k In dict.keys
        i = i + 1
        entry = dict(k)
        signFactor = GetAccountSignFactor(CStr(entry(0)))
        outArr(i, 1) = CStr(entry(0)) & " - " & CStr(entry(1))
        outArr(i, 2) = SignLeadAmount(entry(2), signFactor)
        outArr(i, 3) = SignLeadAmount(entry(3), signFactor)
    Next k

    ws.Range(ws.Cells(firstRow, "B"), ws.Cells(lastRow, "D")).value = outArr

    ' E = variation, F = variation %
    ApplyLeadVariationFormulas ws, firstRow, lastRow

    ClearInsertedRowBorders ws, firstRow, lastRow

    On Error Resume Next
    If Not IsError(stStyle) Then
        If CLng(stStyle) <> xlNone Then
            With ws.rows(lastRow + 1).Borders(xlEdgeTop)
                .LineStyle = stStyle
                .Color = stColor
                .Weight = stWeight
            End With
        End If
    End If
    On Error GoTo InsertEH

    ' Police 11 (et non 11,5 comme BS_detail / SIG_detail) : les lignes comptes
    ' des leads se distinguent volontairement des autres tableaux detailles.
    With ws.rows(firstRow & ":" & lastRow)
        .Font.Size = 11
        .Font.Italic = True
    End With
    ws.Range(ws.Cells(firstRow, "B"), ws.Cells(lastRow, "B")).IndentLevel = 2
    ' Libelle de compte sur une seule ligne (le renvoi a la ligne herite du poste est retire).
    ws.Range(ws.Cells(firstRow, "B"), ws.Cells(lastRow, "B")).WrapText = False
    ws.rows(firstRow & ":" & lastRow).Group
    Exit Sub

InsertEH:
    modKETrace.LogKE "WARN | sheet=" & ws.name & " | row=" & posteRow & " | Err=" & Err.Number & " | " & Err.Description, _
                     "InsertLeadDetailBlock"
    Err.Clear
End Sub

Private Sub ApplyLeadVariationFormulas(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long)
    If ws Is Nothing Then Exit Sub
    If firstRow <= 0 Or lastRow < firstRow Then Exit Sub

    ' E = C - D
    ws.Range(ws.Cells(firstRow, "E"), ws.Cells(lastRow, "E")).FormulaR1C1 = "=RC[-2]-RC[-1]"

    ' F = E / D  (IFERROR neutralise le cas N-1 = 0)
    ' Variante signee si besoin : "=IFERROR(RC[-1]/ABS(RC[-2]),"""")"
    With ws.Range(ws.Cells(firstRow, "F"), ws.Cells(lastRow, "F"))
        .FormulaR1C1 = "=IFERROR(RC[-1]/RC[-2],"""")"
        .NumberFormat = "0.0%"
    End With
End Sub

Private Sub ClearInsertedRowBorders(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long)
    ' Efface la bordure haute du bloc et les separations internes.
    ' Ne touche pas xlEdgeBottom de lastRow : separateur avec le sous-total.
    On Error Resume Next
    ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 26)).Borders(xlEdgeTop).LineStyle = xlNone
    ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 26)).Borders(xlInsideHorizontal).LineStyle = xlNone
    On Error GoTo 0
End Sub

' Signe selon la classe du compte ; montant repris tel quel (aucune division).
Private Function SignLeadAmount(ByVal v As Variant, ByVal signFactor As Double) As Variant
    If IsEmpty(v) Then Exit Function
    If Not IsNumeric(v) Then
        SignLeadAmount = v
        Exit Function
    End If
    SignLeadAmount = CDbl(v) * signFactor
End Function

' ============================================================
' HELPERS NOMMAGE / PLACEMENT
' ============================================================
' "A" -> "A_detail", "Lead B" -> "Lead B_detail". Tronque a 31 caracteres.
Private Function BuildDetailSheetName(ByVal leadName As String) As String
    Dim nm As String
    nm = leadName & LEAD_DETAIL_SUFFIX
    If Len(nm) > 31 Then
        nm = Left$(leadName, 31 - Len(LEAD_DETAIL_SUFFIX)) & LEAD_DETAIL_SUFFIX
    End If
    BuildDetailSheetName = nm
End Function

Private Sub PlaceSheetAfter(ByVal wbOut As Workbook, ByVal moveName As String, ByVal afterName As String)
    Dim wsMove As Worksheet, wsAfter As Worksheet
    On Error Resume Next
    Set wsMove = wbOut.Worksheets(moveName)
    Set wsAfter = wbOut.Worksheets(afterName)
    On Error GoTo 0
    If wsMove Is Nothing Or wsAfter Is Nothing Then Exit Sub
    wsMove.Move After:=wsAfter
End Sub
