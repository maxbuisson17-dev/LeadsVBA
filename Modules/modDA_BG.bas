Attribute VB_Name = "modDA_BG"
' ============================================================
' modDA_BG.bas
' Acces donnees - feuille BG (lecture/ecriture)
' Le lien BG <-> Mapping se fait par NOM D'EN-TETE (voir GetBGMapTable),
' jamais par lettre de colonne ni index numerique code en dur.
' ============================================================
Option Explicit

' ============================================================
' TABLE DE CORRESPONDANCE BG <-> MAPPING (declarative, pilote tout le calcul)
' Seul endroit a modifier si la structure des colonnes evolue.
' ============================================================
Private Enum eBGMapPilot
    pbNone  ' aucune colonne pilote : meme colonne Mapping quel que soit le signe
    pbN     ' pilote par le signe du solde N
    pbN1    ' pilote par le signe du solde N-1
End Enum

Private Type tBGMapEntry
    BGHeader     As String   ' en-tete cible dans BG (colonnes J:S)
    Pilot        As eBGMapPilot
    MapHeaderPos As String   ' en-tete Mapping si solde pilote > 0
    MapHeaderNeg As String   ' en-tete Mapping si solde pilote <= 0
End Type

' Regle du solde nul (cf. spec 4.3) : si un seul des deux soldes est non nul,
' le classement (Lvl1/Lvl3/Sens) de l'exercice non nul est recopie sur l'autre exercice.
' Desactiver ici uniquement pour un diagnostic ponctuel.
Private Const APPLY_ZERO_BALANCE_REALIGNMENT As Boolean = True

Private Function GetBGMapTable() As tBGMapEntry()
    Dim t(1 To 10) As tBGMapEntry
    t(1) = MakeMapEntry("Lvl1 = N", pbN, "Lvl1 = D", "Lvl1 = C")
    t(2) = MakeMapEntry("Lvl3 = N", pbN, "Lvl3 = D", "Lvl3 = C")
    t(3) = MakeMapEntry("Sens = N", pbNone, "Sens", "Sens")
    t(4) = MakeMapEntry("Lvl1 = N1", pbN1, "Lvl1 = D", "Lvl1 = C")
    t(5) = MakeMapEntry("Lvl3 = N1", pbN1, "Lvl3 = D", "Lvl3 = C")
    t(6) = MakeMapEntry("Sens = N1", pbNone, "Sens", "Sens")
    t(7) = MakeMapEntry("SIG", pbNone, "SIG", "SIG")
    t(8) = MakeMapEntry("CAF", pbNone, "CAF", "CAF")
    t(9) = MakeMapEntry("BFR", pbN, "BFR = D", "BFR = C")
    t(10) = MakeMapEntry("SYNTH", pbNone, "SYNTH", "SYNTH")
    GetBGMapTable = t
End Function

Private Function MakeMapEntry(ByVal bgHeader As String, ByVal pilot As eBGMapPilot, _
                               ByVal mapHeaderPos As String, ByVal mapHeaderNeg As String) As tBGMapEntry
    Dim e As tBGMapEntry
    e.BGHeader = bgHeader
    e.Pilot = pilot
    e.MapHeaderPos = mapHeaderPos
    e.MapHeaderNeg = mapHeaderNeg
    MakeMapEntry = e
End Function

Private Function FindMapTableIndex(ByRef mapTable() As tBGMapEntry, ByVal bgHeader As String) As Long
    Dim k As Long
    For k = LBound(mapTable) To UBound(mapTable)
        If StrComp(mapTable(k).BGHeader, bgHeader, vbTextCompare) = 0 Then
            FindMapTableIndex = k
            Exit Function
        End If
    Next k
    Err.Raise vbObjectError + 152, "FindMapTableIndex", _
        "En-tete '" & bgHeader & "' absent de GetBGMapTable (incoherence interne)."
End Function

' ============================================================
' RESOLUTION PAR NOM D'EN-TETE
' ============================================================
Private Function BuildHeaderIndex(ByVal ws As Worksheet, ByVal raiseOnDuplicate As Boolean, ByVal sheetLabel As String) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < 1 Then lastCol = 1

    Dim c As Long, raw As String, key As String
    For c = 1 To lastCol
        raw = CStr(ws.Cells(1, c).Value)
        If Len(Trim$(raw)) > 0 Then
            key = modBalanceCreator.NormalizeHeader_FR(raw)
            If dict.Exists(key) Then
                If raiseOnDuplicate Then
                    Err.Raise vbObjectError + 150, "BuildHeaderIndex", _
                        "En-tete en double dans l'onglet " & sheetLabel & " : '" & raw & "'."
                End If
            Else
                dict.Add key, c
            End If
        End If
    Next c

    Set BuildHeaderIndex = dict
End Function

Private Function RequireHeaderCol(ByVal dict As Object, ByVal headerName As String, ByVal sheetLabel As String) As Long
    Dim key As String
    key = modBalanceCreator.NormalizeHeader_FR(headerName)
    If Not dict.Exists(key) Then
        Err.Raise vbObjectError + 151, "RequireHeaderCol", _
            "En-tete '" & headerName & "' introuvable dans l'onglet " & sheetLabel & "."
    End If
    RequireHeaderCol = dict(key)
End Function

' Ecrit les en-tetes exacts de la structure cible sur la ligne 1 de BG,
' uniquement dans les cellules vides (n'ecrase jamais un en-tete existant).
Private Sub EnsureBGHeaderRow(ByVal wsBG As Worksheet)
    Dim headers As Variant
    headers = Array("Compte", "Libell" & ChrW$(233), "Solde N", "Solde N-1", _
                     "Gauche #1", "Gauche #2", "Gauche #3", "Gauche #4", "Gauche #5", _
                     "Lvl1 = N", "Lvl3 = N", "Sens = N", _
                     "Lvl1 = N1", "Lvl3 = N1", "Sens = N1", _
                     "SIG", "CAF", "BFR", "SYNTH")
    Dim c As Long
    For c = LBound(headers) To UBound(headers)
        If Len(Trim$(CStr(wsBG.Cells(1, c + 1).Value))) = 0 Then
            wsBG.Cells(1, c + 1).Value = headers(c)
        End If
    Next c
End Sub

Public Sub ImportIntoBG_FromFullData()
    Dim wsBG As Worksheet: Set wsBG = ThisWorkbook.Worksheets(SH_BG)
    If IsEmpty(gFullData) Then Err.Raise vbObjectError + 100, , "Aucune donnee a importer : gFullData est vide."
    If Not IsArray(gFullData) Then Err.Raise vbObjectError + 101, , "Aucune donnee a importer : gFullData n'est pas un tableau."
    Dim n As Long, m As Long
    n = UBound(gFullData, 1)
    m = UBound(gFullData, 2)
    If n <= 0 Then Err.Raise vbObjectError + 102, , "Aucune donnee a importer (0 ligne)."
    If m < 4 Then Err.Raise vbObjectError + 104, , "4 colonnes attendues (A:D), trouve " & m & "."
    Dim arr As Variant
    arr = gFullData
    ' Normaliser comptes => digits only puis nombre (attention: si comptes tr?s longs, Double peut arrondir)
    Dim i As Long, raw As String, digits As String
    For i = 1 To n
        raw = CStr(arr(i, 1))
        digits = KeepDigits(raw)
        If digits = "" Then
            Err.Raise vbObjectError + 120, , "Compte invalide a la ligne " & i & " : '" & raw & "' (aucun chiffre detecte)."
        End If
        ' On garde en texte si trop long, mais ton template BG utilise GAUCHE() sur A => OK m?me en texte
        arr(i, 1) = digits
    Next i

    EnsureBGHeaderRow wsBG   ' Garantit les en-tetes A:S de la structure cible (n'ecrase jamais un en-tete existant).

    Dim oldLastRow As Long
    Dim clearLastRow As Long
    Dim lastRow As Long

    lastRow = BG_FIRST_ROW + n - 1

    On Error Resume Next
    oldLastRow = wsBG.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    If oldLastRow < BG_FIRST_ROW Then oldLastRow = BG_FIRST_ROW - 1
    On Error GoTo 0

    clearLastRow = IIf(oldLastRow > lastRow, oldLastRow, lastRow)

    ' Borne dynamique : derniere colonne d'en-tete reellement presente (plus de constante 19).
    Dim lastHeaderCol As Long
    lastHeaderCol = wsBG.Cells(1, wsBG.Columns.Count).End(xlToLeft).Column
    If lastHeaderCol < COL_I Then lastHeaderCol = COL_I

    Application.ScreenUpdating = False
    wsBG.Range(wsBG.Cells(BG_FIRST_ROW, COL_A), wsBG.Cells(wsBG.Rows.Count, COL_D)).ClearContents
    If clearLastRow >= BG_FIRST_ROW Then
        wsBG.Range(wsBG.Cells(BG_FIRST_ROW, COL_E), wsBG.Cells(clearLastRow, lastHeaderCol)).ClearContents
    End If

    wsBG.Range(wsBG.Cells(BG_FIRST_ROW, COL_A), wsBG.Cells(lastRow, COL_D)).value = arr
    ' A en texte num?rique (?vite arrondis)
    With wsBG.Range(wsBG.Cells(BG_FIRST_ROW, COL_A), wsBG.Cells(lastRow, COL_A))
        .NumberFormat = "@"
    End With

    ' Formule ecrite en une fois sur toute la plage (references relatives ajustees par
    ' Excel) : pas de presse-papiers, fonctionne sur la feuille BG masquee.
    wsBG.Range("E" & BG_FIRST_ROW & ":E" & lastRow).FormulaLocal = "=GAUCHE($A" & BG_FIRST_ROW & ";1)"
    wsBG.Range("E" & BG_FIRST_ROW & ":E" & lastRow).value = wsBG.Range("E" & BG_FIRST_ROW & ":E" & lastRow).value
    wsBG.Range("E" & BG_FIRST_ROW & ":E" & lastRow).NumberFormat = "0"

    ' F:I = 2..5 premiers chiffres
    wsBG.Range("F" & BG_FIRST_ROW & ":F" & lastRow).FormulaLocal = "=GAUCHE($A" & BG_FIRST_ROW & ";2)"
    wsBG.Range("G" & BG_FIRST_ROW & ":G" & lastRow).FormulaLocal = "=GAUCHE($A" & BG_FIRST_ROW & ";3)"
    wsBG.Range("H" & BG_FIRST_ROW & ":H" & lastRow).FormulaLocal = "=GAUCHE($A" & BG_FIRST_ROW & ";4)"
    wsBG.Range("I" & BG_FIRST_ROW & ":I" & lastRow).FormulaLocal = "=GAUCHE($A" & BG_FIRST_ROW & ";5)"
    Dim rngFI As Range
    Set rngFI = wsBG.Range(wsBG.Cells(BG_FIRST_ROW, COL_F), wsBG.Cells(lastRow, COL_I))
    rngFI.value = rngFI.value
    rngFI.NumberFormat = "0"
    rngFI.value = wsBG.Evaluate("IF(" & rngFI.Address & "<>""""," & rngFI.Address & "*1,"""")")

    InjectMappingFormulas_BG
    Application.ScreenUpdating = True
    ' Etape qui precede toujours frmLeadMeta (tous les chemins d'import) : fond EasYFS.
    modExportEngine.ShowSourceHome
End Sub

Public Sub InjectMappingFormulas_BG()
    On Error GoTo EH

    Dim wsBG As Worksheet
    Set wsBG = ThisWorkbook.Worksheets(SH_BG)

    Dim lastRow As Long
    lastRow = wsBG.Cells(wsBG.rows.Count, "A").End(xlUp).Row
    If lastRow < BG_FIRST_ROW Then Exit Sub

    ' Garantir que E est remplie (fallback si appel standalone)
    If Len(Trim$(CStr(wsBG.Cells(BG_FIRST_ROW, "E").value))) = 0 Then
        wsBG.Range("E" & BG_FIRST_ROW & ":E" & lastRow).FormulaLocal = "=GAUCHE($A" & BG_FIRST_ROW & ";1)"
        With wsBG.Range("E" & BG_FIRST_ROW & ":E" & lastRow)
            .value = .value
            .NumberFormat = "0"
        End With
    End If

    ' --- 1. Index des en-tetes BG (cascade Gauche #1..#5 + colonnes de sortie J:S) ---
    Dim bgIdx As Object
    Set bgIdx = BuildHeaderIndex(wsBG, True, SH_BG)

    Dim colGauche(1 To 5) As Long
    Dim g As Long
    For g = 1 To 5
        colGauche(g) = RequireHeaderCol(bgIdx, "Gauche #" & g, SH_BG)
    Next g

    Dim mapTable() As tBGMapEntry
    mapTable = GetBGMapTable()

    Dim outCol() As Long
    ReDim outCol(LBound(mapTable) To UBound(mapTable))
    Dim k As Long
    For k = LBound(mapTable) To UBound(mapTable)
        outCol(k) = RequireHeaderCol(bgIdx, mapTable(k).BGHeader, SH_BG)
    Next k

    ' Indices (dans mapTable) des trois paires N / N-1 concernees par la regle du solde nul.
    Dim idxLvl1N As Long, idxLvl3N As Long, idxSensN As Long
    Dim idxLvl1N1 As Long, idxLvl3N1 As Long, idxSensN1 As Long
    idxLvl1N = FindMapTableIndex(mapTable, "Lvl1 = N")
    idxLvl3N = FindMapTableIndex(mapTable, "Lvl3 = N")
    idxSensN = FindMapTableIndex(mapTable, "Sens = N")
    idxLvl1N1 = FindMapTableIndex(mapTable, "Lvl1 = N1")
    idxLvl3N1 = FindMapTableIndex(mapTable, "Lvl3 = N1")
    idxSensN1 = FindMapTableIndex(mapTable, "Sens = N1")

    ' --- 2. Charger Mapping en memoire, index de ses en-tetes ---
    Dim wsMap As Worksheet
    Set wsMap = ThisWorkbook.Worksheets(SH_MAP)

    ' Derniere ligne REELLE de Mapping, toutes colonnes confondues : la colonne des racines
    ' ("Compte") est resolue par en-tete et n'est pas forcement A. Borner sur A tronquait
    ' Mapping des que A s'arretait avant la fin du tableau : tous les comptes dont la racine
    ' se trouvait plus bas (69x, 7x...) restaient sans mapping.
    Dim mapLastRow As Long
    mapLastRow = GetLastUsedRowSafe(wsMap)

    Dim mapLastCol As Long
    mapLastCol = wsMap.Cells(1, wsMap.Columns.Count).End(xlToLeft).Column

    If mapLastRow < 2 Then
        ' Mapping vide : effacer toutes les colonnes de sortie et sortir
        For k = LBound(outCol) To UBound(outCol)
            wsBG.Range(wsBG.Cells(BG_FIRST_ROW, outCol(k)), wsBG.Cells(lastRow, outCol(k))).ClearContents
        Next k
        Exit Sub
    End If

    Dim mapIdx As Object
    Set mapIdx = BuildHeaderIndex(wsMap, True, SH_MAP)

    Dim mapColRoot As Long
    mapColRoot = RequireHeaderCol(mapIdx, "Compte", SH_MAP)
    modKETrace.LogKE "Mapping lu jusqu'a la ligne " & mapLastRow & " (colonne Compte = " & mapColRoot & ")", "InjectMappingFormulas_BG"

    Dim mapColPos() As Long, mapColNeg() As Long
    ReDim mapColPos(LBound(mapTable) To UBound(mapTable))
    ReDim mapColNeg(LBound(mapTable) To UBound(mapTable))
    For k = LBound(mapTable) To UBound(mapTable)
        mapColPos(k) = RequireHeaderCol(mapIdx, mapTable(k).MapHeaderPos, SH_MAP)
        If StrComp(mapTable(k).MapHeaderPos, mapTable(k).MapHeaderNeg, vbTextCompare) = 0 Then
            mapColNeg(k) = mapColPos(k)
        Else
            mapColNeg(k) = RequireHeaderCol(mapIdx, mapTable(k).MapHeaderNeg, SH_MAP)
        End If
    Next k

    Dim mapArr As Variant
    mapArr = wsMap.Range(wsMap.Cells(1, 1), wsMap.Cells(mapLastRow, mapLastCol)).value

    ' --- 3. Dictionnaire : racine Mapping (col "Compte") -> ligne, 1ere occurrence, doublons journalises ---
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1  ' vbTextCompare

    Dim r As Long, mapKey As String
    For r = 2 To mapLastRow
        mapKey = Trim$(CStr(mapArr(r, mapColRoot)))
        If mapKey <> "" Then
            If dict.Exists(mapKey) Then
                modKETrace.LogKE "WARN | Racine Mapping en doublon (1ere occurrence conservee) : '" & mapKey & "' | ligne=" & r, "InjectMappingFormulas_BG"
            Else
                dict(mapKey) = r
            End If
        End If
    Next r

    ' --- 4. Lire soldes C/D et les 5 niveaux de troncature de BG en memoire ---
    Dim nRows As Long
    nRows = lastRow - BG_FIRST_ROW + 1

    Dim bgC As Variant: bgC = wsBG.Range(wsBG.Cells(BG_FIRST_ROW, 3), wsBG.Cells(lastRow, 3)).value
    Dim bgD As Variant: bgD = wsBG.Range(wsBG.Cells(BG_FIRST_ROW, 4), wsBG.Cells(lastRow, 4)).value

    Dim bgG(1 To 5) As Variant
    For g = 1 To 5
        bgG(g) = wsBG.Range(wsBG.Cells(BG_FIRST_ROW, colGauche(g)), wsBG.Cells(lastRow, colGauche(g))).value
    Next g

    ' --- 5. Calcul, une colonne de sortie par entree de mapTable ---
    Dim outArr As Variant
    ReDim outArr(1 To nRows, LBound(mapTable) To UBound(mapTable))

    Dim mx As Long: mx = UBound(mapArr, 2)
    Dim i As Long, kk As String
    Dim unmappedCount As Long

    For i = 1 To nRows
        Dim valC As Double, valD As Double
        valC = 0: valD = 0
        If IsNumeric(bgC(i, 1)) Then valC = CDbl(bgC(i, 1))
        If IsNumeric(bgD(i, 1)) Then valD = CDbl(bgD(i, 1))

        ' Cascade Gauche #5 -> Gauche #1 (le plus precis d'abord)
        Dim bestRow As Long
        bestRow = 0
        For g = 5 To 1 Step -1
            kk = Trim$(CStr(bgG(g)(i, 1)))
            If kk <> "" And dict.Exists(kk) Then
                bestRow = dict(kk)
                Exit For
            End If
        Next g

        If bestRow = 0 Then
            For k = LBound(mapTable) To UBound(mapTable)
                outArr(i, k) = ""
            Next k
            unmappedCount = unmappedCount + 1
            If unmappedCount <= 20 Then
                modKETrace.LogKE "WARN | Compte sans racine dans Mapping : " & Trim$(CStr(bgG(5)(i, 1))) & " (ligne BG " & (i + BG_FIRST_ROW - 1) & ")", "InjectMappingFormulas_BG"
            End If
        Else
            For k = LBound(mapTable) To UBound(mapTable)
                Select Case mapTable(k).Pilot
                    Case pbN
                        outArr(i, k) = GetMapColValue(mapArr, bestRow, IIf(valC > 0, mapColPos(k), mapColNeg(k)), mx)
                    Case pbN1
                        outArr(i, k) = GetMapColValue(mapArr, bestRow, IIf(valD > 0, mapColPos(k), mapColNeg(k)), mx)
                    Case Else
                        outArr(i, k) = GetMapColValue(mapArr, bestRow, mapColPos(k), mx)
                End Select
            Next k

            ' Regle du solde nul (spec 4.3) : recopie Lvl1/Lvl3/Sens de l'exercice non nul
            ' sur l'exercice nul. BFR/SIG/CAF/SYNTH n'y sont jamais soumis (BFR reste
            ' pilote uniquement par le solde N, cf. spec 4.2).
            If APPLY_ZERO_BALANCE_REALIGNMENT Then
                If valC = 0 And valD <> 0 Then
                    outArr(i, idxLvl1N) = outArr(i, idxLvl1N1)
                    outArr(i, idxLvl3N) = outArr(i, idxLvl3N1)
                    outArr(i, idxSensN) = outArr(i, idxSensN1)
                ElseIf valD = 0 And valC <> 0 Then
                    outArr(i, idxLvl1N1) = outArr(i, idxLvl1N)
                    outArr(i, idxLvl3N1) = outArr(i, idxLvl3N)
                    outArr(i, idxSensN1) = outArr(i, idxSensN)
                End If
            End If
        End If
    Next i
    If unmappedCount > 0 Then
        modKETrace.LogKE "WARN | " & unmappedCount & " compte(s) BG sans racine dans Mapping (sur " & nRows & ")", "InjectMappingFormulas_BG"
    End If

    ' --- 6. Ecriture : une colonne a la fois, a la position reelle resolue par nom ---
    ' (permet d'ecrire meme si les colonnes de sortie ne sont plus contigues)
    For k = LBound(mapTable) To UBound(mapTable)
        Dim colOut As Variant
        ReDim colOut(1 To nRows, 1 To 1)
        Dim rr As Long
        For rr = 1 To nRows
            colOut(rr, 1) = outArr(rr, k)
        Next rr
        Dim rngOut As Range
        Set rngOut = wsBG.Range(wsBG.Cells(BG_FIRST_ROW, outCol(k)), wsBG.Cells(lastRow, outCol(k)))
        On Error Resume Next
        rngOut.ClearContents   ' leve toute formule/tableau dynamique herite du template
        On Error GoTo EH
        rngOut.value = colOut
    Next k

    Exit Sub
EH:
    MsgBox "Erreur dans InjectMappingFormulas_BG" & vbCrLf & _
           "Detail : " & Err.Number & " - " & Err.Description, vbCritical
End Sub

' Retourne la valeur d'une cellule du tableau Mapping.
' Renvoie "" si l'indice de colonne depasse la largeur du tableau.
Private Function GetMapColValue(ByRef arr As Variant, ByVal rowIdx As Long, _
                                 ByVal colIdx As Long, ByVal maxCol As Long) As Variant
    If colIdx >= 1 And colIdx <= maxCol Then
        GetMapColValue = arr(rowIdx, colIdx)
    Else
        GetMapColValue = ""
    End If
End Function

Public Sub ClearSourceBG_AtoD_ExceptHeader(ByVal wbSrc As Workbook)
    ' Efface toutes les cellules de la feuille BG apres la ligne d'entete, pas seulement A:D.
    ' Cela garantit qu'aucune ancienne valeur de mapping ne persiste dans le wbSource.
    Dim wsBG As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long

    On Error GoTo EH
    Set wsBG = wbSrc.Worksheets(SH_BG)
    lastRow = wsBG.Cells(wsBG.Rows.Count, "A").End(xlUp).Row
    If lastRow < BG_FIRST_ROW Then GoTo CleanExit

    lastCol = 0
    On Error Resume Next
    lastCol = wsBG.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    On Error GoTo EH
    If lastCol < COL_D Then lastCol = COL_D

    wsBG.Range(wsBG.Cells(BG_FIRST_ROW, COL_A), wsBG.Cells(lastRow, lastCol)).ClearContents

CleanExit:
    Exit Sub
EH:
    Debug.Print "ClearSourceBG_AtoD_ExceptHeader error " & Err.Number & " : " & Err.Description
    Resume CleanExit
End Sub

Public Sub ConvertUsedRangeToValues(ByVal ws As Worksheet)
    Dim ur As Range
    Set ur = ws.UsedRange
    If ur Is Nothing Then Exit Sub
    ur.value = ur.value
End Sub

Public Sub CopySheetIntoExistingAsValuesAndFormats(ByVal wsSrc As Worksheet, ByVal wsDest As Worksheet)
    ' CORRECTIF colonne A GestTable :
    ' On colle a la position exacte du UsedRange source (en preservant son offset
    ' de ligne et de colonne). Si le UsedRange de la feuille source commence en B1
    ' (cas de SIG, CAF, BFR, TFT dont la col A est vide), la destination respecte
    ' cet offset : la col A reste vide dans wbOut, evitant un decalage qui cassait
    ' l'import de SIG_detail (les postes etaient lus dans la mauvaise colonne).
    wsDest.Cells.Clear
    Dim ur As Range
    Set ur = wsSrc.UsedRange
    If ur Is Nothing Then Exit Sub

    Dim destCell As Range
    Set destCell = wsDest.Cells(ur.Row, ur.Column)  ' preserves row/col offset

    destCell.Resize(ur.rows.Count, ur.Columns.Count).value = ur.value
    ' Liens hypertexte : ni la copie en valeurs ni le collage des formats ne les
    ' transportent. Ils sont recrees AVANT le collage des formats, qui ecrase ensuite le
    ' style "Lien hypertexte" qu'Excel leur applique (police, couleur, fusion d'origine).
    CopySheetHyperlinks wsSrc, wsDest
    ur.Copy
    destCell.PasteSpecial xlPasteFormats
    destCell.PasteSpecial xlPasteColumnWidths
    Application.CutCopyMode = False
    CopySheetTabColor wsSrc, wsDest
    ThisWorkbook.Saved = True
End Sub

' Recree dans wsDest, a la meme adresse, chaque lien hypertexte de cellule de wsSrc
' (cible interne "Feuille!Cellule" et/ou adresse externe). Les liens internes visent un
' onglet par son NOM : ils restent valides dans le wbOut, dont les onglets portent les
' memes noms. Les cellules fusionnees sont acceptees (le lien couvre la zone fusionnee).
Public Sub CopySheetHyperlinks(ByVal wsSrc As Worksheet, ByVal wsDest As Worksheet)
    Dim hl As Hyperlink
    Dim anchorAddr As String
    Dim linkAddr As String, linkSub As String, linkTip As String
    Dim copied As Long, failed As Long

    If wsSrc Is Nothing Or wsDest Is Nothing Then Exit Sub
    If wsSrc.Hyperlinks.Count = 0 Then Exit Sub

    For Each hl In wsSrc.Hyperlinks
        anchorAddr = vbNullString: linkAddr = vbNullString: linkSub = vbNullString: linkTip = vbNullString
        On Error Resume Next
        If hl.Type = msoHyperlinkRange Then anchorAddr = hl.Range.Address(False, False)
        linkAddr = hl.Address
        linkSub = hl.SubAddress
        linkTip = hl.ScreenTip
        On Error GoTo 0
        ' Lien pose sur une cellule VIDE du wbSource (reliquat invisible) : non recopie.
        If Len(anchorAddr) > 0 Then
            If Len(Trim$(CStr(wsSrc.Range(anchorAddr).Cells(1, 1).Formula))) = 0 Then
                modKETrace.LogKE "Lien sur cellule vide non recopie : " & anchorAddr & " -> " & linkAddr & linkSub, "CopySheetHyperlinks", wsSrc.Name
                anchorAddr = vbNullString
            End If
        End If
        If Len(anchorAddr) > 0 And (Len(linkAddr) > 0 Or Len(linkSub) > 0) Then
            ' Cellule en haut a gauche uniquement : la fusion (posee ensuite par le collage des
            ' formats) etend le lien a toute la zone, sans ecrire de texte dans les cellules vides.
            If AddCellHyperlink(wsDest.Range(anchorAddr).Cells(1, 1), linkAddr, linkSub, linkTip) Then
                copied = copied + 1
            Else
                failed = failed + 1
            End If
        End If
    Next hl
    modKETrace.LogKE "Liens recopies=" & CStr(copied) & " | echecs=" & CStr(failed), "CopySheetHyperlinks", wsDest.Name, wsDest.Parent.Name
End Sub

' Pose un lien hypertexte sur une cellule. Appel minimal (sans info-bulle, Address vide
' pour un lien interne), info-bulle ajoutee ensuite si elle existe. En cas d'echec, repli
' sur une formule LIEN_HYPERTEXTE qui conserve le texte affiche et la cible.
' Retourne True si la cellule porte un lien (objet ou formule).
Public Function AddCellHyperlink(ByVal anchorCell As Range, ByVal linkAddr As String, _
                                 ByVal linkSub As String, Optional ByVal linkTip As String = "") As Boolean
    Dim newLink As Hyperlink
    Dim shownText As String
    Dim target As String
    Dim errNum As Long, errDesc As String
    Dim prevFormula As String

    On Error Resume Next
    Err.Clear
    prevFormula = CStr(anchorCell.Formula)
    Set newLink = anchorCell.Worksheet.Hyperlinks.Add(Anchor:=anchorCell, Address:=linkAddr, SubAddress:=linkSub)
    errNum = Err.Number: errDesc = Err.Description
    If errNum = 0 Then
        ' Hyperlinks.Add ecrit l'adresse cible ("SIG!B2") dans une cellule VIDE : le contenu
        ' de la cellule reste celui du wbSource, jamais un texte produit par le code.
        If CStr(anchorCell.Formula) <> prevFormula Then anchorCell.Formula = prevFormula
        If Len(linkTip) > 0 Then newLink.ScreenTip = linkTip
        AddCellHyperlink = True
        On Error GoTo 0
        Exit Function
    End If

    ' Repli : formule =HYPERLINK("#Feuille!A1";"texte") ou =HYPERLINK("adresse";"texte").
    shownText = CStr(anchorCell.Text)
    If Len(linkAddr) > 0 Then
        target = linkAddr
        If Len(linkSub) > 0 Then target = target & "#" & linkSub
    Else
        target = "#" & linkSub
    End If
    Err.Clear
    anchorCell.Formula = "=HYPERLINK(""" & Replace(target, """", """""") & """,""" & Replace(shownText, """", """""") & """)"
    If Err.Number = 0 Then
        AddCellHyperlink = True
        modKETrace.LogKE "Lien pose par formule (Hyperlinks.Add : " & errNum & " - " & errDesc & ") " & _
                         anchorCell.Address(False, False) & " -> " & target, "AddCellHyperlink", anchorCell.Worksheet.Name, anchorCell.Worksheet.Parent.Name
    Else
        modKETrace.LogKE "Lien impossible " & anchorCell.Address(False, False) & " -> " & target & _
                         " | Hyperlinks.Add : " & errNum & " - " & errDesc & " | formule : " & Err.Number & " - " & Err.Description, _
                         "AddCellHyperlink", anchorCell.Worksheet.Name, anchorCell.Worksheet.Parent.Name
    End If
    On Error GoTo 0
End Function

' Couleur de la languette d'onglet identique a celle du wbSource : couleur de theme
' (+ nuance) si l'onglet source en utilise une, sinon couleur RVB ; aucune si absente.
Public Sub CopySheetTabColor(ByVal wsSrc As Worksheet, ByVal wsDest As Worksheet)
    Dim themeIdx As Long

    If wsSrc Is Nothing Or wsDest Is Nothing Then Exit Sub
    On Error Resume Next
    If wsSrc.Tab.ColorIndex = xlColorIndexNone Then
        wsDest.Tab.ColorIndex = xlColorIndexNone
    Else
        Err.Clear
        themeIdx = wsSrc.Tab.ThemeColor
        If Err.Number = 0 And themeIdx > 0 Then
            wsDest.Tab.ThemeColor = themeIdx
            wsDest.Tab.TintAndShade = wsSrc.Tab.TintAndShade
        Else
            Err.Clear
            wsDest.Tab.Color = wsSrc.Tab.Color
        End If
    End If
    If Err.Number <> 0 Then
        modKETrace.LogKE "Couleur d'onglet non recopiee : " & Err.Description, "CopySheetTabColor", wsDest.Name, wsDest.Parent.Name
    End If
    On Error GoTo 0
End Sub

Private Sub RebuildCopySheet(ByVal wb As Workbook, ByVal srcName As String, ByVal dstName As String)
    Dim wsSrc As Worksheet, wsDst As Worksheet
    On Error Resume Next
    Set wsSrc = wb.Worksheets(srcName)
    On Error GoTo 0
    If wsSrc Is Nothing Then Exit Sub
    
    DeleteSheetIfExists wb, dstName
    
    wsSrc.Copy After:=wsSrc
    Set wsDst = wsSrc.Next
    wsDst.name = dstName
    
    ConvertUsedRangeToValues wsDst
End Sub

Public Sub DeleteSheetIfExists(ByVal wb As Workbook, ByVal sName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sName)
    On Error GoTo 0
    If Not ws Is Nothing Then
        ws.Delete
    End If
End Sub

Public Sub RenameSheetIfExists(ByVal wb As Workbook, ByVal oldName As String, ByVal newName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(oldName)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.name = newName
    On Error GoTo 0
End Sub
