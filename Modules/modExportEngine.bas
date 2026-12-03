Attribute VB_Name = "modExportEngine"
' ============================================================
' modExportEngine.bas
' Creation wbOut en valeurs, details, groupements, enregistrement
' ============================================================
Option Explicit

' Colonne "Masquer" (voir section COLONNE "MASQUER")
Private Const MASQUER_LABEL As String = "Masquer"
Private Const MASQUER_PICTURE_OFFSET As Long = 3
Private Const MASQUER_PICTURE_NAME As String = "IMG_TableauFiltre"

' Image du cycle SANS detail, posee dans l'onglet detaille du lead.
Private Const LEAD_PICTURE_NAME    As String = "IMG_LeadSansDetail"

' Fin d'un tableau (une image par tableau) : ligne vide en B, C, D et E (voir SplitTableBlocks).
Private Const TABLE_END_FIRST_COL  As Long = 2   ' B
Private Const TABLE_END_LAST_COL   As Long = 5   ' E

' Choix du fichier Excel de sortie, AVANT toute generation : la fenetre d'enregistrement
' s'affiche sur l'onglet EasYFS (ecran encore actif), jamais sur un fond gris.
' Controles : fichier deja ouvert, confirmation d'ecrasement, suppression de l'existant.
' Retourne False si l'utilisateur annule ou si le fichier cible est inutilisable.
Public Function PickExportTargetPath(ByRef outPath As String) As Boolean
    Dim folder As String, defaultName As String
    Dim pickedPath As Variant, finalPath As String
    Dim wb As Workbook
    Dim delErr As String

    outPath = vbNullString
    folder = GetFolderFromPath(gBalancePath)
    If Len(Trim$(folder)) = 0 Then folder = ThisWorkbook.path & Application.PathSeparator
    If Right$(folder, 1) <> Application.PathSeparator Then folder = folder & Application.PathSeparator
    defaultName = BuildDefaultFileName(gClient, gExercice, gVersion)
    If Len(defaultName) > 180 Then defaultName = Left$(defaultName, 180)

    pickedPath = PromptSaveAsPath_NoUI(folder & defaultName)
    If VarType(pickedPath) = vbBoolean Then
        modKETrace.LogKE "PromptSaveAsPath_NoUI returned Boolean=False (cancel)", "PickExportTargetPath"
        Exit Function
    End If
    modKETrace.LogKE "PromptSaveAsPath_NoUI returned path=" & CStr(pickedPath), "PickExportTargetPath"

    finalPath = CStr(pickedPath)
    If LCase(Right(finalPath, 5)) <> ".xlsx" Then finalPath = finalPath & ".xlsx"

    ' Verifier que le fichier cible n'est pas deja ouvert
    For Each wb In Application.Workbooks
        If LCase(wb.FullName) = LCase(finalPath) Then
            MsgBox "Le fichier cible est deja ouvert :" & vbCrLf & finalPath & vbCrLf & "Fermez-le puis relancez.", vbExclamation
            Exit Function
        End If
    Next wb

    ' Supprimer fichier existant si confirmation
    If FileExists(finalPath) Then
        If MsgBox("Un fichier existe deja :" & vbCrLf & finalPath & vbCrLf & vbCrLf & _
                  "Souhaitez-vous l'ecraser ?", vbQuestion + vbYesNo, "Fichier existant") <> vbYes Then
            Exit Function
        End If
        If Not TryDeleteFile(finalPath, delErr) Then
            MsgBox "Impossible de supprimer le fichier existant." & vbCrLf & delErr, vbCritical
            Exit Function
        End If
    End If

    outPath = finalPath
    PickExportTargetPath = True
End Function

' finalPath : chemin choisi en amont par PickExportTargetPath (deja controle).
' Le wbOut est construit fenetre REDUITE (SendWorkbookToBackground) : l'onglet EasYFS du
' wbSource reste affiche pendant toute la generation ; le wbOut n'apparait qu'une fois
' enregistre (RevealExportedWorkbook, appele par modOrchestrator).
Public Sub ExportValuesCopy_WithoutLeads_ToBalanceFolder_V4(ByVal finalPath As String)
    Dim wbOut As Workbook
    Dim wsSrc As Worksheet, wsDest As Worksheet
    Dim errNum As Long, errDesc As String
    Dim firstCreated As Boolean
    Dim exportMode As eExportMode
    Dim oldAlerts As Boolean, oldScreen As Boolean
    Dim sourceSheetsRevealed As Boolean

    oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating
    gLastExportSucceeded = False
    Set gLastExportedWorkbook = Nothing
    modKETrace.LogKE "START | gExportPDF=" & CStr(gExportPDF) & " | gBalancePath=" & gBalancePath & " | finalPath=" & finalPath, "ExportValuesCopy"
    If Len(Trim$(finalPath)) = 0 Then GoTo CLEAN_EXIT

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    On Error GoTo EH

    ' Les onglets du wbSource ne sont PLUS affiches pendant l'export : la copie en
    ' valeurs/formats, les liens et les groupements se lisent sur des feuilles masquees.
    ' L'etat final (EasYFS seul visible) est tout de meme reimpose en sortie.
    sourceSheetsRevealed = True

    ' --- Creer wbOut et copier les onglets en VALEURS ---
    modKETrace.LogKE "Before Workbooks.Add", "ExportValuesCopy"
    frmProgressGeneration.UpdateProgress "Export wbout", 3, 7  ' AJOUT: etape 3
    Set wbOut = Workbooks.Add(xlWBATWorksheet)
    ' Fenetre du wbOut reduite des sa creation : l'onglet EasYFS reste au premier plan.
    SendWorkbookToBackground wbOut
    wbOut.Worksheets(1).Name = "TMP_DELETE"
    modKETrace.LogKE "wbOut created | Name=" & wbOut.Name, "ExportValuesCopy"
    ' Couleurs de theme du wbSource : sans cela, un classeur neuf porte le theme par defaut
    ' (Accentuation 2 orange au lieu de rouge, couleurs de theme des cellules differentes).
    AlignWbOutThemeColors ThisWorkbook, wbOut

    firstCreated = False
    exportMode = GetExportModeFromFrmLeadMeta()

    For Each wsSrc In ThisWorkbook.Worksheets
        If ShouldExportSheet(wsSrc.Name, exportMode) Then
            If Not firstCreated Then
                Set wsDest = wbOut.Worksheets(1)
                firstCreated = True
            Else
                Set wsDest = wbOut.Worksheets.Add(After:=wbOut.Worksheets(wbOut.Worksheets.count))
            End If

            wsDest.Name = GetUniqueSheetName(wbOut, wsSrc.Name)
            ' Valeurs + liens hypertexte + formats (fusions comprises) + largeurs + couleur d'onglet.
            CopySheetIntoExistingAsValuesAndFormats wsSrc, wsDest
            If IsFixedLayoutSheet(wsSrc.Name) Then CopyRowHeights wsSrc, wsDest
            ' Visible pendant la construction (vues, images, PDF) quel que soit l'etat de
            ' l'onglet source ; la visibilite finale est fixee par ApplyFinalWorkbookSheetState.
            wsDest.Visible = xlSheetVisible
        End If
    Next wsSrc

    ' --- Preparer BS et SIG du wbOut ---
    On Error Resume Next
    Set wsDest = wbOut.Worksheets(SH_BS)
    On Error GoTo EH
    If Not wsDest Is Nothing Then PrepareBS_ForExport wbOut, wsDest
    PurgeZeroRowsBS wbOut

    Set wsDest = Nothing
    On Error Resume Next
    Set wsDest = wbOut.Worksheets(SH_SIG)
    On Error GoTo EH
    If Not wsDest Is Nothing Then PrepareSIG_ForExport wbOut, wsDest

    ' --- Nettoyer onglets exclus (centralise via IsExcludedFromExport) ---
    Application.DisplayAlerts = False
    Dim wsClean As Worksheet
    For Each wsClean In wbOut.Worksheets
        If IsExcludedFromExport(UCase$(Trim$(wsClean.Name))) Then
            On Error Resume Next
            wsClean.Delete
            On Error GoTo 0
        End If
    Next wsClean
    DeleteSheetIfExists wbOut, "TMP_DELETE"
    Application.DisplayAlerts = True

    ' --- Supprimer ligne 1 de BS apres passage en valeurs et avant details ---
    ' ACTIF : ligne 1 JAMAIS supprimee.
    SupprimerPremiereLigneBSActif wbOut ' AJOUT: ordre impose valeurs -> suppression ligne 1 -> creation details.

    ' --- Onglets detail (BS_detail, ACTIF_detail, PASSIF_detail, CDR_detail, SIG_detail) ---
    frmProgressGeneration.UpdateProgress "Cr" & ChrW$(233) & "ation des onglets d" & ChrW$(233) & "taill" & ChrW$(233) & "s", 4, 7  ' AJOUT: etape 4
    EnsureDetailedTabsGenerated wbOut

    ' --- Onglets detailles de la categorie LEADS (A_detail .. I_detail) ---
    ' Uniquement dans les modes ou la categorie LEADS est exportee.
    If exportMode = emAll Or exportMode = emLeads Then
        modLeadsDetailBuilder.EnsureLeadDetailTabsGenerated wbOut
    End If

    ' --- Finalisation details ---
    Finalize_DetailSheets wbOut

    ' Le mapping complet (E:S) de BG est desormais conserve dans wbOut, en valeurs :
    ' SIG_detail et les onglets de synthese en dependent.

    ' --- Supprimer onglets selon mode export ---
    PruneExportSheetsByMode wbOut, exportMode

    ' --- Libelles des comptes detailles sur une seule ligne (onglets _detail) ---
    ' Avant le repli des groupes : les lignes sont encore visibles, leur hauteur se reajuste.
    Dim wsUnwrap As Worksheet
    For Each wsUnwrap In wbOut.Worksheets
        UnwrapDetailAccountLabels wsUnwrap
    Next wsUnwrap

    ' --- Groupements lignes BS et SIG ---
    ApplyGrouping_WbOut wbOut

    ' --- Copier niveaux de regroupement depuis wbSource ---
    On Error Resume Next
    Set wsDest = wbOut.Worksheets(SH_BS)
    If Not wsDest Is Nothing Then CopyOutlines_FromSourceToOut ThisWorkbook.Worksheets(SH_BS), wsDest, -1 ' MODIF: BS a perdu sa ligne 1 dans wbOut ; recopie des groupements source avec decalage -1.
    Set wsDest = Nothing
    Set wsDest = wbOut.Worksheets(SH_SIG)
    If Not wsDest Is Nothing Then CopyOutlines_FromSourceToOut ThisWorkbook.Worksheets(SH_SIG), wsDest
    On Error GoTo EH

    ' --- Groupement colonnes C:D sur BS et BS_detail ---
    EnsureCDColumnsGroupedCollapsed wbOut, SH_BS
    EnsureCDColumnsGroupedCollapsed wbOut, "BS_detail"

    ' --- Replier tous les groupes a niveau 1 ---
    CollapseAllGroupedSheetsToLevel1 wbOut

    ' --- Marquer les sections BS / BS_detail et neutraliser les sauts de page visibles ---
    RefreshBSMarkersAndPageBreaks wbOut

    ' --- Finaliser affichage ---
    ' Vues (quadrillage, vue normale, zoom, A1) : une seule passe, a la fin, par
    ' ActivateWorkbookOnOpeningView (l'ancienne passe NormalizeAllSheetViews, ici, la
    ' doublait sur tous les onglets).
    frmProgressGeneration.UpdateProgress "Mise en forme du fichier excel", 5, 7  ' AJOUT: etape 5

    ' --- Intercalaires FS, FS Detailles, LEADS, Autres : couleur de A1 etendue a A1:T50 ---
    ApplyDividerBackground wbOut

    ' --- Etats ACTIF / PASSIF / CDR / SIG et leurs detailles : orientation portrait ---
    ApplyPortraitOrientation wbOut

    ' --- Excel : ordre strict des onglets + controle des feuilles obligatoires ---
    ' Avant le PDF : une feuille manquante interrompt l'export avec son nom.
    ApplyFinalWorkbookDisplayOrder wbOut, exportMode

    ' --- Ajustement automatique de la hauteur des lignes, toutes feuilles ---
    ' Position choisie a dessein : tous les onglets existent deja (BS, SIG, ACTIF/PASSIF/CDR,
    ' onglets detailles) et leurs largeurs de colonnes/groupements sont definitivement fixees
    ' (CollapseAllGroupedSheetsToLevel1, EnsureCDColumnsGroupedCollapsed ont deja tourne
    ' plus haut). Executer l'ajustement plus tot donnerait des hauteurs calculees sur une
    ' mise en page pas encore finale ; plus tard (apres le PDF), il serait trop tard pour
    ' beneficier a l'export PDF lui-meme.
    modKETrace.LogKE "Before AutoFitRowHeights_AllSheets", "ExportValuesCopy"
    AutoFitRowHeights_AllSheets wbOut

    ' --- Export PDF (option PDF de frmLeadMeta) : modExportPDF copie les onglets utiles
    '     dans un classeur temporaire et les met en page ; le wbOut n'est pas modifie ---
    ' AJOUT: etape 6 - toujours affichee, texte adapte selon activation PDF
    If gExportPDF Then
        frmProgressGeneration.UpdateProgress "Cr" & ChrW$(233) & "ation du fichier PDF", 6, 7
        modKETrace.LogKE "Before ExportPDF_FromWbOut", "ExportValuesCopy"
        modExportPDF.ExportPDF_FromWbOut wbOut, finalPath
        modKETrace.LogKE "After ExportPDF_FromWbOut", "ExportValuesCopy"
        KeepWorkbookInBackground wbOut
    Else
        frmProgressGeneration.UpdateProgress "Export PDF (d" & ChrW$(233) & "sactiv" & ChrW$(233) & ")", 6, 7  ' AJOUT
    End If
    frmProgressGeneration.UpdateProgress "Finalisation et enregistrement du fichier Excel", 7, 7

    ' --- TDM (table des matieres du PDF) : retiree du fichier Excel (PDF active ou non) ---
    DeleteTdmSheet wbOut

    ' --- Etats financiers : ACTIF..SIG remplaces par leurs detailles (ACTIF_detail -> ACTIF...),
    '     SOMMAIRE, FS et BS retires, "FS Detailles" renomme "FS". Fichier Excel final :
    '     NAV, BG, FS, BS_detail, ACTIF, PASSIF, CDR, SIG, LEADS, A..I, Autres, CAF, BFR, TFT ---
    ReplaceClassicStatesByDetails wbOut
    DeleteExcelUnusedSheets wbOut

    ' --- Excel : visibilite finale (BS, Mapping, Param masques) ---
    ApplyFinalWorkbookSheetState wbOut

    ' --- Colonnes "Masquer" : filtre + image des tableaux (wbOut uniquement) ---
    ' Position choisie a dessein : APRES le PDF (le filtre et les images ne concernent
    ' que le fichier Excel) et APRES ApplyFinalWorkbookSheetState (seules les feuilles
    ' visibles recoivent une image : CopyPicture est impossible sur une feuille masquee).
    ' Le filtre est pose AVANT la copie image pour que l'image n'ait que les lignes filtrees.
    modKETrace.LogKE "Before ApplyMasquerFiltersAndPictures", "ExportValuesCopy"
    ApplyMasquerFiltersAndPictures wbOut

    ' --- Categorie LEADS : images du lead SANS detail (une par tableau) reportees dans son onglet detaille,
    '     puis suppression des leads de base A..I ; chaque onglet detaille reprend le
    '     nom de son lead ("A_detail" -> "A").
    '     Ordre impose : les deux onglets doivent encore exister pour que la copie
    '     d'image aboutisse ; la suppression vient donc apres.
    TransferLeadPicturesToDetails wbOut
    ReplaceLeadBaseSheetsByDetails wbOut

    ' --- Ouverture : lignes de comptes DEPLIEES (regroupements conserves) ---
    ' Apres toutes les captures, qui restent "sans detail" (groupes replies). Chaque
    ' image (placement xlMove) descend avec la 1re ligne de son tableau.
    ExpandRowGroupsForOpening wbOut

    ' --- Liens hypertexte (NAV, ...) : cibles adaptees au wbOut final ---
    ' Apres le remplacement des leads : un lien vers "A_detail" est redirige vers "A".
    ResolveWbOutHyperlinks wbOut, ThisWorkbook

    ' --- Vue d'ouverture (zooms par onglet + NAV seule selectionnee) : posee fenetre visible
    '     par RevealExportedWorkbook, qui re-enregistre ensuite le fichier ---

    ' --- Enregistrer wbOut ---
    ' Alertes coupees : le fichier existant a deja ete supprime apres confirmation
    ' (PickExportTargetPath) ; une invite d'Excel s'ouvrirait sous la fenetre reduite.
    modKETrace.LogKE "Before SaveAs | finalPath=" & finalPath, "ExportValuesCopy"
    Application.DisplayAlerts = False
    wbOut.SaveAs fileName:=finalPath, FileFormat:=xlOpenXMLWorkbook, Local:=True
    Set gLastExportedWorkbook = wbOut
    gLastExportSucceeded = True
    modKETrace.LogKE "After SaveAs | SavedPath=" & finalPath, "ExportValuesCopy"

    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen

CLEAN_EXIT:
    If sourceSheetsRevealed Then HideSourceSheetsAfterExport ThisWorkbook
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    Exit Sub
EH:
    errNum = Err.Number
    errDesc = Err.Description
    modKETrace.LogKE "ERROR " & errNum & " : " & errDesc, "ExportValuesCopy"
    On Error Resume Next
    frmProgressGeneration.CloseProgress  ' AJOUT: fermer la fenetre d'avancement avant le message d'erreur
    On Error GoTo 0
    ' Message affiche sur l'onglet EasYFS (jamais rattache a la fenetre reduite du wbOut).
    ShowSourceHome
    If Len(Trim$(errDesc)) > 0 Then
        MsgBox "Erreur Export : " & errNum & vbCrLf & errDesc, vbCritical
    End If
    Err.Clear
    Resume CLEAN_EXIT
End Sub

' Ajuste automatiquement la hauteur de chaque ligne de chaque feuille de wbOut,
' en fonction du contenu et de la largeur de colonnes en vigueur au moment de l'appel.
' N'agit que sur la hauteur des lignes (pas de largeur de colonne, pas de police, etc.).
Private Sub AutoFitRowHeights_AllSheets(ByVal wbOut As Workbook)
    Dim ws As Worksheet
    If wbOut Is Nothing Then Exit Sub

    For Each ws In wbOut.Worksheets
        If Not IsFixedLayoutSheet(ws.Name) Then   ' NAV garde les hauteurs du wbSource
            On Error Resume Next
            ws.UsedRange.EntireRow.AutoFit
            On Error GoTo 0
        End If
    Next ws
End Sub

' Onglets dont la mise en page doit etre identique au wbSource, hauteurs de lignes
' comprises (pas d'ajustement automatique).
Private Function IsFixedLayoutSheet(ByVal sheetName As String) As Boolean
    IsFixedLayoutSheet = (StrComp(Trim$(sheetName), "NAV", vbTextCompare) = 0)
End Function

Private Sub CopyRowHeights(ByVal wsSrc As Worksheet, ByVal wsDest As Worksheet)
    Dim lastR As Long, r As Long
    On Error Resume Next
    lastR = wsSrc.UsedRange.Row + wsSrc.UsedRange.rows.count - 1
    wsDest.StandardWidth = wsSrc.StandardWidth
    For r = 1 To lastR
        wsDest.rows(r).RowHeight = wsSrc.rows(r).RowHeight
    Next r
    On Error GoTo 0
End Sub

' ============================================================
' LIENS HYPERTEXTE DU wbOut
' Les liens sont recopies du wbSource a l'identique (CopySheetHyperlinks). Cette passe,
' executee sur le wbOut final (ordre et visibilite definitifs), adapte leurs cibles :
'   1. NAV, section "Comptes annuels detailles" (voir NavDetailLinkTarget) :
'      titre -> FS (ex-"FS Detailles") ; "Balance Sheet detaille" -> BS_detail ;
'      "ACTIF / PASSIF / Compte de resultat / SIG detaille" -> ACTIF / PASSIF / CDR / SIG
'      (anciens onglets _detail renommes).
'   2. Onglet cible masque (BS, leads A..I) : redirige vers son onglet _detail visible,
'      meme cellule ; s'il n'en a pas, le lien est conserve tel quel.
'   3. Onglet cible absent du wbOut (ex. leads en mode FS) : lien retire, texte conserve.
' Toute cellule dont le lien est cree ou retire reprend les formats du wbSource.
' ============================================================
Private Sub ResolveWbOutHyperlinks(ByVal wbOut As Workbook, ByVal wbSrc As Workbook)
    Dim ws As Worksheet
    If wbOut Is Nothing Then Exit Sub

    ApplyNavDetailLinks wbOut, wbSrc
    For Each ws In wbOut.Worksheets
        RedirectSheetHyperlinks ws, wbSrc
    Next ws
End Sub

Private Sub ApplyNavDetailLinks(ByVal wbOut As Workbook, ByVal wbSrc As Workbook)
    Dim wsNav As Worksheet
    Dim cell As Range
    Dim targetName As String
    Dim wsTarget As Worksheet

    Set wsNav = FindWorksheetByNameCI(wbOut, "NAV")
    If wsNav Is Nothing Then Exit Sub

    For Each cell In wsNav.UsedRange.Cells
        targetName = NavDetailLinkTarget(cell)
        If Len(targetName) > 0 Then
            Set wsTarget = FindWorksheetByNameCI(wbOut, targetName)
            If Not wsTarget Is Nothing Then
                SetCellInternalLink cell, wsTarget.Name, IIf(targetName = "FS", "A1", "B2"), wbSrc
            Else
                modKETrace.LogKE "Lien NAV non cree : onglet " & targetName & " absent | " & cell.Address(False, False), "ApplyNavDetailLinks", wsNav.Name, wbOut.Name
            End If
        End If
    Next cell
End Sub

' Onglet cible d'une cellule de la section "Comptes annuels detailles" de NAV (casse et
' accents ignores) ; "" pour toute autre cellule :
'   "Comptes annuels detailles"        -> FS (ex-"FS Detailles")
'   "Balance Sheet detaille(e)"        -> BS_detail
'   "ACTIF detaille"                   -> ACTIF   (ex-ACTIF_detail)
'   "PASSIF detaille"                  -> PASSIF  (ex-PASSIF_detail)
'   "Compte de resultat detaille"      -> CDR     (ex-CDR_detail)  (ou "CDR detaille")
'   "SIG detaille"                     -> SIG     (ex-SIG_detail)
Private Function NavDetailLinkTarget(ByVal cell As Range) As String
    Dim txt As String

    If cell.MergeCells Then
        If cell.Address <> cell.MergeArea.Cells(1, 1).Address Then Exit Function
    End If
    If IsError(cell.value) Then Exit Function
    txt = NormalizeBSMarkerText(CStr(cell.value))       ' majuscules, sans accents
    If Len(txt) = 0 Then Exit Function
    If InStr(1, txt, "DETAILL") = 0 Then Exit Function

    If txt Like "COMPTES ANNUELS DETAILL*" Then
        NavDetailLinkTarget = "FS"
    ElseIf txt Like "BALANCE SHEET DETAILL*" Then
        NavDetailLinkTarget = "BS_detail"
    ElseIf txt Like "ACTIF DETAILL*" Then
        NavDetailLinkTarget = "ACTIF"
    ElseIf txt Like "PASSIF DETAILL*" Then
        NavDetailLinkTarget = "PASSIF"
    ElseIf txt Like "COMPTE DE RESULTAT DETAILL*" Or txt Like "CDR DETAILL*" Then
        NavDetailLinkTarget = "CDR"
    ElseIf txt Like "SIG DETAILL*" Then
        NavDetailLinkTarget = "SIG"
    End If
End Function

Private Sub RedirectSheetHyperlinks(ByVal ws As Worksheet, ByVal wbSrc As Workbook)
    Dim hl As Hyperlink
    Dim i As Long
    Dim sheetPart As String, cellPart As String
    Dim wsTarget As Worksheet, wsDetail As Worksheet
    Dim anchor As Range

    For i = ws.Hyperlinks.count To 1 Step -1
        Set hl = ws.Hyperlinks(i)
        If Len(hl.SubAddress) > 0 And Len(hl.Address) = 0 Then
            If SplitLinkSubAddress(hl.SubAddress, sheetPart, cellPart) Then
                Set wsTarget = FindWorksheetByNameCI(ws.Parent, sheetPart)
                ' Detaille renomme ("A_detail" -> "A", "ACTIF_detail" -> "ACTIF") : lien redirige
                ' vers son nouveau nom.
                If wsTarget Is Nothing And Len(sheetPart) > Len(LEAD_DETAIL_SUFFIX) _
                   And StrComp(Right$(sheetPart, Len(LEAD_DETAIL_SUFFIX)), LEAD_DETAIL_SUFFIX, vbTextCompare) = 0 Then
                    Set wsTarget = FindWorksheetByNameCI(ws.Parent, Left$(sheetPart, Len(sheetPart) - Len(LEAD_DETAIL_SUFFIX)))
                    If Not wsTarget Is Nothing Then
                        hl.SubAddress = QuoteSheetName(wsTarget.Name) & "!" & cellPart
                        modKETrace.LogKE "Lien redirige vers " & hl.SubAddress & " (" & sheetPart & " renomme)", "RedirectSheetHyperlinks", ws.Name, ws.Parent.Name
                    End If
                End If
                ' Intercalaire "FS Detailles" renomme "FS".
                If wsTarget Is Nothing And IsDividerSheetName(sheetPart) And StrComp(sheetPart, "FS", vbTextCompare) <> 0 _
                   And UCase$(sheetPart) <> "LEADS" And UCase$(sheetPart) <> "AUTRES" Then
                    Set wsTarget = FindWorksheetByNameCI(ws.Parent, "FS")
                    If Not wsTarget Is Nothing Then
                        hl.SubAddress = QuoteSheetName(wsTarget.Name) & "!" & cellPart
                        modKETrace.LogKE "Lien redirige vers " & hl.SubAddress & " (" & sheetPart & " renomme)", "RedirectSheetHyperlinks", ws.Name, ws.Parent.Name
                    End If
                End If
                If wsTarget Is Nothing Then
                    Set anchor = Nothing
                    On Error Resume Next
                    Set anchor = hl.Range
                    On Error GoTo 0
                    modKETrace.LogKE "Lien retire (onglet cible absent) " & hl.SubAddress, "RedirectSheetHyperlinks", ws.Name, ws.Parent.Name
                    hl.Delete
                    If Not anchor Is Nothing Then RestoreCellFormatFromSource anchor, wbSrc
                ElseIf wsTarget.Visible <> xlSheetVisible Then
                    Set wsDetail = FindWorksheetByNameCI(ws.Parent, wsTarget.Name & LEAD_DETAIL_SUFFIX)
                    If Not wsDetail Is Nothing Then
                        If wsDetail.Visible = xlSheetVisible Then
                            hl.SubAddress = QuoteSheetName(wsDetail.Name) & "!" & cellPart
                            modKETrace.LogKE "Lien redirige vers " & hl.SubAddress & " (" & wsTarget.Name & " masque)", "RedirectSheetHyperlinks", ws.Name, ws.Parent.Name
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Sub

' "Feuille!A1" ou "'Nom feuille'!A1" -> sheetPart / cellPart. False si non reconnu.
Private Function SplitLinkSubAddress(ByVal subAddress As String, ByRef sheetPart As String, ByRef cellPart As String) As Boolean
    Dim p As Long
    p = InStrRev(subAddress, "!")
    If p <= 1 Then Exit Function
    sheetPart = Left$(subAddress, p - 1)
    cellPart = Mid$(subAddress, p + 1)
    If Left$(sheetPart, 1) = "'" And Right$(sheetPart, 1) = "'" And Len(sheetPart) >= 2 Then
        sheetPart = Replace(Mid$(sheetPart, 2, Len(sheetPart) - 2), "''", "'")
    End If
    SplitLinkSubAddress = (Len(sheetPart) > 0 And Len(cellPart) > 0)
End Function

Private Function QuoteSheetName(ByVal sheetName As String) As String
    QuoteSheetName = "'" & Replace(sheetName, "'", "''") & "'"
End Function

' Lien interne sur la cellule (zone fusionnee comprise), puis formats du wbSource
' reappliques : Excel impose sinon le style "Lien hypertexte" (police bleue soulignee).
Private Sub SetCellInternalLink(ByVal cell As Range, ByVal targetSheet As String, ByVal targetCell As String, _
                                ByVal wbSrc As Workbook)
    Dim anchor As Range
    Set anchor = cell.MergeArea
    On Error Resume Next
    anchor.Hyperlinks.Delete
    On Error GoTo 0
    If AddCellHyperlink(anchor.Cells(1, 1), "", QuoteSheetName(targetSheet) & "!" & targetCell) Then
        modKETrace.LogKE "Lien " & anchor.Address(False, False) & " -> " & targetSheet & "!" & targetCell, _
                         "SetCellInternalLink", anchor.Worksheet.Name, anchor.Worksheet.Parent.Name
    End If
    RestoreCellFormatFromSource anchor, wbSrc
End Sub

' Recolle les formats de la meme plage de l'onglet homonyme du wbSource (s'il existe).
Private Sub RestoreCellFormatFromSource(ByVal target As Range, ByVal wbSrc As Workbook)
    Dim wsSrc As Worksheet
    If wbSrc Is Nothing Then Exit Sub
    Set wsSrc = FindWorksheetByNameCI(wbSrc, target.Worksheet.Name)
    If wsSrc Is Nothing Then Exit Sub
    On Error Resume Next
    wsSrc.Range(target.Address).Copy
    target.PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    On Error GoTo 0
End Sub

' ============================================================
' COLONNE "MASQUER"
' Chaque onglet peut contenir une colonne dont l'en-tete vaut "Masquer" ;
' les lignes a exclure portent la valeur "Masquer" dans cette meme colonne.
'   - FindMasquerCell / FindMasquerColumn : localisent la colonne (aussi utilise par le PDF)
'   - FindTableLastCol                    : fin du tableau (PDF + image), voir TABLEAU D'UN ONGLET
'   - ApplyMasquerFiltersAndPictures      : filtre wbOut + image du tableau (tous onglets sauf BS)
' ============================================================

' Premiere cellule "Masquer" (ordre ligne par ligne) = en-tete de la colonne.
' Aussi utilisee par modExportPDF (lignes "Masquer" retirees du PDF).
' LookIn:=xlFormulas : wbOut est en valeurs, et xlValues ignorerait les lignes masquees.
Public Function FindMasquerCell(ByVal ws As Worksheet) As Range
    If ws Is Nothing Then Exit Function
    On Error Resume Next
    Set FindMasquerCell = ws.Cells.Find(What:=MASQUER_LABEL, After:=ws.Cells(ws.rows.count, ws.Columns.count), _
                                        LookIn:=xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByRows, _
                                        SearchDirection:=xlNext, MatchCase:=False)
    On Error GoTo 0
End Function

' 0 si l'onglet n'a pas de colonne Masquer.
Public Function FindMasquerColumn(ByVal ws As Worksheet) As Long
    Dim masquerCell As Range
    Set masquerCell = FindMasquerCell(ws)
    If Not masquerCell Is Nothing Then FindMasquerColumn = masquerCell.Column
End Function

' ============================================================
' TABLEAU D'UN ONGLET : zone de capture (image) et zone PDF
'   Colonne de libelles : B (a defaut, 1re colonne remplie de la feuille).
'   Ligne d'en-tete     : celle de l'en-tete "Masquer" ; a defaut, 1re ligne dont la
'                         colonne de libelles ET la suivante sont renseignees.
'   Derniere colonne    : celle qui precede la 1re colonne dont l'en-tete est vide ou
'                         contient Masquer / Commentaire(s) / XREF (casse et accents
'                         ignores ; cellule fusionnee = valeur de sa zone).
'   Lignes              : de la ligne d'en-tete a la derniere ligne remplie.
'   Plusieurs tableaux  : (images uniquement, pas le PDF) une ligne vide en B, C, D et E
'                         termine un tableau ; le suivant commence a la 1re ligne non
'                         vide (SplitTableBlocks). Une image par tableau (ex. LEADS).
'   Les colonnes deja masquees (Brut / Amort. d'ACTIF, Var. en pts du SIG) ne sont
'   jamais re-affichees : l'image (xlScreen) et le PDF les ignorent.
' ============================================================

' Derniere colonne du tableau (PDF + image). 0 si le tableau est introuvable.
Public Function FindTableLastCol(ByVal ws As Worksheet) As Long
    Dim labelCol As Long, headerRow As Long

    If ws Is Nothing Then Exit Function
    labelCol = FindTableLabelCol(ws)
    If labelCol = 0 Then Exit Function
    headerRow = FindTableHeaderRow(ws, labelCol)
    If headerRow = 0 Then Exit Function
    FindTableLastCol = FindCaptureLastCol(ws, headerRow, labelCol)
End Function

' Zone du tableau : en-tete -> derniere ligne remplie, libelles -> derniere colonne.
Private Function GetTableCaptureRange(ByVal ws As Worksheet) As Range
    Dim labelCol As Long, headerRow As Long, lastCol As Long
    Dim firstRow As Long, lastRow As Long

    If ws Is Nothing Then Exit Function
    labelCol = FindTableLabelCol(ws)
    If labelCol = 0 Then Exit Function
    headerRow = FindTableHeaderRow(ws, labelCol)
    If headerRow = 0 Then Exit Function
    lastCol = FindCaptureLastCol(ws, headerRow, labelCol)
    If Not FindFilledRowBounds(ws, labelCol, lastCol, firstRow, lastRow) Then Exit Function
    If lastRow < headerRow Then Exit Function
    Set GetTableCaptureRange = ws.Range(ws.Cells(headerRow, labelCol), ws.Cells(lastRow, lastCol))
End Function

' Decoupe la zone en tableaux distincts (memes colonnes que la zone). Le 1er tableau
' commence toujours a la 1re ligne de la zone (en-tete) ; une ligne vide en B, C, D et E
' (IsTableEndRow) termine le tableau en cours, le suivant commence a la 1re ligne non
' vide. Collection vide si zone vaut Nothing.
Private Function SplitTableBlocks(ByVal ws As Worksheet, ByVal zone As Range) As Collection
    Dim blocks As Collection
    Dim firstCol As Long, lastCol As Long
    Dim lastR As Long, r As Long, startR As Long

    Set blocks = New Collection
    Set SplitTableBlocks = blocks
    If zone Is Nothing Then Exit Function

    firstCol = zone.Column
    lastCol = firstCol + zone.Columns.count - 1
    lastR = zone.Row + zone.rows.count - 1
    startR = zone.Row
    For r = zone.Row + 1 To lastR
        If IsTableEndRow(ws, r) Then
            If startR > 0 Then
                blocks.Add ws.Range(ws.Cells(startR, firstCol), ws.Cells(r - 1, lastCol))
                startR = 0
            End If
        ElseIf startR = 0 Then
            startR = r
        End If
    Next r
    If startR > 0 Then blocks.Add ws.Range(ws.Cells(startR, firstCol), ws.Cells(lastR, lastCol))
End Function

' Fin de tableau : B, C, D et E vides (cellule fusionnee = valeur de sa zone).
Private Function IsTableEndRow(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim c As Long
    For c = TABLE_END_FIRST_COL To TABLE_END_LAST_COL
        If Not IsBlankCellValue(HeaderCellValue(ws, r, c)) Then Exit Function
    Next c
    IsTableEndRow = True
End Function

' 1re ligne visible du tableau (filtre Masquer, groupes replies) ; 0 si toutes sont masquees.
Private Function FirstVisibleRow(ByVal block As Range) As Long
    Dim r As Long
    For r = block.Row To block.Row + block.rows.count - 1
        If Not block.Worksheet.rows(r).Hidden Then
            FirstVisibleRow = r
            Exit Function
        End If
    Next r
End Function

Private Function FindTableLabelCol(ByVal ws As Worksheet) As Long
    Dim firstCol As Long, lastCol As Long
    If Application.WorksheetFunction.CountA(ws.Columns(2)) > 0 Then
        FindTableLabelCol = 2
    ElseIf FindFilledColBounds(ws, firstCol, lastCol) Then
        FindTableLabelCol = firstCol
    End If
End Function

' Publique : egalement utilisee par modExportPDF (tableau source de chaque page PDF).
Public Function FindTableHeaderRow(ByVal ws As Worksheet, ByVal labelCol As Long) As Long
    Dim masquerCell As Range
    Dim lastR As Long, r As Long, firstFilled As Long

    Set masquerCell = FindMasquerCell(ws)
    If Not masquerCell Is Nothing Then
        FindTableHeaderRow = masquerCell.Row
        Exit Function
    End If

    lastR = GetLastUsedRowSafe(ws)
    For r = 1 To lastR
        If Not IsBlankCellValue(HeaderCellValue(ws, r, labelCol)) Then
            If firstFilled = 0 Then firstFilled = r
            If Not IsBlankCellValue(HeaderCellValue(ws, r, labelCol + 1)) Then
                FindTableHeaderRow = r
                Exit Function
            End If
        End If
    Next r
    FindTableHeaderRow = firstFilled
End Function

' Derniere colonne avant la 1re colonne d'arret de la ligne d'en-tete (au moins labelCol).
Private Function FindCaptureLastCol(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal labelCol As Long) As Long
    Dim c As Long, maxC As Long

    maxC = GetLastUsedColSafe(ws) + 1
    For c = labelCol + 1 To maxC
        If IsCaptureStopHeader(HeaderCellValue(ws, headerRow, c)) Then Exit For
    Next c
    FindCaptureLastCol = c - 1
End Function

Private Function IsCaptureStopHeader(ByVal v As Variant) As Boolean
    Dim t As String
    If IsBlankCellValue(v) Then
        IsCaptureStopHeader = True
        Exit Function
    End If
    t = NormalizeBSMarkerText(CStr(v))      ' majuscules, sans accents ni retours a la ligne
    IsCaptureStopHeader = (InStr(1, t, "MASQUER") > 0 Or InStr(1, t, "COMMENTAIRE") > 0 _
                           Or InStr(1, t, "XREF") > 0)
End Function

' Valeur affichee d'une cellule d'en-tete : celle de sa zone fusionnee le cas echeant.
Private Function HeaderCellValue(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    If ws.Cells(r, c).MergeCells Then
        HeaderCellValue = ws.Cells(r, c).MergeArea.Cells(1, 1).value
    Else
        HeaderCellValue = ws.Cells(r, c).value
    End If
End Function

' Filtre Masquer sur chaque onglet qui en a une colonne, puis une image par tableau sur
' chaque onglet visible concerne (HasTableCapture). Le filtre est pose AVANT les images
' pour qu'elles n'aient que les lignes filtrees.
Private Sub ApplyMasquerFiltersAndPictures(ByVal wbOut As Workbook)
    Dim ws As Worksheet
    Dim masquerCell As Range
    Dim oldScreen As Boolean

    If wbOut Is Nothing Then Exit Sub

    ' CopyPicture / Paste passent par le presse-papiers, peu fiable tant que
    ' ScreenUpdating est desactive (cf. TransferLeadPicturesToDetails). Aucune activation
    ' ni selection (PasteRangePicture) : la fenetre du wbOut reste reduite.
    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = True

    ' Quadrillage masque AVANT les captures (xlScreen le reproduirait).
    HideGridlinesAllSheets wbOut

    For Each ws In wbOut.Worksheets
        Set masquerCell = FindMasquerCell(ws)
        If Not masquerCell Is Nothing Then
            modKETrace.LogKE "Colonne Masquer=" & masquerCell.Address(False, False), "ApplyMasquerFiltersAndPictures", ws.Name, wbOut.Name
            ApplyMasquerFilter ws, masquerCell
        End If
        If ws.Visible = xlSheetVisible And HasTableCapture(ws.Name) Then PasteFilteredTableAsPicture ws, masquerCell
    Next ws

    KeepWorkbookInBackground wbOut
    Application.ScreenUpdating = oldScreen
End Sub

' Onglets recevant une image de leur tableau : tous (etats classiques, detailles, LEADS,
' Autres...) SAUF BS / BS_detail, les pages de garde et de navigation (SOMMAIRE, TDM,
' NAV), la balance BG, les intercalaires (FS, FS Detailles, LEADS, Autres) et les
' onglets techniques.
Private Function HasTableCapture(ByVal sheetName As String) As Boolean
    Dim nm As String

    nm = Trim$(sheetName)
    Select Case UCase$(nm)
        Case UCase$(SH_BS), "BS_DETAIL", "SOMMAIRE", "TDM", "NAV", UCase$(SH_BG), _
             UCase$(SH_MAP), UCase$(SH_PARAM)
            Exit Function
    End Select
    If IsDividerSheetName(nm) Then Exit Function
    HasTableCapture = True
End Function

' Filtre automatique sur la colonne Masquer : exclut les lignes valant "Masquer".
Private Sub ApplyMasquerFilter(ByVal ws As Worksheet, ByVal masquerCell As Range)
    Dim lastRow As Long

    On Error GoTo EH
    lastRow = GetLastUsedRowSafe(ws)
    If lastRow <= masquerCell.Row Then Exit Sub

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(masquerCell, ws.Cells(lastRow, masquerCell.Column)).AutoFilter _
        Field:=1, Criteria1:="<>" & MASQUER_LABEL
    modKETrace.LogKE "Filtre Masquer applique", "ApplyMasquerFilter", ws.Name, ws.Parent.Name
    Exit Sub
EH:
    modKETrace.LogKE "Erreur filtre Masquer : " & Err.Number & " - " & Err.Description, "ApplyMasquerFilter", ws.Name, ws.Parent.Name
End Sub

' Copie en image chaque tableau SANS detail (groupes replies au niveau 1, lignes filtrees
' et colonnes masquees exclues, sans quadrillage) et la colle 3 colonnes a droite de la
' colonne Masquer (a defaut, de la derniere colonne utilisee), alignee sur son tableau.
' Zone : GetTableCaptureRange, decoupee par SplitTableBlocks. masquerCell peut etre Nothing.
Private Sub PasteFilteredTableAsPicture(ByVal ws As Worksheet, ByVal masquerCell As Range)
    Dim zone As Range
    Dim blocks As Collection
    Dim anchorCol As Long
    Dim n As Long

    On Error GoTo EH
    ' Capture sans detail : lignes de comptes repliees (etat final du wbOut).
    On Error Resume Next
    ws.Outline.ShowLevels RowLevels:=1
    On Error GoTo EH

    Set zone = GetTableCaptureRange(ws)
    If zone Is Nothing Then
        modKETrace.LogKE "Tableau introuvable : pas d'image", "PasteFilteredTableAsPicture", ws.Name, ws.Parent.Name
        Exit Sub
    End If

    If Not masquerCell Is Nothing Then anchorCol = masquerCell.Column Else anchorCol = GetLastUsedColSafe(ws)
    If anchorCol < zone.Column + zone.Columns.count - 1 Then anchorCol = zone.Column + zone.Columns.count - 1

    DeleteShapesByPrefix ws, MASQUER_PICTURE_NAME

    Set blocks = SplitTableBlocks(ws, zone)
    n = PasteTableBlockPictures(blocks, blocks, ws, anchorCol + MASQUER_PICTURE_OFFSET, MASQUER_PICTURE_NAME)
    modKETrace.LogKE CStr(n) & " image(s) pour " & CStr(blocks.count) & " tableau(x) de " & zone.Address(False, False), _
                     "PasteFilteredTableAsPicture", ws.Name, ws.Parent.Name
    Exit Sub
EH:
    Application.CutCopyMode = False
    modKETrace.LogKE "Erreur image tableau : " & Err.Number & " - " & Err.Description, "PasteFilteredTableAsPicture", ws.Name, ws.Parent.Name
End Sub

' Une image par tableau de srcBlocks, collee sur wsDest en colonne destCol, a hauteur de
' la 1re ligne visible du tableau de MEME RANG dans destBlocks (a defaut, de la ligne du
' tableau source). Images nommees picName_1, picName_2... Un tableau dont toutes les
' lignes sont masquees n'a pas d'image. Retourne le nombre d'images collees.
' Placement xlMove : chaque image suit son tableau quand les groupes se deplient
' (ExpandRowGroupsForOpening) ou se replient, sans se deformer.
Private Function PasteTableBlockPictures(ByVal srcBlocks As Collection, ByVal destBlocks As Collection, _
                                         ByVal wsDest As Worksheet, ByVal destCol As Long, _
                                         ByVal picName As String) As Long
    Dim i As Long
    Dim src As Range
    Dim destRow As Long
    Dim target As Range
    Dim shp As Shape

    For i = 1 To srcBlocks.count
        Set src = srcBlocks(i)
        If FirstVisibleRow(src) = 0 Then
            modKETrace.LogKE "Tableau " & CStr(i) & " entierement masque : pas d'image | " & _
                             src.Worksheet.Name & "!" & src.Address(False, False), _
                             "PasteTableBlockPictures", wsDest.Name, wsDest.Parent.Name
        Else
            destRow = 0
            If i <= destBlocks.count Then
                destRow = FirstVisibleRow(destBlocks(i))
                If destRow = 0 Then destRow = destBlocks(i).Row
            End If
            If destRow = 0 Then destRow = FirstVisibleRow(src)
            Set target = wsDest.Cells(destRow, destCol)

            Set shp = PasteRangePicture(src, wsDest, target)
            If shp Is Nothing Then
                modKETrace.LogKE "Copie image impossible apres 5 tentatives | tableau " & CStr(i) & " | " & _
                                 src.Worksheet.Name & "!" & src.Address(False, False), _
                                 "PasteTableBlockPictures", wsDest.Name, wsDest.Parent.Name
            Else
                shp.Name = picName & "_" & CStr(i)
                shp.Placement = xlMove
                PasteTableBlockPictures = PasteTableBlockPictures + 1
                modKETrace.LogKE "Image " & shp.Name & " : " & src.Worksheet.Name & "!" & src.Address(False, False) & _
                                 " -> " & target.Address(False, False), _
                                 "PasteTableBlockPictures", wsDest.Name, wsDest.Parent.Name
            End If
        End If
    Next i
End Function

' Supprime les images de tableau d'un onglet : nom egal a prefix ou commencant par prefix.
Private Sub DeleteShapesByPrefix(ByVal ws As Worksheet, ByVal prefix As String)
    Dim k As Long
    On Error Resume Next
    For k = ws.Shapes.count To 1 Step -1
        If StrComp(Left$(ws.Shapes(k).Name, Len(prefix)), prefix, vbTextCompare) = 0 Then ws.Shapes(k).Delete
    Next k
    On Error GoTo 0
End Sub

' Copie src en image et la colle sur wsDest, coin haut-gauche sur target, SANS selection
' ni activation : la fenetre du wbOut, reduite, ne peut pas rester active (Windows rend la
' main au wbSource), donc tout "Select" y echoue (erreur 1004 observee sur tous les
' onglets apres le premier). Collage par wsDest.Paste Destination (fonctionne sans
' activation : c'est ainsi que les images LEADS etaient deja collees), repli sur
' wsDest.Pictures.Paste. Succes mesure au nombre de formes (un collage sur presse-papiers
' invalide ne leve pas toujours d'erreur). Retourne la forme collee, Nothing apres 5 echecs.
Private Function PasteRangePicture(ByVal src As Range, ByVal wsDest As Worksheet, ByVal target As Range) As Shape
    Dim attempt As Long
    Dim shapesBefore As Long
    Dim shp As Shape

    For attempt = 1 To 5
        shapesBefore = wsDest.Shapes.count
        On Error Resume Next
        Application.CutCopyMode = False
        Err.Clear
        DoEvents
        src.CopyPicture Appearance:=xlScreen, Format:=xlPicture
        If Err.Number = 0 Then
            DoEvents          ' laisse le presse-papiers se remplir avant le collage
            wsDest.Paste Destination:=target
            If wsDest.Shapes.count = shapesBefore Then
                Err.Clear
                wsDest.Pictures.Paste
            End If
        End If
        On Error GoTo 0
        DoEvents
        If wsDest.Shapes.count > shapesBefore Then
            Set shp = wsDest.Shapes(wsDest.Shapes.count)
            Exit For
        End If
    Next attempt
    Application.CutCopyMode = False
    If shp Is Nothing Then Exit Function

    On Error Resume Next
    shp.Top = target.Top
    shp.Left = target.Left
    On Error GoTo 0
    Set PasteRangePicture = shp
End Function

' Regroupements de lignes (comptes des onglets detailles) conserves mais DEPLIES a
' l'ouverture du wbOut. Les lignes masquees hors regroupement (ex. lignes vides masquees
' de BS_detail) le restent : elles sont memorisees avant le depliage puis re-masquees.
' Le filtre "Masquer" est reapplique (ShowLevels peut re-afficher des lignes filtrees).
' Colonnes non modifiees (C:D de BS_detail restent repliees).
Private Sub ExpandRowGroupsForOpening(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim lastR As Long, r As Long
    Dim keepHidden As Range
    Dim hasGroups As Boolean

    If wb Is Nothing Then Exit Sub
    For Each ws In wb.Worksheets
        Set keepHidden = Nothing
        hasGroups = False
        lastR = GetLastUsedRowSafe(ws)
        On Error Resume Next
        For r = 1 To lastR
            If ws.rows(r).OutlineLevel > 1 Then
                hasGroups = True
            ElseIf ws.rows(r).Hidden Then
                If keepHidden Is Nothing Then Set keepHidden = ws.rows(r) Else Set keepHidden = Union(keepHidden, ws.rows(r))
            End If
        Next r
        If hasGroups Then
            ws.Outline.ShowLevels RowLevels:=8
            If Not keepHidden Is Nothing Then keepHidden.EntireRow.Hidden = True
            If ws.AutoFilterMode Then ws.AutoFilter.ApplyFilter
            modKETrace.LogKE "Regroupements de lignes deplies", "ExpandRowGroupsForOpening", ws.Name, wb.Name
        End If
        On Error GoTo 0
    Next ws
End Sub

' Quadrillage masque sur tous les onglets du wbOut via les vues de feuille de sa fenetre,
' sans activer aucun onglet. A faire AVANT les captures : une image xlScreen reproduit le
' quadrillage affiche.
Private Sub HideGridlinesAllSheets(ByVal wb As Workbook)
    Dim sv As Object
    Dim n As Long

    If wb Is Nothing Then Exit Sub
    On Error Resume Next
    For Each sv In wb.Windows(1).SheetViews
        Err.Clear
        sv.DisplayGridlines = False
        If Err.Number = 0 Then n = n + 1
    Next sv
    On Error GoTo 0
    modKETrace.LogKE "Quadrillage masque sur " & CStr(n) & " onglet(s) avant captures", "HideGridlinesAllSheets", , wb.Name
End Sub

' Premiere et derniere ligne non vides entre les colonnes firstCol et lastCol.
Private Function FindFilledRowBounds(ByVal ws As Worksheet, ByVal firstCol As Long, ByVal lastCol As Long, _
                                     ByRef firstRow As Long, ByRef lastRow As Long) As Boolean
    Dim lastR As Long
    Dim arr As Variant
    Dim r As Long, c As Long

    firstRow = 0
    lastRow = 0
    lastR = GetLastUsedRowSafe(ws)
    If lastR < 1 Then Exit Function

    arr = ReadBlockAs2D(ws.Range(ws.Cells(1, firstCol), ws.Cells(lastR, lastCol)))
    For r = 1 To UBound(arr, 1)
        For c = 1 To UBound(arr, 2)
            If Not IsBlankCellValue(arr(r, c)) Then
                If firstRow = 0 Then firstRow = r
                lastRow = r
                Exit For
            End If
        Next c
    Next r

    FindFilledRowBounds = (firstRow > 0)
End Function

Private Function ReadBlockAs2D(ByVal rng As Range) As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    If rng.Cells.count = 1 Then
        one(1, 1) = rng.value
        ReadBlockAs2D = one
    Else
        ReadBlockAs2D = rng.value
    End If
End Function

Private Function IsBlankCellValue(ByVal v As Variant) As Boolean
    If IsError(v) Then IsBlankCellValue = True: Exit Function
    If IsEmpty(v) Then IsBlankCellValue = True: Exit Function
    IsBlankCellValue = (Len(Trim$(CStr(v))) = 0)
End Function

' Etat final du wbSource : EasYFS seul visible ET onglet actif. L'activation est faite
' meme si le wbOut est le classeur actif : sinon le wbSource garde comme onglet actif une
' feuille masquee (ex. Mapping), qui reapparait au premier plan au lancement suivant.
Private Sub HideSourceSheetsAfterExport(ByVal wbSrc As Workbook)
    Dim ws As Worksheet
    Dim anchorName As String
    Dim wbPrev As Workbook
    Dim oldScreen As Boolean

    If wbSrc Is Nothing Then Exit Sub

    anchorName = GetSourceVisibleAnchorSheetName(wbSrc)
    If Len(anchorName) = 0 Then Exit Sub

    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next
    Set wbPrev = ActiveWorkbook
    wbSrc.Worksheets(anchorName).Visible = xlSheetVisible
    If Not wbSrc Is wbPrev Then wbSrc.Activate
    wbSrc.Worksheets(anchorName).Activate

    For Each ws In wbSrc.Worksheets
        If StrComp(ws.Name, anchorName, vbTextCompare) <> 0 Then
            If ws.Visible <> xlSheetVeryHidden Then ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    If Not wbPrev Is Nothing Then
        If Not wbPrev Is wbSrc Then wbPrev.Activate
    End If
    On Error GoTo 0
    Application.ScreenUpdating = oldScreen
End Sub

Private Function GetSourceVisibleAnchorSheetName(ByVal wbSrc As Workbook) As String
    If wbSrc Is Nothing Then Exit Function

    ' Seul l'accueil EasYFS reste affiche en fin de session. "LEADS" est desormais un
    ' onglet intercalaire : il est masque comme tous les autres, jamais retenu ici.
    If Not FindWorksheetByNameCI(wbSrc, SH_EASYFS) Is Nothing Then
        GetSourceVisibleAnchorSheetName = FindWorksheetByNameCI(wbSrc, SH_EASYFS).Name
    ElseIf Not FindWorksheetByNameCI(wbSrc, SH_HOME) Is Nothing Then
        GetSourceVisibleAnchorSheetName = SH_HOME
    ElseIf wbSrc.Worksheets.count > 0 Then
        GetSourceVisibleAnchorSheetName = wbSrc.Worksheets(1).Name
    End If
End Function

' ============================================================
' AFFICHAGE PENDANT LE FLUX
' Pendant toute la generation, seul le wbSource (onglet EasYFS) est affiche :
'   - ShowSourceHome           : wbSource au premier plan sur EasYFS, ecran rafraichi ;
'                                fond de tous les formulaires, messages et boites de dialogue.
'   - SendWorkbookToBackground : fenetre du wbOut REDUITE des sa creation. Elle reste une
'                                fenetre Excel normale (activation, selection, CopyPicture,
'                                export PDF inchanges) mais n'apparait jamais a l'ecran : plus
'                                de fond gris ni de defilement des onglets pendant les captures.
'   - RevealExportedWorkbook   : affiche le wbOut une fois enregistre (nom definitif) et pret.
' ============================================================
Public Sub ShowSourceHome()
    Dim anchorName As String
    Dim w As Window

    On Error Resume Next
    anchorName = GetSourceVisibleAnchorSheetName(ThisWorkbook)
    Set w = ThisWorkbook.Windows(1)
    If Not w.Visible Then w.Visible = True
    If w.WindowState = xlMinimized Then w.WindowState = xlMaximized
    ThisWorkbook.Activate
    If Len(anchorName) > 0 Then
        If ThisWorkbook.Worksheets(anchorName).Visible = xlSheetVisible Then
            If Not ActiveSheet Is ThisWorkbook.Worksheets(anchorName) Then ThisWorkbook.Worksheets(anchorName).Activate
        End If
    End If
    On Error GoTo 0
    RepaintBackdrop
End Sub

' Rafraichit les fenetres affichees (onglet EasYFS) sans quitter le mode ecran fige :
' une zone decouverte pendant que ScreenUpdating = False resterait grise.
Public Sub RepaintBackdrop()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    If Not prevScreen Then Application.ScreenUpdating = True
    DoEvents
    If Not prevScreen Then Application.ScreenUpdating = False
End Sub

' Fenetre du wbOut reduite (barre des taches) sans animation : masquee, reduite, puis
' re-affichee reduite. Une fenetre reduite ne reste pas active : le wbSource redevient le
' classeur actif. Toute la construction du wbOut passe donc par des references explicites,
' sans ActiveSheet, Select ni Activate (qui de plus re-afficheraient la fenetre).
Private Sub SendWorkbookToBackground(ByVal wb As Workbook)
    Dim w As Window

    If wb Is Nothing Then Exit Sub
    On Error Resume Next
    Set w = wb.Windows(1)
    w.Visible = False
    w.WindowState = xlMinimized
    w.Visible = True
    If w.WindowState <> xlMinimized Then w.WindowState = xlMinimized
    On Error GoTo 0
    RepaintBackdrop
    modKETrace.LogKE "Fenetre wbOut reduite (construction en arriere-plan)", "SendWorkbookToBackground", , wb.Name
End Sub

' Filet : si une activation a restaure la fenetre du wbOut, elle est reduite a nouveau.
' Aussi appele apres l'export PDF (fermeture du classeur temporaire).
Public Sub KeepWorkbookInBackground(ByVal wb As Workbook)
    If wb Is Nothing Then Exit Sub
    On Error Resume Next
    If wb.Windows(1).WindowState <> xlMinimized Then
        wb.Windows(1).WindowState = xlMinimized
        modKETrace.LogKE "Fenetre wbOut restauree par Excel : reduite a nouveau", "KeepWorkbookInBackground", , wb.Name
        RepaintBackdrop
    End If
    On Error GoTo 0
End Sub

' Affiche le wbOut termine (deja enregistre sous son nom definitif) au premier plan, sur
' NAV. Etat de fenetre repris du wbSource (agrandie par defaut). La vue d'ouverture est
' posee fenetre visible, puis le fichier est re-enregistre : enregistre fenetre reduite,
' il s'ouvrirait sinon reduit, sans ses zooms.
Public Sub RevealExportedWorkbook(ByVal wb As Workbook)
    Dim oldScreen As Boolean
    Dim oldAlerts As Boolean
    Dim targetState As XlWindowState

    If wb Is Nothing Then Exit Sub
    oldScreen = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    On Error Resume Next
    targetState = ThisWorkbook.Windows(1).WindowState
    If targetState = xlMinimized Or targetState = 0 Then targetState = xlMaximized
    With wb.Windows(1)
        .Visible = True
        .WindowState = targetState
    End With
    ActivateWorkbookOnOpeningView wb
    Application.ScreenUpdating = True
    DoEvents
    Application.DisplayAlerts = False
    Err.Clear
    wb.Save
    If Err.Number <> 0 Then modKETrace.LogKE "WARN | Re-enregistrement apres affichage impossible : " & Err.Number & " - " & Err.Description, "RevealExportedWorkbook", , wb.Name
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    Application.ScreenUpdating = oldScreen
End Sub

' Vue d'ouverture du wbOut : chaque onglet visible en haut a gauche, zoom propre a
' chaque onglet (voir GetOpeningZoomForSheet), puis NAV seule selectionnee. Appele par
' RevealExportedWorkbook (fenetre visible), qui re-enregistre ensuite le fichier.
' Reglages poses sur la fenetre du wbOut (et non ActiveWindow).
' Ne deplace aucun onglet : l'ordre fixe par ApplyFinalWorkbookDisplayOrder est conserve.
Public Sub ActivateWorkbookOnOpeningView(ByVal wbOut As Workbook)
    Dim ws As Worksheet
    Dim wsOpen As Worksheet
    Dim openName As String
    Dim w As Window

    If wbOut Is Nothing Then Exit Sub

    On Error Resume Next
    wbOut.Activate
    Set w = wbOut.Windows(1)
    For Each ws In wbOut.Worksheets
        If ws.Visible = xlSheetVisible Then
            ws.Select   ' Select (et non Activate) : evite un groupe de feuilles residuel.
            ws.DisplayPageBreaks = False
            If Not w Is Nothing Then
                w.View = xlNormalView
                w.DisplayGridlines = False
                w.Zoom = GetOpeningZoomForSheet(ws.Name)
                w.ScrollRow = 1
                w.ScrollColumn = 1
            End If
            ws.Range("A1").Select
        End If
    Next ws

    ' Onglet affiche a l'ouverture : NAV, seule feuille selectionnee (Replace:=True
    ' annule tout groupe de feuilles). Repli sur CDR si NAV est absente.
    openName = "NAV"
    If FindWorksheetByNameCI(wbOut, openName) Is Nothing Then openName = ResolvePdfSheetName(wbOut, "CDR")
    Set wsOpen = FindWorksheetByNameCI(wbOut, openName)
    If Not wsOpen Is Nothing Then
        If wsOpen.Visible = xlSheetVisible Then
            wsOpen.Select Replace:=True
            wsOpen.Activate
        End If
    End If
    On Error GoTo 0
End Sub

' Zoom a l'ouverture du wbOut :
'   intercalaires (FS, FS Detailles, LEADS, Autres)       : 100 %
'   NAV                                                   :  80 %
'   etats BS a SIG (BS, BS_detail, ACTIF, PASSIF, CDR, SIG) :  65 %
'   leads A a I (et leurs anciens noms _detail)           :  65 %
'   tous les autres onglets (BG, CAF, BFR, TFT...)        :  60 %
Private Function GetOpeningZoomForSheet(ByVal sheetName As String) As Long
    Dim nm As String
    nm = UCase$(Trim$(sheetName))

    If IsDividerSheetName(sheetName) Then
        GetOpeningZoomForSheet = 100
    ElseIf nm = "NAV" Then
        GetOpeningZoomForSheet = 80
    ElseIf IsLeadCategorySheetName(sheetName) Then
        GetOpeningZoomForSheet = 65
    Else
        Select Case nm
            Case UCase$(SH_BS), "BS_DETAIL", "ACTIF", "PASSIF", "CDR", UCase$(SH_SIG), _
                 "ACTIF_DETAIL", "PASSIF_DETAIL", "CDR_DETAIL", "SIG_DETAIL"
                GetOpeningZoomForSheet = 65
            Case Else
                GetOpeningZoomForSheet = 60
        End Select
    End If
End Function

' Onglets intercalaires du wbOut : FS, FS Detailles (ou ancien nom "Detailles"), LEADS, Autres.
Private Function IsDividerSheetName(ByVal sheetName As String) As Boolean
    Dim nm As String
    nm = Trim$(sheetName)
    Select Case UCase$(nm)
        Case "FS", "LEADS", "AUTRES"
            IsDividerSheetName = True
        Case Else
            IsDividerSheetName = (StrComp(nm, SH_DETAILLES(), vbTextCompare) = 0) _
                              Or (StrComp(nm, "D" & ChrW$(233) & "taill" & ChrW$(233) & "s", vbTextCompare) = 0)
    End Select
End Function

' ============================================================
' HELPERS INTERNES
' ============================================================
Private Sub PurgeZeroRowsBS(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim vE As Variant, vF As Variant

    On Error GoTo EH

    On Error Resume Next
    Set ws = wb.Worksheets(SH_BS)
    On Error GoTo EH
    If ws Is Nothing Then GoTo CleanExit

    lastRow = ws.Cells(ws.rows.count, 1).End(xlUp).Row
    If lastRow < 2 Then GoTo CleanExit

    For i = lastRow To 2 Step -1
        vE = ws.Cells(i, 5).value
        vF = ws.Cells(i, 6).value
        If vE = "" Or vF = "" Then GoTo NextRow
        If Not IsNumeric(vE) Or Not IsNumeric(vF) Then GoTo NextRow
        If CDbl(vE) = 0 And CDbl(vF) = 0 Then
            ws.rows(i).Delete
        End If
NextRow:
    Next i

CleanExit:
    Exit Sub
EH:
    Debug.Print "PurgeZeroRowsBS error " & Err.Number & " : " & Err.Description
    Resume CleanExit
End Sub

Private Sub SupprimerPremiereLigneBSActif(ByVal wbOut As Workbook)
    ' AJOUT: supprime uniquement la ligne 1 de BS et ACTIF dans le wbOut, apres copie en valeurs et avant creation des details.
    If wbOut Is Nothing Then
        modKETrace.LogKE "wbOut non initialise : suppression ligne 1 BS/ACTIF ignoree", "SupprimerPremiereLigneBSActif"
        Exit Sub
    End If

    SupprimerPremiereLigneSiOngletExiste wbOut, SH_BS   ' AJOUT: cible stricte BS.
    ' ACTIF : aucune suppression de ligne 1, a aucun moment du traitement.
End Sub

Private Sub SupprimerPremiereLigneSiOngletExiste(ByVal wbOut As Workbook, ByVal sheetName As String)
    Dim ws As Worksheet

    If StrComp(Trim$(sheetName), "ACTIF", vbTextCompare) = 0 Then Exit Sub   ' ACTIF : ligne 1 intouchable

    On Error Resume Next
    Set ws = wbOut.Worksheets(sheetName)
    On Error GoTo EH

    If ws Is Nothing Then
        modKETrace.LogKE "Onglet absent : ligne 1 non supprimee", "SupprimerPremiereLigneBSActif", sheetName, wbOut.Name ' AJOUT: trace claire sans interrompre le process.
        Exit Sub
    End If

    SupprimerLigne1EtConserverGroupements ws ' MODIF: suppression dynamique avec reconstruction des groupements de lignes.
    modKETrace.LogKE "Traitement ligne 1 termine", "SupprimerPremiereLigneBSActif", sheetName, wbOut.Name ' MODIF: trace neutre, la procedure interne signale les cas proteges/vides.
    Exit Sub
EH:
    modKETrace.LogKE "Erreur suppression ligne 1 : " & Err.Number & " - " & Err.Description, "SupprimerPremiereLigneBSActif", sheetName, wbOut.Name ' AJOUT: erreur tracee sans casser tout l'export.
End Sub

Private Sub SupprimerLigne1EtConserverGroupements(ByVal ws As Worksheet)
    ' MODIF: capture les OutlineLevel avant suppression, supprime la ligne 1, puis reconstruit les groupes decales de -1.
    Dim lastRow As Long
    Dim newLastRow As Long
    Dim r As Long
    Dim lvl As Long
    Dim maxLevel As Long
    Dim groupStart As Long
    Dim groupEnd As Long
    Dim targetRow As Long
    Dim outlineLevels() As Long
    Dim hiddenStates() As Boolean
    Dim summaryRowSetting As Long

    On Error GoTo EH
    If ws Is Nothing Then Exit Sub

    If ws.ProtectContents Then                                             ' MODIF: feuille protegee signalee sans planter le process.
        modKETrace.LogKE "Feuille protegee : ligne 1 non supprimee", "SupprimerLigne1EtConserverGroupements", ws.Name, ws.Parent.Name
        Exit Sub
    End If

    lastRow = GetLastUsedRowSafe(ws)                                       ' MODIF: scan dynamique des lignes utilisees uniquement.
    If lastRow < 1 Then
        modKETrace.LogKE "Feuille vide : ligne 1 non supprimee", "SupprimerLigne1EtConserverGroupements", ws.Name, ws.Parent.Name
        Exit Sub
    End If

    summaryRowSetting = ws.Outline.SummaryRow                              ' MODIF: conserve le parametre de synthese du plan.
    ReDim outlineLevels(1 To lastRow)
    ReDim hiddenStates(1 To lastRow)

    For r = 1 To lastRow                                                   ' MODIF: memorise les niveaux existants avant suppression.
        outlineLevels(r) = CLng(ws.rows(r).OutlineLevel)
        hiddenStates(r) = CBool(ws.rows(r).Hidden)
        If outlineLevels(r) > maxLevel Then maxLevel = outlineLevels(r)
    Next r

    ws.rows(1).Delete Shift:=xlUp                                          ' MODIF: suppression unique de la ligne 1.
    modKETrace.LogKE "Ligne 1 supprimee", "SupprimerLigne1EtConserverGroupements", ws.Name, ws.Parent.Name

    If lastRow < 2 Or maxLevel <= 1 Then Exit Sub                          ' MODIF: aucun regroupement valide a reconstruire.

    newLastRow = lastRow - 1
    NettoyerGroupementsLignes ws, newLastRow                               ' MODIF: retire les anciens plans de lignes pour eviter les regroupements parasites.
    ws.Outline.SummaryRow = summaryRowSetting                              ' MODIF: restaure le parametre de synthese avant reconstruction.

    For lvl = 2 To maxLevel                                                ' MODIF: reconstruit les niveaux imbriques du plus externe au plus interne.
        groupStart = 0
        groupEnd = 0

        For r = 2 To lastRow + 1                                           ' MODIF: ancienne ligne r devient r-1 apres suppression.
            If r <= lastRow And outlineLevels(r) >= lvl Then
                targetRow = r - 1
                If groupStart = 0 Then groupStart = targetRow
                groupEnd = targetRow
            ElseIf groupStart > 0 Then
                If groupEnd > groupStart Then                              ' MODIF: evite les regroupements d'une seule ligne ou invalides.
                    ws.rows(CStr(groupStart) & ":" & CStr(groupEnd)).Group
                End If
                groupStart = 0
                groupEnd = 0
            End If
        Next r
    Next lvl

    For r = 2 To lastRow                                                   ' MODIF: restaure l'etat masque/visible avec decalage -1.
        targetRow = r - 1
        If targetRow >= 1 And targetRow <= newLastRow Then
            ws.rows(targetRow).Hidden = hiddenStates(r)
        End If
    Next r
    Exit Sub
EH:
    modKETrace.LogKE "Erreur conservation groupements : " & Err.Number & " - " & Err.Description, "SupprimerLigne1EtConserverGroupements", ws.Name, ws.Parent.Name ' MODIF: trace claire sans toucher aux autres onglets.
End Sub

Private Sub NettoyerGroupementsLignes(ByVal ws As Worksheet, ByVal lastRow As Long)
    ' MODIF: nettoie uniquement les groupements de lignes de la feuille cible, sans toucher aux colonnes groupees.
    Dim i As Long

    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    If lastRow < 1 Then Exit Sub

    For i = 1 To 8                                                        ' MODIF: Excel limite les plans a 8 niveaux ; repeter Ungroup vide les anciens groupes.
        ws.rows("1:" & CStr(lastRow)).Ungroup
    Next i
    On Error GoTo 0
End Sub
' Liste centralisee des onglets internes jamais exportes vers wbOut.
' C'est ici et uniquement ici qu'on ajoute/retire un onglet exclu.
' Onglets du wbSource jamais copies vers wbOut : accueil / interface du generateur
' et feuilles techniques. Mapping et Param ne servent qu'aux formules du wbSource :
' le wbOut etant en valeurs, ils n'y sont pas necessaires.
' Anciens onglets "FS PDF" (ACTIF PDF, PASSIF PDF, CDR PDF, SIG PDF) et intercalaire PDF :
' encore presents dans le wbSource tant qu'ils n'ont pas ete supprimes a la main, ils ne
' sont plus ni copies ni exportes (le PDF part des tableaux du wbOut, voir modExportPDF).
Private Function IsExcludedFromExport(ByVal nm As String) As Boolean
    Select Case nm
        Case UCase$(SH_EASYFS), "PARAM", "MAPPING", "ACCUEIL", "CENTRAL", "CONSOL", UCase$(SH_PDF_DIVIDER), _
             "ACTIF" & PDF_VARIANT_SUFFIX, "PASSIF" & PDF_VARIANT_SUFFIX, "CDR" & PDF_VARIANT_SUFFIX, "SIG" & PDF_VARIANT_SUFFIX
            IsExcludedFromExport = True
    End Select
End Function

' Bloc LEADS du wbOut : onglet intercalaire "LEADS", leads A a I et leurs detailles.
Private Function IsLeadBlockSheetName(ByVal sheetName As String) As Boolean
    IsLeadBlockSheetName = (StrComp(Trim$(sheetName), "LEADS", vbTextCompare) = 0) _
                           Or IsLeadCategorySheetName(sheetName)
End Function

' Tous les onglets metier sont exportes quel que soit le mode, sauf le bloc LEADS,
' reserve aux modes emAll et emLeads. (Avant, les etats ACTIF..TFT absents en emFS /
' emLeads etaient de toute facon recopies du wbSource pour le PDF.)
Private Function ShouldExportSheet(ByVal sheetName As String, ByVal mode As eExportMode) As Boolean
    If IsExcludedFromExport(UCase$(Trim$(sheetName))) Then Exit Function

    If IsLeadBlockSheetName(sheetName) Then
        ShouldExportSheet = IncludesLeadBlock(mode)
        Exit Function
    End If

    ShouldExportSheet = True
End Function

Private Function IncludesLeadBlock(ByVal mode As eExportMode) As Boolean
    IncludesLeadBlock = (mode = emAll Or mode = emLeads)
End Function

' Filet de securite : aucun onglet du bloc LEADS hors des modes qui l'exportent.
Private Sub PruneExportSheetsByMode(ByVal wbOut As Workbook, ByVal mode As eExportMode)
    Dim ws As Worksheet
    If IncludesLeadBlock(mode) Then Exit Sub
    Application.DisplayAlerts = False
    For Each ws In wbOut.Worksheets
        If IsLeadBlockSheetName(ws.Name) Then
            On Error Resume Next
            ws.Delete
            On Error GoTo 0
        End If
    Next ws
    Application.DisplayAlerts = True
End Sub

Private Sub PrepareBS_ForExport(ByVal wbOut As Workbook, ByVal wsBS As Worksheet)
    wsBS.rows(1).Hidden = True
    BSX_ApplyRowGroupings wsBS
    BSX_HideRowsWhereGHBlank_InRanges wsBS
End Sub

Private Sub PrepareSIG_ForExport(ByVal wbOut As Workbook, ByVal wsSIG As Worksheet)
    ' Pas de prep specifique SIG pour l'instant
End Sub

Private Sub RefreshBSMarkersAndPageBreaks(ByVal wbOut As Workbook)
    Dim unitLabel As String

    unitLabel = GetBSMarkerUnitLabel()
    ApplyBSMarkersAndPageBreaksToSheet wbOut, SH_BS, unitLabel
    ApplyBSMarkersAndPageBreaksToSheet wbOut, "BS_detail", unitLabel
End Sub

Private Sub ApplyBSMarkersAndPageBreaksToSheet(ByVal wbOut As Workbook, ByVal sheetName As String, ByVal unitLabel As String)
    Dim ws As Worksheet
    Dim markers As Range

    On Error Resume Next
    Set ws = wbOut.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    Set markers = BuildBSMarkerRange(ws, unitLabel)
    DeleteSheetScopedNameIfExists ws, "BSMarker"
    If markers Is Nothing Then
        modKETrace.LogKE "BSMarker introuvable", "ApplyBSMarkersAndPageBreaksToSheet", ws.Name, wbOut.Name
        Exit Sub
    End If

    ' RefersTo recoit la plage elle-meme : l'adresse texte d'une plage multi-zones
    ' ("[Classeur]BS!$B$2,$B$47,$B$82") est refusee par Excel (erreur 1004 "formule").
    ws.names.Add Name:="BSMarker", RefersTo:=markers
    ApplyBSPageBreaksFromMarker ws, markers
    ws.DisplayPageBreaks = False
    modKETrace.LogKE "BSMarker=" & markers.Address(False, False), "ApplyBSMarkersAndPageBreaksToSheet", ws.Name, wbOut.Name
End Sub

Private Function GetBSMarkerUnitLabel() As String
    If gGenerateInKE Then
        GetBSMarkerUnitLabel = "en K" & ChrW$(8364)
    Else
        GetBSMarkerUnitLabel = "en euros"
    End If
End Function

Private Function BuildBSMarkerRange(ByVal ws As Worksheet, ByVal unitLabel As String) As Range
    Dim markerLabels As Variant
    Dim i As Long
    Dim foundCell As Range
    Dim markers As Range
    Dim seen As Object

    Set seen = CreateObject("Scripting.Dictionary")
    markerLabels = Array("ACTIF", "PASSIF", "COMPTE DE RESULTAT")

    For i = LBound(markerLabels) To UBound(markerLabels)
        Set foundCell = FindBSMarkerCell(ws, CStr(markerLabels(i)), unitLabel)
        If Not foundCell Is Nothing Then
            If Not seen.Exists(foundCell.Address(True, True, xlA1)) Then
                seen.Add foundCell.Address(True, True, xlA1), True
                If markers Is Nothing Then
                    Set markers = foundCell
                Else
                    Set markers = Union(markers, foundCell)
                End If
            End If
        End If
    Next i

    Set BuildBSMarkerRange = markers
End Function

Private Function FindBSMarkerCell(ByVal ws As Worksheet, ByVal markerLabel As String, ByVal unitLabel As String) As Range
    Dim cell As Range
    Dim foundCell As Range
    Dim normalizedMarker As String
    Dim normalizedTarget As String
    Dim normalizedFormula As String
    Dim normalizedValue As String

    If ws Is Nothing Then Exit Function
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then Exit Function

    normalizedMarker = NormalizeBSMarkerText(markerLabel)
    normalizedTarget = NormalizeBSMarkerText(markerLabel & " - " & unitLabel)
    For Each cell In ws.UsedRange.Cells
        normalizedValue = NormalizeBSMarkerText(CStr(cell.value))
        If normalizedValue = normalizedTarget _
           Or normalizedValue = normalizedMarker _
           Or Left$(normalizedValue, Len(normalizedMarker & " - ")) = normalizedMarker & " - " _
           Or NormalizeBSMarkerText(modDetailsBuilder.FirstTextLine(CStr(cell.value))) = normalizedMarker Then
            Set foundCell = cell
            Exit For
        End If

        normalizedFormula = NormalizeBSMarkerText(CStr(cell.Formula))
        If Len(normalizedFormula) > 0 Then
            If InStr(1, normalizedFormula, normalizedMarker, vbTextCompare) > 0 _
               And InStr(1, normalizedFormula, "PARAM!", vbTextCompare) > 0 _
               And InStr(1, normalizedFormula, "B7", vbTextCompare) > 0 Then
                Set foundCell = cell
                Exit For
            End If
        End If
    Next cell

    Set FindBSMarkerCell = foundCell
End Function

Private Function NormalizeBSMarkerText(ByVal rawText As String) As String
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

    NormalizeBSMarkerText = txt
End Function

Private Sub DeleteSheetScopedNameIfExists(ByVal ws As Worksheet, ByVal localName As String)
    On Error Resume Next
    ws.names(localName).Delete
    On Error GoTo 0
End Sub

Private Sub ApplyBSPageBreaksFromMarker(ByVal ws As Worksheet, ByVal markers As Range)
    Dim rowMap As Object
    Dim cell As Range
    Dim rows() As Long
    Dim itemRows As Variant
    Dim i As Long
    Dim j As Long
    Dim tmp As Long

    If ws Is Nothing Or markers Is Nothing Then Exit Sub

    Set rowMap = CreateObject("Scripting.Dictionary")
    For Each cell In markers.Cells
        If Not rowMap.Exists(CStr(cell.Row)) Then rowMap.Add CStr(cell.Row), CLng(cell.Row)
    Next cell

    If rowMap.count = 0 Then Exit Sub

    ws.ResetAllPageBreaks
    ReDim rows(1 To rowMap.count)
    itemRows = rowMap.Items
    For i = 0 To rowMap.count - 1
        rows(i + 1) = CLng(itemRows(i))
    Next i

    For i = LBound(rows) To UBound(rows) - 1
        For j = i + 1 To UBound(rows)
            If rows(j) < rows(i) Then
                tmp = rows(i)
                rows(i) = rows(j)
                rows(j) = tmp
            End If
        Next j
    Next i

    ' Le premier marker ouvre deja la premiere page.
    For i = LBound(rows) + 1 To UBound(rows)
        If rows(i) > 1 Then ws.HPageBreaks.Add Before:=ws.rows(rows(i))
    Next i
End Sub

Public Sub BSX_HideRowsWhereGHBlank_InRanges(ByVal wsBS As Worksheet)
    BSX_HideRowsWhereGHBlank_Range wsBS, 13, 54
    BSX_HideRowsWhereGHBlank_Range wsBS, 59, 92
    BSX_HideRowsWhereGHBlank_Range wsBS, 97, 159
End Sub

Private Sub BSX_HideRowsWhereGHBlank_Range(ByVal wsBS As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim r As Long
    For r = r1 To r2
        wsBS.rows(r).Hidden = (BSX_IsBlank(wsBS.Cells(r, "G").value) And BSX_IsBlank(wsBS.Cells(r, "H").value))
    Next r
End Sub

Private Function BSX_IsBlank(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then BSX_IsBlank = True: Exit Function
    BSX_IsBlank = (Len(Trim$(CStr(v))) = 0)
End Function

Public Sub BSX_ApplyRowGroupings(ByVal wsBS As Worksheet)
    On Error Resume Next
    wsBS.rows("1:" & wsBS.rows.count).Ungroup
    wsBS.Cells.ClearOutline
    On Error GoTo 0
    wsBS.rows("13:54").Group
    wsBS.rows("59:92").Group
    wsBS.rows("97:159").Group
    wsBS.Outline.SummaryRow = xlSummaryBelow
End Sub

Public Sub ApplyGrouping_WbOut(ByVal wb As Workbook)
    Dim bsRanges As Variant
    bsRanges = Array(Array(13, 54), Array(59, 90), Array(94, 149))
    GroupRowsIfSheetExists wb, SH_BS, bsRanges

    Dim sigRanges As Variant
    sigRanges = Array( _
        Array(11, 12), Array(14, 16), Array(19, 20), Array(23, 24), _
        Array(26, 30), Array(32, 37), Array(39, 42), Array(44, 48))
    GroupRowsIfSheetExists wb, SH_SIG, sigRanges
End Sub

Public Sub GroupRowsIfSheetExists(ByVal wb As Workbook, ByVal sheetName As String, ByVal ranges As Variant)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    Dim i As Long
    For i = LBound(ranges) To UBound(ranges)
        ws.rows(CLng(ranges(i)(0)) & ":" & CLng(ranges(i)(1))).Group
    Next i
End Sub

Private Sub CopyOutlines_FromSourceToOut(ByVal wsSrc As Worksheet, ByVal wsDst As Worksheet, Optional ByVal rowOffset As Long = 0)
    If wsSrc Is Nothing Or wsDst Is Nothing Then Exit Sub
    Dim lastR As Long, r As Long, lastC As Long, c As Long, dstRow As Long
    lastR = GetLastUsedRowSafe(wsSrc)
    lastC = GetLastUsedColSafe(wsSrc)
    If lastR + rowOffset > GetLastUsedRowSafe(wsDst) Then lastR = GetLastUsedRowSafe(wsDst) - rowOffset ' MODIF: borne adaptee si les lignes destination sont decalees.
    On Error Resume Next
    If rowOffset <> 0 Then NettoyerGroupementsLignes wsDst, GetLastUsedRowSafe(wsDst) ' MODIF: evite les anciens groupes parasites avant recopie decalee.
    wsDst.Outline.SummaryRow = wsSrc.Outline.SummaryRow
    For r = 1 To lastR
        dstRow = r + rowOffset                                             ' MODIF: applique les OutlineLevel avec decalage dynamique, ex. BS apres suppression ligne 1.
        If dstRow >= 1 And dstRow <= wsDst.rows.count Then
            wsDst.rows(dstRow).OutlineLevel = wsSrc.rows(r).OutlineLevel
            wsDst.rows(dstRow).Hidden = wsSrc.rows(r).Hidden
        End If
    Next r
    For c = 1 To lastC
        wsDst.Columns(c).OutlineLevel = wsSrc.Columns(c).OutlineLevel       ' INCHANGE: ne modifie pas les groupements de colonnes.
    Next c
    On Error GoTo 0
End Sub
Private Sub EnsureCDColumnsGroupedCollapsed(ByVal wb As Workbook, ByVal sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.Columns("C:D").Ungroup
    ws.Columns("C:D").Group
    ws.Outline.ShowLevels ColumnLevels:=1
    On Error GoTo 0
End Sub

Public Sub CollapseAllGroupedSheetsToLevel1(ByVal wb As Workbook)
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        On Error Resume Next
        ws.Outline.ShowLevels RowLevels:=1
        On Error GoTo 0
    Next ws
End Sub


Public Sub SetGridlinesOff_AllSheetsViews(ByVal wb As Workbook)
    Dim w As Window, ws As Worksheet
    On Error Resume Next
    For Each w In wb.Windows
        w.DisplayGridlines = False
        For Each ws In wb.Worksheets
            ws.Activate
            w.DisplayGridlines = False
        Next ws
    Next w
    On Error GoTo 0
End Sub

Public Sub HideSheetByNameCI(ByVal wbOut As Workbook, ByVal targetName As String)
    Dim ws As Worksheet
    For Each ws In wbOut.Worksheets
        If LCase$(ws.Name) = LCase$(targetName) Then
            ws.Visible = xlSheetHidden
            Exit Sub
        End If
    Next ws
End Sub

' Appelee avec False par les formulaires d'import (frmImportBalanceV6, frmBGControl,
' RunCompareFlow, RunAfterBGError). BG, BS, Mapping et SIG ne sont plus affiches :
' l'import et le mapping ecrivent directement dans les feuilles masquees, et afficher
' ces onglets faisait defiler la barre d'onglets jusqu'a Mapping et ralentissait le flux.
Public Sub EnsureWorkingSheetsHidden(ByVal bHide As Boolean)
    Dim ws As Worksheet
    Dim shNames As Variant
    Dim i As Long
    If Not bHide Then Exit Sub
    shNames = Array(SH_BG, SH_BS, SH_MAP, SH_SIG)
    On Error Resume Next
    For i = LBound(shNames) To UBound(shNames)
        Set ws = Nothing
        Set ws = ThisWorkbook.Worksheets(CStr(shNames(i)))
        If Not ws Is Nothing Then
            ws.Visible = IIf(bHide, xlSheetHidden, xlSheetVisible)
        End If
    Next i
    On Error GoTo 0
End Sub

Private Function GetExportModeFromFrmLeadMeta() As eExportMode
    If gExportMode = 0 Then gExportMode = emFS
    GetExportModeFromFrmLeadMeta = gExportMode
End Function

' ============================================================
' COMPOSITION DES DEUX EXPORTS
'
' Les deux formats ont des compositions differentes, chacune definie par une
' liste explicite (jamais deduite des feuilles visibles ni de la selection) :
'   - PDF   : GetPdfLogicalOrder      (13 onglets, ordre strict)
'   - Excel : GetWbOutSheetOrder      (ordre strict des onglets du wbOut)
' Toutes les feuilles du wbOut sont produites une seule fois (copie en valeurs
' du wbSource + onglets detailles) ; le wbSource n'est JAMAIS modifie.
' ============================================================

' PDF : noms logiques des onglets du classeur PDF temporaire (modExportPDF), dans
' l'ordre du PDF. Jamais dans le PDF : BS, BS_detail, NAV, BG, FS, Detailles, Autres,
' LEADS, leads A a I et leurs detailles, Synthese bilan / SIG.
' ACTIF..SIG : copies de ACTIF_detail..SIG_detail sans les comptes (vue synthetique).
' TDM : table des matieres, non numerotee, colonne Pages remplie par modExportPDF.
Public Function GetPdfLogicalOrder() As Variant
    GetPdfLogicalOrder = Array( _
        "SOMMAIRE", "TDM", _
        "ACTIF", "PASSIF", "CDR", "SIG", _
        "ACTIF_DETAIL", "PASSIF_DETAIL", "CDR_DETAIL", "SIG_DETAIL", _
        "CAF", "BFR", "TFT")
End Function

Public Function ResolvePdfSheetName(ByVal wb As Workbook, ByVal logicalName As String) As String
    Dim candidates As Variant
    Dim i As Long
    Dim ws As Worksheet

    If wb Is Nothing Then Exit Function

    candidates = GetPdfSheetNameCandidates(logicalName)
    For i = LBound(candidates) To UBound(candidates)
        Set ws = FindWorksheetByNameCI(wb, CStr(candidates(i)))
        If Not ws Is Nothing Then
            ResolvePdfSheetName = ws.Name
            Exit Function
        End If
    Next i
End Function

' Retire du wbOut l'onglet TDM (table des matieres du PDF), une fois le PDF produit
' (ou directement si le PDF est desactive) : il n'appartient pas au fichier Excel.
Private Sub DeleteTdmSheet(ByVal wbOut As Workbook)
    Dim ws As Worksheet
    Dim oldAlerts As Boolean

    If wbOut Is Nothing Then Exit Sub
    Set ws = FindWorksheetByNameCI(wbOut, "TDM")
    If ws Is Nothing Then Exit Sub
    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    ws.Delete
    If Err.Number <> 0 Then
        modKETrace.LogKE "Suppression onglet TDM impossible : " & Err.Number & " - " & Err.Description, "DeleteTdmSheet", "TDM", wbOut.Name
    Else
        modKETrace.LogKE "Onglet TDM supprime du wbOut", "DeleteTdmSheet", "TDM", wbOut.Name
    End If
    On Error GoTo 0
    Application.DisplayAlerts = oldAlerts
End Sub

' ACTIF, PASSIF, CDR, SIG : l'etat classique est SUPPRIME du wbOut et son onglet detaille
' prend son nom ("ACTIF_detail" -> "ACTIF"). Languette : Accentuation 2 eclaircie de 80 %.
' Appele apres le PDF. Un etat sans onglet detaille est conserve tel quel.
Private Sub ReplaceClassicStatesByDetails(ByVal wbOut As Workbook)
    Dim classic As Variant
    Dim wsClassic As Worksheet, wsDet As Worksheet
    Dim classicName As String
    Dim oldAlerts As Boolean

    If wbOut Is Nothing Then Exit Sub
    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For Each classic In Array("ACTIF", "PASSIF", "CDR", SH_SIG)
        Set wsClassic = FindWorksheetByNameCI(wbOut, CStr(classic))
        Set wsDet = Nothing
        If Len(ResolvePdfSheetName(wbOut, CStr(classic) & "_DETAILS")) > 0 Then
            Set wsDet = FindWorksheetByNameCI(wbOut, ResolvePdfSheetName(wbOut, CStr(classic) & "_DETAILS"))
        End If
        If Not wsClassic Is Nothing And Not wsDet Is Nothing Then
            classicName = wsClassic.Name
            On Error Resume Next
            Err.Clear
            If ActiveSheet Is wsClassic Then wsDet.Activate
            wsClassic.Delete
            If Err.Number = 0 Then
                wsDet.Name = classicName
                SetDetailTabTint wsDet
                If Err.Number <> 0 Then
                    modKETrace.LogKE "Renommage impossible en " & classicName & " : " & Err.Number & " - " & Err.Description, "ReplaceClassicStatesByDetails", wsDet.Name, wbOut.Name
                Else
                    modKETrace.LogKE "Etat classique supprime, detaille renomme en " & classicName, "ReplaceClassicStatesByDetails", classicName, wbOut.Name
                End If
            Else
                modKETrace.LogKE "Suppression etat classique impossible : " & Err.Number & " - " & Err.Description, "ReplaceClassicStatesByDetails", classicName, wbOut.Name
            End If
            On Error GoTo 0
        ElseIf Not wsClassic Is Nothing Then
            modKETrace.LogKE "Etat sans onglet detaille : conserve", "ReplaceClassicStatesByDetails", wsClassic.Name, wbOut.Name
        End If
    Next classic
    Application.DisplayAlerts = oldAlerts
End Sub

' Languette des etats detailles du wbOut final : Accentuation 2 (rouge), eclaircie de 80 %.
Private Sub SetDetailTabTint(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Tab.ThemeColor = xlThemeColorAccent2
    ws.Tab.TintAndShade = 0.8
    If Err.Number <> 0 Then modKETrace.LogKE "Couleur d'onglet impossible : " & Err.Description, "SetDetailTabTint", ws.Name, ws.Parent.Name
    On Error GoTo 0
End Sub

' Onglets absents du fichier Excel final : SOMMAIRE, FS, BS (BS_detail est conserve).
' L'intercalaire "FS Detailles" prend ensuite le nom "FS". Appele apres le PDF
' (SOMMAIRE en fait partie), en meme temps que la suppression de la TDM.
Private Sub DeleteExcelUnusedSheets(ByVal wbOut As Workbook)
    Dim nm As Variant
    Dim ws As Worksheet
    Dim oldAlerts As Boolean

    If wbOut Is Nothing Then Exit Sub
    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For Each nm In Array("SOMMAIRE", "FS", SH_BS)
        Set ws = FindWorksheetByNameCI(wbOut, CStr(nm))
        If Not ws Is Nothing Then
            On Error Resume Next
            Err.Clear
            ws.Delete
            If Err.Number <> 0 Then
                modKETrace.LogKE "Suppression impossible : " & Err.Number & " - " & Err.Description, "DeleteExcelUnusedSheets", CStr(nm), wbOut.Name
            Else
                modKETrace.LogKE "Onglet supprime du wbOut", "DeleteExcelUnusedSheets", CStr(nm), wbOut.Name
            End If
            On Error GoTo 0
        End If
    Next nm
    Application.DisplayAlerts = oldAlerts

    ' "FS Detailles" (ou ancien nom "Detailles") -> "FS", une fois l'ancien FS supprime.
    Set ws = FindWorksheetByNameCI(wbOut, ResolvePdfSheetName(wbOut, SH_DETAILLES()))
    If Not ws Is Nothing And FindWorksheetByNameCI(wbOut, "FS") Is Nothing Then
        On Error Resume Next
        Err.Clear
        ws.Name = "FS"
        If Err.Number <> 0 Then
            modKETrace.LogKE "Renommage en FS impossible : " & Err.Number & " - " & Err.Description, "DeleteExcelUnusedSheets", ws.Name, wbOut.Name
        Else
            modKETrace.LogKE "Intercalaire FS Detailles renomme en FS", "DeleteExcelUnusedSheets", "FS", wbOut.Name
        End If
        On Error GoTo 0
    End If
End Sub

Private Function GetPdfSheetNameCandidates(ByVal logicalName As String) As Variant
    Select Case UCase$(Trim$(logicalName))
        Case "SOMMAIRE"
            GetPdfSheetNameCandidates = Array("SOMMAIRE")
        Case "ACTIF"
            GetPdfSheetNameCandidates = Array("ACTIF")
        Case "ACTIF_DETAILS"
            GetPdfSheetNameCandidates = Array("ACTIF_DETAILS", "ACTIF_detail", "ACTIF_DETAIL", "ACTIF_Details", "ACTIF_details")
        Case "PASSIF"
            GetPdfSheetNameCandidates = Array("PASSIF")
        Case "PASSIF_DETAILS"
            GetPdfSheetNameCandidates = Array("PASSIF_DETAILS", "PASSIF_detail", "PASSIF_DETAIL", "PASSIF_Details", "PASSIF_details")
        Case "CDR"
            GetPdfSheetNameCandidates = Array("CDR")
        Case "CDR_DETAILS"
            GetPdfSheetNameCandidates = Array("CDR_DETAILS", "CDR_detail", "CDR_DETAIL", "CDR_Details", "CDR_details")
        Case "SIG"
            GetPdfSheetNameCandidates = Array("SIG")
        Case "SIG_DETAILS"
            GetPdfSheetNameCandidates = Array("SIG_DETAILS", "SIG_detail", "SIG_DETAIL", "SIG_Details", "SIG_details")
        Case "CAF"
            GetPdfSheetNameCandidates = Array("CAF")
        Case "BFR"
            GetPdfSheetNameCandidates = Array("BFR")
        Case "TFT"
            GetPdfSheetNameCandidates = Array("TFT")
        Case UCase$(SH_DETAILLES())
            ' Intercalaire des etats detailles (Excel uniquement) : nom actuel, puis ancien nom.
            GetPdfSheetNameCandidates = Array(SH_DETAILLES(), "D" & ChrW$(233) & "taill" & ChrW$(233) & "s")
        Case Else
            GetPdfSheetNameCandidates = Array(UCase$(Trim$(logicalName)))
    End Select
End Function

' Onglet par son nom, casse ignoree (Nothing si absent). Publique : egalement utilisee
' par modExportPDF (onglets sources du PDF dans le wbOut).
Public Function FindWorksheetByNameCI(ByVal wb As Workbook, ByVal targetName As String) As Worksheet
    Dim ws As Worksheet

    If wb Is Nothing Then Exit Function
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, targetName, vbTextCompare) = 0 Then
            Set FindWorksheetByNameCI = ws
            Exit Function
        End If
    Next ws
End Function

' ------------------------------------------------------------
' EXCEL : ordre strict des onglets du wbOut
'   SOMMAIRE, TDM, NAV, BG, FS, BS, ACTIF, PASSIF, CDR, SIG,
'   Detailles, BS_detail, ACTIF_detail, PASSIF_detail, CDR_detail, SIG_detail,
'   LEADS, A, A_detail, B, B_detail, ... I, I_detail,
'   Autres, CAF, BFR, TFT
' Ordre de CONSTRUCTION. Apres le PDF, le fichier Excel final devient :
'   NAV, BG, FS (ex-FS Detailles), BS_detail, ACTIF, PASSIF, CDR, SIG (= anciens _detail), LEADS, A..I,
'   Autres, CAF, BFR, TFT (voir ReplaceClassicStatesByDetails / DeleteExcelUnusedSheets).
' FS : position non precisee par le cahier des charges ; place avant BS, comme dans le
'      wbSource ou il sert d'intercalaire aux etats financiers.
' Chaque lead est suivi de son onglet detaille. Les onglets absents de la liste
' (ex. Synthese bilan / SIG d'un ancien modele) restent a la suite, dans leur ordre.
' Retourne des cles : nom d'onglet, ou nom logique PDF (..._DETAILS) resolu par variantes.
' ------------------------------------------------------------
Private Function GetWbOutSheetOrder(ByVal includeLeads As Boolean) As Collection
    Dim keys As Collection
    Dim fixedHead As Variant, fixedTail As Variant
    Dim k As Variant, L As Variant

    Set keys = New Collection
    fixedHead = Array("SOMMAIRE", "TDM", "NAV", SH_BG, "FS", SH_BS, "ACTIF", "PASSIF", "CDR", SH_SIG, _
                      SH_DETAILLES(), "BS_detail", "ACTIF_DETAILS", "PASSIF_DETAILS", "CDR_DETAILS", "SIG_DETAILS")
    fixedTail = Array("Autres", "CAF", "BFR", "TFT")

    For Each k In fixedHead
        keys.Add CStr(k)
    Next k
    If includeLeads Then
        keys.Add "LEADS"
        For Each L In Array("A", "B", "C", "D", "E", "F", "G", "H", "I")
            keys.Add "LEAD:" & CStr(L)
            keys.Add "LEADDETAIL:" & CStr(L)
        Next L
    End If
    For Each k In fixedTail
        keys.Add CStr(k)
    Next k

    Set GetWbOutSheetOrder = keys
End Function

' Onglets obligatoires du wbOut : leur absence interrompt l'export avec leur nom.
' FS et les onglets detailles des leads sont facultatifs (FS : position non precisee ;
' un lead sans comptes n'a pas d'onglet detaille).
Private Function IsRequiredWbOutKey(ByVal key As String) As Boolean
    If StrComp(key, "FS", vbTextCompare) = 0 Then Exit Function
    If StrComp(key, "TDM", vbTextCompare) = 0 Then Exit Function   ' controle par l'export PDF
    If Left$(key, 11) = "LEADDETAIL:" Then Exit Function
    IsRequiredWbOutKey = True
End Function

Private Function ResolveWbOutSheetKey(ByVal wbOut As Workbook, ByVal key As String) As Worksheet
    Dim actualName As String

    If Left$(key, 5) = "LEAD:" Then
        Set ResolveWbOutSheetKey = FindLeadCategorySheet(wbOut, Mid$(key, 6), False)
    ElseIf Left$(key, 11) = "LEADDETAIL:" Then
        Set ResolveWbOutSheetKey = FindLeadCategorySheet(wbOut, Mid$(key, 12), True)
    Else
        actualName = ResolvePdfSheetName(wbOut, key)       ' gere ACTIF_detail / ACTIF_DETAILS...
        If Len(actualName) = 0 Then actualName = key
        Set ResolveWbOutSheetKey = FindWorksheetByNameCI(wbOut, actualName)
    End If
End Function

Private Function DescribeWbOutSheetKey(ByVal key As String) As String
    If Left$(key, 5) = "LEAD:" Then
        DescribeWbOutSheetKey = Mid$(key, 6)
    ElseIf Left$(key, 11) = "LEADDETAIL:" Then
        DescribeWbOutSheetKey = Mid$(key, 12) & LEAD_DETAIL_SUFFIX
    ElseIf Right$(UCase$(key), 8) = "_DETAILS" Then
        DescribeWbOutSheetKey = Left$(key, Len(key) - 8) & "_detail"
    Else
        DescribeWbOutSheetKey = key
    End If
End Function

' Controle les onglets obligatoires, puis applique l'ordre strict du wbOut.
' Leve une erreur explicite (noms des onglets manquants) plutot que de produire
' silencieusement un classeur incomplet.
Private Sub ApplyFinalWorkbookDisplayOrder(ByVal wbOut As Workbook, ByVal exportMode As eExportMode)
    Dim keys As Collection
    Dim key As Variant
    Dim ws As Worksheet
    Dim wsAnchor As Worksheet
    Dim missing As String

    If wbOut Is Nothing Then Exit Sub
    Set keys = GetWbOutSheetOrder(IncludesLeadBlock(exportMode))

    For Each key In keys
        If IsRequiredWbOutKey(CStr(key)) Then
            If ResolveWbOutSheetKey(wbOut, CStr(key)) Is Nothing Then
                If Len(missing) > 0 Then missing = missing & ", "
                missing = missing & DescribeWbOutSheetKey(CStr(key))
            End If
        End If
    Next key
    If Len(missing) > 0 Then
        modKETrace.LogKE "ERROR | Onglets obligatoires absents du wbOut : " & missing, "ApplyFinalWorkbookDisplayOrder"
        Err.Raise vbObjectError + 1500, "ApplyFinalWorkbookDisplayOrder", _
                  "Export Excel interrompu : onglet(s) obligatoire(s) introuvable(s) : " & missing & "." & vbCrLf & _
                  "V" & ChrW$(233) & "rifiez que ces onglets existent dans le classeur source."
    End If

    For Each key In keys
        Set ws = ResolveWbOutSheetKey(wbOut, CStr(key))
        If Not ws Is Nothing Then
            If wsAnchor Is Nothing Then
                If ws.Index <> 1 Then ws.Move Before:=wbOut.Worksheets(1)
            Else
                If ws.Index <> wsAnchor.Index + 1 Then ws.Move After:=wsAnchor
            End If
            Set wsAnchor = ws
        End If
    Next key
    modKETrace.LogKE "Ordre wbOut applique | " & ListWorksheetNames(wbOut), "ApplyFinalWorkbookDisplayOrder"
End Sub

Private Function ListWorksheetNames(ByVal wb As Workbook) As String
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If Len(ListWorksheetNames) > 0 Then ListWorksheetNames = ListWorksheetNames & ","
        ListWorksheetNames = ListWorksheetNames & ws.Name
    Next ws
End Function

' EXCEL : visibilite finale. BS, Mapping et Param masques ; tout le reste visible
' (dont BS_detail et FS). Les leads de base A..I sont supprimes plus tard par
' ReplaceLeadBaseSheetsByDetails : ils doivent rester visibles ici pour que CopyPicture
' fonctionne sur eux. Appele apres le PDF : aucun impact sur l'impression.
Private Sub ApplyFinalWorkbookSheetState(ByVal wbOut As Workbook)
    Dim ws As Worksheet

    If wbOut Is Nothing Then Exit Sub

    For Each ws In wbOut.Worksheets
        If Not IsHiddenInWbOut(ws.Name) Then
            On Error Resume Next
            ws.Visible = xlSheetVisible
            On Error GoTo 0
        End If
    Next ws
    For Each ws In wbOut.Worksheets
        If IsHiddenInWbOut(ws.Name) Then
            On Error Resume Next
            ws.Visible = xlSheetHidden
            If Err.Number <> 0 Then modKETrace.LogKE "Masquage impossible : " & Err.Description, "ApplyFinalWorkbookSheetState", ws.Name, wbOut.Name
            On Error GoTo 0
        End If
    Next ws
End Sub

Private Function IsHiddenInWbOut(ByVal sheetName As String) As Boolean
    Select Case UCase$(Trim$(sheetName))
        Case UCase$(SH_BS), UCase$(SH_MAP), UCase$(SH_PARAM)
            IsHiddenInWbOut = True
    End Select
End Function

' EXCEL : onglets intercalaires (FS, FS Detailles, LEADS, Autres). La couleur de fond de
' A1 est dupliquee sur A1:T50 (20 colonnes x 50 lignes) : couleur de theme + nuance si
' A1 en utilise une, sinon couleur RVB. A1 sans couleur : onglet laisse tel quel.
Private Sub ApplyDividerBackground(ByVal wbOut As Workbook)
    Const DIVIDER_FILL_RANGE As String = "A1:T50"
    Dim key As Variant
    Dim ws As Worksheet
    Dim src As Interior
    Dim themeIdx As Long
    Dim srcPattern As Long
    Dim srcTint As Double
    Dim srcColor As Long

    If wbOut Is Nothing Then Exit Sub
    For Each key In Array("FS", SH_DETAILLES(), "LEADS", "Autres")
        Set ws = ResolveWbOutSheetKey(wbOut, CStr(key))
        If Not ws Is Nothing Then
            Set src = ws.Range("A1").Interior
            If src.ColorIndex = xlColorIndexNone Or src.Pattern = xlPatternNone Then
                modKETrace.LogKE "A1 sans couleur de fond : intercalaire inchange", "ApplyDividerBackground", ws.Name, wbOut.Name
            Else
                ' Valeurs lues AVANT ecriture : A1 fait partie de la plage cible.
                On Error Resume Next
                Err.Clear
                themeIdx = 0
                themeIdx = src.ThemeColor
                If Err.Number <> 0 Then themeIdx = 0
                srcPattern = src.Pattern
                srcTint = src.TintAndShade
                srcColor = src.Color
                Err.Clear
                With ws.Range(DIVIDER_FILL_RANGE).Interior
                    .Pattern = srcPattern
                    If themeIdx > 0 Then
                        .ThemeColor = themeIdx
                        .TintAndShade = srcTint
                    Else
                        .Color = srcColor
                    End If
                End With
                If Err.Number <> 0 Then
                    modKETrace.LogKE "Couleur A1 non etendue : " & Err.Number & " - " & Err.Description, "ApplyDividerBackground", ws.Name, wbOut.Name
                Else
                    modKETrace.LogKE "Couleur A1 etendue a " & DIVIDER_FILL_RANGE, "ApplyDividerBackground", ws.Name, wbOut.Name
                End If
                On Error GoTo 0
            End If
        End If
    Next key
End Sub

' EXCEL : ACTIF, PASSIF, CDR, SIG et leurs onglets detailles en portrait.
' (Le PDF pose sa propre mise en page, voir modExportPDF.)
Private Sub ApplyPortraitOrientation(ByVal wbOut As Workbook)
    Dim logicalName As Variant

    If wbOut Is Nothing Then Exit Sub
    For Each logicalName In Array("ACTIF", "PASSIF", "CDR", "SIG", _
                                  "ACTIF_DETAILS", "PASSIF_DETAILS", "CDR_DETAILS", "SIG_DETAILS")
        SetPortraitOrientation ResolveWbOutSheetKey(wbOut, CStr(logicalName))
    Next logicalName
End Sub

Private Sub SetPortraitOrientation(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.PageSetup.Orientation = xlPortrait
    If Err.Number <> 0 Then modKETrace.LogKE "Orientation portrait impossible : " & Err.Description, "ApplyPortraitOrientation", ws.Name, ws.Parent.Name
    On Error GoTo 0
End Sub

' Recopie le jeu de couleurs du theme de wbSrc dans wbOut (wbSource -> wbOut, et
' wbOut -> classeur PDF temporaire pour modExportPDF). Les couleurs de theme (cellules,
' languettes "Accentuation 2") s'affichent alors comme dans le classeur d'origine.
' Un echec est journalise sans interrompre l'export.
Public Sub AlignWbOutThemeColors(ByVal wbSrc As Workbook, ByVal wbOut As Workbook)
    Dim tmpPath As String

    On Error GoTo EH
    tmpPath = Environ$("TEMP") & Application.PathSeparator & "EasyFS_theme_colors.xml"
    If FileExists(tmpPath) Then Kill tmpPath
    wbSrc.Theme.ThemeColorScheme.Save tmpPath
    wbOut.Theme.ThemeColorScheme.Load tmpPath
    Kill tmpPath
    modKETrace.LogKE "Couleurs de theme recopiees : " & wbSrc.Name & " -> " & wbOut.Name, "AlignWbOutThemeColors"
    Exit Sub
EH:
    modKETrace.LogKE "WARN | Couleurs de theme non recopiees : " & Err.Number & " - " & Err.Description, "AlignWbOutThemeColors"
    On Error Resume Next
    If Len(tmpPath) > 0 Then If FileExists(tmpPath) Then Kill tmpPath
End Sub

' ============================================================
' CATEGORIE LEADS : images du cycle sans detail -> onglet detaille
' L'onglet detaille a recu, comme toute feuille visible avec une colonne
' Masquer, des images de SES propres tableaux (donc avec les lignes comptes).
' On les remplace par celles du lead de base, qui montrent le cycle sans detail :
' une image par tableau (SplitTableBlocks), le tableau n du lead de base etant
' colle a droite du tableau n de l'onglet detaille.
' ============================================================
Private Sub TransferLeadPicturesToDetails(ByVal wbOut As Workbook)
    Dim letters   As Variant
    Dim L         As Variant
    Dim wsBase    As Worksheet
    Dim wsDet     As Worksheet
    Dim oldScreen As Boolean

    If wbOut Is Nothing Then Exit Sub

    ' CopyPicture / Paste passent par le presse-papiers Windows, qui est peu
    ' fiable tant que ScreenUpdating est desactive : le collage echoue alors
    ' par intermittence, d'une feuille a l'autre et d'une execution a l'autre.
    ' On le reactive pour toute la passe, puis on restaure l'etat precedent.
    ' Aucune activation ni selection : la fenetre du wbOut reste reduite.
    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = True

    letters = Array("A", "B", "C", "D", "E", "F", "G", "H", "I")
    For Each L In letters
        Set wsBase = FindLeadCategorySheet(wbOut, CStr(L), False)
        Set wsDet = FindLeadCategorySheet(wbOut, CStr(L), True)
        If Not wsBase Is Nothing And Not wsDet Is Nothing Then
            BuildLeadPictureIntoDetail wsBase, wsDet
        End If
        Set wsBase = Nothing
        Set wsDet = Nothing
    Next L

    KeepWorkbookInBackground wbOut
    Application.ScreenUpdating = oldScreen
End Sub

' Les images sont GENEREES depuis la feuille de base, et non recopiees depuis
' des IMG_TableauFiltre preexistants : un lead sans colonne "Masquer" n'en
' recoit aucun, et la copie n'aurait alors rien a transferer.
Private Sub BuildLeadPictureIntoDetail(ByVal wsBase As Worksheet, ByVal wsDet As Worksheet)
    Dim masquerCol  As Long
    Dim lastCol     As Long
    Dim src         As Range
    Dim strategy    As String
    Dim detStrategy As String
    Dim baseBlocks  As Collection
    Dim detBlocks   As Collection
    Dim n           As Long

    On Error GoTo EH
    If wsBase.Visible <> xlSheetVisible Or wsDet.Visible <> xlSheetVisible Then Exit Sub

    Set src = GetLeadTableRange(wsBase, strategy)
    If src Is Nothing Then
        modKETrace.LogKE "Tableau lead introuvable (feuille vide ?) | base=" & wsBase.Name, _
                         "BuildLeadPictureIntoDetail", wsDet.Name, wsDet.Parent.Name
        Exit Sub
    End If

    ' Colle a droite du tableau : apres la colonne Masquer si elle existe,
    ' sinon apres la derniere colonne du tableau lui-meme.
    masquerCol = FindMasquerColumn(wsBase)
    If masquerCol > 2 Then
        lastCol = masquerCol
    Else
        lastCol = src.Column + src.Columns.count - 1
    End If

    ' L'onglet detaille a pu recevoir ses propres images (tableaux AVEC les lignes
    ' comptes) : elles n'ont pas lieu d'etre ici.
    DeleteShapesByPrefix wsDet, MASQUER_PICTURE_NAME
    DeleteShapesByPrefix wsDet, LEAD_PICTURE_NAME

    ' Memes tableaux dans les deux onglets : les lignes comptes inserees (colonne B
    ' toujours remplie) ne creent aucune ligne de fin de tableau. Le succes de chaque
    ' collage se mesure au nombre de formes (voir PasteRangePicture).
    Set baseBlocks = SplitTableBlocks(wsBase, src)
    Set detBlocks = SplitTableBlocks(wsDet, GetLeadTableRange(wsDet, detStrategy))
    If detBlocks.count <> baseBlocks.count Then
        modKETrace.LogKE "WARN | " & CStr(baseBlocks.count) & " tableau(x) dans " & wsBase.Name & _
                         " mais " & CStr(detBlocks.count) & " dans l'onglet detaille", _
                         "BuildLeadPictureIntoDetail", wsDet.Name, wsDet.Parent.Name
    End If
    n = PasteTableBlockPictures(baseBlocks, detBlocks, wsDet, lastCol + MASQUER_PICTURE_OFFSET, LEAD_PICTURE_NAME)
    modKETrace.LogKE "Images lead [" & strategy & "] " & CStr(n) & " / " & CStr(baseBlocks.count) & " tableau(x) | " & _
                     wsBase.Name & "!" & src.Address(False, False) & " -> " & wsDet.Name, _
                     "BuildLeadPictureIntoDetail", wsDet.Name, wsDet.Parent.Name
    Exit Sub
EH:
    Application.CutCopyMode = False
    modKETrace.LogKE "Erreur image lead : " & Err.Number & " - " & Err.Description, _
                     "BuildLeadPictureIntoDetail", wsDet.Name, wsDet.Parent.Name
End Sub

' Plage du tableau d'un lead, avec replis successifs. Le reste du module
' suppose partout que les tableaux commencent en colonne B ; ce n'est pas
' vrai de toutes les feuilles (cf. CopySheetIntoExistingAsValuesAndFormats :
' SIG, CAF, BFR, TFT ont une colonne A vide, d'autres non). On n'abandonne
' donc plus des qu'une hypothese echoue :
'   1. zone de capture standard (GetTableCaptureRange, identique au PDF)
'   2. a defaut : premiere -> derniere colonne reellement remplie
'   3. a defaut : UsedRange
' outStrategy indique le repli retenu, journalise avec l'image.
Private Function GetLeadTableRange(ByVal ws As Worksheet, ByRef outStrategy As String) As Range
    Dim firstCol   As Long, lastCol As Long
    Dim firstRow   As Long, lastRow As Long

    outStrategy = ""
    If ws Is Nothing Then Exit Function

    ' 1 - zone de capture standard (en-tete -> premiere colonne vide / Masquer / Commentaires / XREF)
    Set GetLeadTableRange = GetTableCaptureRange(ws)
    If Not GetLeadTableRange Is Nothing Then
        outStrategy = "Entete"
        Exit Function
    End If

    ' 2 - bornes reelles de la feuille (le tableau ne commence pas forcement en B)
    If FindFilledColBounds(ws, firstCol, lastCol) Then
        If FindFilledRowBounds(ws, firstCol, lastCol, firstRow, lastRow) Then
            outStrategy = "ColonnesRemplies"
            Set GetLeadTableRange = ws.Range(ws.Cells(firstRow, firstCol), ws.Cells(lastRow, lastCol))
            Exit Function
        End If
    End If

    ' 3 - dernier repli
    On Error Resume Next
    Set GetLeadTableRange = ws.UsedRange
    On Error GoTo 0
    If Not GetLeadTableRange Is Nothing Then outStrategy = "UsedRange"
End Function

' Premiere et derniere colonne contenant une valeur. False si la feuille est vide.
Private Function FindFilledColBounds(ByVal ws As Worksheet, ByRef firstCol As Long, _
                                     ByRef lastCol As Long) As Boolean
    Dim lastR As Long, lastC As Long
    Dim arr   As Variant
    Dim r     As Long, c As Long

    firstCol = 0
    lastCol = 0
    If ws Is Nothing Then Exit Function

    lastR = GetLastUsedRowSafe(ws)
    If lastR < 1 Then Exit Function

    lastC = 0
    On Error Resume Next
    lastC = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    On Error GoTo 0
    If lastC < 1 Then Exit Function

    arr = ReadBlockAs2D(ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)))
    For c = 1 To UBound(arr, 2)
        For r = 1 To UBound(arr, 1)
            If Not IsBlankCellValue(arr(r, c)) Then
                If firstCol = 0 Then firstCol = c
                lastCol = c
                Exit For
            End If
        Next r
    Next c

    FindFilledColBounds = (firstCol > 0)
End Function

' Leads A..I : le lead de base est SUPPRIME du wbOut et son onglet detaille prend son
' nom ("A_detail" -> "A", "Lead B_detail" -> "Lead B"), a la meme position.
' Un lead sans onglet detaille (aucun compte) est conserve tel quel.
Private Sub ReplaceLeadBaseSheetsByDetails(ByVal wbOut As Workbook)
    Dim L As Variant
    Dim wsBase As Worksheet, wsDet As Worksheet
    Dim baseName As String
    Dim oldAlerts As Boolean

    If wbOut Is Nothing Then Exit Sub

    ' Aucune activation prealable : Excel supprime aussi l'onglet actif d'un classeur
    ' (il en active un autre) ; activer ici re-afficherait la fenetre reduite du wbOut.
    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For Each L In Array("A", "B", "C", "D", "E", "F", "G", "H", "I")
        Set wsBase = FindLeadCategorySheet(wbOut, CStr(L), False)
        Set wsDet = FindLeadCategorySheet(wbOut, CStr(L), True)
        If Not wsBase Is Nothing And Not wsDet Is Nothing Then
            baseName = wsBase.Name
            On Error Resume Next
            Err.Clear
            wsBase.Delete
            If Err.Number = 0 Then
                wsDet.Name = baseName
                If Err.Number <> 0 Then
                    modKETrace.LogKE "Renommage impossible en " & baseName & " : " & Err.Number & " - " & Err.Description, "ReplaceLeadBaseSheetsByDetails", wsDet.Name, wbOut.Name
                Else
                    modKETrace.LogKE "Lead de base supprime, detaille renomme en " & baseName, "ReplaceLeadBaseSheetsByDetails", baseName, wbOut.Name
                End If
            Else
                modKETrace.LogKE "Suppression lead de base impossible : " & Err.Number & " - " & Err.Description, "ReplaceLeadBaseSheetsByDetails", baseName, wbOut.Name
            End If
            On Error GoTo 0
        ElseIf Not wsBase Is Nothing Then
            modKETrace.LogKE "Lead sans onglet detaille : conserve", "ReplaceLeadBaseSheetsByDetails", wsBase.Name, wbOut.Name
        End If
        Set wsBase = Nothing
        Set wsDet = Nothing
    Next L
    Application.DisplayAlerts = oldAlerts
End Sub

' Retrouve l'onglet lead (ou son detail) portant la lettre demandee.
Private Function FindLeadCategorySheet(ByVal wbOut As Workbook, ByVal letter As String, _
                                       ByVal wantDetail As Boolean) As Worksheet
    Dim ws   As Worksheet
    Dim nm   As String
    Dim base As String

    If wbOut Is Nothing Then Exit Function

    For Each ws In wbOut.Worksheets
        nm = Trim$(ws.Name)
        If wantDetail Then
            If IsLeadDetailSheetName(nm) Then
                base = Left$(nm, Len(nm) - Len(LEAD_DETAIL_SUFFIX))
                If StrComp(LeadLetterOf(base), letter, vbTextCompare) = 0 Then
                    Set FindLeadCategorySheet = ws
                    Exit Function
                End If
            End If
        ElseIf IsLeadLetterSheetName(nm) Then
            If StrComp(LeadLetterOf(nm), letter, vbTextCompare) = 0 Then
                Set FindLeadCategorySheet = ws
                Exit Function
            End If
        End If
    Next ws
End Function
