Attribute VB_Name = "modGlobals"
' ============================================================
' modGlobals.bas
' Constantes et variables globales Public g*
' Ce module doit etre charge AVANT modLeadsWizard
' Toutes les variables g* sont ici pour compatibilite forms
' ============================================================
Option Explicit

'========================
' CONSTANTES
'========================
Public Const EPS_BALANCE_EUR    As Double = 1#
Public Const SH_HOME            As String = "ACCUEIL"
Public Const SH_EASYFS          As String = "EasYFS"   ' Onglet d'accueil du wbSource, seul visible en fin de session (recherche insensible a la casse)
Public Const SH_PARAM           As String = "Param"
Public Const SH_BG              As String = "BG"
Public Const SH_BS              As String = "BS"
Public Const SH_MAP             As String = "Mapping"
Public Const SH_SIG             As String = "SIG"
Public Const BG_FIRST_ROW       As Long = 2
Public Const COL_A              As Long = 1
Public Const COL_B              As Long = 2
Public Const COL_C              As Long = 3
Public Const COL_D              As Long = 4
Public Const COL_E              As Long = 5
Public Const COL_F              As Long = 6
Public Const COL_G              As Long = 7
Public Const COL_H              As Long = 8
Public Const COL_I              As Long = 9

' Categorie "LEADS" : suffixe des onglets detailles (A -> A_detail).
' Partage par modLeadsDetailBuilder et modExportEngine : c'est ici et
' uniquement ici qu'on le fait evoluer.
Public Const LEAD_DETAIL_SUFFIX As String = "_detail"

' Anciens onglets "FS PDF" du wbSource ("ACTIF PDF", "PASSIF PDF", "CDR PDF", "SIG PDF")
' et intercalaire "PDF" : ne servent plus. Conserves uniquement pour la liste d'exclusion
' (modExportEngine.IsExcludedFromExport) tant qu'ils n'ont pas ete supprimes du wbSource.
Public Const PDF_VARIANT_SUFFIX As String = " PDF"
Public Const SH_PDF_DIVIDER     As String = "PDF"



'========================
' VARIABLES GLOBALES
'========================
Public gStep                As String
Public gBalancePath         As String
Public gSkipRows            As Long
Public gPreviewData         As Variant
Public gFullData            As Variant
Public gMaxAcctLen          As Long
Public gControlRows         As Collection
Public gOkToGenerate        As Boolean
Public gHasNonBlockingIssue As Boolean
Public gClient              As String
Public gExercice            As String
Public gVersion             As String
Public gGenerateInKE        As Boolean
Public gExportMode          As eExportMode
Public gImportParams        As tImportBalanceParams
Public gImportParamsReady   As Boolean
Public gPathN               As String
Public gPathN1              As String
Public gArrN                As Variant
Public gArrN1               As Variant
Public gArrCompiled         As Variant
Public gImportedN           As Boolean
Public gImportedN1          As Boolean
Public gEntryPointWasYes    As Boolean

Public gDetailRowRanges    As Object
Public gKScalingApplied    As Boolean
Public gMetaAppliedToParam As Boolean
Public gExportPDF          As Boolean
Public gLastExportSucceeded As Boolean
Public gLastExportedWorkbook As Workbook
Public gExerciceN1         As String   ' Date exercice N-1 (saisie ou calculee automatiquement)
Public gMacroDepth         As Long     ' AJOUT: compteur d'imbrication macros (BeginMacroMode/EndMacroMode)

' SH_SYNTH_BILAN / SH_SYNTH_SIG : noms exacts confirmes dans le classeur source
' (accent sur "Synthese" -> ChrW$ requis, incompatible avec Const : fonctions a la place).
Public Function SH_SYNTH_BILAN() As String
    SH_SYNTH_BILAN = "Synth" & ChrW$(232) & "se bilan"
End Function

Public Function SH_SYNTH_SIG() As String
    SH_SYNTH_SIG = "Synth" & ChrW$(232) & "se SIG"
End Function

' Onglet intercalaire "FS Detailles" du wbOut (accent -> ChrW$, meme raison que ci-dessus).
' Ancien nom "Detailles" accepte en repli (voir modExportEngine.GetPdfSheetNameCandidates).
Public Function SH_DETAILLES() As String
    SH_DETAILLES = "FS D" & ChrW$(233) & "taill" & ChrW$(233) & "s"
End Function


' ============================================================
' GESTABLE : onglets de gestion centralises
' SIG, SIG_detail, CAF, BFR, TFT
' Utiliser cette fonction partout au lieu de tester les noms
' en dur pour faciliter la maintenance.
' ============================================================
Public Function IsGestTableSheet(ByVal sheetName As String) As Boolean
    Select Case LCase$(Trim$(sheetName))
        Case "sig", "sig_detail", "caf", "bfr", "tft", LCase$(SH_SYNTH_BILAN), LCase$(SH_SYNTH_SIG)
            IsGestTableSheet = True
    End Select
End Function

' ============================================================
' Onglets leads A a I (ex. "A", "Lead A", "Leads B", "LEADS_C").
' L'onglet "LEADS" principal n'est PAS concerne (aucune lettre).
' Un onglet detaille ("A_detail") n'est PAS reconnu ici : voir
' IsLeadDetailSheetName / IsLeadCategorySheetName.
' ============================================================
Public Function IsLeadLetterSheetName(ByVal sheetName As String) As Boolean
    Dim nm As String
    nm = UCase$(Trim$(Replace(sheetName, "_", " ")))
    If Left$(nm, 5) = "LEADS" Then
        nm = Trim$(Mid$(nm, 6))
    ElseIf Left$(nm, 4) = "LEAD" Then
        nm = Trim$(Mid$(nm, 5))
    End If
    If Len(nm) = 1 Then IsLeadLetterSheetName = (nm >= "A" And nm <= "I")
End Function

' Lettre A..I portee par un onglet lead ("Lead B" -> "B"). "" si ce n'est pas un lead.
Public Function LeadLetterOf(ByVal sheetName As String) As String
    Dim nm As String
    If Not IsLeadLetterSheetName(sheetName) Then Exit Function
    nm = UCase$(Trim$(Replace(sheetName, "_", " ")))
    If Left$(nm, 5) = "LEADS" Then
        nm = Trim$(Mid$(nm, 6))
    ElseIf Left$(nm, 4) = "LEAD" Then
        nm = Trim$(Mid$(nm, 5))
    End If
    LeadLetterOf = nm
End Function

' Onglet detaille d'un lead (ex. "A_detail", "Lead B_detail").
Public Function IsLeadDetailSheetName(ByVal sheetName As String) As Boolean
    Dim nm As String
    nm = Trim$(sheetName)
    If Len(nm) <= Len(LEAD_DETAIL_SUFFIX) Then Exit Function
    If StrComp(Right$(nm, Len(LEAD_DETAIL_SUFFIX)), LEAD_DETAIL_SUFFIX, vbTextCompare) <> 0 Then Exit Function
    IsLeadDetailSheetName = IsLeadLetterSheetName(Left$(nm, Len(nm) - Len(LEAD_DETAIL_SUFFIX)))
End Function

' Appartenance a la categorie LEADS : onglet lead A..I OU son onglet detaille.
' C'est ce predicat qui pilote l'export par mode et l'exclusion du PDF.
Public Function IsLeadCategorySheetName(ByVal sheetName As String) As Boolean
    IsLeadCategorySheetName = IsLeadLetterSheetName(sheetName) Or IsLeadDetailSheetName(sheetName)
End Function
