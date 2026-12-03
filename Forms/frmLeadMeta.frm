VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLeadMeta 
   ClientHeight    =   10212
   ClientLeft      =   36
   ClientTop       =   216
   ClientWidth     =   12024
   OleObjectBlob   =   "frmLeadMeta.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLeadMeta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False










Option Explicit

'CHANGE: aucun controle cree dynamiquement, uniquement controles designer
Private mIsApplyingExportMode As Boolean
Private mSubmitInProgress As Boolean
Private mWarnedMissingKE As Boolean
Private mWarnedMissingExportControls As Boolean


Private Sub UserForm_Initialize()
    'CHANGE: initialisation basee sur controles existants uniquement
    On Error GoTo EH

    ModNovancesTheme.AppliquerTheme Me
    ModNovancesTheme.AjouterBarreTitre Me, "Param" & ChrW$(232) & "tre"

    SetCtrlCaptionIfExists "", "Informations dossier"

    If ControlExists("txtClient") Then SetCtrlValueIfExists "txtClient", gClient
    If ControlExists("txtExercice") Then SetCtrlValueIfExists "txtExercice", gExercice
    If ControlExists("txtVersion") Then SetCtrlValueIfExists "txtVersion", gVersion

    ' Exercice N-1 : prefill depuis global ou calcul auto depuis N
    If ControlExists("txtExerciceN1") Then
        If Len(Trim$(gExerciceN1)) > 0 Then
            SetCtrlValueIfExists "txtExerciceN1", gExerciceN1
        ElseIf Len(Trim$(gExercice)) > 0 Then
            SetCtrlValueIfExists "txtExerciceN1", ComputeExerciceN1(gExercice)
        End If
    End If

    If ControlExists("chkKE") Then
        SetCtrlValueIfExists "chkKE", CBool(gGenerateInKE)
    Else
        WarnMissingChkKE
    End If

    If ControlExists("chkPDF") Then
        SetCtrlValueIfExists "chkPDF", CBool(gExportPDF)
    End If

    If ExportModeControlsAvailable() Then
        EnsureExportModeDefault
    End If

    If Not modLeadsWizard.BGCompil_ArrayHasRows(gArrCompiled) Then
        SetCtrlEnabledIfExists "cmdbalancedown", False
    End If

CleanExit:
    Exit Sub
EH:
    Debug.Print "UserForm_Initialize error " & Err.Number & " : " & Err.Description
    Resume CleanExit
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdbalancedown_Click()
    Dim folder As String
    Dim defaultName As String
    Dim pickedPath As Variant
    Dim finalPath As String
    Dim wb As Workbook
    Dim wbOut As Workbook
    Dim wsOut As Worksheet
    Dim arrOut() As Variant
    Dim i As Long
    Dim delErr As String
    Dim oldAlerts As Boolean
    Dim oldScreen As Boolean
    Dim dExo As Date
    Dim vClient As String
    Dim vExercice As String
    Dim vVersion As String
    Dim vN1 As String   ' AJOUT: saisie N-1 lue depuis txtExerciceN1
    Dim dN1 As Date     ' AJOUT: date N-1 parsee par IsValidExerciceDate_UI

    On Error GoTo EH
    oldAlerts = Application.DisplayAlerts                                  ' AJOUT: conserve l'etat Excel avant toute sortie possible.
    oldScreen = Application.ScreenUpdating                                  ' AJOUT: conserve l'etat Excel avant toute sortie possible.

    If Not TryReadRequiredText("txtClient", "Client manquant : renseignez le client avant d'enregistrer la balance comparative.", vClient) Then GoTo CleanExit ' MODIF: lit le champ Client sans imposer le bouton Generer FS.
    If Not TryReadRequiredText("txtExercice", "Date de cloture N manquante : renseignez la date avant d'enregistrer la balance comparative.", vExercice) Then GoTo CleanExit ' MODIF: lit le champ Date N sans imposer le bouton Generer FS.
    If Not TryReadRequiredText("txtVersion", "Version manquante : renseignez la version avant d'enregistrer la balance comparative.", vVersion) Then GoTo CleanExit ' MODIF: lit le champ Version sans imposer le bouton Generer FS.

    If Not IsValidExerciceDate_UI(vExercice, dExo) Then                    ' MODIF: reutilise la validation/calcul de date existante du projet.
        MsgBox "Date de cloture N invalide.", vbExclamation
        SelectAllIfExists "txtExercice"
        GoTo CleanExit
    End If

    gClient = vClient                                                       ' MODIF: initialise/met a jour gClient depuis le formulaire.
    gExercice = Format$(dExo, "dd/mm/yyyy")                                 ' MODIF: initialise/met a jour gExercice depuis la date N calculee.
    gVersion = vVersion                                                     ' MODIF: initialise/met a jour gVersion depuis le formulaire.
    SetCtrlValueIfExists "txtExercice", gExercice                           ' MODIF: aligne l'affichage sur la date interpretee par la logique existante.

    ' AJOUT: gExerciceN1 - meme logique de transformation que gExercice (IsValidExerciceDate_UI + Format dd/mm/yyyy)
    If ControlExists("txtExerciceN1") Then
        vN1 = Trim$(CStr(GetCtrlValueIfExists("txtExerciceN1", "")))
        If Len(vN1) > 0 Then
            If IsValidExerciceDate_UI(vN1, dN1) Then
                gExerciceN1 = Format$(dN1, "dd/mm/yyyy")
                SetCtrlValueIfExists "txtExerciceN1", gExerciceN1
            End If
            ' Saisie invalide : gExerciceN1 conserve sa valeur courante
        Else
            ' Champ vide : calcul automatique depuis gExercice (N - 1 an)
            gExerciceN1 = ComputeExerciceN1(gExercice)
            SetCtrlValueIfExists "txtExerciceN1", gExerciceN1
        End If
    End If

    If Not modLeadsWizard.BGCompil_ArrayHasRows(gArrCompiled) Then
        MsgBox "La balance comparative n'existe pas encore. Compilez d'abord les balances N et N-1.", vbExclamation
        GoTo CleanExit
    End If

    If UBound(gArrCompiled, 2) < 4 Then
        MsgBox "La balance comparative compilee ne contient pas les 4 colonnes attendues.", vbExclamation
        GoTo CleanExit
    End If

    If Len(Trim$(gPathN)) = 0 Then
        MsgBox "Chemin de la balance N introuvable : impossible de determiner le dossier d'enregistrement.", vbExclamation
        GoTo CleanExit
    End If

    folder = GetFolderFromPath(gPathN)                                      ' AJOUT: reutilise le dossier source de la balance N.
    If Len(Trim$(folder)) = 0 Then
        MsgBox "Dossier de la balance N introuvable : " & gPathN, vbExclamation
        GoTo CleanExit
    End If
    If Len(Dir$(folder, vbDirectory)) = 0 Then
        MsgBox "Le dossier de la balance N est inaccessible : " & folder, vbExclamation
        GoTo CleanExit
    End If
    If Right$(folder, 1) <> Application.PathSeparator Then folder = folder & Application.PathSeparator

    defaultName = BuildBalanceComparativeFileName(gClient, gExercice, gVersion)        ' MODIF: nom AAMM CLIENT - Balance comparative au JJMMAAAA Vversion.
    If Len(defaultName) > 180 Then defaultName = Left$(defaultName, 175) & ".xlsx"

    pickedPath = PromptSaveAsPath_NoUI(folder & defaultName)                 ' AJOUT: meme logique de choix de chemin que wbOut.
    If VarType(pickedPath) = vbBoolean Then
        If pickedPath = False Then GoTo CleanExit
    End If

    finalPath = CStr(pickedPath)
    If LCase$(Right$(finalPath, 5)) <> ".xlsx" Then finalPath = finalPath & ".xlsx"

    For Each wb In Application.Workbooks                                     ' AJOUT: meme controle fichier ouvert que wbOut.
        If Len(wb.FullName) > 0 Then
            If LCase$(wb.FullName) = LCase$(finalPath) Then
                MsgBox "Le fichier cible est deja ouvert :" & vbCrLf & finalPath & vbCrLf & "Fermez-le puis relancez.", vbExclamation
                GoTo CleanExit
            End If
        End If
    Next wb

    If FileExists(finalPath) Then                                            ' AJOUT: meme confirmation d'ecrasement que wbOut.
        If MsgBox("Un fichier existe deja :" & vbCrLf & finalPath & vbCrLf & vbCrLf & _
                  "Souhaitez-vous l'ecraser ?", vbQuestion + vbYesNo, "Fichier existant") <> vbYes Then
            GoTo CleanExit
        End If
        If Not TryDeleteFile(finalPath, delErr) Then
            MsgBox "Impossible de supprimer le fichier existant." & vbCrLf & delErr, vbCritical
            GoTo CleanExit
        End If
    End If

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    Set wbOut = Workbooks.Add(xlWBATWorksheet)                               ' AJOUT: classeur dedie a la balance comparative.
    Set wsOut = wbOut.Worksheets(1)
    wsOut.Name = "Balance comparative"

    ReDim arrOut(1 To UBound(gArrCompiled, 1), 1 To 4)
    For i = 1 To UBound(gArrCompiled, 1)
        If IsNumeric(gArrCompiled(i, 1)) Then                                ' AJOUT: conserve les comptes en valeur numerique.
            arrOut(i, 1) = CDbl(gArrCompiled(i, 1))
        Else
            arrOut(i, 1) = gArrCompiled(i, 1)
        End If
        arrOut(i, 2) = gArrCompiled(i, 2)
        arrOut(i, 3) = gArrCompiled(i, 3)
        arrOut(i, 4) = gArrCompiled(i, 4)
    Next i

    wsOut.Range("A1:D1").value = Array("Compte", "Libell" & ChrW$(233), "Solde N", "Solde N-1") ' AJOUT: entetes demandes.
    wsOut.Range("A2").Resize(UBound(arrOut, 1), 4).value = arrOut            ' AJOUT: export de la balance comparative compilee.
    wsOut.Columns("A").NumberFormat = "0"                                    ' AJOUT: format numerique pour les comptes.
    wsOut.Columns("C:D").NumberFormat = "0.00"                               ' AJOUT: format montant simple pour les soldes.

    wbOut.SaveAs fileName:=finalPath, FileFormat:=xlOpenXMLWorkbook, Local:=True ' AJOUT: enregistrement identique au principe wbOut.
    wbOut.Close SaveChanges:=False                                      ' MODIF: ferme le classeur temporaire exporte pour ne pas l'afficher apres sauvegarde.
    Set wbOut = Nothing                                                  ' MODIF: evite toute activation/ouverture automatique du fichier sauvegarde.
    MsgBox "Balance comparative enregistree avec succes :" & vbCrLf & finalPath, vbInformation

CleanExit:
    On Error Resume Next
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False          ' MODIF: ferme tout classeur temporaire restant sans ouvrir le fichier exporte.
    Set wbOut = Nothing                                                  ' MODIF: liberation de la reference temporaire.
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    On Error GoTo 0
    Exit Sub
EH:
    MsgBox "Erreur pendant l'enregistrement de la balance comparative : " & Err.Number & vbCrLf & Err.Description, vbCritical
    Resume CleanExit
End Sub
Private Sub cmdOK_Click()
    Dim dExo As Date
    Dim vClient As String
    Dim vExercice As String
    Dim vVersion As String

    On Error GoTo EH

    If mSubmitInProgress Then GoTo CleanExit
    mSubmitInProgress = True
    SetCtrlEnabledIfExists "cmdOK", False

    If Not TryReadRequiredText("txtClient", "Client obligatoire.", vClient) Then GoTo CleanExit
    If Not TryReadRequiredText("txtExercice", "Exercice obligatoire (ex: 30/09/2025).", vExercice) Then GoTo CleanExit
    If Not TryReadRequiredText("txtVersion", "Version obligatoire (ex: 1).", vVersion) Then GoTo CleanExit

    If Not IsValidExerciceDate_UI(vExercice, dExo) Then
        MsgBox "Format d'exercice invalide.", vbExclamation
        SelectAllIfExists "txtExercice"
        GoTo CleanExit
    End If

    gClient = vClient
    gExercice = vExercice
    gVersion = vVersion

    ' Exercice N-1 : manuel si saisi, sinon calcul automatique depuis N
    If ControlExists("txtExerciceN1") Then
        Dim vN1 As String
        Dim dN1Check As Date
        vN1 = Trim$(CStr(GetCtrlValueIfExists("txtExerciceN1", "")))
        If Len(vN1) = 0 Then
            ' Calcul automatique : N-1 = N - 1 an
            gExerciceN1 = ComputeExerciceN1(gExercice)
            SetCtrlValueIfExists "txtExerciceN1", gExerciceN1
        Else
            If IsValidExerciceDate_UI(vN1, dN1Check) Then
                gExerciceN1 = Format$(dN1Check, "dd/mm/yyyy")
                SetCtrlValueIfExists "txtExerciceN1", gExerciceN1
            Else
                MsgBox "Format d'exercice N-1 invalide.", vbExclamation
                SelectAllIfExists "txtExerciceN1"
                GoTo CleanExit
            End If
        End If
    Else
        ' Controle absent : calcul auto systematique
        gExerciceN1 = ComputeExerciceN1(gExercice)
    End If

    'CHANGE: choix K? pilote uniquement via chkKE du designer
    If ControlExists("chkKE") Then
        gGenerateInKE = CBool(GetCtrlValueIfExists("chkKE", False))
    Else
        WarnMissingChkKE
    End If

    'CHANGE: mode export pilote par checkboxes designer, fallback emFS
    If ExportModeControlsAvailable() Then
        gExportMode = GetSelectedExportMode()
    Else
        WarnMissingExportControls
        gExportMode = emFS
    End If

    'Export PDF complementaire
    If ControlExists("chkPDF") Then
        gExportPDF = CBool(GetCtrlValueIfExists("chkPDF", False))
    End If

    Unload Me
    modOrchestrator.RunGenerateLeads_V4
    GoTo CleanExit

EH:
    Debug.Print "cmdOK_Click error " & Err.Number & " : " & Err.Description
    Resume CleanExit
CleanExit:
    On Error Resume Next
    If Me.Visible Then SetCtrlEnabledIfExists "cmdOK", True
    On Error GoTo 0
    mSubmitInProgress = False
End Sub

Private Sub ChkAll_Click()
    ApplyExclusiveExportMode "ChkAll"
End Sub

Private Sub ChkFS_Click()
    ApplyExclusiveExportMode "ChkFS"
End Sub

Private Sub ChkLeads_Click()
    ApplyExclusiveExportMode "ChkLeads"
End Sub

Private Sub EnsureExportModeDefault()
    Dim hasAll As Boolean, hasFS As Boolean, hasLeads As Boolean

    If Not ExportModeControlsAvailable() Then Exit Sub

    hasAll = CBool(GetCtrlValueIfExists("ChkAll", False))
    hasFS = CBool(GetCtrlValueIfExists("ChkFS", False))
    hasLeads = CBool(GetCtrlValueIfExists("ChkLeads", False))

    If Not (hasAll Or hasFS Or hasLeads) Then
        ApplyExclusiveExportMode "ChkFS"
        Exit Sub
    End If

    If hasAll Then
        ApplyExclusiveExportMode "ChkAll"
    ElseIf hasFS Then
        ApplyExclusiveExportMode "ChkFS"
    Else
        ApplyExclusiveExportMode "ChkLeads"
    End If
End Sub

Private Sub ApplyExclusiveExportMode(ByVal activeName As String)
    If mIsApplyingExportMode Then Exit Sub
    If Not ExportModeControlsAvailable() Then Exit Sub

    On Error GoTo CleanExit
    mIsApplyingExportMode = True

    SetCtrlValueIfExists "ChkAll", (UCase$(activeName) = "CHKALL")
    SetCtrlValueIfExists "ChkFS", (UCase$(activeName) = "CHKFS")
    SetCtrlValueIfExists "ChkLeads", (UCase$(activeName) = "CHKLEADS")

    If Not CBool(GetCtrlValueIfExists("ChkAll", False)) _
       And Not CBool(GetCtrlValueIfExists("ChkFS", False)) _
       And Not CBool(GetCtrlValueIfExists("ChkLeads", False)) Then
        SetCtrlValueIfExists "ChkFS", True
    End If

CleanExit:
    mIsApplyingExportMode = False
End Sub

Private Function GetSelectedExportMode() As eExportMode
    If Not ExportModeControlsAvailable() Then
        GetSelectedExportMode = emFS
        Exit Function
    End If

    EnsureExportModeDefault

    If CBool(GetCtrlValueIfExists("ChkAll", False)) Then
        GetSelectedExportMode = emAll
    ElseIf CBool(GetCtrlValueIfExists("ChkLeads", False)) Then
        GetSelectedExportMode = emLeads
    Else
        GetSelectedExportMode = emFS
    End If
End Function

Private Function ExportModeControlsAvailable() As Boolean
    ExportModeControlsAvailable = ControlExists("ChkAll") And ControlExists("ChkFS") And ControlExists("ChkLeads")
End Function

Private Function TryReadRequiredText(ByVal ctrlName As String, ByVal emptyMessage As String, ByRef outValue As String) As Boolean
    If Not ControlExists(ctrlName) Then
        MsgBox "Le controle " & ctrlName & " est manquant dans frmLeadMeta.", vbCritical
        Exit Function
    End If

    outValue = Trim$(CStr(GetCtrlValueIfExists(ctrlName, "")))
    If Len(outValue) = 0 Then
        MsgBox emptyMessage, vbExclamation
        SetFocusIfExists ctrlName
        Exit Function
    End If

    TryReadRequiredText = True
End Function

Private Sub WarnMissingChkKE()
    If mWarnedMissingKE Then Exit Sub
    mWarnedMissingKE = True
    MsgBox "Le controle chkKE est manquant dans frmLeadMeta.", vbExclamation
End Sub

Private Sub WarnMissingExportControls()
    If mWarnedMissingExportControls Then Exit Sub
    mWarnedMissingExportControls = True
    MsgBox "Les controles ChkAll/ChkFS/ChkLeads sont manquants dans frmLeadMeta. Le mode FS sera utilise par defaut.", vbExclamation
End Sub

Private Function ResolveControl(ByVal ctrlName As String) As MSForms.Control
    Dim c As MSForms.Control
    Dim fr As MSForms.Frame

    On Error Resume Next
    Set c = Me.Controls(ctrlName)
    On Error GoTo 0

    If c Is Nothing Then
        On Error Resume Next
        Set fr = Me.Controls("Importemod")
        If fr Is Nothing Then Set fr = Me.Controls("Importmod")
        On Error GoTo 0

        If Not fr Is Nothing Then
            On Error Resume Next
            Set c = fr.Controls(ctrlName)
            On Error GoTo 0
        End If
    End If

    Set ResolveControl = c
End Function

Private Function ControlExists(ByVal ctrlName As String) As Boolean
    Dim c As MSForms.Control
    Set c = ResolveControl(ctrlName)
    ControlExists = Not c Is Nothing
End Function

Private Sub SetCtrlValueIfExists(ByVal ctrlName As String, ByVal v As Variant)
    On Error Resume Next
    Dim c As MSForms.Control
    Set c = ResolveControl(ctrlName)
    If Not c Is Nothing Then CallByName c, "Value", VbLet, v
    On Error GoTo 0
End Sub

Private Function GetCtrlValueIfExists(ByVal ctrlName As String, ByVal defaultValue As Variant) As Variant
    On Error Resume Next
    Dim c As MSForms.Control
    Set c = ResolveControl(ctrlName)
    If c Is Nothing Then
        GetCtrlValueIfExists = defaultValue
    Else
        GetCtrlValueIfExists = CallByName(c, "Value", VbGet)
    End If
    On Error GoTo 0
End Function

Private Sub SetCtrlCaptionIfExists(ByVal ctrlName As String, ByVal v As String)
    On Error Resume Next
    If Len(ctrlName) = 0 Then
        Me.caption = v
    Else
        Dim c As MSForms.Control
        Set c = ResolveControl(ctrlName)
        If Not c Is Nothing Then CallByName c, "Caption", VbLet, v
    End If
    On Error GoTo 0
End Sub

Private Sub SetFocusIfExists(ByVal ctrlName As String)
    On Error Resume Next
    Dim c As MSForms.Control
    Set c = ResolveControl(ctrlName)
    If Not c Is Nothing Then CallByName c, "SetFocus", VbMethod
    On Error GoTo 0
End Sub

Private Sub SelectAllIfExists(ByVal ctrlName As String)
    On Error Resume Next
    Dim c As MSForms.Control
    Set c = ResolveControl(ctrlName)
    If Not c Is Nothing Then
        CallByName c, "SelStart", VbLet, 0
        CallByName c, "SelLength", VbLet, Len(CStr(CallByName(c, "Text", VbGet)))
    End If
    On Error GoTo 0
End Sub

Private Sub SetCtrlEnabledIfExists(ByVal ctrlName As String, ByVal v As Boolean)
    On Error Resume Next
    Dim c As MSForms.Control
    Set c = ResolveControl(ctrlName)
    If Not c Is Nothing Then CallByName c, "Enabled", VbLet, v
    On Error GoTo 0
End Sub

Private Function BuildBalanceComparativeFileName(ByVal client As String, ByVal exo As String, ByVal ver As String) As String
    Dim d As Date
    Dim aamm As String
    Dim jjmmaaaa As String
    Dim safeClient As String
    Dim safeVer As String

    safeClient = CleanFileName(client)
    safeVer = CleanFileName(ver)

    If Not IsValidExerciceDate_UI(exo, d) Then                              ' MODIF: reutilise la validation de date des leads.
        BuildBalanceComparativeFileName = CleanFileName("XXXX " & safeClient & " - Balance comparative au XXXXXXXX V" & safeVer & ".xlsx")
        Exit Function
    End If

    aamm = Format$(d, "yymm")                                               ' MODIF: AAMM issu de la date de cloture N.
    jjmmaaaa = Format$(d, "ddmmyyyy")                                       ' MODIF: JJMMAAAA issu de la date de cloture N.
    BuildBalanceComparativeFileName = CleanFileName(aamm & " " & safeClient & _
                                      " - Balance comparative au " & jjmmaaaa & _
                                      " V" & safeVer & ".xlsx")             ' MODIF: nom AAMM CLIENT - Balance comparative au JJMMAAAA Vversion.
End Function











