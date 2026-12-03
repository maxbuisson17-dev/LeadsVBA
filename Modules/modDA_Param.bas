Attribute VB_Name = "modDA_Param"
' ============================================================
' modDA_Param.bas
' Acces donnees - feuille Param et metadonnees export
' ============================================================
Option Explicit

Public Sub ApplyMetaToSourceParamSheet(ByVal wbSource As Workbook)
    Dim wsParam As Worksheet
    Dim dExo As Date
    Dim unitLabel As String

    On Error GoTo EH
    If wbSource Is Nothing Then Err.Raise vbObjectError + 1401, , "Classeur source introuvable."

    Set wsParam = wbSource.Worksheets("Param")
    If Not IsValidExerciceDate_UI(gExercice, dExo) Then Err.Raise vbObjectError + 1403, , "Date d'exercice invalide."

    If gGenerateInKE Then
        unitLabel = "en K" & ChrW$(8364)
        
    Else
        unitLabel = "en euros"
    End If

    wsParam.Range("B3").value = gClient
    wsParam.Range("B4").value = dExo
    wsParam.Range("B4").NumberFormat = "dd/mm/yyyy"

    ' B5 = Version (deplacement depuis B6 pour liberer B6 pour DATE N-1)
    wsParam.Range("A5").value = "Version"
    wsParam.Range("B5").value = gVersion

    ' B6 = DATE N-1 (nouvelle cellule, libelle A6 renomme)
    wsParam.Range("A6").value = "DATE N-1"
    Dim dN1Param As Date
    If Len(Trim$(gExerciceN1)) > 0 And IsValidExerciceDate_UI(gExerciceN1, dN1Param) Then
        wsParam.Range("B6").value = dN1Param
        wsParam.Range("B6").NumberFormat = "dd/mm/yyyy"
    Else
        wsParam.Range("B6").value = gExerciceN1
    End If

    wsParam.Range("B7").value = unitLabel

    wsParam.Calculate
    wbSource.Calculate
    gMetaAppliedToParam = True

    modKETrace.LogKE "Meta applied to Param | B3=" & CStr(wsParam.Range("B3").value) & _
                     " | B4=" & Format$(CDate(wsParam.Range("B4").value), "dd/mm/yyyy") & _
                     " | B5(Version)=" & CStr(wsParam.Range("B5").value) & _
                     " | B6(DateN1)=" & CStr(wsParam.Range("B6").value) & _
                     " | B7=" & CStr(wsParam.Range("B7").value), "ApplyMetaToSourceParamSheet", "Param", wbSource.Name
CleanExit:
    Exit Sub
EH:
    SafeLogNoUI "ApplyMetaToSourceParamSheet failed | Err=" & Err.Number & " | Desc=''" & Err.Description & "''", "ApplyMetaToSourceParamSheet"
    Err.Clear
    Resume CleanExit
End Sub

Public Sub ResetSourceParamPlaceholders(ByVal wbSource As Workbook)
    Dim wsParam As Worksheet
    On Error Resume Next
    Set wsParam = wbSource.Worksheets("Param")
    On Error GoTo 0
    If wsParam Is Nothing Then Exit Sub

    wsParam.Range("B3").value = "'@CLIENT"
    wsParam.Range("B4").value = "'@DATE"
    wsParam.Range("B5").value = "'@VERSION"
    wsParam.Range("B6").value = "'@DATE_N1"
    wsParam.Range("B7").value = "'@euros"
End Sub

Public Sub WriteMetaToBS_Export_CDC(ByVal wsBS As Worksheet)
    'DEPRECATED: meta driven by Param sheet formulas
    Exit Sub
End Sub

Public Sub WriteMetaToSIG_Export_CDC(ByVal wsSIG As Worksheet)
    'DEPRECATED: meta driven by Param sheet formulas
    Exit Sub
End Sub

Public Function GetExportModeFromFrmLeadMeta() As eExportMode
    If gExportMode = 0 Then gExportMode = emFS
    GetExportModeFromFrmLeadMeta = gExportMode
End Function
