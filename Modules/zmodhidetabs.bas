Attribute VB_Name = "zmodhidetabs"
Option Explicit

' Masque tous les onglets du wbSource sauf l'accueil EasYFS (LEADS compris).
' Nom de procedure conserve : il peut etre affecte a un bouton.
Sub MasquerTousSaufEasYFS()
    Dim ws As Worksheet
    Dim wsHome As Worksheet

    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, SH_EASYFS, vbTextCompare) = 0 Then Set wsHome = ws
    Next ws
    If wsHome Is Nothing Then
        MsgBox "Onglet d'accueil '" & SH_EASYFS & "' introuvable : aucun onglet n'a " & ChrW$(233) & "t" & ChrW$(233) & " masqu" & ChrW$(233) & ".", vbExclamation
        Exit Sub
    End If

    wsHome.Visible = xlSheetVisible
    For Each ws In ThisWorkbook.Worksheets
        If Not ws Is wsHome Then ws.Visible = xlSheetVeryHidden
    Next ws

    wsHome.Activate
End Sub
