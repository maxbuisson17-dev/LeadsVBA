Attribute VB_Name = "zmodUnuser"
Option Explicit

' ============================================================
' zmodUnuser.bas
' Outil developpeur : retire la protection de toutes les feuilles du classeur
' pour pouvoir les modifier a la main.
' Lancement : panneau VBA, curseur dans OterProtectionsToutesFeuilles, F5
'             (ou Alt+F8 depuis Excel).
'
' Reutilise zmoduseronly.UnprotectSheetForMacros (mot de passe courant puis
' ancien mot de passe) : aucun mot de passe n'est duplique ici.
'
' La protection revient automatiquement :
'   - a la reouverture du classeur (Auto_Open -> ActivateProtection),
'   - a la fin de toute macro du flux (EndMacroMode -> ActivateProtection),
'   - ou manuellement via zmoduseronly.ActivateProtection.
' ============================================================

Public Sub OterProtectionsToutesFeuilles()
    Dim ws As Worksheet
    Dim stillProtected As String

    For Each ws In ThisWorkbook.Worksheets
        zmoduseronly.UnprotectSheetForMacros ws
        If ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios Then
            stillProtected = stillProtected & vbCrLf & " - " & ws.Name
        End If
    Next ws

    If Len(stillProtected) = 0 Then
        MsgBox "Toutes les feuilles sont d" & ChrW$(233) & "prot" & ChrW$(233) & "g" & ChrW$(233) & "es.", vbInformation
    Else
        MsgBox "Feuilles encore prot" & ChrW$(233) & "g" & ChrW$(233) & "es (mot de passe inconnu) :" & stillProtected, vbExclamation
    End If
End Sub
