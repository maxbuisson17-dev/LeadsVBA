Attribute VB_Name = "zmoduseronly"
Option Explicit

Public Const SHEET_PROTECTION_PASSWORD As String = "MOON69"
Private Const LEGACY_SHEET_PROTECTION_PASSWORD As String = "motdepasse"

' AJOUT: point d'ouverture fiable depuis un module standard.
' Auto_Open est lance par Excel a l'ouverture du classeur et reinstalle
' UserInterfaceOnly, qui n'est pas conserve apres fermeture du fichier.
Public Sub Auto_Open()
    ActivateProtection
End Sub

' AJOUT: procedure publique appelable depuis EndMacroMode, Auto_Open et ThisWorkbook.Workbook_Open.
Public Sub ActivateProtection()
    ' Re-applique la protection UserInterfaceOnly sur toutes les feuilles.
    ' UserInterfaceOnly est volatile : il doit etre reinstalle a l'ouverture
    ' et apres chaque macro critique. Le mot de passe reste centralise ici.
    Dim ws As Worksheet
    Dim oldScreen As Boolean

    oldScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    For Each ws In ThisWorkbook.Worksheets
        ProtectSheetForMacros ws
    Next ws
    Application.ScreenUpdating = oldScreen
End Sub

' AJOUT: conserve pour compatibilite si appele explicitement depuis ThisWorkbook.Workbook_Open.
Public Sub Workbook_Open()
    ActivateProtection
End Sub

Public Sub ProtectSheetForMacros(ByVal ws As Worksheet)
    ' AJOUT: protection centralisee et idempotente.
    ' Une feuille deja protegee est d'abord deverrouillee afin de reposer
    ' UserInterfaceOnly:=True, sinon VBA peut etre bloque a la premiere ouverture.
    On Error Resume Next
    If ws.ProtectContents Then ws.Unprotect Password:=SHEET_PROTECTION_PASSWORD
    If ws.ProtectContents Then ws.Unprotect Password:=LEGACY_SHEET_PROTECTION_PASSWORD
    ws.Protect Password:=SHEET_PROTECTION_PASSWORD, UserInterfaceOnly:=True
    On Error GoTo 0
End Sub

Public Sub UnprotectSheetForMacros(ByVal ws As Worksheet)
    ' AJOUT: deprotection centralisee pour les macros qui doivent modifier
    ' structure, visibilite ou contenus avant re-protection en UserInterfaceOnly.
    On Error Resume Next
    If Not (ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios) Then Exit Sub   ' deja deprotegee
    ws.Unprotect Password:=SHEET_PROTECTION_PASSWORD
    If ws.ProtectContents Then ws.Unprotect Password:=LEGACY_SHEET_PROTECTION_PASSWORD
    On Error GoTo 0
End Sub
