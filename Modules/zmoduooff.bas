Attribute VB_Name = "zmoduooff"
Option Explicit

Public Sub EnleverToutesProtections()
    ' Retire toutes les protections de feuilles via la routine centralisee.
    Dim ws As Worksheet

    For Each ws In ThisWorkbook.Worksheets
        zmoduseronly.UnprotectSheetForMacros ws
    Next ws
End Sub

' ============================================================
' GESTION DU MODE MACRO - compteur de profondeur d'imbrication
'
' Regle :
'   BeginMacroMode : incremente gMacroDepth.
'       Si profondeur passe de 0 a 1 : deprotege les feuilles.
'   EndMacroMode   : decremente gMacroDepth.
'       Si profondeur revient a 0    : re-protege les feuilles (UserInterfaceOnly).
'
' Objectif : eviter une re-protection prematuree quand une macro
' principale appelle une sous-macro qui elle-meme appelle EndMacroMode.
' La re-protection n'a lieu qu'a la sortie du flux de plus haut niveau.
' ============================================================

Public Sub BeginMacroMode()
    ' Deprotege au premier niveau pour les operations critiques. Une seule passe sur les
    ' feuilles, ecran fige : l'ancienne sequence protegeait d'abord tout (ActivateProtection)
    ' pour tout deproteger aussitot, ce qui doublait le temps d'ouverture du premier formulaire.
    ' UnprotectSheetForMacros essaie deja le mot de passe courant puis l'ancien.
    Dim oldScreen As Boolean
    gMacroDepth = gMacroDepth + 1
    If gMacroDepth = 1 Then
        oldScreen = Application.ScreenUpdating
        Application.ScreenUpdating = False
        EnleverToutesProtections
        Application.ScreenUpdating = oldScreen
    End If
End Sub

Public Sub EndMacroMode()
    ' Decremente le compteur et re-protege uniquement au retour au niveau zero.
    If gMacroDepth > 0 Then gMacroDepth = gMacroDepth - 1
    If gMacroDepth = 0 Then
        zmoduseronly.ActivateProtection
    End If
End Sub
