VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmapoint 
   Caption         =   "UserForm1"
   ClientHeight    =   7248
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   9504.001
   OleObjectBlob   =   "frmapoint.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmapoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False





Option Explicit

' ============================================================
' frmapoint - Point d'entree unique V1.2
' cmdcreate  : import 2 fichiers N / N-1 -> frmImportBalanceV6
' cmdcompare : balance comparative 4 colonnes -> dialog fichier
' ============================================================

Private Sub UserForm_Initialize()
    ModNovancesTheme.AppliquerTheme Me
    ModNovancesTheme.AjouterBarreTitre Me, "CHOIX DE BALANCE"
    Me.caption = "Choisir le type de balance"
End Sub

' Bouton CREER : deux fichiers separes N et N-1
Private Sub cmdcreate_Click()
    Me.Hide
    gEntryPointWasYes = False
    Dim ufImp As New frmImportBalanceV6
    ufImp.Show vbModal
    Unload ufImp
    Unload Me
End Sub

' Bouton COMPARER : fichier balance comparative 4 colonnes
Private Sub cmdcompare_Click()
    Me.Hide
    gEntryPointWasYes = True
    modOrchestrator.RunCompareFlow
    Unload Me
End Sub
