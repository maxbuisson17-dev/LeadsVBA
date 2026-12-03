VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProgressGeneration 
   Caption         =   "UserForm1"
   ClientHeight    =   3036
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4584
   OleObjectBlob   =   "frmProgressGeneration.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmProgressGeneration"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

' AJOUT: references aux controles crees dynamiquement
Private mLblStep As MSForms.label
Private mLblFill As MSForms.label

' AJOUT: indicateur de bonne initialisation (guard UpdateProgress / CloseProgress)
Private mIsInitialized As Boolean

Private Const PROGRESS_FILL_MAX As Long = 318  ' AJOUT: largeur max barre verte en points
Private Const TOTAL_STEPS       As Long = 7    ' AJOUT: nombre total d etapes

' ============================================================
' UserForm_Initialize
' Cree tous les controles dynamiquement.
' Aucun controle designer requis - formulaire autonome.
' ============================================================
Private Sub UserForm_Initialize()
    Dim lblTitle As MSForms.label
    Dim lblBg    As MSForms.label

    On Error GoTo EH

    ' --- Dimensionnement du formulaire ---
    With Me
        .caption = "G" & ChrW$(233) & "n" & ChrW$(233) & "ration en cours"
        .Width = 360
        .Height = 165
        .BackColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
    End With

    ' --- Titre ---
    Set lblTitle = Me.Controls.Add("Forms.Label.1", "lblTitle", True)
    With lblTitle
        .caption = "G" & ChrW$(233) & "n" & ChrW$(233) & "ration en cours"
        .Left = 12
        .Top = 10
        .Width = PROGRESS_FILL_MAX
        .Height = 22
        .Font.Bold = True
        .Font.Size = 11
        .Font.Name = "Calibri"
        .ForeColor = RGB(30, 30, 30)
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
    End With

    ' --- Etape en cours ---
    Set mLblStep = Me.Controls.Add("Forms.Label.1", "lblStep", True)
    With mLblStep
        .caption = "Initialisation..."
        .Left = 12
        .Top = 38
        .Width = PROGRESS_FILL_MAX
        .Height = 16
        .Font.Size = 9
        .Font.Name = "Calibri"
        .ForeColor = RGB(90, 90, 90)
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
    End With

    ' --- Fond gris fixe de la barre ---
    Set lblBg = Me.Controls.Add("Forms.Label.1", "lblProgressBg", True)
    With lblBg
        .caption = ""
        .Left = 12
        .Top = 62
        .Width = PROGRESS_FILL_MAX
        .Height = 22
        .BackColor = RGB(220, 220, 220)
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
    End With

    ' --- Barre verte (sans texte ni graduation, largeur croissante) ---
    Set mLblFill = Me.Controls.Add("Forms.Label.1", "lblProgressFill", True)
    With mLblFill
        .caption = ""
        .Left = 12
        .Top = 62
        .Width = 0
        .Height = 22
        .BackColor = RGB(0, 153, 0)
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
    End With

    mIsInitialized = True
    Exit Sub
EH:
    Debug.Print "frmProgressGeneration.Initialize error: " & Err.Number & " - " & Err.Description
End Sub

' ============================================================
' UpdateProgress
' Appel : frmProgressGeneration.UpdateProgress "Libelle", indexEtape, totalEtapes
' Met a jour le texte et la barre verte proportionnellement.
' ============================================================
Public Sub UpdateProgress(ByVal etape As String, ByVal indexEtape As Long, ByVal totalEtapes As Long)
    Dim pct      As Double
    Dim newWidth As Long

    If Not mIsInitialized Then Exit Sub

    On Error Resume Next
    mLblStep.caption = etape

    If totalEtapes > 0 Then
        pct = CDbl(indexEtape) / CDbl(totalEtapes)
    Else
        pct = 0
    End If
    If pct < 0 Then pct = 0
    If pct > 1 Then pct = 1

    newWidth = CLng(pct * PROGRESS_FILL_MAX)
    mLblFill.Width = newWidth

    ' Rafraichit la fenetre et le fond (onglet EasYFS) meme ecran fige : aucune zone grise.
    modExportEngine.RepaintBackdrop
    On Error GoTo 0
End Sub

' ============================================================
' CloseProgress
' Fermeture propre - n agit que si le formulaire est initialise.
' ============================================================
Public Sub CloseProgress()
    If Not mIsInitialized Then Exit Sub
    On Error Resume Next
    Unload Me
    On Error GoTo 0
End Sub

' ============================================================
' UserForm_QueryClose
' Bloque la croix utilisateur pendant la generation.
' La fermeture par code (Unload Me / CloseProgress) reste autorisee.
' ============================================================
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True
End Sub

