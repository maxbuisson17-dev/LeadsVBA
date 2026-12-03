Attribute VB_Name = "zmodPp1"
Sub AgrandirPolicesPlus1()

    Dim ws As Worksheet
    Dim cellule As Range
    Dim i As Long
    Dim affichageInitial As Boolean

    affichageInitial = Application.ScreenUpdating
    On Error GoTo GestionErreur
    Application.ScreenUpdating = False

    For Each ws In ThisWorkbook.Worksheets
        For Each cellule In ws.UsedRange.Cells

            ' Traiter les cellules fusionnées une seule fois
            If cellule.MergeCells Then
                If cellule.Address <> _
                   cellule.MergeArea.Cells(1, 1).Address Then
                    GoTo CelluleSuivante
                End If
            End If

            If Not IsEmpty(cellule.Value2) Or cellule.HasFormula Then
                If IsNull(cellule.Font.Size) Then
                    ' Préserver les différentes tailles dans une cellule
                    For i = 1 To cellule.Characters.Count
                        With cellule.Characters(i, 1).Font
                            If .Size <= 408 Then .Size = .Size + 1
                        End With
                    Next i
                Else
                    With cellule.Font
                        If .Size <= 408 Then .Size = .Size + 1
                    End With
                End If
            End If

CelluleSuivante:
        Next cellule
    Next ws

    Application.ScreenUpdating = affichageInitial
    MsgBox "Les polices ont été agrandies de 1 point.", vbInformation
    Exit Sub

GestionErreur:
    Application.ScreenUpdating = affichageInitial
    MsgBox "Traitement interrompu : " & Err.Description & vbCrLf & _
           "Certaines cellules ont peut-être déjà été modifiées.", vbExclamation

End Sub


Sub ReduirePolicesMoins1()

    Dim ws As Worksheet
    Dim cellule As Range
    Dim i As Long
    Dim affichageInitial As Boolean

    affichageInitial = Application.ScreenUpdating
    On Error GoTo GestionErreur
    Application.ScreenUpdating = False

    For Each ws In ThisWorkbook.Worksheets
        For Each cellule In ws.UsedRange.Cells

            ' Traiter les cellules fusionnées une seule fois
            If cellule.MergeCells Then
                If cellule.Address <> _
                   cellule.MergeArea.Cells(1, 1).Address Then
                    GoTo CelluleSuivante
                End If
            End If

            If Not IsEmpty(cellule.Value2) Or cellule.HasFormula Then
                If IsNull(cellule.Font.Size) Then
                    ' Préserver les différentes tailles dans une cellule
                    For i = 1 To cellule.Characters.Count
                        With cellule.Characters(i, 1).Font
                            .Size = Application.Max(1, .Size - 1)
                        End With
                    Next i
                Else
                    With cellule.Font
                        .Size = Application.Max(1, .Size - 1)
                    End With
                End If
            End If

CelluleSuivante:
        Next cellule
    Next ws

    Application.ScreenUpdating = affichageInitial
    MsgBox "Les polices ont été réduites de 1 point.", vbInformation
    Exit Sub

GestionErreur:
    Application.ScreenUpdating = affichageInitial
    MsgBox "Traitement interrompu : " & Err.Description & vbCrLf & _
           "Certaines cellules ont peut-être déjà été modifiées.", vbExclamation

End Sub
