Attribute VB_Name = "zmodTestImportFEC"
Option Explicit

' ============================================================
' zmodTestImportFEC.bas
' Outil developpeur : controle de l'import d'un FEC texte (LF / CRLF / CR, UTF-8 / ANSI).
' Lancement : panneau VBA, curseur dans Test_ImportFEC_LF, F5.
' Criteres attendus (FTO_-_34357054500024FEC20260630.txt) :
'   43 454 lignes lues, Debit = Credit = 602 380 314,43, somme des soldes = 0,00,
'   280 comptes CompteNum distincts, delimiteur |, encodage Windows-1252.
' ============================================================

Public Sub Test_ImportFEC_LF()
    Const TOLERANCE_EUR As Double = 1#
    Dim vPath As Variant
    Dim arr As Variant
    Dim info As String
    Dim stats As Variant
    Dim sumSoldes As Double
    Dim i As Long
    Dim t0 As Single
    Dim elapsed As Single
    Dim msg As String
    Dim balanced As Boolean

    On Error GoTo EH

    vPath = Application.GetOpenFilename("Fichiers FEC (*.txt;*.csv;*.dat),*.txt;*.csv;*.dat", , "S" & ChrW$(233) & "lectionner un FEC texte")
    If VarType(vPath) = vbBoolean Then Exit Sub

    t0 = Timer
    arr = modBalanceCreator.FEC_ToBalanceArray_FromPath(CStr(vPath), info, stats)
    elapsed = Timer - t0

    If IsArray(arr) Then
        For i = LBound(arr, 1) To UBound(arr, 1)
            sumSoldes = sumSoldes + CDbl(arr(i, 3))
        Next i
    End If
    balanced = IsArray(arr) And (Abs(sumSoldes) <= TOLERANCE_EUR)

    msg = "Fichier : " & CStr(vPath) & vbCrLf & vbCrLf
    If IsArray(stats) Then
        msg = msg & "Encodage : " & CStr(stats(0)) & vbCrLf
        msg = msg & "D" & ChrW$(233) & "limiteur : " & CStr(stats(1)) & vbCrLf
        msg = msg & "Lignes lues (hors en-t" & ChrW$(234) & "te) : " & Format$(stats(2), "#,##0") & vbCrLf
        msg = msg & "Lignes exploit" & ChrW$(233) & "es : " & Format$(stats(3), "#,##0") & vbCrLf
        msg = msg & "Total d" & ChrW$(233) & "bit : " & Format$(stats(4), "#,##0.00") & vbCrLf
        msg = msg & "Total cr" & ChrW$(233) & "dit : " & Format$(stats(5), "#,##0.00") & vbCrLf
        msg = msg & "Comptes CompteNum distincts : " & Format$(stats(6), "#,##0") & vbCrLf
        msg = msg & "Comptes produits (balance) : " & Format$(stats(7), "#,##0") & vbCrLf
    End If
    msg = msg & "Somme des soldes : " & Format$(sumSoldes, "#,##0.00") & vbCrLf
    msg = msg & "Balance " & ChrW$(233) & "quilibr" & ChrW$(233) & "e : " & IIf(balanced, "OK", "KO") & vbCrLf
    msg = msg & "Dur" & ChrW$(233) & "e : " & Format$(elapsed, "0.00") & " s" & vbCrLf & vbCrLf
    msg = msg & "Diagnostic : " & info

    MsgBox msg, IIf(balanced, vbInformation, vbExclamation), "Test import FEC"
    Exit Sub
EH:
    MsgBox "Erreur Test_ImportFEC_LF (" & Err.Number & ") : " & Err.Description, vbCritical
End Sub
