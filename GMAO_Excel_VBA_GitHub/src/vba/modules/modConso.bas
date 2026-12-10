Attribute VB_Name = "modConso"
Option Explicit

' =========================================================================
'  modConso : consommation des mois precedents et recalcule des
'  caracteristiques de stock (SS, PC, Qe)
' =========================================================================

Public Sub EnregistrerConso()
    Dim wsC As Worksheet, wsD As Worksheet, wsK As Worksheet
    Dim i As Long, j As Long, v As Variant
    Dim refPDR As String, cm As Double, sigma As Double, ss As Double
    Dim pc As Double, qe As Double

    Set wsC = Feuille("Conso_Mensuelle")
    Set wsD = Feuille("Data_Conso")
    Set wsK = Feuille("Caracteristiques")

    ' Validation : valeurs numeriques >= 0 ou vides
    For i = 7 To 30
        For j = 3 To 14
            v = wsC.Cells(i, j).Value
            If v <> "" Then
                If Not IsNumeric(v) Or CDbl(v) < 0 Then
                    MsgBox "Valeur invalide en ligne " & i & " colonne " & j & _
                           " : saisissez un nombre positif ou laissez vide.", _
                           vbCritical, "Consommations mensuelles"
                    Exit Sub
                End If
            End If
        Next j
    Next i

    ' Copie vers la base Data_Conso (lignes 2 a 25, colonnes B a M)
    Deproteger wsD
    For i = 7 To 30
        For j = 3 To 14
            wsD.Cells(i - 5, j - 1).Value = wsC.Cells(i, j).Value
        Next j
    Next i
    Proteger wsD

    Application.CalculateFull

    Dim msg As String, nRef As Long
    msg = "Consommations enregistrees." & vbCrLf & vbCrLf & _
          "Caracteristiques recalculees :" & vbCrLf & vbCrLf
    nRef = 0
    For i = 8 To 31
        refPDR = CStr(wsK.Cells(i, 1).Value)
        If refPDR <> "" Then
            nRef = nRef + 1
            If nRef <= 5 Then
                msg = msg & refPDR & " : SS=" & CStr(wsK.Cells(i, 19).Value) & _
                      "  PC=" & CStr(wsK.Cells(i, 20).Value) & _
                      "  Qe=" & CStr(wsK.Cells(i, 21).Value) & vbCrLf
            End If
        End If
    Next i
    If nRef > 5 Then msg = msg & "... (" & nRef & " references mises a jour)"
    MsgBox msg, vbInformation, "Consommation des mois precedents"
    OuvrirFeuille "TB_Stock"
End Sub

Public Sub ReinitialiserConso()
    ' Annule les saisies non enregistrees : recharge Data_Conso vers l'interface
    Dim wsC As Worksheet, wsD As Worksheet
    Dim i As Long, j As Long
    Set wsC = Feuille("Conso_Mensuelle")
    Set wsD = Feuille("Data_Conso")
    Deproteger wsC
    For i = 7 To 30
        For j = 3 To 14
            wsC.Cells(i, j).Value = wsD.Cells(i - 5, j - 1).Value
        Next j
    Next i
    Proteger wsC
    MsgBox "Saisies annulees : dernieres valeurs enregistrees rechargees.", _
           vbInformation, "Consommations mensuelles"
End Sub

