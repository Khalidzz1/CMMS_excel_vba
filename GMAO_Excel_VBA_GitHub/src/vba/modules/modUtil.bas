Attribute VB_Name = "modUtil"
Option Explicit

' Etat memorise par Deproteger : Proteger ne re-verrouille la feuille que
' si elle l'etait avant l'operation. Ainsi, si l'utilisateur a deprotege
' volontairement une feuille, les boutons ne la reverrouillent pas.
Private etaitProtegee As Boolean

' =========================================================================
'  modUtil : fonctions utilitaires partagees
' =========================================================================

Public Const MDP_PROTECTION As String = "CHANGE_ME_BEFORE_USE"  ' TODO: replace before local use
Public Const PREMIERE_LIGNE_STOCK As Long = 7
Public Const DERNIERE_LIGNE_STOCK As Long = 30      ' 24 pieces de rechange

Public Function HashMDP(ByVal s As String) As String
    ' Hachage simple (obfuscation, non cryptographique).
    Dim h As Double, i As Long, c As Long
    h = 7
    For i = 1 To Len(s)
        c = Asc(Mid$(s, i, 1))
        h = (h * 31 + c) - Int((h * 31 + c) / 1000000007) * 1000000007
    Next i
    HashMDP = "H" & Hex$(h)
End Function

Public Sub OuvrirFeuille(ByVal nom As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(nom).Visible = xlSheetVisible
    ThisWorkbook.Worksheets(nom).Activate
    On Error GoTo 0
End Sub

Public Sub Proteger(ByVal ws As Worksheet)
    If etaitProtegee Then
        ws.Protect Password:=MDP_PROTECTION, DrawingObjects:=False, _
                   Contents:=True, Scenarios:=False, _
                   AllowFormattingCells:=False, AllowSorting:=False, _
                   AllowFiltering:=False
    End If
End Sub

Public Sub Deproteger(ByVal ws As Worksheet)
    etaitProtegee = ws.ProtectContents
    On Error Resume Next
    ws.Unprotect Password:=MDP_PROTECTION
    On Error GoTo 0
End Sub

Public Function Feuille(ByVal nom As String) As Worksheet
    Set Feuille = ThisWorkbook.Worksheets(nom)
End Function

Public Function RefExiste(ByVal refPDR As String) As Boolean
    Dim ws As Worksheet, r As Variant
    Set ws = Feuille("TB_Stock")
    r = Application.Match(refPDR, ws.Range("A7:A30"), 0)
    RefExiste = Not IsError(r)
End Function

Public Function DesignationDe(ByVal refPDR As String) As String
    Dim ws As Worksheet, r As Variant
    Set ws = Feuille("TB_Stock")
    r = Application.Match(refPDR, ws.Range("A7:A30"), 0)
    If IsError(r) Then
        DesignationDe = ""
    Else
        DesignationDe = CStr(ws.Cells(6 + CLng(r), 2).Value)
    End If
End Function

Public Function StockActuelDe(ByVal refPDR As String) As Double
    ' Stock = entrees - sorties (source unique : journal Mouvements)
    Dim wsM As Worksheet
    Set wsM = Feuille("Mouvements")
    Dim entrees As Double, sorties As Double
    entrees = Application.WorksheetFunction.SumIfs( _
        wsM.Range("F:F"), wsM.Range("D:D"), refPDR, wsM.Range("C:C"), "ENTREE")
    sorties = Application.WorksheetFunction.SumIfs( _
        wsM.Range("F:F"), wsM.Range("D:D"), refPDR, wsM.Range("C:C"), "SORTIE")
    StockActuelDe = entrees - sorties
End Function

Public Sub AlerterAuDemarrage()
    ' Declenchement automatique : alertes stock et demandes ouvertes a la connexion
    On Error Resume Next
    Dim wsTB As Worksheet, wsDI As Worksheet
    Set wsTB = Feuille("TB_Stock")
    Set wsDI = Feuille("DI")
    Dim nbRouge As Long, nbOrange As Long, nbDI As Long
    nbRouge = Application.WorksheetFunction.CountIf(wsTB.Range("H7:H30"), "ROUGE") _
            + Application.WorksheetFunction.CountIf(wsTB.Range("H7:H30"), "RUPTURE")
    nbOrange = Application.WorksheetFunction.CountIf(wsTB.Range("H7:H30"), "ORANGE")
    nbDI = Application.WorksheetFunction.CountIf(wsDI.Range("G14:G200"), "Ouverte") _
         + Application.WorksheetFunction.CountIf(wsDI.Range("G14:G200"), "En cours")
    Dim msg As String
    If nbRouge > 0 Then
        msg = msg & "- " & nbRouge & " reference(s) sous le stock de securite : commander en priorite." & vbCrLf
    End If
    If nbOrange > 0 Then
        msg = msg & "- " & nbOrange & " reference(s) entre SS et PC : planifier le reapprovisionnement." & vbCrLf
    End If
    If nbDI > 0 Then
        msg = msg & "- " & nbDI & " demande(s) d'intervention ouvertes ou en cours." & vbCrLf
    End If
    If msg <> "" Then
        MsgBox "Alertes automatiques du jour :" & vbCrLf & vbCrLf & msg, _
               vbExclamation, "Declenchement automatique - GMAO"
    End If
    On Error GoTo 0
End Sub

Public Function LigneLibre(ByVal ws As Worksheet, ByVal col As Long) As Long
    LigneLibre = ws.Cells(ws.Rows.Count, col).End(xlUp).Row + 1
End Function

Public Function TexteOK(ByVal s As String) As Boolean
    TexteOK = (Len(Trim$(s)) > 0)
End Function

