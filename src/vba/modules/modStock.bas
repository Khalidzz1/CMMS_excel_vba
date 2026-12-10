Attribute VB_Name = "modStock"
Option Explicit

' =========================================================================
'  modStock : mouvements de stock (entrees / sorties) et actualisation
'  Journal unique : feuille Mouvements (source de verite du stock actuel)
' =========================================================================

Public Sub EntreeStock()
    Dim wsM As Worksheet, wsTB As Worksheet
    Dim refPDR As String, qte As Variant, pu As Variant, comment As String
    Dim lig As Long, ligTB As Variant

    Set wsM = Feuille("Mouvements")
    Set wsTB = Feuille("TB_Stock")

    refPDR = Trim$(CStr(Application.InputBox( _
        "Reference de la piece de rechange (ex : PART-001) :", _
        "Entree de stock", Type:=2)))
    If Not RefExiste(refPDR) Then
        MsgBox "Reference inconnue. Verifiez la liste du tableau de bord stock.", _
               vbExclamation, "Entree de stock"
        Exit Sub
    End If

    qte = Application.InputBox("Quantite entree en stock :", "Entree de stock", Type:=1)
    If VarType(qte) = vbBoolean Or qte <= 0 Then Exit Sub

    pu = Application.InputBox("Prix unitaire (MAD) :", "Entree de stock", _
        Default:=PrixDe(refPDR), Type:=1)
    If VarType(pu) = vbBoolean Or pu < 0 Then Exit Sub

    comment = CStr(Application.InputBox("Commentaire (n commande, fournisseur...) :", _
        "Entree de stock", Default:="Reapprovisionnement", Type:=2))
    If comment = "Faux" Or comment = "False" Then comment = "Reapprovisionnement"

    Deproteger wsM
    lig = LigneLibre(wsM, 1)
    wsM.Cells(lig, 1).Value = Date
    wsM.Cells(lig, 2).Value = Format$(Time, "hh:mm")
    wsM.Cells(lig, 3).Value = "ENTREE"
    wsM.Cells(lig, 4).Value = refPDR
    wsM.Cells(lig, 5).Value = DesignationDe(refPDR)
    wsM.Cells(lig, 6).Value = CDbl(qte)
    wsM.Cells(lig, 7).Value = CDbl(pu)
    wsM.Cells(lig, 8).Value = CDbl(qte) * CDbl(pu)
    wsM.Cells(lig, 9).Value = UtilisateurActuel
    wsM.Cells(lig, 10).Value = "-"
    wsM.Cells(lig, 11).Value = comment
    Proteger wsM

    Application.Calculate
    Dim nouveau As Double
    nouveau = StockActuelDe(refPDR)
    MsgBox "Entree enregistree." & vbCrLf & vbCrLf & _
           refPDR & " (" & DesignationDe(refPDR) & ")" & vbCrLf & _
           "Stock actuel : " & Format$(nouveau, "0") & " pcs", _
           vbInformation, "Entree de stock"
    OuvrirFeuille "Mouvements"
End Sub

Public Sub SortieStock()
    Dim wsM As Worksheet
    Dim refPDR As String, qte As Variant, comment As String, machine As String
    Dim lig As Long, dispo As Double

    Set wsM = Feuille("Mouvements")

    refPDR = Trim$(CStr(Application.InputBox( _
        "Reference de la piece consommee :", "Sortie de stock", Type:=2)))
    If Not RefExiste(refPDR) Then
        MsgBox "Reference inconnue.", vbExclamation, "Sortie de stock"
        Exit Sub
    End If

    dispo = StockActuelDe(refPDR)
    qte = Application.InputBox("Quantite sortie (stock actuel : " & _
        Format$(dispo, "0") & " pcs) :", "Sortie de stock", Type:=1)
    If VarType(qte) = vbBoolean Or qte <= 0 Then Exit Sub
    If CDbl(qte) > dispo Then
        MsgBox "Quantite superieure au stock disponible (" & _
               Format$(dispo, "0") & " pcs).", vbCritical, "Sortie refusee"
        Exit Sub
    End If

    machine = CStr(Application.InputBox("Machine / atelier concerne(e) :", _
        "Sortie de stock", Default:="Primary Production Equipment", Type:=2))
    If machine = "Faux" Or machine = "False" Then machine = "Primary Production Equipment"

    comment = CStr(Application.InputBox("Commentaire (intervention, DI...) :", _
        "Sortie de stock", Default:="Consommation maintenance", Type:=2))
    If comment = "Faux" Or comment = "False" Then comment = "Consommation maintenance"

    Deproteger wsM
    lig = LigneLibre(wsM, 1)
    wsM.Cells(lig, 1).Value = Date
    wsM.Cells(lig, 2).Value = Format$(Time, "hh:mm")
    wsM.Cells(lig, 3).Value = "SORTIE"
    wsM.Cells(lig, 4).Value = refPDR
    wsM.Cells(lig, 5).Value = DesignationDe(refPDR)
    wsM.Cells(lig, 6).Value = CDbl(qte)
    wsM.Cells(lig, 7).Value = PrixDe(refPDR)
    wsM.Cells(lig, 8).Value = CDbl(qte) * PrixDe(refPDR)
    wsM.Cells(lig, 9).Value = UtilisateurActuel
    wsM.Cells(lig, 10).Value = machine
    wsM.Cells(lig, 11).Value = comment
    Proteger wsM

    Application.Calculate
    Dim nouveau As Double, wsTB As Worksheet, statut As String
    Set wsTB = Feuille("TB_Stock")
    nouveau = StockActuelDe(refPDR)
    lig = Application.Match(refPDR, wsTB.Range("A7:A30"), 0)
    If Not IsError(lig) Then statut = CStr(wsTB.Cells(6 + CLng(lig), 8).Value)
    MsgBox "Sortie enregistree." & vbCrLf & vbCrLf & _
           refPDR & " : stock actuel " & Format$(nouveau, "0") & " pcs" & vbCrLf & _
           "Statut : " & statut, vbInformation, "Sortie de stock"
    OuvrirFeuille "Mouvements"
End Sub

Public Sub ActualiserTB()
    Application.CalculateFull
    Dim wsTB As Worksheet, nbRouge As Long, nbOrange As Long
    Set wsTB = Feuille("TB_Stock")
    nbRouge = Application.WorksheetFunction.CountIf(wsTB.Range("H7:H30"), "ROUGE") _
            + Application.WorksheetFunction.CountIf(wsTB.Range("H7:H30"), "RUPTURE")
    nbOrange = Application.WorksheetFunction.CountIf(wsTB.Range("H7:H30"), "ORANGE")
    MsgBox "Tableau de bord actualise." & vbCrLf & vbCrLf & _
           "References en rouge (sous SS) : " & nbRouge & vbCrLf & _
           "References en orange (SS a PC) : " & nbOrange, _
           vbInformation, "Tableau de bord stock"
    OuvrirFeuille "TB_Stock"
End Sub

Private Function PrixDe(ByVal refPDR As String) As Double
    Dim ws As Worksheet, r As Variant
    Set ws = Feuille("TB_Stock")
    r = Application.Match(refPDR, ws.Range("A7:A30"), 0)
    If IsError(r) Then
        PrixDe = 0
    Else
        PrixDe = CDbl(ws.Cells(6 + CLng(r), 11).Value)
    End If
End Function

