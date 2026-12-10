Attribute VB_Name = "modDI"
Option Explicit

' =========================================================================
'  modDI : demandes d'intervention
' =========================================================================

Public Sub EnregistrerDI()
    Dim ws As Worksheet, lig As Long
    Dim dDem As Variant, machine As String, decl As String
    Dim descr As String, prio As String

    Set ws = Feuille("DI")
    dDem = ws.Range("C5").Value
    machine = Trim$(CStr(ws.Range("C6").Value))
    decl = Trim$(CStr(ws.Range("C7").Value))
    descr = Trim$(CStr(ws.Range("C8").Value))
    prio = Trim$(CStr(ws.Range("C9").Value))

    If Not IsDate(dDem) Then
        MsgBox "Saisissez une date valide en C5.", vbExclamation, "Demande d'intervention"
        Exit Sub
    End If
    If Not TexteOK(machine) Or Not TexteOK(descr) Then
        MsgBox "Machine et description sont obligatoires (C6, C8).", _
               vbExclamation, "Demande d'intervention"
        Exit Sub
    End If
    If Not TexteOK(decl) Then decl = UtilisateurActuel
    If prio <> "1" And prio <> "2" And prio <> "3" Then prio = "2"

    Deproteger ws
    lig = LigneLibre(ws, 1)
    If lig < 14 Then lig = 14
    ws.Cells(lig, 1).Value = "DI-" & Format$(lig - 13, "000")
    ws.Cells(lig, 2).Value = CDate(dDem)
    ws.Cells(lig, 3).Value = machine
    ws.Cells(lig, 4).Value = decl
    ws.Cells(lig, 5).Value = descr
    ws.Cells(lig, 6).Value = prio & " - " & LibellePriorite(prio)
    ws.Cells(lig, 7).Value = "Ouverte"
    ws.Cells(lig, 8).Value = "-"
    ws.Cells(lig, 9).Value = ""
    ws.Cells(lig, 10).Value = ""
    ws.Cells(lig, 11).Value = ""
    ws.Range("C5:C9").ClearContents
    Proteger ws
    Application.Calculate
    MsgBox "Demande enregistree sous la reference " & ws.Cells(lig, 1).Value & ".", _
           vbInformation, "Demande d'intervention"

    ' >>> Ajout modFicheDI : genere la fiche PDF de la DI qui vient d'etre enregistree
    modFicheDI.GenererFicheDI CStr(ws.Cells(lig, 1).Value)
End Sub

Private Function LibellePriorite(ByVal p As String) As String
    If p = "1" Then
        LibellePriorite = "Haute"
    ElseIf p = "3" Then
        LibellePriorite = "Basse"
    Else
        LibellePriorite = "Moyenne"
    End If
End Function

Public Sub DIPrendreEnCours()
    Dim ws As Worksheet, num As String, r As Variant
    Set ws = Feuille("DI")
    num = Trim$(CStr(Application.InputBox("Numero de la demande (ex : DI-002) :", _
        "Prendre en cours", Type:=2)))
    If Not TexteOK(num) Then Exit Sub
    r = Application.Match(num, ws.Range("A14:A300"), 0)
    If IsError(r) Then
        MsgBox "Demande introuvable.", vbExclamation, "Demande d'intervention"
        Exit Sub
    End If
    If CStr(ws.Cells(13 + CLng(r), 7).Value) = "Fermee" Then
        MsgBox "Cette demande est deja fermee.", vbExclamation, "Demande d'intervention"
        Exit Sub
    End If
    Deproteger ws
    ws.Cells(13 + CLng(r), 7).Value = "En cours"
    ws.Cells(13 + CLng(r), 8).Value = UtilisateurActuel
    Proteger ws
    MsgBox num & " prise en charge par " & UtilisateurActuel & ".", _
           vbInformation, "Demande d'intervention"
End Sub

Public Sub DICloturer()
    Dim ws As Worksheet, num As String, r As Variant
    Dim temps As Variant, cout As Variant
    Set ws = Feuille("DI")
    num = Trim$(CStr(Application.InputBox("Numero de la demande a cloturer (ex : DI-002) :", _
        "Cloturer une demande", Type:=2)))
    If Not TexteOK(num) Then Exit Sub
    r = Application.Match(num, ws.Range("A14:A300"), 0)
    If IsError(r) Then
        MsgBox "Demande introuvable.", vbExclamation, "Demande d'intervention"
        Exit Sub
    End If
    If CStr(ws.Cells(13 + CLng(r), 7).Value) = "Fermee" Then
        MsgBox "Cette demande est deja fermee.", vbExclamation, "Demande d'intervention"
        Exit Sub
    End If

    temps = Application.InputBox("Temps passe (heures) :", "Cloturer une demande", Type:=1)
    If VarType(temps) = vbBoolean Then Exit Sub
    cout = Application.InputBox("Cout des pieces de rechange consommees (MAD) :", _
        "Cloturer une demande", Default:=0, Type:=1)
    If VarType(cout) = vbBoolean Then Exit Sub

    Deproteger ws
    ws.Cells(13 + CLng(r), 7).Value = "Fermee"
    If CStr(ws.Cells(13 + CLng(r), 8).Value) = "-" Or _
       ws.Cells(13 + CLng(r), 8).Value = "" Then
        ws.Cells(13 + CLng(r), 8).Value = UtilisateurActuel
    End If
    ws.Cells(13 + CLng(r), 9).Value = Date
    ws.Cells(13 + CLng(r), 10).Value = CDbl(temps)
    ws.Cells(13 + CLng(r), 11).Value = CDbl(cout)
    Proteger ws
    Application.Calculate
    MsgBox num & " fermee." & vbCrLf & "Temps passe : " & Format$(CDbl(temps), "0.0") & _
           " h - Cout PDR : " & Format$(CDbl(cout), "#,##0") & " MAD", _
           vbInformation, "Demande d'intervention"
End Sub

