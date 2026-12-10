Attribute VB_Name = "modMP"
Option Explicit

' =========================================================================
'  modMP : maintenance preventive
'  - GenererCalendrier  : calendrier annuel (feuille MP_Calendrier)
'  - GenererPlanning    : planning mensuel des machines (MP_Planning)
'  - EnregistrerIntervention : suivi de realisation (MP_Suivi)
' =========================================================================

Public Sub GenererCalendrier()
    Dim wsP As Worksheet, wsC As Worksheet
    Dim annee As Long, m As Long, d As Date, wk As Long
    Dim i As Long, r As Long, peri As String, derL As Long

    annee = CLng(Feuille("Parametres").Range("B6").Value)
    Set wsP = Feuille("MP_Plans")
    Set wsC = Feuille("MP_Calendrier")

    Deproteger wsC
    wsC.Range("C6:BB60").ClearContents
    wsC.Range("C6:BB60").Interior.ColorIndex = xlNone
    wsC.Range("B5").Value = "Annee " & annee

    ' Bandeau des mois
    For m = 1 To 12
        d = DateSerial(annee, m, 1)
        wk = SemaineISO(d)
        If wk > 52 Then wk = 1
        wsC.Cells(6, 2 + wk).Value = UCase$(Left$(Format$(d, "mmmm"), 3)) & " " & annee
    Next m

    ' Numeros de semaines
    For wk = 1 To 52
        wsC.Cells(7, 2 + wk).Value = "S" & Format$(wk, "00")
    Next wk

    ' Marquage des interventions
    derL = wsP.Cells(wsP.Rows.Count, 2).End(xlUp).Row
    r = 8
    For i = 7 To derL
        peri = UCase$(Trim$(CStr(wsP.Cells(i, 3).Value)))
        If peri = "S" Or peri = "M" Or peri = "T" Or peri = "SA" Then
            wsC.Cells(r, 1).Value = wsP.Cells(i, 2).Value
            wsC.Cells(r, 2).Value = peri
            For m = 1 To 12
                d = DateSerial(annee, m, 1)
                If peri = "S" Then
                    MarquerSemaine wsC, r, annee, d
                ElseIf peri = "M" Then
                    MarquerSemaine wsC, r, annee, d
                ElseIf peri = "T" Then
                    If m = 1 Or m = 4 Or m = 7 Or m = 10 Then MarquerSemaine wsC, r, annee, d
                ElseIf peri = "SA" Then
                    If m = 1 Or m = 7 Then MarquerSemaine wsC, r, annee, d
                End If
            Next m
            r = r + 1
        End If
    Next i

    Proteger wsC
    MsgBox "Calendrier annuel " & annee & " genere : " & (r - 8) & _
           " interventions planifiees.", vbInformation, "Calendrier annuel"
End Sub

Private Sub MarquerSemaine(ByVal ws As Worksheet, ByVal lig As Long, _
                           ByVal annee As Long, ByVal d As Date)
    Dim wk As Long
    wk = SemaineISO(d)
    If wk > 52 Then wk = 1
    If ws.Cells(lig, 2 + wk).Value = "" Then ws.Cells(lig, 2 + wk).Value = "x"
End Sub

Public Function SemaineISO(ByVal d As Date) As Long
    SemaineISO = DatePart("ww", d, vbMonday, vbFirstFourDays)
End Function

Public Sub GenererPlanning()
    Dim ws As Worksheet
    Dim mois As Long, annee As Long, numMac As Long, jourCible As Long
    Dim i As Long, j As Long, d As Date, nbP As Long

    annee = CLng(Feuille("Parametres").Range("B6").Value)
    mois = CLng(Feuille("MP_Planning").Range("B5").Value)
    If mois < 1 Or mois > 12 Then
        MsgBox "Saisissez un numero de mois (1 a 12) en cellule B5.", _
               vbExclamation, "Planning mensuel"
        Exit Sub
    End If

    Set ws = Feuille("MP_Planning")
    Deproteger ws
    ws.Range("B6:AF40").ClearContents
    ws.Range("B6:AF40").Interior.ColorIndex = xlNone
    ws.Range("A5").Value = UCase$(Format$(DateSerial(annee, mois, 1), "mmmm")) & " " & annee

    ' En-tete des jours
    For j = 1 To 31
        d = DateSerial(annee, mois, j)
        ws.Cells(7, 1 + j).Value = j & vbCrLf & UCase$(Left$(Format$(d, "ddd"), 2))
        If Weekday(d, vbMonday) >= 6 Then
            ws.Cells(7, 1 + j).Interior.Color = RGB(220, 224, 232)
        End If
    Next j

    ' Repartition : Equip-34 a 37 -> lundi, 38-41 -> mardi, 42-45 -> mercredi,
    ' 46-49 -> jeudi, 50-55 -> vendredi (1 machine-groupe par jour ouvre)
    For i = 8 To 29
        numMac = CInt(Mid$(CStr(ws.Cells(i, 1).Value), 7))
        jourCible = (numMac - 34) \ 4 + 1
        If jourCible > 5 Then jourCible = 5
        For j = 1 To 31
            d = DateSerial(annee, mois, j)
            If Month(d) = mois And Weekday(d, vbMonday) = jourCible Then
                ws.Cells(i, 1 + j).Value = "P"
                ws.Cells(i, 1 + j).Interior.Color = RGB(198, 224, 180)
                nbP = nbP + 1
            End If
        Next j
    Next i

    Proteger ws
    MsgBox "Planning mensuel genere : " & nbP & " interventions prevues.", _
           vbInformation, "Planning mensuel"
End Sub

Public Sub EnregistrerIntervention()
    Dim ws As Worksheet, lig As Long
    Dim dInt As Variant, machine As String, interv As String
    Dim per As String, agent As String, etat As String, obs As String

    Set ws = Feuille("MP_Suivi")
    dInt = ws.Range("C5").Value
    machine = Trim$(CStr(ws.Range("C6").Value))
    interv = Trim$(CStr(ws.Range("C7").Value))
    per = UCase$(Trim$(CStr(ws.Range("C8").Value)))
    agent = Trim$(CStr(ws.Range("C9").Value))
    etat = UCase$(Trim$(CStr(ws.Range("C10").Value)))
    obs = Trim$(CStr(ws.Range("C11").Value))

    If Not IsDate(dInt) Then
        MsgBox "Saisissez une date valide en C5.", vbExclamation, "Suivi des interventions"
        Exit Sub
    End If
    If Not TexteOK(machine) Or Not TexteOK(interv) Then
        MsgBox "Machine et intervention sont obligatoires (C6, C7).", _
               vbExclamation, "Suivi des interventions"
        Exit Sub
    End If
    If etat <> "OK" And etat <> "NOK" Then
        MsgBox "L'etat doit etre OK ou NOK (C10).", vbExclamation, "Suivi des interventions"
        Exit Sub
    End If
    If Not TexteOK(agent) Then agent = UtilisateurActuel

    Deproteger ws
    lig = LigneLibre(ws, 1)
    If lig < 14 Then lig = 14
    ws.Cells(lig, 1).Value = "MP-" & Format$(lig - 13, "000")
    ws.Cells(lig, 2).Value = CDate(dInt)
    ws.Cells(lig, 3).Value = machine
    ws.Cells(lig, 4).Value = interv
    If per = "S" Or per = "M" Or per = "T" Or per = "SA" Then
        ws.Cells(lig, 5).Value = per
    Else
        ws.Cells(lig, 5).Value = "-"
    End If
    ws.Cells(lig, 6).Value = agent
    ws.Cells(lig, 7).Value = etat
    ws.Cells(lig, 8).Value = obs
    ws.Range("C5:C11").ClearContents
    Proteger ws
    Application.Calculate
    MsgBox "Intervention enregistree sous la reference " & _
           ws.Cells(lig, 1).Value & ".", vbInformation, "Suivi des interventions"
End Sub

