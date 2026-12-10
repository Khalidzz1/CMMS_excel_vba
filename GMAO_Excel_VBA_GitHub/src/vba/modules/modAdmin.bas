Attribute VB_Name = "modAdmin"
Option Explicit

' =========================================================================
'  modAdmin : gestion des utilisateurs (reserve a l'administrateur)
' =========================================================================

Public Sub AjouterUtilisateur()
    If RoleActuel <> "Administrateur" Then
        MsgBox "Action reservee a l'administrateur.", vbCritical, "Utilisateurs"
        Exit Sub
    End If
    Dim ws As Worksheet, lig As Long
    Dim lg As String, nom As String, role As String, mdp As String
    Set ws = Feuille("Data_Users")

    lg = Trim$(CStr(Application.InputBox("Login du nouvel utilisateur :", _
        "Nouvel utilisateur", Type:=2)))
    If Not TexteOK(lg) Then Exit Sub
    If Not IsError(Application.Match(LCase$(lg), ws.Range("A:A"), 0)) And _
       Not IsError(Application.Match(lg, ws.Range("A:A"), 0)) Then
        ' presence verifiee plus bas via Match insensible a la casse
    End If
    nom = Trim$(CStr(Application.InputBox("Nom complet :", "Nouvel utilisateur", Type:=2)))
    role = CStr(Application.InputBox("Role (Administrateur / Responsable / Technicien) :", _
        "Nouvel utilisateur", Default:="Technicien", Type:=2))
    mdp = CStr(Application.InputBox("Mot de passe :", "Nouvel utilisateur", Type:=2))
    If Not TexteOK(lg) Or Not TexteOK(nom) Or Not TexteOK(mdp) Then
        MsgBox "Login, nom et mot de passe sont obligatoires.", vbExclamation, "Utilisateurs"
        Exit Sub
    End If

    Dim i As Long, derL As Long
    derL = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 2 To derL
        If LCase$(CStr(ws.Cells(i, 1).Value)) = LCase$(lg) Then
            MsgBox "Ce login existe deja.", vbCritical, "Utilisateurs"
            Exit Sub
        End If
    Next i

    Deproteger ws
    lig = derL + 1
    ws.Cells(lig, 1).Value = lg
    ws.Cells(lig, 2).Value = nom
    ws.Cells(lig, 3).Value = role
    ws.Cells(lig, 4).Value = HashMDP(mdp)
    ws.Cells(lig, 5).Value = ""
    ws.Cells(lig, 6).Value = "OUI"
    Proteger ws

    ' Mise a jour de la liste visible
    Dim wsV As Worksheet, ligV As Long
    Set wsV = Feuille("Utilisateurs")
    Deproteger wsV
    ligV = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row + 1
    wsV.Cells(ligV, 1).Value = lg
    wsV.Cells(ligV, 2).Value = nom
    wsV.Cells(ligV, 3).Value = role
    Proteger wsV
    MsgBox "Utilisateur " & lg & " cree (role : " & role & ").", _
           vbInformation, "Utilisateurs"
End Sub

Public Sub ChangerMDP()
    Dim ws As Worksheet
    Dim ancien As String, nouveau As String, i As Long, derL As Long
    Set ws = Feuille("Data_Users")
    ancien = CStr(Application.InputBox("Mot de passe actuel :", "Changer de mot de passe", Type:=2))
    nouveau = CStr(Application.InputBox("Nouveau mot de passe (min. 6 caracteres) :", _
        "Changer de mot de passe", Type:=2))
    If Len(nouveau) < 6 Then
        MsgBox "Le nouveau mot de passe doit contenir au moins 6 caracteres.", _
               vbExclamation, "Changer de mot de passe"
        Exit Sub
    End If
    derL = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 2 To derL
        If LCase$(CStr(ws.Cells(i, 1).Value)) = LCase$(UtilisateurActuel) Then
            If CStr(ws.Cells(i, 4).Value) <> HashMDP(ancien) Then
                MsgBox "Mot de passe actuel incorrect.", vbCritical, "Changer de mot de passe"
                Exit Sub
            End If
            Deproteger ws
            ws.Cells(i, 4).Value = HashMDP(nouveau)
            Proteger ws
            MsgBox "Mot de passe mis a jour.", vbInformation, "Changer de mot de passe"
            Exit Sub
        End If
    Next i
End Sub

