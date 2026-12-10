Attribute VB_Name = "modMain"
Option Explicit

' =========================================================================
'  modMain : connexion, navigation et declarations globales
'  GMAO - Generic Manufacturing Site - Production Area 1 - Primary Production Equipment
' =========================================================================

Public UtilisateurActuel As String     ' login saisi a la connexion
Public NomActuel As String             ' nom complet de l'utilisateur
Public RoleActuel As String            ' role : Administrateur / Responsable / Technicien

Public Sub EtatInitial()
    ' Masque toutes les feuilles sauf Connexion
    Dim noms As Variant, i As Long
    noms = Array("Accueil", "TB_Stock", "Caracteristiques", "Conso_Mensuelle", _
                 "Mouvements", "MP_Plans", "MP_Calendrier", "MP_Planning", _
                 "MP_Suivi", "DI", "Equipements", "KPI", "Utilisateurs", _
                 "Parametres", "Guide", "Data_Users", "Data_Conso")
    On Error Resume Next
    For i = LBound(noms) To UBound(noms)
        ThisWorkbook.Worksheets(CStr(noms(i))).Visible = xlSheetHidden
    Next i
    ThisWorkbook.Worksheets("Connexion").Visible = xlSheetVisible
    On Error GoTo 0
    UtilisateurActuel = "": NomActuel = "": RoleActuel = ""
End Sub

Public Sub Connexion()
    Dim wsC As Worksheet, wsU As Worksheet
    Dim lg As String, mdp As String
    Dim i As Long, derL As Long, trouve As Boolean

    Set wsC = ThisWorkbook.Worksheets("Connexion")
    Set wsU = ThisWorkbook.Worksheets("Data_Users")

    lg = Trim$(CStr(wsC.Range("F8").Value))
    mdp = CStr(wsC.Range("F9").Value)

    If lg = "" Or mdp = "" Then
        MsgBox "Veuillez saisir un nom d'utilisateur et un mot de passe.", _
               vbExclamation, "Connexion"
        Exit Sub
    End If

    derL = wsU.Cells(wsU.Rows.Count, 1).End(xlUp).Row
    trouve = False
    For i = 2 To derL
        If LCase$(CStr(wsU.Cells(i, 1).Value)) = LCase$(lg) Then
            If CStr(wsU.Cells(i, 4).Value) = modUtil.HashMDP(mdp) Then
                If UCase$(CStr(wsU.Cells(i, 6).Value)) = "NON" Then
                    MsgBox "Ce compte est desactive. Contactez l'administrateur.", _
                           vbCritical, "Connexion refusee"
                    Exit Sub
                End If
                trouve = True
                UtilisateurActuel = lg
                NomActuel = CStr(wsU.Cells(i, 2).Value)
                RoleActuel = CStr(wsU.Cells(i, 3).Value)
                Deproteger wsU
                wsU.Cells(i, 5).Value = Format$(Now, "dd/mm/yyyy hh:mm")
                Proteger wsU
                Exit For
            Else
                MsgBox "Mot de passe incorrect.", vbCritical, "Connexion refusee"
                Exit Sub
            End If
        End If
    Next i

    If Not trouve Then
        MsgBox "Utilisateur inconnu.", vbCritical, "Connexion refusee"
        Exit Sub
    End If

    ' Deverrouillage de l'application
    Dim noms As Variant, i2 As Long
    noms = Array("Accueil", "TB_Stock", "Caracteristiques", "Conso_Mensuelle", _
                 "Mouvements", "MP_Plans", "MP_Calendrier", "MP_Planning", _
                 "MP_Suivi", "DI", "Equipements", "KPI", "Utilisateurs", _
                 "Parametres", "Guide", "Data_Users", "Data_Conso")
    For i2 = LBound(noms) To UBound(noms)
        ThisWorkbook.Worksheets(CStr(noms(i2))).Visible = xlSheetVisible
    Next i2
    ThisWorkbook.Worksheets("Data_Users").Visible = xlSheetVeryHidden
    ThisWorkbook.Worksheets("Data_Conso").Visible = xlSheetVeryHidden

    Deproteger wsC
    wsC.Range("F9").Value = ""
    Proteger wsC
    ThisWorkbook.Worksheets("Accueil").Activate
    MsgBox "Bienvenue " & NomActuel & " (" & RoleActuel & ").", vbInformation, "GMAO"
    modUtil.AlerterAuDemarrage
End Sub

Public Sub Deconnexion()
    EtatInitial
    ThisWorkbook.Worksheets("Connexion").Activate
    MsgBox "Vous etes deconnecte.", vbInformation, "GMAO"
End Sub

' ------------------------- Navigation -------------------------

Public Sub Nav_Accueil()
    modUtil.OuvrirFeuille "Accueil"
End Sub

Public Sub Nav_TBStock()
    modUtil.OuvrirFeuille "TB_Stock"
End Sub

Public Sub Nav_Mouvements()
    modUtil.OuvrirFeuille "Mouvements"
End Sub

Public Sub Nav_Caracteristiques()
    modUtil.OuvrirFeuille "Caracteristiques"
End Sub

Public Sub Nav_Conso()
    modUtil.OuvrirFeuille "Conso_Mensuelle"
End Sub

Public Sub Nav_MPPlans()
    modUtil.OuvrirFeuille "MP_Plans"
End Sub

Public Sub Nav_Calendrier()
    modUtil.OuvrirFeuille "MP_Calendrier"
End Sub

Public Sub Nav_Planning()
    modUtil.OuvrirFeuille "MP_Planning"
End Sub

Public Sub Nav_Suivi()
    modUtil.OuvrirFeuille "MP_Suivi"
End Sub

Public Sub Nav_DI()
    modUtil.OuvrirFeuille "DI"
End Sub

Public Sub Nav_Equipements()
    modUtil.OuvrirFeuille "Equipements"
End Sub

Public Sub Nav_KPI()
    modUtil.OuvrirFeuille "KPI"
End Sub

Public Sub Nav_Utilisateurs()
    modUtil.OuvrirFeuille "Utilisateurs"
End Sub

Public Sub Nav_Parametres()
    modUtil.OuvrirFeuille "Parametres"
End Sub

Public Sub Nav_Guide()
    modUtil.OuvrirFeuille "Guide"
End Sub

