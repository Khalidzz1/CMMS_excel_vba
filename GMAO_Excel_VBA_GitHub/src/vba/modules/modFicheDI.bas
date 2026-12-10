Attribute VB_Name = "modFicheDI"
Option Explicit

' =========================================================================
'  modFicheDI : fiche d'intervention PDF d'une demande d'intervention (DI)
'
'  GenererFicheDI :
'    - demande le numero de la DI (ex : DI-002) si non fourni ;
'    - construit une fiche d'une page : numero, date, machine, declarant,
'      description, priorite, statut, intervenant, date de cloture,
'      temps passe et cout des pieces ;
'    - ajoute la liste des pieces sorties du stock (feuille Mouvements)
'      dont le commentaire cite ce numero de DI ;
'    - ajoute deux cases de signature (intervenant / responsable) et la
'      ligne "Edite le ... par ..." ;
'    - exporte en PDF dans le sous-dossier PDF_DI a cote du classeur
'      (ou dans Documents si le classeur n'est pas enregistre ou se trouve
'      sur SharePoint / OneDrive) ;
'    - supprime la feuille temporaire. La feuille DI n'est pas modifiee.
'
'  Appelee automatiquement a la fin de modDI.EnregistrerDI, ou
'  directement (Alt+F8 > GenererFicheDI) pour une DI existante.
' =========================================================================

Private Const NOM_FEUILLE_DI As String = "DI"
Private Const NOM_FEUILLE_MVT As String = "Mouvements"
Private Const PREMIERE_LIGNE_DI As Long = 14
Private Const PREMIERE_LIGNE_MVT As Long = 7
Private Const DOSSIER_PDF As String = "PDF_DI"


Public Sub GenererFicheDI(Optional ByVal numeroDI As String = "")
    Dim wsDI As Worksheet, wsM As Worksheet, wsF As Worksheet
    Dim ligDI As Long
    Dim num As String
    Dim CheminPDF As String
    Dim feuilleCreee As Boolean

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    ' --- 1. Numero de la DI -----------------------------------------------
    numeroDI = Trim$(numeroDI)
    If Len(numeroDI) = 0 Then
        numeroDI = Trim$(CStr(InputBox( _
            "Numero de la demande d'intervention (ex : DI-002) :", _
            "Fiche d'intervention")))
        If Len(numeroDI) = 0 Then GoTo CleanUp
    End If

    Set wsDI = Feuille(NOM_FEUILLE_DI)
    Set wsM = Feuille(NOM_FEUILLE_MVT)

    ligDI = TrouverLigneDI(wsDI, numeroDI)
    If ligDI < PREMIERE_LIGNE_DI Then
        MsgBox "Demande d'intervention introuvable : " & numeroDI & ".", _
               vbExclamation, "Fiche d'intervention"
        GoTo CleanUp
    End If
    num = CStr(wsDI.Cells(ligDI, 1).Value)

    ' --- 2. Feuille temporaire + contenu de la fiche ------------------------
    Set wsF = CreeFeuilleTemporaire("Fiche_" & num)
    feuilleCreee = True
    EcrireFiche wsF, wsDI, ligDI, wsM, num

    ' --- 3. Export PDF ------------------------------------------------------
    CheminPDF = CheminPDF(num)
    wsF.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CheminPDF, _
        Quality:=xlQualityStandard, IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, OpenAfterPublish:=True

    ' --- 4. Suppression de la feuille temporaire -----------------------------
    Application.DisplayAlerts = False
    wsF.Delete
    Application.DisplayAlerts = True
    feuilleCreee = False

    MsgBox "Fiche exportee :" & vbCrLf & CheminPDF, _
           vbInformation, "Fiche d'intervention"

CleanUp:
    If feuilleCreee And Not wsF Is Nothing Then
        On Error Resume Next
        Application.DisplayAlerts = False
        wsF.Delete
        Application.DisplayAlerts = True
        On Error GoTo 0
    End If
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Erreur lors de la generation de la fiche :" & vbCrLf & _
           Err.Description, vbCritical, "Fiche d'intervention"
    Resume CleanUp
End Sub


' ---------------------------------------------------------------------------
'  Feuille temporaire
' ---------------------------------------------------------------------------

Private Function CreeFeuilleTemporaire(ByVal nom As String) As Worksheet
    Dim ws As Worksheet

    ' Supprime une eventuelle feuille residuelle du meme nom
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(nom).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set ws = ThisWorkbook.Worksheets.Add(After:=Feuille(NOM_FEUILLE_DI))
    On Error Resume Next
    ws.Name = nom
    On Error GoTo 0
    Set CreeFeuilleTemporaire = ws
End Function


' ---------------------------------------------------------------------------
'  Contenu de la fiche (mise en forme d'une page)
' ---------------------------------------------------------------------------

Private Sub EcrireFiche(ByVal wsF As Worksheet, ByVal wsDI As Worksheet, _
                        ByVal ligDI As Long, ByVal wsM As Worksheet, _
                        ByVal num As String)
    Dim r As Long, i As Long, rFin As Long
    Dim dernL As Long, nParts As Long, rPart As Long
    Dim qteTot As Double, valTot As Double
    Dim s As String

    LargeursColonnes wsF

    ' ---- Titre -------------------------------------------------------------
    Banniere wsF.Range("A1:G1"), "FICHE D'INTERVENTION", RGB(31, 56, 100), 16, False
    wsF.Rows(1).RowHeight = 30
    Banniere wsF.Range("A2:G2"), "GMAO - Generic Manufacturing Site - Primary Production Equipment", _
             RGB(48, 84, 150), 9, True
    wsF.Rows(2).RowHeight = 16
    wsF.Rows(3).RowHeight = 6

    ' ---- Informations generales ---------------------------------------------
    LigneChamp wsF, 4, "Numero DI", num, "Machine", _
               TexteVal(wsDI.Cells(ligDI, 3).Value), True
    LigneChamp wsF, 5, "Date de la demande", TexteVal(wsDI.Cells(ligDI, 2).Value), _
               "Declarant", TexteVal(wsDI.Cells(ligDI, 4).Value), False
    LigneChamp wsF, 6, "Priorite", TexteVal(wsDI.Cells(ligDI, 6).Value), _
               "Statut", TexteVal(wsDI.Cells(ligDI, 7).Value), False
    LigneChamp wsF, 7, "Intervenant", TexteVal(wsDI.Cells(ligDI, 8).Value), _
               "Date cloture", TexteVal(wsDI.Cells(ligDI, 9).Value), False
    LigneChamp wsF, 8, "Temps passe", HeuresAffiche(wsDI.Cells(ligDI, 10).Value), _
               "Cout PDR (MAD)", CoutAffiche(wsDI.Cells(ligDI, 11).Value), False

    ' Description (ligne 9, fusionnee, retour a la ligne)
    wsF.Cells(9, 1).Value = "Description de la panne"
    Etiquette wsF.Range(wsF.Cells(9, 1), wsF.Cells(9, 2))
    s = CStr(wsDI.Cells(ligDI, 5).Value)
    If Len(Trim$(s)) = 0 Then s = "-"
    With wsF.Range(wsF.Cells(9, 3), wsF.Cells(9, 7))
        .Value = s
        .Font.Name = "Calibri"
        .Font.Size = 9
        .WrapText = True
        .VerticalAlignment = xlTop
        .HorizontalAlignment = xlLeft
    End With
    CadreFin wsF.Range(wsF.Cells(9, 1), wsF.Cells(9, 7))
    wsF.Range(wsF.Cells(9, 1), wsF.Cells(9, 2)).Merge
    wsF.Range(wsF.Cells(9, 3), wsF.Cells(9, 7)).Merge
    wsF.Rows(9).RowHeight = 13 * NbLignes(s, 76) + 4
    wsF.Rows(10).RowHeight = 6

    ' ---- Pieces sorties du stock --------------------------------------------
    Banniere wsF.Range("A11:G11"), _
             "PIECES SORTIES DU STOCK (commentaire citant " & num & ")", _
             RGB(48, 84, 150), 10, False
    wsF.Rows(11).RowHeight = 18

    r = 12
    wsF.Cells(r, 1).Value = "Date"
    wsF.Cells(r, 2).Value = "Reference"
    wsF.Cells(r, 3).Value = "Designation"
    wsF.Cells(r, 4).Value = "Qte"
    wsF.Cells(r, 5).Value = "Valeur (MAD)"
    wsF.Cells(r, 6).Value = "Commentaire"
    EnteteTableau wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, 7))
    wsF.Range(wsF.Cells(r, 6), wsF.Cells(r, 7)).Merge
    wsF.Rows(r).RowHeight = 16

    dernL = wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row
    nParts = 0
    qteTot = 0
    valTot = 0
    For i = PREMIERE_LIGNE_MVT To dernL
        If UCase$(CStr(wsM.Cells(i, 3).Value)) = "SORTIE" Then
            If CommentaireCiteDI(CStr(wsM.Cells(i, 11).Value), num) Then
                nParts = nParts + 1
                rPart = r + nParts
                wsF.Cells(rPart, 1).Value = TexteVal(wsM.Cells(i, 1).Value)
                wsF.Cells(rPart, 2).Value = CStr(wsM.Cells(i, 4).Value)
                wsF.Cells(rPart, 3).Value = CStr(wsM.Cells(i, 5).Value)
                wsF.Cells(rPart, 4).Value = CDbl(wsM.Cells(i, 6).Value)
                wsF.Cells(rPart, 4).NumberFormat = "0"
                wsF.Cells(rPart, 5).Value = CDbl(wsM.Cells(i, 8).Value)
                wsF.Cells(rPart, 5).NumberFormat = "#,##0"
                s = CStr(wsM.Cells(i, 11).Value)
                wsF.Cells(rPart, 6).Value = s
                wsF.Range(wsF.Cells(rPart, 6), wsF.Cells(rPart, 7)).Merge
                wsF.Cells(rPart, 6).Font.Name = "Calibri"
                wsF.Cells(rPart, 6).Font.Size = 9
                wsF.Cells(rPart, 6).WrapText = True
                wsF.Cells(rPart, 6).VerticalAlignment = xlTop
                wsF.Rows(rPart).RowHeight = 13 * NbLignes(s, 28) + 4
                qteTot = qteTot + CDbl(wsM.Cells(i, 6).Value)
                valTot = valTot + CDbl(wsM.Cells(i, 8).Value)
            End If
        End If
    Next i
    CadreFin wsF.Range(wsF.Cells(r, 1), wsF.Cells(r + nParts, 7))
    wsF.Range(wsF.Cells(r, 1), wsF.Cells(r + nParts, 5)).VerticalAlignment = xlCenter

    r = r + nParts + 1
    If nParts = 0 Then
        s = "Aucune sortie de stock cite " & num & " dans son commentaire."
    Else
        s = nParts & " sortie(s) - Quantite totale : " & Format$(qteTot, "0") & _
            " pcs - Valeur totale : " & Format$(valTot, "#,##0") & " MAD"
    End If
    wsF.Cells(r, 1).Value = s
    With wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, 7))
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = (nParts > 0)
        .Font.Italic = (nParts = 0)
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With
    wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, 7)).Merge
    wsF.Rows(r).RowHeight = 16
    r = r + 1

    wsF.Rows(r).RowHeight = 8
    r = r + 1

    ' ---- Cases de signature --------------------------------------------------
    rFin = r + 3
    wsF.Cells(r, 1).Value = "Signature intervenant"
    wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, 3)).Merge
    wsF.Cells(r, 5).Value = "Signature responsable"
    wsF.Range(wsF.Cells(r, 5), wsF.Cells(r, 7)).Merge
    With wsF.Range(wsF.Cells(r, 1), wsF.Cells(rFin, 3))
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlTop
    End With
    With wsF.Range(wsF.Cells(r, 5), wsF.Cells(rFin, 7))
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlTop
    End With
    wsF.Range(wsF.Cells(r, 1), wsF.Cells(rFin, 3)).BorderAround _
        LineStyle:=xlContinuous, Weight:=xlMedium, Color:=RGB(89, 89, 89)
    wsF.Range(wsF.Cells(r, 5), wsF.Cells(rFin, 7)).BorderAround _
        LineStyle:=xlContinuous, Weight:=xlMedium, Color:=RGB(89, 89, 89)
    wsF.Rows(r).RowHeight = 16
    For i = r + 1 To rFin
        wsF.Rows(i).RowHeight = 16
    Next i

    r = rFin + 1
    wsF.Rows(r).RowHeight = 6
    r = r + 1

    ' ---- Ligne "Edite le ... par ..." ---------------------------------------
    wsF.Cells(r, 1).Value = "Edite le " & Format$(Date, "dd/mm/yyyy") & _
        " a " & Format$(Time, "hh:mm") & " par " & NomEditeur()
    With wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, 7))
        .Font.Name = "Calibri"
        .Font.Size = 8
        .Font.Italic = True
        .Font.Color = RGB(89, 89, 89)
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With
    wsF.Range(wsF.Cells(r, 1), wsF.Cells(r, 7)).Merge
    wsF.Rows(r).RowHeight = 14

    ' ---- Mise en page : une page A4 portrait ---------------------------------
    With wsF.PageSetup
        .PrintArea = "$A$1:$G$" & r
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .Orientation = xlPortrait
        .PaperSize = xlPaperA4
        .CenterHorizontally = True
        .LeftMargin = Application.CentimetersToPoints(0.8)
        .RightMargin = Application.CentimetersToPoints(0.8)
        .TopMargin = Application.CentimetersToPoints(1)
        .BottomMargin = Application.CentimetersToPoints(1)
    End With
End Sub


Private Sub LargeursColonnes(ByVal ws As Worksheet)
    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 15
    ws.Columns("C").ColumnWidth = 17
    ws.Columns("D").ColumnWidth = 13
    ws.Columns("E").ColumnWidth = 15
    ws.Columns("F").ColumnWidth = 14
    ws.Columns("G").ColumnWidth = 15
End Sub


Private Sub Banniere(ByVal rng As Range, ByVal texte As String, _
                     ByVal fond As Long, ByVal taille As Single, _
                     ByVal italique As Boolean)
    With rng
        .Value = texte
        .Merge
        .Font.Name = "Calibri"
        .Font.Size = taille
        .Font.Bold = True
        .Font.Italic = italique
        .Font.Color = vbWhite
        .Interior.Color = fond
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
End Sub


Private Sub LigneChamp(ByVal ws As Worksheet, ByVal r As Long, _
                       ByVal lib1 As String, ByVal val1 As String, _
                       ByVal lib2 As String, ByVal val2 As String, _
                       ByVal val1Gras As Boolean)
    ws.Cells(r, 1).Value = lib1
    Etiquette ws.Range(ws.Cells(r, 1), ws.Cells(r, 2))
    ws.Cells(r, 3).Value = val1
    Champ ws.Cells(r, 3)
    ws.Cells(r, 4).Value = lib2
    Etiquette ws.Cells(r, 4)
    ws.Cells(r, 5).Value = val2
    Champ ws.Range(ws.Cells(r, 5), ws.Cells(r, 7))
    If val1Gras Then ws.Cells(r, 3).Font.Bold = True
    CadreFin ws.Range(ws.Cells(r, 1), ws.Cells(r, 7))
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Merge
    ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).Merge
    ws.Rows(r).RowHeight = 16
End Sub


Private Sub Etiquette(ByVal rng As Range)
    With rng
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = True
        .Interior.Color = RGB(242, 242, 242)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
End Sub


Private Sub Champ(ByVal rng As Range)
    With rng
        .Font.Name = "Calibri"
        .Font.Size = 9
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
End Sub


Private Sub EnteteTableau(ByVal rng As Range)
    With rng
        .Font.Name = "Calibri"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(48, 84, 150)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
End Sub


Private Sub CadreFin(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(166, 166, 166)
    End With
End Sub


' ---------------------------------------------------------------------------
'  Recherche de la DI (saisie tolerante : "2", "002", "DI-2", "DI002"...)
' ---------------------------------------------------------------------------

Private Function TrouverLigneDI(ByVal ws As Worksheet, ByVal saisie As String) As Long
    Dim derL As Long, i As Long
    Dim cible As String, ncell As String, chiffres As String
    Dim c1 As String, c2 As String

    TrouverLigneDI = 0
    cible = NormaliserDI(saisie)
    If Len(cible) = 0 Then Exit Function
    chiffres = ChiffresDe(saisie)
    If Len(chiffres) > 0 Then
        c1 = "DI" & Right$("000" & chiffres, 3)
        c2 = "DI" & chiffres
    Else
        c1 = ""
        c2 = ""
    End If

    derL = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = PREMIERE_LIGNE_DI To derL
        ncell = NormaliserDI(CStr(ws.Cells(i, 1).Value))
        If Len(ncell) > 0 Then
            If ncell = cible Or (Len(c1) > 0 And (ncell = c1 Or ncell = c2)) Then
                TrouverLigneDI = i
                Exit Function
            End If
        End If
    Next i
End Function


Private Function NormaliserDI(ByVal s As String) As String
    Dim t As String
    t = UCase$(Trim$(s))
    t = Replace(t, " ", "")
    t = Replace(t, "-", "")
    t = Replace(t, ".", "")
    t = Replace(t, "_", "")
    NormaliserDI = t
End Function


Private Function ChiffresDe(ByVal s As String) As String
    Dim i As Long, c As String, r As String
    r = ""
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then r = r & c
    Next i
    ChiffresDe = r
End Function


Private Function CommentaireCiteDI(ByVal commentaire As String, _
                                   ByVal num As String) As Boolean
    Dim c As String, cible As String
    Dim p As Long, suivant As String

    CommentaireCiteDI = False
    cible = NormaliserDI(num)
    If Len(cible) = 0 Then Exit Function
    c = NormaliserDI(commentaire)
    If Len(c) = 0 Then Exit Function
    p = InStr(1, c, cible, vbBinaryCompare)
    Do While p > 0
        If p + Len(cible) > Len(c) Then
            CommentaireCiteDI = True
            Exit Function
        End If
        suivant = Mid$(c, p + Len(cible), 1)
        If suivant < "0" Or suivant > "9" Then
            CommentaireCiteDI = True
            Exit Function
        End If
        p = InStr(p + 1, c, cible, vbBinaryCompare)
    Loop
End Function


' ---------------------------------------------------------------------------
'  Export PDF : sous-dossier PDF_DI a cote du classeur (ou Documents)
' ---------------------------------------------------------------------------

Private Function CheminPDF(ByVal num As String) As String
    Dim base As String, dossier As String

    base = ThisWorkbook.Path
    If Len(base) = 0 _
       Or InStr(1, base, "http", vbTextCompare) > 0 _
       Or InStr(1, base, "sharepoint", vbTextCompare) > 0 _
       Or InStr(1, base, "onedrive", vbTextCompare) > 0 Then
        ' Classeur non enregistre, ou sur SharePoint / OneDrive : Documents
        base = Environ$("USERPROFILE")
        If Len(base) = 0 Then base = Environ$("HOME")
        If Len(base) = 0 Then base = "C:"
        If Right$(base, 1) = "\" Then base = Left$(base, Len(base) - 1)
        base = base & "\Documents"
    End If
    If Right$(base, 1) = "\" Then base = Left$(base, Len(base) - 1)

    dossier = base & "\" & DOSSIER_PDF
    If Dir(dossier, vbDirectory) = "" Then MkDir dossier
    CheminPDF = dossier & "\" & num & "_" & Format$(Now, "yyyymmdd_hhnn") & ".pdf"
End Function


Private Function NomEditeur() As String
    If Len(NomActuel) > 0 Then
        NomEditeur = NomActuel
    ElseIf Len(CStr(Application.UserName)) > 0 Then
        NomEditeur = Application.UserName
    Else
        NomEditeur = Environ$("USERNAME")
    End If
End Function


' ---------------------------------------------------------------------------
'  Mise en forme des valeurs
' ---------------------------------------------------------------------------

Private Function TexteVal(ByVal v As Variant) As String
    If IsError(v) Then
        TexteVal = "-"
    ElseIf IsEmpty(v) Or Len(CStr(v)) = 0 Then
        TexteVal = "-"
    ElseIf VarType(v) = vbDate Then
        TexteVal = Format$(CDate(v), "dd/mm/yyyy")
    Else
        TexteVal = CStr(v)
    End If
End Function


Private Function HeuresAffiche(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        HeuresAffiche = "-"
    ElseIf IsNumeric(v) Then
        HeuresAffiche = Format$(CDbl(v), "0.##") & " h"
    Else
        HeuresAffiche = CStr(v)
    End If
End Function


Private Function CoutAffiche(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        CoutAffiche = "-"
    ElseIf IsNumeric(v) Then
        CoutAffiche = Format$(CDbl(v), "#,##0") & " MAD"
    Else
        CoutAffiche = CStr(v)
    End If
End Function


Private Function NbLignes(ByVal s As String, ByVal charsParLigne As Long) As Long
    Dim n As Long
    n = (Len(s) + charsParLigne - 1) \ charsParLigne
    If n < 1 Then n = 1
    NbLignes = n
End Function
