Attribute VB_Name = "Module_RapportDI"
Option Explicit

'==============================================================================
'  RAPPORT DI AUTOMATIQUE (PDF)
'  --------------------------------------------------------------------------
'  UTILISATION :
'    - Après avoir enregistré la DI dans le registre, lancez la macro
'      "GenererRapportDI" (Alt+F8) ou le bouton qui lui est associé.
'    - Pour un déclenchement automatique, ajoutez à la fin de VOTRE macro
'      d'enregistrement de DI la ligne :   Call GenererRapportDI
'
'  CE QUE FAIT LA MACRO :
'    1. Demande le n° de la DI (ex : DI-002, DI002 ou 2).
'    2. Construit un rapport d'UNE page sur une feuille temporaire :
'         . infos de la DI : n°, date, machine, déclarant, description,
'           priorité, statut, intervenant, date de clôture, temps passé,
'           coût des pièces ;
'         . tableau des pièces sorties du stock dont le COMMENTAIRE
'           mentionne le n° de cette DI (+ total) ;
'         . deux zones de signature (Intervenant / Responsable) ;
'         . ligne "Édité le ... par ...".
'    3. Exporte le rapport en PDF :
'         . nom : DI-002_20261209_1152.pdf
'         . dossier : PDF_DI à côté du classeur ; si le classeur n'est pas
'           enregistré ou est sur SharePoint/OneDrive : Documents\PDF_DI
'    4. Supprime la feuille temporaire ; la feuille du registre des DI
'       n'est jamais modifiée.
'
'  INSTALLATION : Alt+F11 > Fichier > Importer un fichier... > ce fichier
'  puis enregistrer le classeur au format .xlsm (macros activées).
'
'  EN CAS D'ERREUR, vérifier en premier (constantes ci-dessous) :
'    - FEUILLE_DI / FEUILLE_SORTIES : noms exacts de vos feuilles ;
'    - COL_... : lettres de colonnes à forcer si la détection automatique
'      par les titres échoue (laisser "" pour la détection auto) ;
'    - LIGNE_ENTETE_DI / LIGNE_ENTETE_SORTIES : ligne des titres (défaut 1).
'==============================================================================

'========================= PARAMÈTRES À ADAPTER ===============================

Private Const FEUILLE_DI As String = "DI"           ' feuille du registre des DI
Private Const LIGNE_ENTETE_DI As Long = 1           ' ligne des titres de colonnes

Private Const FEUILLE_SORTIES As String = "Sorties" ' feuille des sorties de stock
Private Const LIGNE_ENTETE_SORTIES As Long = 1      ' ligne des titres de colonnes

' Colonnes forcées (lettres Excel) - "" = détection automatique par le titre
' Exemple : Private Const COL_DI_NUM As String = "A"
Private Const COL_DI_NUM As String = ""
Private Const COL_DI_DATE As String = ""
Private Const COL_DI_MACHINE As String = ""
Private Const COL_DI_DECLARANT As String = ""
Private Const COL_DI_DESC As String = ""
Private Const COL_DI_PRIO As String = ""
Private Const COL_DI_STATUT As String = ""
Private Const COL_DI_INTERVENANT As String = ""
Private Const COL_DI_CLOTURE As String = ""
Private Const COL_DI_TEMPS As String = ""
Private Const COL_DI_COUT As String = ""

Private Const COL_SO_DATE As String = ""
Private Const COL_SO_REF As String = ""
Private Const COL_SO_DESIGN As String = ""
Private Const COL_SO_QTE As String = ""
Private Const COL_SO_PU As String = ""
Private Const COL_SO_TOTAL As String = ""
Private Const COL_SO_COMM As String = ""

' Nombre maximum de lignes de pièces affichées (le TOTAL porte toujours
' sur toutes les sorties trouvées) :
Private Const MAX_LIGNES_PIECES As Long = 18

'==============================================================================

'----------------------------- Variables du module ----------------------------
Private m_sDI As String
Private m_sDate As String
Private m_sMachine As String
Private m_sDeclarant As String
Private m_sDesc As String
Private m_sPrio As String
Private m_sStatut As String
Private m_sIntervenant As String
Private m_sCloture As String
Private m_sTemps As String
Private m_sCout As String
Private m_cPieces As Collection
Private m_bAvecPieces As Boolean
Private m_dCoutPieces As Double

Private Const NOM_FEUILLE_TEMP As String = "Rapport_DI_Temp"

'==============================================================================
'  MACRO PRINCIPALE
'==============================================================================
Public Sub GenererRapportDI()

    Dim sDI As String
    Dim wsDI As Worksheet, wsSO As Worksheet, wsR As Worksheet
    Dim colDI As Long, colDate As Long, colMachine As Long, colDecl As Long
    Dim colDesc As Long, colPrio As Long, colStat As Long, colInter As Long
    Dim colClot As Long, colTemps As Long, colCout As Long
    Dim colSDate As Long, colSRef As Long, colSDesign As Long
    Dim colSQte As Long, colSPU As Long, colSTotal As Long, colSComm As Long
    Dim lLigneDI As Long, lDerDI As Long, lDerSO As Long, i As Long
    Dim vComm As Variant, vVal As Variant, vDt As Variant
    Dim vQte As Variant, vPU As Variant
    Dim sRef As String, sDesign As String, sCommTxt As String
    Dim dTot As Double
    Dim cPieces As Collection
    Dim dCoutPieces As Double
    Dim sDossier As String, sFichier As String, sChemin As String
    Dim bTempOk As Boolean
    Dim sMsg As String

    On Error GoTo Erreur
    Application.ScreenUpdating = False

    '--- 1) Demande du n° de DI ------------------------------------------------
    sDI = InputBox("Numéro de la demande d'intervention à éditer :" & vbCrLf & _
                   "(exemples : DI-002, DI002 ou 2)", _
                   "Rapport d'intervention (PDF)")
    If Trim$(sDI) = "" Then GoTo Fin
    sDI = NormaliserDI(sDI)
    If sDI = "" Then GoTo Fin

    '--- 2) Recherche des feuilles ---------------------------------------------
    Set wsDI = ChercherFeuille(FEUILLE_DI)
    If wsDI Is Nothing Then
        MsgBox "La feuille """ & FEUILLE_DI & """ est introuvable dans ce classeur." & _
               vbCrLf & vbCrLf & "Ouvrez l'éditeur VBA (Alt+F11) et adaptez la " & _
               "constante FEUILLE_DI en haut du module.", vbExclamation, "Rapport DI"
        GoTo Fin
    End If

    Set wsSO = ChercherFeuille(FEUILLE_SORTIES)
    If wsSO Is Nothing Then
        MsgBox "La feuille """ & FEUILLE_SORTIES & """ est introuvable : le rapport " & _
               "sera généré SANS liste des pièces." & vbCrLf & _
               "(Adaptez la constante FEUILLE_SORTIES en haut du module si besoin.)", _
               vbExclamation, "Rapport DI"
    End If

    '--- 3) Colonnes de la feuille DI -------------------------------------------
    colDI = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_NUM, _
            Array("N° DI", "N DI", "Numéro DI", "Num DI", "N° demande", _
                  "Numéro demande", "N° intervention", "Numéro intervention", "DI"))
    If colDI = 0 Then
        MsgBox "Impossible de trouver la colonne du N° de DI dans la feuille """ & _
               FEUILLE_DI & """.", vbExclamation, "Rapport DI"
        GoTo Fin
    End If

    colDate = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_DATE, _
             Array("Date", "Date demande", "Date de la demande", "Date de demande"))
    colMachine = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_MACHINE, _
               Array("Machine", "Équipement", "Equipement", "Installation", _
                     "Matériel", "Ligne"))
    colDecl = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_DECLARANT, _
            Array("Déclarant", "Declarant", "Demandeur", "Déclaré par", "Par"))
    colDesc = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_DESC, _
            Array("Description", "Descriptif", "Objet", "Panne", "Problème", _
                  "Demande", "Travaux demandés", "Nature de l'intervention", _
                  "Nature", "Détails"))
    colPrio = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_PRIO, _
            Array("Priorité", "Priorite", "Urgence", "Criticité"))
    colStat = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_STATUT, _
            Array("Statut", "État", "Etat", "Status"))
    colInter = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_INTERVENANT, _
             Array("Intervenant", "Technicien", "Réparateur", "Prestataire", "Exécutant"))
    colClot = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_CLOTURE, _
            Array("Date clôture", "Date de clôture", "Clôture", "Date fin", _
                  "Date de fin", "Date intervention"))
    colTemps = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_TEMPS, _
             Array("Temps passé", "Temps passe", "Temps", "Durée", "Heures", _
                   "Nb heures", "Temps d'intervention"))
    colCout = TrouverColonne(wsDI, LIGNE_ENTETE_DI, COL_DI_COUT, _
            Array("Coût pièces", "Coût des pièces", "Coût pièces détachées", _
                  "Montant pièces", "Coût matériel"))

    '--- 4) Recherche de la ligne de la DI --------------------------------------
    lDerDI = wsDI.Cells(wsDI.Rows.Count, colDI).End(xlUp).Row
    lLigneDI = 0
    For i = LIGNE_ENTETE_DI + 1 To lDerDI
        vVal = wsDI.Cells(i, colDI).Value
        If Not IsError(vVal) Then
            If NormaliserDI(CStr(vVal)) = sDI Then
                lLigneDI = i
                Exit For
            End If
        End If
    Next i
    If lLigneDI = 0 Then
        MsgBox "La DI """ & sDI & """ n'existe pas dans la feuille """ & FEUILLE_DI & _
               """ (colonne " & LettreColonne(wsDI, colDI) & ")." & vbCrLf & vbCrLf & _
               "Vérifiez le numéro saisi.", vbExclamation, "Rapport DI"
        GoTo Fin
    End If

    '--- 5) Lecture des champs de la DI ------------------------------------------
    m_sDI = sDI
    m_sDate = LireChamp(wsDI, lLigneDI, colDate)
    m_sMachine = LireChamp(wsDI, lLigneDI, colMachine)
    m_sDeclarant = LireChamp(wsDI, lLigneDI, colDecl)
    m_sDesc = LireChamp(wsDI, lLigneDI, colDesc)
    If m_sDesc = "-" Then m_sDesc = ""
    If Len(m_sDesc) > 400 Then m_sDesc = Left$(m_sDesc, 400) & "..."
    m_sPrio = LireChamp(wsDI, lLigneDI, colPrio)
    m_sStatut = LireChamp(wsDI, lLigneDI, colStat)
    m_sIntervenant = LireChamp(wsDI, lLigneDI, colInter)
    m_sCloture = LireChamp(wsDI, lLigneDI, colClot)
    m_sTemps = LireChamp(wsDI, lLigneDI, colTemps)

    '--- 6) Pièces sorties dont le commentaire cite cette DI ---------------------
    Set cPieces = New Collection
    dCoutPieces = 0

    If Not wsSO Is Nothing Then
        colSComm = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_COMM, _
                 Array("Commentaire", "Commentaires", "Observation", "Observations", _
                       "Remarque", "Note", "Motif"))
        If colSComm = 0 Then
            MsgBox "Impossible de trouver la colonne ""Commentaire"" dans la feuille """ & _
                   FEUILLE_SORTIES & """ : le rapport sera généré sans liste des pièces." & _
                   vbCrLf & "(Forcez la colonne avec la constante COL_SO_COMM.)", _
                   vbExclamation, "Rapport DI"
        Else
            colSDate = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_DATE, _
                     Array("Date", "Date sortie", "Date de sortie", "Date mouvement"))
            colSRef = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_REF, _
                    Array("Référence", "Reference", "Réf", "Ref", "Code", _
                          "Code article", "Réf article"))
            colSDesign = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_DESIGN, _
                       Array("Désignation", "Designation", "Pièce", "Piece", "Article", _
                             "Libellé", "Libelle", "Produit"))
            colSQte = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_QTE, _
                    Array("Qté", "Qte", "Quantité", "Quantite", "Qté sortie", _
                          "Quantité sortie"))
            colSPU = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_PU, _
                   Array("PU", "P.U.", "Prix unitaire", "Coût unitaire", "Cout unitaire"))
            colSTotal = TrouverColonne(wsSO, LIGNE_ENTETE_SORTIES, COL_SO_TOTAL, _
                      Array("Total", "Montant", "Prix total", "Coût", "Cout", _
                            "Coût total", "Montant total"))

            lDerSO = wsSO.Cells(wsSO.Rows.Count, colSComm).End(xlUp).Row
            For i = LIGNE_ENTETE_SORTIES + 1 To lDerSO
                vComm = wsSO.Cells(i, colSComm).Value
                If Not IsError(vComm) Then
                    If ContientDI(CStr(vComm), sDI) Then
                        vDt = Empty
                        If colSDate > 0 Then
                            vDt = wsSO.Cells(i, colSDate).Value
                            If IsError(vDt) Then vDt = Empty
                        End If
                        sRef = LireTxt(wsSO, i, colSRef)
                        sDesign = LireTxt(wsSO, i, colSDesign)
                        vQte = Empty
                        If colSQte > 0 Then
                            vQte = wsSO.Cells(i, colSQte).Value
                            If IsError(vQte) Then vQte = Empty
                        End If
                        vPU = Empty
                        If colSPU > 0 Then
                            vPU = wsSO.Cells(i, colSPU).Value
                            If IsError(vPU) Then vPU = Empty
                        End If
                        dTot = 0
                        If colSTotal > 0 Then
                            vVal = wsSO.Cells(i, colSTotal).Value
                            If Not IsError(vVal) Then
                                If IsNumeric(vVal) And Not IsEmpty(vVal) Then
                                    dTot = CDbl(vVal)
                                End If
                            End If
                        End If
                        If dTot = 0 And IsNumeric(vQte) And Not IsEmpty(vQte) And _
                           IsNumeric(vPU) And Not IsEmpty(vPU) Then
                            dTot = CDbl(vQte) * CDbl(vPU)
                        End If
                        sCommTxt = Trim$(CStr(vComm))
                        If Len(sCommTxt) > 80 Then sCommTxt = Left$(sCommTxt, 80) & "..."
                        cPieces.Add Array(vDt, sRef, sDesign, vQte, vPU, dTot, sCommTxt)
                        dCoutPieces = dCoutPieces + dTot
                    End If
                End If
            Next i
        End If
    End If

    Set m_cPieces = cPieces
    m_bAvecPieces = (cPieces.Count > 0)
    m_dCoutPieces = dCoutPieces

    ' Coût des pièces affiché : total calculé, sinon colonne "Coût" de la DI
    m_sCout = "-"
    If dCoutPieces > 0 Then
        m_sCout = Format$(dCoutPieces, "#,##0.00")
    ElseIf colCout > 0 Then
        vVal = wsDI.Cells(lLigneDI, colCout).Value
        If Not IsError(vVal) And Not IsEmpty(vVal) Then
            If IsNumeric(vVal) Then
                m_sCout = Format$(CDbl(vVal), "#,##0.00")
            Else
                m_sCout = Trim$(CStr(vVal))
            End If
        End If
        If m_sCout = "" Then m_sCout = "-"
    End If

    '--- 7) Construction de la feuille temporaire --------------------------------
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(NOM_FEUILLE_TEMP).Delete   ' reste d'une exécution avortée
    On Error GoTo Erreur
    Application.DisplayAlerts = True

    Set wsR = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    bTempOk = True
    On Error Resume Next
    wsR.Name = NOM_FEUILLE_TEMP
    On Error GoTo Erreur

    ConstruireRapport wsR

    '--- 8) Chemin d'export et export PDF ----------------------------------------
    sDossier = CheminDossierPDF()
    sFichier = SanitiseNom(sDI) & "_" & Format$(Now, "yyyymmdd_hhnn") & ".pdf"
    sChemin = sDossier & Application.PathSeparator & sFichier

    If Len(Dir$(sChemin)) > 0 Then
        On Error Resume Next
        Kill sChemin
        If Err.Number <> 0 Then
            On Error GoTo Erreur
            Err.Raise vbObjectError + 513, , "Le fichier """ & sFichier & _
                """ existe déjà et est verrouillé (probablement ouvert dans un " & _
                "lecteur PDF). Fermez-le puis relancez la macro."
        End If
        On Error GoTo Erreur
    End If

    wsR.ExportAsFixedFormat Type:=xlTypePDF, Filename:=sChemin, _
        Quality:=xlQualityStandard, IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, OpenAfterPublish:=False

    If Len(Dir$(sChemin)) = 0 Then
        Err.Raise vbObjectError + 514, , _
            "L'export PDF a échoué : le fichier n'a pas été créé."
    End If

    '--- 9) Nettoyage : suppression de la feuille temporaire ----------------------
    Application.DisplayAlerts = False
    wsR.Delete
    Application.DisplayAlerts = True
    bTempOk = False

    On Error Resume Next
    ThisWorkbook.Activate
    wsDI.Activate
    On Error GoTo Erreur

    '--- 10) Message final ---------------------------------------------------------
    Application.ScreenUpdating = True

    If MsgBox("Le rapport PDF a été créé :" & vbCrLf & sChemin & vbCrLf & vbCrLf & _
              "Ouvrir le PDF maintenant ?", vbYesNo + vbInformation, _
              "Rapport DI") = vbYes Then
        On Error Resume Next
        ThisWorkbook.FollowHyperlink sChemin
        If Err.Number <> 0 Then
            Err.Clear
            Shell "explorer.exe """ & sChemin & """", vbNormalFocus
        End If
        On Error GoTo Erreur
    End If
    GoTo Fin

Erreur:
    sMsg = "Erreur n° " & Err.Number & " :" & vbCrLf & Err.Description
    Resume Nettoyage

Nettoyage:
    On Error Resume Next
    Application.DisplayAlerts = False
    If bTempOk Then wsR.Delete
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox sMsg & vbCrLf & vbCrLf & _
           "Causes fréquentes :" & vbCrLf & _
           " - nom de feuille différent (constantes FEUILLE_DI / FEUILLE_SORTIES) ;" & vbCrLf & _
           " - colonne non reconnue (constantes COL_... en haut du module) ;" & vbCrLf & _
           " - le PDF de cette DI est ouvert dans un lecteur PDF (fermez-le) ;" & vbCrLf & _
           " - dossier de destination protégé." & vbCrLf & vbCrLf & _
           "Si le problème persiste, notez le texte exact de ce message.", _
           vbExclamation, "Rapport DI"

Fin:
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

'==============================================================================
'  Ouvre directement le dossier PDF_DI (Alt+F8 > OuvrirDossierPDF)
'==============================================================================
Public Sub OuvrirDossierPDF()
    Dim sDossier As String
    Dim sMsg As String
    On Error GoTo Erreur
    sDossier = CheminDossierPDF()
    Shell "explorer.exe """ & sDossier & """", vbNormalFocus
    Exit Sub
Erreur:
    sMsg = Err.Description
    Resume Nettoyage
Nettoyage:
    MsgBox "Erreur : " & sMsg, vbExclamation, "Ouvrir le dossier PDF_DI"
End Sub

'==============================================================================
'  CONSTRUCTION DE LA FEUILLE RAPPORT
'==============================================================================
Private Sub ConstruireRapport(ByVal wsR As Worksheet)

    Dim r As Long, k As Long
    Dim rDebData As Long, lNb As Long, lReste As Long
    Dim v As Variant
    Dim vTitres As Variant

    On Error Resume Next
    ThisWorkbook.Activate
    wsR.Activate
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0

    With wsR
        .Cells.Font.Name = "Calibri"
        .Cells.Font.Size = 10
        .Columns("A").ColumnWidth = 13
        .Columns("B").ColumnWidth = 18
        .Columns("C").ColumnWidth = 30
        .Columns("D").ColumnWidth = 9
        .Columns("E").ColumnWidth = 11
        .Columns("F").ColumnWidth = 12
        .Columns("G").ColumnWidth = 22

        '--- Titre ---
        .Rows(1).RowHeight = 30
        With .Range("A1:G1")
            .Merge
            .Value = "RAPPORT D'INTERVENTION  -  " & m_sDI
            .Font.Size = 14
            .Font.Bold = True
            .Font.Color = vbWhite
            .Interior.Color = RGB(47, 84, 150)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

        '--- Bloc d'informations ---
        r = 3
        PoserInfo wsR, r, "N° DI", m_sDI, "Date", m_sDate
        r = r + 1
        PoserInfo wsR, r, "Machine", m_sMachine, "Déclarant", m_sDeclarant
        r = r + 1
        PoserInfo wsR, r, "Priorité", m_sPrio, "Statut", m_sStatut
        r = r + 1
        PoserInfo wsR, r, "Intervenant", m_sIntervenant, "Date de clôture", m_sCloture
        r = r + 1

        '--- Description ---
        With .Cells(r, 1)
            .Value = "Description"
            .Font.Bold = True
            .Interior.Color = RGB(242, 242, 242)
            .VerticalAlignment = xlTop
        End With
        With .Range(.Cells(r, 2), .Cells(r, 7))
            .Merge
            .Value = m_sDesc
            .WrapText = True
            .VerticalAlignment = xlTop
            .HorizontalAlignment = xlLeft
        End With
        .Range(.Cells(r, 1), .Cells(r, 7)).BorderAround Weight:=xlThin
        .Range(.Cells(r, 1), .Cells(r, 7)).Borders(xlInsideVertical).Weight = xlThin
        If Len(m_sDesc) > 190 Then
            .Rows(r).RowHeight = 66
        ElseIf Len(m_sDesc) > 95 Then
            .Rows(r).RowHeight = 48
        Else
            .Rows(r).RowHeight = 32
        End If
        r = r + 1

        PoserInfo wsR, r, "Temps passé", m_sTemps, "Coût des pièces", m_sCout
        r = r + 1

        '--- Espace ---
        .Rows(r).RowHeight = 6
        r = r + 1

        '--- Titre de section pièces ---
        With .Range(.Cells(r, 1), .Cells(r, 7))
            .Merge
            .Value = "PIÈCES SORTIES DU STOCK (commentaire citant " & m_sDI & ")"
            .Font.Bold = True
            .Interior.Color = RGB(220, 230, 242)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With
        .Rows(r).RowHeight = 20
        r = r + 1

        '--- En-têtes du tableau ---
        vTitres = Array("Date", "Référence", "Désignation", "Qté", "PU", "Total", "Commentaire")
        For k = 0 To 6
            With .Cells(r, k + 1)
                .Value = vTitres(k)
                .Font.Bold = True
                .Font.Color = vbWhite
                .Interior.Color = RGB(47, 84, 150)
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
            End With
        Next k
        .Range(.Cells(r, 1), .Cells(r, 7)).BorderAround Weight:=xlThin
        .Rows(r).RowHeight = 18
        r = r + 1
        rDebData = r

        If m_bAvecPieces Then
            lNb = 0
            lReste = 0
            For Each v In m_cPieces
                lNb = lNb + 1
                If lNb <= MAX_LIGNES_PIECES Then
                    If IsDate(v(0)) Then
                        .Cells(r, 1).Value = CDate(v(0))
                        .Cells(r, 1).NumberFormat = "dd/mm/yyyy"
                    ElseIf Not IsEmpty(v(0)) Then
                        If CStr(v(0)) <> "" Then .Cells(r, 1).Value = CStr(v(0))
                    End If
                    If v(1) <> "" Then .Cells(r, 2).Value = CStr(v(1))
                    If v(2) <> "" Then .Cells(r, 3).Value = CStr(v(2))
                    If IsNumeric(v(3)) And Not IsEmpty(v(3)) Then
                        .Cells(r, 4).Value = CDbl(v(3))
                        .Cells(r, 4).HorizontalAlignment = xlCenter
                    ElseIf Not IsEmpty(v(3)) Then
                        If CStr(v(3)) <> "" Then .Cells(r, 4).Value = CStr(v(3))
                    End If
                    If IsNumeric(v(4)) And Not IsEmpty(v(4)) Then
                        If CDbl(v(4)) <> 0 Then
                            .Cells(r, 5).Value = CDbl(v(4))
                            .Cells(r, 5).NumberFormat = "#,##0.00"
                        End If
                    End If
                    If v(5) <> 0 Then
                        .Cells(r, 6).Value = CDbl(v(5))
                        .Cells(r, 6).NumberFormat = "#,##0.00"
                    End If
                    If v(6) <> "" Then
                        .Cells(r, 7).Value = CStr(v(6))
                        .Cells(r, 7).WrapText = True
                    End If
                    r = r + 1
                Else
                    lReste = lReste + 1
                End If
            Next v

            With .Range(.Cells(rDebData, 1), .Cells(r - 1, 7))
                .BorderAround Weight:=xlThin
                .Borders(xlInsideHorizontal).Weight = xlThin
                .Borders(xlInsideVertical).Weight = xlThin
            End With

            If lReste > 0 Then
                With .Range(.Cells(r, 1), .Cells(r, 7))
                    .Merge
                    .Value = "(+" & lReste & " autre(s) sortie(s) : voir la feuille """ & _
                             FEUILLE_SORTIES & """)"
                    .Font.Italic = True
                    .Font.Size = 9
                    .HorizontalAlignment = xlLeft
                End With
                r = r + 1
            End If

            '--- Ligne TOTAL ---
            With .Range(.Cells(r, 1), .Cells(r, 5))
                .Merge
                .Value = "TOTAL PIÈCES"
                .Font.Bold = True
                .HorizontalAlignment = xlRight
                .VerticalAlignment = xlCenter
            End With
            With .Cells(r, 6)
                If m_dCoutPieces <> 0 Then
                    .Value = m_dCoutPieces
                    .NumberFormat = "#,##0.00"
                Else
                    .Value = "-"
                End If
                .Font.Bold = True
                .HorizontalAlignment = xlRight
                .VerticalAlignment = xlCenter
            End With
            With .Range(.Cells(r, 1), .Cells(r, 7))
                .BorderAround Weight:=xlThin
                .Borders(xlEdgeTop).Weight = xlMedium
            End With
            .Rows(r).RowHeight = 18
            r = r + 1
        Else
            With .Range(.Cells(r, 1), .Cells(r, 7))
                .Merge
                .Value = "Aucune sortie de stock ne mentionne " & m_sDI & _
                         " dans son commentaire."
                .Font.Italic = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .BorderAround Weight:=xlThin
            End With
            .Rows(r).RowHeight = 20
            r = r + 1
        End If

        '--- Espace ---
        .Rows(r).RowHeight = 6
        r = r + 1

        '--- Zones de signature ---
        .Rows(r).RowHeight = 85
        With .Range(.Cells(r, 1), .Cells(r, 3))
            .Merge
            .Value = "Signature Intervenant :"
            .VerticalAlignment = xlTop
            .HorizontalAlignment = xlLeft
            .BorderAround Weight:=xlMedium
        End With
        With .Range(.Cells(r, 4), .Cells(r, 7))
            .Merge
            .Value = "Signature Responsable :"
            .VerticalAlignment = xlTop
            .HorizontalAlignment = xlLeft
            .BorderAround Weight:=xlMedium
        End With
        r = r + 1

        '--- Ligne "Édité le ... par ..." ---
        .Rows(r).RowHeight = 16
        With .Range(.Cells(r, 1), .Cells(r, 7))
            .Merge
            .Value = "Édité le " & Format$(Date, "dd/mm/yyyy") & " à " & _
                     Format$(Time, "hh:nn") & " par " & Environ$("USERNAME")
            .Font.Italic = True
            .Font.Size = 9
            .Font.Color = RGB(89, 89, 89)
            .HorizontalAlignment = xlRight
        End With

        '--- Mise en page : tenir sur UNE page ---
        Application.PrintCommunication = False
        On Error Resume Next
        With .PageSetup
            .PrintArea = "A1:G" & r
            .Orientation = xlPortrait
            .PaperSize = xlPaperA4
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
            .CenterHorizontally = True
            .LeftMargin = Application.CentimetersToPoints(0.7)
            .RightMargin = Application.CentimetersToPoints(0.7)
            .TopMargin = Application.CentimetersToPoints(1)
            .BottomMargin = Application.CentimetersToPoints(1)
            .HeaderMargin = Application.CentimetersToPoints(0.3)
            .FooterMargin = Application.CentimetersToPoints(0.3)
        End With
        On Error GoTo 0
        Application.PrintCommunication = True
    End With
End Sub

'==============================================================================
'  FONCTIONS UTILITAIRES
'==============================================================================
Private Sub PoserInfo(ByVal ws As Worksheet, ByVal r As Long, _
                      ByVal sLbl1 As String, ByVal sVal1 As String, _
                      ByVal sLbl2 As String, ByVal sVal2 As String)
    With ws
        With .Cells(r, 1)
            .Value = sLbl1
            .Font.Bold = True
            .Interior.Color = RGB(242, 242, 242)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With
        With .Range(.Cells(r, 2), .Cells(r, 3))
            .Merge
            .Value = sVal1
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .ShrinkToFit = True
        End With
        With .Range(.Cells(r, 4), .Cells(r, 5))
            .Merge
            .Value = sLbl2
            .Font.Bold = True
            .Interior.Color = RGB(242, 242, 242)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With
        With .Range(.Cells(r, 6), .Cells(r, 7))
            .Merge
            .Value = sVal2
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .ShrinkToFit = True
        End With
        .Range(.Cells(r, 1), .Cells(r, 7)).BorderAround Weight:=xlThin
        .Range(.Cells(r, 1), .Cells(r, 7)).Borders(xlInsideVertical).Weight = xlThin
        .Rows(r).RowHeight = 18
    End With
End Sub

' Normalise la saisie : "2", "di 002", "DI002" ... donnent tous "DI-002"
Private Function NormaliserDI(ByVal s As String) As String
    Dim t As String, sNum As String
    t = UCase$(Trim$(s))
    t = Replace(t, " ", "")
    t = Replace(t, "-", "")
    t = Replace(t, "_", "")
    If t = "" Then Exit Function
    If Left$(t, 2) <> "DI" Then t = "DI" & t
    sNum = Mid$(t, 3)
    If sNum <> "" And Len(sNum) <= 3 And IsNumeric(sNum) Then
        NormaliserDI = "DI-" & Format$(CLng(sNum), "000")
    Else
        NormaliserDI = t
    End If
End Function

Private Function ChercherFeuille(ByVal sNom As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If LCase$(Trim$(ws.Name)) = LCase$(Trim$(sNom)) Then
            Set ChercherFeuille = ws
            Exit Function
        End If
    Next ws
End Function

' Trouve une colonne : 1) lettre forcée ; 2) égalité exacte du titre ;
' 3) le titre contient le mot-clé. Retourne 0 si rien trouvé.
Private Function TrouverColonne(ByVal ws As Worksheet, ByVal lLigneEntete As Long, _
                                ByVal sForce As String, _
                                ByVal vCandidats As Variant) As Long
    Dim lDer As Long, c As Long, k As Long
    Dim sH As String

    TrouverColonne = 0

    If Trim$(sForce) <> "" Then
        On Error Resume Next
        TrouverColonne = ws.Columns(Trim$(sForce)).Column
        On Error GoTo 0
        Exit Function
    End If

    lDer = ws.Cells(lLigneEntete, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lDer
        sH = NettoieEntete(ws.Cells(lLigneEntete, c).Value)
        If sH <> "" Then
            For k = LBound(vCandidats) To UBound(vCandidats)
                If sH = NettoieEntete(CStr(vCandidats(k))) Then
                    TrouverColonne = c
                    Exit Function
                End If
            Next k
        End If
    Next c

    For c = 1 To lDer
        sH = NettoieEntete(ws.Cells(lLigneEntete, c).Value)
        If sH <> "" Then
            For k = LBound(vCandidats) To UBound(vCandidats)
                If Len(NettoieEntete(CStr(vCandidats(k)))) >= 3 Then
                    If InStr(1, sH, NettoieEntete(CStr(vCandidats(k)))) > 0 Then
                        TrouverColonne = c
                        Exit Function
                    End If
                End If
            Next k
        End If
    Next c
End Function

Private Function NettoieEntete(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = SansAccents(CStr(v))
    s = Replace(s, " ", "")
    s = Replace(s, "-", "")
    s = Replace(s, "'", "")
    s = Replace(s, ".", "")
    s = Replace(s, "°", "")
    s = Replace(s, "_", "")
    s = Replace(s, "(", "")
    s = Replace(s, ")", "")
    s = Replace(s, "/", "")
    NettoieEntete = UCase$(Trim$(s))
End Function

Private Function SansAccents(ByVal s As String) As String
    Dim sAvec As String, sSans As String, i As Long
    sAvec = "àáâãäåçèéêëìíîïñòóôõöùúûüýÿ" & _
            "ÀÁÂÃÄÅÇÈÉÊËÌÍÎÏÑÒÓÔÕÖÙÚÛÜÝ"
    sSans = "aaaaaaceeeeiiiinooooouuuuyy" & _
            "AAAAAACEEEEIIIINOOOOOUUUUY"
    For i = 1 To Len(sAvec)
        s = Replace(s, Mid$(sAvec, i, 1), Mid$(sSans, i, 1))
    Next i
    SansAccents = UCase$(s)
End Function

' Teste si un texte (commentaire de sortie) mentionne la DI, même avec des
' variantes d'écriture (DI-002, DI002, di 002...). Le chiffre suivant la
' référence ne doit pas être un chiffre (évite DI-002 vs DI-0020).
Private Function ContientDI(ByVal sTexte As String, ByVal sDI As String) As Boolean
    Dim sT As String, sN As String, p As Long
    ContientDI = False
    sT = SansAccents(sTexte)
    sT = Replace(sT, " ", "")
    sT = Replace(sT, "-", "")
    sT = Replace(sT, "_", "")
    sN = Replace(sDI, "-", "")          ' ex : "DI002"
    If sN = "" Then Exit Function
    p = InStr(1, sT, sN, vbBinaryCompare)
    Do While p > 0
        If p + Len(sN) - 1 >= Len(sT) Then
            ContientDI = True
            Exit Function
        ElseIf Mid$(sT, p + Len(sN), 1) < "0" Or Mid$(sT, p + Len(sN), 1) > "9" Then
            ContientDI = True
            Exit Function
        End If
        p = InStr(p + 1, sT, sN, vbBinaryCompare)
    Loop
End Function

' Lit un champ de la DI : "-" si vide, date formatée sinon texte
Private Function LireChamp(ByVal ws As Worksheet, ByVal lLigne As Long, _
                           ByVal lCol As Long) As String
    Dim v As Variant
    If lCol <= 0 Then
        LireChamp = "-"
        Exit Function
    End If
    v = ws.Cells(lLigne, lCol).Value
    If IsError(v) Or IsEmpty(v) Then
        LireChamp = "-"
    ElseIf IsDate(v) Then
        LireChamp = Format$(v, "dd/mm/yyyy")
    Else
        v = Trim$(CStr(v))
        If v = "" Then LireChamp = "-" Else LireChamp = CStr(v)
    End If
End Function

' Lit un texte brut ("" si vide) - utilisé pour les pièces
Private Function LireTxt(ByVal ws As Worksheet, ByVal lLigne As Long, _
                         ByVal lCol As Long) As String
    Dim v As Variant
    If lCol <= 0 Then Exit Function
    v = ws.Cells(lLigne, lCol).Value
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        LireTxt = Format$(v, "dd/mm/yyyy")
    Else
        LireTxt = Trim$(CStr(v))
    End If
End Function

' Dossier d'export : PDF_DI à côté du classeur, sinon Documents\PDF_DI
' (classeur non enregistré ou sur SharePoint/OneDrive)
Private Function CheminDossierPDF() As String
    Dim sBase As String, sDossier As String
    sBase = ThisWorkbook.Path
    If sBase = "" Or LCase$(Left$(sBase, 4)) = "http" Then
        sBase = Environ$("USERPROFILE") & "\Documents"
        If Len(Dir$(sBase, vbDirectory)) = 0 Then sBase = Environ$("USERPROFILE")
    End If
    sDossier = sBase & Application.PathSeparator & "PDF_DI"
    If Len(Dir$(sDossier, vbDirectory)) = 0 Then
        On Error Resume Next
        MkDir sDossier
        On Error GoTo 0
    End If
    If Len(Dir$(sDossier, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 515, , _
            "Impossible de créer le dossier d'export """ & sDossier & """."
    End If
    CheminDossierPDF = sDossier
End Function

' Retire les caractères interdits dans un nom de fichier
Private Function SanitiseNom(ByVal s As String) As String
    Dim sInterdits As String, i As Long
    sInterdits = "\/:*?""<>|"
    For i = 1 To Len(sInterdits)
        s = Replace(s, Mid$(sInterdits, i, 1), "-")
    Next i
    SanitiseNom = Trim$(s)
End Function

Private Function LettreColonne(ByVal ws As Worksheet, ByVal lCol As Long) As String
    LettreColonne = Split(ws.Cells(1, lCol).Address(RowAbsolute:=False, _
                          ColumnAbsolute:=False), "1")(0)
End Function

'==============================================================================
'  EXEMPLE DE DÉCLENCHEMENT AUTOMATIQUE :
'  dans votre macro d'enregistrement d'une DI, ajoutez à la fin :
'      Call GenererRapportDI
'==============================================================================
