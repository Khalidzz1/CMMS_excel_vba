Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Workbook_Open()
    ' A l'ouverture : seule la feuille de connexion est visible.
    ' Tant que l'utilisateur ne s'est pas connecte, le contenu reste inaccessible.
    modMain.EtatInitial
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Retour a l'etat protege avant fermeture
    On Error Resume Next
    modMain.EtatInitial
    ThisWorkbook.Save
End Sub

