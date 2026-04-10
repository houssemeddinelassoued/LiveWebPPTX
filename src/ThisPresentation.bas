Attribute VB_Name = "ThisPresentation"
' ========================================
' LiveWebNQ Plugin - Module Principal v2.6.0
' Menu et Points d'entree pour PowerPoint
' ========================================

Option Explicit

Private Const TOOLBAR_NAME As String = "LiveWeb"

' ========================================
' AUTO-EXECUTION AU DEMARRAGE
' ========================================

Sub Auto_Open()
    On Error Resume Next
    Call LogEvent("=== LiveWeb Plugin Demarrage v2.6.0 ===")
    Call CreateLiveWebMenu
    On Error GoTo 0
End Sub

Sub Auto_Close()
    On Error Resume Next
    Call RemoveLiveWebMenu
    Call CloseWebBrowser
    Call LogEvent("=== LiveWeb Plugin Arret ===")
    On Error GoTo 0
End Sub

' ========================================
' CREATION DU MENU / BARRE D'OUTILS
' Apparait dans l'onglet "Complements" du ruban
' ========================================

Sub CreateLiveWebMenu()
    On Error Resume Next
    ' Supprimer l'ancien menu s'il existe
    Application.CommandBars(TOOLBAR_NAME).Delete
    Err.Clear
    On Error GoTo ErrorHandler

    Dim cmdBar As Object
    Set cmdBar = Application.CommandBars.Add(Name:=TOOLBAR_NAME, Position:=1, Temporary:=True)

    ' Bouton 1: Inserer Page Web
    Dim btnInsert As Object
    Set btnInsert = cmdBar.Controls.Add(Type:=1)
    btnInsert.Caption = "Inserer Page Web"
    btnInsert.OnAction = "ShowLiveWebForm"
    btnInsert.Style = 3
    btnInsert.FaceId = 1016
    btnInsert.TooltipText = "Inserer une page web dans la diapositive courante"

    ' Bouton 2: Changer URL
    Dim btnNavigate As Object
    Set btnNavigate = cmdBar.Controls.Add(Type:=1)
    btnNavigate.Caption = "Changer URL"
    btnNavigate.OnAction = "NavigateCurrentWeb"
    btnNavigate.Style = 3
    btnNavigate.FaceId = 1017
    btnNavigate.TooltipText = "Naviguer vers une autre adresse web"

    ' Bouton 3: Actualiser
    Dim btnRefresh As Object
    Set btnRefresh = cmdBar.Controls.Add(Type:=1)
    btnRefresh.Caption = "Actualiser"
    btnRefresh.OnAction = "RefreshCurrentWeb"
    btnRefresh.Style = 3
    btnRefresh.FaceId = 37
    btnRefresh.TooltipText = "Actualiser la page web"

    ' Bouton 4: Supprimer
    Dim btnRemove As Object
    Set btnRemove = cmdBar.Controls.Add(Type:=1)
    btnRemove.Caption = "Supprimer Web"
    btnRemove.OnAction = "RemoveWebFromSlide"
    btnRemove.Style = 3
    btnRemove.FaceId = 1786
    btnRemove.TooltipText = "Supprimer le navigateur de la diapositive"

    ' Separateur + A propos
    Dim btnAbout As Object
    Set btnAbout = cmdBar.Controls.Add(Type:=1)
    btnAbout.Caption = "A propos"
    btnAbout.OnAction = "ShowAbout"
    btnAbout.Style = 3
    btnAbout.FaceId = 487
    btnAbout.BeginGroup = True

    cmdBar.Visible = True

    Call LogEvent("Menu LiveWeb cree avec succes (onglet Complements)")
    Exit Sub
ErrorHandler:
    Call LogEvent("ERREUR CreateLiveWebMenu: " & Err.Number & " - " & Err.Description)
End Sub

Sub RemoveLiveWebMenu()
    On Error Resume Next
    Application.CommandBars(TOOLBAR_NAME).Delete
    Call LogEvent("Menu LiveWeb supprime")
    On Error GoTo 0
End Sub

' ========================================
' POINTS D'ENTREE
' ========================================

Sub ShowWebForm()
    On Error GoTo ErrorHandler
    Call ShowLiveWebForm
    Exit Sub
ErrorHandler:
    MsgBox "Erreur: " & Err.Description, vbCritical, "LiveWeb"
End Sub

Sub ShowAbout()
    On Error Resume Next
    Dim about As String
    about = "LiveWebNQ Plugin v2.6.0" & vbCrLf & _
           "Navigateur web integre pour PowerPoint" & vbCrLf & vbCrLf & _
           "Auteur: Houssem Eddine Lassoued" & vbCrLf & _
           "Organisation: National Quantum" & vbCrLf & _
           "GitHub: https://github.com/houssemeddinelassoued" & vbCrLf & vbCrLf & _
           "Fonctionnalites:" & vbCrLf & _
           "- Navigateur web sans bordure (topmost)" & vbCrLf & _
           "- Visible en mode Diaporama (F5)" & vbCrLf & _
           "- Navigation et actualisation depuis la barre d'outilss" & vbCrLf & vbCrLf & _
           "Utilisez les boutons dans l'onglet Complements."
    MsgBox about, vbInformation, "A propos de LiveWebNQ"
    On Error GoTo 0
End Sub
