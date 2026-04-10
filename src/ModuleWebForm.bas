Attribute VB_Name = "ModuleWebForm"
' ========================================
' LiveWebNQ Plugin - Navigateur Web v2.6.0
' UserForm sans bordure, topmost, silencieux
' Visible en mode edition et diaporama (F5)
' ========================================

Option Explicit

' ---- API Windows pour fenetre sans bordure et topmost ----
#If VBA7 Then
    Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
    Private Declare PtrSafe Function GetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function SetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
    Private mFormHwnd As LongPtr
#Else
    Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
    Private Declare Function GetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
    Private Declare Function SetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    Private Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As Long) As Long
    Private mFormHwnd As Long
#End If

Private Const GWL_STYLE As Long = -16
Private Const WS_CAPTION As Long = &HC00000
Private Const HWND_TOPMOST As Long = -1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_SHOWWINDOW As Long = &H40

Private mCurrentURL As String
Private mFormVisible As Boolean

' ========================================
' POINT D ENTREE
' ========================================

Sub ShowLiveWebForm()
    On Error GoTo ErrorHandler

    Call LogEvent("ShowLiveWebForm: Demarrage v2.6.0")

    If Presentations.Count = 0 Then
        MsgBox "Ouvrez d'abord une presentation.", vbExclamation, "LiveWeb"
        Exit Sub
    End If

    Dim userURL As String
    Dim defaultURL As String
    defaultURL = "https://www.google.com"
    If Len(mCurrentURL) > 0 Then defaultURL = mCurrentURL

    userURL = InputBox("Entrez l'adresse web (URL):" & vbCrLf & vbCrLf & _
              "Exemples:" & vbCrLf & _
              "  https://www.google.com" & vbCrLf & _
              "  https://fr.wikipedia.org" & vbCrLf & vbCrLf & _
              "Pour fermer: bouton Supprimer dans Complements.", _
              "LiveWeb - Naviguer", defaultURL)

    If StrPtr(userURL) = 0 Then Exit Sub
    If Len(Trim(userURL)) = 0 Then Exit Sub

    If InStr(1, LCase(userURL), "http://") = 0 And _
       InStr(1, LCase(userURL), "https://") = 0 Then
        userURL = "https://" & userURL
    End If

    If InStr(userURL, ".") = 0 Then
        MsgBox "URL invalide.", vbExclamation, "LiveWeb"
        Exit Sub
    End If

    mCurrentURL = userURL
    Call OpenBrowser(userURL)

    Exit Sub
ErrorHandler:
    Call LogEvent("ERREUR ShowLiveWebForm: " & Err.Number & " - " & Err.Description)
    MsgBox "Erreur: " & Err.Description, vbCritical, "LiveWeb"
End Sub

' ========================================
' OUVRIR LE NAVIGATEUR
' ========================================

Private Sub OpenBrowser(ByVal URL As String)
    On Error GoTo ErrorHandler

    ' Fermer l ancien
    If mFormVisible Then
        On Error Resume Next
        Unload frmLiveWeb
        mFormVisible = False
        On Error GoTo ErrorHandler
    End If

    Call LogEvent("OpenBrowser: " & URL)
    Call EnsureBrowserEmulation

    ' Caption unique temporaire pour FindWindow
    Dim tempID As String
    tempID = "LiveWebNQ_" & Format(Timer, "0.00")

    frmLiveWeb.Caption = tempID
    frmLiveWeb.StartUpPosition = 1
    frmLiveWeb.Show vbModeless
    mFormVisible = True

    ' Trouver le handle Windows
    mFormHwnd = FindWindowA("ThunderDFrame", tempID)

    If mFormHwnd <> 0 Then
        ' Supprimer la barre de titre
        Dim style As Long
        style = GetWindowLongA(mFormHwnd, GWL_STYLE)
        style = style And Not WS_CAPTION
        SetWindowLongA mFormHwnd, GWL_STYLE, style
        DrawMenuBar mFormHwnd

        ' Topmost : visible au-dessus du diaporama
        SetWindowPos mFormHwnd, HWND_TOPMOST, 0, 0, 0, 0, _
            SWP_NOMOVE Or SWP_NOSIZE Or SWP_SHOWWINDOW

        Call LogEvent("Fenetre sans bordure + topmost OK")
    End If

    frmLiveWeb.Caption = ""
    frmLiveWeb.NavigateTo URL

    Call LogEvent("Navigateur ouvert: " & URL)
    Exit Sub

ErrorHandler:
    Call LogEvent("ERREUR OpenBrowser: " & Err.Number & " - " & Err.Description)

    ' Fallback: Edge mode application
    Call LogEvent("Fallback: lancement Edge")
    On Error Resume Next
    Shell "msedge.exe --app=""" & URL & """", vbNormalFocus
    If Err.Number <> 0 Then
        Shell "cmd /c start """" """ & URL & """", vbHide
    End If
    On Error GoTo 0
End Sub

' ========================================
' FORCER IE11 POUR LE WEBBROWSER
' ========================================

Private Sub EnsureBrowserEmulation()
    On Error Resume Next
    Dim ws As Object
    Set ws = CreateObject("WScript.Shell")
    ws.RegWrite "HKCU\SOFTWARE\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION\POWERPNT.EXE", 11001, "REG_DWORD"
    Set ws = Nothing
    On Error GoTo 0
End Sub

' ========================================
' NAVIGATION
' ========================================

Sub NavigateCurrentWeb()
    On Error GoTo ErrorHandler

    If Not mFormVisible Then
        Call ShowLiveWebForm
        Exit Sub
    End If

    Dim currentURL As String
    currentURL = mCurrentURL
    If Len(currentURL) = 0 Then currentURL = "https://"

    Dim newURL As String
    newURL = InputBox("Nouvelle URL:", "LiveWeb - Naviguer", currentURL)

    If StrPtr(newURL) = 0 Then Exit Sub
    If Len(Trim(newURL)) = 0 Then Exit Sub

    If InStr(1, LCase(newURL), "http://") = 0 And _
       InStr(1, LCase(newURL), "https://") = 0 Then
        newURL = "https://" & newURL
    End If

    mCurrentURL = newURL
    frmLiveWeb.NavigateTo newURL
    Call LogEvent("Navigation vers: " & newURL)

    Exit Sub
ErrorHandler:
    MsgBox "Erreur: " & Err.Description, vbCritical, "LiveWeb"
End Sub

' ========================================
' ACTUALISER
' ========================================

Sub RefreshCurrentWeb()
    On Error GoTo ErrorHandler

    If mFormVisible Then
        frmLiveWeb.RefreshPage
        Call LogEvent("Page actualisee")
    End If

    Exit Sub
ErrorHandler:
    MsgBox "Erreur: " & Err.Description, vbCritical, "LiveWeb"
End Sub

' ========================================
' FERMER
' ========================================

Sub RemoveWebFromSlide()
    Call CloseWebBrowser
End Sub

Sub CloseWebBrowser()
    On Error Resume Next
    If mFormVisible Then
        Unload frmLiveWeb
        mFormVisible = False
        Call LogEvent("Navigateur ferme")
    End If
    On Error GoTo 0
End Sub

