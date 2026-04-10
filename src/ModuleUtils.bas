Attribute VB_Name = "ModuleUtils"
'================================================================================
' Module Utilitaires - LiveWebNQ Plugin
' Fonctions utilitaires et d'aide
'================================================================================

Option Explicit

'================================================================================
' Validation d'URL
'================================================================================
Public Function IsValidURL(URL As String) As Boolean
    On Error Resume Next
    
    Dim objHTTP As Object
    Dim isValid As Boolean
    
    isValid = False
    
    If Len(Trim(URL)) > 0 Then
        ' Vérification basique du format URL
        If InStr(1, LCase(URL), "http://") > 0 Or _
           InStr(1, LCase(URL), "https://") > 0 Or _
           InStr(1, URL, ".") > 0 Then
            isValid = True
        End If
    End If
    
    IsValidURL = isValid
    On Error GoTo 0
End Function

'================================================================================
' Gestion de fichiers
'================================================================================
Public Sub SaveURLToFile(URL As String, FilePath As String)
    On Error Resume Next
    
    Dim fso As Object
    Dim textFile As Object
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set textFile = fso.CreateTextFile(FilePath, True)
    
    textFile.WriteLine "URL: " & URL
    textFile.WriteLine "Date: " & Now()
    textFile.Close
    
    On Error GoTo 0
End Sub

Public Function ReadURLFromFile(FilePath As String) As String
    On Error Resume Next
    
    Dim fso As Object
    Dim textFile As Object
    Dim content As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If fso.FileExists(FilePath) Then
        Set textFile = fso.OpenTextFile(FilePath, 1)
        content = textFile.ReadAll
        textFile.Close
    End If
    
    ReadURLFromFile = content
    On Error GoTo 0
End Function

'================================================================================
' Gestion du registre
'================================================================================
Public Sub SaveSetting(SubKey As String, ValueName As String, Value As String)
    On Error Resume Next
    
    Dim objReg As Object
    Set objReg = CreateObject("WScript.Shell")
    
    Const HKEY_CURRENT_USER = &H80000001
    Dim regPath As String
    regPath = "HKEY_CURRENT_USER\Software\LiveWebNQ\" & SubKey
    
    objReg.RegWrite regPath & "\" & ValueName, Value
    
    On Error GoTo 0
End Sub

Public Function GetSetting(SubKey As String, ValueName As String, DefaultValue As String) As String
    On Error Resume Next
    
    Dim objReg As Object
    Dim regPath As String
    Dim Result As String
    
    Set objReg = CreateObject("WScript.Shell")
    regPath = "HKEY_CURRENT_USER\Software\LiveWebNQ\" & SubKey & "\" & ValueName
    
    Result = objReg.RegRead(regPath)
    
    If Err.Number <> 0 Then
        Result = DefaultValue
    End If
    
    GetSetting = Result
    On Error GoTo 0
End Function

'================================================================================
' Logging
'================================================================================
Public Sub LogEvent(EventMessage As String)
    On Error Resume Next
    
    Dim fso As Object
    Dim logFile As Object
    Dim logPath As String
    Dim logDir As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    logDir = Environ("APPDATA") & "\LiveWebNQ"
    logPath = logDir & "\log.txt"
    
    ' Creer le dossier s'il n'existe pas
    If Not fso.FolderExists(logDir) Then
        fso.CreateFolder logDir
    End If
    
    If fso.FileExists(logPath) Then
        Set logFile = fso.OpenTextFile(logPath, 8) ' 8 = ForAppending
    Else
        Set logFile = fso.CreateTextFile(logPath, True)
    End If
    
    logFile.WriteLine Format(Now(), "YYYY-MM-DD HH:MM:SS") & " - " & EventMessage
    logFile.Close
    
    On Error GoTo 0
End Sub

'================================================================================
' Version & Info
'================================================================================
Public Function GetAddInVersion() As String
    GetAddInVersion = "1.0.0"
End Function

Public Function GetAddInName() As String
    GetAddInName = "LiveWebNQ"
End Function
