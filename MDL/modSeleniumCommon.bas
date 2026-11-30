Attribute VB_Name = "modSeleniumCommon"
Option Explicit

Public Const CHROME_BINARY_PATH As String = "C:\Program Files\Google\Chrome\Application\chrome.exe"
Public Const URL_LOGIN As String = "https://sistema.detrannet.sc.gov.br/controleacesso/login.asp"
Public Const URL_HOME As String = "https://sistema.detrannet.sc.gov.br/arearestrita/tela_principal.asp"
Public Const URL_CONSULTA_BASE As String = "https://sistema.detrannet.sc.gov.br/arearestrita/restrito/aguarde.asp?destino=consultaveiculo2.asp?placa="

Public Function CreateSeleniumVBADriver() As Object
    Set CreateSeleniumVBADriver = SeleniumVBA.New_WebDriver
End Function

Public Sub StartSeleniumVBAChrome(ByVal drv As Object)
    Dim caps As Object

    drv.StartChrome
    Set caps = drv.CreateCapabilities()
    If Len(Dir$(CHROME_BINARY_PATH)) > 0 Then
        caps.SetBrowserBinary CHROME_BINARY_PATH
    End If
    caps.AddArguments "--no-first-run", "--no-default-browser-check", _
                      "--disable-gpu", "--disable-extensions", "--lang=pt-BR"

    drv.OpenBrowser caps
End Sub

Public Sub CloseSeleniumVBADriver(ByRef drv As Object)
    On Error Resume Next

    If drv Is Nothing Then Exit Sub

    Err.Clear
    drv.CloseBrowser
    Err.Clear
    drv.Shutdown
    Err.Clear
    Set drv = Nothing

    On Error GoTo 0
End Sub

Public Function WaitForReadyStateComplete(ByVal drv As Object, Optional ByVal timeoutSeconds As Long = 30, Optional ByVal sleepIntervalMs As Long = 250) As Boolean
    On Error GoTo CLEANUP

    Dim startedAt As Single
    startedAt = Timer

    Do
        Dim state As Variant
        state = drv.ExecuteScript("return document.readyState")
        If CStr(state) = "complete" Then
            WaitForReadyStateComplete = True
            Exit Function
        End If

        If SegundosDecorridos(startedAt) > timeoutSeconds Then Exit Do

        If sleepIntervalMs > 0 Then SleepMs sleepIntervalMs
        DoEvents
    Loop

    Exit Function

CLEANUP:
    WaitForReadyStateComplete = False
End Function

Public Sub SleepMs(ByVal ms As Long)
    Dim t As Single
    t = Timer
    Do While SegundosDecorridos(t) * 1000 < ms
        DoEvents
    Loop
End Sub

Public Function TruncateForLog(ByVal value As String, Optional ByVal maxLen As Long = 120) As String
    Dim S As String
    S = Trim$(value)
    S = Replace(S, vbCr, " ")
    S = Replace(S, vbLf, " ")

    If maxLen <= 3 Then maxLen = 3

    If Len(S) > maxLen Then
        TruncateForLog = Left$(S, maxLen - 3) & "..."
    Else
        TruncateForLog = S
    End If
End Function

' Log compartilhado por todos os módulos; grava em C:\Temp\detran_log.txt
Public Sub WriteLog(ByVal message As String)
    Const LOG_FOLDER As String = "C:\Temp"
    Const LOG_FILE_NAME As String = "detran_log.txt"

    Dim fso As Object
    Dim logFile As Object
    Dim logPath As String

    On Error GoTo HANDLE_ERROR

    message = Replace(message, vbCr, " ")
    message = Replace(message, vbLf, " ")
    message = TruncateForLog(message, 500)

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then GoTo HANDLE_ERROR

    If Not fso.FolderExists(LOG_FOLDER) Then
        fso.CreateFolder LOG_FOLDER
    End If

    logPath = LOG_FOLDER & "\" & LOG_FILE_NAME
    Set logFile = fso.OpenTextFile(logPath, 8, True)
    logFile.WriteLine Format$(Now, "dd-mm-yyyy hh:nn:ss") & " - " & message
    logFile.Close

    GoTo CLEANUP

HANDLE_ERROR:
    Debug.Print "[WriteLog] Falha ao escrever log: " & Err.Number & " - " & Err.Description

CLEANUP:
    On Error Resume Next
    If Not logFile Is Nothing Then logFile.Close
    On Error GoTo 0
End Sub


' Timer reinicia em zero a cada meia-noite; estas esperas duram menos de um dia.
Public Function SegundosDecorridos(ByVal inicio As Single) As Double
    Dim agora As Double
    agora = Timer
    If agora < inicio Then agora = agora + 86400#
    SegundosDecorridos = agora - inicio
End Function
