Option Explicit
Dim sh, fso, ruta, py, controlador, req, i, listo
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
ruta = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = ruta
py = ruta & "\.venv\Scripts\pythonw.exe"
controlador = ruta & "\control_aplicativo.py"
If Not fso.FileExists(py) Or Not fso.FileExists(controlador) Then
    MsgBox "Faltan archivos. Ejecute INICIAR.bat primero y verifique el controlador.", 48, "Circularizaciones Crowe"
    WScript.Quit 1
End If
sh.Run Chr(34) & py & Chr(34) & " " & Chr(34) & controlador & Chr(34), 0, False

If WScript.Arguments.Count > 0 Then
    listo = False
    For i = 1 To 30
        On Error Resume Next
        Err.Clear
        Set req = CreateObject("WinHttp.WinHttpRequest.5.1")
        req.SetTimeouts 500, 500, 500, 500
        req.Open "GET", "http://127.0.0.1:5050/", False
        req.Send
        If Err.Number = 0 Then listo = True
        On Error GoTo 0
        If listo Then Exit For
        WScript.Sleep 1000
    Next
    If listo Then
        sh.Run "http://127.0.0.1:5050/", 1, False
    Else
        MsgBox "El aplicativo no responde. Consulte registro_aplicativo.log.", 48, "Circularizaciones Crowe"
    End If
End If
