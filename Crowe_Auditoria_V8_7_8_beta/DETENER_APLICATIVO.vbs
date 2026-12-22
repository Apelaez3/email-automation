Option Explicit
Dim sh, fso, ruta, py, controlador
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
If MsgBox("Confirme que no hay envios, sincronizaciones ni otras operaciones en curso. Desea cerrar el aplicativo?", 36, "Circularizaciones Crowe") <> 6 Then WScript.Quit
sh.Run Chr(34) & py & Chr(34) & " " & Chr(34) & controlador & Chr(34) & " detener", 0, False
