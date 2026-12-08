' ============================================================
'  Iniciar.vbs  -  Abre el Comparador de Remitos sin ventana negra
' ============================================================
Option Explicit

Dim fso, shell, carpeta, script, comando
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

carpeta = fso.GetParentFolderName(WScript.ScriptFullName)
script = fso.BuildPath(carpeta, "ComparadorRemitos.ps1")

If Not fso.FileExists(script) Then
    MsgBox "No se encuentra ComparadorRemitos.ps1 en:" & vbCrLf & carpeta, 16, "Comparador de Remitos"
    WScript.Quit 1
End If

shell.CurrentDirectory = carpeta
comando = "powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & script & """"
shell.Run comando, 0, False
