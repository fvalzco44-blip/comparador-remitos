' ============================================================
'  Abrir app HTML
'  Abre la app con Microsoft Edge (o Chrome / Firefox).
'  Internet Explorer no puede mostrar la app.
' ============================================================

Option Explicit

Dim fso, sh, base, html, exe, i, lista

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh  = CreateObject("Shell.Application")

base = fso.GetParentFolderName(WScript.ScriptFullName)
html = fso.BuildPath(base, "salidas\Remitos_SAE_vs_Odoo.html")

If Not fso.FileExists(html) Then
    MsgBox "Todavia no existe la app HTML." & vbCrLf & vbCrLf & _
           "Generala desde el comparador con el boton ""Abrir app HTML"".", 48, "Comparador de Remitos"
    WScript.Quit
End If

lista = Array( _
    "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe", _
    "C:\Program Files\Microsoft\Edge\Application\msedge.exe", _
    "C:\Program Files\Google\Chrome\Application\chrome.exe", _
    "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe", _
    "C:\Program Files\Mozilla Firefox\firefox.exe", _
    "C:\Program Files (x86)\Mozilla Firefox\firefox.exe" _
)

exe = ""
For i = 0 To UBound(lista)
    If exe = "" Then
        If fso.FileExists(lista(i)) Then exe = lista(i)
    End If
Next

If exe = "" Then
    ' Sin navegador conocido: se usa el programa predeterminado de Windows.
    sh.ShellExecute html, "", "", "", 1
ElseIf InStr(LCase(exe), "firefox") > 0 Then
    sh.ShellExecute exe, "-new-window """ & html & """", "", "", 1
Else
    sh.ShellExecute exe, "--new-window """ & html & """", "", "", 1
End If
