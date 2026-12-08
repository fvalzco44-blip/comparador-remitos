param(
    [string]$Excel = "",
    [string]$Pdf = "",
    [string]$Salida = "",
    [string]$OdooTexto = "",
    [switch]$Headless
)

# ============================================================
#  Comparador de Remitos - SAE vs Odoo
#  App de escritorio (Windows PowerShell 5.1)
# ============================================================

$ErrorActionPreference = "Stop"
$script:AppDir = $PSScriptRoot
if ([string]::IsNullOrEmpty($script:AppDir)) { $script:AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path }

. (Join-Path $script:AppDir "Util.ps1")
. (Join-Path $script:AppDir "PdfText.ps1")
. (Join-Path $script:AppDir "Motor.ps1")
. (Join-Path $script:AppDir "Html.ps1")

$script:CarpetaSalidas = Join-Path $script:AppDir "salidas"

# ------------------------------------------------------------
#  Comparacion completa (la usan tanto la ventana como -Headless)
# ------------------------------------------------------------
function Invoke-Comparacion {
    param(
        [Parameter(Mandatory = $true)][string]$RutaExcel,
        [string]$RutaPdf = "",
        [string]$TextoPrevio = "",
        [bool]$Estricto = $true,
        [bool]$CompararProductos = $true,
        [scriptblock]$Progreso = $null
    )

    $ctx = $null
    try {
        if ($null -ne $Progreso) { & $Progreso "Abriendo el Excel (sobre una copia)..." 0.02 }
        $ctx = Open-ExcelCopia -Ruta $RutaExcel

        if ($null -ne $Progreso) { & $Progreso "Leyendo la hoja Base..." 0.08 }
        $filasBase = Get-BaseRows -Libro $ctx.Libro
        if ($filasBase.Count -eq 0) { throw "La hoja 'Base' no tiene establecimientos." }

        $notas = $null
        if ($TextoPrevio -ne "") {
            if ($null -ne $Progreso) { & $Progreso "Leyendo texto del PDF..." 0.15 }
            $lineas = [System.IO.File]::ReadAllLines($TextoPrevio, [System.Text.Encoding]::UTF8)
            $paginas = ConvertTo-PdfPages -Lines $lineas
            $todas = New-Object System.Collections.Generic.List[object]
            foreach ($p in $paginas) {
                $n = ConvertTo-Nota -Pagina $p
                if ($null -ne $n -and $n.Escuela -ne '') { $todas.Add($n) }
            }
            $notas = Get-NotasUnicas -Notas $todas
        }
        else {
            if ($RutaPdf -eq "") { throw "Falta indicar el PDF de Odoo." }
            $notas = Get-NotasOdoo -Ruta $RutaPdf -Progreso $Progreso
        }

        if ($notas.Count -eq 0) { throw "No se pudo leer ninguna nota del PDF." }

        $resultado = Compare-Remitos -CtxExcel $ctx -FilasBase $filasBase -NotasOdoo $notas `
            -Estricto $Estricto -CompararProductos $CompararProductos -Progreso $Progreso

        $resultado | Add-Member -NotePropertyName ArchivoExcel -NotePropertyValue $RutaExcel -Force
        $resultado | Add-Member -NotePropertyName ArchivoPdf -NotePropertyValue $RutaPdf -Force

        return $resultado
    }
    finally {
        Close-ExcelCopia $ctx
    }
}

# ------------------------------------------------------------
#  Modo sin ventana (para pruebas y automatizacion)
# ------------------------------------------------------------
function Invoke-Headless {
    param([string]$RutaExcel, [string]$RutaPdf, [string]$RutaSalida, [string]$TextoPrevio)

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $progreso = {
        param($mensaje, $pct)
        Write-Progress -Activity "Comparando remitos" -Status $mensaje -PercentComplete ([Math]::Min(100, [int]($pct * 100)))
    }

    $res = Invoke-Comparacion -RutaExcel $RutaExcel -RutaPdf $RutaPdf -TextoPrevio $TextoPrevio -Progreso $progreso
    Write-Progress -Activity "Comparando remitos" -Completed
    $sw.Stop()

    if (-not (Test-Path $script:CarpetaSalidas)) { New-Item -ItemType Directory -Force -Path $script:CarpetaSalidas | Out-Null }
    $sello = (Get-Date).ToString("yyyyMMdd_HHmm")
    if ($RutaSalida -eq "") { $RutaSalida = Join-Path $script:CarpetaSalidas "Comparacion_$sello.xlsx" }

    $txt = [System.IO.Path]::ChangeExtension($RutaSalida, ".txt")
    $html = [System.IO.Path]::ChangeExtension($RutaSalida, ".html")
    Export-InformeTexto -Resultado $res -Ruta $txt | Out-Null
    Export-InformeExcel -Resultado $res -Ruta $RutaSalida | Out-Null
    Export-InformeHtml -Resultado $res -Ruta $html -RutaExcel $RutaExcel -RutaPdf $RutaPdf | Out-Null

    Write-Host ""
    Write-Host "================ RESULTADO ================"
    Write-Host ("Establecimientos : {0}" -f $res.Establecimientos)
    Write-Host ("Con diferencias  : {0}" -f $res.ConDiferencias)
    Write-Host ("Sin diferencias  : {0}" -f $res.SinDiferencias)
    Write-Host ("Sin nota en Odoo : {0}" -f $res.SinNotaOdoo)
    Write-Host ("Solo en Odoo     : {0}" -f $res.NotasSoloOdoo)
    Write-Host ("Dietas especiales: {0}" -f $res.DietasEspeciales)
    Write-Host ("Filas del informe: {0}" -f $res.TotalFilas)
    Write-Host ("Tiempo           : {0:N1} s" -f $sw.Elapsed.TotalSeconds)
    Write-Host ("Informe Excel    : {0}" -f $RutaSalida)
    Write-Host ("Informe texto    : {0}" -f $txt)
    Write-Host ("App HTML         : {0}" -f $html)
    Write-Host ""
    Write-Host "--- primeras 25 diferencias ---"
    $res.Filas | Select-Object -First 25 | ForEach-Object {
        Write-Host ("[{0}] {1} | {2} | {3} | Excel: {4} | Odoo: {5}" -f $_.Estado, $_.Escuela, $_.Seccion, $_.Concepto, $_.Excel, $_.Odoo)
    }
    return $res
}

if ($Headless) {
    if ($Excel -eq "") { throw "Falta -Excel <ruta.xlsm>" }
    if ($Pdf -eq "" -and $OdooTexto -eq "") { throw "Falta -Pdf <ruta.pdf> o -OdooTexto <texto.txt>" }
    Invoke-Headless -RutaExcel $Excel -RutaPdf $Pdf -RutaSalida $Salida -TextoPrevio $OdooTexto | Out-Null
    exit 0
}

# ============================================================
#  INTERFAZ GRAFICA
# ============================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class VentanasWin {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:Cancelado = $false

# --- ventana principal ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "Comparador de Remitos - SAE vs Odoo"
$form.Size = New-Object System.Drawing.Size(1180, 760)
$form.MinimumSize = New-Object System.Drawing.Size(900, 600)
$form.StartPosition = "CenterScreen"
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

$fuenteTitulo = New-Object System.Drawing.Font("Segoe UI", 15, [System.Drawing.FontStyle]::Bold)
$fuenteChica = New-Object System.Drawing.Font("Segoe UI", 8)

# --- encabezado ---
$panelTop = New-Object System.Windows.Forms.Panel
$panelTop.Dock = "Top"
$panelTop.Height = 132
$panelTop.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
$form.Controls.Add($panelTop)

$lblTitulo = New-Object System.Windows.Forms.Label
$lblTitulo.Text = "Comparador de Remitos"
$lblTitulo.Font = $fuenteTitulo
$lblTitulo.Location = New-Object System.Drawing.Point(16, 10)
$lblTitulo.AutoSize = $true
$panelTop.Controls.Add($lblTitulo)

$lblSub = New-Object System.Windows.Forms.Label
$lblSub.Text = "Excel SAE (hojas Base e IMPRESION)  contra  el PDF de Odoo"
$lblSub.Location = New-Object System.Drawing.Point(18, 42)
$lblSub.AutoSize = $true
$lblSub.ForeColor = [System.Drawing.Color]::FromArgb(90, 95, 105)
$panelTop.Controls.Add($lblSub)

function New-Etiqueta([string]$texto, [int]$x, [int]$y) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $texto
    $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.AutoSize = $true
    return $l
}

function New-CajaTexto([int]$x, [int]$y, [int]$ancho) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($x, $y)
    $t.Width = $ancho
    $t.Height = 24
    return $t
}

function New-Boton([string]$texto, [int]$x, [int]$y, [int]$ancho, [int]$alto) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $texto
    $b.Location = New-Object System.Drawing.Point($x, $y)
    $b.Size = New-Object System.Drawing.Size($ancho, $alto)
    $b.FlatStyle = "System"
    return $b
}

$panelTop.Controls.Add((New-Etiqueta "Excel SAE:" 20 66))
$txtExcel = New-CajaTexto 100 63 760
$panelTop.Controls.Add($txtExcel)
$btnExcel = New-Boton "Elegir..." 870 61 90 26
$panelTop.Controls.Add($btnExcel)

$panelTop.Controls.Add((New-Etiqueta "PDF de Odoo:" 20 96))
$txtPdf = New-CajaTexto 100 93 700
$panelTop.Controls.Add($txtPdf)
$btnPdf = New-Boton "Archivo..." 810 91 90 26
$panelTop.Controls.Add($btnPdf)
$btnPdfCarpeta = New-Boton "Carpeta..." 906 91 90 26
$panelTop.Controls.Add($btnPdfCarpeta)

$lblAyudaPdf = New-Object System.Windows.Forms.Label
$lblAyudaPdf.Text = "(un .pdf o una carpeta con PDFs)"
$lblAyudaPdf.Location = New-Object System.Drawing.Point(1002, 96)
$lblAyudaPdf.AutoSize = $true
$lblAyudaPdf.Font = $fuenteChica
$lblAyudaPdf.ForeColor = [System.Drawing.Color]::Gray
$panelTop.Controls.Add($lblAyudaPdf)

$chkEstricto = New-Object System.Windows.Forms.CheckBox
$chkEstricto.Text = "Reportar toda diferencia de texto"
$chkEstricto.Checked = $true
$chkEstricto.Location = New-Object System.Drawing.Point(20, 62)
$chkEstricto.AutoSize = $true
$chkEstricto.Visible = $false

$chkProductos = New-Object System.Windows.Forms.CheckBox
$chkProductos.Text = "Comparar descripcion, unidad y cantidad"
$chkProductos.Checked = $true
$chkProductos.Location = New-Object System.Drawing.Point(20, 62)
$chkProductos.AutoSize = $true
$chkProductos.Visible = $false

# --- barra de acciones ---
$panelAcciones = New-Object System.Windows.Forms.Panel
$panelAcciones.Dock = "Top"
$panelAcciones.Height = 52
$form.Controls.Add($panelAcciones)

$btnComparar = New-Boton "Comparar" 16 10 130 32
$btnComparar.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btnComparar.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 212)
$btnComparar.ForeColor = [System.Drawing.Color]::White
$btnComparar.FlatStyle = "Flat"
$panelAcciones.Controls.Add($btnComparar)

$btnCancelar = New-Boton "Cancelar" 156 10 100 32
$btnCancelar.Enabled = $false
$panelAcciones.Controls.Add($btnCancelar)

$btnExportar = New-Boton "Exportar informe" 266 10 140 32
$btnExportar.Enabled = $false
$panelAcciones.Controls.Add($btnExportar)

$btnAbrir = New-Boton "Abrir carpeta" 416 10 120 32
$panelAcciones.Controls.Add($btnAbrir)

$btnVer = New-Boton "Ver Excel + PDF" 546 10 168 32
$btnVer.Enabled = $false
$panelAcciones.Controls.Add($btnVer)

$lblFiltro = New-Etiqueta "Mostrar:" 730 17
$panelAcciones.Controls.Add($lblFiltro)

$cboFiltro = New-Object System.Windows.Forms.ComboBox
$cboFiltro.Location = New-Object System.Drawing.Point(786, 13)
$cboFiltro.Width = 186
$cboFiltro.DropDownStyle = "DropDownList"
[void]$cboFiltro.Items.Add("Solo diferencias")
[void]$cboFiltro.Items.Add("Todo")
$cboFiltro.SelectedIndex = 0
$panelAcciones.Controls.Add($cboFiltro)

$lblEstado = New-Object System.Windows.Forms.Label
$lblEstado.Text = "Elegi el Excel y el PDF, despues toca Comparar."
$lblEstado.Location = New-Object System.Drawing.Point(986, 17)
$lblEstado.AutoSize = $true
$lblEstado.ForeColor = [System.Drawing.Color]::FromArgb(90, 95, 105)
$panelAcciones.Controls.Add($lblEstado)

# --- barra de progreso ---
$panelProgreso = New-Object System.Windows.Forms.Panel
$panelProgreso.Dock = "Top"
$panelProgreso.Height = 26
$form.Controls.Add($panelProgreso)

$barra = New-Object System.Windows.Forms.ProgressBar
$barra.Location = New-Object System.Drawing.Point(16, 4)
$barra.Width = 1000
$barra.Height = 16
$barra.Anchor = "Left,Right,Top"
$panelProgreso.Controls.Add($barra)

# --- grilla de resultados ---
$grilla = New-Object System.Windows.Forms.DataGridView
$grilla.Dock = "Fill"
$grilla.AllowUserToAddRows = $false
$grilla.AllowUserToDeleteRows = $false
$grilla.ReadOnly = $true
$grilla.RowHeadersVisible = $false
$grilla.SelectionMode = "FullRowSelect"
$grilla.AutoSizeColumnsMode = "None"
$grilla.BackgroundColor = [System.Drawing.Color]::White
$grilla.BorderStyle = "None"
$grilla.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(247, 249, 252)
$form.Controls.Add($grilla)

$columnas = @(
    @{ N = 'Codigo'; T = 'Codigo'; W = 60 },
    @{ N = 'Escuela'; T = 'Escuela'; W = 190 },
    @{ N = 'Seccion'; T = 'Seccion'; W = 110 },
    @{ N = 'Concepto'; T = 'Concepto'; W = 150 },
    @{ N = 'Excel'; T = 'Excel (SAE)'; W = 300 },
    @{ N = 'Odoo'; T = 'Odoo'; W = 300 },
    @{ N = 'Estado'; T = 'Estado'; W = 120 }
)
foreach ($col in $columnas) {
    $c = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $c.Name = $col.N
    $c.HeaderText = $col.T
    $c.Width = $col.W
    $c.ReadOnly = $true
    [void]$grilla.Columns.Add($c)
}

# --- panel inferior: resumen + registro ---
$panelAbajo = New-Object System.Windows.Forms.Panel
$panelAbajo.Dock = "Bottom"
$panelAbajo.Height = 150
$form.Controls.Add($panelAbajo)

$lblResumen = New-Object System.Windows.Forms.Label
$lblResumen.Location = New-Object System.Drawing.Point(16, 8)
$lblResumen.Size = New-Object System.Drawing.Size(940, 20)
$lblResumen.Text = "Sin resultados todavia."
$lblResumen.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$panelAbajo.Controls.Add($lblResumen)

$btnHtml = New-Boton "Abrir app HTML" 998 4 150 26
$btnHtml.Enabled = $false
$btnHtml.Anchor = "Top,Right"
$panelAbajo.Controls.Add($btnHtml)

$registro = New-Object System.Windows.Forms.TextBox
$registro.Multiline = $true
$registro.ScrollBars = "Vertical"
$registro.ReadOnly = $true
$registro.Location = New-Object System.Drawing.Point(16, 32)
$registro.Size = New-Object System.Drawing.Size(1140, 108)
$registro.Anchor = "Left,Right,Top,Bottom"
$registro.BackColor = [System.Drawing.Color]::FromArgb(250, 250, 250)
$registro.Font = New-Object System.Drawing.Font("Consolas", 8)
$panelAbajo.Controls.Add($registro)

function Escribir-Registro([string]$texto) {
    $registro.AppendText(("[" + (Get-Date).ToString("HH:mm:ss") + "] " + $texto + "`r`n"))
    $registro.SelectionStart = $registro.TextLength
    $registro.ScrollToCaret()
    [System.Windows.Forms.Application]::DoEvents()
}

function Actualizar-Estado([string]$texto, [double]$pct) {
    $lblEstado.Text = $texto
    $barra.Value = [Math]::Max(0, [Math]::Min(100, [int]($pct * 100)))
    [System.Windows.Forms.Application]::DoEvents()
}

$script:Resultado = $null
$script:RutaInforme = ""

# ------------------------------------------------------------
#  Llenado de la grilla
# ------------------------------------------------------------
function Llenar-Grilla {
    param([string]$Filtro = "Solo diferencias")

    $grilla.SuspendLayout()
    try {
        $grilla.Rows.Clear()
        if ($null -eq $script:Resultado) { return }
        $filas = @($script:Resultado.Filas | ForEach-Object { $_ })
        if ($Filtro -ne "Todo") {
            $filas = @($filas | Where-Object { $_.Estado -ne 'AVISO' })
        }
        # Se agregan una por una: AddRange falla con arrays vacios y con
        # arrays genericos segun como PowerShell los convierta.
        foreach ($item in $filas) {
            $fila = New-Object System.Windows.Forms.DataGridViewRow
            [void]$fila.Cells.Add((New-Object System.Windows.Forms.DataGridViewTextBoxCell))
            $fila.Cells[0].Value = $item.Codigo
            foreach ($v in @($item.Escuela, $item.Seccion, $item.Concepto, $item.Excel, $item.Odoo, $item.Estado)) {
                $celda = New-Object System.Windows.Forms.DataGridViewTextBoxCell
                $celda.Value = $v
                [void]$fila.Cells.Add($celda)
            }
            [void]$grilla.Rows.Add($fila)
        }
        $grilla.ClearSelection()
    }
    finally {
        $grilla.ResumeLayout()
    }
}

function Mostrar-Resumen {
    param($Res)
    $lblResumen.Text = ("Establecimientos: {0}   |   Con diferencias: {1}   |   Sin diferencias: {2}   |   Sin nota en Odoo: {3}   |   Solo en Odoo: {4}   |   Dietas especiales: {5}   |   Filas: {6}" -f `
            $Res.Establecimientos, $Res.ConDiferencias, $Res.SinDiferencias, $Res.SinNotaOdoo, $Res.NotasSoloOdoo, $Res.DietasEspeciales, $Res.TotalFilas)
    if ($Res.ConDiferencias -gt 0) { $lblResumen.ForeColor = [System.Drawing.Color]::FromArgb(176, 42, 42) }
    else { $lblResumen.ForeColor = [System.Drawing.Color]::FromArgb(20, 110, 40) }
}

# ------------------------------------------------------------
#  Abrir Excel + PDF lado a lado para un colegio
# ------------------------------------------------------------
function Get-NotaParaCodigo {
    param([int]$Codigo, [string]$Escuela)

    if ($null -eq $script:Resultado) { return $null }

    if ($Codigo -gt 0 -and $null -ne $script:Resultado.Asignadas) {
        $a = $script:Resultado.Asignadas[$Codigo]
        if ($null -ne $a) { return $a.Nota }
    }

    $clave = Get-NombreClave $Escuela
    if ($clave -ne '') {
        foreach ($n in $script:Resultado.Notas) {
            if ((Get-NombreClave $n.Escuela) -eq $clave) { return $n }
        }
    }
    return $null
}

function Ubicar-Ventana {
    param($Hwnd, [int]$X, [int]$Y, [int]$Ancho, [int]$Alto)

    if ($null -eq $Hwnd) { return }
    $h = [IntPtr]$Hwnd
    if ($h -eq [IntPtr]::Zero) { return }
    try { [void][VentanasWin]::ShowWindow($h, 9) } catch { }          # SW_RESTORE
    try { [void][VentanasWin]::SetWindowPos($h, [IntPtr]::Zero, $X, $Y, $Ancho, $Alto, 0x0040) } catch { }
}

function Abrir-PdfEnPagina {
    param([string]$Pdf, [int]$Pagina)

    $edge = ""
    if (${env:ProgramFiles(x86)}) { $edge = Join-Path ${env:ProgramFiles(x86)} "Microsoft\Edge\Application\msedge.exe" }
    if (-not (Test-Path -LiteralPath $edge)) {
        if ($env:ProgramFiles) { $edge = Join-Path $env:ProgramFiles "Microsoft\Edge\Application\msedge.exe" }
    }

    if (-not (Test-Path -LiteralPath $edge)) {
        # sin Edge: se abre con el visor predeterminado (no se puede elegir pagina)
        Start-Process -FilePath $Pdf | Out-Null
        return [IntPtr]::Zero
    }

    $uri = ([System.Uri]$Pdf).AbsoluteUri
    if ($Pagina -gt 0) { $uri += "#page=$Pagina" }

    $antes = @(Get-Process msedge -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    Start-Process -FilePath $edge -ArgumentList "--new-window `"$uri`"" | Out-Null

    $nombre = [System.IO.Path]::GetFileNameWithoutExtension($Pdf)
    $limite = (Get-Date).AddSeconds(12)
    while ((Get-Date) -lt $limite) {
        Start-Sleep -Milliseconds 300
        $ventanas = @(Get-Process msedge -ErrorAction SilentlyContinue | Where-Object {
                $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle -like "*$nombre*"
            })
        if ($ventanas.Count -eq 0) { continue }
        # se prefiere una ventana de un proceso nuevo; si Edge reutiliza el proceso
        # que ya estaba abierto, alcanza con que el titulo coincida
        $nueva = @($ventanas | Where-Object { $antes -notcontains $_.Id })
        if ($nueva.Count -gt 0) { return $nueva[0].MainWindowHandle }
        return $ventanas[0].MainWindowHandle
    }
    return [IntPtr]::Zero
}

# --- abre un HTML en un navegador moderno --------------------
# Internet Explorer (el programa predeterminado para .html en muchas
# PCs) no puede con el JavaScript de la app: abre una pagina vacia.
# Se busca Edge, Chrome o Firefox y se abre con ese.
function Abrir-Html {
    param([string]$Ruta)

    $candidatos = New-Object System.Collections.Generic.List[string]
    if (${env:ProgramFiles(x86)}) {
        $candidatos.Add((Join-Path ${env:ProgramFiles(x86)} "Microsoft\Edge\Application\msedge.exe"))
        $candidatos.Add((Join-Path ${env:ProgramFiles(x86)} "Google\Chrome\Application\chrome.exe"))
        $candidatos.Add((Join-Path ${env:ProgramFiles(x86)} "Mozilla Firefox\firefox.exe"))
    }
    if ($env:ProgramFiles) {
        $candidatos.Add((Join-Path $env:ProgramFiles "Microsoft\Edge\Application\msedge.exe"))
        $candidatos.Add((Join-Path $env:ProgramFiles "Google\Chrome\Application\chrome.exe"))
        $candidatos.Add((Join-Path $env:ProgramFiles "Mozilla Firefox\firefox.exe"))
    }
    if ($env:LOCALAPPDATA) {
        $candidatos.Add((Join-Path $env:LOCALAPPDATA "Google\Chrome\Application\chrome.exe"))
    }

    $uri = ([System.Uri]$Ruta).AbsoluteUri
    foreach ($navegador in $candidatos) {
        if (-not (Test-Path -LiteralPath $navegador)) { continue }
        if ([System.IO.Path]::GetFileName($navegador) -ieq "firefox.exe") {
            Start-Process -FilePath $navegador -ArgumentList "-new-window `"$uri`"" | Out-Null
        }
        else {
            Start-Process -FilePath $navegador -ArgumentList "--new-window `"$uri`"" | Out-Null
        }
        return
    }

    # sin navegador conocido: se usa el programa predeterminado
    Start-Process -FilePath $Ruta | Out-Null
}

function Abrir-ExcelEnColegio {
    param([string]$RutaExcel, [int]$Codigo)

    $xl = $null
    try { $xl = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch { $xl = $null }

    if ($null -eq $xl) {
        $xl = New-Object -ComObject Excel.Application
        $xl.DisplayAlerts = $false
    }
    $xl.Visible = $true

    $wb = $null
    foreach ($w in $xl.Workbooks) {
        if ($w.FullName -eq $RutaExcel) { $wb = $w; break }
    }
    if ($null -eq $wb) { $wb = $xl.Workbooks.Open($RutaExcel) }
    $script:ExcelSoloLectura = [bool]$wb.ReadOnly

    $hoja = $null
    foreach ($ws in $wb.Worksheets) { if ($ws.Name -like 'IMPRESI*') { $hoja = $ws; break } }

    if ($null -ne $hoja -and $Codigo -gt 0) {
        try {
            $hoja.Range("N11").Value2 = [double]$Codigo
            $xl.Calculate()
        }
        catch { }
        try { $hoja.Activate() } catch { }
        try { $hoja.Range("A1").Select() | Out-Null } catch { }
    }
    return $xl
}

function Abrir-Colegio {
    param([int]$Codigo, [string]$Escuela)

    if ($null -eq $script:Resultado) {
        [void][System.Windows.Forms.MessageBox]::Show("Primero hace la comparacion.", "Sin resultados", "OK", "Information")
        return
    }

    $rutaExcel = $txtExcel.Text
    $rutaPdf = $txtPdf.Text
    if ($rutaExcel -eq "" -or -not (Test-Path -LiteralPath $rutaExcel -PathType Leaf)) {
        [void][System.Windows.Forms.MessageBox]::Show("No encuentro el Excel del SAE.", "Falta el Excel", "OK", "Warning")
        return
    }

    $nota = Get-NotaParaCodigo $Codigo $Escuela
    $archivoPdf = ""
    $pagina = 0
    if ($null -ne $nota) {
        $pagina = [int]$nota.Pagina
        if ("$($nota.Archivo)" -ne "") { $archivoPdf = "$($nota.Archivo)" }
    }
    if ($archivoPdf -eq "" -and (Test-Path -LiteralPath $rutaPdf -PathType Leaf)) { $archivoPdf = $rutaPdf }

    if ($archivoPdf -eq "" -or -not (Test-Path -LiteralPath $archivoPdf)) {
        Escribir-Registro "No encontre el PDF de este colegio."
        [void][System.Windows.Forms.MessageBox]::Show("No encontre el PDF de este colegio.`r`n`r`nRevisa que la carpeta elegida tenga el PDF de Odoo.", "Sin PDF", "OK", "Warning")
        return
    }

    Escribir-Registro ("Abriendo en pantalla dividida: {0}  (PDF pagina {1})" -f $Escuela, $pagina)

    $pantalla = [System.Windows.Forms.Screen]::FromControl($form)
    if ($null -eq $pantalla) { $pantalla = [System.Windows.Forms.Screen]::PrimaryScreen }
    $area = $pantalla.WorkingArea
    $mitad = [int]($area.Width / 2)
    $resto = $area.Width - $mitad

    $xl = $null
    if ($Codigo -gt 0) {
        try {
            $xl = Abrir-ExcelEnColegio -RutaExcel $rutaExcel -Codigo $Codigo
            Start-Sleep -Milliseconds 700
            if ($null -ne $xl) { Ubicar-Ventana $xl.Hwnd $area.X $area.Y $mitad $area.Height }
            if ($script:ExcelSoloLectura) {
                Escribir-Registro "AVISO: el Excel se abrio en solo lectura; no se pudo cambiar la escuela en la hoja IMPRESION."
            }
        }
        catch {
            Escribir-Registro ("No se pudo abrir el Excel: " + $_.Exception.Message)
        }
    }
    else {
        Escribir-Registro "Esta fila no tiene remito en el Excel: se abre solo el PDF."
    }

    try {
        $hwndPdf = Abrir-PdfEnPagina -Pdf $archivoPdf -Pagina $pagina
        Start-Sleep -Milliseconds 500
        if ($null -ne $hwndPdf) { Ubicar-Ventana $hwndPdf ($area.X + $mitad) $area.Y $resto $area.Height }
    }
    catch {
        Escribir-Registro ("No se pudo abrir el PDF: " + $_.Exception.Message)
    }
}

function Ver-FilaSeleccionada {
    if ($grilla.SelectedRows.Count -eq 0) {
        [void][System.Windows.Forms.MessageBox]::Show("Selecciona una fila de la lista y volve a tocar el boton.", "Sin fila seleccionada", "OK", "Information")
        return
    }
    $fila = $grilla.SelectedRows[0]
    $cod = 0
    [void][int]::TryParse("$($fila.Cells[0].Value)", [ref]$cod)
    Abrir-Colegio -Codigo $cod -Escuela "$($fila.Cells[1].Value)"
}

# ------------------------------------------------------------
#  Eventos
# ------------------------------------------------------------
$btnExcel.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "Elegir el Excel del SAE"
        $dlg.Filter = "Planillas de Excel (*.xlsm;*.xlsx;*.xls)|*.xlsm;*.xlsx;*.xls|Todos los archivos (*.*)|*.*"
        if ($txtExcel.Text -ne "" -and (Test-Path -LiteralPath $txtExcel.Text)) {
            $dlg.InitialDirectory = Split-Path -Parent $txtExcel.Text
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtExcel.Text = $dlg.FileName
        }
    })

$btnPdf.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "Elegir el PDF de Odoo"
        $dlg.Filter = "Archivos PDF (*.pdf)|*.pdf|Todos los archivos (*.*)|*.*"
        if ($txtPdf.Text -ne "" -and (Test-Path -LiteralPath $txtPdf.Text)) {
            $ruta = $txtPdf.Text
            if (Test-Path -LiteralPath $ruta -PathType Container) { $dlg.InitialDirectory = $ruta }
            else { $dlg.InitialDirectory = Split-Path -Parent $ruta }
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtPdf.Text = $dlg.FileName
        }
    })

$btnPdfCarpeta.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Elegir la carpeta con los PDFs de Odoo"
        $dlg.ShowNewFolderButton = $false
        if ($txtPdf.Text -ne "" -and (Test-Path -LiteralPath $txtPdf.Text -PathType Container)) {
            $dlg.SelectedPath = $txtPdf.Text
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtPdf.Text = $dlg.SelectedPath
        }
    })

$btnComparar.Add_Click({
        if ($txtExcel.Text -eq "" -or -not (Test-Path -LiteralPath $txtExcel.Text)) {
            [void][System.Windows.Forms.MessageBox]::Show("Elegi el archivo Excel del SAE.", "Falta el Excel", "OK", "Warning")
            return
        }
        if ($txtPdf.Text -eq "" -or -not (Test-Path -LiteralPath $txtPdf.Text)) {
            [void][System.Windows.Forms.MessageBox]::Show("Elegi el PDF de Odoo o la carpeta con los PDFs.", "Falta el PDF", "OK", "Warning")
            return
        }

        $script:Cancelado = $false
        $script:Resultado = $null
        $script:RutaInforme = ""
        $grilla.Rows.Clear()
        $lblResumen.Text = "Comparando..."
        $lblResumen.ForeColor = [System.Drawing.Color]::FromArgb(40, 40, 40)
        $registro.Clear()
        $barra.Value = 0

        $btnComparar.Enabled = $false
        $btnExportar.Enabled = $false
        $btnCancelar.Enabled = $true
        $btnExcel.Enabled = $false
        $btnPdf.Enabled = $false
        $btnPdfCarpeta.Enabled = $false
        $cboFiltro.Enabled = $false
        $btnVer.Enabled = $false
        $btnHtml.Enabled = $false

        $reloj = [System.Diagnostics.Stopwatch]::StartNew()
        $progreso = {
            param($mensaje, $pct)
            Actualizar-Estado $mensaje $pct
            if ($script:Cancelado) { throw (New-Object System.OperationCanceledException("Cancelado por el usuario")) }
        }

        try {
            Escribir-Registro "Iniciando la comparacion..."
            $res = Invoke-Comparacion -RutaExcel $txtExcel.Text -RutaPdf $txtPdf.Text `
                -Estricto $true -CompararProductos $true -Progreso $progreso
            $script:Resultado = $res
            $reloj.Stop()

            Mostrar-Resumen $res
            Llenar-Grilla $cboFiltro.SelectedItem
            Actualizar-Estado ("Listo en {0:N0} segundos." -f $reloj.Elapsed.TotalSeconds) 1.0
            Escribir-Registro ("Listo. Establecimientos: {0}  |  Con diferencias: {1}  |  Filas: {2}  |  Tiempo: {3:N1} s" -f `
                    $res.Establecimientos, $res.ConDiferencias, $res.TotalFilas, $reloj.Elapsed.TotalSeconds)
            Escribir-Registro "Tenes una diferencia? Selecciona la fila y toca 'Ver Excel + PDF'."
            $btnExportar.Enabled = $true
            $btnVer.Enabled = $true
            $btnHtml.Enabled = $true
        }
        catch {
            $reloj.Stop()
            if ($_.Exception -is [System.OperationCanceledException] -or $script:Cancelado) {
                Escribir-Registro "Comparacion cancelada por el usuario."
                $lblResumen.Text = "Comparacion cancelada."
                $lblResumen.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120)
                Actualizar-Estado "Cancelado." 0
            }
            else {
                Escribir-Registro ("ERROR: " + $_.Exception.Message)
                [void][System.Windows.Forms.MessageBox]::Show(("No se pudo comparar:`r`n`r`n" + $_.Exception.Message), "Error", "OK", "Error")
                $lblResumen.Text = "Error."
                $lblResumen.ForeColor = [System.Drawing.Color]::FromArgb(176, 42, 42)
                Actualizar-Estado "Error." 0
            }
        }
        finally {
            $btnComparar.Enabled = $true
            $btnCancelar.Enabled = $false
            $btnExcel.Enabled = $true
            $btnPdf.Enabled = $true
            $btnPdfCarpeta.Enabled = $true
            $cboFiltro.Enabled = $true
        }
    })

$btnCancelar.Add_Click({
        $script:Cancelado = $true
        Escribir-Registro "Cancelando..."
    })

$btnExportar.Add_Click({
        if ($null -eq $script:Resultado) {
            [void][System.Windows.Forms.MessageBox]::Show("Primero hace la comparacion.", "Sin resultados", "OK", "Information")
            return
        }
        if (-not (Test-Path $script:CarpetaSalidas)) { New-Item -ItemType Directory -Force -Path $script:CarpetaSalidas | Out-Null }
        $sello = (Get-Date).ToString("yyyyMMdd_HHmm")
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = "Guardar el informe"
        $dlg.Filter = "Planilla de Excel (*.xlsx)|*.xlsx"
        $dlg.FileName = "Comparacion_$sello.xlsx"
        $dlg.InitialDirectory = $script:CarpetaSalidas
        if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

        $btnExportar.Enabled = $false
        try {
            Escribir-Registro "Exportando el informe..."
            Actualizar-Estado "Generando el informe Excel..." 0.5
            $txt = [System.IO.Path]::ChangeExtension($dlg.FileName, ".txt")
            $html = [System.IO.Path]::ChangeExtension($dlg.FileName, ".html")
            Export-InformeTexto -Resultado $script:Resultado -Ruta $txt | Out-Null
            Export-InformeExcel -Resultado $script:Resultado -Ruta $dlg.FileName | Out-Null
            Export-InformeHtml -Resultado $script:Resultado -Ruta $html `
                -RutaExcel $script:Resultado.ArchivoExcel -RutaPdf $script:Resultado.ArchivoPdf | Out-Null
            $script:RutaInforme = $dlg.FileName
            Escribir-Registro "Informe guardado: $($dlg.FileName)"
            Escribir-Registro "Resumen de texto:  $txt"
            Escribir-Registro "App HTML:          $html"
            Actualizar-Estado "Informe exportado." 1.0
            $r = [System.Windows.Forms.MessageBox]::Show("Informe guardado.`r`n`r`n¿Queres abrirlo ahora?", "Listo", "YesNo", "Information")
            if ($r -eq [System.Windows.Forms.DialogResult]::Yes) {
                Start-Process -FilePath $dlg.FileName
            }
        }
        catch {
            Escribir-Registro ("ERROR al exportar: " + $_.Exception.Message)
            [void][System.Windows.Forms.MessageBox]::Show(("No se pudo guardar el informe:`r`n`r`n" + $_.Exception.Message), "Error", "OK", "Error")
        }
        finally {
            $btnExportar.Enabled = $true
        }
    })

$btnAbrir.Add_Click({
        if (-not (Test-Path $script:CarpetaSalidas)) { New-Item -ItemType Directory -Force -Path $script:CarpetaSalidas | Out-Null }
        Start-Process explorer.exe $script:CarpetaSalidas
    })

$btnVer.Add_Click({
        Ver-FilaSeleccionada
    })

$btnHtml.Add_Click({
        if ($null -eq $script:Resultado) {
            [void][System.Windows.Forms.MessageBox]::Show("Primero hace la comparacion.", "Sin resultados", "OK", "Information")
            return
        }
        try {
            if (-not (Test-Path $script:CarpetaSalidas)) { New-Item -ItemType Directory -Force -Path $script:CarpetaSalidas | Out-Null }
            $destino = Join-Path $script:CarpetaSalidas "Remitos_SAE_vs_Odoo.html"
            Escribir-Registro "Generando la app HTML..."
            Actualizar-Estado "Generando la app HTML..." 0.7
            Export-InformeHtml -Resultado $script:Resultado -Ruta $destino `
                -RutaExcel $script:Resultado.ArchivoExcel -RutaPdf $script:Resultado.ArchivoPdf | Out-Null
            Escribir-Registro "App HTML lista: $destino"
            Actualizar-Estado "App HTML generada." 1.0
            Abrir-Html -Ruta $destino
        }
        catch {
            Escribir-Registro ("ERROR al generar la app HTML: " + $_.Exception.Message)
            [void][System.Windows.Forms.MessageBox]::Show(("No se pudo generar la app HTML:`r`n`r`n" + $_.Exception.Message), "Error", "OK", "Error")
        }
    })

$menuGrilla = New-Object System.Windows.Forms.ContextMenuStrip
$itemVer = $menuGrilla.Items.Add("Ver Excel + PDF de este colegio")
$itemVer.Add_Click({
        Ver-FilaSeleccionada
    })
$grilla.ContextMenuStrip = $menuGrilla

$cboFiltro.Add_SelectedIndexChanged({
        if ($null -ne $script:Resultado) { Llenar-Grilla $cboFiltro.SelectedItem }
    })

$grilla.Add_CellMouseDown({
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right -and $e.RowIndex -ge 0) {
            $grilla.ClearSelection()
            $grilla.Rows[$e.RowIndex].Selected = $true
        }
    })

$grilla.Add_CellDoubleClick({
        param($sender, $e)
        if ($e.RowIndex -lt 0) { return }
        $fila = $grilla.Rows[$e.RowIndex]
        $texto = @()
        foreach ($c in @(1, 2, 3, 4, 5, 6)) { $texto += "$($fila.Cells[$c].Value)" }
        try { [System.Windows.Forms.Clipboard]::SetText(($texto -join "`t")) } catch { }
    })

$form.Add_Shown({
        $txtExcel.Focus()
    })

Escribir-Registro "Elegi el Excel del SAE y el PDF de Odoo, despues toca Comparar."

[void][System.Windows.Forms.Application]::Run($form)
