# ============================================================
#  Motor.ps1  -  Lectura de Excel SAE, notas de Odoo y comparacion
# ============================================================

$script:CarpetaCache = Join-Path $env:LOCALAPPDATA "ComparadorRemitos\cache"

# ------------------------------------------------------------
#  Copia del Excel y apertura segura
# ------------------------------------------------------------
function Open-ExcelCopia {
    param([Parameter(Mandatory = $true)][string]$Ruta)

    if (-not (Test-Path -LiteralPath $Ruta)) { throw "No existe el archivo Excel: $Ruta" }

    $destino = Join-Path $env:TEMP ("cmp_excel_" + [guid]::NewGuid().ToString("N") + [System.IO.Path]::GetExtension($Ruta))
    Copy-Item -LiteralPath $Ruta -Destination $destino -Force

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    $xl.ScreenUpdating = $false
    try { $xl.AutomationSecurity = 3 } catch { }
    try { $xl.AskToUpdateLinks = $false } catch { }

    $wb = $xl.Workbooks.Open($destino, 0, $false)
    try { $xl.Calculation = -4135 } catch { }   # manual
    try { $xl.CalculateFullRebuild() } catch { }
    try { $xl.Calculation = -4135 } catch { }

    return [pscustomobject]@{ App = $xl; Libro = $wb; Copia = $destino }
}

function Close-ExcelCopia {
    param($Ctx)
    if ($null -eq $Ctx) { return }
    try { $Ctx.Libro.Close($false) } catch { }
    try { $Ctx.App.Quit() } catch { }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Ctx.App) | Out-Null } catch { }
    try { [GC]::Collect(); [GC]::WaitForPendingFinalizers() } catch { }
    try { Remove-Item -LiteralPath $Ctx.Copia -Force -ErrorAction SilentlyContinue } catch { }
}

# ------------------------------------------------------------
#  Lectura de la hoja Base
# ------------------------------------------------------------
function Get-BaseRows {
    param($Libro)

    $hoja = $null
    foreach ($ws in $Libro.Worksheets) { if ($ws.Name -eq 'Base') { $hoja = $ws; break } }
    if ($null -eq $hoja) { throw "El Excel no tiene una hoja llamada 'Base'." }

    # ultima fila con algo en la columna P (ESCUELA).
    # No usar End(xlUp): si la hoja tiene un autofiltro aplicado se detiene en
    # la ultima fila visible y se perderian establecimientos. Se lee la columna
    # como matriz, que devuelve todas las celdas (visibles u ocultas).
    try { if ($hoja.FilterMode) { $hoja.ShowAllData() } } catch { }
    $ultimaFila = 1
    $limite = 20000
    $valores = $hoja.Range("P1:P$limite").Value2
    for ($i = 1; $i -le $limite; $i++) {
        if ("$($valores[$i, 1])".Trim() -ne '') { $ultimaFila = $i }
    }
    if ($ultimaFila -lt 2) { throw "La hoja 'Base' no tiene datos." }

    # encabezados
    $encabezados = @{}
    for ($c = 1; $c -le 40; $c++) {
        $txt = "$($hoja.Cells.Item(1, $c).Value2)".Trim()
        if ($txt -ne '') {
            $clave = Get-TextoNorm $txt
            if (-not $encabezados.ContainsKey($clave)) { $encabezados[$clave] = $c }
            else { $encabezados[$clave + "#2"] = $c }
        }
    }

    function BuscarCol([string[]]$Nombres, [int]$PorDefecto) {
        foreach ($n in $Nombres) {
            $k = Get-TextoNorm $n
            if ($encabezados.ContainsKey($k)) { return [int]$encabezados[$k] }
        }
        return $PorDefecto
    }

    $colCodigo = BuscarCol @('N', 'N°', 'CODIGO', 'COD') 15
    $colEscuela = BuscarCol @('ESCUELA') 16
    $colDmc = BuscarCol @('CUPOS DMC TOTALES', 'DMC TOTALES') 28
    $colComedor = BuscarCol @('CUPOS COMEDOR TOTALES') 29
    $colVianda = BuscarCol @('CUPOS VIANDAS TOTALES', 'CUPOS VIANDA TOTALES') 30
    $colListo = 31
    if ($encabezados.ContainsKey('CUPOS LISTO CONSUMO#2')) { $colListo = [int]$encabezados['CUPOS LISTO CONSUMO#2'] }
    elseif ($encabezados.ContainsKey('CUPOS LISTO CONSUMO')) { $colListo = [int]$encabezados['CUPOS LISTO CONSUMO'] }
    $colSam = BuscarCol @('CUPOS SAM LANUS TOTALES', 'CUPOS SAM LANUS', 'SAM LANUS TOTALES', 'CUPOS SAM LANUS (BASE)') 0
    $colModalidad = BuscarCol @('MODALIDAD') 32
    $colObservacion = BuscarCol @('OBSERVACION') 33

    $filas = New-Object System.Collections.Generic.List[object]
    for ($r = 2; $r -le $ultimaFila; $r++) {
        $escuela = "$($hoja.Cells.Item($r, $colEscuela).Value2)".Trim()
        if ($escuela -eq '') { continue }
        $codigoVal = $hoja.Cells.Item($r, $colCodigo).Value2
        $codigo = ConvertTo-Numero $codigoVal
        if ($null -eq $codigo) { continue }

        $filas.Add([pscustomobject]@{
                Fila        = $r
                Codigo      = [int]$codigo
                Escuela     = $escuela
                Modalidad   = "$($hoja.Cells.Item($r, $colModalidad).Value2)".Trim()
                Dmc         = $hoja.Cells.Item($r, $colDmc).Value2
                Comedor     = $hoja.Cells.Item($r, $colComedor).Value2
                Vianda      = $hoja.Cells.Item($r, $colVianda).Value2
                Listo       = $hoja.Cells.Item($r, $colListo).Value2
                Sam         = $(if ($colSam -gt 0) { $hoja.Cells.Item($r, $colSam).Value2 } else { $null })
                Observacion = "$($hoja.Cells.Item($r, $colObservacion).Value2)".Trim()
            })
    }
    return $filas
}

# ------------------------------------------------------------
#  Lectura del remito de un colegio en la hoja IMPRESION
# ------------------------------------------------------------
# Detecta el formato de la hoja IMPRESION. Hay dos layout:
#   viejo (Brown): codigo en N11, escuela B10, fecha G7/H7/I7,
#                  DMC F25, cupos F46, productos 15-21 y 30-38.
#   nuevo (Lomas): codigo en N12, escuela B11, fecha G5/H5/I5,
#                  DMC F26, cupos F41, productos 17-22 y 29-36.
function Get-LayoutImpresion {
    param($Hoja)

    if ($null -ne $script:LayoutImpresionCache -and
        $script:LayoutImpresionCache.Hoja -eq $Hoja.Name) {
        return $script:LayoutImpresionCache
    }

    # Buscar la etiqueta "CODIGO PARA IMPRESION" y tomar la celda de al lado.
    $refCodigo = ''
    for ($r = 1; $r -le 20 -and $refCodigo -eq ''; $r++) {
        for ($c = 1; $c -le 20; $c++) {
            $celda = $Hoja.Cells.Item($r, $c)
            $v = $celda.Value2
            if ($null -eq $v) { continue }
            $txt = (Remove-Diacritics (Repair-Mojibake "$v")).ToUpperInvariant() -replace '\s+', ' '
            if ($txt -match '^CODIGO PARA IMPRESI') {
                $refCodigo = $celda.Offset(0, 1).Address($false, $false)
                break
            }
        }
    }
    if ($refCodigo -eq '') {
        $v11 = "$($Hoja.Range('N11').Value2)".Trim()
        $v12 = "$($Hoja.Range('N12').Value2)".Trim()
        if ($v11 -ne '' -and $v11 -notmatch '[A-Za-z]') { $refCodigo = 'N11' }
        elseif ($v12 -ne '') { $refCodigo = 'N12' }
        else { $refCodigo = 'N11' }
    }

    $nuevo = ($refCodigo -match '^N12$')
    $layout = [pscustomobject]@{
        Hoja        = $Hoja.Name
        Nuevo       = [bool]$nuevo
        CodigoRef   = $refCodigo
        EscuelaRef  = $(if ($nuevo) { 'B11' } else { 'B10' })
        DireccionRef = $(if ($nuevo) { 'B12' } else { 'B11' })
        LocalidadRef = $(if ($nuevo) { 'F12' } else { 'F11' })
        TipoRef     = $(if ($nuevo) { 'N13' } else { 'N12' })
        DmcRef      = $(if ($nuevo) { 'F26' } else { 'F25' })
        CuposRef    = $(if ($nuevo) { 'F41' } else { 'F46' })
        DiaRef      = $(if ($nuevo) { 'G5' } else { 'G7' })
        MesRef      = $(if ($nuevo) { 'H5' } else { 'H7' })
        AnioRef     = $(if ($nuevo) { 'I5' } else { 'I7' })
        FechaRef    = $(if ($nuevo) { '' } else { 'V7' })
        G1          = $(if ($nuevo) { @(17, 22) } else { @(15, 21) })
        G2          = $(if ($nuevo) { @(29, 36) } else { @(30, 38) })
    }
    $script:LayoutImpresionCache = $layout
    return $layout
}

function Get-ImpresionDatos {
    param($App, $Hoja, [int]$Codigo)

    $layout = Get-LayoutImpresion -Hoja $Hoja
    $Hoja.Range($layout.CodigoRef).Value2 = [double]$Codigo
    $App.Calculate()

    $dmc = $Hoja.Range($layout.DmcRef).Value2
    $cupos = $Hoja.Range($layout.CuposRef).Value2
    if ($dmc -is [bool]) { $dmc = '' }
    if ($cupos -is [bool]) { $cupos = '' }
    $fecha = ''
    if ($layout.FechaRef -ne '') { $fecha = "$($Hoja.Range($layout.FechaRef).Value2)".Trim() }

    $res = [pscustomobject]@{
        Codigo        = $Codigo
        Layout        = $layout
        Escuela       = (Repair-Mojibake "$($Hoja.Range($layout.EscuelaRef).Value2)").Trim()
        Direccion     = (Repair-Mojibake "$($Hoja.Range($layout.DireccionRef).Value2)").Trim()
        Localidad     = (Repair-Mojibake "$($Hoja.Range($layout.LocalidadRef).Value2)").Trim()
        Fecha         = $fecha
        FechaCanonica = ''
        Tipo          = "$($Hoja.Range($layout.TipoRef).Value2)".Trim()
        Dmc           = $dmc
        Cupos         = $cupos
        G1            = (New-Object System.Collections.Generic.List[object])
        G2            = (New-Object System.Collections.Generic.List[object])
    }

    # La fecha del remito se arma en la hoja como M/D/AAAA con dia, mes y anio
    # de tres celdas. Tambien se guarda en forma canonica AAAA-MM-DD.
    $fDia = ConvertTo-Numero $Hoja.Range($layout.DiaRef).Value2
    $fMes = ConvertTo-Numero $Hoja.Range($layout.MesRef).Value2
    $fAnio = ConvertTo-Numero $Hoja.Range($layout.AnioRef).Value2
    if ($null -ne $fDia -and $null -ne $fMes -and $null -ne $fAnio -and
        $fMes -ge 1 -and $fMes -le 12 -and $fDia -ge 1 -and $fDia -le 31) {
        $res.FechaCanonica = '{0:D4}-{1:D2}-{2:D2}' -f [int]$fAnio, [int]$fMes, [int]$fDia
    }
    if ($res.FechaCanonica -eq '') { $res.FechaCanonica = Get-FechaCanonica $res.Fecha 'mdy' }

    foreach ($bloque in @(
            @{ Nombre = 'G1'; Filas = $layout.G1; Destino = $res.G1 },
            @{ Nombre = 'G2'; Filas = $layout.G2; Destino = $res.G2 })) {
        $desde = $bloque.Filas[0]; $hasta = $bloque.Filas[1]
        $matriz = $Hoja.Range(("A{0}:C{1}" -f $desde, $hasta)).Value2
        for ($i = 1; $i -le $matriz.GetLength(0); $i++) {
            $cant = $matriz[$i, 1]
            $uni = "$($matriz[$i, 2])".Trim()
            $desc = "$($matriz[$i, 3])".Trim()
            # filas basura, totales, FALSE/errores y leyendas de cupos
            if ($desc -eq '' -or $desc -eq '0') { continue }
            if ($desc -match '^(FALSE|VERDADERO|TRUE|#N/A|#VALOR!|#VALUE!|#REF!|#DIV/0!)$') { continue }
            if ($desc -match '^CUPOS\b' -or $uni -match '^CUPOS\b') { continue }
            # ingredientes (unidad "." o "-"): se agregan a la descripcion del
            # producto anterior para mostrar la descripcion completa
            if ($uni -eq '.' -or $uni -eq '-') {
                if ($bloque.Destino.Count -gt 0) {
                    $prev = $bloque.Destino[$bloque.Destino.Count - 1]
                    $prev.Producto = ($prev.Producto + " - " + $desc).Trim()
                }
                continue
            }
            if ($uni -eq '') { continue }
            # normalizar ceros sin sentido (ej. "Sal fina" enviada sin cantidad)
            if ($uni -eq '0' -or $uni -match '^(FALSE|VERDADERO|TRUE)$') { $uni = '' }
            $cantNum = ConvertTo-Numero $cant
            if ($null -ne $cantNum -and [double]$cantNum -eq 0) { $cant = '' }
            $bloque.Destino.Add([pscustomobject]@{
                    Cantidad  = $cant
                    Cantidad2 = ''
                    Unidad    = $uni
                    Unidad2   = ''
                    Producto  = $desc
                })
        }
    }
    return $res
}

# ------------------------------------------------------------
#  Lectura de notas desde PDF (con cache por tamano + fecha)
# ------------------------------------------------------------
function Get-LineasPdfConCache {
    param([string]$Pdf)

    if (-not (Test-Path -LiteralPath $Pdf)) { throw "No existe el PDF: $Pdf" }
    if (-not (Test-Path $script:CarpetaCache)) { New-Item -ItemType Directory -Force -Path $script:CarpetaCache | Out-Null }

    $info = Get-Item -LiteralPath $Pdf
    $firma = "$($info.FullName)|$($info.Length)|$($info.LastWriteTimeUtc.Ticks)"
    $md5 = [System.Security.Cryptography.MD5]::Create()
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($firma)
    $hash = ($md5.ComputeHash($bytes) | ForEach-Object { $_.ToString("x2") }) -join ''
    $archivoCache = Join-Path $script:CarpetaCache "$hash.txt"

    if (Test-Path $archivoCache) {
        return [System.IO.File]::ReadAllLines($archivoCache, [System.Text.Encoding]::UTF8)
    }
    $lineas = Get-PdfRawLines -Pdf $Pdf
    [System.IO.File]::WriteAllLines($archivoCache, $lineas, (New-Object System.Text.UTF8Encoding($false)))
    return $lineas
}

function Get-NotasOdoo {
    param([string]$Ruta, [scriptblock]$Progreso = $null)

    $archivos = @()
    if (Test-Path -LiteralPath $Ruta -PathType Container) {
        $archivos = @(Get-ChildItem -LiteralPath $Ruta -Filter *.pdf -File | Sort-Object Name)
    }
    elseif (Test-Path -LiteralPath $Ruta -PathType Leaf) {
        $archivos = @(Get-Item -LiteralPath $Ruta)
    }
    else {
        throw "No existe el PDF ni la carpeta: $Ruta"
    }
    if ($archivos.Count -eq 0) { throw "No se encontraron archivos PDF en: $Ruta" }

    $todas = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($a in $archivos) {
        $i++
        if ($null -ne $Progreso) { & $Progreso ("Leyendo PDF {0} de {1}: {2}" -f $i, $archivos.Count, $a.Name) ($i / [double]$archivos.Count) }
        $lineas = Get-LineasPdfConCache -Pdf $a.FullName
        $paginas = ConvertTo-PdfPages -Lines $lineas
        foreach ($p in $paginas) {
            $n = ConvertTo-Nota -Pagina $p
            if ($null -ne $n -and $n.Escuela -ne '') {
                # se guarda el PDF de origen para poder abrirlo en la pagina justa
                $n.Archivo = $a.FullName
                $todas.Add($n)
            }
        }
    }
    return (Get-NotasUnicas -Notas $todas)
}

# ------------------------------------------------------------
#  Emparejar escuelas del Excel con notas de Odoo
# ------------------------------------------------------------
function Get-PuntajeNombre {
    param([string]$Base, [string]$Odoo)

    $ka = Get-NombreClave $Base
    $kb = Get-NombreClave $Odoo
    if ($ka -eq '' -or $kb -eq '') { return 0 }
    if ($ka -eq $kb) { return 100 }

    $ba = Get-NombreSinParentesis $Base
    $bb = Get-NombreSinParentesis $Odoo
    if ($ba -ne '' -and $ba -eq $bb) { return 92 }

    $pa = Get-Palabras $Base
    $pb = Get-Palabras $Odoo
    if ($pa.Count -gt 0 -and $pb.Count -gt 0) {
        $sa = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($x in $pa) { [void]$sa.Add($x) }
        $sb = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($x in $pb) { [void]$sb.Add($x) }
        $inter = 0
        foreach ($x in $sa) { if ($sb.Contains($x)) { $inter++ } }
        if ($inter -gt 0) {
            if ($inter -eq $sa.Count -and $inter -eq $sb.Count) { return 88 }
            $menor = [Math]::Min($sa.Count, $sb.Count)
            if ($inter -eq $menor -and $menor -ge 2) { return 80 }
        }
    }

    if ($ba.Length -ge 4 -and $bb.Length -ge 4) {
        if ($bb.StartsWith($ba + ' ') -or $ba.StartsWith($bb + ' ')) { return 74 }
        if ($bb.Contains($ba) -or $ba.Contains($bb)) { return 70 }
    }
    return 0
}

function Find-EscuelasOdoo {
    param($FilasBase, $Notas)

    $principales = @($Notas | Where-Object { $_.EsPrincipal })
    $candidatos = New-Object System.Collections.Generic.List[object]

    foreach ($f in $FilasBase) {
        foreach ($n in $principales) {
            $puntaje = Get-PuntajeNombre $f.Escuela $n.Escuela
            if ($puntaje -le 0) { continue }
            $dmcIgual = 0
            if (Test-NumeroIgual (ConvertTo-Numero $f.Dmc) (ConvertTo-Numero $n.CuposDMC)) { $dmcIgual = 1 }
            $candidatos.Add([pscustomobject]@{
                    Fila     = $f
                    Nota     = $n
                    Puntaje  = $puntaje
                    DmcIgual = $dmcIgual
                })
        }
    }

    $ordenados = $candidatos | Sort-Object -Property @{ Expression = 'Puntaje'; Descending = $true }, @{ Expression = 'DmcIgual'; Descending = $true }
    $usadas = New-Object 'System.Collections.Generic.HashSet[object]'
    $asignadas = @{}
    foreach ($c in $ordenados) {
        if ($asignadas.ContainsKey($c.Fila.Codigo)) { continue }
        if ($usadas.Contains($c.Nota)) { continue }
        [void]$usadas.Add($c.Nota)
        $asignadas[$c.Fila.Codigo] = $c
    }

    $sinNota = @($FilasBase | Where-Object { -not $asignadas.ContainsKey($_.Codigo) })
    $sobrantes = @($principales | Where-Object { -not $usadas.Contains($_) })
    return [pscustomobject]@{
        Asignadas = $asignadas
        SinNota   = $sinNota
        Sobrantes = $sobrantes
    }
}

# ------------------------------------------------------------
#  Comparacion de productos de un bloque
# ------------------------------------------------------------
function Get-ParesProductos {
    param($ItemsExcel, $ItemsOdoo)

    $candidatos = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $ItemsExcel.Count; $i++) {
        for ($j = 0; $j -lt $ItemsOdoo.Count; $j++) {
            $s = Get-SimilitudProducto $ItemsExcel[$i].Producto $ItemsOdoo[$j].Producto
            if ($s -le 0) { continue }
            # Si la descripcion coincide, preferir el producto que tambien
            # coincide en cantidad/unidad. Esto evita cruzar los dos "Fruta"
            # cuando el PDF mezcla merienda y almuerzo.
            $bonus = 0.0
            if ($s -ge 0.5 -and (Test-CantidadItemIgual $ItemsExcel[$i] $ItemsOdoo[$j])) { $bonus += 0.12 }
            if ($s -ge 0.5 -and ((Get-UnidadNorm (Get-UnidadTexto $ItemsExcel[$i])) -eq (Get-UnidadNorm (Get-UnidadTexto $ItemsOdoo[$j])))) { $bonus += 0.03 }
            $candidatos.Add([pscustomobject]@{ I = $i; J = $j; Score = ($s + $bonus) })
        }
    }

    $ordenados = $candidatos | Sort-Object -Property @{ Expression = 'Score'; Descending = $true }, @{ Expression = 'I' }, @{ Expression = 'J' }
    $usadoE = @{}
    $usadoO = @{}
    $mapa = @{}

    foreach ($c in $ordenados) {
        if ($c.Score -lt 0.5) { break }
        if ($usadoE.ContainsKey($c.I) -or $usadoO.ContainsKey($c.J)) { continue }
        $usadoE[$c.I] = $true
        $usadoO[$c.J] = $true
        $mapa[$c.I] = $c.J
    }

    # Segunda pasada: productos sin cantidad en ambos lados cuyo primer token
    # coincide (ej. "Sal (Enviada el 2/11/2026)" vs "Sal la Delicia 02-11-2026").
    # Sin esto se informan como faltantes en los dos lados en lugar de una
    # diferencia de descripcion.
    for ($i = 0; $i -lt $ItemsExcel.Count; $i++) {
        if ($usadoE.ContainsKey($i)) { continue }
        if ("$($ItemsExcel[$i].Cantidad)".Trim() -ne '' -or "$($ItemsExcel[$i].Cantidad2)".Trim() -ne '') { continue }
        $pe = @(Get-Palabras $ItemsExcel[$i].Producto)
        if ($pe.Count -eq 0) { continue }
        for ($j = 0; $j -lt $ItemsOdoo.Count; $j++) {
            if ($usadoO.ContainsKey($j)) { continue }
            if ("$($ItemsOdoo[$j].Cantidad)".Trim() -ne '' -or "$($ItemsOdoo[$j].Cantidad2)".Trim() -ne '') { continue }
            $po = @(Get-Palabras $ItemsOdoo[$j].Producto)
            if ($po.Count -eq 0) { continue }
            if ($pe[0] -eq $po[0]) {
                $usadoE[$i] = $true
                $usadoO[$j] = $true
                $mapa[$i] = $j
                break
            }
        }
    }

    # Tercera pasada: mismo producto con singular/plural o palabras cortas
    # (Huevo/Huevos, Ajo). Antes quedaban como faltantes en ambos lados.
    for ($i = 0; $i -lt $ItemsExcel.Count; $i++) {
        if ($usadoE.ContainsKey($i)) { continue }
        $ce = Get-ClaveEmparejeProducto $ItemsExcel[$i].Producto
        if ($ce -eq '') { continue }
        for ($j = 0; $j -lt $ItemsOdoo.Count; $j++) {
            if ($usadoO.ContainsKey($j)) { continue }
            $co = Get-ClaveEmparejeProducto $ItemsOdoo[$j].Producto
            if ($co -eq '' -or $co -ne $ce) { continue }
            $usadoE[$i] = $true
            $usadoO[$j] = $true
            $mapa[$i] = $j
            break
        }
    }

    $soloExcel = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $ItemsExcel.Count; $i++) { if (-not $mapa.ContainsKey($i)) { $soloExcel.Add($i) } }
    $soloOdoo = New-Object System.Collections.Generic.List[int]
    for ($j = 0; $j -lt $ItemsOdoo.Count; $j++) { if (-not $usadoO.ContainsKey($j)) { $soloOdoo.Add($j) } }

    return [pscustomobject]@{ Mapa = $mapa; SoloExcel = $soloExcel; SoloOdoo = $soloOdoo }
}

# ------------------------------------------------------------
#  La leyenda de envio no es parte del producto: se saca del texto visible.
# ------------------------------------------------------------
function Get-ProductoVisible {
    param($Texto)
    $t = ("$Texto" -replace '\s+', ' ').Trim()
    $t = $t -replace '\s*\(?ENVIAD[OA]S?\s*EL.*$', ''
    $t = $t -replace '\s+\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\s*$', ''
    return $t.Trim()
}

#  Datos de un item para la app HTML (un lado del remito)
# ------------------------------------------------------------
function Get-DatosItemRemito {
    param($Item)
    if ($null -eq $Item) { return $null }

    $partes = @()
    $c1 = $Item.Cantidad
    if ($c1 -is [double] -or $c1 -is [int] -or $c1 -is [long] -or $c1 -is [decimal]) {
        $txt = Format-Numero ([double]$c1)
    }
    else {
        $txt = "$c1".Trim()
    }
    $c2 = "$($Item.Cantidad2)".Trim()
    if ($txt -ne '') {
        if ($c2 -ne '') { $partes += "$txt/$c2" } else { $partes += $txt }
    }

    return [pscustomobject]@{
        cantidad = ($partes -join ' ')
        unidad   = "$(Get-UnidadTexto $Item)".Trim()
        producto = Get-ProductoVisible $Item.Producto
    }
}

function Get-BloqueRemito {
    param([string]$Nombre, $Items, [string]$Lado = 'der')
    $filas = New-Object System.Collections.Generic.List[object]
    foreach ($it in $Items) {
        $datos = Get-DatosItemRemito $it
        $filas.Add([pscustomobject]@{
                izq     = $(if ($Lado -eq 'izq') { $datos } else { $null })
                der     = $(if ($Lado -eq 'izq') { $null } else { $datos })
                difDesc = $false
                difUni  = $false
                difCant = $false
                estado  = 'IGUAL'
            })
    }
    return [pscustomobject]@{ nombre = $Nombre; filas = $filas }
}

function Get-TextoVisible {
    param($Item)
    $partes = @()
    $c1 = $Item.Cantidad
    if ($c1 -is [double] -or $c1 -is [int] -or $c1 -is [long] -or $c1 -is [decimal]) {
        $txt = Format-Numero ([double]$c1)
    }
    else {
        $txt = "$c1".Trim()
    }
    $c2 = "$($Item.Cantidad2)".Trim()
    if ($txt -ne '') {
        if ($c2 -ne '') { $partes += "$txt/$c2" }
        else { $partes += $txt }
    }
    $u = Get-UnidadTexto $Item
    if ("$u".Trim() -ne '') { $partes += $u }
    $partes += (Get-ProductoVisible $Item.Producto)
    return (($partes -join ' ').Trim())
}

# ------------------------------------------------------------
#  Comparacion completa
# ------------------------------------------------------------
function Compare-Remitos {
    param(
        $CtxExcel,
        $FilasBase,
        $NotasOdoo,
        [bool]$Estricto = $true,
        [bool]$CompararProductos = $true,
        [scriptblock]$Progreso = $null
    )

    $filas = New-Object System.Collections.Generic.List[object]
    $detalles = New-Object System.Collections.Generic.List[object]

    function Agregar([int]$Codigo, [string]$Escuela, [string]$Seccion, [string]$Concepto, $Excel, $Odoo, [string]$Estado) {
        $filas.Add([pscustomobject]@{
                Codigo   = $Codigo
                Escuela  = $Escuela
                Seccion  = $Seccion
                Concepto = $Concepto
                Excel    = "$Excel"
                Odoo     = "$Odoo"
                Estado   = $Estado
            })
    }

    # --- leer IMPRESION de cada colegio ---
    $hojaImp = $null
    foreach ($ws in $CtxExcel.Libro.Worksheets) { if ($ws.Name -like 'IMPRESI*') { $hojaImp = $ws; break } }
    if ($null -eq $hojaImp) { throw "El Excel no tiene una hoja llamada 'IMPRESION'." }

    $impresion = @{}
    $total = $FilasBase.Count
    $k = 0
    foreach ($f in $FilasBase) {
        $k++
        if ($null -ne $Progreso) { & $Progreso ("Leyendo remito {0} de {1}: {2}" -f $k, $total, $f.Escuela) ($k / [double]$total) }
        try {
            $impresion[$f.Codigo] = Get-ImpresionDatos -App $CtxExcel.App -Hoja $hojaImp -Codigo $f.Codigo
        }
        catch {
            $impresion[$f.Codigo] = $null
            Agregar $f.Codigo $f.Escuela 'Aviso' 'Hoja IMPRESION' '' '' "No se pudo leer el remito: $($_.Exception.Message)"
        }
    }

    # --- emparejar con Odoo ---
    if ($null -ne $Progreso) { & $Progreso "Emparejando establecimientos con el PDF..." 1.0 }
    $match = Find-EscuelasOdoo -FilasBase $FilasBase -Notas $NotasOdoo

    $conDiferencias = New-Object 'System.Collections.Generic.HashSet[int]'

    foreach ($f in $FilasBase) {
        $imp = $impresion[$f.Codigo]
        $asig = $match.Asignadas[$f.Codigo]

        $det = [pscustomobject]@{
            codigo         = [int]$f.Codigo
            escuela        = "$($f.Escuela)"
            estado         = 'OK'
            modalidad      = "$($f.Modalidad)"
            dmcExcel       = (Format-Numero (ConvertTo-Numero $f.Dmc))
            dmcOdoo        = ''
            tipoExcel      = "$($f.Modalidad)"
            tipoOdoo       = ''
            cuposExcel     = ''
            cuposOdoo      = ''
            viandaExcel    = (Format-Numero (ConvertTo-Numero $f.Vianda))
            viandaOdoo     = ''
            comedorExcel   = (Format-Numero (ConvertTo-Numero $f.Comedor))
            comedorOdoo    = ''
            listoExcel     = (Format-Numero (ConvertTo-Numero $f.Listo))
            listoOdoo      = ''
            fechaExcel     = $(if ($null -ne $imp) { "$($imp.FechaCanonica)" } else { '' })
            fechaOdoo      = ''
            fechaIgual     = $true
            direccionExcel = $(if ($null -ne $imp) { (Repair-Mojibake ("$($imp.Direccion) $($imp.Localidad)")).Trim() } else { '' })
            direccionOdoo  = ''
            direccionIgual = $true
            pagina         = 0
            bloques        = (New-Object System.Collections.Generic.List[object])
            diferencias    = (New-Object System.Collections.Generic.List[object])
            dietas         = (New-Object System.Collections.Generic.List[object])
            sinCuposOdoo   = $false
        }
        $detalles.Add($det)

        # --- avisos internos: IMPRESION vs Base ---
        if ($null -ne $imp) {
            if ((Get-NombreClave $imp.Escuela) -ne (Get-NombreClave $f.Escuela)) {
                Agregar $f.Codigo $f.Escuela 'Aviso' 'Escuela en IMPRESION' $f.Escuela $imp.Escuela 'DIFERENCIA'
            }
            if (-not (Test-NumeroIgual (ConvertTo-Numero $f.Dmc) (ConvertTo-Numero $imp.Dmc))) {
                Agregar $f.Codigo $f.Escuela 'Aviso' 'DMC en IMPRESION' (Format-Numero (ConvertTo-Numero $f.Dmc)) (Format-Numero (ConvertTo-Numero $imp.Dmc)) 'DIFERENCIA'
            }
        }

        if ($null -eq $asig) {
            $det.estado = 'SIN NOTA'
            if ($null -ne $imp) {
                $det.bloques.Add((Get-BloqueRemito 'Merienda' $imp.G1 'izq'))
                $det.bloques.Add((Get-BloqueRemito 'Almuerzo/Vianda' $imp.G2 'izq'))
            }
            Agregar $f.Codigo $f.Escuela 'Cupos' 'Nota en Odoo' ('DMC ' + (Format-Numero (ConvertTo-Numero $f.Dmc))) '' 'FALTA EN ODOO'
            [void]$conDiferencias.Add($f.Codigo)
            continue
        }

        $n = $asig.Nota
        $dmcExcel = ConvertTo-Numero $f.Dmc
        $dmcOdoo = ConvertTo-Numero $n.CuposDMC

        # Remitos como el de Lomas no imprimen cupos, DMC ni modalidad. En ese
        # caso esos datos no se comparan y se muestran con "—".
        $cupoDmcVacio = ($null -eq $n.CuposDMC) -or ("$($n.CuposDMC)".Trim() -eq '')
        $sinCuposOdoo = $cupoDmcVacio -and ("$($n.DmcLabel)".Trim() -eq '') -and
            ("$($n.Tipo)".Trim() -eq '') -and ($n.G2.Count -eq 0)
        $det.sinCuposOdoo = [bool]$sinCuposOdoo

        $tipoExcelBase = Get-TextoNorm $f.Modalidad
        if ($tipoExcelBase -eq '') { $tipoExcelBase = 'DMC' }
        $cuposExcel = $null
        switch ($tipoExcelBase) {
            'VIANDA' { $cuposExcel = ConvertTo-Numero $f.Vianda }
            'COMEDOR' { $cuposExcel = ConvertTo-Numero $f.Comedor }
            'LISTO CONSUMO' { $cuposExcel = ConvertTo-Numero $f.Listo }
            'SAM LANUS' { $cuposExcel = ConvertTo-Numero $f.Sam }
        }
        $det.cuposExcel = Format-Numero $cuposExcel

        # --- fecha y direccion del remito ---
        $det.fechaOdoo = Get-FechaCanonica "$($n.Fecha)" 'dmy'
        $det.direccionOdoo = (Repair-Mojibake "$($n.Direccion)")
        if ($null -ne $imp) {
            if ($det.fechaExcel -ne '' -and $det.fechaOdoo -ne '' -and $det.fechaExcel -ne $det.fechaOdoo) {
                $det.fechaIgual = $false
                Agregar $f.Codigo $f.Escuela 'Datos' 'Fecha' $det.fechaExcel $det.fechaOdoo 'DIFERENCIA'
                [void]$conDiferencias.Add($f.Codigo)
            }
            $dirE = Get-DireccionNorm $det.direccionExcel
            $dirO = Get-DireccionNorm $det.direccionOdoo
            if ($dirE -ne '' -and $dirO -ne '' -and $dirE -ne $dirO) {
                $det.direccionIgual = $false
                Agregar $f.Codigo $f.Escuela 'Datos' 'Direccion' $det.direccionExcel $det.direccionOdoo 'DIFERENCIA'
                [void]$conDiferencias.Add($f.Codigo)
            }
        }

        if (-not $sinCuposOdoo) {
            # --- DMC ---
            if (-not (Test-NumeroIgual $dmcExcel $dmcOdoo)) {
                Agregar $f.Codigo $f.Escuela 'Cupos' 'DMC' (Format-Numero $dmcExcel) (Format-Numero $dmcOdoo) 'DIFERENCIA'
                [void]$conDiferencias.Add($f.Codigo)
            }

            # --- tipo de servicio ---
            $tipoExcel = (Get-TextoNorm $f.Modalidad)
            $tipoOdoo = (Get-TextoNorm $n.Tipo)
            if ($tipoOdoo -eq '') { $tipoOdoo = 'DMC' }
            if ($tipoExcel -eq '') { $tipoExcel = 'DMC' }
            if ($tipoExcel -ne $tipoOdoo) {
                Agregar $f.Codigo $f.Escuela 'Cupos' 'Tipo de servicio' $f.Modalidad $n.Tipo 'DIFERENCIA'
                [void]$conDiferencias.Add($f.Codigo)
            }

            # --- cupos del tipo ---
            $cuposOdoo = ConvertTo-Numero $n.CuposTipo
            if (-not (Test-NumeroIgual $cuposExcel $cuposOdoo)) {
                Agregar $f.Codigo $f.Escuela 'Cupos' ("Cupos " + $f.Modalidad) (Format-Numero $cuposExcel) (Format-Numero $cuposOdoo) 'DIFERENCIA'
                [void]$conDiferencias.Add($f.Codigo)
            }

            # --- datos para la app HTML ---
            $det.dmcOdoo = Format-Numero $dmcOdoo
            $det.cuposOdoo = Format-Numero $cuposOdoo
            $det.tipoOdoo = "$($n.Tipo)"
            if ($det.tipoOdoo -eq '') { $det.tipoOdoo = 'DMC' }
            if ($det.tipoExcel -eq '') { $det.tipoExcel = 'DMC' }
            # la nota solo trae cupos del tipo que declara
            $tipoNota = Get-TextoNorm "$($n.Tipo)"
            if ($tipoNota -eq '') { $tipoNota = 'DMC' }
            $cuposTipoNota = Format-Numero (ConvertTo-Numero $n.CuposTipo)
            if ($tipoNota -eq 'VIANDA') { $det.viandaOdoo = $cuposTipoNota }
            elseif ($tipoNota -eq 'COMEDOR') { $det.comedorOdoo = $cuposTipoNota }
            elseif ($tipoNota -eq 'LISTO CONSUMO') { $det.listoOdoo = $cuposTipoNota }
        }
        $det.pagina = [int]$n.Pagina

        if (-not $CompararProductos -or $null -eq $imp) { continue }

        # --- productos ---
        # Si el PDF no separa grupos (no trae "CUPOS DMC"), se comparan
        # todos los productos del Excel contra todos los del PDF.
        $bloquesProductos = if ($sinCuposOdoo) {
            $todosE = @($imp.G1 | Where-Object { $null -ne $_ }) + @($imp.G2 | Where-Object { $null -ne $_ })
            $todosO = @($n.G1 | Where-Object { $null -ne $_ }) + @($n.G2 | Where-Object { $null -ne $_ })
            @(@{ Nombre = 'Productos'; Excel = $todosE; Odoo = $todosO })
        }
        else {
            @(
                @{ Nombre = 'Merienda'; Excel = $imp.G1; Odoo = $n.G1 },
                @{ Nombre = 'Almuerzo/Vianda'; Excel = $imp.G2; Odoo = $n.G2 }
            )
        }
        foreach ($bloque in $bloquesProductos) {

            $itemsE = @($bloque.Excel | ForEach-Object { $_ })
            $itemsO = @($bloque.Odoo | ForEach-Object { $_ })
            $pares = Get-ParesProductos -ItemsExcel $itemsE -ItemsOdoo $itemsO
            $filasBloque = New-Object System.Collections.Generic.List[object]

            $indices = @($pares.Mapa.Keys | ForEach-Object { [int]$_ } | Sort-Object)
            foreach ($i in $indices) {
                $j = [int]$pares.Mapa[$i]
                $ie = $itemsE[$i]
                $io = $itemsO[$j]

                $te = Get-TextoComparable $ie.Producto $Estricto
                $to = Get-TextoComparable $io.Producto $Estricto
                $dDesc = $te -ne $to
                if ($dDesc) {
                    Agregar $f.Codigo $f.Escuela $bloque.Nombre 'Descripcion' (Get-ProductoVisible $ie.Producto) (Get-ProductoVisible $io.Producto) 'DIFERENCIA'
                    [void]$conDiferencias.Add($f.Codigo)
                }

                $ue = Get-UnidadNorm (Get-UnidadTexto $ie)
                $uo = Get-UnidadNorm (Get-UnidadTexto $io)
                $dUni = $ue -ne $uo
                if ($dUni) {
                    Agregar $f.Codigo $f.Escuela $bloque.Nombre 'Unidad de medida' (Get-UnidadTexto $ie) (Get-UnidadTexto $io) 'DIFERENCIA'
                    [void]$conDiferencias.Add($f.Codigo)
                }

                $dCant = -not (Test-CantidadItemIgual $ie $io)
                if ($dCant) {
                    Agregar $f.Codigo $f.Escuela $bloque.Nombre 'Cantidad' (Get-TextoVisible $ie) (Get-TextoVisible $io) 'DIFERENCIA'
                    [void]$conDiferencias.Add($f.Codigo)
                }

                $filasBloque.Add([pscustomobject]@{
                        izq     = (Get-DatosItemRemito $ie)
                        der     = (Get-DatosItemRemito $io)
                        difDesc = $dDesc
                        difUni  = $dUni
                        difCant = $dCant
                        estado  = $(if ($dDesc -or $dUni -or $dCant) { 'DIFERENCIA' } else { 'IGUAL' })
                    })
            }

            foreach ($i in $pares.SoloExcel) {
                Agregar $f.Codigo $f.Escuela $bloque.Nombre 'Producto' (Get-TextoVisible $itemsE[$i]) '' 'FALTA EN ODOO'
                [void]$conDiferencias.Add($f.Codigo)
                $filasBloque.Add([pscustomobject]@{
                        izq     = (Get-DatosItemRemito $itemsE[$i])
                        der     = $null
                        difDesc = $false
                        difUni  = $false
                        difCant = $false
                        estado  = 'FALTA EN ODOO'
                    })
            }
            foreach ($j in $pares.SoloOdoo) {
                Agregar $f.Codigo $f.Escuela $bloque.Nombre 'Producto' '' (Get-TextoVisible $itemsO[$j]) 'FALTA EN EXCEL'
                [void]$conDiferencias.Add($f.Codigo)
                $filasBloque.Add([pscustomobject]@{
                        izq     = $null
                        der     = (Get-DatosItemRemito $itemsO[$j])
                        difDesc = $false
                        difUni  = $false
                        difCant = $false
                        estado  = 'FALTA EN EXCEL'
                    })
            }

            $det.bloques.Add([pscustomobject]@{ nombre = $bloque.Nombre; filas = $filasBloque })
        }
    }

    # --- notas solo en Odoo ---
    foreach ($n in $match.Sobrantes) {
        $textoDet = ''
        if ($null -ne $n.CuposDMC -and "$($n.CuposDMC)".Trim() -ne '') {
            $textoDet = "DMC " + (Format-Numero (ConvertTo-Numero $n.CuposDMC))
        }
        if ("$($n.Tipo)".Trim() -ne '') {
            if ($textoDet -ne '') { $textoDet += ' / ' }
            $textoDet += $n.Tipo + ' ' + (Format-Numero (ConvertTo-Numero $n.CuposTipo))
        }
        if ($textoDet -eq '') { $textoDet = 'Nota sin cupos impresos' }
        Agregar 0 $n.Escuela 'Establecimiento' 'Solo en Odoo' '' $textoDet 'SOLO EN ODOO'

        $d = [pscustomobject]@{
            codigo         = 0
            escuela        = "$($n.Escuela)"
            estado         = 'SOLO ODOO'
            modalidad      = "$($n.Tipo)"
            dmcExcel       = ''
            dmcOdoo        = (Format-Numero (ConvertTo-Numero $n.CuposDMC))
            tipoExcel      = ''
            tipoOdoo       = $(if ("$($n.Tipo)" -eq '') { 'DMC' } else { "$($n.Tipo)" })
            cuposExcel     = ''
            cuposOdoo      = (Format-Numero (ConvertTo-Numero $n.CuposTipo))
            viandaExcel    = ''
            viandaOdoo     = ''
            comedorExcel   = ''
            comedorOdoo    = ''
            listoExcel     = ''
            listoOdoo      = ''
            fechaExcel     = ''
            fechaOdoo      = (Get-FechaCanonica "$($n.Fecha)" 'dmy')
            fechaIgual     = $true
            direccionExcel = ''
            direccionOdoo  = (Repair-Mojibake "$($n.Direccion)")
            direccionIgual = $true
            pagina         = [int]$n.Pagina
            bloques        = (New-Object System.Collections.Generic.List[object])
            diferencias    = (New-Object System.Collections.Generic.List[object])
            dietas         = (New-Object System.Collections.Generic.List[object])
            sinCuposOdoo   = $true
        }
        $tipoNotaSolo = Get-TextoNorm "$($n.Tipo)"
        if ($tipoNotaSolo -eq '') { $tipoNotaSolo = 'DMC' }
        $cuposSolo = Format-Numero (ConvertTo-Numero $n.CuposTipo)
        if ($tipoNotaSolo -eq 'VIANDA') { $d.viandaOdoo = $cuposSolo }
        elseif ($tipoNotaSolo -eq 'COMEDOR') { $d.comedorOdoo = $cuposSolo }
        elseif ($tipoNotaSolo -eq 'LISTO CONSUMO') { $d.listoOdoo = $cuposSolo }
        $d.bloques.Add((Get-BloqueRemito 'Merienda' $n.G1))
        $d.bloques.Add((Get-BloqueRemito 'Almuerzo/Vianda' $n.G2))
        $detalles.Add($d)
    }

    # --- notas de dieta especial (informativas) ---
    foreach ($n in @($NotasOdoo | Where-Object { -not $_.EsPrincipal })) {
        $textoDet = "DMC " + (Format-Numero (ConvertTo-Numero $n.CuposDMC))
        if ("$($n.CuposTipo)".Trim() -ne '') { $textoDet += " / Cupos " + (Format-Numero (ConvertTo-Numero $n.CuposTipo)) }
        Agregar 0 $n.Escuela 'Dieta especial' $n.Etiqueta '' $textoDet 'AVISO'

        $clave = Get-NombreClave $n.Escuela
        foreach ($d in $detalles) {
            if ((Get-NombreClave $d.escuela) -ne $clave) { continue }
            $d.dietas.Add([pscustomobject]@{
                    etiqueta = "$($n.Etiqueta)"
                    tipo     = "$($n.Tipo)"
                    dmc      = (Format-Numero (ConvertTo-Numero $n.CuposDMC))
                    cupos    = (Format-Numero (ConvertTo-Numero $n.CuposTipo))
                    pagina   = [int]$n.Pagina
                    bloques  = @(
                        (Get-BloqueRemito 'Merienda' $n.G1),
                        (Get-BloqueRemito 'Almuerzo/Vianda' $n.G2)
                    )
                })
            break
        }
    }

    # --- diferencias por colegio y orden por nombre ---
    foreach ($d in $detalles) {
        $mias = @($filas | Where-Object { [int]$_.Codigo -eq [int]$d.codigo -and "$($_.Escuela)" -eq "$($d.escuela)" } | ForEach-Object { $_ })
        $d.diferencias = $mias
        if ($d.estado -eq 'OK' -and $mias.Count -gt 0) { $d.estado = 'DIFERENCIA' }
    }

    $detallesOrdenados = @($detalles | Sort-Object -Property `
            @{ Expression = { Get-ClaveOrden $_.escuela } }, @{ Expression = { [int]$_.codigo } })

    $resumen = [pscustomobject]@{
        Establecimientos = $FilasBase.Count
        ConDiferencias   = $conDiferencias.Count
        SinDiferencias   = $FilasBase.Count - $conDiferencias.Count
        SinNotaOdoo      = $match.SinNota.Count
        NotasSoloOdoo    = $match.Sobrantes.Count
        DietasEspeciales = @($NotasOdoo | Where-Object { -not $_.EsPrincipal }).Count
        TotalFilas       = $filas.Count
        Filas            = $filas
        Notas            = $NotasOdoo
        Asignadas        = $match.Asignadas
        Detalle          = $detallesOrdenados
    }
    return $resumen
}

function Get-TextoComparable {
    param([string]$Texto, [bool]$Estricto)
    # En modo estricto no cuentan los espacios: el PDF los agrega o
    # quita ("Mate Cocido" = "Matecocido"). Si cuentan los acentos y
    # la puntuacion. La comparacion con -ne ignora mayusculas.
    $limpio = Get-ProductoVisible $Texto
    if ($Estricto) { return (Get-TextoEquivalente ($limpio -replace '\s+', '')) }
    return (Get-TextoEquivalente ((Get-TextoNorm $limpio) -replace '\s+', ''))
}

# Equivalencias de descripcion: el mismo producto escrito de otra
# forma. Se aplican sobre el texto ya sin espacios; -replace no
# distingue mayusculas.
function Get-TextoEquivalente {
    param([string]$Texto)
    if ($null -eq $Texto) { return "" }
    $t = $Texto
    $t = $t -replace 'QUESOCREMOSO', 'QUESOFRESCO'
    # Mismo producto escrito de otra forma:
    #   Tomate = Tomate Fresco
    #   Aceite de girasol = Aceite Girasol
    #   Nuevo Corazon = Nuevo Corazon (con o sin acento)
    $t = $t -replace 'TOMATEFRESCO', 'TOMATE'
    $t = $t -replace 'ACEITEDEGIRASOL', 'ACEITEGIRASOL'
    $t = $t -replace 'NUEVOCORAZ.N', 'NUEVOCORAZON'
    # La leyenda "(Enviado el ...)" / "enviada el ..." es una nota de
    # envio, no parte del producto: se ignora para poder comparar.
    $t = $t -replace '\(?ENVIAD[OA]S?\s*EL.*$', ''
    $t = $t -replace '\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$', ''
    return $t
}

# ------------------------------------------------------------
#  Pares unicos de descripcion (Excel vs Odoo)
#  Junta las filas 'Descripcion' para ver de un vistazo que
#  textos no coinciden y a cuantos colegios afecta cada par.
# ------------------------------------------------------------
function Get-ParesDescripcion {
    param($Filas)

    $mapa = @{}
    $orden = New-Object System.Collections.Generic.List[string]

    foreach ($r in $Filas) {
        if ("$($r.Concepto)" -ne 'Descripcion') { continue }
        $clave = "$($r.Excel)" + [char]1 + "$($r.Odoo)"
        if (-not $mapa.ContainsKey($clave)) {
            $mapa[$clave] = [pscustomobject]@{
                Excel    = "$($r.Excel)"
                Odoo     = "$($r.Odoo)"
                Codigos  = (New-Object System.Collections.Generic.List[int])
                Escuelas = (New-Object System.Collections.Generic.List[string])
            }
            $orden.Add($clave)
        }
        $p = $mapa[$clave]
        if (-not $p.Escuelas.Contains("$($r.Escuela)")) { $p.Escuelas.Add("$($r.Escuela)") }
        $cod = 0
        [void][int]::TryParse("$($r.Codigo)", [ref]$cod)
        if ($cod -gt 0 -and -not $p.Codigos.Contains($cod)) { $p.Codigos.Add($cod) }
    }

    return @($orden | ForEach-Object { $mapa[$_] } | Sort-Object -Property `
            @{ Expression = { $_.Escuelas.Count }; Descending = $true }, @{ Expression = { $_.Excel } })
}

# ------------------------------------------------------------
#  Exportacion del informe
# ------------------------------------------------------------
function Export-InformeTexto {
    param($Resultado, [string]$Ruta)

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("COMPARACION DE REMITOS - SAE vs ODOO")
    [void]$sb.AppendLine(("Generado: {0}" -f (Get-Date).ToString("dd/MM/yyyy HH:mm")))
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("RESUMEN")
    [void]$sb.AppendLine(("  Establecimientos: {0}" -f $Resultado.Establecimientos))
    [void]$sb.AppendLine(("  Con diferencias:  {0}" -f $Resultado.ConDiferencias))
    [void]$sb.AppendLine(("  Sin diferencias:  {0}" -f $Resultado.SinDiferencias))
    [void]$sb.AppendLine(("  Sin nota en Odoo: {0}" -f $Resultado.SinNotaOdoo))
    [void]$sb.AppendLine(("  Solo en Odoo:     {0}" -f $Resultado.NotasSoloOdoo))
    [void]$sb.AppendLine(("  Dietas especiales: {0}" -f $Resultado.DietasEspeciales))
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("DETALLE")
    [void]$sb.AppendLine("Codigo`tEscuela`tSeccion`tConcepto`tExcel`tOdoo`tEstado")

    foreach ($r in $Resultado.Filas) {
        $campos = @($r.Codigo, $r.Escuela, $r.Seccion, $r.Concepto, $r.Excel, $r.Odoo, $r.Estado)
        $limpios = $campos | ForEach-Object { ("$_" -replace "`t", " " -replace "`r?`n", " ") }
        [void]$sb.AppendLine(($limpios -join "`t"))
    }

    $pares = @(Get-ParesDescripcion $Resultado.Filas)
    if ($pares.Count -gt 0) {
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("DESCRIPCIONES QUE NO COINCIDEN (pares distintos)")
        [void]$sb.AppendLine("Escuelas`tExcel (SAE)`tOdoo")
        foreach ($p in $pares) {
            $campos = @($p.Escuelas.Count, $p.Excel, $p.Odoo)
            $limpios = $campos | ForEach-Object { ("$_" -replace "`t", " " -replace "`r?`n", " ") }
            [void]$sb.AppendLine(($limpios -join "`t"))
        }
    }

    [System.IO.File]::WriteAllText($Ruta, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
    return $Ruta
}

function Export-InformeExcel {
    param($Resultado, [string]$Ruta)

    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false

    try {
        $wb = $xl.Workbooks.Add()
        while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }

        $ws = $wb.Worksheets.Item(1)
        $ws.Name = "Diferencias"

        # Se escribe TODO en una sola matriz (encabezado incluido).
        # Importante: PowerShell cachea la firma del setter COM Value2 segun el
        # primer uso; si primero se escribe un string, despues rechaza matrices.
        $filas = @($Resultado.Filas | ForEach-Object { $_ })
        $paresDesc = @(Get-ParesDescripcion $filas)
        $encabezado = @("Codigo", "Escuela", "Seccion", "Concepto", "Excel", "Odoo", "Estado")
        $total = $filas.Count + 1
        $matriz = New-Object 'object[,]' $total, 7
        for ($j = 0; $j -lt 7; $j++) { $matriz[0, $j] = $encabezado[$j] }
        for ($i = 0; $i -lt $filas.Count; $i++) {
            $r = $filas[$i]
            $fila = $i + 1
            $matriz[$fila, 0] = $r.Codigo
            $matriz[$fila, 1] = $r.Escuela
            $matriz[$fila, 2] = $r.Seccion
            $matriz[$fila, 3] = $r.Concepto
            $matriz[$fila, 4] = $r.Excel
            $matriz[$fila, 5] = $r.Odoo
            $matriz[$fila, 6] = $r.Estado
        }
        $ws.Range("A1").Resize($total, 7).Value2 = $matriz

        $ws.Range("A1:G1").Font.Bold = $true
        $ws.Range("A1:G1").Interior.Color = 12419407
        $ws.Range("A1:G1").HorizontalAlignment = -4108
        $ws.Rows.Item(1).RowHeight = 22

        $ws.Columns.Item(1).ColumnWidth = 8
        $ws.Columns.Item(2).ColumnWidth = 26
        $ws.Columns.Item(3).ColumnWidth = 18
        $ws.Columns.Item(4).ColumnWidth = 18
        $ws.Columns.Item(5).ColumnWidth = 46
        $ws.Columns.Item(6).ColumnWidth = 46
        $ws.Columns.Item(7).ColumnWidth = 16

        try { $ws.Range("A1:G1").AutoFilter() | Out-Null } catch { }
        try {
            $ws.Activate()
            $ws.Application.ActiveWindow.FreezePanes = $false
            $ws.Range("A2").Select() | Out-Null
            $ws.Application.ActiveWindow.FreezePanes = $true
        }
        catch { }

        # --- hoja resumen (tambien en una sola matriz) ---
        $rs = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws)
        $rs.Name = "Resumen"
        $datos = @(
            @("COMPARACION DE REMITOS - SAE vs ODOO", ""),
            @("Generado", (Get-Date).ToString("dd/MM/yyyy HH:mm")),
            @("", ""),
            @("Establecimientos", $Resultado.Establecimientos),
            @("Con diferencias", $Resultado.ConDiferencias),
            @("Sin diferencias", $Resultado.SinDiferencias),
            @("Sin nota en Odoo", $Resultado.SinNotaOdoo),
            @("Solo en Odoo", $Resultado.NotasSoloOdoo),
            @("Dietas especiales", $Resultado.DietasEspeciales),
            @("Pares de descripcion", $paresDesc.Count),
            @("Filas del informe", $Resultado.TotalFilas)
        )
        $matrizResumen = New-Object 'object[,]' $datos.Count, 2
        for ($i = 0; $i -lt $datos.Count; $i++) {
            $matrizResumen[$i, 0] = $datos[$i][0]
            $matrizResumen[$i, 1] = $datos[$i][1]
        }
        $rs.Range("A1").Resize($datos.Count, 2).Value2 = $matrizResumen

        $rs.Range("A1").Font.Bold = $true
        $rs.Range("A1").Font.Size = 13
        $rs.Columns.Item(1).ColumnWidth = 26
        $rs.Columns.Item(2).ColumnWidth = 22

        # --- hoja Descripciones (pares unicos, ordenados por escuelas afectadas) ---
        $ds = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws)
        $ds.Name = "Descripciones"

        $enc2 = @("Descripcion en Excel (SAE)", "Descripcion en Odoo", "Escuelas", "Escuelas afectadas")
        $total2 = $paresDesc.Count + 1
        $matriz2 = New-Object 'object[,]' $total2, 4
        for ($j = 0; $j -lt 4; $j++) { $matriz2[0, $j] = $enc2[$j] }
        for ($i = 0; $i -lt $paresDesc.Count; $i++) {
            $p = $paresDesc[$i]
            $matriz2[($i + 1), 0] = $p.Excel
            $matriz2[($i + 1), 1] = $p.Odoo
            $matriz2[($i + 1), 2] = $p.Escuelas.Count
            $matriz2[($i + 1), 3] = ($p.Escuelas -join "; ")
        }
        $ds.Range("A1").Resize($total2, 4).Value2 = $matriz2

        $ds.Range("A1:D1").Font.Bold = $true
        $ds.Range("A1:D1").Interior.Color = 12419407
        $ds.Range("A1:D1").HorizontalAlignment = -4108
        $ds.Rows.Item(1).RowHeight = 22
        $ds.Columns.Item(1).ColumnWidth = 42
        $ds.Columns.Item(2).ColumnWidth = 42
        $ds.Columns.Item(3).ColumnWidth = 10
        $ds.Columns.Item(4).ColumnWidth = 60
        try { $ds.Range("A2:D$total2").VerticalAlignment = -4160 } catch { }
        try { $ds.Range("C2:C$total2").HorizontalAlignment = -4108 } catch { }
        try { $ds.Range("A1:D1").AutoFilter() | Out-Null } catch { }

        try { $ws.Activate() } catch { }

        # Se guarda en una carpeta local (temp) y despues se copia al destino.
        # Guardar directo en una carpeta de OneDrive puede devolver un error COM
        # aunque el archivo se cree igual (carpeta sincronizada / Files On-Demand).
        $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("ComparadorRemitos_" + [guid]::NewGuid().ToString("N") + ".xlsx")
        $wb.SaveAs($temp, 51)
        $wb.Close($false)
    }
    finally {
        try { $xl.Quit() } catch { }
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch { }
    }

    $carpeta = Split-Path -Parent $Ruta
    if ($carpeta -ne '' -and -not (Test-Path -LiteralPath $carpeta)) {
        New-Item -ItemType Directory -Force -Path $carpeta | Out-Null
    }
    Copy-Item -LiteralPath $temp -Destination $Ruta -Force
    Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue

    return $Ruta
}
