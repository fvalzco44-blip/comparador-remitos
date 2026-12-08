# ============================================================
#  PdfText.ps1  -  Extraccion y lectura de remitos desde PDF
#  Usa PdfExtractor.ps1 (extractor de bajo nivel) como motor.
# ============================================================

$script:AppDir = $PSScriptRoot

# --- preparar el extractor una sola vez ---------------------
if (-not $script:PdfExtractorBlock) {
    $extractor = Join-Path $script:AppDir "PdfExtractor.ps1"
    if (-not (Test-Path $extractor)) {
        throw "No se encuentra el archivo PdfExtractor.ps1 en $($script:AppDir)"
    }
    $src = [System.IO.File]::ReadAllText($extractor, [System.Text.Encoding]::UTF8)
    $src = $src.TrimStart([char]0xFEFF)
    # quitar el bloque param(...) del script original
    $src = [regex]::Replace($src, '(?s)^\s*param\s*\(.*?\r?\n\)\s*\r?\n', '')
    $encabezado = "param([string]`$Pdf,[string]`$Out,[int]`$MaxPages=0)`r`n"
    $script:PdfExtractorBlock = [scriptblock]::Create($encabezado + $src)
}

# ------------------------------------------------------------
#  Extrae las lineas crudas del PDF (formato del extractor)
# ------------------------------------------------------------
function Get-PdfRawLines {
    param(
        [Parameter(Mandatory = $true)][string]$Pdf,
        [int]$MaxPages = 0
    )
    $tmp = Join-Path $env:TEMP ("cmp_pdf_" + [guid]::NewGuid().ToString("N") + ".txt")
    try {
        & $script:PdfExtractorBlock -Pdf $Pdf -Out $tmp -MaxPages $MaxPages 6>$null | Out-Null
        if (-not (Test-Path $tmp)) { throw "No se pudo extraer texto del PDF: $Pdf" }
        return [System.IO.File]::ReadAllLines($tmp, [System.Text.Encoding]::UTF8)
    }
    finally {
        Remove-Item $tmp -Force -ErrorAction SilentlyContinue
    }
}

# ------------------------------------------------------------
#  Convierte lineas crudas en paginas con coordenadas
# ------------------------------------------------------------
function ConvertTo-PdfPages {
    param([string[]]$Lines)

    $paginas = New-Object System.Collections.Generic.List[object]
    $actual = $null

    foreach ($ln in $Lines) {
        if ($ln -match '^===== PAGE (\d+)') {
            $actual = [pscustomobject]@{
                Page  = [int]$Matches[1]
                Items = (New-Object System.Collections.Generic.List[object])
            }
            $paginas.Add($actual)
            continue
        }
        if ($null -eq $actual) { continue }
        if ($ln -match '^\[(VISIBLE|BLANCO)\]\s+y=\s*([-\d.,]+)\s+x=\s*([-\d.,]+)\s+::\s*(.*)$') {
            if ($Matches[1] -eq 'BLANCO') { continue }
            $txt = $Matches[4].Trim()
            if ($txt -eq '') { continue }
            $y = ConvertTo-Numero ($Matches[2] -replace '\.', '' -replace ',', '.')
            $x = ConvertTo-Numero ($Matches[3] -replace '\.', '' -replace ',', '.')
            if ($null -eq $y) { $y = 0.0 }
            if ($null -eq $x) { $x = 0.0 }
            $actual.Items.Add([pscustomobject]@{ Y = $y; X = $x; Text = $txt })
        }
    }
    return $paginas
}

# ------------------------------------------------------------
#  Regex de producto:  cantidad [ / cantidad2 ] unidad [ / unidad2 ] descripcion
# ------------------------------------------------------------
$script:UnidadRx = 'Unidades|Unidad|Unid\.?|Un\.?|Kg\.?|Kilos?|Kgr?s?\.?|Lts?\.?|Litros?|L\.?|Grs?\.?|Gramos?|Ml\.?|ml'
$script:ProdRx = "^(?<c1>[\d.,]+)(?:\s*/\s*(?<c2>[\d.,]+))?\s*(?<u1>$($script:UnidadRx))?\s*(?:/\s*(?<u2>$($script:UnidadRx)))?\s*(?<desc>.*)$"

# ------------------------------------------------------------
#  Convierte una pagina en una nota de remito
# ------------------------------------------------------------
function ConvertTo-Nota {
    param($Pagina)

    $items = $Pagina.Items
    if ($items.Count -lt 3) { return $null }

    $nota = [pscustomobject]@{
        Pagina      = $Pagina.Page
        Archivo     = ""
        Fecha       = ""
        Escuela     = ""
        Direccion   = ""
        Ruta        = ""
        DmcLabel    = ""
        CuposDMC    = $null
        Tipo        = ""
        CuposTipo   = $null
        G1          = (New-Object System.Collections.Generic.List[object])
        G2          = (New-Object System.Collections.Generic.List[object])
        EsPrincipal = $true
        Etiqueta    = ""
    }

    # --- encabezado ---
    $idxInicio = 0
    if ($items[0].Text -match '^(\d{1,2}\s+\d{1,2}\s+\d{4}|\d{4}\s+\d{4})$') {
        $nota.Fecha = $items[0].Text
        $idxInicio = 1
    }
    if ($items.Count -gt $idxInicio) { $nota.Escuela = $items[$idxInicio].Text }
    if ($items.Count -gt ($idxInicio + 1)) { $nota.Direccion = $items[$idxInicio + 1].Text }
    if ($items.Count -gt ($idxInicio + 2)) { $nota.Ruta = $items[$idxInicio + 2].Text }

    # --- buscar donde empieza el cuerpo ---
    $inicioCuerpo = $items.Count
    for ($i = $idxInicio + 1; $i -lt $items.Count; $i++) {
        $t = $items[$i].Text
        if ($t -match '^CUPOS\b') { $inicioCuerpo = $i; break }
        $m = [regex]::Match($t, $script:ProdRx, 'IgnoreCase')
        if ($m.Success -and $m.Groups['c1'].Value -ne '' -and $m.Groups['u1'].Value -ne '') {
            $inicioCuerpo = $i; break
        }
    }

    # --- separacion tipica entre lineas de producto (para continuaciones) ---
    $gaps = New-Object System.Collections.Generic.List[double]
    $ultimoY = $null
    for ($i = $inicioCuerpo; $i -lt $items.Count; $i++) {
        $t = $items[$i].Text
        $m = [regex]::Match($t, $script:ProdRx, 'IgnoreCase')
        if ($m.Success -and $m.Groups['u1'].Value -ne '') {
            if ($null -ne $ultimoY) {
                $g = [Math]::Abs($items[$i].Y - $ultimoY)
                if ($g -gt 0.5 -and $g -lt 400) { $gaps.Add($g) }
            }
            $ultimoY = $items[$i].Y
        }
    }
    $gapTipico = 24.0
    if ($gaps.Count -ge 2) {
        $ordenados = $gaps | Sort-Object
        $gapTipico = $ordenados[[int][Math]::Floor($ordenados.Count / 2)]
    }
    $umbralCont = [Math]::Max(2.0, $gapTipico * 0.72)

    # --- recorrer el cuerpo ---
    $modo = "g1"
    $ultimo = $null
    $prevY = $null

    for ($i = $inicioCuerpo; $i -lt $items.Count; $i++) {
        $t = $items[$i].Text
        $y = $items[$i].Y
        $gap = if ($null -ne $prevY) { [Math]::Abs($y - $prevY) } else { 999 }
        $prevY = $y

        # linea de cupos DMC
        if ($t -match '^CUPOS\s+DMC\b') {
            $mnum = [regex]::Match($t, '([\d.,]+)\s*$')
            if ($mnum.Success) { $nota.CuposDMC = ConvertTo-Numero $mnum.Groups[1].Value }
            $nota.DmcLabel = ($t -replace '\s*[\d.,]+\s*$', '').Trim()
            $modo = "g2"
            $ultimo = $null
            continue
        }
        # linea de cupos del tipo
        if ($t -match '^CUPOS\b') {
            $mnum = [regex]::Match($t, '([\d.,]+)\s*$')
            if ($mnum.Success) { $nota.CuposTipo = ConvertTo-Numero $mnum.Groups[1].Value }
            $nota.Tipo = ($t -replace '^CUPOS\s*', '' -replace '\s*[\d.,]+\s*$', '').Trim()
            $ultimo = $null
            continue
        }
        # lineas de detalle que no son productos (empiezan con punto): se ignoran
        if ($t.StartsWith(".")) { continue }

        # ingredientes ("- Masa de Tarta", "-Pan negro"): se agregan a la
        # descripcion del producto anterior para mostrar la descripcion completa
        if ($t.StartsWith("-")) {
            if ($null -ne $ultimo) {
                $ing = ($t -replace '^-\s*', '').Trim()
                if ($ing -ne '') {
                    $ultimo.Producto = ($ultimo.Producto + " - " + $ing).Trim()
                }
            }
            continue
        }

        # continuacion de la descripcion anterior
        if ($gap -lt $umbralCont -and $null -ne $ultimo) {
            $ultimo.Producto = ($ultimo.Producto + " " + $t).Trim()
            continue
        }

        # producto
        $m = [regex]::Match($t, $script:ProdRx, 'IgnoreCase')
        $item = $null
        if ($m.Success -and $m.Groups['c1'].Value -ne '') {
            $item = [pscustomobject]@{
                Cantidad  = $m.Groups['c1'].Value
                Cantidad2 = $m.Groups['c2'].Value
                Unidad    = $m.Groups['u1'].Value
                Unidad2   = $m.Groups['u2'].Value
                Producto  = $m.Groups['desc'].Value.Trim()
            }
        }
        else {
            $item = [pscustomobject]@{
                Cantidad  = ""
                Cantidad2 = ""
                Unidad    = ""
                Unidad2   = ""
                Producto  = $t
            }
        }
        # se ignoran las lineas sin descripcion (no son productos comparables)
        $prod = "$($item.Producto)".Trim()
        if ($prod -eq '') { continue }
        if ($prod -notmatch '[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]') { continue }
        if ($modo -eq "g1") { $nota.G1.Add($item) } else { $nota.G2.Add($item) }
        $ultimo = $item
    }

    # --- clasificacion ---
    $tipoNorm = (Remove-Diacritics $nota.Tipo).ToUpperInvariant().Trim()
    $dmcNorm = (Remove-Diacritics $nota.DmcLabel).ToUpperInvariant().Trim()
    $tiposValidos = @('', 'DMC', 'VIANDA', 'COMEDOR', 'LISTO CONSUMO', 'SAM LANUS')
    $especial = $false
    if ($tipoNorm -notin $tiposValidos) { $especial = $true }
    if ($dmcNorm -ne 'CUPOS DMC' -and $dmcNorm -ne '') { $especial = $true }
    $nota.EsPrincipal = -not $especial
    $nota.Etiqueta = if ($dmcNorm -ne 'CUPOS DMC' -and $dmcNorm -ne '') { $nota.DmcLabel } else { $nota.Tipo }

    return $nota
}

# ------------------------------------------------------------
#  Lee todas las notas de un PDF (una por pagina)
# ------------------------------------------------------------
function Get-NotasDesdePdf {
    param([Parameter(Mandatory = $true)][string]$Pdf)

    $lineas = Get-PdfRawLines -Pdf $Pdf
    $paginas = ConvertTo-PdfPages -Lines $lineas
    $notas = New-Object System.Collections.Generic.List[object]
    foreach ($p in $paginas) {
        $n = ConvertTo-Nota -Pagina $p
        if ($null -ne $n -and $n.Escuela -ne '') { $notas.Add($n) }
    }
    return $notas
}

# ------------------------------------------------------------
#  Quita las copias repetidas (el PDF de Odoo imprime 3 veces)
# ------------------------------------------------------------
function Get-NotasUnicas {
    param($Notas)

    $vistas = @{}
    $unicas = New-Object System.Collections.Generic.List[object]
    foreach ($n in $Notas) {
        $firmaProductos = ""
        foreach ($g in @($n.G1, $n.G2)) {
            foreach ($it in $g) { $firmaProductos += "$($it.Cantidad)|$($it.Cantidad2)|$($it.Unidad)|$($it.Unidad2)|$($it.Producto);" }
        }
        $clave = "$($n.Escuela)|$($n.Direccion)|$($n.DmcLabel)|$($n.CuposDMC)|$($n.Tipo)|$($n.CuposTipo)|$firmaProductos"
        if ($vistas.ContainsKey($clave)) { continue }
        $vistas[$clave] = 1
        $unicas.Add($n)
    }
    return $unicas
}
