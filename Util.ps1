# ============================================================
#  Util.ps1  -  Funciones de texto, numeros y unidades
# ============================================================

# --- repara texto con acentos mal codificados ----------------
# Algunos Excel/PDF guardan el texto como UTF-8 pero se lee como Latin-1
# y queda "PerA3n" en lugar de "Peron" con acento. Si detectamos ese patron,
# reinterpretamos los bytes como UTF-8.
function Repair-Mojibake {
    param([string]$Texto)
    if ([string]::IsNullOrEmpty($Texto)) { return "" }
    $s = $Texto
    for ($i = 0; $i -lt 2; $i++) {
        if ($s -notmatch '[\u00C2\u00C3][\u0080-\u00BF]') { break }
        try {
            $bytes = [System.Text.Encoding]::GetEncoding(28591).GetBytes($s)
            $utf8 = New-Object System.Text.UTF8Encoding($false, $true)
            $s = $utf8.GetString($bytes)
        }
        catch { break }
    }
    return $s
}

# --- quita acentos y diacriticos ----------------------------
function Remove-Diacritics {
    param([string]$Texto)
    if ([string]::IsNullOrEmpty($Texto)) { return "" }
    $descompuesto = $Texto.Normalize([System.Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $descompuesto.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }
    return $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
}

# --- texto normalizado para comparar (mayusculas, sin acentos) ---
function Get-TextoNorm {
    param([string]$Texto)
    $n = (Remove-Diacritics (Repair-Mojibake $Texto)).ToUpperInvariant()
    $n = $n -replace '[^A-Z0-9]+', ' '
    return ($n -replace '\s+', ' ').Trim()
}

# --- direccion normalizada (calle + localidad) ----------------
function Get-DireccionNorm {
    param([string]$Texto)
    return (Get-TextoNorm $Texto)
}

# --- fecha canonica AAAA-MM-DD --------------------------------
# El PDF usa "DD MM AAAA" (orden dmy) y el Excel "M/D/AAAA" (orden mdy).
function Get-FechaCanonica {
    param([string]$Texto, [string]$Orden = 'dmy')
    $s = "$Texto".Trim()
    if ($s -eq '') { return '' }
    $m = [regex]::Match($s, '^(\d{1,4})[\s/.\-]+(\d{1,2})[\s/.\-]+(\d{1,4})$')
    if (-not $m.Success) { return (Get-TextoNorm $s) }
    $a = [int]$m.Groups[1].Value
    $b = [int]$m.Groups[2].Value
    $c = [int]$m.Groups[3].Value
    if ($m.Groups[1].Value.Length -eq 4) {
        $anio = $a; $mes = $b; $dia = $c
    }
    else {
        $anio = if ($m.Groups[3].Value.Length -le 2) { 2000 + $c } else { $c }
        if ($Orden -eq 'mdy') { $mes = $a; $dia = $b }
        else { $dia = $a; $mes = $b }
    }
    if (-not ($mes -ge 1 -and $mes -le 12 -and $dia -ge 1 -and $dia -le 31)) { return (Get-TextoNorm $s) }
    return ('{0:D4}-{1:D2}-{2:D2}' -f $anio, $mes, $dia)
}

# --- palabras significativas ---------------------------------
function Get-Palabras {
    param([string]$Texto)
    $vacias = @('DE', 'DEL', 'LA', 'EL', 'LOS', 'LAS', 'Y', 'O', 'CON', 'POR', 'PARA',
        'AL', 'EN', 'UN', 'UNA', 'UNOS', 'UNAS', 'COMPUESTA', 'COMPUESTO', 'ENVIADO',
        'ENVIADA', 'GR', 'GRS', 'GRAMOS', 'S', 'A', 'E')
    $norm = Get-TextoNorm $Texto
    if ($norm -eq '') { return @() }
    $res = New-Object System.Collections.Generic.List[string]
    foreach ($p in ($norm -split ' ')) {
        if ($p -eq '') { continue }
        if ($vacias -contains $p) { continue }
        $res.Add($p)
    }
    return $res.ToArray()
}

# --- numero en formato local (1.390,50) ----------------------
function ConvertTo-Numero {
    param($Valor)
    if ($null -eq $Valor) { return $null }
    if ($Valor -is [double]) { return [double]$Valor }
    if ($Valor -is [int] -or $Valor -is [long] -or $Valor -is [decimal]) { return [double]$Valor }
    $t = "$Valor".Trim()
    if ($t -eq '') { return $null }
    $t = $t -replace '\s', ''
    if ($t -notmatch '^[-+]?[\d.,]+$') { return $null }

    $ultimoPunto = $t.LastIndexOf('.')
    $ultimaComa = $t.LastIndexOf(',')
    if ($ultimoPunto -ge 0 -and $ultimaComa -ge 0) {
        if ($ultimaComa -gt $ultimoPunto) {
            $t = $t -replace '\.', '' -replace ',', '.'
        }
        else {
            $t = $t -replace ',', ''
        }
    }
    elseif ($ultimaComa -ge 0) {
        $t = $t -replace ',', '.'
    }
    elseif ($ultimoPunto -ge 0) {
        # formato local: el punto es separador de miles
        $t = $t -replace '\.', ''
    }

    $n = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float,
            [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
        return $n
    }
    return $null
}

# --- cantidad simple o compuesta (kg/un) ---------------------
function Get-CantidadPar {
    param($Valor)
    $res = [pscustomobject]@{ A = $null; B = $null; Texto = "" }
    if ($null -eq $Valor) { return $res }
    if ($Valor -is [double] -or $Valor -is [int] -or $Valor -is [decimal]) {
        $res.A = [double]$Valor
        $res.Texto = (Format-Numero $res.A)
        return $res
    }
    $t = "$Valor".Trim()
    $res.Texto = $t
    if ($t -eq '') { return $res }
    $partes = $t -split '/'
    if ($partes.Count -ge 1) { $res.A = ConvertTo-Numero $partes[0] }
    if ($partes.Count -ge 2) { $res.B = ConvertTo-Numero $partes[1] }
    return $res
}

# --- formato de numero para mostrar --------------------------
function Format-Numero {
    param($n)
    if ($null -eq $n) { return "" }
    return ([double]$n).ToString("0.###", [System.Globalization.CultureInfo]::GetCultureInfo('es-AR'))
}

function Test-NumeroIgual {
    param($A, $B)
    if ($null -eq $A -and $null -eq $B) { return $true }
    if ($null -eq $A -or $null -eq $B) { return $false }
    # tolerancia: absorbe el redondeo a 2 decimales con que se imprimen los remitos
    return ([Math]::Abs([double]$A - [double]$B) -le 0.0051)
}

function Test-CantidadIgual {
    param($Excel, $Odoo)
    $a = Get-CantidadPar $Excel
    $b = Get-CantidadPar $Odoo
    if (-not (Test-NumeroIgual $a.A $b.A)) { return $false }
    if (-not (Test-NumeroIgual $a.B $b.B)) { return $false }
    return $true
}

# --- cantidad de un item (el Excel puede traer "kg/un" todo en Cantidad) ---
function Get-CantidadItem {
    param($Item)
    $a = $null
    $b = $null
    $valor = $Item.Cantidad
    if ($valor -is [double] -or $valor -is [int] -or $valor -is [long] -or $valor -is [decimal]) {
        $a = [double]$valor
    }
    else {
        $t = "$valor".Trim()
        if ($t -ne '') {
            $partes = $t -split '/'
            $a = ConvertTo-Numero $partes[0]
            if ($partes.Count -ge 2) { $b = ConvertTo-Numero $partes[1] }
        }
    }
    $t2 = "$($Item.Cantidad2)".Trim()
    if ($t2 -ne '') {
        $v2 = ConvertTo-Numero $t2
        if ($null -eq $b) { $b = $v2 }
    }
    return [pscustomobject]@{ A = $a; B = $b }
}

function Test-CantidadItemIgual {
    param($ItemExcel, $ItemOdoo)
    $a = Get-CantidadItem $ItemExcel
    $b = Get-CantidadItem $ItemOdoo

    # Cantidades compuestas: "19,53/279" y "279/19,530" son la misma
    # cantidad con las partes en otro orden (Kg/Un vs Un/Kg). Se
    # comparan como multiconjunto, sin importar el orden.
    $pa = @()
    $pb = @()
    if ($null -ne $a.A) { $pa += $a.A }
    if ($null -ne $a.B) { $pa += $a.B }
    if ($null -ne $b.A) { $pb += $b.A }
    if ($null -ne $b.B) { $pb += $b.B }
    if ($pa.Count -ne $pb.Count) { return $false }
    if ($pa.Count -eq 0) { return $true }

    $usados = @{}
    foreach ($x in $pa) {
        $hallado = $false
        for ($j = 0; $j -lt $pb.Count; $j++) {
            if ($usados.ContainsKey($j)) { continue }
            if (Test-NumeroIgual $x $pb[$j]) {
                $usados[$j] = $true
                $hallado = $true
                break
            }
        }
        if (-not $hallado) { return $false }
    }
    return $true
}

# --- unidades de medida --------------------------------------
function Get-UnidadNorm {
    param([string]$Unidad)
    if ([string]::IsNullOrWhiteSpace($Unidad)) { return "" }
    $u = (Remove-Diacritics $Unidad).ToUpperInvariant().Trim()
    if ($u -eq '.' -or $u -eq '-') { return "" }
    $u = $u -replace '\s', ''
    $partes = $u -split '/'
    $salida = New-Object System.Collections.Generic.List[string]
    foreach ($p in $partes) {
        $p2 = $p.TrimEnd('.')
        if ($p2 -match '^UN(IDADE)?S?$' -or $p2 -eq 'UNID') { $salida.Add('UN') }
        elseif ($p2 -match '^K(G|ILOS?|GR?S?)$') { $salida.Add('KG') }
        elseif ($p2 -match '^(L|LT|LTS|LITROS?|LITRO)$') { $salida.Add('L') }
        elseif ($p2 -match '^(GR|GRS|GRAMOS?)$') { $salida.Add('GR') }
        elseif ($p2 -eq '') { }
        else { $salida.Add($p2) }
    }
    $ordenada = @($salida | Sort-Object)
    return ($ordenada -join '/')
}

function Get-UnidadTexto {
    param($Item)
    $u1 = $Item.Unidad
    $u2 = $Item.Unidad2
    if ("$u2".Trim() -ne '') { return ("$u1/$u2") }
    return "$u1"
}

# --- nombre de escuela ---------------------------------------
function Get-NombreClave {
    param([string]$Nombre)
    return (Get-TextoNorm $Nombre)
}

function Get-NombreSinParentesis {
    param([string]$Nombre)
    $n = Get-NombreClave $Nombre
    $n = $n -replace '\(.*?\)', ' '
    return ($n -replace '\s+', ' ').Trim()
}

# --- similitud entre dos descripciones ------------------------
function Get-SimilitudProducto {
    param([string]$A, [string]$B)
    $pa = Get-Palabras $A
    $pb = Get-Palabras $B
    if ($pa.Count -eq 0 -or $pb.Count -eq 0) { return 0.0 }

    $sa = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($x in $pa) { [void]$sa.Add($x) }
    $sb = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($x in $pb) { [void]$sb.Add($x) }

    $inter = 0
    $fuerte = $false
    foreach ($x in $sa) {
        if ($sb.Contains($x)) {
            $inter++
            if ($x.Length -ge 4 -and $x -notmatch '^\d+$') { $fuerte = $true }
        }
    }
    if ($inter -eq 0 -or -not $fuerte) { return 0.0 }

    $menor = [Math]::Min($sa.Count, $sb.Count)
    return ($inter / [double]$menor)
}

# Clave estable para emparejar productos cortos (Ajo) y singular/plural
# (Huevo / Huevos). La similitud normal no empareja palabras de 3 letras
# ni variantes de numero, y eso generaba falsos "falta en ambos lados".
function Get-ClaveEmparejeProducto {
    param([string]$Texto)
    $partes = @()
    foreach ($p in @(Get-Palabras $Texto)) {
        $q = "$p"
        if ($q.Length -gt 3 -and $q.EndsWith('S')) { $q = $q.Substring(0, $q.Length - 1) }
        if ($q -ne '') { $partes += $q }
    }
    return ($partes -join ' ')
}

# --- clave para ordenar nombres de colegios (JI 911, EP 41, ES 4...) ---
function Get-ClaveOrden {
    param([string]$Texto)
    $t = (Remove-Diacritics "$Texto").ToUpperInvariant().Trim()
    $t = [regex]::Replace($t, '\d+', { param($m) $m.Value.PadLeft(8, '0') })
    return $t
}
