param(
    [Parameter(Mandatory=$true)][string]$Pdf,
    [Parameter(Mandatory=$true)][string]$Out,
    [int]$MaxPages = 0
)
$ErrorActionPreference = "Stop"
$latin = [System.Text.Encoding]::GetEncoding(28591)

$bytes = [System.IO.File]::ReadAllBytes($Pdf)
$s = $latin.GetString($bytes)

function Inflate([byte[]]$data) {
    foreach ($skip in @(2,0)) {
        try {
            if ($data.Length -le $skip) { continue }
            $ms = New-Object System.IO.MemoryStream(,$data[$skip..($data.Length-1)])
            $ds = New-Object System.IO.Compression.DeflateStream($ms, [System.IO.Compression.CompressionMode]::Decompress)
            $out = New-Object System.IO.MemoryStream
            $ds.CopyTo($out); $ds.Dispose(); $ms.Dispose()
            return $out.ToArray()
        } catch {}
    }
    return $null
}

# ---------- cargar objetos ----------
$objs = @{}
$streams = @{}
$rxObj = [regex]'(?m)^(\d+)\s+0\s+obj\b'
foreach ($m in $rxObj.Matches($s)) {
    $num = [int]$m.Groups[1].Value
    $start = $m.Index + $m.Length
    $endObj = $s.IndexOf("endobj", $start, [System.StringComparison]::Ordinal)
    if ($endObj -lt 0) { continue }
    $chunk = $s.Substring($start, $endObj - $start)
    $objs[$num] = $chunk
    $sIdx = $chunk.IndexOf("stream")
    if ($sIdx -ge 0) {
        $dStart = $start + $sIdx + 6
        if ($s[$dStart] -eq "`r") { $dStart++ }
        if ($s[$dStart] -eq "`n") { $dStart++ }
        $dEnd = $s.IndexOf("endstream", $dStart, [System.StringComparison]::Ordinal)
        if ($dEnd -gt $dStart) { $streams[$num] = $s.Substring($dStart, $dEnd - $dStart) }
    }
}
Write-Host ("Objetos directos: " + $objs.Count)

# ---------- expandir ObjStm ----------
$objstmCount = 0
foreach ($k in @($objs.Keys)) {
    if ($objs[$k] -notmatch '/Type\s*/ObjStm') { continue }
    $objstmCount++
    $dictTxt = $objs[$k]
    $mN = [regex]::Match($dictTxt, '/N\s+(\d+)')
    $mF = [regex]::Match($dictTxt, '/First\s+(\d+)')
    if (-not $mN.Success -or -not $mF.Success) { continue }
    $N = [int]$mN.Groups[1].Value; $First = [int]$mF.Groups[1].Value
    $raw = $latin.GetBytes($streams[$k])
    $inf = if ($dictTxt -match '/FlateDecode') { Inflate $raw } else { $raw }
    if ($null -eq $inf) { continue }
    $txt = $latin.GetString($inf)
    $header = $txt.Substring(0, [Math]::Min($First, $txt.Length))
    $body = $txt.Substring([Math]::Min($First, $txt.Length))
    $nums = [regex]::Matches($header, '(\d+)\s+(\d+)')
    $offs = @()
    for ($i = 0; $i -lt $nums.Count; $i++) {
        $offs += [pscustomobject]@{ Num = [int]$nums[$i].Groups[1].Value; Off = [int]$nums[$i].Groups[2].Value }
    }
    for ($i = 0; $i -lt $offs.Count; $i++) {
        $st = $offs[$i].Off
        $en = if ($i -lt $offs.Count-1) { $offs[$i+1].Off } else { $body.Length }
        if ($st -ge $body.Length) { continue }
        if ($en -gt $body.Length) { $en = $body.Length }
        $on = $offs[$i].Num
        if (-not $objs.ContainsKey($on)) { $objs[$on] = $body.Substring($st, $en - $st) }
    }
}
Write-Host ("ObjStm expandidos: " + $objstmCount + "  objetos totales: " + $objs.Count)

function Get-Stream([int]$num) {
    if (-not $streams.ContainsKey($num)) { return $null }
    $dict = $objs[$num]
    $raw = $latin.GetBytes($streams[$num])
    if ($dict -match '/FlateDecode') {
        $inf = Inflate $raw
        if ($null -eq $inf) { return $null }
        return $latin.GetString($inf)
    }
    return $streams[$num]
}

function Resolve([string]$val) {
    $m = [regex]::Match($val, '^\s*(\d+)\s+0\s+R')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    return -1
}

function Get-DictBody([int]$num) {
    $o = $objs[$num]
    if ($null -eq $o) { return "" }
    $sIdx = $o.IndexOf("stream")
    if ($sIdx -ge 0) { return $o.Substring(0, $sIdx) }
    return $o
}

# ---------- ToUnicode ----------
$cmapCache = @{}
function Get-ToUnicode([int]$fontNum) {
    if ($cmapCache.ContainsKey($fontNum)) { return $cmapCache[$fontNum] }
    $map = @{}
    $dict = Get-DictBody $fontNum
    $m = [regex]::Match($dict, '/ToUnicode\s+(\d+)\s+0\s+R')
    if ($m.Success) {
        $cm = Get-Stream ([int]$m.Groups[1].Value)
        if ($cm) {
            foreach ($blk in [regex]::Matches($cm, '(?s)beginbfchar(.*?)endbfchar')) {
                foreach ($pair in [regex]::Matches($blk.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>')) {
                    $code = [Convert]::ToInt32($pair.Groups[1].Value, 16)
                    $hex = $pair.Groups[2].Value
                    $sb = New-Object System.Text.StringBuilder
                    for ($i = 0; $i + 3 -lt $hex.Length + 1; $i += 4) {
                        if ($i + 4 -le $hex.Length) {
                            $cp = [Convert]::ToInt32($hex.Substring($i,4), 16)
                            [void]$sb.Append([char]$cp)
                        }
                    }
                    $map[$code] = $sb.ToString()
                }
            }
            foreach ($blk in [regex]::Matches($cm, '(?s)beginbfrange(.*?)endbfrange')) {
                $bodyTxt = $blk.Groups[1].Value
                foreach ($tri in [regex]::Matches($bodyTxt, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>')) {
                    $a = [Convert]::ToInt32($tri.Groups[1].Value,16)
                    $b = [Convert]::ToInt32($tri.Groups[2].Value,16)
                    $c = [Convert]::ToInt32($tri.Groups[3].Value,16)
                    for ($x = $a; $x -le $b -and ($x - $a) -lt 65536; $x++) { $map[$x] = [string][char]($c + ($x - $a)) }
                }
                foreach ($arr in [regex]::Matches($bodyTxt, '(?s)<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[(.*?)\]')) {
                    $a = [Convert]::ToInt32($arr.Groups[1].Value,16)
                    $items = [regex]::Matches($arr.Groups[3].Value, '<([0-9A-Fa-f]+)>')
                    for ($i = 0; $i -lt $items.Count; $i++) {
                        $hex = $items[$i].Groups[1].Value
                        $sb = New-Object System.Text.StringBuilder
                        for ($j = 0; $j + 4 -le $hex.Length; $j += 4) { [void]$sb.Append([char][Convert]::ToInt32($hex.Substring($j,4),16)) }
                        $map[$a + $i] = $sb.ToString()
                    }
                }
            }
        }
    }
    $cmapCache[$fontNum] = $map
    return $map
}

# ---------- paginas en orden ----------
$pageObjs = New-Object System.Collections.Generic.List[int]
function Walk-Pages([int]$num) {
    $dict = Get-DictBody $num
    if ($dict -match '/Type\s*/Pages') {
        $mk = [regex]::Match($dict, '(?s)/Kids\s*\[(.*?)\]')
        if ($mk.Success) {
            foreach ($r in [regex]::Matches($mk.Groups[1].Value, '(\d+)\s+0\s+R')) { Walk-Pages ([int]$r.Groups[1].Value) }
        }
    } elseif ($dict -match '/Type\s*/Page[^s]') {
        $pageObjs.Add($num)
    }
}
$root = -1
foreach ($k in $objs.Keys) { if ($objs[$k] -match '/Type\s*/Catalog') { $root = $k; break } }
if ($root -ge 0) {
    $pagesRef = [regex]::Match((Get-DictBody $root), '/Pages\s+(\d+)\s+0\s+R')
    if ($pagesRef.Success) { Walk-Pages ([int]$pagesRef.Groups[1].Value) }
}
if ($pageObjs.Count -eq 0) {
    foreach ($k in ($objs.Keys | Sort-Object)) { if ((Get-DictBody $k) -match '/Type\s*/Page[^s]') { $pageObjs.Add($k) } }
}
Write-Host ("Paginas: " + $pageObjs.Count)

# ---------- tokenizer ----------
function Unescape([string]$raw) {
    $sb = New-Object System.Text.StringBuilder
    $i = 0
    while ($i -lt $raw.Length) {
        $ch = $raw[$i]
        if ($ch -ne '\') { [void]$sb.Append($ch); $i++; continue }
        $i++
        if ($i -ge $raw.Length) { break }
        $n = $raw[$i]
        switch ($n) {
            'n' { [void]$sb.Append("`n"); $i++ }
            'r' { [void]$sb.Append("`r"); $i++ }
            't' { [void]$sb.Append("`t"); $i++ }
            'b' { [void]$sb.Append([char]8); $i++ }
            'f' { [void]$sb.Append([char]12); $i++ }
            '(' { [void]$sb.Append('('); $i++ }
            ')' { [void]$sb.Append(')'); $i++ }
            '\' { [void]$sb.Append('\'); $i++ }
            default {
                if ($n -ge '0' -and $n -le '7') {
                    $oct = ""
                    $j = 0
                    while ($j -lt 3 -and $i -lt $raw.Length -and $raw[$i] -ge '0' -and $raw[$i] -le '7') { $oct += $raw[$i]; $i++; $j++ }
                    [void]$sb.Append([char][Convert]::ToInt32($oct,8))
                } else { [void]$sb.Append($n); $i++ }
            }
        }
    }
    return $sb.ToString()
}

$tokenRx = [regex]'(?<hex><[0-9A-Fa-f\s]*>)|(?<str>\((?:[^()\\]|\\.)*\))|(?<lb>\[)|(?<rb>\])|(?<num>[-+]?\d*\.?\d+)|(?<name>/[^\s/<>\[\](){}]+)|(?<op>[A-Za-z\*"'']+)'

function Extract-Page([int]$pageNum) {
    $dict = Get-DictBody $pageNum
    $runs = New-Object System.Collections.Generic.List[object]

    # recursos / fuentes
    $fonts = @{}
    $resNum = -1
    $mr = [regex]::Match($dict, '/Resources\s+(\d+)\s+0\s+R')
    if ($mr.Success) { $resNum = [int]$mr.Groups[1].Value }
    $resDict = if ($resNum -ge 0) { Get-DictBody $resNum } else { $dict }
    $mf = [regex]::Match($resDict, '(?s)/Font\s*<<(.*?)>>')
    if ($mf.Success) {
        foreach ($fr in [regex]::Matches($mf.Groups[1].Value, '/([^\s/]+)\s+(\d+)\s+0\s+R')) {
            $fonts[$fr.Groups[1].Value] = [int]$fr.Groups[2].Value
        }
    }

    # contenidos
    $contents = @()
    $mc = [regex]::Match($dict, '(?s)/Contents\s*\[(.*?)\]')
    if ($mc.Success) {
        foreach ($r in [regex]::Matches($mc.Groups[1].Value, '(\d+)\s+0\s+R')) { $contents += [int]$r.Groups[1].Value }
    } else {
        $mc2 = [regex]::Match($dict, '/Contents\s+(\d+)\s+0\s+R')
        if ($mc2.Success) { $contents += [int]$mc2.Groups[1].Value }
    }

    $content = ""
    foreach ($c in $contents) { $t = Get-Stream $c; if ($t) { $content += $t + "`n" } }
    if ($content -eq "") { return $runs }

    $fontName = ""; $fontSize = 10.0
    $x = 0.0; $y = 0.0; $tx = 0.0; $ty = 0.0
    $fill = @(0.0,0.0,0.0); $stroke = @(0.0,0.0,0.0)
    $renderMode = 0
    $stack = New-Object System.Collections.Generic.List[object]
    $arrayStack = New-Object System.Collections.Generic.Stack[object]

    $tokens = $tokenRx.Matches($content)
    $inArray = $false
    $arrayItems = $null
    foreach ($t in $tokens) {
        if ($t.Groups['lb'].Success) { $inArray = $true; $arrayItems = New-Object System.Collections.Generic.List[string]; continue }
        if ($t.Groups['rb'].Success) {
            if ($inArray -and $null -ne $arrayItems) { $stack.Add("ARRAY:" + ($arrayItems -join "|")) }
            $inArray = $false; $arrayItems = $null; continue
        }
        if ($inArray) {
            if ($t.Groups['hex'].Success -or $t.Groups['str'].Success -or $t.Groups['num'].Success) {
                $arrayItems.Add($t.Value)
            }
            continue
        }
        if ($t.Groups['num'].Success) {
            $stack.Add([double]::Parse($t.Groups['num'].Value, [System.Globalization.CultureInfo]::InvariantCulture)); continue
        }
        if ($t.Groups['name'].Success) { $stack.Add($t.Groups['name'].Value); continue }
        if ($t.Groups['hex'].Success) { $stack.Add($t.Groups['hex'].Value); continue }
        if ($t.Groups['str'].Success) { $stack.Add($t.Groups['str'].Value); continue }
        if (-not $t.Groups['op'].Success) { continue }
        $op = $t.Groups['op'].Value

        switch -CaseSensitive ($op) {
            'BT' { $x = 0; $y = 0; $tx = 0; $ty = 0 }
            'ET' { }
            'Tm' {
                if ($stack.Count -ge 6) { $x = [double]$stack[$stack.Count-2]; $y = [double]$stack[$stack.Count-1] }
            }
            'Td' {
                if ($stack.Count -ge 2) { $tx = [double]$stack[$stack.Count-2]; $ty = [double]$stack[$stack.Count-1]; $x += $tx; $y += $ty }
            }
            'TD' {
                if ($stack.Count -ge 2) { $tx = [double]$stack[$stack.Count-2]; $ty = [double]$stack[$stack.Count-1]; $x += $tx; $y += $ty }
            }
            'T*' { $y += $ty }
            'Tf' {
                if ($stack.Count -ge 2) { $fontName = "$($stack[$stack.Count-2])".TrimStart('/'); $fontSize = [double]$stack[$stack.Count-1] }
            }
            'g' { if ($stack.Count -ge 1) { $v = [double]$stack[$stack.Count-1]; $fill = @($v,$v,$v) } }
            'G' { if ($stack.Count -ge 1) { $v = [double]$stack[$stack.Count-1]; $stroke = @($v,$v,$v) } }
            'rg' { if ($stack.Count -ge 3) { $fill = @([double]$stack[$stack.Count-3],[double]$stack[$stack.Count-2],[double]$stack[$stack.Count-1]) } }
            'RG' { if ($stack.Count -ge 3) { $stroke = @([double]$stack[$stack.Count-3],[double]$stack[$stack.Count-2],[double]$stack[$stack.Count-1]) } }
            'k' { if ($stack.Count -ge 4) { $c=$stack[$stack.Count-4];$m=$stack[$stack.Count-3];$ye=$stack[$stack.Count-2];$bl=$stack[$stack.Count-1]; $fill=@((1-$c)*(1-$bl),(1-$m)*(1-$bl),(1-$ye)*(1-$bl)) } }
            'sc' { if ($stack.Count -ge 3) { $fill = @([double]$stack[$stack.Count-3],[double]$stack[$stack.Count-2],[double]$stack[$stack.Count-1]) } elseif ($stack.Count -ge 1) { $v=[double]$stack[$stack.Count-1]; $fill=@($v,$v,$v) } }
            'scn' { if ($stack.Count -ge 3) { $fill = @([double]$stack[$stack.Count-3],[double]$stack[$stack.Count-2],[double]$stack[$stack.Count-1]) } elseif ($stack.Count -ge 1) { $v=[double]$stack[$stack.Count-1]; $fill=@($v,$v,$v) } }
            'Tr' { if ($stack.Count -ge 1) { $renderMode = [int]$stack[$stack.Count-1] } }
            'Tj' {
                if ($stack.Count -ge 1) {
                    $sv = "$($stack[$stack.Count-1])"
                    if ($sv.StartsWith("<")) { $txt = Decode-Hex $sv $fontName $fonts }
                    else { $txt = Decode-Str $sv $fontName $fonts }
                    if ($txt -ne "") {
                        $isWhite = (($fill[0] -gt 0.93) -and ($fill[1] -gt 0.93) -and ($fill[2] -gt 0.93)) -or ($renderMode -eq 3)
                        $runs.Add([pscustomobject]@{ X=$x; Y=$y; Text=$txt; White=$isWhite; Font=$fontName; Size=$fontSize })
                    }
                }
            }
            "'" {
                if ($stack.Count -ge 1) {
                    $sv = "$($stack[$stack.Count-1])"
                    $txt = Decode-Str $sv $fontName $fonts
                    if ($txt -ne "") {
                        $isWhite = (($fill[0] -gt 0.93) -and ($fill[1] -gt 0.93) -and ($fill[2] -gt 0.93)) -or ($renderMode -eq 3)
                        $runs.Add([pscustomobject]@{ X=$x; Y=$y; Text=$txt; White=$isWhite; Font=$fontName; Size=$fontSize })
                    }
                    $y += $ty
                }
            }
            '"' {
                if ($stack.Count -ge 1) {
                    $sv = "$($stack[$stack.Count-1])"
                    $txt = Decode-Str $sv $fontName $fonts
                    if ($txt -ne "") {
                        $isWhite = (($fill[0] -gt 0.93) -and ($fill[1] -gt 0.93) -and ($fill[2] -gt 0.93)) -or ($renderMode -eq 3)
                        $runs.Add([pscustomobject]@{ X=$x; Y=$y; Text=$txt; White=$isWhite; Font=$fontName; Size=$fontSize })
                    }
                    $y += $ty
                }
            }
            'TJ' {
                # reconstruir el array desde el contenido entre [ ] previo
                if ($stack.Count -ge 1 -and $stack[$stack.Count-1] -is [string] -and "$($stack[$stack.Count-1])".StartsWith("ARRAY:")) {
                    $arr = "$($stack[$stack.Count-1])".Substring(6)
                    $txt = ""
                    foreach ($it in [regex]::Matches($arr, '<[0-9A-Fa-f\s]*>|\((?:[^()\\]|\\.)*\)')) {
                        if ($it.Value.StartsWith("<")) { $txt += Decode-Hex $it.Value $fontName $fonts }
                        else { $txt += Decode-Str $it.Value $fontName $fonts }
                    }
                    if ($txt -ne "") {
                        $isWhite = (($fill[0] -gt 0.93) -and ($fill[1] -gt 0.93) -and ($fill[2] -gt 0.93)) -or ($renderMode -eq 3)
                        $runs.Add([pscustomobject]@{ X=$x; Y=$y; Text=$txt; White=$isWhite; Font=$fontName; Size=$fontSize })
                    }
                }
            }
        }
        $stack.Clear()
    }
    return $runs
}

function Decode-Str([string]$sv, [string]$fontName, [hashtable]$fonts) {
    if ($sv.StartsWith("(")) { $sv = $sv.Substring(1, $sv.Length-2) }
    $raw = Unescape $sv
    $b = $latin.GetBytes($raw)
    return Decode-Bytes $b $fontName $fonts
}
function Decode-Hex([string]$sv, [string]$fontName, [hashtable]$fonts) {
    $h = ($sv -replace '[<>\s]','')
    if ($h.Length % 2 -eq 1) { $h += "0" }
    $b = New-Object byte[] ($h.Length/2)
    for ($i=0; $i -lt $b.Length; $i++) { $b[$i] = [Convert]::ToByte($h.Substring($i*2,2),16) }
    return Decode-Bytes $b $fontName $fonts
}
function Decode-Bytes([byte[]]$b, [string]$fontName, [hashtable]$fonts) {
    if (-not $fonts.ContainsKey($fontName)) {
        return $latin.GetString($b)
    }
    $fn = $fonts[$fontName]
    $cmap = Get-ToUnicode $fn
    if ($cmap.Count -gt 0) {
        $sb = New-Object System.Text.StringBuilder
        for ($i = 0; $i + 1 -lt $b.Length; $i += 2) {
            $code = ([int]$b[$i] -shl 8) -bor [int]$b[$i+1]
            if ($cmap.ContainsKey($code)) { [void]$sb.Append($cmap[$code]) }
            else { [void]$sb.Append([char]$code) }
        }
        return $sb.ToString()
    }
    return $latin.GetString($b)
}

# ---------- ejecutar ----------
$outLines = New-Object System.Collections.Generic.List[string]
$limit = if ($MaxPages -gt 0) { [Math]::Min($MaxPages, $pageObjs.Count) } else { $pageObjs.Count }
for ($pi = 0; $pi -lt $limit; $pi++) {
    $pn = $pageObjs[$pi]
    $runs = Extract-Page $pn
    # agrupar por y
    $sorted = $runs | Sort-Object Y, X
    $groups = New-Object System.Collections.Generic.List[object]
    foreach ($r in $sorted) {
        $placed = $false
        for ($gi = $groups.Count-1; $gi -ge 0; $gi--) {
            $g = $groups[$gi]
            if ([Math]::Abs($g.Y - $r.Y) -le 2.5) { $g.Runs.Add($r); $placed = $true; break }
            if ($g.Y -lt $r.Y - 2.5) { break }
        }
        if (-not $placed) { $groups.Add([pscustomobject]@{ Y=$r.Y; Runs=(New-Object System.Collections.Generic.List[object]) }); $groups[$groups.Count-1].Runs.Add($r) }
    }
    $outLines.Add("===== PAGE $($pi+1) (obj $pn) =====")
    foreach ($g in ($groups | Sort-Object Y -Descending)) {
        $rs = $g.Runs | Sort-Object X
        $sb = New-Object System.Text.StringBuilder
        $prevEnd = $null
        $white = $true
        foreach ($r in $rs) {
            if ($null -ne $prevEnd) {
                $gap = $r.X - $prevEnd
                $est = [Math]::Max(0.35 * $r.Size * $r.Text.Length, 1.0)
                if ($gap -gt 0.75 * $r.Size) { [void]$sb.Append(" ") }
            }
            [void]$sb.Append($r.Text)
            $prevEnd = $r.X + (0.5 * $r.Size * $r.Text.Length)
            if (-not $r.White) { $white = $false }
        }
        $tag = if ($white) { "[BLANCO]" } else { "[VISIBLE]" }
        $outLines.Add(("{0} y={1,7:N1} x={2,7:N1} :: {3}" -f $tag, $g.Y, $rs[0].X, ($sb.ToString() -replace '\s+',' ').Trim()))
    }
}
[System.IO.File]::WriteAllLines($Out, $outLines, (New-Object System.Text.UTF8Encoding($true)))
Write-Host ("Lineas escritas: " + $outLines.Count)
