# ============================================================
#  Html.ps1  -  App HTML autocontenida (un solo archivo)
# ============================================================

# --- escapa el JSON para que no rompa el <script> ---
function Get-JsonSeguro {
    param([string]$Json)
    if ($null -eq $Json) { return 'null' }
    $t = $Json.Replace('</', '<\/')
    $t = $t.Replace([string][char]0x2028, '\u2028')
    $t = $t.Replace([string][char]0x2029, '\u2029')
    return $t
}

function Export-InformeHtml {
    param(
        $Resultado,
        [string]$Ruta,
        [string]$RutaExcel = "",
        [string]$RutaPdf = "",
        [string]$Titulo = "Remitos SAE vs Odoo"
    )

    if ($null -eq $Resultado) { throw "No hay resultados para exportar a HTML." }

    $plantilla = Join-Path $script:AppDir "Plantilla.html"
    if (-not (Test-Path $plantilla)) { throw "Falta la plantilla: $plantilla" }

    $datos = [pscustomobject]@{
        titulo    = $Titulo
        generado  = ("Generado el " + (Get-Date).ToString("dd/MM/yyyy HH:mm"))
        excel     = $(if ($RutaExcel -ne "") { [System.IO.Path]::GetFileName($RutaExcel) } else { "" })
        pdf       = $(if ($RutaPdf -ne "") { [System.IO.Path]::GetFileName($RutaPdf) } else { "" })
        resumen   = [pscustomobject]@{
            establecimientos = [int]$Resultado.Establecimientos
            conDiferencias   = [int]$Resultado.ConDiferencias
            sinDiferencias   = [int]$Resultado.SinDiferencias
            sinNotaOdoo      = [int]$Resultado.SinNotaOdoo
            soloOdoo         = [int]$Resultado.NotasSoloOdoo
            dietas           = [int]$Resultado.DietasEspeciales
            filas            = [int]$Resultado.TotalFilas
        }
        escuelas  = @($Resultado.Detalle)
    }

    $json = ConvertTo-Json -InputObject $datos -Depth 12 -Compress
    $json = Get-JsonSeguro $json

    $html = [System.IO.File]::ReadAllText($plantilla, [System.Text.Encoding]::UTF8)
    $html = $html.Replace('__DATOS__', $json)

    # Version de la app: se muestra en "Actualizar app" y permite detectar
    # si hay una version nueva cuando la app esta publicada en un sitio.
    $version = (Get-Date).ToString("yyyy-MM-dd HH:mm")
    $html = $html.Replace('__VERSION__', $version)

    # Direccion de la nube (opcional): si existe "Actualizaciones.txt" en la
    # carpeta de la app, su primera linea con texto es la direccion desde
    # donde los usuarios bajan las actualizaciones. Igual se puede pegar
    # desde el panel "Actualizar app" y queda guardada en el navegador.
    $urlNube = ""
    $rutaUrl = Join-Path $script:AppDir "Actualizaciones.txt"
    if (Test-Path -LiteralPath $rutaUrl) {
        foreach ($linea in [System.IO.File]::ReadAllLines($rutaUrl, [System.Text.Encoding]::UTF8)) {
            $t = $linea.Trim()
            if ($t -ne "" -and -not $t.StartsWith("#")) { $urlNube = $t; break }
        }
    }
    $html = $html.Replace('__UPDATE_URL__', $urlNube)

    # Motor de comparacion para cargar archivos nuevos dentro del navegador.
    if ($html.Contains('__MOTOR__')) {
        $rutaMotor = Join-Path $script:AppDir "MotorBrowser.js"
        $motor = ""
        if (Test-Path -LiteralPath $rutaMotor) {
            $motor = [System.IO.File]::ReadAllText($rutaMotor, [System.Text.Encoding]::UTF8)
            $motor = $motor.TrimStart([char]0xFEFF)
        }
        $html = $html.Replace('__MOTOR__', $motor)
    }

    $carpeta = Split-Path -Parent $Ruta
    if ($carpeta -ne "" -and -not (Test-Path $carpeta)) {
        New-Item -ItemType Directory -Force -Path $carpeta | Out-Null
    }
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Ruta, $html, $utf8)

    # version.json: si la carpeta se publica en un sitio (OneDrive, GitHub
    # Pages, etc.), la app abierta desde ahi detecta sola la version nueva.
    try {
        $dir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($Ruta))
        $info = [pscustomobject]@{
            app      = "Remitos SAE vs Odoo"
            version  = $version
            generado = (Get-Date).ToString("dd/MM/yyyy HH:mm")
            archivo  = [System.IO.Path]::GetFileName($Ruta)
        }
        [System.IO.File]::WriteAllText((Join-Path $dir "version.json"),
            (ConvertTo-Json -InputObject $info -Compress), $utf8)

        # version.js: misma informacion pero como script, para servidores que
        # no permiten leer "version.json" desde otro origen.
        $jsInfo = "window.REMOTOS_VERSION=" + (ConvertTo-Json -InputObject $info -Compress) + ";"
        [System.IO.File]::WriteAllText((Join-Path $dir "version.js"), $jsInfo, $utf8)
    }
    catch { }

    return $Ruta
}
