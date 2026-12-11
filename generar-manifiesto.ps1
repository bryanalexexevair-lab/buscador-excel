param(
    [Parameter(Mandatory = $true)]
    [uri]$Url
)

if (-not $Url.IsAbsoluteUri -or $Url.Scheme -ne "https" -or $Url.Query -or $Url.Fragment -or $Url.UserInfo) {
    throw "Usa la URL HTTPS base del sitio, sin parámetros ni fragmentos."
}

$base = [System.Security.SecurityElement]::Escape($Url.AbsoluteUri.TrimEnd('/'))
$plantilla = Join-Path $PSScriptRoot 'manifest.template.xml'
$destino = Join-Path $PSScriptRoot 'manifest.xml'
$contenido = [IO.File]::ReadAllText($plantilla).Replace('__BASE_URL__', $base)
[IO.File]::WriteAllText($destino, $contenido)
Write-Output $destino