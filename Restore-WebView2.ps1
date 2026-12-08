$ErrorActionPreference = 'Stop'
$version = '1.0.2903.40'
$packages = Join-Path $PSScriptRoot 'packages'
$destination = Join-Path $packages "Microsoft.Web.WebView2.$version"
if (Test-Path (Join-Path $destination 'build/native/include/WebView2.h')) { exit 0 }
$staging = Join-Path $packages ([Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $staging | Out-Null
try {
    $archive = Join-Path $staging 'WebView2.zip'
    Invoke-WebRequest -UseBasicParsing -Uri "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$version/microsoft.web.webview2.$version.nupkg" -OutFile $archive
    $expanded = Join-Path $staging 'expanded'
    Expand-Archive -LiteralPath $archive -DestinationPath $expanded
    if (!(Test-Path (Join-Path $expanded 'build/native/include/WebView2.h'))) { throw 'WebView2 header is missing.' }
    New-Item -ItemType Directory -Force -Path $destination | Out-Null
    Copy-Item -Recurse -Force -Path (Join-Path $expanded '*') -Destination $destination
} finally {
    Remove-Item -LiteralPath $staging -Recurse -Force
}
