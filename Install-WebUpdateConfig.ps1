$ErrorActionPreference = 'Stop'
$source = Join-Path $PSScriptRoot 'web-update.json'
$folder = Join-Path $env:LOCALAPPDATA 'JobstarDesk'
$target = Join-Path $folder 'web-update.json'

if ([IO.File]::Exists($target)) {
    Write-Host 'Existing web-update.json kept.'
    exit 0
}
if (![IO.File]::Exists($source)) {
    Write-Host 'Optional web-update.json not found next to BUILD.bat.'
    exit 0
}

$bytes = [IO.File]::ReadAllBytes($source)
try {
    $config = [Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF) | ConvertFrom-Json
    if ($config.scriptId -isnot [string] -or $config.scriptId -cnotmatch '^[A-Za-z0-9_-]+$' -or
        $config.installed.client_id -isnot [string] -or !$config.installed.client_id -or
        $config.installed.client_secret -isnot [string] -or !$config.installed.client_secret) {
        throw 'Invalid web-update.json structure.'
    }
} catch {
    Write-Warning 'Invalid web-update.json. No settings were installed.'
    exit 1
}

[IO.Directory]::CreateDirectory($folder) | Out-Null
$temp = Join-Path $folder ('.web-update-' + [Guid]::NewGuid() + '.tmp')
try {
    [IO.File]::WriteAllBytes($temp, $bytes)
    try {
        [IO.File]::Move($temp, $target)
        Write-Host 'Installed web-update.json.'
    } catch {
        if (![IO.File]::Exists($target)) { throw }
        Write-Host 'Existing web-update.json kept.'
    }
} finally {
    [IO.File]::Delete($temp)
}
