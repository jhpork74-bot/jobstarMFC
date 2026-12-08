param([ValidateSet('Source','Runtime')][string]$Kind = 'Source')
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$build = (Get-Content -LiteralPath (Join-Path $root 'BUILD-ID.txt') -Raw).Trim()
$stage = Join-Path ([IO.Path]::GetTempPath()) ('jobstardesk-' + [Guid]::NewGuid())
New-Item -ItemType Directory -Path $stage | Out-Null
try {
    $files = @('scripts/editor.js', 'BUILD-ID.txt', 'web/AUTO.gs', 'config.example.json')
    if ($Kind -eq 'Source') {
        $files += @('.gitignore', '.gitattributes', 'Accounts.cpp', 'Accounts.h',
            'BUILD.bat', 'Install-WebUpdateConfig.ps1', 'Defaults.h', 'JobstarDesk.cpp', 'JobstarDesk.rc', 'JobstarDesk.vcxproj',
            'README.md', 'CHANGELOG.md', 'Restore-WebView2.ps1', 'SheetRequest.h', 'WebUpdate.h',
            'resource.h', 'Package.ps1')
        $files += @('appsscript-권한.json', '계정등록.txt')
    } else {
        $binary = Join-Path $root 'x64/Release/JobstarDesk.exe'
        if (!(Test-Path -LiteralPath $binary)) { throw 'Build Release x64 with BUILD.bat first.' }
        Copy-Item -LiteralPath $binary -Destination $stage
    }
    foreach ($file in $files) {
        $destination = Join-Path $stage $file
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $destination) | Out-Null
        Copy-Item -LiteralPath (Join-Path $root $file) -Destination $destination
    }
    New-Item -ItemType File -Path (Join-Path $stage 'Apps Script.txt') | Out-Null
    $name = if ($Kind -eq 'Source') { 'Source' } else { 'Windows-x64' }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = Join-Path $root "JobstarDesk-$build-$name.zip"
    if (Test-Path -LiteralPath $zip) { throw "Archive already exists: $zip" }
    [IO.Compression.ZipFile]::CreateFromDirectory($stage,$zip)
    Write-Output $zip
} finally {
    Remove-Item -LiteralPath $stage -Recurse -Force
}
