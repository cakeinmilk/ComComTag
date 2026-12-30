# Gets what's needed to build ComComTag, all inside this folder: the .NET 10 SDK (if there isn't one) and FFmpeg.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$root = Split-Path $PSScriptRoot

# An LGPL build, so it can be shipped with the app. Month-end builds are kept online for two years.
# If you change it, update the version in THIRD-PARTY-NOTICES.md too.
$url = 'https://github.com/BtbN/FFmpeg-Builds/releases/download/autobuild-2026-11-30-12-45/ffmpeg-n8.1.3-1018-g945159fc5b-win64-lgpl-shared-8.1.zip'
$sha256 = 'ee25bbe9f737686b2184ff119cada3f3db3371e73d9a5839c63feaee84537d4e'

if (-not (Test-Path "$root\.dotnet\dotnet.exe")) {
    $sdks = if (Get-Command dotnet -ErrorAction SilentlyContinue) { dotnet --list-sdks } else { @() }
    if (-not ($sdks -match '^10\.0\.[4-9]')) {
        Write-Host 'Installing the .NET 10 SDK into .dotnet ...'
        New-Item -ItemType Directory -Force "$root\.dotnet" | Out-Null
        Invoke-WebRequest https://dot.net/v1/dotnet-install.ps1 -OutFile "$root\.dotnet\dotnet-install.ps1" -UseBasicParsing
        & "$root\.dotnet\dotnet-install.ps1" -Channel 10.0 -InstallDir "$root\.dotnet" -NoPath
    }
}

$target = "$root\third_party\ffmpeg"
if (-not (Test-Path "$target\ffmpeg.exe")) {
    Write-Host 'Downloading FFmpeg ...'
    $temp = Join-Path ([IO.Path]::GetTempPath()) ("comcomtag-ffmpeg-" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory $temp | Out-Null
    try {
        Invoke-WebRequest $url -OutFile "$temp\ffmpeg.zip" -UseBasicParsing
        $actual = (Get-FileHash "$temp\ffmpeg.zip" -Algorithm SHA256).Hash
        if ($actual -ne $sha256) { throw "FFmpeg download doesn't match the expected checksum (got $actual)" }
        Expand-Archive "$temp\ffmpeg.zip" "$temp\x"
        $folder = (Get-ChildItem "$temp\x" -Directory)[0].FullName
        New-Item -ItemType Directory -Force $target | Out-Null
        Copy-Item "$folder\bin\ffmpeg.exe", "$folder\bin\*.dll", "$folder\LICENSE.txt" $target
    } finally { Remove-Item -Recurse -Force $temp }
}
Write-Host 'Ready.'
