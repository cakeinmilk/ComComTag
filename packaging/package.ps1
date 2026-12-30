# Makes the two downloads in dist\: the Microsoft Store package (.msix) and a portable zip.
#   powershell -ExecutionPolicy Bypass -File packaging\package.ps1
# Run build\setup.ps1 first. The .msix isn't signed: the Store signs it when it's published.
param([switch]$StoreOnly) # skips the zip, to be quicker
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$dist = "$root\dist"
$app = "$dist\app"
$pri = "$dist\pri"

function Invoke-Tool { # native tools don't stop the script by themselves
    $exe, $rest = $args
    $output = & $exe @rest
    if ($LASTEXITCODE) { $output | Out-Host; throw "$(Split-Path $exe -Leaf) failed ($LASTEXITCODE)" }
}
function Find-SdkTool($name) {
    $tool = Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin\10.*\x64\$name" -ErrorAction SilentlyContinue |
        Sort-Object { [version]$_.Directory.Parent.Name } | Select-Object -Last 1
    if (-not $tool) { throw "$name not found: install the Windows SDK" }
    $tool.FullName
}

$version = ([xml](Get-Content "$root\Directory.Build.props")).Project.PropertyGroup.Version
if ($version -notmatch '^\d+\.\d+\.\d+$') { throw "The Store needs a version like 1.2.3, not '$version'" }
if (-not (Test-Path "$root\third_party\ffmpeg\ffmpeg.exe")) { throw 'FFmpeg is missing: run build\setup.ps1' }
$dotnet = if (Test-Path "$root\.dotnet\dotnet.exe") { "$root\.dotnet\dotnet.exe" } else { 'dotnet' }

if (Test-Path $dist) { Remove-Item -Recurse -Force $dist }
New-Item -ItemType Directory $pri | Out-Null

# Self-contained, so nobody has to install .NET. The quotes stop PowerShell 7 splitting -p:name=value in two
Invoke-Tool $dotnet publish "$root\src\ComComTag" -c Release -r win-x64 --self-contained '-p:PublishReadyToRun=true' '-p:DebugType=none' -o $app --nologo

# The zip and the .msix don't depend on each other, so the zip is made in the background meanwhile
$zip = if (-not $StoreOnly) {
    Start-Job -ArgumentList $app, "$dist\ComComTag-$version-portable.zip" {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [IO.Compression.ZipFile]::CreateFromDirectory($args[0], $args[1])
    }
}

# resources.pri tells Windows which size of each logo to use
Copy-Item "$PSScriptRoot\Assets" "$pri\Assets" -Recurse
$manifest = (Get-Content "$PSScriptRoot\AppxManifest.xml" -Raw -Encoding UTF8).Replace('Version="0.0.0.0"', "Version=`"$version.0`"")
[IO.File]::WriteAllText("$pri\AppxManifest.xml", $manifest)
$makepri = Find-SdkTool makepri.exe
$config = "$dist\priconfig.xml"
Invoke-Tool $makepri createconfig /cf $config /dq en-GB /pv 10.0.0 /o
# By default the bigger logos would go in separate packages, which a single .msix doesn't have
[IO.File]::WriteAllText($config, ((Get-Content $config -Raw) -replace '(?s)<packaging>.*?</packaging>', ''))
Invoke-Tool $makepri new /pr $pri /cf $config /mn "$pri\AppxManifest.xml" /of "$pri\resources.pri" /o

# A list of what goes where, so the app's folder is left as it is for the zip
$map = "$dist\files.txt"
$lines = foreach ($folder in $app, $pri) {
    Get-ChildItem $folder -Recurse -File | ForEach-Object { '"{0}" "{1}"' -f $_.FullName, $_.FullName.Substring($folder.Length + 1) }
}
[IO.File]::WriteAllLines($map, [string[]](@('[Files]') + $lines))
$msix = "$dist\ComComTag-$version-store.msix"
Invoke-Tool (Find-SdkTool makeappx.exe) pack /f $map /p $msix /o
if ($zip) { Receive-Job $zip -Wait -AutoRemoveJob }
Remove-Item -Recurse -Force $pri, $config, $map
Get-ChildItem $dist -File | ForEach-Object { '{0}  {1:N0} MB' -f $_.Name, ($_.Length / 1MB) }
