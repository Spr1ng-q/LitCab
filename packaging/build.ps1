$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$installerSource = Join-Path $PSScriptRoot 'Installer.cs'
$versionMatch = [regex]::Match([IO.File]::ReadAllText($installerSource), 'private const string Version = "([0-9]+(?:\.[0-9]+){2,3})";')
if (-not $versionMatch.Success) { throw 'Installer version was not found.' }
$version = $versionMatch.Groups[1].Value
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $compiler)) { throw 'Windows .NET Framework C# compiler was not found.' }
$build = Join-Path $PSScriptRoot 'build'
$dist = Join-Path $project 'dist'
New-Item -ItemType Directory -Force -Path $build,$dist | Out-Null
$marker = Join-Path $build 'installed.marker'
[IO.File]::WriteAllText($marker,"LitCab installed package $version",[Text.UTF8Encoding]::new($false))
$scriptSource = Join-Path $project 'LiteratureDesk.ps1'
$scriptPayload = Join-Path $build 'LitCab.ps1'
# Windows PowerShell 5.1 otherwise reads a BOM-less UTF-8 script as the system ANSI code page.
[IO.File]::WriteAllText($scriptPayload,[IO.File]::ReadAllText($scriptSource,[Text.Encoding]::UTF8),[Text.UTF8Encoding]::new($true))
$launcher = Join-Path $build 'LitCab.exe'
$clipboardAssembly = Join-Path $build 'LitCabClipboardSequence.dll'
$setup = Join-Path $dist "LitCab-setup-$version.exe"
$appIcon = Join-Path $project 'assets\app-icon.ico'
& $compiler /nologo /target:winexe /platform:anycpu "/out:$launcher" "/win32icon:$appIcon" /reference:System.Windows.Forms.dll (Join-Path $PSScriptRoot 'Launcher.cs')
if ($LASTEXITCODE -ne 0) { throw 'Launcher compilation failed.' }
& $compiler /nologo /target:library /platform:anycpu "/out:$clipboardAssembly" (Join-Path $PSScriptRoot 'ClipboardSequence.cs')
if ($LASTEXITCODE -ne 0) { throw 'Clipboard assembly compilation failed.' }
& $compiler /nologo /target:winexe /platform:anycpu "/out:$setup" "/win32icon:$appIcon" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:System.Core.dll /reference:System.Runtime.Serialization.dll "/resource:$launcher,payload.launcher" "/resource:$scriptPayload,payload.script" "/resource:$clipboardAssembly,payload.clipboard" "/resource:$(Join-Path $project 'assets\collapse-all.png'),payload.icon" "/resource:$(Join-Path $project 'assets\app-icon.png'),payload.appicon" "/resource:$appIcon,payload.appico" "/resource:$(Join-Path $project 'locales\en-US.json'),payload.locale" "/resource:$marker,payload.marker" (Join-Path $PSScriptRoot 'Installer.cs')
if ($LASTEXITCODE -ne 0) { throw 'Installer compilation failed.' }
Get-FileHash -LiteralPath $setup -Algorithm SHA256
