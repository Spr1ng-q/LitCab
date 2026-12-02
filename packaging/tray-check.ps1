$ErrorActionPreference='Stop'
$project=Split-Path -Parent $PSScriptRoot
$fixture=Join-Path $PSScriptRoot ('build\tray-fixture-'+[Guid]::NewGuid().ToString('N'))
$program=Join-Path $fixture 'program';[void][IO.Directory]::CreateDirectory($program)
$setup=Join-Path $project 'dist\LitCab-setup-1.4.0.exe'
$extracted=Start-Process -FilePath $setup -ArgumentList @('--extract',('"'+$program+'"')) -WindowStyle Hidden -Wait -PassThru
if($extracted.ExitCode -ne 0){throw 'Package extraction failed.'}
$source=[IO.File]::ReadAllText((Join-Path $program 'LitCab.ps1'),[Text.Encoding]::UTF8)
$hook=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'tray-check-hook.ps1'),[Text.Encoding]::UTF8)
$needle='$script:Application.Run($script:window)|Out-Null'
if(-not $source.Contains($needle)){throw 'Application loop was not found.'}
$source=$source.Replace($needle,$hook+"`r`n"+$needle)
$token=[Guid]::NewGuid().ToString('N')
$source=$source.Replace('Local\LiteratureDeskLibrary','Local\LitCabTrayTest-'+$token).Replace('Local\LitCabRestore','Local\LitCabRestoreTest-'+$token)
$prefix='$env:LOCALAPPDATA='''+(Join-Path $fixture 'data').Replace("'","''")+"'`r`n"
$suffix="`r`n"+'if(-not $script:TestPassed -or -not $script:ExitRequested -or $script:TrayIcon.Visible -or $script:RestoreTimer.IsEnabled){[Console]::Error.WriteLine(''Tray lifecycle check failed.'');exit 1}'+"`r`n"+'''PASS: LitCab branding, close-to-tray, resident loop, tray restore, manager preservation/exit block, second-launch restore, languages, tray Exit, and cleanup.'''
$testApp=Join-Path $program 'TrayCheckApp.ps1'
[IO.File]::WriteAllText($testApp,$prefix+$source+$suffix,[Text.UTF8Encoding]::new($true))
& powershell -NoProfile -STA -ExecutionPolicy Bypass -File $testApp
if($LASTEXITCODE -ne 0){throw "Tray lifecycle check failed: $LASTEXITCODE"}
