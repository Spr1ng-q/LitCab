$ErrorActionPreference='Stop'
$project=Split-Path -Parent $PSScriptRoot
$compiler=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$base=[IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\')+'\'
$testRoot=Join-Path $PSScriptRoot ('compatibility-sandbox-'+[guid]::NewGuid().ToString('N'))
$testRoot=[IO.Path]::GetFullPath($testRoot)
if(-not $testRoot.StartsWith($base,[StringComparison]::OrdinalIgnoreCase)){throw 'Unsafe test root'}
try{
    New-Item -ItemType Directory -Path $testRoot -Force|Out-Null
    $env:LITERATUREDESK_INSTALLER_TEST_ROOT=$testRoot
    $testSetup=Join-Path $testRoot 'InstallerTest.exe'
    $build=Join-Path $PSScriptRoot 'build'
    & $compiler /nologo /target:winexe /platform:anycpu /define:INSTALLER_TEST "/out:$testSetup" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:System.Core.dll /reference:System.Runtime.Serialization.dll "/resource:$(Join-Path $build 'LitCab.exe'),payload.launcher" "/resource:$(Join-Path $project 'LiteratureDesk.ps1'),payload.script" "/resource:$(Join-Path $build 'LitCabClipboardSequence.dll'),payload.clipboard" "/resource:$(Join-Path $project 'assets\collapse-all.png'),payload.icon" "/resource:$(Join-Path $project 'assets\app-icon.png'),payload.appicon" "/resource:$(Join-Path $project 'assets\app-icon.ico'),payload.appico" "/resource:$(Join-Path $project 'locales\en-US.json'),payload.locale" "/resource:$(Join-Path $build 'installed.marker'),payload.marker" (Join-Path $PSScriptRoot 'Installer.cs')
    if($LASTEXITCODE -ne 0){throw 'Test installer compilation failed'}
    $oldParent=Join-Path $testRoot 'attach-old';$oldFiles=Join-Path $oldParent 'files'
    $newParent=Join-Path $testRoot 'attach-new';$newFiles=Join-Path $newParent 'LitCab\files'
    $firstProgram=Join-Path $testRoot 'program-first';$secondProgram=Join-Path $testRoot 'program-second'
    $original=Join-Path $oldFiles 'original_pdf\example.pdf'
    New-Item -ItemType Directory -Path (Split-Path -Parent $original) -Force|Out-Null
    [IO.File]::WriteAllText($original,'isolated dummy attachment',[Text.Encoding]::UTF8)
    $expectedHash=(Get-FileHash -LiteralPath $original -Algorithm SHA256).Hash
    $data=Join-Path $testRoot 'Data';New-Item -ItemType Directory -Path $data -Force|Out-Null
    $settings=@{filesRoot=$oldFiles;sidebarFontSize=16;tableFontSize=15}|ConvertTo-Json
    [IO.File]::WriteAllText((Join-Path $data 'settings.json'),$settings,[Text.UTF8Encoding]::new($false))
    [IO.File]::WriteAllText((Join-Path $data 'library.json'),'isolated library marker',[Text.Encoding]::UTF8)
    $assembly=[Reflection.Assembly]::LoadFile($testSetup)
    $installer=$assembly.GetType('Installer',$true)
    $legacy=Join-Path $testRoot 'program-legacy\LitIsle'
    [void][IO.Directory]::CreateDirectory($legacy)
    foreach($name in @('LitIsle.exe','LitIsle.ps1','LitIsleClipboardSequence.dll','installed.marker','Uninstall.exe')){
        [IO.File]::WriteAllText((Join-Path $legacy $name),'isolated legacy program marker')
    }
    [IO.File]::WriteAllText((Join-Path $data 'install-location.txt'),$legacy,[Text.UTF8Encoding]::new($false))
    $shortcut=$installer.GetMethod('CreateShortcut',[Reflection.BindingFlags]'NonPublic,Static')
    foreach($folder in @('StartMenu','Desktop')){
        foreach($label in @('文屿','LitIsle')){
            $shortcut.Invoke($null,[object[]]@([string](Join-Path $testRoot ($folder+'\'+$label+'.lnk')),[string](Join-Path $legacy 'LitIsle.exe'),[string]$legacy))|Out-Null
        }
    }
    $method=$installer.GetMethod('Install',[Reflection.BindingFlags]'NonPublic,Static')
    $result1=$method.Invoke($null,[object[]]@([string]$firstProgram,[string]$oldParent))
    if(-not (Test-Path -LiteralPath (Join-Path $firstProgram 'LitCab\LitCab.exe'))){throw 'First install failed'}
    if(Test-Path -LiteralPath $legacy){throw 'Legacy LitIsle program folder remains after upgrade'}
    foreach($folder in @('StartMenu','Desktop')){
        foreach($label in @('文屿','LitIsle')){
            if(Test-Path -LiteralPath (Join-Path $testRoot ($folder+'\'+$label+'.lnk'))){throw 'Legacy shortcut remains after upgrade'}
        }
        if(-not (Test-Path -LiteralPath (Join-Path $testRoot ($folder+'\LitCab.lnk')))){throw 'LitCab shortcut missing'}
    }
    $result2=$method.Invoke($null,[object[]]@([string]$secondProgram,[string]$newParent))
    if(-not (Test-Path -LiteralPath (Join-Path $secondProgram 'LitCab\LitCab.exe'))){throw 'Custom install failed'}
    if(Test-Path -LiteralPath (Join-Path $firstProgram 'LitCab')){throw 'Previous program folder remains'}
    if(Test-Path -LiteralPath $oldFiles){throw 'Previous attachment folder remains'}
    $migrated=Join-Path $newFiles 'original_pdf\example.pdf'
    if(-not (Test-Path -LiteralPath $migrated)){throw 'Attachment did not migrate'}
    if((Get-FileHash -LiteralPath $migrated -Algorithm SHA256).Hash -ne $expectedHash){throw 'Attachment hash changed'}
    $saved=Get-Content -LiteralPath (Join-Path $data 'settings.json') -Raw -Encoding UTF8|ConvertFrom-Json
    if($saved.filesRoot -ne $newFiles){throw 'Attachment setting was not updated'}
    $record=Join-Path $data 'install-location.txt'
    if(-not (Test-Path -LiteralPath $record)){throw 'Uninstall registration missing'}
    if((Get-Content -LiteralPath $record -Raw -Encoding UTF8) -ne (Join-Path $secondProgram 'LitCab')){throw 'Uninstall path not updated'}
    if(-not (Test-Path -LiteralPath (Join-Path $testRoot 'StartMenu\LitCab.lnk'))){throw 'Start menu shortcut missing'}
    if(-not (Test-Path -LiteralPath (Join-Path $data 'library.json'))){throw 'User library was removed'}
    $uninstall=$installer.GetMethod('UninstallNow',[Reflection.BindingFlags]'NonPublic,Static')
    $uninstall.Invoke($null,[object[]]@(2147483646,[string](Join-Path $secondProgram 'LitCab'),$false))|Out-Null
    if(Test-Path -LiteralPath (Join-Path $secondProgram 'LitCab')){throw 'Installed program folder remains after uninstall'}
    if(Test-Path -LiteralPath $record){throw 'Uninstall location record remains'}
    if(Test-Path -LiteralPath (Join-Path $testRoot 'StartMenu\LitCab.lnk')){throw 'Shortcut remains after uninstall'}
    if(-not (Test-Path -LiteralPath $migrated)){throw 'Attachments were removed by uninstall'}
    if(-not (Test-Path -LiteralPath (Join-Path $data 'library.json'))){throw 'Library was removed by uninstall'}
    'PASS: legacy LitIsle upgrade, Chinese/English shortcut replacement, LitCab install, custom reinstall, attachment hash/migration, old program cleanup, uninstall, and library/attachment preservation.'
}finally{
    Remove-Item Env:LITERATUREDESK_INSTALLER_TEST_ROOT -ErrorAction SilentlyContinue
    "TestDirectory=$testRoot"
}
