$ErrorActionPreference='Stop'
$project=Split-Path -Parent $PSScriptRoot
$fixture=Join-Path $PSScriptRoot ('build\title-ui-fixture-'+[Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($fixture)
$source=[IO.File]::ReadAllText((Join-Path $project 'LiteratureDesk.ps1'),[Text.Encoding]::UTF8)
$test=@'
try {
    function Report-NonfatalError($operation,$errorRecord){throw "$operation : $errorRecord"}
    function Pump-TitleTest {
        $script:LiteratureGrid.UpdateLayout()
        $frame=[System.Windows.Threading.DispatcherFrame]::new()
        [void]$script:window.Dispatcher.BeginInvoke([Action]{$frame.Continue=$false}.GetNewClosure(),[System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
        $script:LiteratureGrid.UpdateLayout()
    }
    function Assert-TitleTest($actual,$expected,[string]$label){
        if([string]$actual -cne [string]$expected){throw "$label expected <$expected>, got <$actual>"}
    }
    function Find-TitleHeader($parent){
        if($parent -is [System.Windows.Controls.Primitives.DataGridColumnHeader] -and $parent.Column -eq $script:TitleColumn){return $parent}
        for($i=0;$i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($parent);$i++){
            $found=Find-TitleHeader ([System.Windows.Media.VisualTreeHelper]::GetChild($parent,$i))
            if($found){return $found}
        }
    }
    $script:window.Left=-30000;$script:window.Top=-30000;$script:window.Width=1200;$script:window.Height=550
    $script:window.ShowActivated=$false;$script:window.ShowInTaskbar=$false
    $row=New-Row
    $catalog=@{id='fixture';kind='catalog';name='Fixture';parentId=$null;rows=@($row)}
    $script:Data=@{nodes=@($catalog);recycle=@()}
    Save-Data
    $script:Data=Convert-JsonValue (Get-Content -LiteralPath $script:DataFile -Raw -Encoding UTF8|ConvertFrom-Json)
    $catalog=Find-Node 'fixture'
    Refresh-Tree
    Set-CurrentCatalog $catalog
    $script:window.Show();Pump-TitleTest
    $header=Find-TitleHeader $script:LiteratureGrid
    if(-not $header){throw 'No title header'}
    $event=[System.Windows.Input.MouseButtonEventArgs]::new([System.Windows.Input.Mouse]::PrimaryDevice,[Environment]::TickCount,[System.Windows.Input.MouseButton]::Left)
    $event.RoutedEvent=[System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent
    $header.RaiseEvent($event);Pump-TitleTest
    Assert-TitleTest (Get-ActiveTitleField) 'titleZh' 'header switched to Chinese'
    Assert-TitleTest $script:TitleColumn.Binding.Path.Path 'titleZh' 'Chinese column binding'
    $sample='结构增强型深度学习加速类固醇等小分子家族的适配体筛选'
    Add-Type -AssemblyName System.Windows.Forms
    $excel=$null;$book=$null
    try{
        $excel=New-Object -ComObject Excel.Application
        $excel.Visible=$false;$excel.DisplayAlerts=$false
        $book=$excel.Workbooks.Add()
        $sheet=$book.Worksheets.Item(1)
        $sheet.Cells.Item(1,1).Value2=$sample
        [void]$sheet.Range('A1').Copy()
        Select-GridRange $script:LiteratureGrid 0 0 3 3 $false
        Pump-TitleTest
        if($script:CurrentRows[0] -is [System.Collections.IDictionary]){throw 'Loaded row was not normalized to a bindable object.'}
        $menu=New-GridCellMenu
        $paste=$menu.Items|Where-Object{$_.Tag -eq '粘贴'}|Select-Object -First 1
        $paste.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
        Pump-TitleTest
        Assert-TitleTest $script:CurrentRows[0].titleZh $sample 'Chinese data after menu paste'
        $container=$script:LiteratureGrid.ItemContainerGenerator.ContainerFromItem($script:CurrentRows[0])
        $cell=Get-VisibleGridCells $container|Where-Object{$_.Column -eq $script:TitleColumn}|Select-Object -First 1
        $text=Find-VisualDescendant $cell ([System.Windows.Controls.TextBlock])
        Assert-TitleTest $text.Text $sample 'Chinese rendered text after menu paste'
        $saved=Get-Content -LiteralPath $script:DataFile -Raw -Encoding UTF8|ConvertFrom-Json
        Assert-TitleTest $saved.nodes[0].rows[0].titleZh $sample 'Chinese title persisted after menu paste'
        Assert-TitleTest $saved.nodes[0].rows[0].title '' 'English title unchanged'
        $script:Data=Convert-JsonValue $saved
        $catalog=Find-Node 'fixture'
        Refresh-Tree
        Set-CurrentCatalog $catalog
        Pump-TitleTest
        Assert-TitleTest $script:CurrentRows[0].titleZh $sample 'Chinese title after reload'
        Select-GridRange $script:LiteratureGrid 0 0 3 3 $false
        Clear-SelectedGridCells
        Assert-TitleTest $script:CurrentRows[0].titleZh '' 'clear loaded Chinese title'
        Select-GridRange $script:LiteratureGrid 0 0 3 3 $false
        Handle-Paste
        Pump-TitleTest
        Assert-TitleTest $script:CurrentRows[0].titleZh $sample 'direct clipboard path after reload'
        Switch-TitleLanguage;Pump-TitleTest
        Assert-TitleTest $script:CurrentRows[0].title '' 'English after reload and switch'
        Switch-TitleLanguage;Pump-TitleTest
        $container=$script:LiteratureGrid.ItemContainerGenerator.ContainerFromItem($script:CurrentRows[0])
        $cell=Get-VisibleGridCells $container|Where-Object{$_.Column -eq $script:TitleColumn}|Select-Object -First 1
        $text=Find-VisualDescendant $cell ([System.Windows.Controls.TextBlock])
        Assert-TitleTest $text.Text $sample 'Chinese display after reload and repeated switching'
        'PASS: full application, loaded library, real Excel clipboard, Chinese header switch, context-menu and direct paste, rendered text, disk persistence, reload, clear, and repeated language switching.'
    }finally{
        if($book){$book.Close($false)}
        if($excel){$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    }
}catch{
    [Console]::Error.WriteLine($_.ToString()+[Environment]::NewLine+$_.ScriptStackTrace)
    exit 1
}finally{
    $script:ExitRequested=$true;$script:window.Close()
}
'@
$needle='$script:Application.Run($script:window)|Out-Null'
if(-not $source.Contains($needle)){throw 'Cannot find application entry point.'}
$source=$source.Replace($needle,$test)
$prefix='$env:LOCALAPPDATA='''+$fixture.Replace("'","''")+"'`r`n"
$target=Join-Path $PSScriptRoot 'build\title-ui-check-app.ps1'
[IO.File]::WriteAllText($target,$prefix+$source,[Text.UTF8Encoding]::new($true))
& powershell -NoProfile -STA -ExecutionPolicy Bypass -File $target
if($LASTEXITCODE -ne 0){throw "Title UI check failed: $LASTEXITCODE"}
