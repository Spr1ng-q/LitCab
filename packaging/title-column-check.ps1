Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase,System.Xaml
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Windows.Forms
$source=Join-Path (Split-Path -Parent $PSScriptRoot) 'LiteratureDesk.ps1'
$tokens=$null;$parseErrors=$null
$ast=[System.Management.Automation.Language.Parser]::ParseFile($source,[ref]$tokens,[ref]$parseErrors)
if($parseErrors.Count){throw $parseErrors[0]}
foreach($definition in $ast.FindAll({param($node)$node -is [System.Management.Automation.Language.FunctionDefinitionAst]},$false)){
    Invoke-Expression $definition.Extent.Text
}
$assignment=$ast.Find({param($node)$node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '[xml]$xaml'},$false)
$markup=Invoke-Expression $assignment.Right.Extent.Text
$script:window=[System.Windows.Markup.XamlReader]::Load([System.Xml.XmlNodeReader]::new([xml]$markup))
$script:LiteratureGrid=$script:window.FindName('LiteratureGrid')
$script:StatusText=$script:window.FindName('StatusText')
$script:PageSubtitle=$script:window.FindName('PageSubtitle')
$script:EnglishLabels=@{};$script:ChineseLabels=@{};$script:UiLanguage='zh-CN'
$script:TitleLanguage='en';$script:TitleColumn=$null
$script:GlobalSearchQuery='';$script:LocalSearchQuery=''
$script:AttachmentManagerStates=@();$script:CurrentCatalogId='fixture'
$script:TreeById=@{};$script:GlobalSearchMatches=@{};$script:ManuallyChangedSearchNodes=@{};$script:AutoExpandedSearchNodes=@{}
$script:YearSortStates=@{}
$rows=@(for($i=0;$i -lt 4;$i++){
    $row=New-Row;$row.number=$i+1;$row.title="English $i";$row.titleZh="中文 $i";$row.journal="Journal $i";$row
})
$script:CurrentRows=$rows
$script:Data=@{nodes=@(@{id='fixture';kind='catalog';name='Fixture';rows=$rows});recycle=@()}
$script:DataFile=Join-Path $PSScriptRoot 'build\title-paste-check-library.json'
function Record-GridUndo {}
function Sync-CurrentAttachments {}
function Refresh-AllAttachmentManagers {}
function Queue-SearchHighlights {}
function Update-SidebarSearchHighlights {}
function Show-Error([string]$message) {throw $message}
function Set-ClipboardDataWithRetry($data) {$script:CapturedClipboardText=$data.GetText();return $true}
New-GridColumns
$script:LiteratureGrid.ItemsSource=$rows
$script:window.Left=-30000;$script:window.Top=-30000;$script:window.Width=1200;$script:window.Height=550
$script:window.ShowActivated=$false;$script:window.ShowInTaskbar=$false
function Select-TitleCell([int]$index) {
    $grid=$script:LiteratureGrid
    $grid.SelectedCells.Clear()
    $grid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($grid.Items[$index],$script:TitleColumn))
    $grid.CurrentCell=[System.Windows.Controls.DataGridCellInfo]::new($grid.Items[$index],$script:TitleColumn)
}
function Assert-Value($actual,$expected,[string]$label) {
    if([string]$actual -cne [string]$expected){throw "$label expected <$expected>, got <$actual>"}
}
function Pump-Layout {
    $script:LiteratureGrid.UpdateLayout()
    $frame=[System.Windows.Threading.DispatcherFrame]::new()
    [void]$script:window.Dispatcher.BeginInvoke([Action]{$frame.Continue=$false}.GetNewClosure(),[System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    $script:LiteratureGrid.UpdateLayout()
}
function Assert-VisibleTitle([int]$index,[string]$expected) {
    $grid=$script:LiteratureGrid
    $grid.ScrollIntoView($grid.Items[$index],$script:TitleColumn)
    Pump-Layout
    $row=$grid.ItemContainerGenerator.ContainerFromItem($grid.Items[$index])
    $cell=Get-VisibleGridCells $row|Where-Object{$_.Column -eq $script:TitleColumn}|Select-Object -First 1
    $text=Find-VisualDescendant $cell ([System.Windows.Controls.TextBlock])
    if(-not $text){throw 'No displayed title TextBlock.'}
    Assert-Value $text.Text $expected 'displayed title after paste'
}
try {
    $script:window.Show()
    $priorClipboardText=$null
    try{if([System.Windows.Clipboard]::ContainsText()){$priorClipboardText=[System.Windows.Clipboard]::GetText()}}catch{}
    Select-TitleCell 0
    [System.Windows.Forms.Clipboard]::SetText('Clipboard path title')
    Handle-Paste
    Assert-Value $script:CurrentRows[0].title 'Clipboard path title' 'real clipboard path title'
    Assert-VisibleTitle 0 'Clipboard path title'
    $excel=$null;$workbook=$null
    try{
        $excel=New-Object -ComObject Excel.Application
        $excel.Visible=$false;$excel.DisplayAlerts=$false
        $workbook=$excel.Workbooks.Add()
        $sheet=$workbook.Worksheets.Item(1)
        $sheet.Cells.Item(1,1).Value2='Title copied from Excel'
        [void]$sheet.Range('A1').Copy()
        Select-TitleCell 0
        Handle-Paste
        Assert-Value $script:CurrentRows[0].title 'Title copied from Excel' 'Excel single title clipboard paste'
        Assert-VisibleTitle 0 'Title copied from Excel'
        Switch-TitleLanguage
        Select-TitleCell 0
        $sample='结构增强型深度学习加速类固醇等小分子家族的适配体筛选'
        $sheet.Cells.Item(1,1).Value2=$sample
        [void]$sheet.Range('A1').Copy()
        Handle-Paste
        Assert-Value $script:CurrentRows[0].titleZh $sample 'Excel Chinese title paste'
        Assert-VisibleTitle 0 $sample
        $saved=Get-Content -LiteralPath $script:DataFile -Raw -Encoding UTF8|ConvertFrom-Json
        Assert-Value $saved.nodes[0].rows[0].titleZh $sample 'Chinese title saved to disk'
        $script:CurrentRows[0].titleZh='中文 0'
        Switch-TitleLanguage
    }finally{
        if($workbook){$workbook.Close($false)}
        if($excel){$excel.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)}
    }
    Handle-Paste '"Unmatched opening quote'
    Assert-Value $script:CurrentRows[0].title '"Unmatched opening quote' 'single quoted title'
    Assert-Value $script:CurrentRows[0].titleZh '中文 0' 'other language after English paste'
    if($script:LiteratureGrid.SelectedCells.Count -ne 1){throw 'Paste lost the title selection.'}

    Select-TitleCell 1
    Handle-Paste "A multiline`r`n`"title with unmatched quote"
    Assert-Value $script:CurrentRows[1].title "A multiline`r`n`"title with unmatched quote" 'multiline title'
    Assert-Value $script:CurrentRows[2].title 'English 2' 'next row after multiline paste'

    Select-TitleCell 2
    Handle-Paste "First title`r`nSecond title"
    Assert-Value $script:CurrentRows[2].title 'First title' 'first TSV title'
    Assert-Value $script:CurrentRows[3].title 'Second title' 'second TSV title'

    Select-TitleCell 0
    Handle-Paste "English replacement`tJournal replacement"
    Assert-Value $script:CurrentRows[0].title 'English replacement' 'title in table paste'
    Assert-Value $script:CurrentRows[0].journal 'Journal replacement' 'adjacent column in table paste'
    Assert-Value (Get-GridField 3) 'title' 'English title field mapping'
    Assert-Value (Get-SearchFieldValue $script:CurrentRows[0] (Get-ActiveTitleField)) 'English replacement' 'English title search value'

    Select-TitleCell 1
    $script:LiteratureGrid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($script:LiteratureGrid.Items[1],$script:LiteratureGrid.Columns[4]))
    Handle-Paste '"Another quoted title'
    Assert-Value $script:CurrentRows[1].title '"Another quoted title' 'quoted title with multiple cells selected'
    Select-TitleCell 1
    Handle-Paste "`"Line one`r`nLine two`""
    Assert-Value $script:CurrentRows[1].title "Line one`nLine two" 'quoted multiline Excel title'

    $script:TitleLanguage='zh';Update-TitleColumn
    Select-TitleCell 0
    Handle-Paste '中文新标题'
    Assert-Value $script:CurrentRows[0].titleZh '中文新标题' 'Chinese title paste'
    Assert-Value $script:CurrentRows[0].title 'English replacement' 'English title after Chinese paste'
    Assert-Value (Get-GridField 3) 'titleZh' 'Chinese title field mapping'
    Assert-Value (Get-SearchFieldValue $script:CurrentRows[0] (Get-ActiveTitleField)) '中文新标题' 'Chinese title search value'
    if(-not (Copy-SelectedGridCells)){throw 'Title copy failed.'}
    Assert-Value $script:CapturedClipboardText '中文新标题' 'Chinese title copy'
    Clear-SelectedGridCells
    Assert-Value $script:CurrentRows[0].titleZh '' 'Chinese title clear'
    Assert-Value $script:CurrentRows[0].title 'English replacement' 'English title after Chinese clear'

    $script:TitleLanguage='en';Update-TitleColumn
    Select-TitleCell 0
    if(-not (Copy-SelectedGridCells)){throw 'English title copy failed.'}
    Assert-Value $script:CapturedClipboardText 'English replacement' 'English title copy'
    $script:LiteratureGrid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($script:LiteratureGrid.Items[1],$script:TitleColumn))
    if(-not (Copy-SelectedGridCells)){throw 'Multiple title copy failed.'}
    Assert-Value $script:CapturedClipboardText "English replacement`r`n`"Line one`nLine two`"" 'multiple title copy with multiline escaping'
    Clear-SelectedGridCells
    Assert-Value $script:CurrentRows[0].title '' 'first English title clear'
    Assert-Value $script:CurrentRows[1].title '' 'second English title clear'
    Assert-Value $script:CurrentRows[0].titleZh '' 'Chinese title after English clear'
    Assert-Value $script:CurrentRows[1].titleZh '中文 1' 'second Chinese title after English clear'
    $script:LiteratureGrid.Add_CellEditEnding({param($sender,$eventArgs)Commit-GridEdit $eventArgs})
    Select-TitleCell 0
    $script:LiteratureGrid.ScrollIntoView($script:LiteratureGrid.Items[0],$script:TitleColumn)
    Pump-Layout
    if(-not $script:LiteratureGrid.BeginEdit()){throw 'Cannot start editing before paste.'}
    Pump-Layout
    Handle-Paste 'Pasted while editing'
    Assert-Value $script:CurrentRows[0].title 'Pasted while editing' 'paste while title editor is active'
    Assert-VisibleTitle 0 'Pasted while editing'
    'PASS: quoted and multiline single-cell paste, multirow and multicolumn paste, English/Chinese isolation, selection, single/multiple copy, and clear.'
} finally {
    if($null -ne $priorClipboardText){try{[System.Windows.Clipboard]::SetText($priorClipboardText)}catch{}}
    $script:window.Close()
}
