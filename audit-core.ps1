Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase
$ErrorActionPreference='Stop'
$tokens=$null;$errors=$null
$source=Join-Path $PSScriptRoot 'LiteratureDesk.ps1'
$ast=[System.Management.Automation.Language.Parser]::ParseFile($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw $errors[0]}
foreach($definition in $ast.FindAll({param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst]},$false)){
    Invoke-Expression $definition.Extent.Text
}
$xamlAssignment=$ast.Find({param($node) $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '[xml]$xaml'},$false)
if(-not $xamlAssignment){throw '主界面 XAML 未找到。'}
$xaml=Invoke-Expression $xamlAssignment.Right.Extent.Text
$reader=[System.Xml.XmlNodeReader]::new([xml]$xaml)
$window=[System.Windows.Markup.XamlReader]::Load($reader)
foreach($name in @('MainLayout','SidebarSplitter','SearchBox','GlobalSearchButton','LocalSearchBox','LocalSearchButton','NavTree','AddHeadingButton','AddCatalogButton','CollapseAllButton','CollapseAllIcon','RecycleButton','PageTitle','PageSubtitle','AddRowButton','ExportButton','SettingsButton','BackupButton','LiteratureGrid','StatusText')){
    $control=$window.FindName($name)
    if(-not $control){throw "主界面缺少控件：$name"}
    Set-Variable -Scope Script -Name $name -Value $control
}
$script:window=$window
New-GridColumns
if($script:LiteratureGrid.Columns.Count -ne 9){throw '文献表格列数不正确。'}
$dialog=[System.Windows.Window]::new()
Apply-DialogAppearance $dialog
if(-not $dialog.Resources['PrimaryButtonStyle']){throw '弹窗样式未正确加载。'}
function Assert-Audit($condition,[string]$message){if(-not $condition){throw $message}}
function Refresh-Tree {}
function Refresh-Grid {}

$auditRoot=Join-Path ([IO.Path]::GetTempPath()) ('LiteratureDesk-Audit-'+[guid]::NewGuid().ToString('N'))
$resolvedTemp=[IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\')+'\'
$resolvedAudit=[IO.Path]::GetFullPath($auditRoot)
if(-not $resolvedAudit.StartsWith($resolvedTemp,[StringComparison]::OrdinalIgnoreCase)){throw '临时目录不在系统临时位置内。'}
New-Item -ItemType Directory -Path $auditRoot -ErrorAction Stop|Out-Null
try {
    $script:FilesRoot=Join-Path $auditRoot 'files'
    $script:DataFile=Join-Path $auditRoot 'library.json'
    New-Item -ItemType Directory -Path $script:FilesRoot|Out-Null
    $script:Data=@{nodes=@();recycle=@()}
    $script:UndoStack=[System.Collections.Generic.List[object]]::new()
    $script:AttachmentManagerStates=[System.Collections.Generic.List[object]]::new()
    $script:YearSortStates=@{}
    $script:YearDescending=$false
    $script:StatusText=[System.Windows.Controls.TextBlock]::new()

    $parsed=ConvertFrom-ClipboardTable "2025`tTitle`r`n2024`t`"Quoted`r`nline`"`r`n"
    Assert-Audit ($parsed.Count -eq 2 -and $parsed[0][0] -eq '2025' -and $parsed[1][1] -eq "Quoted`nline") 'Excel 剪贴板解析错误。'

    $first=New-Row;$first.year='2023';$first.title='First'
    $second=New-Row;$second.year='2025';$second.title='Second'
    $third=New-Row;$third.year='2024';$third.title='Third'
    $catalog=@{id='cat';kind='catalog';name='Catalog';parentId=$null;order=1;rows=@($first,$second,$third)}
    $script:Data.nodes=@($catalog)
    $script:CurrentCatalogId='cat';$script:CurrentRows=$catalog.rows
    $yearColumn=$script:LiteratureGrid.Columns|Where-Object{[string]$_.Header -eq '年份'}|Select-Object -First 1
    $script:LiteratureGrid.ItemsSource=$catalog.rows
    Save-Data
    Invoke-YearSortCycle $yearColumn
    Assert-Audit ((@($catalog.rows|ForEach-Object year) -join ',') -eq '2025,2024,2023') '年份降序错误。'
    Invoke-YearSortCycle $yearColumn
    Assert-Audit ((@($catalog.rows|ForEach-Object year) -join ',') -eq '2023,2024,2025') '年份升序错误。'
    Invoke-YearSortCycle $yearColumn
    Assert-Audit ((@($catalog.rows|ForEach-Object year) -join ',') -eq '2023,2025,2024') '年份排序复位错误。'
    Undo-GridAction
    Assert-Audit ((@((Find-Node 'cat').rows|ForEach-Object year) -join ',') -eq '2023,2024,2025') '排序撤销后的数据错误。'
    Assert-Audit ($script:YearSortStates['cat'].phase -eq 2) '排序撤销后的阶段错误。'
    Clear-CurrentYearSort
    Assert-Audit (-not $script:YearSortStates.ContainsKey('cat') -and $null -eq $yearColumn.SortDirection) '清除年份排序状态失败。'

    $oldRow=$first
    $newRow=New-Row;$newRow.id=$oldRow.id;$newRow.title='Updated'
    $script:Data.nodes=@(@{id='cat';kind='catalog';name='Catalog';parentId=$null;order=1;rows=@($newRow)})
    $state=@{rowId=[string]$oldRow.id;row=$oldRow}
    $resolved=Get-ManagedAttachmentRow $state
    Assert-Audit ([object]::ReferenceEquals($resolved,$newRow) -and [object]::ReferenceEquals($state.row,$newRow)) '文件管理窗口未重新绑定当前文献。'

    $sourceRow=New-Row;$sourceRow.title='Source'
    $sourceCatalog=@{id='source-cat';kind='catalog';name='Source';parentId=$null;order=1;rows=@($sourceRow)}
    $script:Data.nodes=@($sourceCatalog)
    $sourceFolder=Join-Path (Get-AttachmentFolder $sourceRow) 'original'
    New-Item -ItemType Directory -Path $sourceFolder -Force|Out-Null
    $sourceFile=Join-Path $sourceFolder 'paper.pdf'
    [IO.File]::WriteAllText($sourceFile,'audit')
    [void](Sync-RowAttachments $sourceRow)
    Save-Data
    $script:ClipboardNodeId='source-cat';$script:ClipboardNodeCut=$false
    Paste-Node $null
    Assert-Audit ($script:Data.nodes.Count -eq 2) '复制目录未生成副本。'
    $copy=$script:Data.nodes|Where-Object{$_.id -ne 'source-cat'}|Select-Object -First 1
    Assert-Audit ($copy.rows.Count -eq 1 -and @($copy.rows[0].attachments.original).Count -eq 1) '复制目录未保留附件。'
    Assert-Audit (Test-Path -LiteralPath (Get-ManagedPath $copy.rows[0].attachments.original[0]) -PathType Leaf) '复制目录附件文件缺失。'

    $targetRow=New-Row;$sourceCatalog.rows+=@($targetRow)
    $fileItem=@(Get-AttachmentListItems $sourceRow)[0]
    Set-ManagedAttachmentClipboard $sourceRow @($fileItem) $false $null
    Paste-ManagedAttachments $targetRow $null
    Assert-Audit (@(Get-AttachmentListItems $targetRow).Count -eq 1 -and @(Get-AttachmentListItems $sourceRow).Count -eq 1) '附件复制未保留源文件和目标文件。'
    $cutTarget=New-Row;$sourceCatalog.rows+=@($cutTarget)
    Set-ManagedAttachmentClipboard $sourceRow @($fileItem) $true $null
    Paste-ManagedAttachments $cutTarget $null
    Assert-Audit (@(Get-AttachmentListItems $cutTarget).Count -eq 1 -and @(Get-AttachmentListItems $sourceRow).Count -eq 0) '附件剪切未正确移动文件。'

    $beforeNodes=$script:Data.nodes.Count
    $beforeDirectories=@(Get-ChildItem -LiteralPath $script:FilesRoot -Directory).Count
    $sourceRow.attachments.original=@('missing-file.pdf')
    $failed=$false
    try{Paste-Node $null}catch{$failed=$true}
    Assert-Audit $failed '缺失附件时复制目录应失败。'
    Assert-Audit ($script:Data.nodes.Count -eq $beforeNodes) '复制失败后留下了目录节点。'
    Assert-Audit (@(Get-ChildItem -LiteralPath $script:FilesRoot -Directory).Count -eq $beforeDirectories) '复制失败后留下了附件目录。'
    Save-Data
    $undoFolder=Join-Path $script:FilesRoot 'undo-folder'
    New-Item -ItemType Directory -Path $undoFolder|Out-Null
    $undoFile=Join-Path $undoFolder 'file.txt'
    [IO.File]::WriteAllText($undoFile,'before')
    Record-GridUndo '临时附件' @($undoFolder)
    [IO.File]::WriteAllText($undoFile,'after')
    Undo-GridAction
    Assert-Audit (Test-Path -LiteralPath $undoFile -PathType Leaf) '撤销删除了后来修改过的附件。'
    Record-GridUndo '临时附件' @($undoFolder)
    Undo-GridAction
    Assert-Audit (-not (Test-Path -LiteralPath $undoFolder)) '撤销未清理未修改的附件目录。'
    Write-Output 'PASS: PowerShell 5.1 syntax, WPF XAML, Excel parsing, year sort and undo, manager row rebinding, attachment copy/cut, catalog copy and rollback, safe undo cleanup.'
} finally {
    if($resolvedAudit.StartsWith($resolvedTemp,[StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $resolvedAudit)){
        Remove-Item -LiteralPath $resolvedAudit -Recurse -Force
    }
}
