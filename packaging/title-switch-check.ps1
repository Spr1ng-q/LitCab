Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase,System.Xaml
$ErrorActionPreference='Stop'
$source=Join-Path (Split-Path -Parent $PSScriptRoot) 'LiteratureDesk.ps1'
$tokens=$null;$parseErrors=$null
$ast=[System.Management.Automation.Language.Parser]::ParseFile($source,[ref]$tokens,[ref]$parseErrors)
if($parseErrors.Count){throw $parseErrors[0]}
foreach($definition in $ast.FindAll({param($node)$node -is [System.Management.Automation.Language.FunctionDefinitionAst]},$false)){
    Invoke-Expression $definition.Extent.Text
}
$assignment=$ast.Find({param($node)$node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '[xml]$xaml'},$false)
$markup=Invoke-Expression $assignment.Right.Extent.Text
$reader=[System.Xml.XmlNodeReader]::new([xml]$markup)
$script:window=[System.Windows.Markup.XamlReader]::Load($reader)
$script:LiteratureGrid=$script:window.FindName('LiteratureGrid')
$script:EnglishLabels=@{};$script:ChineseLabels=@{};$script:UiLanguage='zh-CN'
$script:TitleLanguage='en';$script:TitleColumn=$null
$script:GlobalSearchQuery='';$script:LocalSearchQuery=''
$script:AttachmentManagerStates=@();$script:CurrentCatalogId='fixture'
$script:YearSortStates=@{}
$script:TreeById=@{};$script:GlobalSearchMatches=@{};$script:ManuallyChangedSearchNodes=@{};$script:AutoExpandedSearchNodes=@{}
$script:StatusText=$script:window.FindName('StatusText')
$script:CurrentRows=@(for($i=0;$i -lt 90;$i++){
    $row=New-Row;$row.number=$i+1;$row.title="English title $i " + ('long title '*($i%4))
    if($i%5 -eq 0){$row.titleZh="Chinese title $i"}
    $row.year=[string](2020+$i%6);$row.content="Content $i";$row.journal="Journal $i";$row
})
$script:Data=@{nodes=@(@{id='fixture';kind='catalog';name='Fixture';rows=$script:CurrentRows});recycle=@()}
$before=ConvertTo-Json -InputObject $script:CurrentRows -Depth 20 -Compress
New-GridColumns
$script:LiteratureGrid.ItemsSource=$script:CurrentRows
function Save-Data {}
function Record-GridUndo {}
$script:LiteratureGrid.Add_CellEditEnding({param($sender,$eventArgs)Commit-GridEdit $eventArgs})
$script:window.Left=-30000;$script:window.Top=-30000;$script:window.Width=1200;$script:window.Height=550
$script:window.ShowActivated=$false;$script:window.ShowInTaskbar=$false
function Pump-Layout {
    $script:LiteratureGrid.UpdateLayout()
    $frame=[System.Windows.Threading.DispatcherFrame]::new()
    [void]$script:window.Dispatcher.BeginInvoke([Action]{$frame.Continue=$false}.GetNewClosure(),[System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    $script:LiteratureGrid.UpdateLayout()
}
function Assert-RenderedTitles([string]$phase) {
    foreach($container in @(Get-VisibleGridRows $script:LiteratureGrid)){
        foreach($cell in @(Get-VisibleGridCells $container)){
            $field=switch([int]$cell.Column.DisplayIndex){3 {Get-ActiveTitleField} 4 {'journal'} 5 {'content'} default {''}}
            if(-not $field){continue}
            $text=Find-VisualDescendant $cell ([System.Windows.Controls.TextBlock])
            $expected=Get-SearchFieldValue $container.Item $field
            if($text -and $text.Text -cne $expected){throw "$phase row $($container.Item.number): expected '$expected', got '$($text.Text)'"}
        }
    }
}
function Find-ColumnHeader($parent,$column) {
    if($parent -is [System.Windows.Controls.Primitives.DataGridColumnHeader] -and $parent.Column -eq $column){return $parent}
    for($i=0;$i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($parent);$i++){
        $found=Find-ColumnHeader ([System.Windows.Media.VisualTreeHelper]::GetChild($parent,$i)) $column
        if($found){return $found}
    }
}
try {
    $script:window.Show();Pump-Layout
    foreach($index in 0..8){
        $column=$script:LiteratureGrid.Columns[$index]
        $script:LiteratureGrid.ScrollIntoView($script:CurrentRows[0],$column);Pump-Layout
        $header=Find-ColumnHeader $script:LiteratureGrid $column
        if(-not $header){throw "Missing header for column $index"}
        $grip=$header.Template.FindName('ColumnResizeGrip',$header)
        $resizable=$index -in @(3,4,5,6,8)
        if($column.CanUserResize -ne $resizable){throw "Unexpected resize permission for column $index"}
        $expectedVisibility=if($resizable){'Visible'}else{'Collapsed'}
        if([string]$grip.Visibility -ne $expectedVisibility){$firstThumb=Find-VisualDescendant $header ([System.Windows.Controls.Primitives.Thumb]);throw "Unexpected resize handle visibility for column $index : found=$($null -ne $grip), first=$($firstThumb.Name), visibility=$($grip.Visibility)"}
    }
    $script:LiteratureGrid.ScrollIntoView($script:CurrentRows[0],$script:TitleColumn);Pump-Layout
    $header=Find-ColumnHeader $script:LiteratureGrid $script:TitleColumn
    $grip=$header.Template.FindName('ColumnResizeGrip',$header)
    $initialWidth=$script:TitleColumn.ActualWidth
    $started=[System.Windows.Controls.Primitives.DragStartedEventArgs]::new(0,0)
    $started.RoutedEvent=[System.Windows.Controls.Primitives.Thumb]::DragStartedEvent
    $grip.RaiseEvent($started)
    if(-not $script:ColumnResizeState){throw 'Column resize did not start.'}
    foreach($offset in @(60,20,-15)){
        # Drive the actual routed handler with a simulated absolute pointer offset.
        $script:ColumnResizeState.startX=([System.Windows.Input.Mouse]::GetPosition($script:window)).X-$offset
        $delta=[System.Windows.Controls.Primitives.DragDeltaEventArgs]::new(0,0)
        $delta.RoutedEvent=[System.Windows.Controls.Primitives.Thumb]::DragDeltaEvent
        $grip.RaiseEvent($delta);Pump-Layout
        if([Math]::Abs($script:TitleColumn.Width.Value-($initialWidth+$offset)) -gt 0.1){throw 'Column resize reversed or accumulated the wrong distance.'}
    }
    $completed=[System.Windows.Controls.Primitives.DragCompletedEventArgs]::new(0,0,$false)
    $completed.RoutedEvent=[System.Windows.Controls.Primitives.Thumb]::DragCompletedEvent
    $grip.RaiseEvent($completed)
    if($script:ColumnResizeState){throw 'Column resize did not finish.'}
    $mouseUp=[System.Windows.Input.MouseButtonEventArgs]::new([System.Windows.Input.Mouse]::PrimaryDevice,[Environment]::TickCount,[System.Windows.Input.MouseButton]::Left)
    $mouseUp.RoutedEvent=[System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent
    $grip.RaiseEvent($mouseUp);Pump-Layout
    if($script:TitleLanguage -ne 'en'){throw 'Resizing the title column switched its language.'}
    $yearColumn=$script:LiteratureGrid.Columns[2]
    foreach($expectedDirection in @('Descending','Ascending','')){
        Invoke-YearSortCycle $yearColumn;Pump-Layout
        if([string]$yearColumn.SortDirection -cne $expectedDirection){throw 'Year sorting no longer cycles through descending, ascending, and original order.'}
    }
    if($before -cne (ConvertTo-Json -InputObject $script:CurrentRows -Depth 20 -Compress)){throw 'Year sorting did not restore the original data order.'}
    $script:LiteratureGrid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($script:CurrentRows[0],$script:TitleColumn))
    $script:LiteratureGrid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($script:CurrentRows[2],$script:LiteratureGrid.Columns[5]))
    $selection=@($script:LiteratureGrid.SelectedCells|ForEach-Object{"$($_.Item.id)/$($_.Column.DisplayIndex)"}) -join ','
    foreach($search in @('','English','Chinese','')){
        $script:GlobalSearchQuery=$search
        foreach($language in @('en','zh','en','zh')){
            if($script:TitleLanguage -ne $language){Switch-TitleLanguage}else{Update-TitleColumn}
            Pump-Layout
            $actualSelection=@($script:LiteratureGrid.SelectedCells|ForEach-Object{"$($_.Item.id)/$($_.Column.DisplayIndex)"}) -join ','
            if($selection -cne $actualSelection){throw 'Title switching changed the selected cells.'}
            foreach($index in @(0,12,32,65,89,20,0)){
                $script:LiteratureGrid.ScrollIntoView($script:CurrentRows[$index],$script:TitleColumn)
                Pump-Layout
                Assert-RenderedTitles "$search/$language/$index before highlighting"
                Update-RealizedSearchHighlights;Pump-Layout
                Assert-RenderedTitles "$search/$language/$index after highlighting"
            }
        }
    }
    $after=ConvertTo-Json -InputObject $script:CurrentRows -Depth 20 -Compress
    if($before -cne $after){throw 'Rendering or switching changed stored row data.'}
    $script:GlobalSearchQuery=''
    $row=$script:CurrentRows[0]
    foreach($language in @('en','zh')){
        if($script:TitleLanguage -ne $language){Switch-TitleLanguage};Pump-Layout
        $field=Get-ActiveTitleField
        $other=if($language -eq 'en'){'titleZh'}else{'title'}
        $otherValue=Get-SearchFieldValue $row $other
        $script:LiteratureGrid.ScrollIntoView($row,$script:TitleColumn);Pump-Layout
        $script:LiteratureGrid.CurrentCell=[System.Windows.Controls.DataGridCellInfo]::new($row,$script:TitleColumn)
        if(-not $script:LiteratureGrid.BeginEdit()){throw 'Could not start title editing.'};Pump-Layout
        $container=$script:LiteratureGrid.ItemContainerGenerator.ContainerFromItem($row)
        $cell=Get-VisibleGridCells $container|Where-Object{$_.Column -eq $script:TitleColumn}|Select-Object -First 1
        $editor=Find-VisualDescendant $cell ([System.Windows.Controls.TextBox])
        if(-not $editor){throw 'Title editor was not created.'}
        $editor.Text="Manual $language title"
        Switch-TitleLanguage;Pump-Layout
        if((Get-SearchFieldValue $row $field) -cne "Manual $language title"){throw 'Title edit was not committed before switching.'}
        if((Get-SearchFieldValue $row $other) -cne $otherValue){throw 'Title edit crossed into the other language.'}
        Assert-RenderedTitles "after $language edit"
    }
    'PASS: movable/fixed column grips, routed resizing and direction reversal, no title toggle on resize, three-state year sorting, bilingual titles, recycled rows, scrolling, search highlights, selection, active editing, and source data integrity.'
} finally {$script:window.Close()}
