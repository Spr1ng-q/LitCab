Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase,System.Xaml
$ErrorActionPreference='Stop'
$source=Join-Path (Split-Path -Parent $PSScriptRoot) 'LiteratureDesk.ps1'
$tokens=$null;$errors=$null
$ast=[System.Management.Automation.Language.Parser]::ParseFile($source,[ref]$tokens,[ref]$errors)
if($errors.Count){throw $errors[0]}
foreach($definition in $ast.FindAll({param($node)$node -is [System.Management.Automation.Language.FunctionDefinitionAst]},$false)){Invoke-Expression $definition.Extent.Text}
$assignment=$ast.Find({param($node)$node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '[xml]$xaml'},$false)
$markup=Invoke-Expression $assignment.Right.Extent.Text
$script:window=[System.Windows.Markup.XamlReader]::Load([System.Xml.XmlNodeReader]::new([xml]$markup))
$script:LiteratureGrid=$script:window.FindName('LiteratureGrid')
$script:StatusText=$script:window.FindName('StatusText')
$script:EnglishLabels=@{};$script:ChineseLabels=@{};$script:UiLanguage='zh-CN';$script:TitleLanguage='en'
$script:YearSortStates=@{};$script:GlobalSearchQuery='';$script:LocalSearchQuery='';$script:CurrentCatalogId='fixture'
$script:CurrentRows=@(for($i=0;$i -lt 300;$i++){
    $row=New-Row;$row.number=$i+1;$row.title="Title $i "+('variable height content '*($i%6));$row
})
New-GridColumns
Initialize-GridScrolling $script:LiteratureGrid
$script:LiteratureGrid.ItemsSource=$script:CurrentRows
$script:window.Left=-30000;$script:window.Top=-30000;$script:window.Width=1200;$script:window.Height=550
$script:window.ShowActivated=$false;$script:window.ShowInTaskbar=$false
function Pump([int]$milliseconds=20){
    $script:LiteratureGrid.UpdateLayout()
    $frame=[System.Windows.Threading.DispatcherFrame]::new()
    $timer=[System.Windows.Threading.DispatcherTimer]::new()
    $timer.Interval=[TimeSpan]::FromMilliseconds($milliseconds)
    $timer.Add_Tick({$timer.Stop();$frame.Continue=$false}.GetNewClosure())
    $timer.Start();[System.Windows.Threading.Dispatcher]::PushFrame($frame)
    $script:LiteratureGrid.UpdateLayout()
}
function Wheel([int]$delta){
    $event=[System.Windows.Input.MouseWheelEventArgs]::new([System.Windows.Input.Mouse]::PrimaryDevice,[Environment]::TickCount,$delta)
    $event.RoutedEvent=[System.Windows.UIElement]::PreviewMouseWheelEvent
    $script:LiteratureGrid.RaiseEvent($event)
    if(-not $event.Handled){throw 'Wheel was not handled by continuous scrolling.'}
}
function Wait-Wheel {
    for($i=0;$i -lt 40 -and $script:GridWheelScrollState;$i++){Pump}
    if($script:GridWheelScrollState){throw 'Wheel animation did not finish.'}
}
function Assert-Offset([double]$expected,[string]$label){
    if([Math]::Abs($script:viewer.VerticalOffset-$expected) -gt 1){throw "$label expected $expected, got $($script:viewer.VerticalOffset)"}
}
try{
    $script:window.Show();Pump
    $script:viewer=Find-VisualDescendant $script:LiteratureGrid ([System.Windows.Controls.ScrollViewer])
    if([System.Windows.Controls.VirtualizingPanel]::GetScrollUnit($script:LiteratureGrid) -ne 'Pixel'){throw 'Grid is still scrolling by item.'}
    if(-not $script:viewer.CanContentScroll -or $script:viewer.IsDeferredScrollingEnabled){throw 'Virtualized live scrolling is not enabled.'}
    if($script:viewer.ViewportHeight -lt 100){throw 'Scroll offsets are not measured in pixels.'}
    $script:viewer.ScrollToVerticalOffset(200);Pump
    Assert-Offset 200 'initial pixel offset'
    Wheel -120
    Pump 24
    if($script:viewer.VerticalOffset -le 200 -or $script:viewer.VerticalOffset -ge 248){throw 'Wheel did not move through intermediate pixel offsets.'}
    Wait-Wheel;Assert-Offset 248 'one wheel notch'
    Wheel -30;Wait-Wheel;Assert-Offset 260 'small high-resolution delta'
    Wheel -120;Wheel 120;Wait-Wheel;Assert-Offset 260 'wheel direction reversal'
    Wheel -120
    $bar=$script:viewer.Template.FindName('PART_VerticalScrollBar',$script:viewer)
    if(-not $bar){throw 'Missing vertical scrollbar.'}
    $down=[System.Windows.Input.MouseButtonEventArgs]::new([System.Windows.Input.Mouse]::PrimaryDevice,[Environment]::TickCount,[System.Windows.Input.MouseButton]::Left)
    $down.RoutedEvent=[System.Windows.UIElement]::PreviewMouseDownEvent
    $bar.RaiseEvent($down)
    if($script:GridWheelScrollState){throw 'Scrollbar did not take control from wheel animation.'}
    $script:viewer.ScrollToVerticalOffset(237.5);Pump 220
    Assert-Offset 237.5 'scrollbar fractional offset without row snapping'
    if(@(Get-VisibleGridRows $script:LiteratureGrid).Count -ge $script:CurrentRows.Count){throw 'Row virtualization was disabled.'}
    $script:viewer.ScrollToTop();Pump
    Wheel 120;Wait-Wheel;Assert-Offset 0 'top boundary'
    $script:viewer.ScrollToBottom();Pump
    Wheel -120;Wait-Wheel
    Assert-Offset $script:viewer.ScrollableHeight 'bottom boundary'
    'PASS: pixel offsets, smooth intermediate wheel movement, high-resolution deltas, direction reversal, live scrollbar takeover, no row snapping, row virtualization, and scroll boundaries.'
}finally{Stop-GridWheelScroll;$script:window.Close()}
