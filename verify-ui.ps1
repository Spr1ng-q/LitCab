Add-Type -AssemblyName PresentationFramework,PresentationCore,WindowsBase
$ErrorActionPreference='Stop'
$tokens=$null;$errors=$null
$ast=[System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'LiteratureDesk.ps1'),[ref]$tokens,[ref]$errors)
if($errors.Count){throw $errors[0]}
foreach($definition in $ast.FindAll({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst]},$false)){
    Invoke-Expression $definition.Extent.Text
}
$script:Data=@{nodes=@();recycle=@()};$script:TreeById=@{};$script:NavTree=[System.Windows.Controls.TreeView]::new();$script:SearchBox=[System.Windows.Controls.TextBox]::new()
$root=@{id='root';parentId=$null;kind='heading';name='Root';order=1;rows=@()}
$child=@{id='child';parentId='root';kind='heading';name='Child';order=2;rows=@()}
$catalog=@{id='cat';parentId='child';kind='catalog';name='Catalog';order=3;rows=@()}
$empty=@{id='empty';parentId=$null;kind='heading';name='Empty';order=4;rows=@()}
$script:Data.nodes=@($root,$child,$catalog,$empty)
Refresh-Tree
if($script:NavTree.Items.Count -ne 2 -or $script:TreeById.root.Items[0].Tag.id -ne 'child' -or $script:TreeById.child.Items[0].Tag.id -ne 'cat'){throw 'Incorrect hierarchy'}
if($script:TreeById.empty.Items.Count -ne 1 -or $script:Data.nodes.Count -ne 4){throw 'Empty heading placeholder incorrect'}
$heading=$script:TreeById.root
$heading.Header.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
if($heading.IsExpanded){throw 'Collapse failed'}
$heading.Header.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
if(-not $heading.IsExpanded){throw 'Expand failed'}
function New-Heading($parentId){$script:createdParent=$parentId}
$script:TreeById.child.ContextMenu.Items[0].RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
if($script:createdParent -ne 'child'){throw 'Child creation lost parent'}
$script:LiteratureGrid=[System.Windows.Controls.DataGrid]::new();$script:CurrentCatalogId='cat';$row=New-Row;$script:CurrentRows=@($row)
New-GridColumns
function Find-Buttons($element){
 if($element -is [System.Windows.Controls.Button] -and $element.Tag -in @('upload','view')){Write-Output $element}
 for($i=0;$i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($element);$i++){Find-Buttons ([System.Windows.Media.VisualTreeHelper]::GetChild($element,$i))}
}
$testWindow=[System.Windows.Window]::new();$testWindow.Width=2100;$testWindow.Height=300;$testWindow.ShowActivated=$false;$testWindow.Content=$script:LiteratureGrid
try {
 $testWindow.Content=$script:NavTree;$testWindow.Show();$script:NavTree.UpdateLayout()
 $expander=$heading.Template.FindName('Expander',$heading)
 if(-not $expander){$expander=$heading.Template.FindName('PART_Expander',$heading)}
 if(-not $expander -or -not $expander.IsEnabled){throw 'Native expander unavailable'}
 $peer=[System.Windows.Automation.Peers.ToggleButtonAutomationPeer]::new($expander)
 $toggle=$peer.GetPattern([System.Windows.Automation.Peers.PatternInterface]::Toggle)
 $toggle.Toggle()
 if($heading.IsExpanded){throw 'Native expander collapse failed'}
 $toggle.Toggle()
 if(-not $heading.IsExpanded){throw 'Native expander expand failed'}
 $emptyHeading=$script:TreeById.empty
 $emptyExpander=$emptyHeading.Template.FindName('Expander',$emptyHeading)
 if(-not $emptyExpander){$emptyExpander=$emptyHeading.Template.FindName('PART_Expander',$emptyHeading)}
 if(-not $emptyExpander -or -not $emptyExpander.IsEnabled){throw 'Empty heading expander unavailable'}
 $emptyPeer=[System.Windows.Automation.Peers.ToggleButtonAutomationPeer]::new($emptyExpander)
 $emptyToggle=$emptyPeer.GetPattern([System.Windows.Automation.Peers.PatternInterface]::Toggle)
 $emptyToggle.Toggle()
 if($emptyHeading.IsExpanded){throw 'Empty heading collapse failed'}
 $emptyToggle.Toggle()
 if(-not $emptyHeading.IsExpanded){throw 'Empty heading expand failed'}
 $testWindow.Content=$script:LiteratureGrid
 $script:LiteratureGrid.ItemsSource=@($row);$testWindow.Show();$script:LiteratureGrid.UpdateLayout()
 $buttons=@(Find-Buttons $script:LiteratureGrid)
 if($buttons.Count -ne 2){throw "Expected two rendered file buttons, got $($buttons.Count)"}
 $upload=$buttons|Where-Object Tag -eq 'upload'
 $upload.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
 if(-not $upload.ContextMenu -or $upload.ContextMenu.Items.Count -ne 4){throw 'Upload menu did not open'}
 function Add-Attachments($row,$kind){$script:uploadTarget=$row.id;$script:uploadKind=$kind}
 $upload.ContextMenu.Items[0].RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
 if($script:uploadTarget -ne $row.id -or $script:uploadKind -ne 'original'){throw 'Upload dispatch lost row'}
 $upload.ContextMenu.IsOpen=$false
 $view=$buttons|Where-Object Tag -eq 'view';$view.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
 if(-not $view.ContextMenu){throw 'View menu did not open'}
 if(@($view.ContextMenu.Items|Where-Object IsEnabled).Count -ne 0){throw 'Empty attachments must be disabled'}
 $view.ContextMenu.IsOpen=$false
 Write-Output 'PASS: nested hierarchy, expand/collapse, parent context, rendered upload button/menu dispatch, disabled empty attachments.'
} finally {$testWindow.Close()}
