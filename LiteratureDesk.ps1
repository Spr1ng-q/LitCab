Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Windows.Forms, System.Drawing

try {
    Add-Type -TypeDefinition @'
using System.Runtime.InteropServices;
public static class LitCabTaskbarIdentity {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    public static extern int SetCurrentProcessExplicitAppUserModelID(string appId);
}
'@
    [void][LitCabTaskbarIdentity]::SetCurrentProcessExplicitAppUserModelID('LitCab.Desktop')
} catch {}

if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'LitCabClipboardSequence.dll')) {
    Add-Type -Path (Join-Path $PSScriptRoot 'LitCabClipboardSequence.dll')
} elseif (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'LitIsleClipboardSequence.dll')) {
    Add-Type -Path (Join-Path $PSScriptRoot 'LitIsleClipboardSequence.dll')
} elseif (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'LiteratureClipboardSequence.dll')) {
    Add-Type -Path (Join-Path $PSScriptRoot 'LiteratureClipboardSequence.dll')
} else {
Add-Type -TypeDefinition @'
using System.Runtime.InteropServices;
public static class LiteratureClipboardSequence {
    [DllImport("user32.dll")]
    public static extern uint GetClipboardSequenceNumber();
}
'@
}

$ErrorActionPreference = 'Stop'
$script:IsInstalled = Test-Path -LiteralPath (Join-Path $PSScriptRoot 'installed.marker')
$script:LogFile = if ($script:IsInstalled) { Join-Path (Join-Path $env:LOCALAPPDATA 'LiteratureDesk') 'runtime.log' } else { Join-Path $PSScriptRoot 'runtime.log' }
trap {
    $details="$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [未处理异常] $($_.Exception.ToString())`r`n$($_.ScriptStackTrace)`r`n"
    try {New-Item -ItemType Directory -Force -Path (Split-Path -Parent $script:LogFile)|Out-Null;[IO.File]::AppendAllText($script:LogFile,$details,[Text.UTF8Encoding]::new($false))}catch{}
    [System.Windows.MessageBox]::Show("程序意外停止：$($_.Exception.Message)`n`n详细信息已写入 runtime.log。",'LitCab','OK','Error') | Out-Null
    exit 1
}
$script:RestoreEventCreated=$false
$script:RestoreEvent=[System.Threading.EventWaitHandle]::new($false,[System.Threading.EventResetMode]::AutoReset,'Local\LitCabRestore',[ref]$script:RestoreEventCreated)
$script:InstanceMutex=[System.Threading.Mutex]::new($false,'Local\LiteratureDeskLibrary')
try{$instanceAcquired=$script:InstanceMutex.WaitOne(0)}
catch [System.Threading.AbandonedMutexException]{$instanceAcquired=$true}
if(-not $instanceAcquired){
    if(-not $script:RestoreEventCreated){[void]$script:RestoreEvent.Set()}
    else{[System.Windows.MessageBox]::Show('LitCab已在运行，请切换到已打开的窗口。','LitCab','OK','Information')|Out-Null}
    $script:RestoreEvent.Dispose()
    $script:InstanceMutex.Dispose()
    return
}
$script:ExitRequested=$false
$script:TrayHiddenWindows=[System.Collections.Generic.List[object]]::new()
$script:AppRoot = Join-Path $env:LOCALAPPDATA 'LiteratureDesk'
$script:DataFile = Join-Path $script:AppRoot 'library.json'
$script:FilesRoot = Join-Path $script:AppRoot 'files'
$script:Data = $null
$script:CurrentCatalogId = $null
$script:CurrentRows = @()
$script:YearDescending = $false
$script:YearSortStates = @{}
$script:TreeById = @{}
$script:ExpansionState = @{}
$script:CopiedLiterature = $null
$script:CutLiterature = $null
$script:LiteratureClipboardToken = $null
$script:LiteratureClipboardLocalOnly = $false
$script:LiteratureClipboardSequence = [uint32]0
$script:UndoStack = [System.Collections.Generic.List[object]]::new()
$script:LastSavedJson = $null
$script:ManagedAttachmentClipboard = $null
$script:AttachmentManagerStates = [System.Collections.Generic.List[object]]::new()
$script:ClipboardNodeCut = $false
$script:AllowGridEdit = $false
$script:SidebarFontSize = 16
$script:TableFontSize = 15
$script:UiLanguage = 'zh-CN'
$script:TitleLanguage = 'en'
$script:TitleColumn = $null
$script:GlobalSearchQuery = ''
$script:LocalSearchQuery = ''
$script:GlobalSearchMatches = @{}
$script:AutoExpandedSearchNodes = @{}
$script:ManuallyChangedSearchNodes = @{}
$script:UpdatingSearchExpansion = $false

try { New-Item -ItemType Directory -Force -Path $script:AppRoot, $script:FilesRoot | Out-Null }
catch {
    $script:AppRoot = Join-Path $PSScriptRoot 'user-data'
    $script:DataFile = Join-Path $script:AppRoot 'library.json'
    $script:FilesRoot = Join-Path $script:AppRoot 'files'
    New-Item -ItemType Directory -Force -Path $script:AppRoot, $script:FilesRoot | Out-Null
}
$script:SettingsFile = if ($script:IsInstalled) { Join-Path $script:AppRoot 'settings.json' } else { Join-Path $PSScriptRoot 'settings.json' }
$script:LogFile = if ($script:IsInstalled) { Join-Path $script:AppRoot 'runtime.log' } else { Join-Path $PSScriptRoot 'runtime.log' }
$script:SidebarStateFile = Join-Path $script:AppRoot 'sidebar-state.json'
if(Test-Path -LiteralPath $script:SettingsFile){
    try {
        $savedSettings=Get-Content -LiteralPath $script:SettingsFile -Raw -Encoding UTF8|ConvertFrom-Json
        if(-not [string]::IsNullOrWhiteSpace($savedSettings.filesRoot)){$script:FilesRoot=[IO.Path]::GetFullPath([string]$savedSettings.filesRoot)}
        if($savedSettings.sidebarFontSize -ge 12 -and $savedSettings.sidebarFontSize -le 24){$script:SidebarFontSize=[int]$savedSettings.sidebarFontSize}
        if($savedSettings.tableFontSize -ge 12 -and $savedSettings.tableFontSize -le 24){$script:TableFontSize=[int]$savedSettings.tableFontSize}
        if($savedSettings.language -eq 'en-US'){$script:UiLanguage='en-US'}
    } catch {throw "无法读取附件保存设置：$($_.Exception.Message)"}
}
try {New-Item -ItemType Directory -Force -Path $script:FilesRoot|Out-Null}catch{}
if (-not $script:Data) { $script:Data = @{ nodes=@(); recycle=@() } }
if (-not $script:Data.ContainsKey('nodes')) { $script:Data.nodes=@() }
if (-not $script:Data.ContainsKey('recycle')) { $script:Data.recycle=@() }

$localePath=Join-Path $PSScriptRoot 'locales\en-US.json'
$script:EnglishLabels=@{}
$script:ChineseLabels=@{}
if(Test-Path -LiteralPath $localePath){
    $localeData=Get-Content -LiteralPath $localePath -Raw -Encoding UTF8|ConvertFrom-Json
    foreach($entry in $localeData.PSObject.Properties){
        $script:EnglishLabels[[string]$entry.Name]=[string]$entry.Value
        $script:ChineseLabels[[string]$entry.Value]=[string]$entry.Name
    }
}
function L([string]$value) {
    if([string]::IsNullOrEmpty($value)){return $value}
    if($script:UiLanguage -eq 'en-US'){
        if($script:EnglishLabels.ContainsKey($value)){return $script:EnglishLabels[$value]}
        if($value -match '^(\d+) 篇文献$'){return "$($Matches[1]) papers"}
        if($value -match '^当前：(.*)$'){return "Current: $($Matches[1])"}
        if($value -match '^文献：(.*)$'){return "Paper: $($Matches[1])"}
        if($value -match '^复制选中的 (\d+) 篇文献$'){return "Copy $($Matches[1]) selected papers"}
        if($value -match '^剪切选中的 (\d+) 篇文献$'){return "Cut $($Matches[1]) selected papers"}
        if($value -match '^(\d+) 个文件。复制或剪切后，可在另一篇文献的文件管理窗口粘贴；上传时间按此设备上的文件创建时间显示。$'){return "$($Matches[1]) files. Copy or cut files, then paste them into another paper's file manager. Added dates use file creation times on this device."}
        if($value -match '^全局搜索找到 (\d+) 个标题或目录。浅黄色标记为全局匹配。$'){return "Global search found $($Matches[1]) headings or catalogs. Light yellow marks global matches."}
        if($value -match '^已复制 (\d+) 篇文献。右键目录表格空白处选择粘贴文献。$'){return "Copied $($Matches[1]) papers. Right-click a catalog's empty table area to paste."}
        if($value -match '^已剪切 (\d+) 篇文献。右键目标目录表格空白处选择粘贴文献。$'){return "Cut $($Matches[1]) papers. Right-click the destination catalog's empty table area to paste."}
        if($value -match '^已粘贴 (\d+) 篇文献。$'){return "Pasted $($Matches[1]) papers."}
        if($value -match '^已移动 (\d+) 篇文献。$'){return "Moved $($Matches[1]) papers."}
        if($value -match '^已清空 (\d+) 个单元格。$'){return "Cleared $($Matches[1]) cells."}
        if($value -match '^已复制 (\d+) 个单元格所在区域。$'){return "Copied a range containing $($Matches[1]) cells."}
        if($value -match '^已从 Excel 粘贴 (\d+) 行、(\d+) 个可编辑列。$'){return "Pasted $($Matches[1]) rows and $($Matches[2]) editable columns from Excel."}
        if($value -match '^删除 \[(.*)\] 及其所有下级内容？删除后可从回收站恢复。$'){return "Move [$($Matches[1])] and all its children to the Recycle Bin? You can restore them later."}
        if($value -match '^将文献 \[(.*)\] 移入回收站？其上传文件会一并保留。$'){return "Move paper [$($Matches[1])] to the Recycle Bin? Its files will be retained."}
        if($value -match '^将选中的 (\d+) 篇文献移入回收站？其上传文件会一并保留。$'){return "Move $($Matches[1]) selected papers to the Recycle Bin? Their files will be retained."}
        if($value -match '^将选中的 (\d+) 个文件移入软件回收站？$'){return "Move $($Matches[1]) selected files to the Recycle Bin?"}
        if($value -match '^已移动 (\d+) 篇文献，从第 (\d+) 行起连续排列。$'){return "Moved $($Matches[1]) papers into consecutive rows starting at row $($Matches[2])."}
        if($value -match '^已剪切 (\d+) 个文件。请在目标文献的文件管理窗口右键空白处粘贴。$'){return "Cut $($Matches[1]) files. Right-click an empty area in the destination paper's file manager to paste."}
        if($value -match '^已复制 (\d+) 个文件。请在目标文献的文件管理窗口右键空白处粘贴。$'){return "Copied $($Matches[1]) files. Right-click an empty area in the destination paper's file manager to paste."}
        if($value -match '^已移动 \[(.*)\]。$'){return "Moved [$($Matches[1])]."}
        if($value -match '^已复制 \[(.*)\]。右键目标标题粘贴。$'){return "Copied [$($Matches[1])]. Right-click the destination heading to paste."}
        if($value -match '^已剪切 \[(.*)\]。右键目标标题粘贴。$'){return "Cut [$($Matches[1])]. Right-click the destination heading to paste."}
        if($value -match '^目标：(.*)$'){return "Destination: $($Matches[1])"}
        if($value -match '^附件已迁移到 (.*)，旧位置已删除；此前的撤销记录已清空。$'){return "Attachments moved to $($Matches[1]); the old folder was removed and undo history cleared."}
        if($value -match '^已撤销：(.*)。$'){return "Undid: $(L $Matches[1])."}
        if($value -match '^已撤销：(.*)；部分新复制的附件文件未能清理。$'){return "Undid: $(L $Matches[1]). Some newly copied attachment files could not be removed."}
        if($value -match '^已撤销：(.*)；新复制的附件目录后来发生变化，已保留该目录，请在资源管理器中检查。$'){return "Undid: $(L $Matches[1]). A newly copied attachment folder changed afterward and was kept; check it in File Explorer."}
        return $value
    }
    if($script:ChineseLabels.ContainsKey($value)){return $script:ChineseLabels[$value]}
    if($value -match '^(\d+) papers$'){return "$($Matches[1]) 篇文献"}
    if($value -match '^Current: (.*)$'){return "当前：$($Matches[1])"}
    if($value -match '^Paper: (.*)$'){return "文献：$($Matches[1])"}
    return $value
}
function Translate-UiElement($element) {
    if($null -eq $element){return}
    if($element -is [System.Windows.Window]){$element.Title=L ([string]$element.Title)}
    if($element -is [System.Windows.Controls.TextBlock] -and ($element.Name -ne 'PageTitle' -or -not $script:CurrentCatalogId)){
        $parent=[System.Windows.Media.VisualTreeHelper]::GetParent($element)
        $inUserContent=$false
        while($parent){
            if($parent -is [System.Windows.Controls.DataGridRow] -or $parent -is [System.Windows.Controls.TreeViewItem]){$inUserContent=$true;break}
            if($parent -isnot [System.Windows.Media.Visual]){break}
            $parent=[System.Windows.Media.VisualTreeHelper]::GetParent($parent)
        }
        if(-not $inUserContent){$translated=L ([string]$element.Text);if($translated -cne $element.Text){$element.Text=$translated}}
    }
    if($element -is [System.Windows.Controls.Primitives.DataGridColumnHeader] -and $element.Content -is [string]){$element.Content=L ([string]$element.Content)}
    elseif($element -is [System.Windows.Controls.TreeViewItem] -and $element.Header -is [string] -and $element.Header -in @('暂无内容 · 右键标题可新建','Empty · Right-click the heading to add content','根目录（最外层）','Root (top level)')){$element.Header=L ([string]$element.Header)}
    elseif($element -is [System.Windows.Controls.MenuItem] -and $element.Header -is [string]){$element.Header=L ([string]$element.Header)}
    elseif($element -is [System.Windows.Controls.ContentControl] -and $element -isnot [System.Windows.Controls.DataGridCell] -and $element.Content -is [string]){$element.Content=L ([string]$element.Content)}
    if($element -is [System.Windows.FrameworkElement] -and $element.ToolTip -is [string]){$element.ToolTip=L ([string]$element.ToolTip)}
}
function Translate-UiTree($element) {
    if($null -eq $element){return}
    Translate-UiElement $element
    if($element -is [System.Windows.Media.Visual]){
        for($index=0;$index -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($element);$index++){
            Translate-UiTree ([System.Windows.Media.VisualTreeHelper]::GetChild($element,$index))
        }
    }
}
function Apply-AppLanguage {
    Update-TrayLanguage
    Translate-UiTree $script:window
    Update-TitleColumn
    foreach($column in @($script:LiteratureGrid.Columns)){
        if($column -is [System.Windows.Controls.DataGridComboBoxColumn]){$column.ItemsSource=Get-TypeChoices}
    }
    foreach($state in @($script:AttachmentManagerStates)){
        if($state -and $state.window -and $state.window.IsVisible){$state.signature=$null;Refresh-AttachmentManager $state;Translate-UiTree $state.window}
    }
}
function Get-TypeChoices {
    $choices=@()
    foreach($value in @('研究','综述','方法学','学位','其他')){$choices+=,[pscustomobject]@{Value=$value;Display=(L $value)}}
    return $choices
}
$script:LanguageLoadedHandler=[System.Windows.RoutedEventHandler]{param($sender,$eventArgs) try{Translate-UiElement $sender}catch{}}
[System.Windows.EventManager]::RegisterClassHandler([System.Windows.FrameworkElement],[System.Windows.FrameworkElement]::LoadedEvent,$script:LanguageLoadedHandler,$true)

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="LitCab" Height="820" Width="1440" MinHeight="620" MinWidth="1000" WindowStartupLocation="CenterScreen" Background="#F5F5F7" FontFamily="Segoe UI, Microsoft YaHei UI" Foreground="#1D1D1F">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,8"/><Setter Property="Background" Value="#FFFFFF"/><Setter Property="Foreground" Value="#2C2C2E"/><Setter Property="BorderBrush" Value="#D8D8DE"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FontSize" Value="13"/><Setter Property="FontWeight" Value="Medium"/><Setter Property="MinHeight" Value="36"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border x:Name="ButtonSurface" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="9" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center" RecognizesAccessKey="True"/></Border><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="ButtonSurface" Property="Background" Value="#F0F1F4"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter TargetName="ButtonSurface" Property="Background" Value="#E4E6EB"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.42"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="PrimaryButtonStyle" TargetType="Button">
      <Setter Property="Padding" Value="16,8"/><Setter Property="Background" Value="#007AFF"/><Setter Property="Foreground" Value="White"/><Setter Property="BorderBrush" Value="#007AFF"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FontSize" Value="13"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="MinHeight" Value="36"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border x:Name="ButtonSurface" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="9" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center" RecognizesAccessKey="True"/></Border><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="ButtonSurface" Property="Background" Value="#1687FF"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter TargetName="ButtonSurface" Property="Background" Value="#0069DB"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.42"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox"><Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="36"/><Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#D8D8DE"/><Setter Property="BorderThickness" Value="1"/><Setter Property="FontSize" Value="13"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox"><Border x:Name="InputSurface" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="9" Padding="11,0,11,0"><ScrollViewer x:Name="PART_ContentHost" VerticalAlignment="Center"/></Border><ControlTemplate.Triggers><Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="InputSurface" Property="BorderBrush" Value="#007AFF"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
    <Style TargetType="ComboBox"><Setter Property="MinHeight" Value="34"/><Setter Property="Padding" Value="8,0"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#D8D8DE"/></Style>
    <Style TargetType="DataGridColumnHeader">
      <Setter Property="Background" Value="#F7F7F9"/><Setter Property="Foreground" Value="#3A3A3C"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Padding" Value="12,12"/><Setter Property="BorderBrush" Value="#E8E8ED"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="DataGridColumnHeader">
            <Grid Background="{TemplateBinding Background}">
              <Border BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="0,0,1,1" Padding="{TemplateBinding Padding}">
                <DockPanel LastChildFill="True"><TextBlock x:Name="SortArrow" DockPanel.Dock="Right" Visibility="Collapsed" Margin="5,0,0,0" VerticalAlignment="Center"/><ContentPresenter VerticalAlignment="Center"/></DockPanel>
              </Border>
              <Thumb x:Name="ColumnResizeGrip" Width="9" HorizontalAlignment="Right" Cursor="SizeWE" Tag="{Binding RelativeSource={RelativeSource TemplatedParent}}">
                <Thumb.Template><ControlTemplate TargetType="Thumb"><Border Background="Transparent"/></ControlTemplate></Thumb.Template>
              </Thumb>
            </Grid>
            <ControlTemplate.Triggers>
              <DataTrigger Binding="{Binding Column.CanUserResize, RelativeSource={RelativeSource Self}}" Value="False"><Setter TargetName="ColumnResizeGrip" Property="Visibility" Value="Collapsed"/></DataTrigger>
              <Trigger Property="SortDirection" Value="Ascending"><Setter TargetName="SortArrow" Property="Visibility" Value="Visible"/><Setter TargetName="SortArrow" Property="Text" Value="▲"/></Trigger>
              <Trigger Property="SortDirection" Value="Descending"><Setter TargetName="SortArrow" Property="Visibility" Value="Visible"/><Setter TargetName="SortArrow" Property="Text" Value="▼"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="DataGridCell">
      <Setter Property="Padding" Value="8,6"/><Setter Property="BorderBrush" Value="#EEEEF2"/><Setter Property="VerticalContentAlignment" Value="Center"/>
      <Style.Triggers>
        <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="#C7CBD2"/><Setter Property="Foreground" Value="#1D1D1F"/><Setter Property="BorderBrush" Value="#8E939C"/></Trigger>
      </Style.Triggers>
    </Style>
    <Style x:Key="WrappedCellText" TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
    <Style x:Key="RowReorderThumbStyle" TargetType="Thumb">
      <Setter Property="Width" Value="20"/><Setter Property="Height" Value="28"/><Setter Property="Cursor" Value="SizeNS"/><Setter Property="ToolTip" Value="拖动调整文献顺序"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb"><Border Background="Transparent" CornerRadius="3"><TextBlock Text="⋮⋮" FontSize="15" Foreground="#8E8E93" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
      <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.3"/><Setter Property="Cursor" Value="Arrow"/></Trigger></Style.Triggers>
    </Style>
    <Style x:Key="WrappedCellEditor" TargetType="TextBox"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Padding" Value="2,0"/><Setter Property="BorderThickness" Value="0"/></Style>
    <Style x:Key="TypeDisplayStyle" TargetType="ComboBox"><Setter Property="VerticalAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/></Style>
    <Style x:Key="TypeEditorStyle" TargetType="ComboBox"><Setter Property="VerticalAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Center"/></Style>
    <Style x:Key="HeadingRowButtonStyle" TargetType="Button">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Padding" Value="4,8,4,8"/>
      <Setter Property="HorizontalContentAlignment" Value="Left"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
             <Border x:Name="HeadingHighlight" Background="{TemplateBinding Background}" CornerRadius="9" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HeadingHighlight" Property="Background" Value="#EDEEF2"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <ControlTemplate x:Key="CatalogTreeItemTemplate" TargetType="TreeViewItem">
      <Border x:Name="CatalogSelection" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="9" Padding="8,7,4,7" HorizontalAlignment="Stretch">
        <ContentPresenter ContentSource="Header" HorizontalAlignment="Stretch"/>
      </Border>
    <ControlTemplate.Triggers>
       <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsMouseOver" Value="True"/><Condition Property="IsSelected" Value="False"/></MultiTrigger.Conditions><Setter TargetName="CatalogSelection" Property="Background" Value="#EDEEF2"/></MultiTrigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>
  </Window.Resources>
  <Grid x:Name="MainLayout">
    <Grid.ColumnDefinitions><ColumnDefinition Width="300" MinWidth="180"/><ColumnDefinition Width="8"/><ColumnDefinition Width="*" MinWidth="420"/></Grid.ColumnDefinitions>
    <Border Grid.Column="0" Background="#FBFBFD" BorderBrush="#E8E8ED" BorderThickness="0,0,1,0">
      <DockPanel>
        <StackPanel DockPanel.Dock="Top" Margin="20,24,20,16">
          <TextBlock Text="LitCab" FontSize="21" FontWeight="SemiBold" Foreground="#1D1D1F" Margin="2,0,0,20"/>
          <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="SearchBox" Grid.Column="0" Height="40" ToolTip="搜索标题、目录及所有目录的文献内容；按回车或点击放大镜搜索"/>
            <Button x:Name="GlobalSearchButton" Grid.Column="1" Content="🔍" Width="40" Height="40" Margin="8,0,0,0" FontSize="17" Padding="0" ToolTip="搜索全部目录"/>
          </Grid>
          <WrapPanel Margin="0,16,0,0">
            <Button x:Name="AddHeadingButton" Content="＋ 一级标题" Padding="10,8" Margin="0,0,8,0"/>
            <Button x:Name="AddCatalogButton" Content="＋ 根目录" Padding="10,8" Margin="0,0,8,0"/>
            <Button x:Name="CollapseAllButton" Width="38" Height="38" Padding="0" ToolTip="收起所有标题" HorizontalContentAlignment="Center" Focusable="False" IsTabStop="False">
              <Image x:Name="CollapseAllIcon" Width="20" Height="20" Stretch="Uniform" IsHitTestVisible="False"/>
            </Button>
          </WrapPanel>
        </StackPanel>
        <Grid DockPanel.Dock="Bottom" Margin="20,10,20,20">
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <Button x:Name="RecycleButton" Grid.Column="0" Content="回收站" Height="38" HorizontalContentAlignment="Center" Margin="0,0,6,0" Padding="12,6"/>
          <Button x:Name="SettingsButton" Grid.Column="1" Content="设置" Height="38" HorizontalContentAlignment="Center" Margin="6,0,0,0" Padding="12,6"/>
        </Grid>
        <TreeView x:Name="NavTree" BorderThickness="0" Background="Transparent" Margin="10,0,10,8"/>
      </DockPanel>
    </Border>
    <GridSplitter x:Name="SidebarSplitter" Grid.Column="1" Width="8" HorizontalAlignment="Stretch" VerticalAlignment="Stretch" ResizeDirection="Columns" ResizeBehavior="PreviousAndNext" Cursor="SizeWE" Background="#E8E8ED" ToolTip="拖动调整侧边栏宽度，双击恢复默认宽度"/>
    <Grid Grid.Column="2" Margin="28,26,28,22">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <DockPanel Grid.Row="0" LastChildFill="False" Margin="0,0,0,20">
        <StackPanel DockPanel.Dock="Left"><TextBlock x:Name="PageTitle" Text="选择一个目录" FontSize="26" FontWeight="SemiBold" Foreground="#1D1D1F"/><TextBlock x:Name="PageSubtitle" Text="从左侧标题中打开或新建目录" Foreground="#8E8E93" Margin="1,7,0,0"/></StackPanel>
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="AddRowButton" Style="{StaticResource PrimaryButtonStyle}" Content="＋ 添加文献行" Margin="0,0,8,0" IsEnabled="False"/>
          <Button x:Name="ExportButton" Content="导出 Excel" Margin="0,0,8,0" IsEnabled="False"/>
          <Button x:Name="BackupButton" Content="备份数据"/>
        </StackPanel>
      </DockPanel>
      <DockPanel Grid.Row="1" LastChildFill="True" Margin="0,0,0,14">
        <TextBlock DockPanel.Dock="Left" Text="当前目录搜索" Foreground="#6E6E73" VerticalAlignment="Center" Margin="0,0,12,0"/>
        <Grid MaxWidth="420" HorizontalAlignment="Stretch"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <TextBox x:Name="LocalSearchBox" Grid.Column="0" Height="38" IsEnabled="False" ToolTip="只搜索当前目录的标题、主要内容、DOI 和备注"/>
          <Button x:Name="LocalSearchButton" Grid.Column="1" Content="🔍" Width="40" Height="38" Margin="8,0,0,0" FontSize="17" Padding="0" IsEnabled="False" ToolTip="搜索当前目录"/>
        </Grid>
      </DockPanel>
      <Border Grid.Row="3" Background="White" BorderBrush="#E5E5EA" BorderThickness="1" CornerRadius="12" Padding="1">
        <DataGrid x:Name="LiteratureGrid" AutoGenerateColumns="False" CanUserAddRows="False" CanUserDeleteRows="False" CanUserResizeColumns="True" CanUserReorderColumns="False" MinColumnWidth="50" IsReadOnly="False" HeadersVisibility="Column" GridLinesVisibility="Horizontal" MinRowHeight="44" AlternatingRowBackground="#FAFAFC" Background="White" BorderThickness="0" SelectionUnit="Cell" SelectionMode="Extended" ClipboardCopyMode="ExcludeHeader" ScrollViewer.CanContentScroll="True" ScrollViewer.IsDeferredScrollingEnabled="False" VirtualizingPanel.IsVirtualizing="True" VirtualizingPanel.ScrollUnit="Pixel"/>
      </Border>
      <DockPanel Grid.Row="4" Margin="0,12,0,0"><TextBlock x:Name="StatusText" Foreground="#8E8E93" VerticalAlignment="Center"/></DockPanel>
    </Grid>
  </Grid>
</Window>
'@
$reader = [System.Xml.XmlNodeReader]::new($xaml)
$window = [System.Windows.Markup.XamlReader]::Load($reader)
$appIconPath=Join-Path $PSScriptRoot 'assets\app-icon.png'
if(-not (Test-Path -LiteralPath $appIconPath)){$appIconPath=Join-Path $PSScriptRoot 'assets\app-icon.ico'}
if(Test-Path -LiteralPath $appIconPath){
    $appIconBitmap=[System.Windows.Media.Imaging.BitmapImage]::new()
    $appIconBitmap.BeginInit();$appIconBitmap.CacheOption=[System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad;$appIconBitmap.UriSource=[Uri]::new($appIconPath,[UriKind]::Absolute);$appIconBitmap.EndInit();$appIconBitmap.Freeze()
    $window.Icon=$appIconBitmap
}
foreach ($n in 'MainLayout','SidebarSplitter','SearchBox','GlobalSearchButton','LocalSearchBox','LocalSearchButton','NavTree','AddHeadingButton','AddCatalogButton','CollapseAllButton','CollapseAllIcon','RecycleButton','PageTitle','PageSubtitle','AddRowButton','ExportButton','SettingsButton','BackupButton','LiteratureGrid','StatusText') { Set-Variable -Scope Script -Name $n -Value $window.FindName($n) }
$script:LocalizedTextChanged=[System.EventHandler]{param($sender,$eventArgs)
    $translation=L ([string]$sender.Text)
    if($translation -cne $sender.Text){$sender.Text=$translation}
}
$textDescriptor=[System.ComponentModel.DependencyPropertyDescriptor]::FromProperty([System.Windows.Controls.TextBlock]::TextProperty,[System.Windows.Controls.TextBlock])
$textDescriptor.AddValueChanged($script:StatusText,$script:LocalizedTextChanged)
$textDescriptor.AddValueChanged($script:PageSubtitle,$script:LocalizedTextChanged)
$textDescriptor.AddValueChanged($script:PageTitle,$script:LocalizedTextChanged)
$collapseIconPath=Join-Path $PSScriptRoot 'assets\collapse-all.png'
if(Test-Path -LiteralPath $collapseIconPath){
    $collapseIconBitmap=[System.Windows.Media.Imaging.BitmapImage]::new()
    $collapseIconBitmap.BeginInit();$collapseIconBitmap.CacheOption=[System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad;$collapseIconBitmap.UriSource=[Uri]::new($collapseIconPath,[UriKind]::Absolute);$collapseIconBitmap.EndInit();$collapseIconBitmap.Freeze()
    $script:CollapseAllIcon.Source=$collapseIconBitmap
}

function Apply-DialogAppearance($dialog) {
    $dialog.Icon=$script:window.Icon
    $dialog.Background=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#F5F5F7')
    $dialog.Foreground=$script:window.Foreground
    $dialog.FontFamily=$script:window.FontFamily
    foreach($controlType in @([System.Windows.Controls.Button],[System.Windows.Controls.TextBox],[System.Windows.Controls.ComboBox],[System.Windows.Controls.Primitives.DataGridColumnHeader])){
        $style=$script:window.Resources[$controlType]
        if($null -ne $style){$dialog.Resources[$controlType]=$style}
    }
    $dialog.Resources['PrimaryButtonStyle']=$script:window.Resources['PrimaryButtonStyle']
}
function Set-DialogGridFontSize([System.Windows.Controls.DataGrid]$grid) {
    $grid.FontSize=$script:TableFontSize
    $grid.MinRowHeight=[Math]::Max(40,$script:TableFontSize+20)
    $grid.ColumnHeaderHeight=[Math]::Max(52,[Math]::Ceiling($script:TableFontSize*1.5)+30)
    if($grid.Tag -is [System.Collections.IDictionary] -and $grid.Tag.Contains('attachmentColumnSpecs')){
        foreach($spec in $grid.Tag.attachmentColumnSpecs){
            $spec.column.Width=[Math]::Max([double]$spec.minimum,[Math]::Ceiling($script:TableFontSize*$spec.characters)+36)
        }
    }
}
function Apply-DialogGridAppearance([System.Windows.Controls.DataGrid]$grid) {
    $brush=[System.Windows.Media.BrushConverter]::new()
    $grid.Background=[System.Windows.Media.Brushes]::White
    $grid.RowBackground=[System.Windows.Media.Brushes]::White
    $grid.AlternatingRowBackground=$brush.ConvertFromString('#F8F9FC')
    $grid.BorderBrush=$brush.ConvertFromString('#DDE2EA')
    $grid.BorderThickness=[System.Windows.Thickness]::new(1)
    $grid.GridLinesVisibility=[System.Windows.Controls.DataGridGridLinesVisibility]::None
    $grid.HeadersVisibility=[System.Windows.Controls.DataGridHeadersVisibility]::Column
    $grid.RowHeaderWidth=0
    Set-DialogGridFontSize $grid
    $grid.HorizontalGridLinesBrush=$brush.ConvertFromString('#E9ECF2')
    $cellStyle=[System.Windows.Style]::new([System.Windows.Controls.DataGridCell])
    $cellStyle.Setters.Add([System.Windows.Setter]::new([System.Windows.Controls.Control]::PaddingProperty,[System.Windows.Thickness]::new(10,6,10,6)))
    $cellStyle.Setters.Add([System.Windows.Setter]::new([System.Windows.Controls.Control]::BorderBrushProperty,$brush.ConvertFromString('#E9ECF2')))
    $cellStyle.Setters.Add([System.Windows.Setter]::new([System.Windows.Controls.Control]::BorderThicknessProperty,[System.Windows.Thickness]::new(0,0,0,1)))
    $cellStyle.Setters.Add([System.Windows.Setter]::new([System.Windows.Controls.Control]::VerticalContentAlignmentProperty,[System.Windows.VerticalAlignment]::Center))
    $selection=[System.Windows.Trigger]::new();$selection.Property=[System.Windows.Controls.DataGridCell]::IsSelectedProperty;$selection.Value=$true
    $selection.Setters.Add([System.Windows.Setter]::new([System.Windows.Controls.Control]::BackgroundProperty,$brush.ConvertFromString('#D7E8FF')))
    $selection.Setters.Add([System.Windows.Setter]::new([System.Windows.Controls.Control]::ForegroundProperty,$brush.ConvertFromString('#17365D')))
    $cellStyle.Triggers.Add($selection)
    $grid.CellStyle=$cellStyle
}

function Save-Data {
    $json = ConvertTo-Json -InputObject $script:Data -Depth 100
    $tmp = "$($script:DataFile).tmp"
    [IO.File]::WriteAllText($tmp,$json,[Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tmp -Destination $script:DataFile -Force
    $script:LastSavedJson=$json
}
function Save-SidebarExpansionState {
    $json=ConvertTo-Json -InputObject $script:ExpansionState -Depth 10
    $tmp="$($script:SidebarStateFile).tmp"
    [IO.File]::WriteAllText($tmp,$json,[Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tmp -Destination $script:SidebarStateFile -Force
}
function Get-FolderFingerprint([string]$folder) {
    if(-not (Test-Path -LiteralPath $folder -PathType Container)){return $null}
    $root=[IO.Path]::GetFullPath($folder).TrimEnd('\')+'\'
    $entries=@(Get-ChildItem -LiteralPath $folder -Recurse -File -Force|ForEach-Object{
        "$($_.FullName.Substring($root.Length))|$($_.Length)|$($_.LastWriteTimeUtc.Ticks)"
    }|Sort-Object)
    return [string]::Join("`n",$entries)
}
function Record-GridUndo([string]$description,$createdFolders=@(),[string]$snapshotJson=$null) {
    $before=if($snapshotJson){$snapshotJson}else{$script:LastSavedJson}
    if(-not $before){return}
    $fingerprints=@{}
    foreach($folder in @($createdFolders)){$fingerprints[[string]$folder]=Get-FolderFingerprint ([string]$folder)}
    $script:UndoStack.Add(@{json=$before;description=$description;createdFolders=@($createdFolders);folderFingerprints=$fingerprints;filesRoot=[string]$script:FilesRoot;yearDescending=$script:YearDescending;yearSortStatesJson=(ConvertTo-Json -InputObject $script:YearSortStates -Depth 10)})
    if($script:UndoStack.Count -gt 20){$script:UndoStack.RemoveAt(0)}
}
function Undo-GridAction {
    if(-not $script:UndoStack.Count){$script:StatusText.Text='没有可撤销的表格操作。';return}
    $index=$script:UndoStack.Count-1;$entry=$script:UndoStack[$index]
    $previousData=$script:Data
    $script:Data=Convert-JsonValue ($entry.json|ConvertFrom-Json)
    try{Sync-AllAttachments;Save-Data}catch{$script:Data=$previousData;throw}
    $script:YearDescending=[bool]$entry.yearDescending
    $script:YearSortStates=Convert-JsonValue ($entry.yearSortStatesJson|ConvertFrom-Json)
    $script:UndoStack.RemoveAt($index)
    Refresh-Tree
    if($script:CurrentCatalogId){Refresh-Grid}
    $root=[IO.Path]::GetFullPath([string]$entry.filesRoot).TrimEnd('\')+'\'
    $cleanupFailed=$false;$cleanupPreserved=$false
    foreach($path in @($entry.createdFolders)){
        try {
            $folder=[IO.Path]::GetFullPath([string]$path)
            if(-not $folder.StartsWith($root,[StringComparison]::OrdinalIgnoreCase) -or -not (Test-Path -LiteralPath $folder -PathType Container)){continue}
            if($entry.folderFingerprints -and $entry.folderFingerprints.ContainsKey([string]$path) -and (Get-FolderFingerprint $folder) -cne $entry.folderFingerprints[[string]$path]){$cleanupPreserved=$true;continue}
            Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction Stop
        } catch {$cleanupFailed=$true}
    }
    $script:StatusText.Text=if($cleanupPreserved){"已撤销：$($entry.description)；新复制的附件目录后来发生变化，已保留该目录，请在资源管理器中检查。"}elseif($cleanupFailed){"已撤销：$($entry.description)；部分新复制的附件文件未能清理。"}else{"已撤销：$($entry.description)。"}
}
function Save-AttachmentSettings([string]$root,[int]$sidebarFontSize,[int]$tableFontSize,[string]$language) {
    $json=ConvertTo-Json -InputObject @{filesRoot=$root;sidebarFontSize=$sidebarFontSize;tableFontSize=$tableFontSize;language=$language}
    $tmp="$($script:SettingsFile).tmp"
    [IO.File]::WriteAllText($tmp,$json,[Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tmp -Destination $script:SettingsFile -Force
}
function Apply-DisplaySettings {
    $script:NavTree.FontSize=$script:SidebarFontSize
    $script:SearchBox.FontSize=$script:SidebarFontSize
    $script:LocalSearchBox.FontSize=$script:SidebarFontSize
    foreach($button in @($script:AddHeadingButton,$script:AddCatalogButton,$script:RecycleButton,$script:SettingsButton)){$button.FontSize=$script:SidebarFontSize}
    $sidebarControlHeight=[Math]::Max(38,$script:SidebarFontSize+22)
    $script:RecycleButton.Height=$sidebarControlHeight;$script:SettingsButton.Height=$sidebarControlHeight
    $script:SearchBox.Height=[Math]::Max(42,[Math]::Ceiling($script:SidebarFontSize*1.6+16))
    $script:LocalSearchBox.Height=[Math]::Max(42,[Math]::Ceiling($script:SidebarFontSize*1.6+16))
    $script:GlobalSearchButton.Height=$script:SearchBox.Height
    $script:LocalSearchButton.Height=$script:LocalSearchBox.Height
    $script:LiteratureGrid.FontSize=$script:TableFontSize
    foreach($state in @($script:AttachmentManagerStates)){
        if($state -and $state.grid -and $state.window -and $state.window.IsVisible){Set-DialogGridFontSize $state.grid}
    }
    $fixedWidths=@{
        '编号'=[Math]::Max(78,$script:TableFontSize*2+46)
        '类型'=[Math]::Max(80,$script:TableFontSize*2+40)
        '年份'=[Math]::Max(80,$script:TableFontSize*2+40)
        '上传和查看'=[Math]::Max(150,$script:TableFontSize*4+90)
    }
    foreach($column in $script:LiteratureGrid.Columns){
        if($fixedWidths.ContainsKey([string]$column.Header)){
            $column.Width=[System.Windows.Controls.DataGridLength]::new([double]$fixedWidths[[string]$column.Header],[System.Windows.Controls.DataGridLengthUnitType]::Pixel)
        }
    }
    Update-SidebarHitAreas
}
function Set-AttachmentLocation([string]$parentFolder,[int]$sidebarFontSize,[int]$tableFontSize,[string]$language) {
    if([string]::IsNullOrWhiteSpace($parentFolder)){throw '请先选择文件夹。'}
    if($sidebarFontSize -lt 12 -or $sidebarFontSize -gt 24 -or $tableFontSize -lt 12 -or $tableFontSize -gt 24){throw '字号必须在 12 到 24 之间。'}
    if($language -notin @('zh-CN','en-US')){throw '请选择有效的界面语言。'}
    $parent=[IO.Path]::GetFullPath($parentFolder.Trim())
    if(-not (Test-Path -LiteralPath $parent -PathType Container)){throw "文件夹不存在：$parent"}
    $oldRoot=[IO.Path]::GetFullPath($script:FilesRoot).TrimEnd('\')
    $productFolder=if([IO.Path]::GetFileName($parent.TrimEnd('\')) -eq 'LitCab'){$parent}else{Join-Path $parent 'LitCab'}
    $newRoot=[IO.Path]::GetFullPath((Join-Path $productFolder 'files')).TrimEnd('\')
    $currentParent=[IO.Path]::GetDirectoryName($oldRoot)
    if([IO.Path]::GetFileName($currentParent) -in @('LitCab','LitIsle')){$currentParent=[IO.Path]::GetDirectoryName($currentParent)}
    if([string]::Equals($parent.TrimEnd('\'),$currentParent.TrimEnd('\'),[StringComparison]::OrdinalIgnoreCase)){$newRoot=$oldRoot}
    $locationChanged=-not [string]::Equals($oldRoot,$newRoot,[StringComparison]::OrdinalIgnoreCase)
    if($locationChanged){
        if($newRoot.StartsWith($oldRoot+'\',[StringComparison]::OrdinalIgnoreCase) -or $oldRoot.StartsWith($newRoot+'\',[StringComparison]::OrdinalIgnoreCase)){
            throw '新位置不能位于当前附件目录内部，也不能包含当前附件目录。'
        }
        if(-not (Test-Path -LiteralPath $oldRoot -PathType Container)){throw "当前附件目录无法访问：$oldRoot"}
        $oldDriveRoot=[IO.Path]::GetPathRoot($oldRoot).TrimEnd('\')
        if([string]::Equals($oldRoot.TrimEnd('\'),$oldDriveRoot,[StringComparison]::OrdinalIgnoreCase) -or [IO.Path]::GetFileName($oldRoot) -ne 'files'){
            throw "为防止误删，当前附件目录必须是名为 files 的子文件夹：$oldRoot"
        }
        New-Item -ItemType Directory -Force -Path $newRoot|Out-Null
        foreach($file in (Get-ChildItem -LiteralPath $oldRoot -Recurse -File -Force)){
            $relative=$file.FullName.Substring($oldRoot.Length).TrimStart('\')
            $destination=Join-Path $newRoot $relative
            $destinationFolder=Split-Path -Parent $destination
            New-Item -ItemType Directory -Force -Path $destinationFolder|Out-Null
            if(Test-Path -LiteralPath $destination){
                $sourceHash=(Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
                $targetHash=(Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash
                if($sourceHash -ne $targetHash){throw "新位置已有同名但内容不同的附件：$relative"}
            }else{
                Copy-Item -LiteralPath $file.FullName -Destination $destination
                $sourceHash=(Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
                $targetHash=(Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash
                if($sourceHash -ne $targetHash){throw "附件复制校验失败：$relative"}
            }
        }
    }
    Save-AttachmentSettings $newRoot $sidebarFontSize $tableFontSize $language
    $script:FilesRoot=$newRoot
    if($locationChanged){
        if($script:ManagedAttachmentClipboard){
            $oldPrefix=$oldRoot+'\'
            foreach($entry in @($script:ManagedAttachmentClipboard.Entries)){
                $path=[string]$entry.Path
                if($path.StartsWith($oldPrefix,[StringComparison]::OrdinalIgnoreCase)){
                    $entry.Path=Join-Path $newRoot $path.Substring($oldPrefix.Length)
                }
            }
        }
        $script:UndoStack.Clear()
    }
    $script:SidebarFontSize=$sidebarFontSize;$script:TableFontSize=$tableFontSize
    $script:UiLanguage=$language
    Apply-DisplaySettings
    Apply-AppLanguage
    if($locationChanged){
        try{Remove-Item -LiteralPath $oldRoot -Recurse -Force -ErrorAction Stop}
        catch{throw "附件已完整复制并切换到新位置，但旧附件目录无法删除：$oldRoot。请关闭正在使用其中附件的程序后手动删除。原错误：$($_.Exception.Message)"}
        $script:StatusText.Text=L "附件已迁移到 $newRoot，旧位置已删除；此前的撤销记录已清空。"
    }else{$script:StatusText.Text=L '字号设置已保存。'}
}
function Show-Settings {
    Add-Type -AssemblyName System.Windows.Forms
    $w=[System.Windows.Window]::new();$w.Title='设置';$w.Width=650;$w.Height=555;$w.MinWidth=580;$w.ResizeMode='NoResize';$w.Owner=$script:window;$w.WindowStartupLocation='CenterOwner'
    Apply-DialogAppearance $w
    $panel=[System.Windows.Controls.StackPanel]::new();$panel.Margin=[System.Windows.Thickness]::new(22)
    $heading=[System.Windows.Controls.TextBlock]::new();$heading.Text='附件保存位置';$heading.FontSize=18;$heading.FontWeight='SemiBold';$panel.Children.Add($heading)|Out-Null
    $current=[System.Windows.Controls.TextBlock]::new();$current.Text="当前：$($script:FilesRoot)";$current.Margin=[System.Windows.Thickness]::new(0,10,0,12);$current.TextWrapping='Wrap';$panel.Children.Add($current)|Out-Null
    $line=[System.Windows.Controls.DockPanel]::new();$line.LastChildFill=$true
    $browse=[System.Windows.Controls.Button]::new();$browse.Content='选择文件夹…';$browse.Margin=[System.Windows.Thickness]::new(10,0,0,0);[System.Windows.Controls.DockPanel]::SetDock($browse,'Right');$line.Children.Add($browse)|Out-Null
    $currentParent=[IO.Path]::GetDirectoryName($script:FilesRoot)
    if([IO.Path]::GetFileName($currentParent) -in @('LitCab','LitIsle')){$currentParent=[IO.Path]::GetDirectoryName($currentParent)}
    $pathBox=[System.Windows.Controls.TextBox]::new();$pathBox.Text=$currentParent;$pathBox.IsReadOnly=$true;$line.Children.Add($pathBox)|Out-Null;$panel.Children.Add($line)|Out-Null
    $fontHeading=[System.Windows.Controls.TextBlock]::new();$fontHeading.Text='显示字号';$fontHeading.FontSize=18;$fontHeading.FontWeight='SemiBold';$fontHeading.Margin=[System.Windows.Thickness]::new(0,18,0,10);$panel.Children.Add($fontHeading)|Out-Null
    $fontLine=[System.Windows.Controls.StackPanel]::new();$fontLine.Orientation='Horizontal';$fontLine.Margin=[System.Windows.Thickness]::new(0,0,0,22)
    $sidebarLabel=[System.Windows.Controls.TextBlock]::new();$sidebarLabel.Text='侧边栏';$sidebarLabel.VerticalAlignment='Center';$sidebarLabel.Margin=[System.Windows.Thickness]::new(0,0,8,0);$fontLine.Children.Add($sidebarLabel)|Out-Null
    $sidebarSize=[System.Windows.Controls.ComboBox]::new();$sidebarSize.Width=78;$sidebarSize.Margin=[System.Windows.Thickness]::new(0,0,30,0);$fontLine.Children.Add($sidebarSize)|Out-Null
    $tableLabel=[System.Windows.Controls.TextBlock]::new();$tableLabel.Text='表格';$tableLabel.VerticalAlignment='Center';$tableLabel.Margin=[System.Windows.Thickness]::new(0,0,8,0);$fontLine.Children.Add($tableLabel)|Out-Null
    $tableSize=[System.Windows.Controls.ComboBox]::new();$tableSize.Width=78;$fontLine.Children.Add($tableSize)|Out-Null
    for($size=12;$size -le 24;$size++){$sidebarSize.Items.Add($size)|Out-Null;$tableSize.Items.Add($size)|Out-Null}
    $sidebarSize.SelectedItem=[int]$script:SidebarFontSize;$tableSize.SelectedItem=[int]$script:TableFontSize;$panel.Children.Add($fontLine)|Out-Null
    $languageHeading=[System.Windows.Controls.TextBlock]::new();$languageHeading.Text='界面语言';$languageHeading.FontSize=18;$languageHeading.FontWeight='SemiBold';$languageHeading.Margin=[System.Windows.Thickness]::new(0,0,0,10);$panel.Children.Add($languageHeading)|Out-Null
    $languageBox=[System.Windows.Controls.ComboBox]::new();$languageBox.Width=180;$languageBox.HorizontalAlignment='Left';$languageBox.Margin=[System.Windows.Thickness]::new(0,0,0,22)
    foreach($choice in @(@('简体中文','zh-CN'),@('English (US)','en-US'))){$option=[System.Windows.Controls.ComboBoxItem]::new();$option.Content=$choice[0];$option.Tag=$choice[1];$languageBox.Items.Add($option)|Out-Null}
    $languageBox.SelectedIndex=if($script:UiLanguage -eq 'en-US'){1}else{0};$panel.Children.Add($languageBox)|Out-Null
    $buttons=[System.Windows.Controls.StackPanel]::new();$buttons.Orientation='Horizontal';$buttons.HorizontalAlignment='Right'
    $save=[System.Windows.Controls.Button]::new();$save.Content='保存设置';$save.Style=$w.Resources['PrimaryButtonStyle'];$save.Margin=[System.Windows.Thickness]::new(0,0,8,0)
    $cancel=[System.Windows.Controls.Button]::new();$cancel.Content='取消';$buttons.Children.Add($save)|Out-Null;$buttons.Children.Add($cancel)|Out-Null;$panel.Children.Add($buttons)|Out-Null
    $browse.Add_Click({
        $picker=[System.Windows.Forms.FolderBrowserDialog]::new();$picker.Description=L '选择附件保存位置';$picker.ShowNewFolderButton=$true;$picker.SelectedPath=$pathBox.Text
        if($picker.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK){$pathBox.Text=$picker.SelectedPath}
        $picker.Dispose()
    })
    $save.Add_Click({try{$selectedLanguage=[string]([System.Windows.Controls.ComboBoxItem]$languageBox.SelectedItem).Tag;Set-AttachmentLocation $pathBox.Text ([int]$sidebarSize.SelectedItem) ([int]$tableSize.SelectedItem) $selectedLanguage;$w.Close()}catch{Report-NonfatalError '保存设置' $_}})
    $cancel.Add_Click({$w.Close()})
    $card=[System.Windows.Controls.Border]::new();$card.Background=[System.Windows.Media.Brushes]::White;$card.CornerRadius=[System.Windows.CornerRadius]::new(12);$card.Margin=[System.Windows.Thickness]::new(16);$card.Child=$panel
    $w.Content=$card;$w.ShowDialog()|Out-Null
}
function Convert-JsonValue($value) {
    if ($null -eq $value) { return $null }
    if ($value -is [System.Collections.IDictionary]) { $h=@{}; foreach($key in $value.Keys){$h[$key]=Convert-JsonValue $value[$key]}; return ,$h }
    if ($value -is [System.Array] -or ($value -is [System.Collections.IList] -and $value -isnot [string])) { $a=@(); foreach($item in $value){$a+=,(Convert-JsonValue $item)}; return ,$a }
    if ($value -is [pscustomobject]) { $h=@{}; foreach($prop in $value.PSObject.Properties){$h[$prop.Name]=Convert-JsonValue $prop.Value}; return ,$h }
    return $value
}
function New-Id { [guid]::NewGuid().ToString('N') }
function Find-Node([string]$id) { $script:Data.nodes | Where-Object { $_.id -eq $id } | Select-Object -First 1 }
function Get-Children($parent) { @($script:Data.nodes | Where-Object { $_.parentId -eq $parent } | Sort-Object { [long]$_.order }) }
function Get-NextChildOrder($parentId) {
    $next=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
    foreach($sibling in (Get-Children $parentId)){
        if([long]$sibling.order -ge $next){$next=[long]$sibling.order+1}
    }
    return $next
}
function Get-DescendantIds([string]$id) {
    $ids = [System.Collections.Generic.List[string]]::new(); $ids.Add($id)
    for($i=0;$i -lt $ids.Count;$i++){ foreach($n in (Get-Children $ids[$i])){ $ids.Add($n.id) } }
    return @($ids)
}
function Get-CatalogCount { param($node) if($node.kind -eq 'catalog'){return 1}; $c=0; foreach($child in (Get-Children $node.id)){ $c += Get-CatalogCount $child }; return $c }
function Update-TrayLanguage {
    if($script:TrayOpenItem){$script:TrayOpenItem.Text=L '打开 LitCab'}
    if($script:TrayExitItem){$script:TrayExitItem.Text=L '退出'}
}
function Restore-MainWindow {
    $script:window.ShowInTaskbar=$true
    $script:window.Show()
    if($script:window.WindowState -eq [System.Windows.WindowState]::Minimized){$script:window.WindowState=[System.Windows.WindowState]::Normal}
    foreach($hidden in @($script:TrayHiddenWindows)){
        if(@($script:AttachmentManagerStates|Where-Object{$_.window -eq $hidden}).Count){$hidden.Show()}
    }
    $script:TrayHiddenWindows.Clear()
    [void]$script:window.Activate()
}
function Hide-MainWindowToTray {
    Stop-GridWheelScroll
    $script:TrayHiddenWindows.Clear()
    foreach($state in @($script:AttachmentManagerStates)){
        if($state -and $state.window -and $state.window.IsVisible){
            $script:TrayHiddenWindows.Add($state.window)
            $state.window.Hide()
        }
    }
    $script:window.ShowInTaskbar=$false
    $script:window.Hide()
}
function Show-ExitBlockedMessage($manager) {
    [System.Windows.MessageBox]::Show($manager,(L '请先关闭所有“管理所有文件”窗口，再关闭软件。'),(L '无法关闭软件'),'OK','Information')|Out-Null
}
function Request-AppExit {
    $openManagers=@($script:AttachmentManagerStates|Where-Object{$_ -and $_.window})
    if($openManagers.Count){
        Restore-MainWindow
        $manager=$openManagers[0].window
        if(-not $manager.IsVisible){$manager.Show()}
        if($manager.WindowState -eq [System.Windows.WindowState]::Minimized){$manager.WindowState=[System.Windows.WindowState]::Normal}
        Show-ExitBlockedMessage $manager
        [void]$manager.Activate()
        return $false
    }
    try{
        [void]$script:LiteratureGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell,$true)
        [void]$script:LiteratureGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row,$true)
        Save-Data
        Save-SidebarExpansionState
    }catch{Report-NonfatalError '保存数据' $_;return $false}
    $script:ExitRequested=$true
    $script:window.Close()
    $script:Application.Shutdown()
    return $true
}
function Initialize-TrayLifecycle {
    $script:Application=[System.Windows.Application]::Current
    if(-not $script:Application){$script:Application=[System.Windows.Application]::new()}
    $script:Application.ShutdownMode=[System.Windows.ShutdownMode]::OnExplicitShutdown
    $iconPath=Join-Path $PSScriptRoot 'assets\app-icon.ico'
    $script:TrayIconImage=[System.Drawing.Icon]::new($iconPath,32,32)
    $script:TrayIcon=[System.Windows.Forms.NotifyIcon]::new()
    $script:TrayIcon.Icon=$script:TrayIconImage
    $script:TrayIcon.Text='LitCab'
    $script:TrayMenu=[System.Windows.Forms.ContextMenuStrip]::new()
    $script:TrayOpenItem=[System.Windows.Forms.ToolStripMenuItem]::new()
    $script:TrayExitItem=[System.Windows.Forms.ToolStripMenuItem]::new()
    [void]$script:TrayMenu.Items.Add($script:TrayOpenItem)
    [void]$script:TrayMenu.Items.Add([System.Windows.Forms.ToolStripSeparator]::new())
    [void]$script:TrayMenu.Items.Add($script:TrayExitItem)
    $script:TrayIcon.ContextMenuStrip=$script:TrayMenu
    $script:TrayOpenItem.Add_Click({Restore-MainWindow})
    $script:TrayExitItem.Add_Click({[void](Request-AppExit)})
    $script:TrayIcon.Add_DoubleClick({Restore-MainWindow})
    Update-TrayLanguage
    $script:TrayIcon.Visible=$true
    $script:RestoreTimer=[System.Windows.Threading.DispatcherTimer]::new()
    $script:RestoreTimer.Interval=[TimeSpan]::FromMilliseconds(250)
    $script:RestoreTimer.Add_Tick({if($script:RestoreEvent.WaitOne(0)){Restore-MainWindow}})
    $script:RestoreTimer.Start()
    $script:Application.Add_SessionEnding({
        $script:ExitRequested=$true
        try{
            [void]$script:LiteratureGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell,$true)
            [void]$script:LiteratureGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row,$true)
            Save-Data;Save-SidebarExpansionState
        }catch{}
    })
}
function Dispose-TrayLifecycle {
    if($script:RestoreTimer){$script:RestoreTimer.Stop()}
    if($script:TrayIcon){$script:TrayIcon.Visible=$false;$script:TrayIcon.Dispose()}
    if($script:TrayMenu){$script:TrayMenu.Dispose()}
    if($script:TrayIconImage){$script:TrayIconImage.Dispose()}
}
function Show-Error([string]$message) { [System.Windows.MessageBox]::Show((L $message),(L 'LitCab'),'OK','Error') | Out-Null }
function Report-NonfatalError([string]$context,$errorRecord) {
    $details="$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [$context] $($errorRecord.Exception.ToString())`r`n$($errorRecord.ScriptStackTrace)`r`n"
    try {[IO.File]::AppendAllText($script:LogFile,$details,[Text.UTF8Encoding]::new($false))}catch{}
    if($script:UiLanguage -eq 'en-US'){Show-Error "$(L $context) failed: $($errorRecord.Exception.Message)`nLitCab can continue running."}
    else{Show-Error "$context 失败：$($errorRecord.Exception.Message)`n程序仍可继续使用。"}
}
function Get-UiParent($element) {
    if($element -is [System.Windows.FrameworkContentElement]){return $element.Parent}
    if($element -is [System.Windows.Media.Visual]){return [System.Windows.Media.VisualTreeHelper]::GetParent($element)}
    return $null
}
function Find-VisualDescendant($parent,[type]$targetType) {
    if(-not $parent -or $parent -isnot [System.Windows.Media.Visual]){return $null}
    for($index=0;$index -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($parent);$index++){
        $child=[System.Windows.Media.VisualTreeHelper]::GetChild($parent,$index)
        if($targetType.IsInstanceOfType($child)){return $child}
        $found=Find-VisualDescendant $child $targetType
        if($found){return $found}
    }
    return $null
}
function Get-VisibleGridRows($parent) {
    if(-not $parent -or $parent -isnot [System.Windows.Media.Visual]){return}
    for($index=0;$index -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($parent);$index++){
        $child=[System.Windows.Media.VisualTreeHelper]::GetChild($parent,$index)
        if($child -is [System.Windows.Controls.DataGridRow]){$child}
        else{Get-VisibleGridRows $child}
    }
}
function Get-VisibleGridCells($parent) {
    if(-not $parent -or $parent -isnot [System.Windows.Media.Visual]){return}
    for($index=0;$index -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($parent);$index++){
        $child=[System.Windows.Media.VisualTreeHelper]::GetChild($parent,$index)
        if($child -is [System.Windows.Controls.DataGridCell]){$child}
        else{Get-VisibleGridCells $child}
    }
}
function Test-SearchMatch($value,[string]$query) {
    return (-not [string]::IsNullOrWhiteSpace($query) -and -not [string]::IsNullOrEmpty([string]$value) -and ([string]$value).IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -ge 0)
}
function Get-SearchFieldValue($row,[string]$field) {
    if($row -is [System.Collections.IDictionary]){return [string]$row[$field]}
    $property=$row.PSObject.Properties[$field]
    if($property){return [string]$property.Value}
    return ''
}
function Get-ActiveTitleField { if($script:TitleLanguage -eq 'zh'){return 'titleZh'}; return 'title' }
function Get-LiteratureDisplayTitle($row) {
    $title=Get-SearchFieldValue $row (Get-ActiveTitleField)
    if([string]::IsNullOrWhiteSpace($title)){$title=Get-SearchFieldValue $row $(if($script:TitleLanguage -eq 'zh'){'title'}else{'titleZh'})}
    if([string]::IsNullOrWhiteSpace($title)){return '未命名的文献'}
    return $title
}
function Get-GlobalSearchMatches([string]$query) {
    $matches=@{}
    if([string]::IsNullOrWhiteSpace($query)){return $matches}
    foreach($node in $script:Data.nodes){
        $hit=Test-SearchMatch $node.name $query
        if($node.kind -eq 'catalog'){
            foreach($row in @($node.rows)){
                foreach($field in @((Get-ActiveTitleField),'content','doi','notes')){
                    $value=Get-SearchFieldValue $row $field
                    if(Test-SearchMatch $value $query){$hit=$true;break}
                }
                if($hit){break}
            }
        }
        if($hit){$matches[[string]$node.id]=$true}
    }
    return $matches
}
function Restore-AutoExpandedSearchNodes {
    $script:UpdatingSearchExpansion=$true
    try {
        foreach($id in @($script:AutoExpandedSearchNodes.Keys)){
            if($script:ManuallyChangedSearchNodes.ContainsKey($id)){continue}
            if($script:TreeById.ContainsKey($id)){$script:TreeById[$id].IsExpanded=$false}
        }
    } finally {$script:UpdatingSearchExpansion=$false}
    $script:AutoExpandedSearchNodes=@{}
}
function Update-SidebarSearchHighlights {
    $script:GlobalSearchMatches=Get-GlobalSearchMatches $script:GlobalSearchQuery
    $hitBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#FFF0B3')
    $localBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#FFD88A')
    $selectedBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#D8E4FA')
    $searchBorder=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#E3AA32')
    $selectionBorder=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#8FA9D5')
    $clearBrush=[System.Windows.Media.Brushes]::Transparent
    $localCatalogHit=$false
    if($script:LocalSearchQuery -and $script:CurrentCatalogId){
        $current=Find-Node $script:CurrentCatalogId
        if($current){
            foreach($row in @($current.rows)){
                foreach($field in @((Get-ActiveTitleField),'content','doi','notes')){
                    $value=Get-SearchFieldValue $row $field
                    if(Test-SearchMatch $value $script:LocalSearchQuery){$localCatalogHit=$true;break}
                }
                if($localCatalogHit){break}
            }
        }
    }
    foreach($entry in $script:TreeById.GetEnumerator()){
        $target=$entry.Value
        $globalHit=$script:GlobalSearchMatches.ContainsKey($entry.Key)
        $localHit=($localCatalogHit -and $entry.Key -eq $script:CurrentCatalogId)
        $brush=if($target.IsSelected){$selectedBrush}elseif($localHit){$localBrush}elseif($globalHit){$hitBrush}else{$clearBrush}
        if($target.Header -is [System.Windows.Controls.Button]){$target.Header.Background=$brush}
        else{
            $target.Background=$brush
            $target.BorderBrush=if($globalHit -or $localHit){$searchBorder}else{$selectionBorder}
            $target.BorderThickness=if($target.IsSelected -and ($globalHit -or $localHit)){[System.Windows.Thickness]::new(2)}elseif($target.IsSelected){[System.Windows.Thickness]::new(1)}else{[System.Windows.Thickness]::new(0)}
        }
    }
    $expandTargets=@($script:GlobalSearchMatches.Keys)
    if($localCatalogHit){$expandTargets+=@([string]$script:CurrentCatalogId)}
    if(-not $expandTargets.Count){return}
    $script:UpdatingSearchExpansion=$true
    try {
        foreach($id in $expandTargets){
            $node=Find-Node $id
            if(-not $node){continue}
            $expandIds=@()
            if($node.kind -eq 'heading'){$expandIds+=@([string]$node.id)}
            $parentId=$node.parentId
            while($parentId){
                $expandIds+=@([string]$parentId)
                $parent=Find-Node $parentId
                if(-not $parent){break}
                $parentId=$parent.parentId
            }
            foreach($expandId in $expandIds){
                if(-not $script:TreeById.ContainsKey($expandId) -or $script:ManuallyChangedSearchNodes.ContainsKey($expandId)){continue}
                $item=$script:TreeById[$expandId]
                if(-not $item.IsExpanded){$script:AutoExpandedSearchNodes[$expandId]=$true;$item.IsExpanded=$true}
            }
        }
    } finally {$script:UpdatingSearchExpansion=$false}
}
function Add-SearchMask([int[]]$mask,[string]$value,[string]$query,[int]$kind) {
    if(-not $query){return}
    $start=0
    while($start -lt $value.Length){
        $index=$value.IndexOf($query,$start,[StringComparison]::OrdinalIgnoreCase)
        if($index -lt 0){break}
        for($position=$index;$position -lt $index+$query.Length;$position++){$mask[$position]=$kind}
        $start=$index+$query.Length
    }
}
function Set-SearchTextHighlights($textBlock,[string]$field,[string]$value) {
    $global=$script:GlobalSearchQuery;$local=$script:LocalSearchQuery
    $mask=[int[]]::new($value.Length)
    Add-SearchMask $mask $value $global 1
    Add-SearchMask $mask $value $local 2
    $hasMatch=$false
    foreach($part in $mask){if($part){$hasMatch=$true;break}}
    if(-not $hasMatch){
        if($textBlock.Tag -is [System.Collections.IDictionary] -and $textBlock.Tag.Contains('searchHighlight')){
            $textBlock.Inlines.Clear()
            [System.Windows.Data.BindingOperations]::SetBinding($textBlock,[System.Windows.Controls.TextBlock]::TextProperty,[System.Windows.Data.Binding]::new($field))|Out-Null
            $textBlock.Tag=$null
        }
        return
    }
    $stamp="$field`0$value`0$global`0$local"
    if($textBlock.Tag -is [System.Collections.IDictionary] -and $textBlock.Tag.Contains('searchHighlight') -and $textBlock.Tag['searchHighlight'] -eq $stamp -and -not [System.Windows.Data.BindingOperations]::GetBindingBase($textBlock,[System.Windows.Controls.TextBlock]::TextProperty)){return}
    [System.Windows.Data.BindingOperations]::ClearBinding($textBlock,[System.Windows.Controls.TextBlock]::TextProperty)
    $textBlock.Inlines.Clear()
    $globalBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#FFF0B3')
    $localBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#FFD88A')
    $start=0
    while($start -lt $value.Length){
        $kind=$mask[$start];$end=$start+1
        while($end -lt $value.Length -and $mask[$end] -eq $kind){$end++}
        $run=[System.Windows.Documents.Run]::new($value.Substring($start,$end-$start))
        if($kind -eq 1){$run.Background=$globalBrush;$run.FontWeight='SemiBold'}
        elseif($kind -eq 2){$run.Background=$localBrush;$run.FontWeight='SemiBold'}
        $textBlock.Inlines.Add($run)
        $start=$end
    }
    $textBlock.Tag=@{searchHighlight=$stamp}
}
function Update-RealizedSearchHighlights {
    $grid=$script:LiteratureGrid
    $fields=@{'主要内容'='content';'DOI'='doi';'备注'='notes'}
    foreach($container in @(Get-VisibleGridRows $grid)){
        $row=$container.Item
        if(-not $row){continue}
        foreach($cell in @(Get-VisibleGridCells $container)){
            if($cell.IsEditing){continue}
            $field=if($cell.Column.DisplayIndex -eq 3){Get-ActiveTitleField}else{$fields[[string]$cell.Column.Header]}
            if(-not $field){continue}
            $textBlock=if($cell.Content -is [System.Windows.Controls.TextBlock]){$cell.Content}else{Find-VisualDescendant $cell ([System.Windows.Controls.TextBlock])}
            if(-not $textBlock){continue}
            Set-SearchTextHighlights $textBlock $field (Get-SearchFieldValue $row $field)
        }
    }
}
function Queue-SearchHighlights {
    if($script:SearchHighlightQueued){return}
    $script:SearchHighlightQueued=$true
    [void]$script:LiteratureGrid.Dispatcher.BeginInvoke([Action]{
        $script:SearchHighlightQueued=$false
        try{Update-RealizedSearchHighlights}catch{Report-NonfatalError '显示搜索结果' $_}
    },[System.Windows.Threading.DispatcherPriority]::Background)
}
function Invoke-GlobalSearch {
    $query=$script:SearchBox.Text.Trim()
    if(-not $query){return}
    Restore-AutoExpandedSearchNodes
    $script:GlobalSearchQuery=$query
    Update-SidebarSearchHighlights
    $script:GlobalSearchButton.Content='×';$script:GlobalSearchButton.ToolTip='清除全局搜索'
    Queue-SearchHighlights
    $script:StatusText.Text="全局搜索找到 $($script:GlobalSearchMatches.Count) 个标题或目录。浅黄色标记为全局匹配。"
}
function Clear-GlobalSearch {
    $script:GlobalSearchQuery=''
    $script:SearchBox.Text=''
    Restore-AutoExpandedSearchNodes
    if(-not $script:LocalSearchQuery){$script:ManuallyChangedSearchNodes=@{}}
    Update-SidebarSearchHighlights
    $script:GlobalSearchButton.Content='🔍';$script:GlobalSearchButton.ToolTip='搜索全部目录'
    Queue-SearchHighlights
    $script:StatusText.Text='已清除全局搜索。'
}
function Invoke-LocalSearch {
    if(-not $script:CurrentCatalogId){$script:StatusText.Text='请先打开一个目录。';return}
    $query=$script:LocalSearchBox.Text.Trim()
    if(-not $query){return}
    Restore-AutoExpandedSearchNodes
    $script:LocalSearchQuery=$query
    $script:LocalSearchButton.Content='×';$script:LocalSearchButton.ToolTip='清除当前目录搜索'
    Update-SidebarSearchHighlights
    Queue-SearchHighlights
    $script:StatusText.Text='深黄色标记为当前目录匹配；浅黄色标记为全局匹配。'
}
function Clear-LocalSearch {
    $script:LocalSearchQuery=''
    $script:LocalSearchBox.Text=''
    $script:LocalSearchButton.Content='🔍';$script:LocalSearchButton.ToolTip='搜索当前目录'
    Restore-AutoExpandedSearchNodes
    if(-not $script:GlobalSearchQuery){$script:ManuallyChangedSearchNodes=@{}}
    Update-SidebarSearchHighlights
    Queue-SearchHighlights
    $script:StatusText.Text='已清除当前目录搜索。'
}
function Confirm-Action([string]$message) { return [System.Windows.MessageBox]::Show((L $message),(L '请确认'),'YesNo','Warning') -eq 'Yes' }
function New-Row {
    return [pscustomobject]@{ id=(New-Id); number=0; type=''; year=''; title=''; titleZh=''; journal=''; content=''; doi=''; notes=''; attachments=@{ original=@(); translation=@(); supporting=@(); other=@(); unclassified=@() } }
}
function Set-RowNumbers($rows) {
    $i=0
    foreach($row in $rows){$i++;if($row.PSObject.Properties['number']){$row.number=$i}else{$row|Add-Member -NotePropertyName number -NotePropertyValue $i}}
}
function Set-CurrentCatalog($node) {
    if(-not $node -or $node.kind -ne 'catalog'){return}
    Stop-GridWheelScroll
    if($script:CurrentCatalogId -ne $node.id){Clear-LocalSearch}
    $script:LocalSearchBox.IsEnabled=$true;$script:LocalSearchButton.IsEnabled=$true
    $script:CurrentCatalogId=$node.id
    $script:GridAnchor=$null
    $node.rows=@($node.rows | ForEach-Object { Convert-RowObject $_ })
    Set-RowNumbers $node.rows
    $script:CurrentRows=$node.rows
    $script:PageTitle.Text=$node.name; $script:PageSubtitle.Text="$(if($node.rows.Count){$node.rows.Count}else{0}) 篇文献"
    $script:AddRowButton.IsEnabled=$true; $script:ExportButton.IsEnabled=$true
    $script:LiteratureGrid.ItemsSource=$null; $script:LiteratureGrid.ItemsSource=$node.rows
    Update-YearSortIndicator
    $script:StatusText.Text='DOI 重复项会在本目录内标红。字段均可留空。'
    Update-SidebarSearchHighlights
    Queue-SearchHighlights
}
function Convert-RowObject($row) {
    # PowerShell can wrap a deserialized hashtable as PSObject. Test dictionaries
    # first so titleZh becomes a real bound property, not a NoteProperty masking a key.
    if($row -isnot [System.Collections.IDictionary] -and $row -is [pscustomobject]){
        if(-not $row.PSObject.Properties['number']){$row|Add-Member -NotePropertyName number -NotePropertyValue 0}
        if(-not $row.PSObject.Properties['titleZh']){$row|Add-Member -NotePropertyName titleZh -NotePropertyValue ''}
        return $row
    }
    $a=$row.attachments
    if(-not ($a -is [System.Collections.IDictionary])){$a=Convert-JsonValue $a}
    if(-not $a){$a=@{original=@();translation=@();supporting=@();other=@();unclassified=@()}}
    return [pscustomobject]@{id=$row.id;number=0;type=$row.type;year=$row.year;title=$row.title;titleZh=(Get-SearchFieldValue $row 'titleZh');journal=$row.journal;content=$row.content;doi=$row.doi;notes=$row.notes;attachments=$a}
}
function Update-TitleColumn {
    if(-not $script:TitleColumn){return}
    $field=Get-ActiveTitleField
    $script:TitleColumn.Header=L '标题'
    if($script:TitleColumn.Binding -and $script:TitleColumn.Binding.Path.Path -ceq $field){return}
    Stop-GridWheelScroll
    $binding=[System.Windows.Data.Binding]::new($field)
    $binding.Mode=[System.Windows.Data.BindingMode]::TwoWay
    $binding.UpdateSourceTrigger=[System.Windows.Data.UpdateSourceTrigger]::PropertyChanged
    $script:TitleColumn.Binding=$binding
    $grid=$script:LiteratureGrid
    if($null -ne $grid.ItemsSource){
        # Recycled rows otherwise keep TextBlocks bound to the previous title field.
        $source=$grid.ItemsSource
        $selected=@($grid.SelectedCells)
        $current=$grid.CurrentCell
        $scroll=Find-VisualDescendant $grid ([System.Windows.Controls.ScrollViewer])
        $horizontal=0;$vertical=0
        if($scroll){$horizontal=$scroll.HorizontalOffset;$vertical=$scroll.VerticalOffset}
        $wasChanging=$script:ChangingGridSelection
        $script:ChangingGridSelection=$true
        try {
            $grid.ItemsSource=$null
            $grid.ItemsSource=$source
            foreach($cell in $selected){if($cell.IsValid){$grid.SelectedCells.Add($cell)}}
            if($current.IsValid){$grid.CurrentCell=$current}
            $grid.UpdateLayout()
            $scroll=Find-VisualDescendant $grid ([System.Windows.Controls.ScrollViewer])
            if($scroll){$scroll.ScrollToHorizontalOffset($horizontal);$scroll.ScrollToVerticalOffset($vertical)}
        } finally {$script:ChangingGridSelection=$wasChanging}
    }
    Queue-SearchHighlights
}
function Switch-TitleLanguage {
    [void]$script:LiteratureGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell,$true)
    [void]$script:LiteratureGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row,$true)
    $script:TitleLanguage=if($script:TitleLanguage -eq 'zh'){'en'}else{'zh'}
    Update-TitleColumn
    Update-SidebarSearchHighlights
    Refresh-AllAttachmentManagers
}
function New-GridColumns {
    $grid=$script:LiteratureGrid; $grid.Columns.Clear()
    $number=[System.Windows.Controls.DataGridTemplateColumn]::new();$number.Header='编号';$number.Width=78;$number.CanUserResize=$false;$number.IsReadOnly=$true
    $numberPanel=[System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.StackPanel]);$numberPanel.SetValue([System.Windows.Controls.StackPanel]::OrientationProperty,[System.Windows.Controls.Orientation]::Horizontal);$numberPanel.SetValue([System.Windows.FrameworkElement]::VerticalAlignmentProperty,[System.Windows.VerticalAlignment]::Center)
    $rowGrip=[System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Primitives.Thumb]);$rowGrip.SetValue([System.Windows.FrameworkElement]::TagProperty,'RowReorderThumb');$rowGrip.SetValue([System.Windows.FrameworkElement]::StyleProperty,$script:window.FindResource('RowReorderThumbStyle'));$gripEnabled=[System.Windows.Data.Binding]::new('Tag');$gripEnabled.RelativeSource=[System.Windows.Data.RelativeSource]::new([System.Windows.Data.RelativeSourceMode]::FindAncestor,[System.Windows.Controls.DataGrid],1);$rowGrip.SetBinding([System.Windows.UIElement]::IsEnabledProperty,$gripEnabled);$numberPanel.AppendChild($rowGrip)
    $numberText=[System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.TextBlock]);$numberText.SetBinding([System.Windows.Controls.TextBlock]::TextProperty,[System.Windows.Data.Binding]::new('number'));$numberText.SetValue([System.Windows.FrameworkElement]::VerticalAlignmentProperty,[System.Windows.VerticalAlignment]::Center);$numberText.SetValue([System.Windows.FrameworkElement]::MarginProperty,[System.Windows.Thickness]::new(3,0,0,0));$numberPanel.AppendChild($numberText)
    $numberTemplate=[System.Windows.DataTemplate]::new();$numberTemplate.VisualTree=$numberPanel;$number.CellTemplate=$numberTemplate;$grid.Columns.Add($number)|Out-Null
    $typeCol=[System.Windows.Controls.DataGridComboBoxColumn]::new(); $typeCol.Header='类型'; $typeCol.Width=80; $typeCol.CanUserResize=$false; $typeCol.ItemsSource=Get-TypeChoices; $typeCol.DisplayMemberPath='Display';$typeCol.SelectedValuePath='Value';$typeBinding=[System.Windows.Data.Binding]::new('type');$typeBinding.Mode=[System.Windows.Data.BindingMode]::TwoWay;$typeBinding.UpdateSourceTrigger=[System.Windows.Data.UpdateSourceTrigger]::PropertyChanged;$typeCol.SelectedValueBinding=$typeBinding;$typeCol.ElementStyle=$script:window.FindResource('TypeDisplayStyle');$typeCol.EditingElementStyle=$script:window.FindResource('TypeEditorStyle'); $grid.Columns.Add($typeCol)|Out-Null
    foreach($pair in @(@('year','年份',80),@('title','标题',220),@('journal','期刊',145),@('content','主要内容',300),@('doi','DOI',190))) {
        $c=[System.Windows.Controls.DataGridTextColumn]::new(); $c.Header=$pair[1]; $c.Width=$pair[2]; if($pair[0] -eq 'year'){$c.CanUserResize=$false}; $binding=[System.Windows.Data.Binding]::new($pair[0]);$binding.Mode=[System.Windows.Data.BindingMode]::TwoWay;$binding.UpdateSourceTrigger=[System.Windows.Data.UpdateSourceTrigger]::PropertyChanged;$c.Binding=$binding;$c.ElementStyle=$script:window.FindResource('WrappedCellText');$c.EditingElementStyle=$script:window.FindResource('WrappedCellEditor'); $grid.Columns.Add($c)|Out-Null
        if($pair[0] -eq 'title'){
            $script:TitleColumn=$c
            $headerStyle=[System.Windows.Style]::new([System.Windows.Controls.Primitives.DataGridColumnHeader])
            $headerStyle.BasedOn=$script:window.FindResource([System.Windows.Controls.Primitives.DataGridColumnHeader])
            $titleHeaderClick=[System.Windows.Input.MouseButtonEventHandler]{param($sender,$eventArgs)
                if($sender.Column -ne $script:TitleColumn){return}
                $element=$eventArgs.OriginalSource
                while($element -and $element -ne $sender){
                    if($element -is [System.Windows.Controls.Primitives.Thumb]){return}
                    $element=Get-UiParent $element
                }
                # Change the binding after the header has completed MouseLeftButtonUp and released capture.
                [void]$sender.Dispatcher.BeginInvoke([Action]{
                    try{Switch-TitleLanguage}catch{Report-NonfatalError '切换标题语言' $_}
                },[System.Windows.Threading.DispatcherPriority]::Background)
            }
            $headerStyle.Setters.Add([System.Windows.EventSetter]::new([System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent,$titleHeaderClick))
            $c.HeaderStyle=$headerStyle
            Update-TitleColumn
        }
    }
    $action=[System.Windows.Controls.DataGridTemplateColumn]::new(); $action.Header='上传和查看'; $action.Width=150; $action.CanUserResize=$false; $action.IsReadOnly=$true
    $factory=[System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.StackPanel]);$factory.SetValue([System.Windows.Controls.StackPanel]::OrientationProperty,[System.Windows.Controls.Orientation]::Horizontal);$factory.SetValue([System.Windows.FrameworkElement]::HorizontalAlignmentProperty,[System.Windows.HorizontalAlignment]::Center);$factory.SetValue([System.Windows.FrameworkElement]::VerticalAlignmentProperty,[System.Windows.VerticalAlignment]::Center)
    foreach($mode in @('upload','view')){$button=[System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Button]);$button.SetValue([System.Windows.Controls.ContentControl]::ContentProperty,$(if($mode -eq 'upload'){'上传 ▾'}else{'查看 ▾'}));$button.SetValue([System.Windows.FrameworkElement]::TagProperty,$mode);$button.SetValue([System.Windows.Controls.Control]::PaddingProperty,[System.Windows.Thickness]::new(5,3,5,3));$button.SetValue([System.Windows.FrameworkElement]::MarginProperty,[System.Windows.Thickness]::new(2,0,2,0));$fontBinding=[System.Windows.Data.Binding]::new('FontSize');$fontBinding.RelativeSource=[System.Windows.Data.RelativeSource]::new([System.Windows.Data.RelativeSourceMode]::FindAncestor,[System.Windows.Controls.DataGrid],1);$button.SetBinding([System.Windows.Controls.Control]::FontSizeProperty,$fontBinding);$factory.AppendChild($button)}
    $template=[System.Windows.DataTemplate]::new(); $template.VisualTree=$factory; $action.CellTemplate=$template; $action.CellEditingTemplate=$template; $grid.Columns.Add($action)|Out-Null
    $grid.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent,[System.Windows.RoutedEventHandler]{param($sender,$eventArgs)
        $source=$eventArgs.OriginalSource
        while($source -and $source -isnot [System.Windows.Controls.Button]){$source=Get-UiParent $source}
        if($source -and $source.Tag -in @('upload','view')){
            $eventArgs.Handled=$true
            try {Show-FileMenu $source} catch {Show-Error $_.Exception.Message}
        }
    },$true)
    $notes=[System.Windows.Controls.DataGridTextColumn]::new(); $notes.Header='备注'; $notes.Width=180; $notesBinding=[System.Windows.Data.Binding]::new('notes');$notesBinding.Mode=[System.Windows.Data.BindingMode]::TwoWay;$notesBinding.UpdateSourceTrigger=[System.Windows.Data.UpdateSourceTrigger]::PropertyChanged;$notes.Binding=$notesBinding;$notes.ElementStyle=$script:window.FindResource('WrappedCellText');$notes.EditingElementStyle=$script:window.FindResource('WrappedCellEditor'); $grid.Columns.Add($notes)|Out-Null
    $grid.FrozenColumnCount=1
    foreach($column in $grid.Columns){$column.CanUserSort=([string]$column.Header -eq '年份')}
    $grid.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragStartedEvent,[System.Windows.Controls.Primitives.DragStartedEventHandler]{param($sender,$eventArgs)
        $grip=$eventArgs.OriginalSource
        if($grip -isnot [System.Windows.Controls.Primitives.Thumb] -or $grip.Tag -ne 'RowReorderThumb'){return}
        try{Start-RowReorder $grip}catch{Report-NonfatalError '开始移动文献' $_}
        $eventArgs.Handled=$true
    },$true)
    $grid.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragDeltaEvent,[System.Windows.Controls.Primitives.DragDeltaEventHandler]{param($sender,$eventArgs)
        $grip=$eventArgs.OriginalSource
        if($grip -isnot [System.Windows.Controls.Primitives.Thumb] -or $grip.Tag -ne 'RowReorderThumb'){return}
        try{Update-RowReorder}catch{Report-NonfatalError '移动文献' $_;Complete-RowReorder $true}
        $eventArgs.Handled=$true
    },$true)
    $grid.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragCompletedEvent,[System.Windows.Controls.Primitives.DragCompletedEventHandler]{param($sender,$eventArgs)
        $grip=$eventArgs.OriginalSource
        if($grip -isnot [System.Windows.Controls.Primitives.Thumb] -or $grip.Tag -ne 'RowReorderThumb'){return}
        try{Complete-RowReorder ([bool]$eventArgs.Canceled)}catch{Report-NonfatalError '保存文献顺序' $_}
        $eventArgs.Handled=$true
    },$true)
    $grid.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragStartedEvent,[System.Windows.Controls.Primitives.DragStartedEventHandler]{param($sender,$eventArgs)
        $grip=$eventArgs.OriginalSource
        if($grip -isnot [System.Windows.Controls.Primitives.Thumb] -or $grip.Name -ne 'ColumnResizeGrip'){return}
        $header=$grip.Tag
        if(-not $header -or -not $header.Column -or -not $header.Column.CanUserResize){return}
        $script:ColumnResizeState=@{column=$header.Column;startX=([System.Windows.Input.Mouse]::GetPosition($script:window)).X;startWidth=$header.Column.ActualWidth}
        $eventArgs.Handled=$true
    },$true)
    $grid.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragDeltaEvent,[System.Windows.Controls.Primitives.DragDeltaEventHandler]{param($sender,$eventArgs)
        if(-not $script:ColumnResizeState -or $eventArgs.OriginalSource.Name -ne 'ColumnResizeGrip'){return}
        $delta=([System.Windows.Input.Mouse]::GetPosition($script:window)).X-$script:ColumnResizeState.startX
        $width=[Math]::Max($script:LiteratureGrid.MinColumnWidth,$script:ColumnResizeState.startWidth+$delta)
        $script:ColumnResizeState.column.Width=[System.Windows.Controls.DataGridLength]::new($width,[System.Windows.Controls.DataGridLengthUnitType]::Pixel)
        $eventArgs.Handled=$true
    },$true)
    $grid.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragCompletedEvent,[System.Windows.Controls.Primitives.DragCompletedEventHandler]{param($sender,$eventArgs)
        if($eventArgs.OriginalSource.Name -eq 'ColumnResizeGrip'){$script:ColumnResizeState=$null;$eventArgs.Handled=$true}
    },$true)
    $grid.Add_LoadingRow({ param($s,$e)
        try {
            $e.Row.Background=[System.Windows.Media.Brushes]::White
            if($e.Row.Item -and $e.Row.Item.doi){ $same=@($script:CurrentRows|Where-Object{$_.doi -and $_.doi.Trim().ToLowerInvariant() -eq $e.Row.Item.doi.Trim().ToLowerInvariant()}); if($same.Count -gt 1){$e.Row.Background=[System.Windows.Media.Brushes]::MistyRose} }
            $e.Row.ContextMenu=$null
            if($script:GlobalSearchQuery -or $script:LocalSearchQuery){Queue-SearchHighlights}
        } catch { Report-NonfatalError '显示文献行' $_ }
    })
    $blankMenu=[System.Windows.Controls.ContextMenu]::new();$paste=[System.Windows.Controls.MenuItem]::new();$paste.Header='粘贴文献';$paste.Add_Click({try{Paste-LiteratureRow}catch{Report-NonfatalError '粘贴文献' $_}});$blankMenu.Items.Add($paste)|Out-Null
    $pasteExcel=[System.Windows.Controls.MenuItem]::new();$pasteExcel.Header='粘贴 Excel 表格';$pasteExcel.Add_Click({try{Handle-Paste}catch{Report-NonfatalError '粘贴 Excel 表格' $_}});$blankMenu.Items.Add($pasteExcel)|Out-Null;$grid.ContextMenu=$blankMenu
}
function Refresh-Grid {
    Stop-GridWheelScroll
    if(-not $script:CurrentCatalogId){return}
    $n=Find-Node $script:CurrentCatalogId
    if(-not $n){return}
    $n.rows=@($n.rows|ForEach-Object{Convert-RowObject $_})
    Set-RowNumbers $n.rows
    $script:CurrentRows=$n.rows
    Sync-CurrentAttachments
    $script:LiteratureGrid.ItemsSource=$null
    $script:LiteratureGrid.ItemsSource=$n.rows
    $view=[System.Windows.Data.CollectionViewSource]::GetDefaultView($script:LiteratureGrid.ItemsSource)
    if($view -and $view.SortDescriptions.Count){$view.SortDescriptions.Clear()}
    foreach($column in $script:LiteratureGrid.Columns){$column.SortDirection=$null}
    Update-YearSortIndicator
    $script:PageSubtitle.Text="$($n.rows.Count) 篇文献"
    if($script:GlobalSearchQuery -or $script:LocalSearchQuery){Update-SidebarSearchHighlights}
    Queue-SearchHighlights
    Refresh-AllAttachmentManagers
}
function Update-YearSortIndicator {
    if(-not $script:LiteratureGrid){return}
    $state=if($script:CurrentCatalogId){$script:YearSortStates[[string]$script:CurrentCatalogId]}else{$null}
    $script:LiteratureGrid.Tag=(-not ($state -and [int]$state.phase -in @(1,2)))
    $yearColumn=$script:LiteratureGrid.Columns|Where-Object{[string]$_.Header -eq '年份'}|Select-Object -First 1
    if(-not $yearColumn){return}
    if($state -and [int]$state.phase -eq 1){$yearColumn.SortDirection=[System.ComponentModel.ListSortDirection]::Descending}
    elseif($state -and [int]$state.phase -eq 2){$yearColumn.SortDirection=[System.ComponentModel.ListSortDirection]::Ascending}
    else{$yearColumn.SortDirection=$null}
}
function Clear-CurrentYearSort {
    if(-not $script:CurrentCatalogId -or -not $script:YearSortStates.ContainsKey([string]$script:CurrentCatalogId)){return}
    [void]$script:YearSortStates.Remove([string]$script:CurrentCatalogId)
    $script:YearDescending=$false
    Update-YearSortIndicator
}
function Invoke-YearSortCycle($column) {
    if(-not $script:CurrentCatalogId){return}
    $catalogId=[string]$script:CurrentCatalogId
    $state=$script:YearSortStates[$catalogId]
    Record-GridUndo '按年份排序'
    if(-not $state){
        $state=@{phase=1;originalIds=@($script:CurrentRows|ForEach-Object{[string]$_.id})}
        $script:YearSortStates[$catalogId]=$state
    }elseif([int]$state.phase -eq 1){$state.phase=2}
    else{$state.phase=0}

    if([int]$state.phase -eq 0){
        $byId=@{}
        foreach($row in @($script:CurrentRows)){$byId[[string]$row.id]=$row}
        $items=@();$added=@{}
        foreach($id in @($state.originalIds)){
            $key=[string]$id
            if($byId.ContainsKey($key) -and -not $added.ContainsKey($key)){$items+=,$byId[$key];$added[$key]=$true}
        }
        foreach($row in @($script:CurrentRows)){
            $key=[string]$row.id
            if(-not $added.ContainsKey($key)){$items+=,$row;$added[$key]=$true}
        }
        [void]$script:YearSortStates.Remove($catalogId)
        $script:YearDescending=$false
        $message='已取消年份排序，并恢复原先顺序。'
    }else{
        $descending=([int]$state.phase -eq 1)
        $withYear=@($script:CurrentRows|Where-Object{[string]$_.year -match '^\d+$'}|Sort-Object {[int]$_.year} -Descending:$descending)
        $withoutYear=@($script:CurrentRows|Where-Object{[string]$_.year -notmatch '^\d+$'})
        $items=@($withYear)+@($withoutYear)
        $script:YearDescending=$descending
        $direction=if($descending){'降序'}else{'升序'}
        $message=if($descending){'已按年份降序排列；再次点击切换为升序。'}else{'已按年份升序排列；再次点击恢复原先顺序。'}
    }
    $node=Find-Node $catalogId
    if($node){$node.rows=$items}
    Set-RowNumbers $items
    $script:CurrentRows=$items
    $script:LiteratureGrid.ItemsSource=$null;$script:LiteratureGrid.ItemsSource=$items
    Update-YearSortIndicator
    Save-Data
    Queue-SearchHighlights
    $script:StatusText.Text=$message
}
function Update-DuplicateHighlights {
    foreach($row in $script:CurrentRows){
        $container=$script:LiteratureGrid.ItemContainerGenerator.ContainerFromItem($row)
        if(-not $container){continue}
        $duplicate=$false
        if(-not [string]::IsNullOrWhiteSpace($row.doi)){
            $doi=$row.doi.Trim().ToLowerInvariant()
            $duplicate=@($script:CurrentRows|Where-Object{$_.doi -and $_.doi.Trim().ToLowerInvariant() -eq $doi}).Count -gt 1
        }
        $container.Background=if($duplicate){[System.Windows.Media.Brushes]::MistyRose}else{[System.Windows.Media.Brushes]::White}
    }
}
function Commit-GridEdit($editEvent) {
    if($editEvent.EditAction -ne [System.Windows.Controls.DataGridEditAction]::Commit){$script:PendingCellEditSnapshot=$null;return}
    $fields=@{'类型'='type';'年份'='year';'期刊'='journal';'主要内容'='content';'DOI'='doi';'备注'='notes'}
    $field=if($editEvent.Column.DisplayIndex -eq 3){Get-ActiveTitleField}else{$fields[[string]$editEvent.Column.Header]}
    if(-not $field -or -not $editEvent.Row.Item){return}
    if($editEvent.EditingElement -is [System.Windows.Controls.TextBox]){$value=$editEvent.EditingElement.Text}
    elseif($editEvent.EditingElement -is [System.Windows.Controls.ComboBox]){$value=[string]$editEvent.EditingElement.SelectedValue}
    else{return}
    $item=$editEvent.Row.Item
    Record-GridUndo '编辑单元格' @() $script:PendingCellEditSnapshot
    if($item -is [System.Collections.IDictionary]){$item[$field]=$value}
    elseif($item.PSObject.Properties[$field]){$item.PSObject.Properties[$field].Value=$value}
    else{throw "文献行缺少字段：$field"}
    if($field -eq 'year'){Clear-CurrentYearSort}
    Save-Data
    $script:PendingCellEditSnapshot=$null
    Update-DuplicateHighlights
    if($script:GlobalSearchQuery -or $script:LocalSearchQuery){Update-SidebarSearchHighlights}
}
function Get-AttachmentFolder($row) { return (Join-Path $script:FilesRoot ([string]$row.id)) }
function Sync-RowAttachments($row) {
    if(-not $row -or -not $row.id){return $false}
    $root=Get-AttachmentFolder $row
    $found=@{original=@();translation=@();supporting=@();other=@();unclassified=@()}
    if(Test-Path -LiteralPath $root -PathType Container){
        $prefix=[IO.Path]::GetFullPath($root).TrimEnd('\')+'\'
        foreach($file in @(Get-ChildItem -LiteralPath $root -File -Recurse -Force -ErrorAction Stop)){
            $inside=$file.FullName.Substring($prefix.Length)
            $first=$inside.Split([char]'\')[0]
            $kind=if($first -in @('original','translation','supporting','other','unclassified')){$first}else{'other'}
            $found[$kind]+=@($file.FullName.Substring(([IO.Path]::GetFullPath($script:FilesRoot).TrimEnd('\')+'\').Length))
        }
    }
    if($row.attachments -isnot [System.Collections.IDictionary]){$row.attachments=@{}}
    $changed=$false
    foreach($kind in @('original','translation','supporting','other','unclassified')){
        $old=@($row.attachments[$kind]|Where-Object{$_}|ForEach-Object{[string]$_}|Sort-Object)
        $new=@($found[$kind]|Sort-Object)
        if([string]::Join("`n",$old) -cne [string]::Join("`n",$new)){$row.attachments[$kind]=$new;$changed=$true}
    }
    return $changed
}
function Sync-CurrentAttachments {
    $changed=$false
    foreach($row in $script:CurrentRows){if(Sync-RowAttachments $row){$changed=$true}}
    if($changed){Save-Data}
}
function Sync-AllAttachments {
    foreach($node in @($script:Data.nodes)){
        if($node.kind -eq 'catalog'){foreach($row in @($node.rows)){[void](Sync-RowAttachments $row)}}
    }
    foreach($entry in @($script:Data.recycle)){
        if($entry.type -eq 'row'){[void](Sync-RowAttachments $entry.row)}
        else{foreach($node in @($entry.nodes)){if($node.kind -eq 'catalog'){foreach($row in @($node.rows)){[void](Sync-RowAttachments $row)}}}}
    }
}
function Is-SingleAttachmentKind([string]$kind) { return ($kind -in @('original','translation','supporting')) }
function Get-AttachmentKindName([string]$kind) {
    switch($kind){'original' {return '原始 PDF'} 'translation' {return '中文翻译'} 'supporting' {return '支持文件'} default {return '其他'}}
}
function Assert-AttachmentCapacity($row,[string]$kind,[int]$incomingCount) {
    if(-not (Is-SingleAttachmentKind $kind) -or $incomingCount -le 0){return}
    if(Sync-RowAttachments $row){Save-Data}
    if(@($row.attachments[$kind]).Count+$incomingCount -gt 1){throw "此文献的[$(Get-AttachmentKindName $kind)]只能通过软件保存一个文件。若需多个文件，请在资源管理器中添加。"}
}
function Show-FileMenu($button) {
    $row=$button.DataContext
    if(-not $script:CurrentCatalogId){return}
    $container=[System.Windows.Controls.ItemsControl]::ContainerFromElement($script:LiteratureGrid,$button)
    if($container -is [System.Windows.Controls.DataGridRow]){$row=$container.Item}
    if(-not $row){return}
    if(Sync-RowAttachments $row){Save-Data}
    $mode=[string]$button.Tag
    $menu=[System.Windows.Controls.ContextMenu]::new()
    $map=@(@('原始 PDF','original'),@('中文翻译','translation'),@('支持文件','supporting'),@('其他','other'))
    foreach($entry in $map){
        $kind=$entry[1];$saved=@($row.attachments[$kind]);$mi=[System.Windows.Controls.MenuItem]::new();$mi.Header=$entry[0];$mi.IsEnabled=if($mode -eq 'upload'){(-not (Is-SingleAttachmentKind $kind) -or $saved.Count -eq 0)}else{$saved.Count -gt 0}
        if(-not $mi.IsEnabled -and $mode -eq 'upload'){$mi.ToolTip='该类型已有文件；可在资源管理器中添加更多文件。'}
        $mi.Tag=@{row=$row;kind=$kind;mode=$mode}
        $mi.Add_Click({param($sender,$eventArgs)
            $eventArgs.Handled=$true
            try { $payload=$sender.Tag; if($payload.mode -eq 'upload'){Add-Attachments $payload.row $payload.kind}else{Open-Attachments $payload.row $payload.kind} }
            catch { Show-Error $_.Exception.Message }
        })
        $menu.Items.Add($mi)|Out-Null
    }
    $button.ContextMenu=$menu; $menu.PlacementTarget=$button; $menu.Placement='Bottom'; $menu.IsOpen=$true
}
function Add-Attachments($row,[string]$kind) {
    Assert-AttachmentCapacity $row $kind 1
    $dialog=[Microsoft.Win32.OpenFileDialog]::new(); $dialog.Multiselect=(-not (Is-SingleAttachmentKind $kind)); $dialog.Title=L '选择要复制到文献库的文件'
    if($dialog.ShowDialog($script:window) -ne $true){return}
    Assert-AttachmentCapacity $row $kind $dialog.FileNames.Count
    $folder=Join-Path (Join-Path $script:FilesRoot $row.id) $kind; New-Item -ItemType Directory -Force -Path $folder|Out-Null
    try {foreach($source in $dialog.FileNames){ $name="$(New-Id)_$([IO.Path]::GetFileName($source))"; Copy-Item -LiteralPath $source -Destination (Join-Path $folder $name) -ErrorAction Stop }}
    finally {if(Sync-RowAttachments $row){Save-Data};Refresh-Grid}
}
function Open-Attachments($row,[string]$kind) {
    if(Sync-RowAttachments $row){Save-Data}
    $folder=Join-Path (Join-Path $script:FilesRoot $row.id) $kind
    if($kind -eq 'other'){
        New-Item -ItemType Directory -Force -Path $folder|Out-Null
        $otherPrefix=[IO.Path]::GetFullPath($folder).TrimEnd('\')+'\'
        foreach($relative in @($row.attachments.other)){$path=[IO.Path]::GetFullPath((Join-Path $script:FilesRoot $relative));if(-not $path.StartsWith($otherPrefix,[StringComparison]::OrdinalIgnoreCase)){$folder=Get-AttachmentFolder $row;break}}
        Start-Process explorer.exe -ArgumentList @("`"$folder`""); return
    }
    $files=@($row.attachments[$kind]); if(-not $files.Count){return}; foreach($relative in $files){$path=Join-Path $script:FilesRoot $relative; if(Test-Path $path){Start-Process -FilePath $path}}
}
function Open-AttachmentFolder($row) {
    $folder=Get-AttachmentFolder $row
    foreach($kind in @('original','translation','supporting','other','unclassified')){New-Item -ItemType Directory -Force -Path (Join-Path $folder $kind)|Out-Null}
    Start-Process explorer.exe -ArgumentList @("`"$folder`"")
}
function Get-AttachmentListItems($row) {
    $labels=@{original='原始 PDF';translation='中文翻译';supporting='支持文件';other='其他';unclassified=''}
    $items=[System.Collections.Generic.List[object]]::new()
    foreach($kind in @('original','translation','supporting','other','unclassified')){
        foreach($relative in @($row.attachments[$kind])){
            if(-not $relative){continue}
            $path=Join-Path $script:FilesRoot ([string]$relative)
            if(-not (Test-Path -LiteralPath $path -PathType Leaf)){continue}
            try{$file=Get-Item -LiteralPath $path -ErrorAction Stop}catch{continue}
            $name=Get-AttachmentDisplayName $file.Name
            $extension=$file.Extension.TrimStart('.').ToUpperInvariant()
            $format=switch($extension){'DOC' {'Word';break} 'DOCX' {'Word';break} 'XLS' {'Excel';break} 'XLSX' {'Excel';break} 'PPT' {'PowerPoint';break} 'PPTX' {'PowerPoint';break} '' {(L '文件');break} default {$extension}}
            $size=if($file.Length -lt 1024){"$($file.Length) B"}elseif($file.Length -lt 1MB){'{0:N1} KB' -f ($file.Length/1KB)}else{'{0:N1} MB' -f ($file.Length/1MB)}
            $items.Add([pscustomobject]@{Name=$name;KindName=(L $labels[$kind]);Format=$format;Size=$size;Uploaded=$file.CreationTime.ToString('yyyy-MM-dd HH:mm:ss');Path=$file.FullName;Kind=$kind;Stamp="$($file.FullName)|$($file.Length)|$($file.LastWriteTimeUtc.Ticks)|$($file.CreationTimeUtc.Ticks)"})
        }
    }
    return @($items|Sort-Object KindName,Name)
}
function Get-AttachmentDisplayName([string]$fileName) { return ($fileName -replace '^[0-9a-fA-F]{32}_','') }
function Find-ActiveLiteratureRow([string]$rowId) {
    foreach($node in @($script:Data.nodes)){
        if($node.kind -ne 'catalog'){continue}
        foreach($row in @($node.rows)){if([string]$row.id -eq $rowId){return $row}}
    }
    return $null
}
function Get-ManagedAttachmentRow($state) {
    if(-not $state){throw '文件管理窗口已关闭。'}
    $row=Find-ActiveLiteratureRow ([string]$state.rowId)
    if(-not $row){throw '该文献已不在文献库中，请关闭此文件管理窗口。'}
    $state.row=$row
    return $row
}
function Refresh-AttachmentManager($state,$selectionPaths) {
    if(-not $state){return}
    $row=Find-ActiveLiteratureRow ([string]$state.rowId)
    if(-not $row){if($state.window.IsVisible){$state.window.Close()};return}
    $state.row=$row
    if(Sync-RowAttachments $row){Save-Data}
    $literatureTitle=Get-LiteratureDisplayTitle $state.row
    $state.window.Title=L $literatureTitle
    $state.heading.Text=L "文献：$literatureTitle"
    $items=@(Get-AttachmentListItems $state.row)
    $signature=[string]::Join("`n",@($items|ForEach-Object{$_.Stamp+'|'+$_.Kind}))
    if($signature -ceq $state.signature -and $null -eq $selectionPaths){return}
    $selected=@{}
    $paths=if($null -ne $selectionPaths){@($selectionPaths)}else{@($state.grid.SelectedItems|ForEach-Object{[string]$_.Path})}
    foreach($oldPath in $paths){
        $path=[string]$oldPath
        if($state.SelectionPathRemap -and $state.SelectionPathRemap.ContainsKey($path)){$path=[string]$state.SelectionPathRemap[$path]}
        $selected[$path]=$true
    }
    $state.Refreshing=$true
    try {
        $state.grid.ItemsSource=$null;$state.grid.ItemsSource=$items
        foreach($item in $items){if($selected.ContainsKey([string]$item.Path)){$state.grid.SelectedItems.Add($item)}}
        $state.SelectionPathRemap=$null
        $state.signature=$signature
        $state.count.Text=L "$($items.Count) 个文件。复制或剪切后，可在另一篇文献的文件管理窗口粘贴；上传时间按此设备上的文件创建时间显示。"
    } finally {$state.Refreshing=$false}
    Update-ManagedAttachmentTypeSelection $state
}
function Refresh-AllAttachmentManagers {
    foreach($state in @($script:AttachmentManagerStates)){
        if($state -and $state.window -and $state.window.IsVisible){Refresh-AttachmentManager $state}
    }
}
function Update-ManagedAttachmentTypeSelection($state) {
    if(-not $state -or -not $state.typeBox -or $state.Refreshing){return}
    $state.UpdatingType=$true
    try {
        $selected=@($state.grid.SelectedItems)
        $kinds=@($selected|ForEach-Object{$_.Kind}|Select-Object -Unique)
        $choices=@('original','translation','supporting','other')
        for($i=0;$i -lt $choices.Count;$i++){
            $targetKind=$choices[$i]
            $movingCount=0
            foreach($item in $selected){if($item.Kind -ne $targetKind){$movingCount++}}
            $occupied=@($state.row.attachments[$targetKind]).Count
            $option=[System.Windows.Controls.ComboBoxItem]$state.typeBox.Items[$i]
            $option.IsEnabled=(-not (Is-SingleAttachmentKind $targetKind) -or $movingCount -eq 0 -or $occupied+$movingCount -le 1)
        }
        $state.typeBox.IsEnabled=($selected.Count -gt 0)
        $state.typeBox.SelectedIndex=if($selected.Count -and $kinds.Count -eq 1){[array]::IndexOf($choices,[string]$kinds[0])}else{-1}
    } finally {$state.UpdatingType=$false}
}
function Set-ManagedAttachmentClipboard($row,$items,[bool]$cut,$state) {
    $entries=@()
    foreach($item in $items){
        if(Test-Path -LiteralPath $item.Path -PathType Leaf){$entries+=@(@{Path=[string]$item.Path;Name=[string]$item.Name;Kind=[string]$item.Kind;SourceRowId=[string]$row.id})}
    }
    if(-not $entries.Count){return}
    $script:ManagedAttachmentClipboard=@{Mode=$(if($cut){'cut'}else{'copy'});Entries=$entries}
    if($state){$state.count.Text=if($script:UiLanguage -eq 'en-US'){"$(if($cut){'Cut'}else{'Copied'}) $($entries.Count) files. Right-click an empty area in the destination paper's file manager to paste."}else{"已$(if($cut){'剪切'}else{'复制'}) $($entries.Count) 个文件。请在目标文献的文件管理窗口右键空白处粘贴。"}}
}
function Paste-ManagedAttachments($targetRow,$state) {
    $clipboard=$script:ManagedAttachmentClipboard
    if(-not $clipboard -or -not $clipboard.Entries.Count){return}
    if($clipboard.Mode -eq 'cut'){
        foreach($entry in @($clipboard.Entries)){
            if(-not (Find-ActiveLiteratureRow ([string]$entry.SourceRowId))){throw '剪切的源文献已不在文献库中，请重新选择文件。'}
        }
    }
    if(Sync-RowAttachments $targetRow){Save-Data}
    $incoming=@{}
    foreach($entry in @($clipboard.Entries)){
        if($clipboard.Mode -eq 'cut' -and $entry.SourceRowId -eq $targetRow.id){continue}
        if((Is-SingleAttachmentKind ([string]$entry.Kind)) -and (Test-Path -LiteralPath $entry.Path -PathType Leaf)){
            $kind=[string]$entry.Kind
            if(-not $incoming.ContainsKey($kind)){$incoming[$kind]=0}
            $incoming[$kind]++
        }
    }
    $conflicts=@()
    foreach($kind in $incoming.Keys){
        if(@($targetRow.attachments[$kind]).Count+[int]$incoming[$kind] -gt 1){$conflicts+=@(Get-AttachmentKindName $kind)}
    }
    $conflictNames=$conflicts -join '、'
    if($conflicts.Count -and -not (Confirm-Action "${conflictNames}文件已经存在，请确认")){return}
    $remaining=@();$completed=0;$errors=@()
    foreach($entry in @($clipboard.Entries)){
        if(-not (Test-Path -LiteralPath $entry.Path -PathType Leaf)){$errors+=@("文件已不存在：$($entry.Name)");$remaining+=@($entry);continue}
        if($clipboard.Mode -eq 'cut' -and $entry.SourceRowId -eq $targetRow.id){$remaining+=@($entry);continue}
        try {
            $folder=Join-Path (Get-AttachmentFolder $targetRow) $entry.Kind
            New-Item -ItemType Directory -Force -Path $folder|Out-Null
            $destination=Join-Path $folder "$(New-Id)_$($entry.Name)"
            if($clipboard.Mode -eq 'cut'){Move-Item -LiteralPath $entry.Path -Destination $destination -ErrorAction Stop}
            else{Copy-Item -LiteralPath $entry.Path -Destination $destination -ErrorAction Stop}
            $completed++
        } catch {$errors+=@("$($entry.Name)：$($_.Exception.Message)");$remaining+=@($entry)}
    }
    $changed=Sync-RowAttachments $targetRow
    foreach($sourceId in @($clipboard.Entries|ForEach-Object{[string]$_.SourceRowId}|Sort-Object -Unique)){
        $sourceRow=Find-ActiveLiteratureRow $sourceId
        if($sourceRow -and (Sync-RowAttachments $sourceRow)){$changed=$true}
    }
    if($changed){Save-Data}
    if($clipboard.Mode -eq 'cut'){$script:ManagedAttachmentClipboard=if($remaining.Count){@{Mode='cut';Entries=$remaining}}else{$null}}
    Refresh-AllAttachmentManagers
    if($errors.Count){Show-Error "已粘贴 $completed 个文件。以下文件未能粘贴：`n$($errors -join "`n")"}
}
function Rename-ManagedAttachment($row,$item,$state) {
    if(-not $item){return}
    $name=[Microsoft.VisualBasic.Interaction]::InputBox((L '请输入新的文件名称（包含扩展名）：'),(L '重命名文件'),[string]$item.Name).Trim()
    if(-not $name -or $name -eq $item.Name){return}
    if($name -eq '.' -or $name -eq '..' -or $name.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0){throw '文件名称包含无效字符。'}
    if(-not (Test-Path -LiteralPath $item.Path -PathType Leaf)){throw '文件已不存在。'}
    $newName="$(New-Id)_$name"
    Rename-Item -LiteralPath $item.Path -NewName $newName -ErrorAction Stop
    if($state){$remap=@{};$remap[[string]$item.Path]=Join-Path ([IO.Path]::GetDirectoryName($item.Path)) $newName;$state.SelectionPathRemap=$remap}
    if(Sync-RowAttachments $row){Save-Data}
    Refresh-AllAttachmentManagers
}
function Move-AttachmentTypes($row,$items,[string]$targetKind,$state) {
    if($targetKind -notin @('original','translation','supporting','other')){return}
    $selectionPaths=@($items|ForEach-Object{[string]$_.Path})
    $moving=@($items|Where-Object{$_.Kind -ne $targetKind -and (Test-Path -LiteralPath $_.Path -PathType Leaf)})
    Assert-AttachmentCapacity $row $targetKind $moving.Count
    $targetFolder=Join-Path (Get-AttachmentFolder $row) $targetKind
    New-Item -ItemType Directory -Force -Path $targetFolder|Out-Null
    $moved=@{}
    try {
        foreach($item in $items){
            if($item.Kind -eq $targetKind -or -not (Test-Path -LiteralPath $item.Path -PathType Leaf)){continue}
            $destination=Join-Path $targetFolder ([IO.Path]::GetFileName($item.Path))
            if(Test-Path -LiteralPath $destination){$destination=Join-Path $targetFolder "$(New-Id)_$($item.Name)"}
            Move-Item -LiteralPath $item.Path -Destination $destination -ErrorAction Stop
            $moved[[string]$item.Path]=$destination
        }
    } finally {
        if($state){$state.SelectionPathRemap=$moved}
        if(Sync-RowAttachments $row){Save-Data}
        Refresh-AttachmentManager $state $selectionPaths
        if($state){
            $restoredPaths=@()
            foreach($path in $selectionPaths){
                if($moved.ContainsKey([string]$path)){$restoredPaths+=@([string]$moved[[string]$path])}
                else{$restoredPaths+=@([string]$path)}
            }
            $state.PendingSelectionPaths=$restoredPaths
            $state.grid.Tag=$state
            $pendingGrid=$state.grid
            $restoreSelection={
                try {
                    $pendingState=$pendingGrid.Tag
                    if(-not $pendingState -or $null -eq $pendingState.PendingSelectionPaths){return}
                    $wanted=@{}
                    foreach($path in @($pendingState.PendingSelectionPaths)){$wanted[[string]$path]=$true}
                    $pendingState.PendingSelectionPaths=$null
                    $pendingState.Refreshing=$true
                    try {
                        $pendingState.grid.SelectedItems.Clear()
                        foreach($entry in @($pendingState.grid.ItemsSource)){
                            if($wanted.ContainsKey([string]$entry.Path)){$pendingState.grid.SelectedItems.Add($entry)}
                        }
                    } finally {$pendingState.Refreshing=$false}
                    Update-ManagedAttachmentTypeSelection $pendingState
                } catch {Report-NonfatalError '恢复附件选中状态' $_}
            }.GetNewClosure()
            [void]$state.grid.Dispatcher.BeginInvoke([Action]$restoreSelection,[System.Windows.Threading.DispatcherPriority]::Background)
        }
        Refresh-AllAttachmentManagers
    }
}
function New-ManagedAttachmentFileMenu($state) {
    $menu=[System.Windows.Controls.ContextMenu]::new()
    $copy=[System.Windows.Controls.MenuItem]::new();$copy.Header='复制';$copy.Tag=$state;$copy.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Set-ManagedAttachmentClipboard $row @($s.grid.SelectedItems) $false $s}catch{Report-NonfatalError '复制附件' $_}});$menu.Items.Add($copy)|Out-Null
    $cut=[System.Windows.Controls.MenuItem]::new();$cut.Header='剪切';$cut.Tag=$state;$cut.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Set-ManagedAttachmentClipboard $row @($s.grid.SelectedItems) $true $s}catch{Report-NonfatalError '剪切附件' $_}});$menu.Items.Add($cut)|Out-Null
    $rename=[System.Windows.Controls.MenuItem]::new();$rename.Header='重命名';$rename.IsEnabled=($state.grid.SelectedItems.Count -eq 1);$rename.Tag=$state;$rename.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;if($s.grid.SelectedItems.Count -eq 1){Rename-ManagedAttachment $row $s.grid.SelectedItems[0] $s}}catch{Report-NonfatalError '重命名附件' $_}});$menu.Items.Add($rename)|Out-Null
    return $menu
}
function New-ManagedAttachmentBlankMenu($state) {
    $menu=[System.Windows.Controls.ContextMenu]::new()
    $paste=[System.Windows.Controls.MenuItem]::new();$paste.Header='粘贴';$paste.IsEnabled=($null -ne $script:ManagedAttachmentClipboard -and @($script:ManagedAttachmentClipboard.Entries).Count -gt 0);$paste.Tag=$state;$paste.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Paste-ManagedAttachments $row $s}catch{Report-NonfatalError '粘贴附件' $_}});$menu.Items.Add($paste)|Out-Null
    $all=[System.Windows.Controls.MenuItem]::new();$all.Header='全选';$all.Tag=$state;$all.Add_Click({param($sender,$eventArgs)$sender.Tag.grid.SelectAll()});$menu.Items.Add($all)|Out-Null
    return $menu
}
function Upload-ManagedAttachments($row,[string]$kind,$state) {
    if($kind -notin @('original','translation','supporting','other')){return}
    Assert-AttachmentCapacity $row $kind 1
    $picker=[Microsoft.Win32.OpenFileDialog]::new();$picker.Multiselect=(-not (Is-SingleAttachmentKind $kind));$picker.Title=L '选择要上传的文件'
    $owner=if($state){$state.window}else{$script:window}
    if($picker.ShowDialog($owner) -ne $true){return}
    Assert-AttachmentCapacity $row $kind $picker.FileNames.Count
    $folder=Join-Path (Get-AttachmentFolder $row) $kind
    New-Item -ItemType Directory -Force -Path $folder|Out-Null
    try {
        foreach($source in $picker.FileNames){Copy-Item -LiteralPath $source -Destination (Join-Path $folder "$(New-Id)_$([IO.Path]::GetFileName($source))") -ErrorAction Stop}
    } finally {
        if(Sync-RowAttachments $row){Save-Data}
        Refresh-AllAttachmentManagers
    }
}
function Import-ManagedDroppedFiles($state,$paths) {
    $row=Get-ManagedAttachmentRow $state
    $sources=@($paths|Where-Object{$_ -and (Test-Path -LiteralPath $_ -PathType Leaf)})
    if(-not $sources.Count){return}
    $folder=Join-Path (Get-AttachmentFolder $row) 'unclassified'
    New-Item -ItemType Directory -Force -Path $folder|Out-Null
    $errors=@()
    try {
        foreach($source in $sources){
            try {
                $destination=Join-Path $folder "$(New-Id)_$([IO.Path]::GetFileName($source))"
                Copy-Item -LiteralPath $source -Destination $destination -ErrorAction Stop
            } catch {$errors+=@("$([IO.Path]::GetFileName($source))：$($_.Exception.Message)")}
        }
    } finally {
        if(Sync-RowAttachments $row){Save-Data}
        Refresh-AllAttachmentManagers
    }
    if($errors.Count){Show-Error "以下文件未能导入：`n$($errors -join "`n")"}
}
function Show-ManagedUploadMenu($button,$row,$state) {
    if(Sync-RowAttachments $row){Save-Data}
    $menu=[System.Windows.Controls.ContextMenu]::new()
    foreach($entry in @(@('原始 PDF','original'),@('中文翻译','translation'),@('支持文件','supporting'),@('其他','other'))){
        $item=[System.Windows.Controls.MenuItem]::new();$item.Header=$entry[0];$item.Tag=@{row=$row;kind=$entry[1];state=$state}
        if((Is-SingleAttachmentKind ([string]$entry[1])) -and @($row.attachments[$entry[1]]).Count -gt 0){$item.IsEnabled=$false;$item.ToolTip='该类型已有文件；可在资源管理器中添加更多文件。'}
        $item.Add_Click({param($sender,$eventArgs)try{$row=Get-ManagedAttachmentRow $sender.Tag.state;Upload-ManagedAttachments $row ([string]$sender.Tag.kind) $sender.Tag.state}catch{Report-NonfatalError '上传附件' $_}})
        $menu.Items.Add($item)|Out-Null
    }
    $menu.PlacementTarget=$button;$menu.Placement='Bottom';$menu.IsOpen=$true
}
function Delete-ManagedAttachments($row,$items,$state) {
    $selected=@($items)
    if(-not $selected.Count){return}
    if(-not (Confirm-Action "将选中的 $($selected.Count) 个文件移入软件回收站？")){return}
    $errors=@()
    foreach($item in $selected){
        if(-not (Test-Path -LiteralPath $item.Path -PathType Leaf)){$errors+=@("文件已不存在：$($item.Name)");continue}
        try {
            $id=New-Id
            $relative=Join-Path (Join-Path '_recycle' $id) ([IO.Path]::GetFileName($item.Path))
            $destination=Join-Path $script:FilesRoot $relative
            New-Item -ItemType Directory -Force -Path ([IO.Path]::GetDirectoryName($destination))|Out-Null
            Move-Item -LiteralPath $item.Path -Destination $destination -ErrorAction Stop
            $script:Data.recycle+=@(@{id=$id;type='file';deletedAt=(Get-Date).ToString('s');rootName="[文件] $($item.Name)";file=@{rowId=[string]$row.id;kind=[string]$item.Kind;name=[string]$item.Name;storedRelative=$relative}})
        } catch {$errors+=@("$($item.Name)：$($_.Exception.Message)")}
    }
    [void](Sync-RowAttachments $row)
    Save-Data
    Refresh-AllAttachmentManagers
    if($errors.Count){Show-Error "以下文件未能移入回收站：`n$($errors -join "`n")"}
}
function Show-AttachmentManager($row) {
    if(Sync-RowAttachments $row){Save-Data}
    $literatureTitle=Get-LiteratureDisplayTitle $row
    $dialog=[System.Windows.Window]::new();$dialog.Title=L $literatureTitle;$dialog.Width=900;$dialog.Height=540;$dialog.MinWidth=700;$dialog.MinHeight=400;$dialog.Owner=$script:window;$dialog.WindowStartupLocation='CenterOwner'
    Apply-DialogAppearance $dialog
    $layout=[System.Windows.Controls.DockPanel]::new();$layout.Margin=[System.Windows.Thickness]::new(16)
    $heading=[System.Windows.Controls.TextBlock]::new();$heading.Text=L "文献：$literatureTitle";$heading.FontSize=17;$heading.FontWeight='SemiBold';$heading.TextTrimming='CharacterEllipsis';$heading.Margin=[System.Windows.Thickness]::new(0,0,0,12);[System.Windows.Controls.DockPanel]::SetDock($heading,'Top');$layout.Children.Add($heading)|Out-Null
    $bottom=[System.Windows.Controls.StackPanel]::new();$bottom.Margin=[System.Windows.Thickness]::new(0,12,0,0);[System.Windows.Controls.DockPanel]::SetDock($bottom,'Bottom')
    $count=[System.Windows.Controls.TextBlock]::new();$count.Foreground=[System.Windows.Media.Brushes]::DimGray;$count.Margin=[System.Windows.Thickness]::new(0,0,0,10);$bottom.Children.Add($count)|Out-Null
    $actions=[System.Windows.Controls.WrapPanel]::new()
    $upload=[System.Windows.Controls.Button]::new();$upload.Content='上传';$upload.Style=$dialog.Resources['PrimaryButtonStyle'];$upload.Margin=[System.Windows.Thickness]::new(0,0,8,8);$actions.Children.Add($upload)|Out-Null
    $copy=[System.Windows.Controls.Button]::new();$copy.Content='复制';$copy.IsEnabled=$false;$copy.Margin=[System.Windows.Thickness]::new(0,0,8,8);$actions.Children.Add($copy)|Out-Null
    $cut=[System.Windows.Controls.Button]::new();$cut.Content='剪切';$cut.IsEnabled=$false;$cut.Margin=[System.Windows.Thickness]::new(0,0,18,8);$actions.Children.Add($cut)|Out-Null
    $delete=[System.Windows.Controls.Button]::new();$delete.Content='删除';$delete.IsEnabled=$false;$delete.Margin=[System.Windows.Thickness]::new(0,0,18,8);$actions.Children.Add($delete)|Out-Null
    $typeLabel=[System.Windows.Controls.TextBlock]::new();$typeLabel.Text='更改为';$typeLabel.VerticalAlignment='Center';$typeLabel.Margin=[System.Windows.Thickness]::new(0,0,6,8);$actions.Children.Add($typeLabel)|Out-Null
    $typeBox=[System.Windows.Controls.ComboBox]::new();$typeBox.Width=120;$typeBox.Height=36;$typeBox.VerticalContentAlignment='Center';$typeBox.Margin=[System.Windows.Thickness]::new(0,0,8,8)
    foreach($label in @('原始 PDF','中文翻译','支持文件','其他')){$option=[System.Windows.Controls.ComboBoxItem]::new();$option.Content=$label;$typeBox.Items.Add($option)|Out-Null};$typeBox.SelectedIndex=-1;$actions.Children.Add($typeBox)|Out-Null
    $explorer=[System.Windows.Controls.Button]::new();$explorer.Content='在资源管理器查看';$explorer.Margin=[System.Windows.Thickness]::new(0,0,8,8);$actions.Children.Add($explorer)|Out-Null
    $bottom.Children.Add($actions)|Out-Null;$layout.Children.Add($bottom)|Out-Null
    $grid=[System.Windows.Controls.DataGrid]::new();$grid.AutoGenerateColumns=$false;$grid.IsReadOnly=$true;$grid.CanUserAddRows=$false;$grid.CanUserDeleteRows=$false;$grid.SelectionMode='Extended';$grid.SelectionUnit='FullRow';Apply-DialogGridAppearance $grid
    $grid.Add_LoadingRow({param($sender,$eventArgs)
        $eventArgs.Row.Resources[[System.Windows.SystemColors]::InactiveSelectionHighlightBrushKey]=[System.Windows.SystemColors]::HighlightBrush
        $eventArgs.Row.Resources[[System.Windows.SystemColors]::InactiveSelectionHighlightTextBrushKey]=[System.Windows.SystemColors]::HighlightTextBrush
    })
    $columnSpecs=[System.Collections.Generic.List[object]]::new()
    foreach($spec in @(@('文件名称','Name',300,4),@('类型','KindName',110,4),@('格式','Format',110,3),@('大小','Size',100,3),@('上传时间','Uploaded',160,6))){
        $column=[System.Windows.Controls.DataGridTextColumn]::new();$column.Header=$spec[0];$column.Binding=[System.Windows.Data.Binding]::new([string]$spec[1]);$grid.Columns.Add($column)|Out-Null
        $columnSpecs.Add(@{column=$column;minimum=[double]$spec[2];characters=[double]$spec[3]})
    }
    $layout.Children.Add($grid)|Out-Null;$dialog.Content=$layout
    $state=@{rowId=[string]$row.id;row=$row;grid=$grid;count=$count;heading=$heading;typeBox=$typeBox;window=$dialog;copy=$copy;cut=$cut;delete=$delete;UpdatingType=$false;Refreshing=$false;signature=$null;SelectionPathRemap=$null;PendingSelectionPaths=$null;PendingMenu=$null}
    foreach($control in @($dialog,$grid,$upload,$copy,$cut,$delete,$typeBox,$explorer)){$control.Tag=$state}
    $state.attachmentColumnSpecs=$columnSpecs
    Set-DialogGridFontSize $grid
    $dialog.AllowDrop=$true
    $dialog.Add_PreviewDragOver({param($sender,$eventArgs)
        if($eventArgs.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)){
            $eventArgs.Effects=[System.Windows.DragDropEffects]::Copy
            $eventArgs.Handled=$true
        }
    })
    $dialog.Add_PreviewDrop({param($sender,$eventArgs)
        if(-not $eventArgs.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)){return}
        $eventArgs.Handled=$true
        try {Import-ManagedDroppedFiles $sender.Tag @($eventArgs.Data.GetData([System.Windows.DataFormats]::FileDrop))}
        catch {Report-NonfatalError '拖放导入附件' $_}
    })
    $script:AttachmentManagerStates.Add($state)
    Refresh-AttachmentManager $state
    $upload.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Show-ManagedUploadMenu $sender $row $s}catch{Report-NonfatalError '上传附件' $_}})
    $copy.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Set-ManagedAttachmentClipboard $row @($s.grid.SelectedItems) $false $s}catch{Report-NonfatalError '复制附件' $_}})
    $cut.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Set-ManagedAttachmentClipboard $row @($s.grid.SelectedItems) $true $s}catch{Report-NonfatalError '剪切附件' $_}})
    $delete.Add_Click({param($sender,$eventArgs)try{$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;Delete-ManagedAttachments $row @($s.grid.SelectedItems) $s}catch{Report-NonfatalError '删除附件' $_}})
    $grid.Add_SelectionChanged({param($sender,$eventArgs)
        $s=$sender.Tag
        Update-ManagedAttachmentTypeSelection $s
        $hasSelection=($s.grid.SelectedItems.Count -gt 0)
        $s.copy.IsEnabled=$hasSelection;$s.cut.IsEnabled=$hasSelection;$s.delete.IsEnabled=$hasSelection
    })
    $typeBox.Add_DropDownOpened({param($sender,$eventArgs)
        try {$s=$sender.Tag;$row=Get-ManagedAttachmentRow $s;if(Sync-RowAttachments $row){Save-Data};Update-ManagedAttachmentTypeSelection $s}
        catch {Report-NonfatalError '刷新附件类型' $_}
    })
    $typeBox.Add_SelectionChanged({param($sender,$eventArgs)
        $s=$sender.Tag
        if(-not $s -or $s.UpdatingType -or $s.typeBox.SelectedIndex -lt 0 -or -not $s.grid.SelectedItems.Count){return}
        try {
            $kinds=@('original','translation','supporting','other')
            $row=Get-ManagedAttachmentRow $s
            Move-AttachmentTypes $row @($s.grid.SelectedItems) ([string]$kinds[$s.typeBox.SelectedIndex]) $s
        } catch {Update-ManagedAttachmentTypeSelection $s;Report-NonfatalError '更改附件类型' $_}
    })
    $grid.Add_PreviewMouseRightButtonDown({param($sender,$eventArgs)
        $s=$sender.Tag
        $hit=$eventArgs.OriginalSource
        while($hit -and $hit -isnot [System.Windows.Controls.DataGridRow] -and $hit -ne $sender){$hit=Get-UiParent $hit}
        if($hit -is [System.Windows.Controls.DataGridRow]){
            $clickedPath=[string]$hit.Item.Path
            $selectedPaths=@($s.grid.SelectedItems|ForEach-Object{[string]$_.Path})
            if($clickedPath -notin $selectedPaths){$s.grid.SelectedItems.Add($hit.Item)}
            $s.PendingMenu=New-ManagedAttachmentFileMenu $s
        }else{
            $s.PendingMenu=New-ManagedAttachmentBlankMenu $s
        }
        $eventArgs.Handled=$true
    })
    $grid.Add_PreviewMouseLeftButtonDown({param($sender,$eventArgs)
        $hit=$eventArgs.OriginalSource
        while($hit -and $hit -ne $sender){
            if($hit -is [System.Windows.Controls.DataGridRow] -or
               $hit -is [System.Windows.Controls.Primitives.DataGridColumnHeader] -or
               $hit -is [System.Windows.Controls.Primitives.ScrollBar]){return}
            $hit=Get-UiParent $hit
        }
        if($hit -eq $sender){$sender.SelectedItems.Clear()}
    })
    $grid.Add_PreviewMouseRightButtonUp({param($sender,$eventArgs)
        $s=$sender.Tag
        if(-not $s.PendingMenu){return}
        $menu=$s.PendingMenu;$s.PendingMenu=$null
        $menu.PlacementTarget=$sender;$menu.Placement='MousePoint';$menu.IsOpen=$true
        $eventArgs.Handled=$true
    })
    $explorer.Add_Click({param($sender,$eventArgs)try{$row=Get-ManagedAttachmentRow $sender.Tag;Open-AttachmentFolder $row}catch{Report-NonfatalError '打开附件文件夹' $_}})
    $dialog.Add_Closed({param($sender,$eventArgs)[void]$script:AttachmentManagerStates.Remove($sender.Tag)})
    try{$dialog.Show()}catch{[void]$script:AttachmentManagerStates.Remove($state);throw}
}
function New-AttachmentCellMenu($row) {
    $menu=[System.Windows.Controls.ContextMenu]::new()
    $manage=[System.Windows.Controls.MenuItem]::new();$manage.Header='管理所有文件';$manage.Tag=$row;$manage.Add_Click({param($sender,$eventArgs) try{Show-AttachmentManager $sender.Tag}catch{Report-NonfatalError '管理所有文件' $_}});$menu.Items.Add($manage)|Out-Null
    $show=[System.Windows.Controls.MenuItem]::new();$show.Header='在资源管理器查看';$show.Tag=$row;$show.Add_Click({param($sender,$eventArgs) try{Open-AttachmentFolder $sender.Tag}catch{Report-NonfatalError '在资源管理器查看' $_}});$menu.Items.Add($show)|Out-Null
    return $menu
}
function Set-ClipboardDataWithRetry($data) {
    for($attempt=0;$attempt -lt 5;$attempt++){
        try{[System.Windows.Clipboard]::SetDataObject($data,$false);return $true}
        catch{
            if($attempt -eq 4){return $false}
            [System.Threading.Thread]::Sleep(40)
        }
    }
    return $false
}
function Copy-LiteratureRows($rowIds) {
    $wanted=@{}
    foreach($id in @($rowIds)){$wanted[[string]$id]=$true}
    $copies=[System.Collections.Generic.List[object]]::new();$changed=$false
    foreach($row in $script:CurrentRows){
        if(-not $wanted.ContainsKey([string]$row.id)){continue}
        if(Sync-RowAttachments $row){$changed=$true}
        $attachments=@{original=@();translation=@();supporting=@();other=@();unclassified=@()}
        foreach($kind in @('original','translation','supporting','other','unclassified')){
            foreach($entry in @($row.attachments[$kind])){
                if($null -eq $entry -or $entry -eq ''){continue}
                if($entry -is [string]){$attachments[$kind]+=@($entry);continue}
                if($entry -is [System.Collections.IDictionary] -and $entry.Contains('path') -and $entry['path'] -is [string]){$attachments[$kind]+=@($entry['path']);continue}
                throw "无法复制附件：$kind 分类中有无法识别的路径记录。"
            }
        }
        $copies.Add(@{rowId=[string]$row.id;type=$row.type;year=$row.year;title=$row.title;titleZh=$row.titleZh;journal=$row.journal;content=$row.content;doi=$row.doi;notes=$row.notes;attachments=$attachments})
    }
    if($changed){Save-Data}
    if($copies.Count -ne $wanted.Count){throw '部分选中的文献已不存在，未更新复制内容。'}
    if(-not $copies.Count){return}
    $script:CopiedLiterature=@($copies.ToArray())
    $script:CutLiterature=$null
    $script:LiteratureClipboardToken=New-Id
    $script:LiteratureClipboardLocalOnly=$true
    $script:LiteratureClipboardSequence=[LiteratureClipboardSequence]::GetClipboardSequenceNumber()
    $script:StatusText.Text="已复制 $($copies.Count) 篇文献。右键目录表格空白处选择粘贴文献。"
}
function Copy-LiteratureRow([string]$rowId) { Copy-LiteratureRows @($rowId) }
function Should-PasteCopiedLiterature {
    if(-not $script:CopiedLiterature -or -not $script:LiteratureClipboardToken){return $false}
    return ([LiteratureClipboardSequence]::GetClipboardSequenceNumber() -eq $script:LiteratureClipboardSequence)
}
function Cut-LiteratureRows($rowIds) {
    Copy-LiteratureRows $rowIds
    if($script:CopiedLiterature -and $script:CopiedLiterature.Count -gt 0){
        $script:CutLiterature=@{catalogId=$script:CurrentCatalogId;rowIds=@($script:CopiedLiterature|ForEach-Object{[string]$_.rowId})}
        $script:StatusText.Text="已剪切 $(@($script:CopiedLiterature).Count) 篇文献。右键目标目录表格空白处选择粘贴文献。"
    }
}
function Cut-LiteratureRow([string]$rowId) { Cut-LiteratureRows @($rowId) }
function Paste-LiteratureRow {
    if(-not $script:CurrentCatalogId -or -not $script:CopiedLiterature -or $script:CopiedLiterature.Count -eq 0){return}
    $node=Find-Node $script:CurrentCatalogId
    if(-not $node){return}
    if($script:CutLiterature){
        $sourceNode=Find-Node $script:CutLiterature.catalogId
        if(-not $sourceNode){Show-Error '剪切的文献所在目录已不存在。';return}
        $wanted=@{}
        foreach($id in @($script:CutLiterature.rowIds)){$wanted[[string]$id]=$true}
        $cutRows=@($sourceNode.rows|Where-Object{$wanted.ContainsKey([string]$_.id)})
        if($cutRows.Count -ne $wanted.Count){Show-Error '部分剪切的文献已不存在，未移动任何文献。';return}
        $firstIndex=@($node.rows).Count
        if($sourceNode.id -eq $node.id){$firstIndex-= $cutRows.Count}
        Record-GridUndo '移动文献'
        $sourceNode.rows=@($sourceNode.rows|Where-Object{-not $wanted.ContainsKey([string]$_.id)})
        $node.rows+=@($cutRows)
        [void]$script:YearSortStates.Remove([string]$sourceNode.id)
        [void]$script:YearSortStates.Remove([string]$node.id)
        $script:YearDescending=$false
        Set-RowNumbers $sourceNode.rows;Set-RowNumbers $node.rows
        Save-Data;Refresh-Grid
        $script:CutLiterature=$null;$script:CopiedLiterature=$null
        $script:LiteratureGrid.ScrollIntoView($node.rows[$firstIndex])
        Select-GridRange $script:LiteratureGrid $firstIndex ($firstIndex+$cutRows.Count-1) 0 0 $true
        $script:StatusText.Text="已移动 $($cutRows.Count) 篇文献。"
        return
    }
    $newRows=[System.Collections.Generic.List[object]]::new()
    $originalRows=@($node.rows)
    $firstIndex=$originalRows.Count
    $committed=$false;$undoRecorded=$false
    try {
        foreach($source in @($script:CopiedLiterature)){
            $row=New-Row
            $newRows.Add($row)
            foreach($field in @('type','year','title','titleZh','journal','content','doi','notes')){$row.PSObject.Properties[$field].Value=$source[$field]}
            $newFolder=Get-AttachmentFolder $row
            foreach($kind in @('original','translation','supporting','other','unclassified')){
                foreach($relative in @($source['attachments'][$kind])){
                    if(-not $relative){continue}
                    if($relative -isnot [string]){throw "附件路径格式错误：$kind"}
                    $from=Get-ManagedPath $relative
                    if(-not (Test-Path -LiteralPath $from -PathType Leaf)){throw "附件不存在：$relative"}
                    $toFolder=Join-Path $newFolder $kind
                    New-Item -ItemType Directory -Force -Path $toFolder|Out-Null
                    $filename="$(New-Id)_$([IO.Path]::GetFileName($relative))"
                    Copy-Item -LiteralPath $from -Destination (Join-Path $toFolder $filename) -ErrorAction Stop
                    $row.attachments[$kind]+=@((Join-Path (Join-Path $row.id $kind) $filename))
                }
            }
        }
        Record-GridUndo '粘贴文献' @($newRows|ForEach-Object{Get-AttachmentFolder $_})
        $undoRecorded=$true
        $node.rows=@($originalRows)+@($newRows.ToArray())
        Clear-CurrentYearSort
        Set-RowNumbers $node.rows
        Save-Data;$committed=$true;Refresh-Grid
        $script:LiteratureGrid.ScrollIntoView($node.rows[$firstIndex])
        Select-GridRange $script:LiteratureGrid $firstIndex ($firstIndex+$newRows.Count-1) 0 0 $true
        $script:StatusText.Text="已粘贴 $($newRows.Count) 篇文献。"
    } catch {
        if(-not $committed){
            if($undoRecorded -and $script:UndoStack.Count){$script:UndoStack.RemoveAt($script:UndoStack.Count-1)}
            $node.rows=$originalRows
            $filesRoot=[IO.Path]::GetFullPath($script:FilesRoot).TrimEnd('\')+'\'
            foreach($row in $newRows){
                $folder=[IO.Path]::GetFullPath((Get-AttachmentFolder $row))
                if($folder.StartsWith($filesRoot,[StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $folder -PathType Container)){Remove-Item -LiteralPath $folder -Recurse -Force}
            }
        }
        Show-Error "粘贴文献失败：$($_.Exception.Message)"
    }
}
function New-Heading($parentId) {
    $name=[Microsoft.VisualBasic.Interaction]::InputBox((L '输入标题名称'),(L '新建标题'))
    if([string]::IsNullOrWhiteSpace($name)){return}
    if($parentId -and $script:TreeById.ContainsKey($parentId)){$script:TreeById[$parentId].IsExpanded=$true}
    $node=@{id=(New-Id);kind='heading';name=$name.Trim();parentId=$parentId;order=(Get-NextChildOrder $parentId);rows=@()}; $script:Data.nodes+=@($node); Save-Data; Refresh-Tree
}
function New-Catalog($parentId) {
    $name=[Microsoft.VisualBasic.Interaction]::InputBox((L '输入目录名称'),(L '新建目录'))
    if([string]::IsNullOrWhiteSpace($name)){return}
    if($parentId -and $script:TreeById.ContainsKey($parentId)){$script:TreeById[$parentId].IsExpanded=$true}
    $node=@{id=(New-Id);kind='catalog';name=$name.Trim();parentId=$parentId;order=(Get-NextChildOrder $parentId);rows=@()}; $script:Data.nodes+=@($node); Save-Data; Refresh-Tree; Set-CurrentCatalog $node
}
function Rename-Node($node) { $name=[Microsoft.VisualBasic.Interaction]::InputBox((L '输入新名称'),(L '重命名'),$node.name); if(-not [string]::IsNullOrWhiteSpace($name)){ $node.name=$name.Trim(); Save-Data; Refresh-Tree } }
function Add-MoveDestinationBranch($parentId,[System.Windows.Controls.ItemCollection]$items,$excludedIds) {
    foreach($candidate in (Get-Children $parentId)){
        if($candidate.kind -ne 'heading' -or $candidate.id -in $excludedIds){continue}
        $item=[System.Windows.Controls.TreeViewItem]::new()
        $item.Header=$candidate.name;$item.Tag=$candidate.id;$item.IsExpanded=$true
        $items.Add($item)|Out-Null
        Add-MoveDestinationBranch $candidate.id $item.Items $excludedIds
    }
}
function Get-HeadingPath($headingId) {
    if(-not $headingId){return '根目录'}
    $names=[System.Collections.Generic.List[string]]::new()
    $currentId=$headingId
    for($i=0;$i -lt $script:Data.nodes.Count -and $currentId;$i++){
        $current=Find-Node $currentId
        if(-not $current){break}
        $names.Insert(0,[string]$current.name)
        $currentId=$current.parentId
    }
    return '根目录 / '+($names -join ' / ')
}
function Apply-NodeMove($node,$parentId) {
    if($parentId){
        $target=Find-Node $parentId
        if(-not $target -or $target.kind -ne 'heading'){throw '目标标题已不存在。'}
        if($node.kind -eq 'heading' -and $parentId -in (Get-DescendantIds $node.id)){throw '不能移动到自身或下级标题。'}
    }
    if($node.parentId -eq $parentId){return}
    $previousParent=$node.parentId
    $previousOrder=$node.order
    $nextOrder=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
    foreach($sibling in (Get-Children $parentId)){if([long]$sibling.order -ge $nextOrder){$nextOrder=[long]$sibling.order+1}}
    $node.parentId=$parentId
    $node.order=$nextOrder
    try{Save-Data}catch{$node.parentId=$previousParent;$node.order=$previousOrder;throw}
    Refresh-Tree
    if($parentId -and $script:TreeById.ContainsKey($parentId)){$script:TreeById[$parentId].IsExpanded=$true}
    $script:StatusText.Text="已移动 [$($node.name)]。"
}
function Move-Node($node) {
    $w=[System.Windows.Window]::new();$w.Title="移动 [$($node.name)] 至";$w.Width=480;$w.Height=550;$w.MinWidth=380;$w.MinHeight=350;$w.Owner=$script:window;$w.WindowStartupLocation='CenterOwner'
    Apply-DialogAppearance $w
    $layout=[System.Windows.Controls.Grid]::new();$layout.Margin=[System.Windows.Thickness]::new(18)
    $layout.RowDefinitions.Add([System.Windows.Controls.RowDefinition]::new())|Out-Null
    $layout.RowDefinitions[0].Height=[System.Windows.GridLength]::Auto
    $layout.RowDefinitions.Add([System.Windows.Controls.RowDefinition]::new())|Out-Null
    $layout.RowDefinitions.Add([System.Windows.Controls.RowDefinition]::new())|Out-Null
    $layout.RowDefinitions[2].Height=[System.Windows.GridLength]::Auto
    $hint=[System.Windows.Controls.TextBlock]::new();$hint.Text="当前：$(Get-HeadingPath $node.parentId)`n点击选择目标位置，再点击移动到此处。";$hint.Margin=[System.Windows.Thickness]::new(0,0,0,10);$hint.TextWrapping='Wrap';[System.Windows.Controls.Grid]::SetRow($hint,0);$layout.Children.Add($hint)|Out-Null
    $tree=[System.Windows.Controls.TreeView]::new();$tree.Background=[System.Windows.Media.Brushes]::White;$tree.BorderBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#E5E5EA');[System.Windows.Controls.Grid]::SetRow($tree,1);$layout.Children.Add($tree)|Out-Null
    $root=[System.Windows.Controls.TreeViewItem]::new();$root.Header='根目录（最外层）';$root.Tag='';$root.IsExpanded=$true;$tree.Items.Add($root)|Out-Null
    $excluded=if($node.kind -eq 'heading'){@(Get-DescendantIds $node.id)}else{@()}
    Add-MoveDestinationBranch $null $root.Items $excluded
    $footer=[System.Windows.Controls.StackPanel]::new();$footer.Margin=[System.Windows.Thickness]::new(0,12,0,0)
    $destination=[System.Windows.Controls.TextBlock]::new();$destination.Text='目标：尚未选择';$destination.TextWrapping='Wrap';$destination.Margin=[System.Windows.Thickness]::new(0,0,0,10);$footer.Children.Add($destination)|Out-Null
    $buttons=[System.Windows.Controls.StackPanel]::new();$buttons.Orientation='Horizontal';$buttons.HorizontalAlignment='Right'
    $move=[System.Windows.Controls.Button]::new();$move.Content='移动到此处';$move.Style=$w.Resources['PrimaryButtonStyle'];$move.IsEnabled=$false;$move.Margin=[System.Windows.Thickness]::new(0,0,8,0)
    $cancel=[System.Windows.Controls.Button]::new();$cancel.Content='取消';$buttons.Children.Add($move)|Out-Null;$buttons.Children.Add($cancel)|Out-Null;$footer.Children.Add($buttons)|Out-Null;[System.Windows.Controls.Grid]::SetRow($footer,2);$layout.Children.Add($footer)|Out-Null
    $tree.Add_SelectedItemChanged({
        $selected=$tree.SelectedItem
        $move.IsEnabled=($null -ne $selected)
        if($selected){$destination.Text="目标：$(Get-HeadingPath ([string]$selected.Tag))"}else{$destination.Text='目标：尚未选择'}
    })
    $move.Add_Click({
        $selected=$tree.SelectedItem
        if(-not $selected){return}
        $parentId=if([string]::IsNullOrEmpty([string]$selected.Tag)){$null}else{[string]$selected.Tag}
        try{Apply-NodeMove $node $parentId;$w.Close()}catch{Report-NonfatalError '移动项目' $_}
    })
    $cancel.Add_Click({$w.Close()})
    $w.Content=$layout;$w.ShowDialog()|Out-Null
}
function Copy-Node($node) { $script:ClipboardNodeId=$node.id;$script:ClipboardNodeCut=$false; $script:StatusText.Text="已复制 [$($node.name)]。右键目标标题粘贴。" }
function Cut-Node($node) { $script:ClipboardNodeId=$node.id;$script:ClipboardNodeCut=$true; $script:StatusText.Text="已剪切 [$($node.name)]。右键目标标题粘贴。" }
function Paste-Node($parentId) {
    if(-not $script:ClipboardNodeId){Show-Error '请先复制一个标题或目录。';return}
    $source=Find-Node $script:ClipboardNodeId; if(-not $source){Show-Error '复制内容已不存在。';return}
    if($source.kind -eq 'heading' -and $parentId -in (Get-DescendantIds $source.id)){Show-Error '不能粘贴到自身或下级标题。';return}
    if($script:ClipboardNodeCut){Apply-NodeMove $source $parentId;$script:ClipboardNodeId=$null;$script:ClipboardNodeCut=$false;return}
    $stagedNodes=[System.Collections.Generic.List[object]]::new()
    $createdFolders=[System.Collections.Generic.List[string]]::new()
    function Clone-Subtree($old,$newParent){
        $newId=New-Id
        $copy=@{id=$newId;kind=$old.kind;name=$old.name+' - 副本';parentId=$newParent;order=([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()+$stagedNodes.Count);rows=@()}
        if($old.kind -eq 'catalog'){
            foreach($r in $old.rows){
                $nr=[pscustomobject]@{id=(New-Id);type=$r.type;year=$r.year;title=$r.title;titleZh=$r.titleZh;journal=$r.journal;content=$r.content;doi=$r.doi;notes=$r.notes;attachments=@{original=@();translation=@();supporting=@();other=@();unclassified=@()}}
                foreach($k in @('original','translation','supporting','other','unclassified')){
                    foreach($rel in @($r.attachments[$k])){
                        if(-not $rel){continue}
                        $from=Get-ManagedPath ([string]$rel)
                        if(-not (Test-Path -LiteralPath $from -PathType Leaf)){throw "复制目录时附件不存在：$rel"}
                        $folder=Get-AttachmentFolder $nr
                        if(-not $createdFolders.Contains($folder)){$createdFolders.Add($folder)}
                        $to=Join-Path $folder $k
                        New-Item -ItemType Directory -Force -Path $to|Out-Null
                        $fn=[IO.Path]::GetFileName($from)
                        Copy-Item -LiteralPath $from -Destination (Join-Path $to $fn) -ErrorAction Stop
                        $nr.attachments[$k]+=@((Join-Path (Join-Path $nr.id $k) $fn))
                    }
                }
                $copy.rows+=@($nr)
            }
        }
        $stagedNodes.Add($copy)
        foreach($ch in (Get-Children $old.id)){Clone-Subtree $ch $newId}
    }
    $committed=$false
    try {
        Clone-Subtree $source $parentId
        $script:Data.nodes+=@($stagedNodes.ToArray())
        Save-Data
        $committed=$true
        Refresh-Tree
    } catch {
        if(-not $committed){
            $stagedIds=@($stagedNodes|ForEach-Object{[string]$_.id})
            $script:Data.nodes=@($script:Data.nodes|Where-Object{[string]$_.id -notin $stagedIds})
            $root=[IO.Path]::GetFullPath($script:FilesRoot).TrimEnd('\')+'\'
            foreach($folder in $createdFolders){
                $path=[IO.Path]::GetFullPath($folder)
                if($path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $path -PathType Container)){Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop}
            }
        }
        throw
    }
}
function Send-ToRecycle($node) {
    if(-not (Confirm-Action "删除 [$($node.name)] 及其所有下级内容？删除后可从回收站恢复。")){return}
    $ids=Get-DescendantIds $node.id; $bundle=@($script:Data.nodes|Where-Object{$_.id -in $ids}); $script:Data.recycle+=@(@{id=(New-Id);deletedAt=(Get-Date).ToString('s');rootName=$node.name;nodes=$bundle})
    $script:Data.nodes=@($script:Data.nodes|Where-Object{$_.id -notin $ids}); if($script:CurrentCatalogId -in $ids){Clear-LocalSearch;$script:CurrentCatalogId=$null;$script:CurrentRows=@();$script:PageTitle.Text='选择一个目录';$script:LiteratureGrid.ItemsSource=$null;$script:AddRowButton.IsEnabled=$false;$script:ExportButton.IsEnabled=$false;$script:LocalSearchBox.IsEnabled=$false;$script:LocalSearchButton.IsEnabled=$false}
    Save-Data; Refresh-Tree; Refresh-AllAttachmentManagers
}
function Remove-LiteratureRow([string]$rowId) {
    $node=Find-Node $script:CurrentCatalogId;if(-not $node){return};$row=$node.rows|Where-Object id -eq $rowId|Select-Object -First 1;if(-not $row){return}
    if(-not (Confirm-Action "将文献 [$(Get-LiteratureDisplayTitle $row)] 移入回收站？其上传文件会一并保留。")){return}
    Record-GridUndo '删除文献'
    $entry=@{id=(New-Id);type='row';deletedAt=(Get-Date).ToString('s');rootName=(Get-LiteratureDisplayTitle $row);parentCatalogId=$node.id;row=$row}
    $script:Data.recycle+=@($entry);$node.rows=@($node.rows|Where-Object id -ne $rowId);$script:CurrentRows=$node.rows;Save-Data;Refresh-Grid
}
function Make-NodeMenu($node,$treeItem) {
    $menu=[System.Windows.Controls.ContextMenu]::new()
    $actions=@('移动至','复制','剪切','重命名','删除')
    if($node.kind -eq 'heading'){$actions=@('新建下级标题','新建目录','移动至','复制','剪切','粘贴','重命名','删除')}else{$actions+=@('导出 Excel')}
    foreach($actionName in $actions){
        $mi=[System.Windows.Controls.MenuItem]::new();$mi.Header=$actionName;$mi.Tag=@{nodeId=$node.id;action=$actionName}
        $mi.Add_Click({param($sender,$eventArgs)
            $eventArgs.Handled=$true
            try {
                $target=Find-Node $sender.Tag.nodeId
                if(-not $target){return}
                switch($sender.Tag.action){
                    '新建下级标题' {New-Heading $target.id}
                    '新建目录' {New-Catalog $target.id}
                    '移动至' {Move-Node $target}
                    '复制' {Copy-Node $target}
                    '剪切' {Cut-Node $target}
                    '粘贴' {Paste-Node $target.id}
                    '重命名' {Rename-Node $target}
                    '删除' {Send-ToRecycle $target}
                    '导出 Excel' {Export-Catalog $target}
                }
            } catch {Show-Error $_.Exception.Message}
        })
        $menu.Items.Add($mi)|Out-Null
    }
    $treeItem.ContextMenu=$menu
}
function New-SidebarPath([string]$geometry,[string]$strokeColor,[double]$strokeWidth,[string]$fillColor='#00000000') {
    $path=[System.Windows.Shapes.Path]::new()
    $path.Data=[System.Windows.Media.Geometry]::Parse($geometry)
    $path.Width=18;$path.Height=18;$path.Stretch='Uniform'
    $path.Stroke=[System.Windows.Media.BrushConverter]::new().ConvertFromString($strokeColor)
    $path.StrokeThickness=$strokeWidth;$path.StrokeLineJoin='Round'
    $path.Fill=[System.Windows.Media.BrushConverter]::new().ConvertFromString($fillColor)
    $path.VerticalAlignment='Center';$path.IsHitTestVisible=$false
    return $path
}
function New-SidebarDragIcon($icon,[string]$nodeId) {
    $container=[System.Windows.Controls.Grid]::new();$container.Width=18;$container.Height=18
    $icon.IsHitTestVisible=$false
    $container.Children.Add($icon)|Out-Null
    $thumb=[System.Windows.Controls.Primitives.Thumb]::new();$thumb.Width=18;$thumb.Height=18;$thumb.Cursor='SizeAll';$thumb.Focusable=$false;$thumb.Tag=@{Role='SidebarNode';Id=$nodeId}
    $template=[System.Windows.Controls.ControlTemplate]::new([System.Windows.Controls.Primitives.Thumb])
    $surface=[System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Border])
    $surface.SetValue([System.Windows.Controls.Border]::BackgroundProperty,[System.Windows.Media.Brushes]::Transparent)
    $template.VisualTree=$surface;$thumb.Template=$template
    $container.Children.Add($thumb)|Out-Null
    return $container
}
function Move-SidebarNode([string]$sourceId,[string]$targetId,[bool]$after,[bool]$intoHeading) {
    $source=Find-Node $sourceId;$target=Find-Node $targetId
    if(-not $source -or -not $target -or $source.id -eq $target.id){return}
    if($intoHeading){
        if($source.kind -ne 'catalog' -or $target.kind -ne 'heading'){return}
        $source.parentId=$target.id
        $siblings=[System.Collections.Generic.List[object]]::new()
        foreach($node in (Get-Children $target.id)){if($node.id -ne $sourceId){$siblings.Add($node)}}
        $siblings.Add($source)
        $script:ExpansionState[[string]$target.id]=$true
        Save-SidebarExpansionState
    }else{
        if($source.kind -ne $target.kind -or [string]$source.parentId -cne [string]$target.parentId){return}
        $siblings=[System.Collections.Generic.List[object]]::new()
        foreach($node in (Get-Children $source.parentId)){if($node.id -ne $sourceId){$siblings.Add($node)}}
        $targetIndex=-1
        for($i=0;$i -lt $siblings.Count;$i++){if($siblings[$i].id -eq $targetId){$targetIndex=$i;break}}
        if($targetIndex -lt 0){return}
        if($after){$targetIndex++}
        $siblings.Insert($targetIndex,$source)
    }
    for($i=0;$i -lt $siblings.Count;$i++){$siblings[$i].order=[long]($i+1)}
    Save-Data
    Refresh-Tree
    if($source.kind -eq 'catalog' -and $script:CurrentCatalogId -eq $source.id -and $script:TreeById.ContainsKey([string]$source.id)){$script:TreeById[[string]$source.id].IsSelected=$true}
}
function Get-NearestTreeItem($element) {
    while($element -and $element -isnot [System.Windows.Controls.TreeViewItem]){$element=Get-UiParent $element}
    return $element
}
function Clear-HeadingDropMarker {
    $marker=$script:HeadingDropMarker
    if(-not $marker){return}
    $marker.Item.BorderBrush=$marker.Brush
    $marker.Item.BorderThickness=$marker.Thickness
    $marker.Item.Background=$marker.Background
    $script:HeadingDropMarker=$null
}
function Get-SidebarDropTarget([System.Windows.Point]$point,[string]$sourceId) {
    if($point.X -lt 0 -or $point.Y -lt 0 -or $point.X -gt $script:NavTree.ActualWidth -or $point.Y -gt $script:NavTree.ActualHeight){return $null}
    $hit=[System.Windows.Media.VisualTreeHelper]::HitTest($script:NavTree,$point)
    if(-not $hit){return $null}
    $item=Get-NearestTreeItem $hit.VisualHit
    $source=Find-Node $sourceId
    if(-not $item -or -not $item.Tag -or -not $source -or $item.Tag.id -eq $sourceId){return $null}
    if($source.kind -eq 'catalog' -and $item.Tag.kind -eq 'heading'){
        return @{Item=$item;After=$false;Into=$true}
    }
    if($item.Tag.kind -ne $source.kind -or [string]$item.Tag.parentId -cne [string]$source.parentId){return $null}
    $header=$item.Header
    $position=[System.Windows.Input.Mouse]::GetPosition($header)
    return @{Item=$item;After=($position.Y -gt $header.ActualHeight/2);Into=$false}
}
function Show-HeadingDropMarker($target) {
    if($target -and $script:HeadingDropMarker -and $script:HeadingDropMarker.Item -eq $target.Item -and $script:HeadingDropMarker.After -eq $target.After -and $script:HeadingDropMarker.Into -eq $target.Into){return}
    Clear-HeadingDropMarker
    if(-not $target){return}
    $item=$target.Item
    $script:HeadingDropMarker=@{Item=$item;After=$target.After;Into=$target.Into;Brush=$item.BorderBrush;Thickness=$item.BorderThickness;Background=$item.Background}
    $item.BorderBrush=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#5B7398')
    if($target.Into){$item.Background=[System.Windows.Media.BrushConverter]::new().ConvertFromString('#DCE7F8');$item.BorderThickness=[System.Windows.Thickness]::new(1)}
    else{$item.BorderThickness=if($target.After){[System.Windows.Thickness]::new(0,0,0,2)}else{[System.Windows.Thickness]::new(0,2,0,0)}}
}
function Update-HeadingIconState([System.Windows.Controls.TreeViewItem]$item) {
    if($item.Header -isnot [System.Windows.Controls.Button]){return}
    $contents=$item.Header.Content
    if($contents -isnot [System.Windows.Controls.StackPanel] -or $contents.Children.Count -lt 3){return}
    $contents.Children[0].Visibility=if($item.IsExpanded){[System.Windows.Visibility]::Collapsed}else{[System.Windows.Visibility]::Visible}
    $contents.Children[1].Visibility=if($item.IsExpanded){[System.Windows.Visibility]::Visible}else{[System.Windows.Visibility]::Collapsed}
}
function Add-TreeBranch($node,[System.Windows.Controls.ItemsControl]$parent) {
    $item=[System.Windows.Controls.TreeViewItem]::new();$item.Tag=$node;$item.Header=$node.name;$item.Padding=[System.Windows.Thickness]::new(5,5,4,5);$item.Foreground=$script:window.Foreground;$item.HorizontalAlignment='Stretch';$item.HorizontalContentAlignment='Stretch';$item.Background=[System.Windows.Media.Brushes]::Transparent
    if($node.kind -eq 'catalog'){
        $catalogHeader=[System.Windows.Controls.StackPanel]::new();$catalogHeader.Orientation='Horizontal';$catalogHeader.VerticalAlignment='Center'
        $folderIcon=New-SidebarPath 'M 3,3 L 25,3 L 36,14 L 36,41 L 3,41 Z M 25,3 L 25,14 L 36,14 M 10,21 L 29,21 M 10,28 L 29,28 M 10,35 L 29,35' '#5B7398' 1.5
        $catalogDragIcon=New-SidebarDragIcon $folderIcon ([string]$node.id)
        $catalogLabel=[System.Windows.Controls.TextBlock]::new();$catalogLabel.Text=[string]$node.name;$catalogLabel.VerticalAlignment='Center';$catalogLabel.Margin=[System.Windows.Thickness]::new(8,0,0,0)
        $catalogHeader.Children.Add($catalogDragIcon)|Out-Null;$catalogHeader.Children.Add($catalogLabel)|Out-Null
        $item.Header=$catalogHeader;$item.Foreground=$script:window.Foreground
        $item.Template=$script:window.FindResource('CatalogTreeItemTemplate')
        $item.Add_Selected({param($s,$e) if($e.OriginalSource -eq $s){$e.Handled=$true;Set-CurrentCatalog $s.Tag}})
    }else{
        $item.IsExpanded=$true
        if($script:ExpansionState -and $script:ExpansionState.ContainsKey($node.id)){$item.IsExpanded=$script:ExpansionState[$node.id]}
        $item.Add_Expanded({param($sender,$eventArgs)
            if($eventArgs.OriginalSource -ne $sender){return}
            Update-HeadingIconState $sender
            if($script:UpdatingSearchExpansion){return}
            $id=[string]$sender.Tag.id
            $script:ExpansionState[$id]=$true
            if($script:GlobalSearchQuery -or $script:LocalSearchQuery){$script:ManuallyChangedSearchNodes[$id]=$true}
            Save-SidebarExpansionState
        })
        $item.Add_Collapsed({param($sender,$eventArgs)
            if($eventArgs.OriginalSource -ne $sender){return}
            Update-HeadingIconState $sender
            if($script:UpdatingSearchExpansion){return}
            $id=[string]$sender.Tag.id
            $script:ExpansionState[$id]=$false
            if($script:GlobalSearchQuery -or $script:LocalSearchQuery){$script:ManuallyChangedSearchNodes[$id]=$true}
            Save-SidebarExpansionState
        })
        $headingContents=[System.Windows.Controls.StackPanel]::new();$headingContents.Orientation='Horizontal';$headingContents.VerticalAlignment='Center'
        $closedIcon=New-SidebarPath 'M 2,7 L 2,4 L 16,4 L 22,10 L 39,10 L 39,36 L 2,36 Z M 2,12 L 39,12' '#5B7398' 1.5
        $closedDragIcon=New-SidebarDragIcon $closedIcon ([string]$node.id)
        $openedIcon=[System.Windows.Controls.Viewbox]::new();$openedIcon.Width=18;$openedIcon.Height=18;$openedIcon.Stretch='Uniform';$openedIcon.IsHitTestVisible=$false
        $openedCanvas=[System.Windows.Controls.Canvas]::new();$openedCanvas.Width=42;$openedCanvas.Height=44
        $openedCanvas.Background=[System.Windows.Media.Brushes]::Transparent
        $openBack=New-SidebarPath 'M 4,29 L 4,6 L 17,6 L 22,11 L 37,11 L 37,17' '#5B7398' 1.5
        $openFront=New-SidebarPath 'M 2,18 L 40,18 L 34,36 L 6,36 Z' '#5B7398' 1.5 '#DCE7F8'
        $openBack.Width=[double]::NaN;$openBack.Height=[double]::NaN;$openBack.Stretch='None';$openBack.StrokeThickness=2.8
        $openFront.Width=[double]::NaN;$openFront.Height=[double]::NaN;$openFront.Stretch='None';$openFront.StrokeThickness=2.8
        $openedCanvas.Children.Add($openBack)|Out-Null;$openedCanvas.Children.Add($openFront)|Out-Null;$openedIcon.Child=$openedCanvas
        $openedDragIcon=New-SidebarDragIcon $openedIcon ([string]$node.id)
        $headingLabel=[System.Windows.Controls.TextBlock]::new();$headingLabel.Text=[string]$node.name;$headingLabel.VerticalAlignment='Center';$headingLabel.Margin=[System.Windows.Thickness]::new(8,0,0,0)
        $headingContents.Children.Add($closedDragIcon)|Out-Null;$headingContents.Children.Add($openedDragIcon)|Out-Null;$headingContents.Children.Add($headingLabel)|Out-Null
        $header=[System.Windows.Controls.Button]::new();$header.Content=$headingContents;$header.Tag=$item;$header.Style=$script:window.FindResource('HeadingRowButtonStyle');$header.Focusable=$false;$header.HorizontalAlignment='Stretch'
        $header.Add_Click({param($s,$e) $e.Handled=$true;$s.Tag.IsExpanded=-not $s.Tag.IsExpanded})
        $item.Header=$header
        Update-HeadingIconState $item
        $item.Add_Selected({param($s,$e) if($e.OriginalSource -eq $s){$e.Handled=$true;$s.IsSelected=$false}})
    }
    Make-NodeMenu $node $item; $parent.Items.Add($item)|Out-Null; $script:TreeById[$node.id]=$item
    $children=@(Get-Children $node.id)
    if($node.kind -eq 'heading' -and $children.Count -eq 0){
        $placeholder=[System.Windows.Controls.TreeViewItem]::new()
        $placeholder.Header='暂无内容 · 右键标题可新建'
        $placeholder.IsEnabled=$false
        $placeholder.Foreground=[System.Windows.Media.Brushes]::Gray
        $item.Items.Add($placeholder)|Out-Null
    }else{
        foreach($child in $children){Add-TreeBranch $child $item}
    }
}
function Update-SidebarHitAreas {
    $width=$script:NavTree.ActualWidth
    if($width -lt 100){return}
    foreach($entry in $script:TreeById.GetEnumerator()){
        $node=Find-Node $entry.Key
        if(-not $node){continue}
        $depth=0;$parentId=$node.parentId
        while($parentId -and $depth -lt $script:Data.nodes.Count){$depth++;$parent=Find-Node $parentId;if(-not $parent){break};$parentId=$parent.parentId}
        if($node.kind -eq 'catalog'){$entry.Value.MinWidth=[Math]::Max(80,$width-$depth*19-12)}
        elseif($entry.Value.Header -is [System.Windows.Controls.Button]){$entry.Value.Header.MinWidth=[Math]::Max(80,$width-$depth*19-31)}
    }
}
function Refresh-Tree {
    $script:UpdatingSearchExpansion=$true
    try {
        $script:NavTree.Items.Clear();$script:TreeById=@{}
        foreach($node in (Get-Children $null)){Add-TreeBranch $node $script:NavTree}
    } finally {$script:UpdatingSearchExpansion=$false}
    Update-SidebarHitAreas
    Update-SidebarSearchHighlights
}
function Collapse-AllHeadings {
    $script:UpdatingSearchExpansion=$true
    try {
        foreach($entry in $script:TreeById.GetEnumerator()){
            $node=Find-Node $entry.Key
            if(-not $node -or $node.kind -ne 'heading'){continue}
            $id=[string]$node.id
            $script:ExpansionState[$id]=$false
            $entry.Value.IsExpanded=$false
            Update-HeadingIconState $entry.Value
            if($script:GlobalSearchQuery -or $script:LocalSearchQuery){$script:ManuallyChangedSearchNodes[$id]=$true}
        }
        $script:AutoExpandedSearchNodes=@{}
    } finally {$script:UpdatingSearchExpansion=$false}
    Save-SidebarExpansionState
}
function Export-Catalog($node) {
    $dialog=[Microsoft.Win32.SaveFileDialog]::new();$dialog.Filter='Excel 工作簿 (*.xlsx)|*.xlsx';$dialog.FileName="$($node.name).xlsx"
    if($dialog.ShowDialog() -ne $true){return}
    $headers=@('编号','类型','年份','标题','期刊','主要内容','DOI','备注')
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip=[System.IO.Compression.ZipFile]::Open($dialog.FileName,[System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $sheet=[System.Text.StringBuilder]::new();[void]$sheet.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
        $allRows=[System.Collections.Generic.List[object]]::new();$allRows.Add($headers);$index=0;foreach($r in $node.rows){$index++;$allRows.Add(@($index,$r.type,$r.year,(Get-SearchFieldValue $r (Get-ActiveTitleField)),$r.journal,$r.content,$r.doi,$r.notes))}
        for($ri=0;$ri -lt $allRows.Count;$ri++){$cells=$allRows[$ri];$rowNum=$ri+1;[void]$sheet.Append("<row r=`"$rowNum`">");for($ci=0;$ci -lt 8;$ci++){$col=[char](65+$ci);$value=[string]$cells[$ci];$escaped=[System.Security.SecurityElement]::Escape($value);[void]$sheet.Append("<c r=`"$col$rowNum`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$escaped</t></is></c>")};[void]$sheet.Append('</row>')};[void]$sheet.Append('</sheetData></worksheet>')
        $parts=@{
            '[Content_Types].xml'='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
            '_rels/.rels'='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
            'xl/workbook.xml'='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="文献" sheetId="1" r:id="rId1"/></sheets></workbook>'
            'xl/_rels/workbook.xml.rels'='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
            'xl/worksheets/sheet1.xml'=$sheet.ToString()
        }
        foreach($part in $parts.GetEnumerator()){$entry=$zip.CreateEntry($part.Key);$stream=$entry.Open();$writer=[System.IO.StreamWriter]::new($stream,[System.Text.UTF8Encoding]::new($false));$writer.Write($part.Value);$writer.Dispose();$stream.Dispose()}
    } finally { $zip.Dispose() }
}
function Get-ManagedPath([string]$relative) {
    $root=[IO.Path]::GetFullPath($script:FilesRoot).TrimEnd('\')+'\'
    $path=[IO.Path]::GetFullPath((Join-Path $script:FilesRoot $relative))
    if(-not $path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase)){throw "附件路径超出存储目录：$relative"}
    return $path
}
function Find-LiteratureRowAnywhere([string]$rowId) {
    foreach($node in $script:Data.nodes){if($node.kind -eq 'catalog'){foreach($row in @($node.rows)){if($row.id -eq $rowId){return $row}}}}
    foreach($entry in $script:Data.recycle){
        if($entry.type -eq 'row' -and $entry.row.id -eq $rowId){return $entry.row}
        foreach($node in @($entry.nodes)){if($node.kind -eq 'catalog'){foreach($row in @($node.rows)){if($row.id -eq $rowId){return $row}}}}
    }
    return $null
}
function Restore-RecycledFile($entry) {
    $row=Find-LiteratureRowAnywhere ([string]$entry.file.rowId)
    if(-not $row){throw '原文献已不在文献库或回收站中，无法恢复此文件。'}
    $source=Get-ManagedPath ([string]$entry.file.storedRelative)
    if(-not (Test-Path -LiteralPath $source -PathType Leaf)){throw '回收站中的文件已不存在。'}
    $folder=Join-Path (Get-AttachmentFolder $row) ([string]$entry.file.kind)
    New-Item -ItemType Directory -Force -Path $folder|Out-Null
    $destination=Join-Path $folder ([IO.Path]::GetFileName($source))
    if(Test-Path -LiteralPath $destination){$destination=Join-Path $folder "$(New-Id)_$($entry.file.name)"}
    Move-Item -LiteralPath $source -Destination $destination -ErrorAction Stop
    [void](Sync-RowAttachments $row)
    $recycleFolder=[IO.Path]::GetDirectoryName($source)
    if((Test-Path -LiteralPath $recycleFolder -PathType Container) -and -not @(Get-ChildItem -LiteralPath $recycleFolder -Force).Count){Remove-Item -LiteralPath $recycleFolder}
}
function Remove-RecycleEntryFiles($entry) {
    if($entry.type -eq 'file'){
        $folder=Get-ManagedPath (Join-Path '_recycle' ([string]$entry.id))
        if(Test-Path -LiteralPath $folder -PathType Container){Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction Stop}
        return
    }
    $rows=if($entry.type -eq 'row'){@($entry.row)}else{@($entry.nodes|Where-Object kind -eq 'catalog'|ForEach-Object{$_.rows})}
    foreach($row in $rows){
        if(-not $row.id){continue}
        $folder=Get-ManagedPath ([string]$row.id)
        if(Test-Path -LiteralPath $folder -PathType Container){Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction Stop}
    }
}
function Show-Recycle {
    $w=[System.Windows.Window]::new();$w.Title='回收站';$w.Width=760;$w.Height=500;$w.Owner=$script:window;$w.WindowStartupLocation='CenterOwner'
    Apply-DialogAppearance $w
    $layout=[System.Windows.Controls.Grid]::new()
    $listRow=[System.Windows.Controls.RowDefinition]::new();$listRow.Height=[System.Windows.GridLength]::new(1,[System.Windows.GridUnitType]::Star)
    $buttonRow=[System.Windows.Controls.RowDefinition]::new();$buttonRow.Height=[System.Windows.GridLength]::Auto
    $layout.RowDefinitions.Add($listRow);$layout.RowDefinitions.Add($buttonRow)
    $list=[System.Windows.Controls.DataGrid]::new();$list.Margin=[System.Windows.Thickness]::new(16,16,16,0);$list.AutoGenerateColumns=$false;$list.IsReadOnly=$true;$list.CanUserAddRows=$false;$list.CanUserDeleteRows=$false;$list.SelectionUnit='FullRow';$list.SelectionMode='Single';Apply-DialogGridAppearance $list
    foreach($spec in @(@('项目','Name',330),@('删除时间','Deleted',205),@('数量','Count',110))){$column=[System.Windows.Controls.DataGridTextColumn]::new();$column.Header=$spec[0];$column.Width=[double]$spec[2];$column.Binding=[System.Windows.Data.Binding]::new([string]$spec[1]);$list.Columns.Add($column)|Out-Null}
    [System.Windows.Controls.Grid]::SetRow($list,0);$layout.Children.Add($list)|Out-Null
    $recycleItems=@(foreach($entry in $script:Data.recycle){$count=if($entry.type -in @('row','file')){1}else{@($entry.nodes).Count};[pscustomobject]@{Name=[string]$entry.rootName;Deleted=[string]$entry.deletedAt;Count=$count}})
    $list.ItemsSource=$recycleItems
    $bar=[System.Windows.Controls.StackPanel]::new();$bar.Orientation='Horizontal';$bar.HorizontalAlignment='Right';$bar.Margin=[System.Windows.Thickness]::new(16)
    $restore=[System.Windows.Controls.Button]::new();$restore.Content='恢复';$restore.Style=$w.Resources['PrimaryButtonStyle']
    $permanent=[System.Windows.Controls.Button]::new();$permanent.Content='彻底删除'
    $empty=[System.Windows.Controls.Button]::new();$empty.Content='清空回收站'
    foreach($button in @($restore,$permanent,$empty)){$button.MinWidth=96;$button.Height=34;$button.Margin=[System.Windows.Thickness]::new(4,0,0,0);$bar.Children.Add($button)|Out-Null}
    [System.Windows.Controls.Grid]::SetRow($bar,1);$layout.Children.Add($bar)|Out-Null;$w.Content=$layout
    $restore.Add_Click({
        $i=$list.SelectedIndex;if($i -lt 0 -or -not (Confirm-Action '恢复所选项目及其内容？')){return}
        $entry=$script:Data.recycle[$i]
        try {
            if($entry.type -eq 'file'){Restore-RecycledFile $entry}
            elseif($entry.type -eq 'row'){$catalog=Find-Node $entry.parentCatalogId;if(-not $catalog){throw '原目录已不在文献库中，请先恢复该目录。'};$catalog.rows+=@($entry.row)}
            else{$script:Data.nodes+=@($entry.nodes)}
            $script:Data.recycle=@($script:Data.recycle|Where-Object{$_.id -ne $entry.id})
            Save-Data;Refresh-Tree;if($script:CurrentCatalogId){Refresh-Grid};$w.Close()
        } catch {Report-NonfatalError '恢复回收站项目' $_}
    })
    $permanent.Add_Click({
        $i=$list.SelectedIndex;if($i -lt 0 -or -not (Confirm-Action '彻底删除所选项目及其上传文件？此操作无法撤销。')){return}
        try {$entry=$script:Data.recycle[$i];Remove-RecycleEntryFiles $entry;$script:Data.recycle=@($script:Data.recycle|Where-Object{$_.id -ne $entry.id});Save-Data;$w.Close()}
        catch {Report-NonfatalError '彻底删除回收站项目' $_}
    })
    $empty.Add_Click({
        if(-not (Confirm-Action '清空回收站并彻底删除其中所有上传文件？此操作无法撤销。')){return}
        $remaining=@();$errors=@()
        foreach($entry in $script:Data.recycle){try{Remove-RecycleEntryFiles $entry}catch{$remaining+=@($entry);$errors+=@($_.Exception.Message)}}
        $script:Data.recycle=$remaining;Save-Data;$w.Close()
        if($errors.Count){Show-Error "部分项目未能删除：`n$($errors -join "`n")"}
    })
    $w.ShowDialog()|Out-Null
}
function ConvertFrom-ClipboardTable([string]$text) {
    $rows=[System.Collections.Generic.List[object]]::new()
    $cells=[System.Collections.Generic.List[string]]::new()
    $field=[System.Text.StringBuilder]::new()
    $quoted=$false
    for($i=0;$i -lt $text.Length;$i++){
        $character=$text[$i]
        if($quoted){
            if($character -eq '"'){
                if($i+1 -lt $text.Length -and $text[$i+1] -eq '"'){[void]$field.Append('"');$i++}else{$quoted=$false}
            }elseif($character -eq "`r"){
                [void]$field.Append("`n")
                if($i+1 -lt $text.Length -and $text[$i+1] -eq "`n"){$i++}
            }else{[void]$field.Append($character)}
        }elseif($character -eq '"' -and $field.Length -eq 0){$quoted=$true}
        elseif($character -eq "`t"){$cells.Add($field.ToString());[void]$field.Clear()}
        elseif($character -eq "`r" -or $character -eq "`n"){
            $cells.Add($field.ToString());[void]$field.Clear()
            $rows.Add($cells.ToArray());$cells.Clear()
            if($character -eq "`r" -and $i+1 -lt $text.Length -and $text[$i+1] -eq "`n"){$i++}
        }else{[void]$field.Append($character)}
    }
    if($quoted){throw 'Excel 剪贴板内容包含未闭合的引号。'}
    if($cells.Count -gt 0 -or $field.Length -gt 0 -or $rows.Count -eq 0){$cells.Add($field.ToString());$rows.Add($cells.ToArray())}
    return ,$rows.ToArray()
}
function Set-PastedRowField($row,[string]$field,[string]$value) {
    if($row -is [System.Collections.IDictionary]){$row[$field]=$value;return}
    $property=$row.PSObject.Properties[$field]
    if($property){$property.Value=$value;return}
    throw "文献行缺少 [$field] 字段，无法完成粘贴。"
}
function Handle-Paste([AllowNull()][string]$text=$null) {
    if(-not $script:CurrentCatalogId){return}
    if(-not $PSBoundParameters.ContainsKey('text')){
        if(-not [System.Windows.Clipboard]::ContainsText()){return}
        $text=[System.Windows.Clipboard]::GetText()
    }
    if(-not $text){return}
    $grid=$script:LiteratureGrid
    $startRow=$grid.Items.Count;$startColumn=1
    foreach($selectedCell in $grid.SelectedCells){
        $rowIndex=$grid.Items.IndexOf($selectedCell.Item)
        if($rowIndex -lt 0){continue}
        $columnIndex=[int]$selectedCell.Column.DisplayIndex
        if($startRow -eq $grid.Items.Count -or $rowIndex -lt $startRow){$startRow=$rowIndex;$startColumn=$columnIndex}
        elseif($rowIndex -eq $startRow -and $columnIndex -lt $startColumn){$startColumn=$columnIndex}
    }
    $titleTarget=($startRow -lt $grid.Items.Count -and $startColumn -eq 3)
    if($titleTarget -and $text -notmatch '[\t\r\n]'){
        # Plain title text can begin with a quote; it is not necessarily a quoted TSV field.
        $parsed=,@($text)
    }else{
        try{$parsed=ConvertFrom-ClipboardTable $text}
        catch{
            if(-not $titleTarget -or $text.Contains("`t")){throw}
            # A multiline title copied from a document may contain unmatched quotes.
            $parsed=,@($text)
        }
    }
    $max=0;foreach($cells in $parsed){if($cells.Count -gt $max){$max=$cells.Count}}
    $fieldsByColumn=@{1='type';2='year';3=(Get-ActiveTitleField);4='journal';5='content';6='doi';8='notes'}
    $fields=@();$sourceIndices=@()
    if($startColumn -le 1 -and $max -in @(8,9)){
        $fields=@('type','year',(Get-ActiveTitleField),'journal','content','doi','notes')
        $sourceIndices=if($max -eq 9){@(1,2,3,4,5,6,8)}else{@(0,1,2,3,4,5,7)}
    }else{
        for($column=[Math]::Max(1,$startColumn);$column -le 8;$column++){if($fieldsByColumn.ContainsKey($column)){$fields+=@($fieldsByColumn[$column])}}
        for($index=0;$index -lt $max;$index++){$sourceIndices+=@($index)}
    }
    if($max -gt 9 -or $sourceIndices.Count -gt $fields.Count){Show-Error "粘贴区域超出目录的可编辑列（从当前单元格起最多 $($fields.Count) 列）。未修改表格。";return}
    foreach($cells in $parsed){
        for($index=0;$index -lt $sourceIndices.Count;$index++){
            if($sourceIndices[$index] -ge $cells.Count -or $fields[$index] -ne 'type'){continue}
            $value=[string]$cells[$sourceIndices[$index]]
            if($value -and $value -notin @('研究','综述','方法学','学位','其他')){Show-Error "文献类型 [$value] 不在下拉选项中。未修改表格。";return}
        }
    }
    $node=Find-Node $script:CurrentCatalogId
    if(-not $node){return}
    $pending=[System.Collections.Generic.List[object]]::new()
    for($offset=0;$offset -lt $parsed.Count;$offset++){
        $rowIndex=$startRow+$offset
        $isNew=$rowIndex -ge $grid.Items.Count
        if($isNew){$row=New-Row}else{$row=$grid.Items[$rowIndex]}
        $cells=$parsed[$offset]
        $values=@{}
        for($index=0;$index -lt $sourceIndices.Count;$index++){
            if($sourceIndices[$index] -ge $cells.Count){continue}
            $field=[string]$fields[$index]
            if($row -isnot [System.Collections.IDictionary] -and -not $row.PSObject.Properties[$field]){throw "文献行缺少 [$field] 字段，未修改表格。"}
            $values[$field]=[string]$cells[$sourceIndices[$index]]
        }
        $pending.Add(@{row=$row;isNew=$isNew;values=$values})
    }
    Record-GridUndo '粘贴 Excel 表格'
    if(@($pending|Where-Object{$_.values.ContainsKey('year')}).Count){Clear-CurrentYearSort}
    foreach($change in $pending){
        if($change.isNew){$node.rows+=@($change.row)}
        foreach($field in $change.values.Keys){Set-PastedRowField $change.row $field $change.values[$field]}
    }
    Set-RowNumbers $node.rows
    Save-Data;Refresh-Grid
    $columnByField=@{type=1;year=2;journal=4;content=5;doi=6;notes=8}
    $columnByField[(Get-ActiveTitleField)]=3
    $grid.SelectedCells.Clear()
    $script:GridSelectionKind='cells'
    for($offset=0;$offset -lt $parsed.Count;$offset++){
        $item=$grid.Items[$startRow+$offset]
        for($index=0;$index -lt $sourceIndices.Count;$index++){
            if($sourceIndices[$index] -lt $parsed[$offset].Count){$columnIndex=$columnByField[$fields[$index]];$grid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($item,$grid.Columns[$columnIndex]))}
        }
    }
    $firstColumn=$columnByField[$fields[0]]
    $grid.CurrentCell=[System.Windows.Controls.DataGridCellInfo]::new($grid.Items[$startRow],$grid.Columns[$firstColumn])
    $grid.ScrollIntoView($grid.Items[$startRow],$grid.Columns[$firstColumn])
    $script:StatusText.Text="已从 Excel 粘贴 $($parsed.Count) 行、$($sourceIndices.Count) 个可编辑列。"
}
function Stop-GridWheelScroll {
    if($script:GridWheelTimer){$script:GridWheelTimer.Stop()}
    $script:GridWheelScrollState=$null
}
function Initialize-GridScrolling($grid) {
    $script:GridWheelTimer=[System.Windows.Threading.DispatcherTimer]::new([System.Windows.Threading.DispatcherPriority]::Render)
    $script:GridWheelTimer.Interval=[TimeSpan]::FromMilliseconds(16)
    $script:GridWheelTimer.Add_Tick({
        $state=$script:GridWheelScrollState
        if(-not $state -or -not $state.viewer.IsLoaded){Stop-GridWheelScroll;return}
        $target=[Math]::Max(0,[Math]::Min($state.viewer.ScrollableHeight,$state.target))
        $remaining=$target-$state.viewer.VerticalOffset
        if([Math]::Abs($remaining) -le 0.5){
            $state.viewer.ScrollToVerticalOffset($target)
            Stop-GridWheelScroll
        }else{
            $state.viewer.ScrollToVerticalOffset($state.viewer.VerticalOffset+$remaining*0.35)
        }
    })
    $grid.Add_PreviewMouseWheel({param($sender,$eventArgs)
        if(-not $eventArgs.Delta){return}
        $element=$eventArgs.OriginalSource
        while($element -and $element -ne $sender){
            if($element -is [System.Windows.Controls.ComboBox] -and $element.IsDropDownOpen){return}
            $element=Get-UiParent $element
        }
        $viewer=Find-VisualDescendant $sender ([System.Windows.Controls.ScrollViewer])
        if(-not $viewer){return}
        $origin=$viewer.VerticalOffset
        if($script:GridWheelScrollState -and $script:GridWheelScrollState.viewer -eq $viewer){$origin=$script:GridWheelScrollState.target}
        # Preserve small wheel deltas from high-resolution wheels and touchpads.
        $target=[Math]::Max(0,[Math]::Min($viewer.ScrollableHeight,$origin-([double]$eventArgs.Delta/120.0)*48.0))
        if($script:GridDrag -or $script:RowReorder){
            Stop-GridWheelScroll
            $viewer.ScrollToVerticalOffset($target)
        }else{
            $script:GridWheelScrollState=@{viewer=$viewer;target=$target}
            $script:GridWheelTimer.Start()
        }
        $eventArgs.Handled=$true
    })
    # Clicking the scrollbar takes immediate control from the wheel animation.
    $grid.Add_PreviewMouseDown({Stop-GridWheelScroll})
}
function Get-GridCellAtPointer($grid) {
    $point=[System.Windows.Input.Mouse]::GetPosition($grid)
    if($grid.ActualWidth -le 2 -or $grid.ActualHeight -le 2){return $null}
    $positions=@(
        [System.Windows.Point]::new([Math]::Max(1,[Math]::Min($grid.ActualWidth-2,$point.X)),[Math]::Max(1,[Math]::Min($grid.ActualHeight-2,$point.Y))),
        [System.Windows.Point]::new([Math]::Max(12,[Math]::Min($grid.ActualWidth-30,$point.X)),[Math]::Max(55,[Math]::Min($grid.ActualHeight-30,$point.Y)))
    )
    foreach($position in $positions){
        $element=$grid.InputHitTest($position)
        while($element -and $element -isnot [System.Windows.Controls.DataGridCell]){$element=Get-UiParent $element}
        if($element){return $element}
    }
    return $null
}
function Select-GridRange($grid,[int]$startRow,[int]$endRow,[int]$startColumn,[int]$endColumn,[bool]$wholeRows,[object[]]$baseCells=@()) {
    $columns=@($grid.Columns|Sort-Object DisplayIndex)
    if(-not $columns.Count -or -not $grid.Items.Count){return}
    $firstRow=[Math]::Max(0,[Math]::Min($startRow,$endRow))
    $lastRow=[Math]::Min($grid.Items.Count-1,[Math]::Max($startRow,$endRow))
    $firstColumn=if($wholeRows){0}else{[Math]::Max(0,[Math]::Min($startColumn,$endColumn))}
    $lastColumn=if($wholeRows){$columns.Count-1}else{[Math]::Min($columns.Count-1,[Math]::Max($startColumn,$endColumn))}
    $script:ChangingGridSelection=$true
    try {
        $grid.SelectedCells.Clear()
        $selectedKeys=@{}
        foreach($selectedCell in $baseCells){
            if(-not $selectedCell.IsValid -or [string]$selectedCell.Column.Header -eq '上传和查看'){continue}
            $key="$(($selectedCell.Item).id)|$($selectedCell.Column.DisplayIndex)"
            if(-not $selectedKeys.ContainsKey($key)){$grid.SelectedCells.Add($selectedCell);$selectedKeys[$key]=$true}
        }
        for($rowIndex=$firstRow;$rowIndex -le $lastRow;$rowIndex++){
            $item=$grid.Items[$rowIndex]
            for($columnIndex=$firstColumn;$columnIndex -le $lastColumn;$columnIndex++){
                if([string]$columns[$columnIndex].Header -eq '上传和查看'){continue}
                $key="$($item.id)|$($columns[$columnIndex].DisplayIndex)"
                if(-not $selectedKeys.ContainsKey($key)){$grid.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($item,$columns[$columnIndex]));$selectedKeys[$key]=$true}
            }
        }
        $grid.CurrentCell=[System.Windows.Controls.DataGridCellInfo]::new($grid.Items[$startRow],$columns[$startColumn])
    } finally {$script:ChangingGridSelection=$false}
    $script:GridSelectionKind=if($wholeRows){'rows'}else{'cells'}
}
function Toggle-GridSelection($grid,[int]$rowIndex,[int]$columnIndex,[bool]$wholeRows) {
    $columns=@($grid.Columns|Sort-Object DisplayIndex)
    $item=$grid.Items[$rowIndex]
    $indices=if($wholeRows){@(0..($columns.Count-1))}else{@($columnIndex)}
    $infos=@()
    foreach($index in $indices){
        if([string]$columns[$index].Header -ne '上传和查看'){$infos+=@([System.Windows.Controls.DataGridCellInfo]::new($item,$columns[$index]))}
    }
    $allSelected=$true
    foreach($info in $infos){if(-not $grid.SelectedCells.Contains($info)){$allSelected=$false;break}}
    $script:ChangingGridSelection=$true
    try {
        foreach($info in $infos){
            if($allSelected){[void]$grid.SelectedCells.Remove($info)}
            elseif(-not $grid.SelectedCells.Contains($info)){$grid.SelectedCells.Add($info)}
        }
        $grid.CurrentCell=[System.Windows.Controls.DataGridCellInfo]::new($item,$columns[$columnIndex])
    } finally {$script:ChangingGridSelection=$false}
    $script:GridSelectionKind=if($wholeRows){'rows'}else{'cells'}
}
function Start-GridDrag($grid,$cell) {
    $row=[System.Windows.Controls.ItemsControl]::ContainerFromElement($grid,$cell)
    if($row -isnot [System.Windows.Controls.DataGridRow]){return $false}
    $rowIndex=$grid.Items.IndexOf($row.Item)
    $columnIndex=[int]$cell.Column.DisplayIndex
    if($rowIndex -lt 0 -or $columnIndex -lt 0){return $false}
    if([string]$cell.Column.Header -eq '上传和查看'){return $false}
    $wholeRows=($columnIndex -eq 0)
    $modifiers=[System.Windows.Input.Keyboard]::Modifiers
    $shift=(($modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne [System.Windows.Input.ModifierKeys]::None)
    $control=(($modifiers -band [System.Windows.Input.ModifierKeys]::Control) -ne [System.Windows.Input.ModifierKeys]::None)
    $baseCells=if($control){@($grid.SelectedCells)}else{@()}
    $anchorRow=$rowIndex;$anchorColumn=$columnIndex
    if($shift -and $script:GridAnchor -and $script:GridAnchor.wholeRows -eq $wholeRows){
        for($i=0;$i -lt $grid.Items.Count;$i++){
            if([string]$grid.Items[$i].id -eq $script:GridAnchor.rowId){$anchorRow=$i;$anchorColumn=[int]$script:GridAnchor.column;break}
        }
    }
    [void]$cell.Focus()
    $script:GridDrag=@{row=$anchorRow;column=$anchorColumn;wholeRows=$wholeRows;lastRow=$rowIndex;lastColumn=$columnIndex;baseCells=$baseCells}
    if($control -and -not $shift){Toggle-GridSelection $grid $rowIndex $columnIndex $wholeRows}
    else{Select-GridRange $grid $anchorRow $rowIndex $anchorColumn $columnIndex $wholeRows $baseCells}
    if(-not $shift){$script:GridAnchor=@{rowId=[string]$row.Item.id;column=$columnIndex;wholeRows=$wholeRows}}
    [void][System.Windows.Input.Mouse]::Capture($grid,[System.Windows.Input.CaptureMode]::SubTree)
    if($script:GridDragTimer){$script:GridDragTimer.Start()}
    return $true
}
function Update-GridDragEndpoint($grid) {
    $cell=Get-GridCellAtPointer $grid
    if(-not $cell){return}
    $row=[System.Windows.Controls.ItemsControl]::ContainerFromElement($grid,$cell)
    if($row -isnot [System.Windows.Controls.DataGridRow]){return}
    $rowIndex=$grid.Items.IndexOf($row.Item)
    $columnIndex=[int]$cell.Column.DisplayIndex
    if($rowIndex -lt 0 -or ($rowIndex -eq $script:GridDrag.lastRow -and $columnIndex -eq $script:GridDrag.lastColumn)){return}
    $script:GridDrag.lastRow=$rowIndex;$script:GridDrag.lastColumn=$columnIndex
    Select-GridRange $grid $script:GridDrag.row $rowIndex $script:GridDrag.column $columnIndex $script:GridDrag.wholeRows $script:GridDrag.baseCells
}
function Stop-GridDrag {
    $script:GridDrag=$null
    if($script:GridDragTimer){$script:GridDragTimer.Stop()}
    if([System.Windows.Input.Mouse]::Captured -eq $script:LiteratureGrid){[void][System.Windows.Input.Mouse]::Capture($null)}
}
function Clear-RowReorderMarker {
    $state=$script:RowReorder
    if(-not $state -or -not $state.markerRow){return}
    $state.markerRow.BorderBrush=$state.markerBrush
    $state.markerRow.BorderThickness=$state.markerThickness
    $state.markerRow=$null
}
function Start-RowReorder($thumb) {
    $grid=$script:LiteratureGrid
    if(-not $script:CurrentCatalogId -or $script:RowReorder){return}
    $sortState=$script:YearSortStates[[string]$script:CurrentCatalogId]
    if($sortState -and [int]$sortState.phase -in @(1,2)){return}
    if(-not ($grid.CommitEdit())){return}
    $row=[System.Windows.Controls.ItemsControl]::ContainerFromElement($grid,$thumb)
    if($row -isnot [System.Windows.Controls.DataGridRow]){return}
    $index=$grid.Items.IndexOf($row.Item)
    if($index -lt 0){return}
    Stop-GridDrag
    $mouse=[System.Windows.Input.Mouse]::GetPosition($grid)
    $clickedId=[string]$row.Item.id
    $pending=@($script:PendingRowReorderSelection)
    $script:PendingRowReorderSelection=$null
    if($clickedId -notin $pending){$pending=@($clickedId)}
    $selectedMap=@{}
    foreach($id in $pending){$selectedMap[[string]$id]=$true}
    $selectedIds=@();$visualRows=[System.Collections.Generic.List[object]]::new();$heightBefore=0.0;$pointerOffset=0.0
    for($i=0;$i -lt $grid.Items.Count;$i++){
        $id=[string]$grid.Items[$i].id
        if(-not $selectedMap.ContainsKey($id)){continue}
        $selectedIds+=@($id)
        $container=$grid.ItemContainerGenerator.ContainerFromIndex($i)
        $height=if($container -is [System.Windows.Controls.DataGridRow]){$container.ActualHeight}else{$grid.MinRowHeight}
        if($id -eq $clickedId){
            $top=$row.TransformToAncestor($grid).Transform([System.Windows.Point]::new(0,0)).Y
            $pointerOffset=$heightBefore+$mouse.Y-$top
        }
        if($container -is [System.Windows.Controls.DataGridRow]){
            $visualRows.Add(@{row=$container;before=$heightBefore;transform=[System.Windows.Media.TranslateTransform]::new();oldTransform=$container.RenderTransform;oldOpacity=$container.Opacity;oldZIndex=[System.Windows.Controls.Panel]::GetZIndex($container)})
        }
        $heightBefore+=$height
    }
    $script:RowReorder=@{sourceIndex=$index;selectedIds=$selectedIds;selectedMap=$selectedMap;visualRows=$visualRows;pointerOffset=$pointerOffset;insertIndex=$index;markerRow=$null;markerBrush=$null;markerThickness=$null}
    $layer=1000
    foreach($visual in $visualRows){$visual.row.RenderTransform=$visual.transform;$visual.row.Opacity=0.72;[System.Windows.Controls.Panel]::SetZIndex($visual.row,$layer);$layer++}
    Update-RowReorder
    $script:RowReorderTimer.Start()
}
function Update-RowReorder {
    $state=$script:RowReorder
    if(-not $state){return}
    $grid=$script:LiteratureGrid
    $mouse=[System.Windows.Input.Mouse]::GetPosition($grid)
    $groupTop=$mouse.Y-$state.pointerOffset
    foreach($visual in $state.visualRows){
        $currentTop=$visual.row.TransformToAncestor($grid).Transform([System.Windows.Point]::new(0,0)).Y
        $baseTop=$currentTop-$visual.transform.Y
        $visual.transform.Y=$groupTop+$visual.before-$baseTop
    }
    $insert=$grid.Items.Count
    $lastVisible=$null
    for($i=0;$i -lt $grid.Items.Count;$i++){
        if($state.selectedMap.ContainsKey([string]$grid.Items[$i].id)){continue}
        $candidate=$grid.ItemContainerGenerator.ContainerFromIndex($i)
        if($candidate -isnot [System.Windows.Controls.DataGridRow]){continue}
        $lastVisible=$candidate
        $top=$candidate.TransformToAncestor($grid).Transform([System.Windows.Point]::new(0,0)).Y
        $insert=$i+1
        if($mouse.Y -lt $top+$candidate.ActualHeight/2){$insert=$i;break}
    }
    if($insert -eq $state.insertIndex){return}
    Clear-RowReorderMarker
    $state.insertIndex=$insert
    $marker=$grid.ItemContainerGenerator.ContainerFromIndex($insert)
    $atBottom=$false
    if($marker -is [System.Windows.Controls.DataGridRow] -and $state.selectedMap.ContainsKey([string]$marker.Item.id)){$marker=$null}
    if($marker -isnot [System.Windows.Controls.DataGridRow]){$marker=$lastVisible;$atBottom=$true}
    if($marker -isnot [System.Windows.Controls.DataGridRow]){return}
    $state.markerRow=$marker;$state.markerBrush=$marker.BorderBrush;$state.markerThickness=$marker.BorderThickness
    $marker.BorderBrush=[System.Windows.Media.Brushes]::DodgerBlue
    $marker.BorderThickness=if($atBottom){[System.Windows.Thickness]::new(0,0,0,3)}else{[System.Windows.Thickness]::new(0,3,0,0)}
}
function Complete-RowReorder([bool]$cancel) {
    $state=$script:RowReorder
    if(-not $state){return}
    $script:RowReorderTimer.Stop()
    Clear-RowReorderMarker
    foreach($visual in $state.visualRows){$visual.row.RenderTransform=$visual.oldTransform;$visual.row.Opacity=$visual.oldOpacity;[System.Windows.Controls.Panel]::SetZIndex($visual.row,$visual.oldZIndex)}
    $script:RowReorder=$null
    $sortState=$script:YearSortStates[[string]$script:CurrentCatalogId]
    if($cancel -or ($sortState -and [int]$sortState.phase -in @(1,2))){return}
    $node=Find-Node $script:CurrentCatalogId
    if(-not $node -or $node.kind -ne 'catalog'){return}
    $moving=[System.Collections.Generic.List[object]]::new();$remaining=[System.Collections.Generic.List[object]]::new();$destination=0
    $original=@($node.rows)
    for($i=0;$i -lt $original.Count;$i++){
        if($state.selectedMap.ContainsKey([string]$original[$i].id)){$moving.Add($original[$i])}
        else{$remaining.Add($original[$i]);if($i -lt $state.insertIndex){$destination++}}
    }
    if(-not $moving.Count){return}
    $destination=[Math]::Max(0,[Math]::Min($destination,$remaining.Count))
    $ordered=[System.Collections.Generic.List[object]]::new()
    for($i=0;$i -le $remaining.Count;$i++){
        if($i -eq $destination){foreach($item in $moving){$ordered.Add($item)}}
        if($i -lt $remaining.Count){$ordered.Add($remaining[$i])}
    }
    $before=[string]::Join("`n",@($original|ForEach-Object{[string]$_.id}))
    $after=[string]::Join("`n",@($ordered|ForEach-Object{[string]$_.id}))
    if($before -ceq $after){return}
    Record-GridUndo '移动文献顺序'
    $node.rows=@($ordered.ToArray())
    [void]$script:YearSortStates.Remove([string]$script:CurrentCatalogId)
    $script:YearDescending=$false
    Set-RowNumbers $node.rows
    $script:CurrentRows=$node.rows
    Save-Data
    Refresh-Grid
    $script:LiteratureGrid.ScrollIntoView($node.rows[$destination])
    Select-GridRange $script:LiteratureGrid $destination ($destination+$moving.Count-1) 0 0 $true
    $script:GridAnchor=@{rowId=[string]$node.rows[$destination].id;column=0;wholeRows=$true}
    $script:StatusText.Text="已移动 $($moving.Count) 篇文献，从第 $($destination+1) 行起连续排列。"
}
function Get-GridField([int]$columnIndex) {
    $fields=@{1='type';2='year';3=(Get-ActiveTitleField);4='journal';5='content';6='doi';8='notes'}
    return $fields[$columnIndex]
}
function Get-RowFieldText($row,[string]$field) {
    if($row -is [System.Collections.IDictionary]){return [string]$row[$field]}
    $property=$row.PSObject.Properties[$field]
    if($property){return [string]$property.Value}
    return ''
}
function Get-SelectedRowIds {
    $grid=$script:LiteratureGrid;$chosen=@{}
    foreach($cell in $grid.SelectedCells){if($cell.Item -and $cell.Item.id){$chosen[[string]$cell.Item.id]=$true}}
    $ids=@()
    foreach($item in $grid.Items){if($item.id -and $chosen.ContainsKey([string]$item.id)){$ids+=@([string]$item.id)}}
    return ,$ids
}
function Get-SelectedWholeRowIds {
    $grid=$script:LiteratureGrid;$selected=@{}
    $columns=@($grid.Columns|Where-Object{[string]$_.Header -ne '上传和查看'})
    foreach($cell in $grid.SelectedCells){
        if($cell.Item -and $cell.Item.id){$selected["$($cell.Item.id)|$($cell.Column.DisplayIndex)"]=$true}
    }
    $ids=@()
    foreach($item in $grid.Items){
        if(-not $item.id){continue}
        $whole=$true
        foreach($column in $columns){if(-not $selected.ContainsKey("$($item.id)|$($column.DisplayIndex)")){$whole=$false;break}}
        if($whole){$ids+=@([string]$item.id)}
    }
    return ,$ids
}
function Remove-SelectedLiteratureRows {
    $ids=Get-SelectedRowIds
    if(-not $ids.Count){return}
    $node=Find-Node $script:CurrentCatalogId
    if(-not $node){return}
    if(-not (Confirm-Action "将选中的 $($ids.Count) 篇文献移入回收站？其上传文件会一并保留。")){return}
    Record-GridUndo '删除文献'
    foreach($id in $ids){
        $row=$node.rows|Where-Object id -eq $id|Select-Object -First 1
        if(-not $row){continue}
        $script:Data.recycle+=@(@{id=(New-Id);type='row';deletedAt=(Get-Date).ToString('s');rootName=(Get-LiteratureDisplayTitle $row);parentCatalogId=$node.id;row=$row})
    }
    $node.rows=@($node.rows|Where-Object{$_.id -notin $ids})
    $script:GridSelectionKind=$null
    Save-Data;Refresh-Grid
}
function Clear-SelectedGridCells {
    $grid=$script:LiteratureGrid
    $targets=[System.Collections.Generic.List[object]]::new()
    foreach($cell in $grid.SelectedCells){
        $field=Get-GridField ([int]$cell.Column.DisplayIndex)
        if($field){$targets.Add(@{row=$cell.Item;field=$field})}
    }
    if(-not $targets.Count){return}
    Record-GridUndo '清空单元格'
    if(@($targets|Where-Object{$_.field -eq 'year'}).Count){Clear-CurrentYearSort}
    foreach($target in $targets){Set-PastedRowField $target.row $target.field ''}
    Save-Data;Refresh-Grid;Update-DuplicateHighlights
    $script:GridSelectionKind='cells'
    $script:StatusText.Text="已清空 $($targets.Count) 个单元格。"
}
function Escape-ClipboardCell([string]$value) {
    if($value -match '[\t\r\n"]'){return '"'+$value.Replace('"','""')+'"'}
    return $value
}
function Copy-SelectedGridCells {
    $grid=$script:LiteratureGrid
    if(-not $grid.SelectedCells.Count){return $false}
    $selected=@{};$rows=@();$columns=@()
    foreach($cell in $grid.SelectedCells){
        $rowIndex=$grid.Items.IndexOf($cell.Item);$columnIndex=[int]$cell.Column.DisplayIndex
        if($rowIndex -lt 0 -or $columnIndex -eq 7){continue}
        $selected["$rowIndex`:$columnIndex"]=$true
        $rows+=@($rowIndex);$columns+=@($columnIndex)
    }
    if(-not $rows.Count){return $false}
    $editableColumns=@($columns|Where-Object{$_ -ne 0}|Sort-Object -Unique)
    if($editableColumns.Count){$columns=$editableColumns}else{$columns=@(0)}
    $firstRow=($rows|Measure-Object -Minimum).Minimum;$lastRow=($rows|Measure-Object -Maximum).Maximum
    $lines=[System.Collections.Generic.List[string]]::new()
    for($rowIndex=$firstRow;$rowIndex -le $lastRow;$rowIndex++){
        $values=[System.Collections.Generic.List[string]]::new()
        foreach($columnIndex in $columns){
            $value=''
            if($selected.ContainsKey("$rowIndex`:$columnIndex")){
                if($columnIndex -eq 0){$value=[string]$grid.Items[$rowIndex].number}
                else{$value=Get-RowFieldText $grid.Items[$rowIndex] (Get-GridField $columnIndex)}
            }
            $values.Add((Escape-ClipboardCell $value))
        }
        $lines.Add(($values.ToArray() -join "`t"))
    }
    $clipboardData=[System.Windows.DataObject]::new()
    $clipboardData.SetText(($lines.ToArray() -join "`r`n"))
    if(-not (Set-ClipboardDataWithRetry $clipboardData)){
        $script:StatusText.Text='系统剪贴板暂时被占用，请稍后重试复制。'
        return $false
    }
    $script:CopiedLiterature=$null;$script:CutLiterature=$null;$script:LiteratureClipboardToken=$null
    $script:LiteratureClipboardLocalOnly=$false
    $script:StatusText.Text="已复制 $($rows.Count) 个单元格所在区域。"
    return $true
}
function New-GridCellMenu {
    $menu=[System.Windows.Controls.ContextMenu]::new()
    foreach($name in @('复制','剪切','粘贴','清空')){
        $item=[System.Windows.Controls.MenuItem]::new();$item.Header=$name;$item.Tag=$name
        $item.Add_Click({param($sender,$eventArgs)
            try {
                switch([string]$sender.Tag){
                    '复制' {[void](Copy-SelectedGridCells)}
                    '剪切' {if(Copy-SelectedGridCells){Clear-SelectedGridCells}}
                    '粘贴' {Handle-Paste}
                    '清空' {Clear-SelectedGridCells}
                }
            } catch {Report-NonfatalError '单元格操作' $_}
        })
        $menu.Items.Add($item)|Out-Null
    }
    return $menu
}
function New-GridRowMenu([string]$rowId) {
    $menu=[System.Windows.Controls.ContextMenu]::new()
    $selected=Get-SelectedWholeRowIds
    $rowIds=if($rowId -in $selected){@($selected)}else{@($rowId)}
    $count=$rowIds.Count
    $copyLabel=if($count -gt 1){"复制选中的 $count 篇文献"}else{'复制此文献'}
    $cutLabel=if($count -gt 1){"剪切选中的 $count 篇文献"}else{'剪切此文献'}
    foreach($entry in @(@($copyLabel,'copy'),@($cutLabel,'cut'),@('删除此文献到回收站','delete'))){
        $item=[System.Windows.Controls.MenuItem]::new();$item.Header=$entry[0];$item.Tag=@{action=$entry[1];rowId=$rowId;rowIds=$rowIds}
        $item.Add_Click({param($sender,$eventArgs)
            try {
                switch($sender.Tag.action){
                    'copy' {Copy-LiteratureRows @($sender.Tag.rowIds)}
                    'cut' {Cut-LiteratureRows @($sender.Tag.rowIds)}
                    'delete' {if($script:GridSelectionKind -eq 'rows' -and (Get-SelectedRowIds).Count -gt 1){Remove-SelectedLiteratureRows}else{Remove-LiteratureRow ([string]$sender.Tag.rowId)}}
                }
            } catch {Report-NonfatalError '文献操作' $_}
        })
        $menu.Items.Add($item)|Out-Null
    }
    return $menu
}

Add-Type -AssemblyName Microsoft.VisualBasic
if (Test-Path $script:DataFile) {
    try { $script:Data = Convert-JsonValue (Get-Content -Raw -Encoding UTF8 -LiteralPath $script:DataFile | ConvertFrom-Json) }
    catch { throw "无法读取文献库：$($_.Exception.Message)" }
}
if(Test-Path -LiteralPath $script:SidebarStateFile){
    try {
        $savedExpansion=Convert-JsonValue (Get-Content -Raw -Encoding UTF8 -LiteralPath $script:SidebarStateFile | ConvertFrom-Json)
        if($savedExpansion -is [System.Collections.IDictionary]){
            foreach($id in $savedExpansion.Keys){$script:ExpansionState[[string]$id]=[bool]$savedExpansion[$id]}
        }
    }catch{
        try{[IO.File]::AppendAllText($script:LogFile,"$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [读取侧边栏状态] $($_.Exception.ToString())`r`n",[Text.UTF8Encoding]::new($false))}catch{}
    }
}
$script:LastSavedJson=ConvertTo-Json -InputObject $script:Data -Depth 100
$script:window=$window
New-GridColumns
Initialize-GridScrolling $script:LiteratureGrid
$script:GridDragTimer=[System.Windows.Threading.DispatcherTimer]::new()
$script:GridDragTimer.Interval=[TimeSpan]::FromMilliseconds(55)
$script:GridDragTimer.Add_Tick({
    if(-not $script:GridDrag -or [System.Windows.Input.Mouse]::LeftButton -ne [System.Windows.Input.MouseButtonState]::Pressed){Stop-GridDrag;return}
    try {
        $grid=$script:LiteratureGrid
        if(-not $script:GridScrollViewer){$script:GridScrollViewer=Find-VisualDescendant $grid ([System.Windows.Controls.ScrollViewer])}
        if(-not $script:GridScrollViewer){return}
        $point=[System.Windows.Input.Mouse]::GetPosition($grid);$edge=32;$scrolled=$false
        if($point.Y -lt $edge){$script:GridScrollViewer.ScrollToVerticalOffset($script:GridScrollViewer.VerticalOffset-12);$scrolled=$true}
        elseif($point.Y -gt $grid.ActualHeight-$edge){$script:GridScrollViewer.ScrollToVerticalOffset($script:GridScrollViewer.VerticalOffset+12);$scrolled=$true}
        if($point.X -lt $edge){$script:GridScrollViewer.LineLeft();$scrolled=$true}
        elseif($point.X -gt $grid.ActualWidth-$edge){$script:GridScrollViewer.LineRight();$scrolled=$true}
        if($scrolled){$grid.UpdateLayout();Update-GridDragEndpoint $grid}
    }catch{Report-NonfatalError '拖拽自动滚动' $_;Stop-GridDrag}
})
$script:RowReorderTimer=[System.Windows.Threading.DispatcherTimer]::new()
$script:RowReorderTimer.Interval=[TimeSpan]::FromMilliseconds(55)
$script:RowReorderTimer.Add_Tick({
    if(-not $script:RowReorder){$script:RowReorderTimer.Stop();return}
    if([System.Windows.Input.Mouse]::LeftButton -ne [System.Windows.Input.MouseButtonState]::Pressed){
        try{Complete-RowReorder $false}catch{Report-NonfatalError '保存文献顺序' $_}
        return
    }
    try {
        $grid=$script:LiteratureGrid
        if(-not $script:GridScrollViewer){$script:GridScrollViewer=Find-VisualDescendant $grid ([System.Windows.Controls.ScrollViewer])}
        if(-not $script:GridScrollViewer){return}
        $point=[System.Windows.Input.Mouse]::GetPosition($grid);$edge=32
        if($point.Y -lt $edge){$script:GridScrollViewer.ScrollToVerticalOffset($script:GridScrollViewer.VerticalOffset-12)}
        elseif($point.Y -gt $grid.ActualHeight-$edge){$script:GridScrollViewer.ScrollToVerticalOffset($script:GridScrollViewer.VerticalOffset+12)}
        $grid.UpdateLayout()
        Update-RowReorder
    }catch{Report-NonfatalError '文献移动自动滚动' $_;Complete-RowReorder $true}
})
Apply-DisplaySettings
$script:AddHeadingButton.Add_Click({New-Heading $null})
$script:AddCatalogButton.Add_Click({New-Catalog $null})
$script:CollapseAllButton.Add_Click({try{Collapse-AllHeadings}catch{Report-NonfatalError '收起所有标题' $_}})
$script:AddRowButton.Add_Click({
    $node=Find-Node $script:CurrentCatalogId
    if(-not $node){return}
    $previousRows=@($node.rows)
    $previousUndoCount=$script:UndoStack.Count
    $committed=$false
    try{Record-GridUndo '添加文献行';$node.rows+=@(New-Row);$script:CurrentRows=$node.rows;Save-Data;$committed=$true;Refresh-Grid}
    catch{if(-not $committed){$node.rows=$previousRows;$script:CurrentRows=$previousRows;if($script:UndoStack.Count -gt $previousUndoCount){$script:UndoStack.RemoveAt($script:UndoStack.Count-1)}};Report-NonfatalError '添加文献行' $_}
})
$script:ExportButton.Add_Click({try{$node=Find-Node $script:CurrentCatalogId;if($node){Export-Catalog $node}}catch{Report-NonfatalError '导出 Excel' $_}})
$script:RecycleButton.Add_Click({try{Show-Recycle}catch{Report-NonfatalError '打开回收站' $_}})
$script:SettingsButton.Add_Click({try{Show-Settings}catch{Report-NonfatalError '打开设置' $_}})
$script:BackupButton.Add_Click({try{$dialog=[Microsoft.Win32.SaveFileDialog]::new();$dialog.Filter=if($script:UiLanguage -eq 'en-US'){'JSON backup (*.json)|*.json'}else{'JSON 备份 (*.json)|*.json'};$dialog.FileName="$(if($script:UiLanguage -eq 'en-US'){'LitCab_Backup'}else{'文献库备份'})_$(Get-Date -Format yyyyMMdd_HHmm).json";if($dialog.ShowDialog() -eq $true){Copy-Item -LiteralPath $script:DataFile -Destination $dialog.FileName -Force -ErrorAction Stop;[System.Windows.MessageBox]::Show((L '数据备份已保存。'),(L '完成'))|Out-Null}}catch{Report-NonfatalError '备份数据' $_}})
$script:GlobalSearchButton.Add_Click({
    try{if($script:GlobalSearchQuery){Clear-GlobalSearch}else{Invoke-GlobalSearch}}
    catch{Report-NonfatalError '全局搜索' $_}
})
$script:LocalSearchButton.Add_Click({
    try{if($script:LocalSearchQuery){Clear-LocalSearch}else{Invoke-LocalSearch}}
    catch{Report-NonfatalError '当前目录搜索' $_}
})
$script:SearchBox.Add_PreviewKeyDown({param($sender,$eventArgs)
    if($eventArgs.Key -ne [System.Windows.Input.Key]::Return){return}
    try{Invoke-GlobalSearch}catch{Report-NonfatalError '全局搜索' $_}
    $eventArgs.Handled=$true
})
$script:LocalSearchBox.Add_PreviewKeyDown({param($sender,$eventArgs)
    if($eventArgs.Key -ne [System.Windows.Input.Key]::Return){return}
    try{Invoke-LocalSearch}catch{Report-NonfatalError '当前目录搜索' $_}
    $eventArgs.Handled=$true
})
$script:LiteratureGrid.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent,[System.Windows.Controls.ScrollChangedEventHandler]{param($sender,$eventArgs)
    if($script:GlobalSearchQuery -or $script:LocalSearchQuery){Queue-SearchHighlights}
},$true)
$script:SidebarSplitter.Add_PreviewMouseLeftButtonDown({param($sender,$eventArgs)
    if($eventArgs.ClickCount -ne 2){return}
    $script:MainLayout.ColumnDefinitions[0].Width=[System.Windows.GridLength]::new(300,[System.Windows.GridUnitType]::Pixel)
    $eventArgs.Handled=$true
})
$script:NavTree.Add_SizeChanged({Update-SidebarHitAreas})
$script:NavTree.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragStartedEvent,[System.Windows.Controls.Primitives.DragStartedEventHandler]{param($sender,$eventArgs)
    $thumb=$eventArgs.OriginalSource
    if($thumb -isnot [System.Windows.Controls.Primitives.Thumb] -or $thumb.Tag -isnot [System.Collections.IDictionary] -or $thumb.Tag.Role -ne 'SidebarNode'){return}
    $script:SidebarDrag=@{SourceId=[string]$thumb.Tag.Id;Distance=0.0;Moved=$false}
    $eventArgs.Handled=$true
},$true)
$script:NavTree.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragDeltaEvent,[System.Windows.Controls.Primitives.DragDeltaEventHandler]{param($sender,$eventArgs)
    $drag=$script:SidebarDrag
    if(-not $drag){return}
    $drag.Distance+=[Math]::Abs($eventArgs.HorizontalChange)+[Math]::Abs($eventArgs.VerticalChange)
    if($drag.Distance -lt [System.Windows.SystemParameters]::MinimumVerticalDragDistance){return}
    $drag.Moved=$true
    try{Show-HeadingDropMarker (Get-SidebarDropTarget ([System.Windows.Input.Mouse]::GetPosition($sender)) ([string]$drag.SourceId))}
    catch{Clear-HeadingDropMarker;Report-NonfatalError '调整侧边栏顺序' $_}
    $eventArgs.Handled=$true
},$true)
$script:NavTree.AddHandler([System.Windows.Controls.Primitives.Thumb]::DragCompletedEvent,[System.Windows.Controls.Primitives.DragCompletedEventHandler]{param($sender,$eventArgs)
    $drag=$script:SidebarDrag;$script:SidebarDrag=$null
    if(-not $drag){return}
    try{
        if($drag.Moved -and -not $eventArgs.Canceled){
            $target=Get-SidebarDropTarget ([System.Windows.Input.Mouse]::GetPosition($sender)) ([string]$drag.SourceId)
            Clear-HeadingDropMarker
            if($target){Move-SidebarNode ([string]$drag.SourceId) ([string]$target.Item.Tag.id) ([bool]$target.After) ([bool]$target.Into)}
        }elseif(-not $eventArgs.Canceled){
            Clear-HeadingDropMarker
            $node=Find-Node ([string]$drag.SourceId)
            if($node -and $script:TreeById.ContainsKey([string]$node.id)){
                $item=$script:TreeById[[string]$node.id]
                if($node.kind -eq 'heading'){$item.IsExpanded=-not $item.IsExpanded}
                else{if($item.IsSelected){Set-CurrentCatalog $node}else{$item.IsSelected=$true}}
            }
        }else{Clear-HeadingDropMarker}
    }catch{Clear-HeadingDropMarker;Report-NonfatalError '调整侧边栏顺序' $_}
    $eventArgs.Handled=$true
},$true)
$script:window.Add_ContentRendered({Update-SidebarHitAreas})
$script:window.Add_PreviewMouseLeftButtonDown({param($sender,$eventArgs)
    if([System.Windows.Input.Keyboard]::FocusedElement -eq $script:SearchBox -or [System.Windows.Input.Keyboard]::FocusedElement -eq $script:LocalSearchBox){
        $clicked=$eventArgs.OriginalSource;$isInteractive=$false
        while($clicked -and $clicked -ne $script:window){
            if($clicked -is [System.Windows.Controls.TextBox] -or $clicked -is [System.Windows.Controls.Button] -or
               $clicked -is [System.Windows.Controls.ComboBox] -or $clicked -is [System.Windows.Controls.TreeViewItem] -or
               $clicked -is [System.Windows.Controls.DataGridCell] -or $clicked -is [System.Windows.Controls.Primitives.ScrollBar] -or
               $clicked -is [System.Windows.Controls.Primitives.Thumb]){$isInteractive=$true;break}
            $clicked=Get-UiParent $clicked
        }
        if(-not $isInteractive){[System.Windows.Input.Keyboard]::ClearFocus()}
    }
    if(-not $script:LiteratureGrid.SelectedCells.Count){return}
    $element=$eventArgs.OriginalSource
    $insideGrid=$false;$onGridControl=$false
    while($element){
        if($element -is [System.Windows.Controls.DataGridCell] -or
           $element -is [System.Windows.Controls.Primitives.DataGridColumnHeader] -or
           $element -is [System.Windows.Controls.Primitives.ScrollBar] -or
           $element -is [System.Windows.Controls.Primitives.Thumb]){$onGridControl=$true}
        if($element -eq $script:LiteratureGrid){$insideGrid=$true;break}
        $element=Get-UiParent $element
    }
    if($insideGrid -and $onGridControl){return}
    $script:LiteratureGrid.SelectedCells.Clear()
    $script:GridSelectionKind=$null
    $script:GridAnchor=$null
})
$script:window.Add_PreviewKeyDown({param($sender,$eventArgs)
    $modifiers=[System.Windows.Input.Keyboard]::Modifiers
    $controlOnly=($modifiers -eq [System.Windows.Input.ModifierKeys]::Control)
    $noModifiers=($modifiers -eq [System.Windows.Input.ModifierKeys]::None)
    $key=[string]$eventArgs.Key
    if(-not (($controlOnly -and $key -in @('C','X','V','Z','A')) -or ($noModifiers -and $key -in @('Delete','Back')))){return}
    $focused=[System.Windows.Input.Keyboard]::FocusedElement
    if($focused -is [System.Windows.Controls.TextBox] -or $focused -is [System.Windows.Controls.ComboBox]){return}
    if($controlOnly -and $key -eq 'Z'){
        try{Undo-GridAction}catch{Report-NonfatalError '撤销表格操作' $_}
        $eventArgs.Handled=$true
        return
    }
    $insideGrid=$false;$element=$focused
    while($element){if($element -eq $script:LiteratureGrid){$insideGrid=$true;break};$element=Get-UiParent $element}
    if(-not $insideGrid -and -not ($controlOnly -and $key -eq 'V' -and $script:CurrentCatalogId -and $script:CopiedLiterature)){return}
    try{
        if($controlOnly -and $key -eq 'A'){
            if($script:LiteratureGrid.Items.Count){Select-GridRange $script:LiteratureGrid 0 ($script:LiteratureGrid.Items.Count-1) 0 ($script:LiteratureGrid.Columns.Count-1) $false}
        } elseif($controlOnly -and $key -in @('C','X')){
            $ids=if($script:GridSelectionKind -eq 'rows'){Get-SelectedWholeRowIds}else{@()}
            if($ids.Count){
                if($key -eq 'C'){Copy-LiteratureRows $ids}else{Cut-LiteratureRows $ids}
            } elseif($script:LiteratureGrid.SelectedCells.Count){
                if($key -eq 'C'){[void](Copy-SelectedGridCells)}
                elseif(Copy-SelectedGridCells){Clear-SelectedGridCells}
            }
        } elseif($controlOnly -and $key -eq 'V'){
            $rowPaste=Should-PasteCopiedLiterature
            if($rowPaste){Paste-LiteratureRow}else{Handle-Paste}
        } elseif($script:GridSelectionKind -eq 'rows'){Remove-SelectedLiteratureRows}
        else{Clear-SelectedGridCells}
    }catch{Report-NonfatalError '表格快捷键' $_}
    $eventArgs.Handled=$true
})
$script:LiteratureGrid.Add_BeginningEdit({param($sender,$eventArgs) if(-not $script:AllowGridEdit){$eventArgs.Cancel=$true}else{$script:PendingCellEditSnapshot=$script:LastSavedJson}})
$script:LiteratureGrid.Add_SelectedCellsChanged({param($sender,$eventArgs)
    if(-not $script:ChangingGridSelection){$script:GridSelectionKind='cells'}
    if($script:RemovingActionSelection){return}
    $hasActionCell=$false
    foreach($cell in $eventArgs.AddedCells){if([string]$cell.Column.Header -eq '上传和查看'){$hasActionCell=$true;break}}
    if(-not $hasActionCell){return}
    $script:RemovingActionSelection=$true
    [void]$sender.Dispatcher.BeginInvoke([Action]{
        try{foreach($cell in @($script:LiteratureGrid.SelectedCells)){if([string]$cell.Column.Header -eq '上传和查看'){[void]$script:LiteratureGrid.SelectedCells.Remove($cell)}}}
        finally{$script:RemovingActionSelection=$false}
    })
})
$script:LiteratureGrid.Add_PreviewMouseLeftButtonDown({param($sender,$eventArgs)
    try {
        $element=$eventArgs.OriginalSource
        $hit=$element
        while($hit -and $hit -ne $sender){
            if($hit -is [System.Windows.Controls.Primitives.Thumb] -and $hit.Tag -eq 'RowReorderThumb'){
                $script:PendingRowReorderSelection=if($script:GridSelectionKind -eq 'rows'){Get-SelectedWholeRowIds}else{@()}
                return
            }
            $hit=Get-UiParent $hit
        }
        while($element -and $element -isnot [System.Windows.Controls.DataGridCell] -and $element -isnot [System.Windows.Controls.Button]){$element=Get-UiParent $element}
        if($element -isnot [System.Windows.Controls.DataGridCell] -or $element.IsEditing){return}
        if([string]$element.Column.Header -eq '上传和查看'){$eventArgs.Handled=$true;return}
        if($eventArgs.ClickCount -eq 1){
            if(Start-GridDrag $sender $element){$eventArgs.Handled=$true}
            return
        }
        if($eventArgs.ClickCount -ne 2 -or $element.Column.IsReadOnly){return}
        $row=[System.Windows.Controls.ItemsControl]::ContainerFromElement($sender,$element)
        if($row -isnot [System.Windows.Controls.DataGridRow]){return}
        $sender.SelectedCells.Clear()
        $sender.SelectedCells.Add([System.Windows.Controls.DataGridCellInfo]::new($row.Item,$element.Column))
        $script:GridSelectionKind='cells'
        $script:GridAnchor=@{rowId=[string]$row.Item.id;column=[int]$element.Column.DisplayIndex;wholeRows=$false}
        $sender.CurrentCell=[System.Windows.Controls.DataGridCellInfo]::new($row.Item,$element.Column)
        [void]$element.Focus()
        $script:AllowGridEdit=$true
        try {$sender.BeginEdit()|Out-Null} finally {$script:AllowGridEdit=$false}
        if([string]$element.Column.Header -eq '类型'){
            $element.UpdateLayout()
            $combo=Find-VisualDescendant $element ([System.Windows.Controls.ComboBox])
            if($combo){[void]$combo.Focus();$combo.IsDropDownOpen=$true}
            else{
                $script:PendingTypeDropdownCell=$element
                [void]$sender.Dispatcher.BeginInvoke([Action]{
                    $editingCell=$script:PendingTypeDropdownCell
                    if($editingCell){$dropdown=Find-VisualDescendant $editingCell ([System.Windows.Controls.ComboBox]);if($dropdown){[void]$dropdown.Focus();$dropdown.IsDropDownOpen=$true}}
                    $script:PendingTypeDropdownCell=$null
                })
            }
        }
        $eventArgs.Handled=$true
    } catch {Report-NonfatalError '编辑单元格' $_}
})
$script:LiteratureGrid.Add_PreviewMouseMove({param($sender,$eventArgs)
    if(-not $script:GridDrag -or $eventArgs.LeftButton -ne [System.Windows.Input.MouseButtonState]::Pressed){return}
    try {
        Update-GridDragEndpoint $sender
        $eventArgs.Handled=$true
    } catch {Report-NonfatalError '拖拽选择' $_;Stop-GridDrag}
})
$script:LiteratureGrid.Add_PreviewMouseLeftButtonUp({param($sender,$eventArgs)
    if($script:GridDrag){Stop-GridDrag;$eventArgs.Handled=$true}
})
$script:LiteratureGrid.Add_PreviewMouseRightButtonDown({param($sender,$eventArgs)
    try {
        $element=$eventArgs.OriginalSource
        while($element -and $element -isnot [System.Windows.Controls.DataGridCell] -and $element -isnot [System.Windows.Controls.DataGridRow]){$element=Get-UiParent $element}
        $cell=if($element -is [System.Windows.Controls.DataGridCell]){$element}else{$null}
        $row=if($cell){[System.Windows.Controls.ItemsControl]::ContainerFromElement($sender,$cell)}else{$element}
        if($row -isnot [System.Windows.Controls.DataGridRow]){return}
        if(-not $cell){$row.ContextMenu=$null;return}
        if([string]$cell.Column.Header -eq '上传和查看'){
            $row.ContextMenu=New-AttachmentCellMenu $row.Item
            $script:PendingGridContextMenu=$row.ContextMenu
            $script:PendingGridContextTarget=$cell
            $eventArgs.Handled=$true
            return
        }
        $insideSelection=$false
        foreach($selectedCell in $sender.SelectedCells){if($selectedCell.Item -eq $row.Item -and $selectedCell.Column -eq $cell.Column){$insideSelection=$true;break}}
        if(-not $insideSelection){
            $rowIndex=$sender.Items.IndexOf($row.Item)
            [void]$cell.Focus()
            Select-GridRange $sender $rowIndex $rowIndex ([int]$cell.Column.DisplayIndex) ([int]$cell.Column.DisplayIndex) $false
        }
        if($script:GridSelectionKind -eq 'rows' -and $insideSelection){$row.ContextMenu=New-GridRowMenu ([string]$row.Item.id)}
        else{$row.ContextMenu=New-GridCellMenu}
        $script:PendingGridContextMenu=$row.ContextMenu
        $script:PendingGridContextTarget=$cell
        $eventArgs.Handled=$true
    } catch {Report-NonfatalError '右键选择单元格' $_}
})
$script:LiteratureGrid.Add_PreviewMouseRightButtonUp({param($sender,$eventArgs)
    if(-not $script:PendingGridContextMenu){return}
    $menu=$script:PendingGridContextMenu;$target=$script:PendingGridContextTarget
    $script:PendingGridContextMenu=$null;$script:PendingGridContextTarget=$null
    $menu.PlacementTarget=$target;$menu.IsOpen=$true
    $eventArgs.Handled=$true
})
$script:LiteratureGrid.Add_CellEditEnding({param($sender,$eventArgs) try{Commit-GridEdit $eventArgs;Queue-SearchHighlights}catch{Report-NonfatalError '保存单元格' $_}})
$script:LiteratureGrid.Add_Sorting({try{if($_.Column.Header -eq '年份'){$_.Handled=$true;Invoke-YearSortCycle $_.Column}}catch{Report-NonfatalError '排序文献' $_}})
$script:AttachmentSyncTimer=[System.Windows.Threading.DispatcherTimer]::new()
$script:AttachmentSyncTimer.Interval=[TimeSpan]::FromSeconds(3)
$script:AttachmentSyncTimer.Add_Tick({
    try {
        Sync-CurrentAttachments
        Refresh-AllAttachmentManagers
        $script:AttachmentSyncErrorLogged=$false
    } catch {
        if(-not $script:AttachmentSyncErrorLogged){
            $script:AttachmentSyncErrorLogged=$true
            try{[IO.File]::AppendAllText($script:LogFile,"$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [同步附件] $($_.Exception.ToString())`r`n",[Text.UTF8Encoding]::new($false))}catch{}
            $script:StatusText.Text='附件同步遇到问题，详情见 runtime.log。'
        }
    }
})
$script:AttachmentSyncTimer.Start()
$script:window.Add_Activated({
    try{Sync-CurrentAttachments;Refresh-AllAttachmentManagers}
    catch{
        if(-not $script:AttachmentSyncErrorLogged){
            $script:AttachmentSyncErrorLogged=$true
            try{[IO.File]::AppendAllText($script:LogFile,"$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [同步附件] $($_.Exception.ToString())`r`n",[Text.UTF8Encoding]::new($false))}catch{}
            $script:StatusText.Text='附件同步遇到问题，详情见 runtime.log。'
        }
    }
})
$script:window.Add_Closing({param($sender,$eventArgs)
    if(-not $script:ExitRequested){$eventArgs.Cancel=$true;Hide-MainWindowToTray}
})
Refresh-Tree
try{
    Initialize-TrayLifecycle
    $script:Application.Run($script:window)|Out-Null
}
finally{
    Stop-GridWheelScroll
    Dispose-TrayLifecycle
    $script:AttachmentSyncTimer.Stop()
    $script:RestoreEvent.Dispose()
    $script:InstanceMutex.ReleaseMutex()
    $script:InstanceMutex.Dispose()
}
