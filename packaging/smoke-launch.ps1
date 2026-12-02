$ErrorActionPreference='Stop'
$base=[IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\')+'\'
$root=Join-Path $PSScriptRoot ('startup-sandbox-'+[guid]::NewGuid().ToString('N'))
$root=[IO.Path]::GetFullPath($root)
if(-not $root.StartsWith($base,[StringComparison]::OrdinalIgnoreCase)){throw 'Unsafe test directory'}
Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class LiteratureWindowProbe {
  public delegate bool Callback(IntPtr handle, IntPtr data);
  [DllImport("user32.dll")] private static extern bool EnumWindows(Callback callback, IntPtr data);
  [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr handle, out uint processId);
  [DllImport("user32.dll")] private static extern int GetWindowText(IntPtr handle, StringBuilder text, int maximum);
  [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr handle);
  [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr handle, uint message, IntPtr wparam, IntPtr lparam);
  public static IntPtr Find(uint processId, string title) {
    IntPtr result=IntPtr.Zero;
    EnumWindows(delegate(IntPtr window, IntPtr data) {
      uint owner; GetWindowThreadProcessId(window,out owner);
      if(owner==processId && IsWindowVisible(window)) {
        var text=new StringBuilder(256); GetWindowText(window,text,text.Capacity);
        if(text.ToString().Contains(title)) { result=window; return false; }
      }
      return true;
    },IntPtr.Zero);
    return result;
  }
  public static void Close(IntPtr window) { PostMessage(window,0x0010,IntPtr.Zero,IntPtr.Zero); }
}
"@
$launcher=$null;$child=$null
try{
  New-Item -ItemType Directory -Path $root -Force|Out-Null
  $program=Join-Path $root 'program';$data=Join-Path $root 'data'
  New-Item -ItemType Directory -Path $program,$data -Force|Out-Null
  $installerSource=Join-Path $PSScriptRoot 'Installer.cs'
  $versionMatch=[regex]::Match([IO.File]::ReadAllText($installerSource),'private const string Version = "([0-9]+(?:\.[0-9]+){2,3})";')
  if(-not $versionMatch.Success){throw 'Installer version was not found.'}
  $setup=Join-Path (Join-Path $PSScriptRoot '..\dist') ("LitCab-setup-{0}.exe" -f $versionMatch.Groups[1].Value)
  & $setup --extract $program
  Start-Sleep -Milliseconds 350
  $before=@(Get-Process powershell -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
  $info=[Diagnostics.ProcessStartInfo]::new();$info.FileName=Join-Path $program 'LitCab.exe';$info.WorkingDirectory=$program;$info.UseShellExecute=$false;$info.EnvironmentVariables['LOCALAPPDATA']=$data
  $launcher=[Diagnostics.Process]::Start($info)
  $window=[IntPtr]::Zero
  for($attempt=0;$attempt -lt 20 -and $window -eq [IntPtr]::Zero;$attempt++){
    Start-Sleep -Seconds 1
    if($null -eq $child){
      $owned=Get-CimInstance Win32_Process -Filter ('ParentProcessId='+$launcher.Id)|Where-Object{$_.Name -eq 'powershell.exe'}|Select-Object -First 1
      if($owned){$child=Get-Process -Id $owned.ProcessId -ErrorAction SilentlyContinue}
    }
    if($child){$window=[LiteratureWindowProbe]::Find([uint32]$child.Id,'LitCab')}
    if($launcher.HasExited){break}
  }
  "StartupWindowFound=$($window -ne [IntPtr]::Zero)"
  "LauncherExited=$($launcher.HasExited)"
  "IsolatedLibraryExists=$(Test-Path -LiteralPath (Join-Path $data 'LiteratureDesk\library.json'))"
  if($window -eq [IntPtr]::Zero){throw 'The app window did not appear'}
  [LiteratureWindowProbe]::Close($window)
  if($child.WaitForExit(1000)){throw 'X exited instead of hiding to tray'}
  if([LiteratureWindowProbe]::Find([uint32]$child.Id,'LitCab') -ne [IntPtr]::Zero){throw 'X did not hide the main window'}
  $restore=[Threading.EventWaitHandle]::OpenExisting('Local\LitCabRestore')
  try{[void]$restore.Set()}finally{$restore.Dispose()}
  $restored=[IntPtr]::Zero
  for($attempt=0;$attempt -lt 10 -and $restored -eq [IntPtr]::Zero;$attempt++){
    Start-Sleep -Milliseconds 250
    $restored=[LiteratureWindowProbe]::Find([uint32]$child.Id,'LitCab')
  }
  if($restored -eq [IntPtr]::Zero){throw 'Packaged app did not restore from tray'}
  'PASS: packaged LitCab launcher starts, X keeps the application resident, and restore signal opens the window.'
}finally{
  if($child){$child.Refresh();if(-not $child.HasExited){Stop-Process -Id $child.Id -Force -ErrorAction SilentlyContinue}}
  if($launcher){$launcher.Refresh();if(-not $launcher.HasExited){Stop-Process -Id $launcher.Id -Force -ErrorAction SilentlyContinue}}
  Start-Sleep -Milliseconds 500
  if(Test-Path -LiteralPath $root){$target=[IO.Path]::GetFullPath($root);if(-not $target.StartsWith($base,[StringComparison]::OrdinalIgnoreCase)){throw 'Unsafe cleanup path'};Remove-Item -LiteralPath $target -Recurse -Force}
}
