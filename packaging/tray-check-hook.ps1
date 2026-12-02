function Show-ExitBlockedMessage($manager){$script:TestBlockedPrompt=$true}
$script:TestPassed=$false;$script:TestStage=0;$script:TestAttempts=0
$script:window.Left=-30000;$script:window.Top=-30000;$script:window.ShowActivated=$false
$script:TrayIcon.Text='LitCab lifecycle check'
$script:TestTimer=[System.Windows.Threading.DispatcherTimer]::new()
$script:TestTimer.Interval=[TimeSpan]::FromMilliseconds(300)
$script:TestTimer.Add_Tick({
 try{
  switch($script:TestStage){
   0 {
    if($script:window.Title -cne 'LitCab' -or -not $script:window.IsVisible -or -not $script:TrayIcon.Visible){throw 'App or tray branding failed.'}
    $script:window.Close();$script:TestStage=1
   }
   1 {
    if($script:window.IsVisible -or $script:ExitRequested -or $script:window.ShowInTaskbar){throw 'X did not hide the resident application.'}
    $script:TrayOpenItem.PerformClick()
    if(-not $script:window.IsVisible){throw 'Tray Open failed.'}
    $row=New-Row
    $script:Data.nodes+=@(@{id='tray-fixture';kind='catalog';name='Fixture';parentId=$null;rows=@($row)})
    Show-AttachmentManager $row
    $script:TestManager=$script:AttachmentManagerStates[0].window
    $script:TestManager.Left=-30000;$script:TestManager.Top=-30000
    $script:TestManager.Show();$script:window.Close();$script:TestStage=2
   }
   2 {
    if($script:window.IsVisible -or $script:TestManager.IsVisible -or -not $script:AttachmentManagerStates.Count){throw 'Manager did not survive hide-to-tray.'}
    $script:TrayOpenItem.PerformClick()
    if(-not $script:TestManager.IsVisible){throw 'Manager restore failed.'}
    if(Request-AppExit){throw 'Exit was not blocked by open manager.'}
    if(-not $script:TestBlockedPrompt -or $script:ExitRequested){throw 'Exit block lost the session.'}
    $script:TestManager.Close();$script:window.Close()
    $info=[Diagnostics.ProcessStartInfo]::new();$info.FileName=Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $info.Arguments='-NoProfile -STA -ExecutionPolicy Bypass -File "'+$PSCommandPath+'"';$info.UseShellExecute=$false;$info.CreateNoWindow=$true
    $script:TestSecondProcess=[Diagnostics.Process]::Start($info);$script:TestStage=3
   }
   3 {
    $script:TestAttempts++
    if(-not $script:window.IsVisible -or -not $script:TestSecondProcess.HasExited){if($script:TestAttempts -gt 30){throw 'Second launch did not restore the hidden window.'};return}
    if($script:TestSecondProcess.ExitCode -ne 0){throw 'Second launch failed.'}
    foreach($i in 1..3){$script:window.Close();$script:TrayOpenItem.PerformClick()}
    $script:UiLanguage='en-US';Apply-AppLanguage
    if($script:window.Title -cne 'LitCab' -or $script:TrayOpenItem.Text -cne 'Open LitCab' -or $script:TrayExitItem.Text -cne 'Exit'){throw 'English branding/menu failed.'}
    $script:UiLanguage='zh-CN';Apply-AppLanguage
    if($script:window.Title -cne 'LitCab' -or $script:TrayExitItem.Text -cne '退出'){throw 'Chinese branding/menu failed.'}
    $script:TestTimer.Stop();$script:TestPassed=$true;$script:TrayExitItem.PerformClick()
   }
  }
 }catch{
  [Console]::Error.WriteLine($_.ToString()+[Environment]::NewLine+$_.ScriptStackTrace)
  $script:TestPassed=$false;$script:TestTimer.Stop();$script:ExitRequested=$true
  if($script:TestManager){$script:TestManager.Close()};$script:Application.Shutdown(1)
 }
})
$script:TestTimer.Start()
