# Stage in a background process while the window stays responsive.
$script:updateChild=$null
$script:updateHandoff=$false
$updateTimer=New-Object Windows.Threading.DispatcherTimer
$updateTimer.Interval=[TimeSpan]::FromMilliseconds(250)

function Finish-UpdateCheck([string]$message) {
 $updateTimer.Stop()
 if ($script:updateChild) {
  if (!$script:updateChild.HasExited) { $script:updateChild.Kill(); $script:updateChild.WaitForExit() }
  $script:updateChild.Dispose()
 }
 $script:updateChild=$null
 if ($script:updateWork) {
  $work=[IO.Path]::GetFullPath($script:updateWork)
  $temp=[IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\')
  if ([IO.Path]::GetDirectoryName($work) -eq $temp -and [IO.Path]::GetFileName($work) -match '^wordpdf-update-[a-f0-9]{32}$') {
   try { [IO.Directory]::Delete($work,$true) } catch {}
  }
  $script:updateWork=$null
 }
 $window.IsEnabled=$true
 $controls.Status.Text=$message
}

$controls.UpdateApp.Add_Click({
 if ($script:running -or $script:updateChild) {
  [Windows.MessageBox]::Show('Wait for the current operation to finish before updating.','Update') | Out-Null
  return
 }
 try {
  $python=Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe'
  $script:updateWork=Join-Path ([IO.Path]::GetTempPath()) ('wordpdf-update-'+[guid]::NewGuid().ToString('N'))
  [void][IO.Directory]::CreateDirectory($script:updateWork)
  $info=New-Object Diagnostics.ProcessStartInfo
  $info.FileName=$python
  $info.Arguments='-I -B "'+(Join-Path $PSScriptRoot 'updater.py')+'" --root "'+$PSScriptRoot+'" --work "'+$script:updateWork+'" --parent '+$PID
  $info.UseShellExecute=$false
  $info.CreateNoWindow=$true
  $script:updateChild=[Diagnostics.Process]::Start($info)
  $window.IsEnabled=$false
  $controls.Status.Text='Checking GitHub and OneDrive for an update...'
  $script:updateDeadline=[DateTime]::UtcNow.AddMinutes(2)
  $updateTimer.Start()
 } catch {
  Finish-UpdateCheck 'Could not start the update check.'
  [Windows.MessageBox]::Show($_.Exception.Message,'Update') | Out-Null
 }
})

$updateTimer.Add_Tick({
 try {
  $statusPath=Join-Path $script:updateWork 'status.json'
  if (![IO.File]::Exists($statusPath)) {
   if ($script:updateChild.HasExited -or [DateTime]::UtcNow -gt $script:updateDeadline) { throw 'The update check stopped or timed out.' }
   return
  }
  $result=[IO.File]::ReadAllText($statusPath) | ConvertFrom-Json
  switch ($result.state) {
   'ready' {
    if ($script:updateChild.HasExited) { throw 'The update helper closed before installation.' }
    Save-Preferences
    [IO.File]::WriteAllText((Join-Path $script:updateWork 'install'),'')
    $updateTimer.Stop()
    $script:updateHandoff=$true
    $window.Close()
   }
   'current' {
    Finish-UpdateCheck 'You are up to date'
    [Windows.MessageBox]::Show($window,'You are up to date','Update',[Windows.MessageBoxButton]::OK,[Windows.MessageBoxImage]::Information) | Out-Null
   }
   'error' { throw [string]$result.message }
   default { throw 'The update helper returned an unknown status.' }
  }
 } catch {
  $script:updateHandoff=$false
  Finish-UpdateCheck 'Update could not be completed.'
  [Windows.MessageBox]::Show($_.Exception.Message,'Update') | Out-Null
 }
})
