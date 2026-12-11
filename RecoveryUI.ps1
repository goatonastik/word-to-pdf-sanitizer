function New-ConversionDetails {
 [xml]$xml=@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="Conversion details" Width="900" Height="520" MinWidth="720" MinHeight="430" WindowStartupLocation="CenterOwner">
 <Grid Margin="18">
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <TextBlock Name="Heading" TextWrapping="Wrap" FontWeight="SemiBold" Margin="0,0,0,8"/>
  <TextBox Grid.Row="1" Name="Diagnostics" IsReadOnly="True" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" FontFamily="Consolas" Padding="8"/>
  <StackPanel Grid.Row="2" Name="RecoveryActions" Margin="0,12,0,0">
   <TextBlock TextWrapping="Wrap" Text="Retry uses the normal conversion and archive workflow. Force Convert rebuilds from Word's appearance reference. Rasterize makes an image-only PDF without selectable text. Saving a recovery PDF requires a pixel match and keeps the Word original."/>
   <WrapPanel Margin="0,8,0,2">
    <Button Name="RetryNormal" Content="Retry normal conversion" Padding="10,5" Margin="0,0,8,4"/>
    <Button Name="Force" Content="Force Convert" Padding="10,5" Margin="0,0,8,4"/>
    <Button Name="Raster" Content="Rasterize" Padding="10,5" Margin="0,0,12,4"/>
    <TextBlock Text="Recovery DPI" VerticalAlignment="Center" Margin="0,0,8,4"/>
    <ComboBox Name="Dpi" SelectedIndex="1" Width="78" Margin="0,0,0,4"><ComboBoxItem Content="144"/><ComboBoxItem Content="300"/><ComboBoxItem Content="600"/></ComboBox>
   </WrapPanel>
  </StackPanel>
  <TextBlock Grid.Row="3" Name="Status" TextWrapping="Wrap" Margin="0,8,0,8"/>
  <DockPanel Grid.Row="4">
   <Button Name="Close" Content="Close" DockPanel.Dock="Right" Padding="20,5" IsCancel="True"/>
   <WrapPanel Name="CandidateActions">
    <Button Name="OpenCandidate" Content="Open candidate" Padding="10,5" Margin="0,0,8,0" IsEnabled="False"/>
    <Button Name="CheckCandidate" Content="Check Forced Convert" Padding="10,5" Margin="0,0,8,0" IsEnabled="False"/>
    <Button Name="SaveCandidate" Content="Save verified PDF..." Padding="10,5" IsEnabled="False"/>
   </WrapPanel>
  </DockPanel>
 </Grid>
</Window>
'@
 [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader $xml))
}

function Show-ConversionDetails($owner,$row) {
 $dialog=New-ConversionDetails
 $dialog.Owner=$owner
 $dialog.FindName('Heading').Text=[IO.Path]::GetFileName($row.document)
 $dialog.FindName('Diagnostics').Text=[string]$row.detailText
 $status=$dialog.FindName('Status')
 $open=$dialog.FindName('OpenCandidate')
 $check=$dialog.FindName('CheckCandidate')
 $save=$dialog.FindName('SaveCandidate')
 $state=@{Candidate='';Retried=$false}
 $work=Join-Path ([IO.Path]::GetTempPath()) ('wordpdf-recovery-'+[guid]::NewGuid().ToString('N'))
 if(!$row.canRecover) {
  $dialog.FindName('RecoveryActions').Visibility='Collapsed'
  $dialog.FindName('CandidateActions').Visibility='Collapsed'
 }
 $params=@('recovery','--document',$row.document,'--root',$controls.Root.Text.Trim().Trim('"'),
           '--originals',$controls.Archive.Text.Trim().Trim('"'),'--settings',$settingsPath,'--workspace',$work)
 $run={
  param($method,$extra)
  if($method -in 'retry','force','raster') {
   if(!$controls.Root.Text.Trim() -or !$controls.Archive.Text.Trim()) {
    $status.Text='Select the original Starting and Originals folders in the main window.'
    return
   }
   if(!(Confirm-ExistingWord $dialog)){return}
  }
  $dialog.IsEnabled=$false
  $status.Text='Working on this document...'
  [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{},[Windows.Threading.DispatcherPriority]::Render)
  try {
   if($method -in 'retry','force','raster') { Save-Preferences }
   if($method -in 'force','raster') {
    $state.Candidate='';$open.IsEnabled=$false;$check.IsEnabled=$false;$save.IsEnabled=$false
   }
   $answer=Invoke-ReviewManager ($params+@('--method',$method)+$extra) | ConvertFrom-Json
   $status.Text=$answer.message
   if($answer.candidate) {
    $state.Candidate=[string]$answer.candidate
    $open.IsEnabled=$true;$check.IsEnabled=$true;$save.IsEnabled=$true
   }
   if($method -eq 'retry') {
    $state.Retried=$true
    [Windows.MessageBox]::Show($dialog,$answer.message,'Retry conversion') | Out-Null
    $dialog.Close()
   }
  } catch {
   $status.Text='Recovery action failed. See the latest details above.'
   $diagnostics=$dialog.FindName('Diagnostics')
   $diagnostics.AppendText("`n`n"+$_.Exception.Message)
   $diagnostics.ScrollToEnd()
  } finally { $dialog.IsEnabled=$true }
 }
 $dialog.FindName('RetryNormal').Add_Click({ & $run retry @() })
 $dialog.FindName('Force').Add_Click({ & $run force @('--dpi',[string]$dialog.FindName('Dpi').SelectedItem.Content) })
 $dialog.FindName('Raster').Add_Click({ & $run raster @('--dpi',[string]$dialog.FindName('Dpi').SelectedItem.Content) })
 $check.Add_Click({ & $run check @() })
 $open.Add_Click({
  try { [void][Diagnostics.Process]::Start((New-ReviewOpenInfo $state.Candidate)) }
  catch { $status.Text=$_.Exception.Message }
 })
 $save.Add_Click({
  $picker=New-Object Microsoft.Win32.SaveFileDialog
  $picker.Filter='PDF files (*.pdf)|*.pdf';$picker.DefaultExt='.pdf';$picker.OverwritePrompt=$false
  $picker.FileName=([IO.Path]::GetFileNameWithoutExtension($row.document)+' - recovered.pdf')
  if($picker.ShowDialog($dialog)) { & $run save @('--output',$picker.FileName) }
 })
 $dialog.FindName('Close').Add_Click({$dialog.Close()})
 try {
  if($row.canRecover) { [void][IO.Directory]::CreateDirectory($work) }
  [void]$dialog.ShowDialog()
 } finally {
  foreach($name in 'candidate.json','candidate.tmp','Candidate.pdf','Word reference.pdf','retry-progress.json','retry-progress.json.tmp') {
   try { [IO.File]::Delete((Join-Path $work $name)) } catch {}
  }
  try { [IO.Directory]::Delete($work) } catch {}
 }
 return $state.Retried
}
