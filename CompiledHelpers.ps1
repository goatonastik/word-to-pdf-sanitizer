# Same-user code cache, never a document cache. Hashes detect damage, not hostile
# changes by a user who can also replace the application's source files.
function Get-WordHelperHash([byte[]]$Bytes) {
 $sha=[Security.Cryptography.SHA256]::Create()
 try {return ([BitConverter]::ToString($sha.ComputeHash($Bytes))).Replace('-','').ToLowerInvariant()} finally {$sha.Dispose()}
}
function Add-WordCachedType([string]$Name,[string]$Definition) {
 if($Name -as [type]){return}
 $key=Get-WordHelperHash ([Text.Encoding]::UTF8.GetBytes($Definition+[Environment]::Version.ToString()+[Environment]::Is64BitProcess))
 $cache=Join-Path ([IO.Path]::GetTempPath()) 'WordPdfSanitizer-compiled-helpers'
 $assembly=Join-Path $cache ($key+'.dll');$manifest=$assembly+'.sha256'
 $compiled=$null;$manifestTemp=$null;$mutex=$null;$locked=$false
 try {
  [IO.Directory]::CreateDirectory($cache)|Out-Null
  $mutex=New-Object Threading.Mutex($false,('Local\WordPdfHelper-'+$key))
  try {$locked=$mutex.WaitOne(30000)} catch [Threading.AbandonedMutexException] {$locked=$true}
  if(!$locked){throw 'Helper cache lock timed out'}
  if([IO.File]::Exists($assembly) -and [IO.File]::Exists($manifest)) {
   $bytes=[IO.File]::ReadAllBytes($assembly)
   if((Get-WordHelperHash $bytes) -eq [IO.File]::ReadAllText($manifest).Trim()) {
    try {[void][Reflection.Assembly]::Load($bytes)} catch {}
    if($Name -as [type]){return}
   }
  }
  $compiled=Join-Path $cache ($key+'.'+[Guid]::NewGuid().ToString('N')+'.dll')
  # CodeDom emits without loading. Add-Type -OutputAssembly also loads the DLL
  # and locks its GUID filename on Windows, preventing cache publication/cleanup.
  $provider=New-Object Microsoft.CSharp.CSharpCodeProvider
  try {
   $parameters=New-Object CodeDom.Compiler.CompilerParameters
   $parameters.GenerateInMemory=$false;$parameters.GenerateExecutable=$false;$parameters.OutputAssembly=$compiled
   [void]$parameters.ReferencedAssemblies.Add('System.dll')
   $result=$provider.CompileAssemblyFromSource($parameters,[string[]]@($Definition))
   if($result.Errors.HasErrors){throw ('Helper compilation failed: '+($result.Errors|Out-String))}
  } finally {$provider.Dispose()}
  $bytes=[IO.File]::ReadAllBytes($compiled);[void][Reflection.Assembly]::Load($bytes)
  if(-not ($Name -as [type])){throw 'Expected helper type was not compiled'}
  if([IO.File]::Exists($assembly)){[IO.File]::Replace($compiled,$assembly,$null)}else{[IO.File]::Move($compiled,$assembly)}
  $compiled=$null
  $manifestTemp=$manifest+'.'+[Guid]::NewGuid().ToString('N')+'.tmp'
  [IO.File]::WriteAllText($manifestTemp,(Get-WordHelperHash $bytes))
  if([IO.File]::Exists($manifest)){[IO.File]::Replace($manifestTemp,$manifest,$null)}else{[IO.File]::Move($manifestTemp,$manifest)}
  $manifestTemp=$null
 } catch {
  if(-not ($Name -as [type])){Add-Type -TypeDefinition $Definition -ErrorAction Stop}
 } finally {
  foreach($temporary in @($compiled,$manifestTemp)){if($temporary -and [IO.File]::Exists($temporary)){try {[IO.File]::Delete($temporary)} catch {}}}
  if($locked){$mutex.ReleaseMutex()};if($mutex){$mutex.Dispose()}
 }
 if(-not ($Name -as [type])){throw ('Compiled Word helper is unavailable: '+$Name)}
}
