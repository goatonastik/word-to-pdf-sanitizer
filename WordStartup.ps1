if(-not ('WordPdfNativeAttach' -as [type])) {
 $definition=@'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Reflection;
using System.Collections.Generic;
public static class WordPdfNativeAttach {
 delegate bool EnumProc(IntPtr hwnd,IntPtr param);
 [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc proc,IntPtr param);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent,EnumProc proc,IntPtr param);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr hwnd,StringBuilder text,int max);
 [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd,uint id,ref Guid iid,[MarshalAs(UnmanagedType.IDispatch)] out object result);
 public static object ForProcess(int wanted) {
  object result=null;
  EnumWindows(delegate(IntPtr parent,IntPtr unused) {
   uint pid;GetWindowThreadProcessId(parent,out pid);if(pid!=wanted)return true;
   EnumChildWindows(parent,delegate(IntPtr child,IntPtr ignored) {
    var name=new StringBuilder(256);GetClassName(child,name,256);
    if(name.ToString()!="_WwG")return true;
    Guid iid=new Guid("00020400-0000-0000-C000-000000000046");object window;
    if(AccessibleObjectFromWindow(child,0xfffffff0,ref iid,out window)==0 && window!=null) {
     try {result=window.GetType().InvokeMember("Application",BindingFlags.GetProperty,null,window,null);} finally {Marshal.ReleaseComObject(window);}
    }
    return result==null;
   },IntPtr.Zero);
   return result==null;
  },IntPtr.Zero);
  return result;
 }
 [StructLayout(LayoutKind.Sequential)] struct Throttle {public uint Version,ControlMask,StateMask;}
 [DllImport("kernel32.dll",SetLastError=true)] static extern bool SetProcessInformation(IntPtr process,int kind,ref Throttle state,uint length);
 public static bool DisableEco(IntPtr process) {var state=new Throttle{Version=1,ControlMask=1,StateMask=0};return SetProcessInformation(process,4,ref state,12);}
 [DllImport("kernel32.dll",SetLastError=true)] static extern bool GetSystemCpuSetInformation(IntPtr data,uint length,out uint needed,IntPtr process,uint flags);
 [DllImport("kernel32.dll",SetLastError=true)] static extern bool SetProcessDefaultCpuSets(IntPtr process,uint[] ids,uint count);
 public static int PreferPerformanceCores(IntPtr process) {
  uint needed;GetSystemCpuSetInformation(IntPtr.Zero,0,out needed,process,0);
  if(needed==0 || needed>1048576)return 0;
  IntPtr buffer=Marshal.AllocHGlobal((int)needed);
  try {
   uint returned;if(!GetSystemCpuSetInformation(buffer,needed,out returned,process,0))return 0;
   var ids=new List<uint>();var classes=new List<byte>();byte min=255,max=0;
   for(int offset=0;offset+8<=returned;) {
    IntPtr row=IntPtr.Add(buffer,offset);int size=Marshal.ReadInt32(row);
    if(size<8 || size>returned-offset)return 0;
    if(size>=32 && Marshal.ReadInt32(row,4)==0) {
     byte flags=Marshal.ReadByte(row,19),efficiency=Marshal.ReadByte(row,18);
     if((flags&2)==0 || (flags&4)!=0) {
      ids.Add(unchecked((uint)Marshal.ReadInt32(row,8)));classes.Add(efficiency);
      min=Math.Min(min,efficiency);max=Math.Max(max,efficiency);
     }
    }
    offset+=size;
   }
   if(min==max || ids.Count==0)return 0;
   var selected=new List<uint>();for(int i=0;i<ids.Count;i++)if(classes[i]==max)selected.Add(ids[i]);
   return SetProcessDefaultCpuSets(process,selected.ToArray(),(uint)selected.Count)?selected.Count:0;
  } finally {Marshal.FreeHGlobal(buffer);}
 }
}
'@
 . (Join-Path $PSScriptRoot 'CompiledHelpers.ps1')
 Add-WordCachedType 'WordPdfNativeAttach' $definition
}
function Start-MinimalWord($workspace) {
 $exe=[Microsoft.Win32.Registry]::GetValue('HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE','',$null)
 if(!$exe){$exe=[Microsoft.Win32.Registry]::GetValue('HKEY_CURRENT_USER\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE','',$null)}
 if(!$exe -or ![IO.File]::Exists($exe)){throw 'Cannot find the installed Word executable for /a startup.'}
 $stub=Join-Path $workspace 'startup-probe.rtf';[IO.File]::WriteAllText($stub,'{\rtf1\ansi }')
 $started=Start-Process -FilePath $exe -ArgumentList @('/a',('"'+$stub+'"')) -WindowStyle Hidden -PassThru
 [void]$started.Handle
 $identity=$started.StartTime
 try {
  $proof=Join-Path $workspace 'owner.json';$proofTemp=$proof+'.launch.tmp'
  [IO.File]::WriteAllText($proofTemp,(@{pid=$started.Id;started=$identity.ToUniversalTime().ToString('o')}|ConvertTo-Json))
  [IO.File]::Move($proofTemp,$proof)
  $deadline=[DateTime]::UtcNow.AddSeconds(45);$application=$null
  while(!$application -and [DateTime]::UtcNow -lt $deadline){
   if($started.HasExited){throw 'Minimal Word instance exited before attachment.'}
   $application=[WordPdfNativeAttach]::ForProcess($started.Id)
   if(!$application){Start-Sleep -Milliseconds 50}
  }
  if(!$application){throw 'Could not attach to the exact /a Word instance.'}
  return @{Application=$application;Process=$started;Stub=$stub}
 } catch {
  $current=Get-Process -Id $started.Id -ErrorAction SilentlyContinue
  if($current -and $current.ProcessName -eq 'WINWORD' -and $current.StartTime -eq $identity){Stop-Process -Id $current.Id -Force}
  throw
 }
}
