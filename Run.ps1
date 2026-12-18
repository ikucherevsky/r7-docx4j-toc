# Run in a separate PowerShell 7 x64 process.
$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
$original='C:\Program Files\R7-Office\Editors-2026.3.1\converter'
if([Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture.ToString() -ne 'X64' -or
 (Get-FileHash "$original\doctrenderer.dll").Hash -ne 'F3E08AE801C029E8D40413B199709B11308AFF63BC38C2D657295EB934987515'){
 throw 'This prototype requires the tested R7 2026.3.1.3617 x64 build.'
}
if(Test-Path result.docx){throw 'result.docx already exists'}
$d=Join-Path $PWD ('runtime-'+[guid]::NewGuid())
New-Item -ItemType Directory $d|Out-Null
Copy-Item "$original\*" $d -Recurse
Copy-Item adapter.js $d
$base=(Resolve-Path "$original\..\editors").Path.Replace('\','/')
(Get-Content "$original\DoctRenderer.config" -Raw).Replace('../editors',$base).Replace('</Settings>','<file>adapter.js</file></Settings>') | Set-Content "$d\DoctRenderer.config"
$src='input.docx'
$name='result'
$env:PATH="$d;$env:PATH"
[Environment]::CurrentDirectory=$PWD.Path
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class R7 {
 const string dll=@"$d\doctrenderer.dll";
 [DllImport(dll,EntryPoint="?Initialize@CDocBuilder@NSDoctRenderer@@SAXPEB_W@Z",ExactSpelling=true,CharSet=CharSet.Unicode)] public static extern void Init(string path);
 [DllImport(dll,EntryPoint="??0CDocBuilder@NSDoctRenderer@@QEAA@XZ",ExactSpelling=true)] public static extern IntPtr Construct(IntPtr p);
 [DllImport(dll,EntryPoint="?SetProperty@CDocBuilder@NSDoctRenderer@@QEAAXPEBDPEB_W@Z",ExactSpelling=true)] public static extern void Prop(IntPtr p,string k,[MarshalAs(UnmanagedType.LPWStr)] string v);
 [DllImport(dll,EntryPoint="?OpenFile@CDocBuilder@NSDoctRenderer@@QEAAHPEB_W0@Z",ExactSpelling=true,CharSet=CharSet.Unicode)] public static extern int Open(IntPtr p,string path,string opts);
 [DllImport(dll,EntryPoint="?ExecuteCommand@CDocBuilder@NSDoctRenderer@@QEAA_NPEB_WPEAVCDocBuilderValue@2@@Z",ExactSpelling=true,CharSet=CharSet.Unicode)] public static extern byte Exec(IntPtr p,string cmd, IntPtr ret);
 [DllImport(dll,EntryPoint="?SaveFile@CDocBuilder@NSDoctRenderer@@QEAAHPEB_W00@Z",ExactSpelling=true,CharSet=CharSet.Unicode)] public static extern int Save(IntPtr p,string format,string path,string opts);
 [DllImport(dll,EntryPoint="?CloseFile@CDocBuilder@NSDoctRenderer@@QEAAXXZ",ExactSpelling=true)] public static extern void Close(IntPtr p);
 [DllImport(dll,EntryPoint="??1CDocBuilder@NSDoctRenderer@@QEAA@XZ",ExactSpelling=true)] public static extern void Destroy(IntPtr p);
 [DllImport(dll,EntryPoint="?Dispose@CDocBuilder@NSDoctRenderer@@SAXXZ",ExactSpelling=true)] public static extern void Dispose();
}
"@
"Init"
[R7]::Init($d)
$p=[Runtime.InteropServices.Marshal]::AllocHGlobal(4096)
[void][R7]::Construct($p)
try {

 [R7]::Prop($p,'--work-directory',$d)
 "Open"
 $n=[R7]::Open($p,"$pwd\$src",'')
 "open=$n"
 if($n -ne 0){throw "Open failed"}
 $ok=[R7]::Exec($p,"var doc=Api.GetDocument(); doc.ForceRecalculate();doc.UpdateAllTOC(true);",[IntPtr]::Zero)
 "exec=$ok"
 if(!$ok){ throw 'Exec failed' }
 $n=[R7]::Save($p,'docx',"$pwd\$name.docx",'')
 "save=$n"
 [R7]::Close($p)
 if($n -ne 0 -or !(Test-Path result.docx)){throw "Save failed"}
} finally {
 [R7]::Destroy($p)
 [Runtime.InteropServices.Marshal]::FreeHGlobal($p)
 [R7]::Dispose()
}



