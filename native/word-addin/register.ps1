param([switch]$Remove)
$ErrorActionPreference = 'Stop'
if (![Environment]::Is64BitProcess) { throw 'Run in 64-bit Windows PowerShell.' }
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw 'Close Word before changing the add-in registration.' }
$dll = Join-Path $PSScriptRoot 'ObsidianInWord.NativePane.dll'
$codeBase = ([Uri]$dll).AbsoluteUri
$keys = [ordered]@{}
foreach ($entry in @(
    @('NativePane','Addin','{EA0FD484-E7CD-4CBE-BA43-C3379B613B9C}'),
    @('NativeEditorControl','EditorControl','{76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A}')
)) {
    $prog = 'ObsidianInWord.'+$entry[0]
    $base = 'Software\Classes\CLSID\'+$entry[2]
    $keys[$base] = @{''=$prog}
    $keys["$base\InprocServer32"] = @{''='mscoree.dll';CodeBase=$codeBase;Class=('ObsidianInWord.NativePane.'+$entry[1]);ThreadingModel='Both';Assembly='ObsidianInWord.NativePane, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null';RuntimeVersion='v4.0.30319'}
    $keys["$base\ProgId"] = @{''=$prog}
    if ($entry[1] -eq 'EditorControl') { $keys["$base\Control"]=@{} }
    $keys["Software\Classes\$prog"]=@{''=$prog}
    $keys["Software\Classes\$prog\CLSID"]=@{''=$entry[2]}
}
$keys['Software\Microsoft\Office\Word\Addins\ObsidianInWord.NativePane']=@{LoadBehavior=3;FriendlyName='Obsidian in Word'}
$root=[Microsoft.Win32.Registry]::CurrentUser
$paths=@($keys.Keys)
foreach ($path in $paths) {
    $key=$root.OpenSubKey($path)
    if ($key) {
        try { if ($key.GetValue('OiwPackage') -ne $codeBase) { throw "Registration belongs to another copy: $path" } }
        finally { $key.Dispose() }
    }
}
if ($Remove) {
    [array]::Reverse($paths)
    foreach ($path in $paths) { $root.DeleteSubKey($path,$false) }
    return
}
foreach ($file in @($dll,(Join-Path $PSScriptRoot 'editor\index.html'),(Join-Path $PSScriptRoot 'Microsoft.Web.WebView2.WinForms.dll'),(Join-Path $PSScriptRoot 'Microsoft.Web.WebView2.Core.dll'),(Join-Path $PSScriptRoot 'runtimes\win-x64\native\WebView2Loader.dll'))) {
    if (!(Test-Path -LiteralPath $file -PathType Leaf)) {throw "Missing package file: $file"}
}
$created=[Collections.Generic.List[string]]::new()
try {
    foreach ($path in $paths) {
        $existing=$root.OpenSubKey($path)
        if ($existing) { $existing.Dispose() } else { $created.Add($path) }
        $key=$root.CreateSubKey($path)
        try {
            $key.SetValue('OiwPackage',$codeBase)
            foreach ($name in $keys[$path].Keys) { $key.SetValue($name,$keys[$path][$name]) }
        } finally { $key.Dispose() }
    }
} catch {
    $created.Reverse()
    foreach ($path in $created) { $root.DeleteSubKey($path,$false) }
    throw
}
