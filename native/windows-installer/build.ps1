param(
    [Parameter(Mandatory)][string]$AppExe,
    [Parameter(Mandatory)][string]$ProductVersion,
    [Parameter(Mandatory)][string]$OutputDirectory,
    [Parameter(Mandatory)][string]$Wix
)
$ErrorActionPreference = 'Stop'
$exe = (Resolve-Path -LiteralPath $AppExe).Path
$tool = (Resolve-Path -LiteralPath $Wix).Path
if ($ProductVersion -notmatch '^(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,4})$') {
    throw 'MSI version must have three numeric components.'
}
$v = [version]$ProductVersion
if ($v.Major -gt 255 -or $v.Minor -gt 255 -or $v.Build -gt 65535) { throw 'MSI version out of range.' }
$out = [IO.Directory]::CreateDirectory($OutputDirectory).FullName
$work = [IO.Directory]::CreateTempSubdirectory('oiw-package-').FullName
try {
    $candidate = Join-Path $work 'ObsidianInWord.msi'
    & $tool build (Join-Path $PSScriptRoot 'package.wxs') -arch x64 -d "ProductVersion=$ProductVersion" -d "AppExe=$exe" -intermediateFolder (Join-Path $work 'obj') -o $candidate
    if ($LASTEXITCODE) { throw 'MSI build failed.' }
    $xml = Join-Path $work 'inspection.wxs'
    $extracted = Join-Path $work 'extracted'
    & $tool msi decompile $candidate -x $extracted -o $xml
    if ($LASTEXITCODE) { throw 'MSI inspection failed.' }
    $pkg = ([xml](Get-Content -LiteralPath $xml -Raw)).Wix.Package
    if ($pkg.Scope -ne 'perUser' -or $pkg.Version -ne $ProductVersion -or
        $pkg.UpgradeCode.Trim('{}') -ne '128AEF02-66BA-466F-8A11-38C5D045342D') { throw 'Unexpected MSI identity or installation scope.' }
    $files = @(Get-ChildItem -LiteralPath $extracted -File -Recurse)
    if ($files.Count -ne 1 -or $files[0].Name -ne 'AppExe' -or
        (Get-FileHash -LiteralPath $files[0].FullName).Hash -ne (Get-FileHash -LiteralPath $exe).Hash) {
        throw 'Packaged executable differs from the published app.'
    }
    Copy-Item -LiteralPath $candidate -Destination (Join-Path $out 'ObsidianInWord.msi') -Force
} finally {
    if ([IO.Path]::GetDirectoryName($work) -eq [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetTempPath()) -and
        [IO.Path]::GetFileName($work).StartsWith('oiw-package-')) { Remove-Item -LiteralPath $work -Recurse -Force }
}
