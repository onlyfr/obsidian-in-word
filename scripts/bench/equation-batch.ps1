# Run in a fresh PowerShell 7 process. The fixture measures XML assembly only.
param([ValidateRange(1,10000)][int]$Count=1200,[string]$Revision)
$ErrorActionPreference="Stop"
$path="native/word-addin/EquationBatch.cs"
if($Revision) {
    if($Revision -notmatch '^[a-fA-F0-9]{7,40}$'){throw "Use a local commit hash"}
    $source=(git show "${Revision}:$path") -join "`n"
    if($LASTEXITCODE){throw "Cannot read revision"}
} else {
    $source=Get-Content -LiteralPath "$PSScriptRoot/../../$path" -Raw
}
$expand=!$source.Contains('bool IsEquation(')
$source=$source.Replace("internal static","public static")
$typed=$source.Contains('RenderItem[]')
if($typed) {
    foreach($file in 'Wire.cs','Apply.generated.cs'){
        $relative="native/word-addin/$file"
        $part=if($Revision){ (git show "${Revision}:$relative") -join "`n" }else{ Get-Content -LiteralPath "$PSScriptRoot/../../$relative" -Raw }
        $source+="`n"+$part.Substring($part.IndexOf('namespace ObsidianInWord')).Replace('internal sealed class RenderItem','public sealed class RenderItem')
    }
    $source="using System.Collections; using static ObsidianInWord.NativePane.Wire;`n"+$source
}
Add-Type -TypeDefinition $source
$n=$Count
$w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
$p="http://schemas.microsoft.com/office/2006/xmlPackage"
$r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$base="<pkg:package xmlns:pkg='$p' xmlns:w='$w' xmlns:r='$r'><pkg:part pkg:name='/word/_rels/document.xml.rels'><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'/></pkg:part><pkg:part pkg:name='/word/document.xml'><w:body>"
$tail="</w:body></pkg:part></pkg:package>"
$png="a"*20000
$one=$base+'<w:p><w:r><wp:docPr id="1" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/><w:drawing r:embed="foo"/></w:r></w:p><pkg:binaryData>'+$png+'</pkg:binaryData>'+$tail
$itemType=if($typed){[ObsidianInWord.NativePane.RenderItem]}else{[Collections.Generic.Dictionary[string,object]]}
$items=[Array]::CreateInstance($itemType,$n)
$body=for($i=0;$i -lt $n;$i++){
    $m="OWBNATIVEMATH${i}END"
    $items[$i]=$itemType::new()
    $items[$i].marker=$m
    $items[$i].xml=if($i){""}else{$one}
    if($i){$items[$i].equationRef="OWBNATIVEMATH0END"}
    "<w:p><w:r><w:t>$m</w:t></w:r></w:p>"
}
$xml=$base+($body -join "")+$tail
foreach($round in 1..6){
    if($expand){for($i=1;$i -lt $n;$i++){$items[$i].xml=""}}
    $mem=[GC]::GetAllocatedBytesForCurrentThread()
    $sw=[Diagnostics.Stopwatch]::StartNew()
    if($expand){[ObsidianInWord.NativePane.EquationBatch]::ExpandReferences($items)}
    $result=[ObsidianInWord.NativePane.EquationBatch]::Prepare($xml,$items)
    $sw.Stop()
    "$($sw.ElapsedMilliseconds) ms $([math]::Round(([GC]::GetAllocatedBytesForCurrentThread()-$mem)/1MB,1)) MiB"
    $ids=[regex]::Matches($result,'docPr id="(\d+)"') | ForEach-Object {$_.Groups[1].Value}
    if($ids.Count -ne $n -or ($ids|Sort-Object -Unique).Count -ne $n){throw "Missing or duplicate drawing IDs"}
    if($result.Contains('OWBNATIVEMATH') -or [regex]::Matches($result,'<pkg:binaryData>').Count -ne 1){throw "Incorrect media or marker count"}
}
