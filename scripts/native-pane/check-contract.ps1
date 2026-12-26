# Exercise the actual net48 parser with the same serializer used by WebView2.
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Web.Extensions
$bin=Join-Path $PSScriptRoot '../../native/word-addin/bin/Release/net48'
$assembly=[Reflection.Assembly]::LoadFrom((Resolve-Path "$bin/ObsidianInWord.NativePane.dll").Path)
$parser=$assembly.GetType('ObsidianInWord.NativePane.ReplyReader',$true).GetMethod('Parse',[Reflection.BindingFlags]'NonPublic,Static')
$validate=$assembly.GetType('ObsidianInWord.NativePane.Wire',$true).GetMethod('Validate',[Reflection.BindingFlags]'NonPublic,Static')
$json=New-Object System.Web.Script.Serialization.JavaScriptSerializer
$stream=$assembly.GetManifestResourceStream('Oiw.Messages')
if(!$stream){throw 'Missing embedded translations'}
$reader=[IO.StreamReader]::new($stream)
try { $catalog=$json.DeserializeObject($reader.ReadToEnd()) }
finally { $reader.Dispose() }
$source=Get-Content -Raw -Encoding UTF8 -LiteralPath "$PSScriptRoot/../../src/taskpane/messages.json"
$expected=$json.DeserializeObject($source)
if($catalog.Count -ne $expected.Count){throw 'Stale embedded translations'}
foreach($key in $expected.Keys){
    if($catalog[$key] -cne $expected[$key]){throw "Translation mismatch: $key"}
}
"PASS: $($catalog.Count) embedded translations"

$resolveImage=$assembly.GetType('ObsidianInWord.NativePane.EditorControl',$true).GetMethod('AttachmentPath',[Reflection.BindingFlags]'NonPublic,Static')
$icon=Join-Path $PSScriptRoot 'fixtures\icon32.png'
if($resolveImage.Invoke($null,@($PSScriptRoot,'fixtures/icon32.png')) -ne $icon){throw 'Nested image unavailable'}
foreach($bad in @('../native-pane/fixtures/icon32.png','./fixtures/icon32.png','fixtures\icon32.png','fixtures//icon32.png',$icon)){
    if($resolveImage.Invoke($null,@($PSScriptRoot,[string]$bad))){throw "Unexpected image path: $bad"}
}

function Read-ApplyFixture([string]$value) {
    $data=$json.DeserializeObject($value)
    $reply=$parser.Invoke($null,@($data))
    if($reply.kind -eq 'rich') { $validate.Invoke($null,@($reply)) }
    if($reply.kind -ne $data['kind'] -or $reply.id -ne $data['id']) {throw 'Reply mismatch'}
    return $reply
}
$cases=@(
    '{"kind":"files","id":"1","files":["a.png"]}',
    '{"kind":"review","id":"1","open":false}',
    '{"kind":"error","id":"1","error":"cancel"}',
    '{"kind":"blocks","id":"1","readId":"x","blocks":[{"first":0,"last":1,"text":"","remove":true}]}',
    '{"kind":"partial","id":"1","readId":"x","partial":{"first":0,"last":0,"text":"ok"}}',
    '{"kind":"cells","id":"1","readId":"x","cells":[{"row":1,"column":2,"oldText":"","text":"a"}]}',
    '{"kind":"mixed","id":"1","readId":"x","pieces":[null,""]}',
    '{"kind":"runs","id":"1","readId":"x","paragraphs":[[],[{"text":"a","bold":true,"italic":false,"code":false,"strike":false}]],"body":"","code":"test","unchanged":false,"caret":0}',
    '{"kind":"rich","id":"1","readId":"","fonts":{"style":"direct","sizePt":12.5,"body":"","code":"test"},"html":"test","objects":[{"marker":"A","xml":"test"}],"sidecar":"","unchanged":false}',
    '{"kind":"upgrade","id":"1","readId":"x","equations":[{"start":0,"alt":"image","omml":"xml"}]}',
    '{"kind":"restore","id":"1","readId":"x"}'
)
foreach($case in $cases){$null=Read-ApplyFixture $case}
if($null -ne (Read-ApplyFixture $cases[6]).pieces[0]) {throw 'Lost null anchor'}
if((Read-ApplyFixture $cases[7]).paragraphs[1][0].bold -ne $true){throw 'Lost formatting'}
if((Read-ApplyFixture $cases[8]).fonts.sizePt -ne 12.5){throw 'Lost half point'}
$invalid=@(
    $cases[0].Replace('files','unknown'),
    $cases[1].Replace('false','0'),
    $cases[3].Replace('first','frist'),
    $cases[4].Replace('"last":0,',''),
    $cases[5].Replace('"row":1','"row":1.5'),
    $cases[6].Replace('null','false'),
    $cases[7].Replace('"bold":true','"bold":"true"'),
    $cases[8].Replace('"marker":"A"','"marker":"A","file":"b.png"'),
    $cases[8].Replace('"sizePt":12.5','"sizePt":null')
)
foreach($case in $invalid){
    try { $null=Read-ApplyFixture $case }
    catch {
        $failure=$_.Exception.GetBaseException()
        if($failure -is [FormatException] -or $failure -is [Collections.Generic.KeyNotFoundException]){continue}
        throw
    }
    throw "Invalid reply accepted: $case"
}
'PASS: 11 reply variants, 9 invalid messages'
