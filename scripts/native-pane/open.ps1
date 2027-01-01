param([long]$WindowHandle,[string]$Expected="",[switch]$Open,[switch]$Existing,[switch]$DraftOnly,[switch]$ApplyOnly,[switch]$EditText,[switch]$PluginTest,[switch]$Mixed,[switch]$Equation,[switch]$Raster,[switch]$Blocks,[switch]$DeleteBlock,[switch]$PartialApply,[switch]$PartialDraft,[switch]$LongInput,[int]$MissingImages=0,[switch]$InsertOnly,[switch]$Revise,[switch]$OpenOnly,[switch]$ReadOnly)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient
$root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$WindowHandle)
function Find-Name($name) {
    $condition=[System.Windows.Automation.PropertyCondition]::new([System.Windows.Automation.AutomationElement]::NameProperty,$name)
    $root.FindAll(4,$condition) | Where-Object { !$_.Current.IsOffscreen } | Select-Object -First 1
}
if ((!$Expected -and !$ReadOnly) -or $Open -or $Existing) {
$deadline = [DateTime]::UtcNow.AddSeconds(15)
do { $button = Find-Name '네이티브 편집기'; if ($button) { break }; Start-Sleep -Milliseconds 200 } while ([DateTime]::UtcNow -lt $deadline)
if (!$button) {throw 'Native ribbon command not found'}
$button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
if ($PluginTest) {
    $deadline=[DateTime]::UtcNow.AddSeconds(120)
    do {
        $result=$root.FindAll(4,[System.Windows.Automation.Condition]::TrueCondition) | Where-Object {$_.Current.Name -match '^Native plugin (PASS|FAIL)'} | Select-Object -First 1
        if ($result) {
            if ($result.Current.Name.StartsWith('Native plugin FAIL')) {throw $result.Current.Name}
            Write-Output $result.Current.Name
            return
        }
        Start-Sleep -Milliseconds 400
    } while ([DateTime]::UtcNow -lt $deadline)
    throw 'Native plugin acceptance timed out'
}
if ($Existing) {
    Start-Sleep -Milliseconds 400
    if (!($root.FindAll(4,[System.Windows.Automation.Condition]::TrueCondition) | Where-Object {([string]$_.Current.Name).Contains($Expected)})) {throw "Original pane content lost on window switch"}
    return
}
$deadline = [DateTime]::UtcNow.AddSeconds(60)
do {
    $settings = Find-Name '설정'
    $ready = Find-Name "불러오기"
    if ($settings -and $ready -and $ready.Current.IsEnabled) { break }
    Start-Sleep -Milliseconds 250
} while ([DateTime]::UtcNow -lt $deadline)
if (!$ready -or !$settings) { throw 'Local editor did not finish loading.' }
}
if ($OpenOnly) {return}
function Press-Button($settings) {
$invoke=$null
if ($settings.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern,[ref]$invoke)) { $invoke.Invoke() }
else {
    $until=[DateTime]::UtcNow.AddSeconds(2)
    do {
        $settings.SetFocus()
        Start-Sleep -Milliseconds 150
        if ([System.Windows.Automation.Automation]::Compare($settings,[System.Windows.Automation.AutomationElement]::FocusedElement)) {break}
    } while ([DateTime]::UtcNow -lt $until)
    if (![System.Windows.Automation.Automation]::Compare($settings,[System.Windows.Automation.AutomationElement]::FocusedElement)) {throw 'Settings button lost focus'}
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
}
}
$deadline=[DateTime]::UtcNow.AddSeconds(8)
do { $read=Find-Name '불러오기'; if ($read -and $read.Current.IsEnabled) {break}; Start-Sleep -Milliseconds 100 } while ([DateTime]::UtcNow -lt $deadline)
if (!$read.Current.IsEnabled -or $read.Current.ClassName -notlike 'WindowsForms10.BUTTON*') {throw 'Read button unavailable'}
# Scope subsequent UIA reads to the add-in. Scanning the entire Word document
# is slow on dense documents and can match text in the source instead of the pane.
$windowRoot=$root
function Get-EditorRoot($button) {
    $parent=[System.Windows.Automation.TreeWalker]::ControlViewWalker.GetParent($button)
    if (!$parent) {throw "Native task pane unavailable"}
    return [System.Windows.Automation.TreeWalker]::ControlViewWalker.GetParent($parent)
}
$root=Get-EditorRoot $read
$toolbar = Find-Name '명령'
if (!$toolbar) {throw 'Web editor toolbar unavailable'}
# Word may reposition the pane while UIA reads each screen rectangle.
# Retry the entire sample, including native controls, until all bounds agree.
$layoutDeadline=[DateTime]::UtcNow.AddSeconds(3)
do {
    $layoutError=$null
    $boundsList=@()
    $bottom=0
    foreach ($caption in @('불러오기','적용','새로 삽입','한 문단만 적용')) {
        $control=Find-Name $caption
        if (!$control -or $control.Current.ClassName -notlike 'WindowsForms10.BUTTON*') {
            if ($caption -ne '한 문단만 적용') { $layoutError="Missing native control: $caption" }
            continue
        }
        $bounds=$control.Current.BoundingRectangle
        if ($bounds.Width -le 0 -or $bounds.Height -le 0) { $layoutError="Empty native control: $caption" }
        foreach ($other in $boundsList) {
            if ($bounds.Left -lt $other.Right -and $bounds.Right -gt $other.Left -and
                $bounds.Top -lt $other.Bottom -and $bounds.Bottom -gt $other.Top) {
                $layoutError="Overlapping native control: $caption ($bounds vs $other)"
            }
        }
        $boundsList+=$bounds
        $bottom=[Math]::Max([double]$bottom,$bounds.Bottom)
    }
    $toolbar=Find-Name '명령'
    if (!$layoutError -and (!$toolbar -or $toolbar.Current.BoundingRectangle.Top -lt $bottom)) {
        $layoutError="Editor toolbar overlaps native controls: toolbar=$($toolbar.Current.BoundingRectangle.Top), bottom=$bottom"
    }
    if (!$layoutError) { break }
    if ($env:OIW_LAYOUT) { Write-Output $layoutError }
    Start-Sleep -Milliseconds 150
} while ([DateTime]::UtcNow -lt $layoutDeadline)
if ($layoutError) { throw $layoutError }
if ($env:OIW_LAYOUT) { $boundsList | ForEach-Object {Write-Output "$($_.Width)x$($_.Height) @ $($_.Left),$($_.Top)"} }
Add-Type -Name ButtonClick -Namespace PaneTest -MemberDefinition '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern System.IntPtr SendMessage(System.IntPtr hwnd,int msg,System.IntPtr w,System.IntPtr l);'
if ($LongInput) {
    $until=[DateTime]::UtcNow.AddSeconds(15)
    while (!(Find-Name $Expected) -and [DateTime]::UtcNow -lt $until) {Start-Sleep -Milliseconds 100}
    if (!(Find-Name $Expected)) {throw 'Long input unavailable'}
    $read=Find-Name '적용'
    $Expected=if ($Expected -eq 'Limit input ready') {'Long input ready'} elseif ($MissingImages) {"적용 완료 · 이미지 $($MissingImages)개는 원문으로 유지했습니다."} else {'선택한 본문을 적용했습니다.'}
}
if ($PartialApply) {$read=Find-Name "한 문단만 적용"}
if ($Revise) {Press-Button (Find-Name "시험 연속 수정")}
if ($InsertOnly) { $read=Find-Name "새로 삽입" }
if ($ApplyOnly) { $read = Find-Name "적용" }
$readTimer=[Diagnostics.Stopwatch]::StartNew()
[void][PaneTest.ButtonClick]::SendMessage([IntPtr]$read.Current.NativeWindowHandle,0xF5,[IntPtr]::Zero,[IntPtr]::Zero)
$deadline=[DateTime]::UtcNow.AddSeconds($(if ($LongInput -or $env:OIW_PUBLIC_DOC) {95} else {8}))
do {
    try { $nodes=$root.FindAll(4,[System.Windows.Automation.Condition]::TrueCondition) }
    catch [System.Windows.Automation.ElementNotAvailableException] {
        $root=$windowRoot
        $root=Get-EditorRoot (Find-Name "불러오기")
        Start-Sleep -Milliseconds 150
        continue
    }
    if ($LongInput -and (Find-Name "바꿀 범위를 선택하거나 새로 삽입을 누르세요.")) {throw "Expected empty document"}
    if ($LongInput -and (Find-Name "범위를 편집할 수 없습니다.")) {throw "Word rejected equation range"}
    if ($PartialDraft -or ($Expected -and !$ApplyOnly -and !$PartialApply -and !$InsertOnly -and (Find-Name "시험 본문 수정"))) { $confirm=Find-Name "바꿔서 불러오기"; if ($confirm -and $confirm.Current.ControlType.ProgrammaticName -eq "ControlType.Button") {Press-Button $confirm; continue} }
    if ($Expected) {
        if ($nodes | Where-Object {([string]$_.Current.Name).Contains($Expected)} | Select-Object -First 1) {
            if ($PartialDraft) {Press-Button (Find-Name "시험 부분 수정");return}
            if ($EditText -or $Mixed -or $Equation -or $Raster -or $Blocks -or $DeleteBlock) {
                if ($DeleteBlock -or $Blocks) {Write-Output ("Read ms: "+$readTimer.ElapsedMilliseconds)}
                $name=if ($DeleteBlock) {'시험 문단 삭제'} elseif ($Blocks) {'시험 보존 편집'} elseif ($Raster) {'시험 그림 출력'} elseif ($Equation) {'시험 수식 수정'} elseif ($Mixed) {'시험 혼합 수정'} else {'시험 본문 수정'}
                Press-Button (Find-Name $name)
                $apply=Find-Name '적용'
                $applyTimer=[Diagnostics.Stopwatch]::StartNew()
                [void][PaneTest.ButtonClick]::SendMessage([IntPtr]$apply.Current.NativeWindowHandle,0xF5,[IntPtr]::Zero,[IntPtr]::Zero)
                $until=[DateTime]::UtcNow.AddSeconds(12)
                do {if (Find-Name '선택한 본문을 적용했습니다.') {if ($DeleteBlock -or $Blocks) {Write-Output ('Apply ms: '+$applyTimer.ElapsedMilliseconds)};return}; Start-Sleep -Milliseconds 100} while ([DateTime]::UtcNow -lt $until)
                throw ('Paragraph apply failed: '+(($root.FindAll(4,[System.Windows.Automation.Condition]::TrueCondition) | ForEach-Object {$_.Current.Name} | Where-Object {$_ -match '바뀌|일반 텍스트|변경한 내용|다시 읽|식별할 수|오류|실패|찾지|XML'}) -join ' '))
            }
            if ($Expected -in @('| Alpha','[1행 3열] Plain','[1행 1열] PlainAlpha')) {
                Press-Button (Find-Name '시험 표 수정')
                if ($DraftOnly) {return}
                $apply=Find-Name '적용'
                [void][PaneTest.ButtonClick]::SendMessage([IntPtr]$apply.Current.NativeWindowHandle,0xF5,[IntPtr]::Zero,[IntPtr]::Zero)
                $until=[DateTime]::UtcNow.AddSeconds(12)
                do {
                    if (Find-Name '수정한 셀을 적용했습니다.') {return}
                    Start-Sleep -Milliseconds 100
                } while ([DateTime]::UtcNow -lt $until)
                throw (($root.FindAll(4,[System.Windows.Automation.Condition]::TrueCondition) | ForEach-Object {$_.Current.Name} | Where-Object {$_ -match "셀|표 원본|Alpha|Beta|불러오기|원문|다시 읽|변경|런타임|오류|인덱스|개체|지원하지|되었습니다"}) -join '; ')
            }
            if ($env:OIW_TIME_ACTIONS -eq '1') { Write-Output ("Action ms: " + $readTimer.ElapsedMilliseconds) }
            if ($Expected.StartsWith("Word")) {
                Press-Button (Find-Name '설정')
                Start-Sleep -Milliseconds 300
                if (!(Find-Name '커뮤니티 플러그인')) {throw 'Community plugins tab unavailable'}
                Press-Button (Find-Name '닫기')
            }
            return
        }
        Start-Sleep -Milliseconds 150
        continue
    }
    $found=$nodes | Where-Object {([string]$_.Current.Name).Contains('normal **bold** end')}
    $second = $nodes | Where-Object {([string]$_.Current.Name).Contains('second line')}
    $blank = $nodes | Where-Object {([string]$_.Current.Name).Contains('<!-- word:blank -->')}
    if ($found -and $blank -and $second) {break}
    Start-Sleep -Milliseconds 200
} while([DateTime]::UtcNow -lt $deadline)
if ($Expected) {throw ("Expected '$Expected'. Visible messages: "+(($nodes | ForEach-Object {$_.Current.Name} | Where-Object {$_ -match '읽|선택|문단|영역|오류|불러오기|편집|변경|시험'} | Select-Object -Last 24) -join ' / '))}
if (!$found -or !$blank -or !$second) { throw 'Expected formatted Markdown was not observed' }
Write-Output 'PASS: native Word formatted paragraph read'
