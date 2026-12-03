param([long]$WindowHandle)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient
$root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$WindowHandle)
function Find-Name($name) {
    $root.FindFirst(4,[System.Windows.Automation.PropertyCondition]::new([System.Windows.Automation.AutomationElement]::NameProperty,$name))
}
$deadline = [DateTime]::UtcNow.AddSeconds(15)
do { $button = Find-Name '네이티브 편집기'; if ($button) { break }; Start-Sleep -Milliseconds 200 } while ([DateTime]::UtcNow -lt $deadline)
if (!$button) {throw 'Native ribbon command not found'}
$button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
$deadline = [DateTime]::UtcNow.AddSeconds(20)
do {
    $settings = Find-Name '설정'
    $ready = Find-Name '네이티브 편집기 시험 · Word 문서 연결은 다음 단계입니다.'
    if ($settings -and $ready) { break }
    Start-Sleep -Milliseconds 250
} while ([DateTime]::UtcNow -lt $deadline)
if (!$ready -or !$settings) { throw 'Local editor did not finish loading.' }
$invoke=$null
if ($settings.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern,[ref]$invoke)) { $invoke.Invoke() }
else {
    $settings.SetFocus()
    if (![System.Windows.Automation.Automation]::Compare($settings,[System.Windows.Automation.AutomationElement]::FocusedElement)) {throw 'Settings button lost focus'}
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
}
Start-Sleep -Milliseconds 300
if (!(Find-Name '커뮤니티 플러그인')) { throw 'Community plugins tab unavailable.' }
Write-Output 'PASS: native Word ribbon, local WebView2 editor, community settings'
