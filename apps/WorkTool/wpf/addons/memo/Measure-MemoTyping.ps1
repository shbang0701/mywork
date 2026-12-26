#Requires -Version 7.6
# 숨김 호스트에서 첫 두 번은 버리고 같은 편집 다섯 번의 중앙값을 잰다. 별도 STA 프로세스에서 실행한다.
$ErrorActionPreference = 'Stop'
$env:WORKTOOL_TEST_HIDDEN = '1'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
. (Join-Path $PSScriptRoot 'fixtures/new-memo-perf-fixture.ps1')
Import-WtTestCore
$test = New-WtTestData 'memo-typing'

function New-TypingBody {
    $lines = @('# 확인 기록 #태그', '', '[[시험 메모 0100]]', '', '- 준비', '- 마침', '',
        '| 항목 | 결과 |', '| --- | --- |', '| 하나 | 확인 |', '')
    foreach ($i in 1..3) {
        $lines += @('```js', "const value = $i;", '```', '')
        foreach ($j in 1..30) { $lines += @(("$i-$j " + ('문단의 내용을 확인합니다. ' * 5)).TrimEnd(), '') }
    }
    $text = $lines -join "`r`n"
    $text + ('x' * (20KB - [Text.Encoding]::UTF8.GetByteCount($text)))
}

function Send-TypingKey($Box, $Key) {
    $a = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $source, 0, $Key)
    $a.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
    $probe.Key.Restart()
    $Box.RaiseEvent($a)
    $probe.Key.Stop()
    if (!$a.Handled) {
        $a.RoutedEvent = [Windows.Input.Keyboard]::KeyDownEvent
        $Box.RaiseEvent($a)
    }
    $a.Handled
}

# 글자 입력 자체와 그리기는 재지 않는다. 변경 · 선택 알림은 클래스 처리기부터 마지막 인스턴스 처리기까지 잰다.
function Send-TypingLetter($Box, $Letter) {
    $probe.Change.Reset()
    $probe.Selection.Reset()
    if (Send-TypingKey $Box $Letter) { throw "일반 키가 처리됨 $Letter" }
    $composition = [Windows.Input.TextComposition]::new([Windows.Input.InputManager]::Current, $Box, $Letter)
    $a = [Windows.Input.TextCompositionEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $composition)
    $probe.Text.Restart()
    $a.RoutedEvent = [Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent
    $Box.RaiseEvent($a)
    $a.RoutedEvent = [Windows.Input.TextCompositionManager]::PreviewTextInputEvent
    $Box.RaiseEvent($a)
    $probe.Text.Stop()
    if (!$a.Handled) {
        $a.RoutedEvent = [Windows.Input.TextCompositionManager]::TextInputEvent
        $Box.RaiseEvent($a)
    }
    $probe.Key.Elapsed.TotalMilliseconds + $probe.Text.Elapsed.TotalMilliseconds +
        $probe.Change.Elapsed.TotalMilliseconds + $probe.Selection.Elapsed.TotalMilliseconds
}

function Measure-TypingAction([scriptblock]$Action) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    & $Action
    $watch.Elapsed.TotalMilliseconds
}

try {
    if (!(Test-WtTestWpf)) { throw 'STA가 필요합니다.' }
    Import-WtAddonDirectory (Split-Path $PSScriptRoot)
    $addon = Import-WtAddon memo
    $memo = Get-Module Memo
    $editor = Get-Module MemoEditor
    $doc = (New-WtMemoPerfFixture).Document
    foreach ($item in $doc.items) { $item.deleted = $null }
    $body = New-TypingBody
    $doc.items[0].body = $body
    $doc.items[0].title = '기록'
    $doc | ConvertTo-Json -Depth 8 | Set-Content (Get-WtStorePath memo)
    '{"schema":2,"items":[]}' | Set-Content (Get-WtStorePath schedule)
    '{"schema":1,"items":[]}' | Set-Content (Get-WtStorePath event-log)
    Set-WtSetting 'memo.mode' 'source'
    Set-WtSetting 'memo.expandedFolders' @('work')
    $param = [Windows.Interop.HwndSourceParameters]::new('입력 측정')
    $param.Width = 1280; $param.Height = 720; $param.WindowStyle = 0
    $source = [Windows.Interop.HwndSource]::new($param)
    $root = [Windows.Controls.Border]::new()
    $source.RootVisual = $root
    & (Get-Module Shell) {
        param($root)
        $script:current = 'memo'
        $script:ui = @{ NavPanel = [Windows.Controls.StackPanel]::new()
            StatusLeft = [Windows.Controls.StackPanel]::new(); StatusRight = [Windows.Controls.StackPanel]::new() }
        $root.Add_PreviewKeyDown({ param($s,$e) Invoke-WtShellKey $e })
        Update-WtNav
        Start-WtNavBadgeTimer
        $script:badgeTimer.Stop()
    } $root
    $root.Child = New-WtTestView memo
    $root.Measure([Windows.Size]::new(1280,720))
    $root.Arrange([Windows.Rect]::new(0,0,1280,720))
    [void](& $addon.Refresh $root.Child)
    $pane = & $memo {
        [void](Get-WtMemoIndex)
        [void](Open-WtMemo 'memo-0' 'here')
        if ($script:items.Count -ne 3000) { throw '메모 수가 다릅니다.' }
        $script:panes[0]
    }
    $ed = $pane.Editor
    $timer = & $memo { $script:saveTimer }
    $badgeTimer = & (Get-Module Shell) { $script:badgeTimer }
    $tick = $timer.GetType().GetMethod('FireTick', [Reflection.BindingFlags]'NonPublic,Instance')
    $probe = @{}
    foreach ($name in 'Key','Text','Change','Selection') { $probe[$name] = [Diagnostics.Stopwatch]::new() }
    $type = [Windows.Controls.TextBox]
    [Windows.EventManager]::RegisterClassHandler($type, $type::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{
        param($s,$e) if ($s -eq $probe.Box) { $probe.Changed++; $probe.Change.Start() }
    })
    [Windows.EventManager]::RegisterClassHandler($type, $type::SelectionChangedEvent, [Windows.RoutedEventHandler]{
        param($s,$e) if ($s -eq $probe.Box) { $probe.Selection.Start() }
    })
    $line = $body.Substring(0,$body.IndexOf('3-10 ')).Split("`n").Length - 1
    foreach ($mode in 'source','live') {
        & $memo { param($mode) Set-WtMemoMode $mode } $mode
        $box = if ($mode -eq 'source') { $ed.Source } else { $ed.IslandBox }
        $probe.Box = $box
        $box.Add_TextChanged({ $probe.Change.Stop() })
        $box.Add_SelectionChanged({ $probe.Selection.Stop() })
        $box.AddHandler($type::KeyDownEvent, [Windows.Input.KeyEventHandler]{ $probe.Down++ }, $true)
        $box.AddHandler($type::TextInputEvent, [Windows.Input.TextCompositionEventHandler]{ $probe.Input++ }, $true)
        $samples = foreach ($n in 0..6) {
            $original = $body.Replace('3-10 ', "3-1$n ")
            Set-WtMemoEditorText $ed $original
            if ($mode -eq 'live') {
                & $editor { param($ed,$line) Complete-WtMemoRender $ed $ed.Units.Count; Open-WtMemoIslandAt $ed $line 10 -NoFocus } $ed $line
            } else { $box.CaretIndex = $body.IndexOf('3-10 ') + 10 }
            $root.UpdateLayout()
            $null = Send-TypingLetter $box 'a'
            $sample = [ordered]@{ Letter = Send-TypingLetter $box 'b' }
            foreach ($key in 'Key','Text','Change','Selection') { $sample[$key] = $probe[$key].Elapsed.TotalMilliseconds }
            if ($mode -eq 'live') {
                # 수정키는 실제 키보드에서 읽으므로 Ctrl+Z가 부르는 명령부터 잰다.
                $sample.Undo = Measure-TypingAction { & $editor { param($ed) Invoke-WtMemoUndo $ed } $ed }
                $sample.First = Send-TypingLetter $box 'c'
                if ((Get-WtMemoEditorText $ed).Remove($body.IndexOf('3-10 ') + 11,1) -cne $original) { throw '실행 취소 결과 오류' }
            }
            $sample.Alarm = Measure-TypingAction { if (!(Invoke-WtAddonTick schedule)) { throw (Get-WtAddonTickError schedule) } }
            $sample.Badge = Measure-TypingAction { [void]$tick.Invoke($badgeTimer,$null) }
            if (!$timer.IsEnabled -or !$pane.Dirty) { throw '자동 저장 예약 누락' }
            $before = Get-WtMemoEditorText $ed
            $probe.Down = $probe.Input = $probe.Changed = 0
            $queued = $root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{ $null = Send-TypingLetter $box 'z' })
            $sample.Save = Measure-TypingAction { [void]$tick.Invoke($timer,$null) }
            [void]$queued.Wait()
            $sample.Growth = (Get-WtMemoEditorText $ed).Length - $before.Length
            $sample.KeyDown = $probe.Down; $sample.TextInput = $probe.Input; $sample.TextChanged = $probe.Changed
            if ((& $memo { $script:memoStore.Items[0].body }) -cne $before) { throw '저장한 본문 오류' }
            Wait-WtTestWrites
            if ($mode -eq 'live') {
                & $editor { param($ed,$line) Open-WtMemoIslandAt $ed $line 0 -NoFocus } $ed $line
                $root.UpdateLayout()
                $sample.Back = Measure-TypingAction { if (!(Send-TypingKey $box Back)) { throw '문단 잇기 실패' } }
                if ($ed.Island.Start -ne $line - 2) { throw '앞 문단을 잇지 못했습니다.' }
            }
            if ($global:wtTestUnexpectedMessage) { throw $global:wtTestUnexpectedMessage }
            if ($n -ge 2) { [pscustomobject]$sample }
        }
        foreach ($key in $sample.Keys) {
            $values = @($samples.$key | ForEach-Object { [math]::Round($_,3) })
            "$mode $key $(@($values | Sort-Object)[2]) ($($values -join ', '))"
        }
    }
} finally {
    if ($source) { $source.Dispose() }
    Flush-WtDeferredWrites
    Remove-WtTestData $test
}
