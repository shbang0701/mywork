<#
.SYNOPSIS
    메모 편집기(MemoEditor.psm1)를 표시하지 않는 시험 호스트에서 검사한다: 불러오기 · 섬 · 이동 · 잇기 · 실행 취소 · 모드 · 할 일 · 클릭 위치 · 나눠 그리기 · 편집 명령 · 섬 나누기(Enter).

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    Windows STA에서만 돌린다(그 밖에는 건너뛴다). 보이지 않는 HwndSource에 배치하며 창을 표시하거나 활성화하지 않는다.
    오류 창(MessageBox)이 뜨지 않게 Show-WtError · Show-WtMessage를 콘솔 출력으로 바꿔 끼우고, 찍힌 오류가 있으면 실패로 본다.

    키는 KeyEventArgs를 PreviewKeyDown → (처리 안 됐으면) KeyDown 순서로 흉내 낸다.
    편집기는 수정키를 실제 키보드 상태(Keyboard.Modifiers)로 읽어서, Ctrl · Shift · Alt가 붙은 키는
    키 처리기가 부르는 편집기 내부 함수를 모듈 범위에서 직접 부른다(Invoke-EdCommand).

    매 단계 끝에 「문서 약속」을 본다(Test-EdContract):
      - Live.Document.Blocks = Sections[0..Rendered-1] 차례, 섬이 열려 있으면 그 자리(First..Last)에 섬 하나
      - Sections[i].Tag = Units[i], $ed.Lines를 다시 나눈 결과 = $ed.Units (Start · End · Kind · Depth · Text)
      - 섬의 Original = 그 줄들, First · Last = 섬이 덮는 단위

    알려진 버그: 지금은 없다. 새로 찾으면 그 검사에 -Bug '이름'을 달고 아래와 $bugList에 적는다(기본은 건너뜀, -KnownBugs로 돌림).
      처음 찾은 14건(섬 읽기 전용 · PageDown 키 · 울타리 · HTML 주석 · 목록 이어 쓰기 · 빈 항목 · 닫히지 않은 울타리 · 클릭 위치 ·
      실행 취소 3건 · 줄바꿈 섞임 · 끝 PageDown · 포커스 -End)은 편집기에서 고쳤다(2026-10-25)

.PARAMETER KnownBugs
    알려진 버그 검사도 돌린다(기본은 건너뜀). 편집기를 고친 뒤 확인할 때 쓴다.

.PARAMETER Seeds
    무작위 편집의 시드 목록. 더 많이 돌려 볼 때: -Seeds (1..30)

.PARAMETER Steps
    무작위 편집 한 번의 단계 수

.PARAMETER Cases
    지정한 이름의 검사만 실행한다. 생략하면 기존 검사와 회귀 검사를 모두 실행한다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/memo/Test-MemoEditor.ps1

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/memo/Test-MemoEditor.ps1 -KnownBugs
#>
#Requires -Version 7.0
[CmdletBinding()]
param([switch]$KnownBugs, [int[]]$Seeds = @(20261025, 7, 4242, 5001, 5012), [int]$Steps = 150, [string[]]$Cases = @())

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'MemoText.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'MemoEditor.psm1') -Force -DisableNameChecking
$em = Get-Module MemoEditor
$test = New-WtTestData 'memo-editor'

if (-not (Test-WtTestWpf)) {
    Write-Host 'SKIP 메모 편집기 (Windows STA에서만)'
    Remove-WtTestData $test
    return
}

# ---- 알려진 버그 · 결과 세기 ---------------------------------------------------------------------

$bugList = @()

$script:edPass = 0
$script:edContract = 0
$script:edSkip = [System.Collections.Generic.List[string]]::new()
$script:edFail = [System.Collections.Generic.List[string]]::new()
$script:edErrors = [System.Collections.Generic.List[string]]::new()

function Assert-Ed([string]$Name, [bool]$Ok, $Detail = '') {
    if ($script:edErrors.Count) {
        $Ok = $false
        $Detail = "$Detail / 오류 창: $($script:edErrors -join ' | ')"
        $script:edErrors.Clear()
    }
    if ($Ok) { $script:edPass++; Write-Host "PASS $Name"; return }
    $script:edFail.Add("$Name $Detail")
    Write-Host "FAIL $Name $Detail" -ForegroundColor Red
}

# 검사 하나. 예외가 나도 실패로 적고 다음 검사로 간다. -Bug는 알려진 버그 검사(기본은 건너뜀)
function Invoke-EdCase([string]$Name, [scriptblock]$Body, [string]$Bug = '') {
    if ($Cases.Count -and $Name -notin $Cases) { return }
    if ($Bug -and -not $KnownBugs -and $bugList -contains $Bug) {
        $script:edSkip.Add("$Bug ($Name)")
        Write-Host "SKIP 알려진 버그 $Bug : $Name" -ForegroundColor Yellow
        return
    }
    try { & $Body }
    catch { Assert-Ed $Name $false "예외: $($_.Exception.Message) @ $($_.InvocationInfo.PositionMessage)" }
}

# ---- 문서 약속 -----------------------------------------------------------------------------------

function Get-EdUnitSig($Unit) { '{0}-{1} {2} d{3} [{4}]' -f $Unit.Start, $Unit.End, $Unit.Kind, $Unit.Depth, $Unit.Text }

function Get-EdContractProblems($Ed) {
    $bad = [System.Collections.Generic.List[string]]::new()
    if ($Ed.Mode -ne 'live') { return , $bad }
    $units = $Ed.Units
    $secs = $Ed.Sections
    $isl = $Ed.Island
    if ($units.Count -ne $secs.Count) { $bad.Add("Units $($units.Count) ≠ Sections $($secs.Count)") }
    if ($Ed.Rendered -lt 0 -or $Ed.Rendered -gt $units.Count) { $bad.Add("Rendered $($Ed.Rendered) (Units $($units.Count))") }
    $want = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt [Math]::Min($Ed.Rendered, $secs.Count); $i++) {
        if ($isl -and $i -eq $isl.First) { $want.Add($isl.Holder) }
        if ($isl -and $i -ge $isl.First -and $i -le $isl.Last) { continue }
        $want.Add($secs[$i])
    }
    if ($isl -and $isl.First -ge $Ed.Rendered) { $want.Add($isl.Holder) }
    $blocks = @($Ed.Live.Document.Blocks)
    if ($blocks.Count -ne $want.Count) { $bad.Add("Blocks $($blocks.Count)개, 기대 $($want.Count)개") }
    else {
        for ($i = 0; $i -lt $blocks.Count; $i++) {
            if (-not [object]::ReferenceEquals($blocks[$i], $want[$i])) { $bad.Add("Blocks[$i] 차례가 다름"); break }
        }
    }
    for ($i = 0; $i -lt [Math]::Min($Ed.Rendered, $secs.Count); $i++) {
        if (-not $secs[$i] -or -not [object]::ReferenceEquals($secs[$i].Tag, $units[$i])) { $bad.Add("Sections[$i].Tag ≠ Units[$i]"); break }
    }
    # 커서가 선 빈 목록 항목 줄(섬의 Pad)은 편집기가 글이 있는 항목으로 보고 나눈다(폭 없는 공백을 붙여서). 같은 방법으로 다시 나눠 견준다
    $all = [string[]]@($Ed.Lines)
    $padChar = [string][char]0x200B
    if ($isl -and $isl.Pad -ge 0 -and $isl.Pad -lt $all.Count) { $all[$isl.Pad] += $padChar }
    $fresh = Get-WtMarkdownUnits ($all -join "`n")   # 배열 하나로 돌려준다 (@()로 감싸지 않는다)
    if ($null -eq $fresh) { $fresh = @() }
    $a = @($fresh | ForEach-Object { (Get-EdUnitSig $_).Replace($padChar, '') })
    $b = @($units | ForEach-Object { Get-EdUnitSig $_ })
    if (($a -join "`n") -cne ($b -join "`n")) {
        $k = 0
        while ($k -lt $a.Count -and $k -lt $b.Count -and $a[$k] -ceq $b[$k]) { $k++ }
        $bad.Add("다시 나눈 단위와 다름(#$k): 다시 나눔 $(if ($k -lt $a.Count) { $a[$k] } else { '(없음)' }) / 편집기 $(if ($k -lt $b.Count) { $b[$k] } else { '(없음)' }) (개수 $($a.Count)/$($b.Count))")
    }
    if ($isl) {
        # 섬 자리 블록에는 섬 판이, 그 판 안에는 섬 상자와 표지 보기가 늘 들어 있다
        if (-not [object]::ReferenceEquals($isl.Holder.Child, $Ed.IslandPanel) -or -not [object]::ReferenceEquals($Ed.IslandBox.Parent, $Ed.IslandPanel)) { $bad.Add('섬 자리에 섬 상자가 없음') }
        # 항목 섬(앞머리를 섬이 따로 듦): 한 줄짜리 목록 항목 하나만 덮고 표지 보기가 보인다. 원문 섬이면 표지 보기는 숨는다
        if ($isl.Prefix) {
            if ($isl.First -ne $isl.Last -or $isl.End - $isl.Start -ne 1 -or $units[$isl.First].Kind -ne 'list-item') { $bad.Add("항목 섬이 목록 항목 하나가 아님 ($($isl.First)..$($isl.Last))") }
            if (-not $isl.Original.StartsWith([string]$isl.Prefix, [StringComparison]::Ordinal)) { $bad.Add("항목 섬 앞머리 [$($isl.Prefix)] ≠ 그 줄 [$($isl.Original)]") }
            if ($Ed.IslandMarker.Visibility -ne 'Visible') { $bad.Add('항목 섬인데 표지 보기가 숨음') }
        } elseif ($Ed.IslandMarker.Visibility -ne 'Collapsed') { $bad.Add('원문 섬인데 표지 보기가 보임') }
        if ($isl.Start -lt 0 -or $isl.End -gt $Ed.Lines.Count -or $isl.Start -ge $isl.End) { $bad.Add("섬 범위 $($isl.Start)..$($isl.End) (줄 $($Ed.Lines.Count))") }
        else {
            $orig = @($Ed.Lines.GetRange($isl.Start, $isl.End - $isl.Start)) -join "`r`n"
            if ($orig -cne $isl.Original) { $bad.Add('섬 Original ≠ 그 줄들') }
        }
        $first = 0
        while ($first -lt $units.Count -and $units[$first].End -le $isl.Start) { $first++ }
        $last = $first - 1
        while ($last + 1 -lt $units.Count -and $units[$last + 1].Start -lt $isl.End) { $last++ }
        if ($first -ne $isl.First -or $last -ne $isl.Last) { $bad.Add("섬 First..Last $($isl.First)..$($isl.Last), 기대 $first..$last") }
    }
    , $bad
}

# 문서 약속 검사. 통과는 세기만 하고(줄이 너무 많아져서) 실패만 찍는다
function Test-EdContract($Ed, [string]$Where) {
    $bad = Get-EdContractProblems $Ed
    $script:edContract++
    if ($bad.Count) { Assert-Ed "문서 약속: $Where" $false ($bad -join '; ') }
    $bad.Count -eq 0
}

# 문서 약속 자체가 검사 대상일 때 (PASS · FAIL을 찍는다)
function Assert-EdContract($Ed, [string]$Name) {
    $bad = Get-EdContractProblems $Ed
    $script:edContract++
    Assert-Ed $Name ($bad.Count -eq 0) ($bad -join '; ')
}

# ---- 시험 창 · 편집기 ------------------------------------------------------------------------------

# 오류 창 대신 콘솔에 찍고 모은다. 편집기 · 마크다운 · 공통 UI 모듈 안에서 부르는 이름을 모두 바꿔 끼운다
$errSink = $script:edErrors
$patched = @('MemoEditor', 'Markdown', 'Ui')
$origUi = & (Get-Module Ui) { @{ Error = ${function:Show-WtError}; Message = ${function:Show-WtMessage} } }
foreach ($name in $patched) {
    & (Get-Module $name) {
        param($sink)
        $script:testErrSink = $sink
        function script:Show-WtError { param($ErrorRecord, $Where) $m = "[$Where] $ErrorRecord"; $script:testErrSink.Add($m); Write-Host "오류(검사): $m" -ForegroundColor Red }
        function script:Show-WtMessage { param($Text, $Title, $Icon) $script:testErrSink.Add("메시지: $Text"); Write-Host "메시지(검사): $Text" -ForegroundColor Red }
    } $errSink
}
$dispatcher = [System.Windows.Threading.Dispatcher]::CurrentDispatcher
$onUnhandled = [System.Windows.Threading.DispatcherUnhandledExceptionEventHandler] {
    param($s, $e)
    $errSink.Add("처리 안 된 예외: $($e.Exception.Message)")
    Write-Host "처리 안 된 예외(검사): $($e.Exception.Message)" -ForegroundColor Red
    $e.Handled = $true
}
$dispatcher.add_UnhandledException($onUnhandled)

$win = [System.Windows.Controls.Border]::new()
$win.Width = 900; $win.Height = 700
$sourceParams = [System.Windows.Interop.HwndSourceParameters]::new('MemoEditor test')
$sourceParams.Width = 900; $sourceParams.Height = 700; $sourceParams.WindowStyle = 0
$testSource = [System.Windows.Interop.HwndSource]::new($sourceParams)
$testSource.RootVisual = $win
$edHost = [System.Windows.Controls.Grid]::new()
$edHost.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
$edHost.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
$win.Child = $edHost

function New-EdEditor([switch]$AsIs) {
    $x = New-WtMemoEditor -OnChanged { param($one) $one.TestChanged++ } -OnLeave { param($one) $one.TestLeft++ }
    $x.TestChanged = 0
    $x.TestLeft = 0
    $script:edHost.Children.Clear()
    [void]$script:edHost.Children.Add($x.Root)
    $script:win.UpdateLayout()
    $x
}

# 디스패처를 잠깐 돌린다 (나눠 그리기 타이머가 돌 수 있게)
function Wait-EdUi([int]$Ms = 10) {
    $frame = [System.Windows.Threading.DispatcherFrame]::new()
    $t = [System.Windows.Threading.DispatcherTimer]::new([System.Windows.Threading.DispatcherPriority]::Normal)
    $t.Interval = [TimeSpan]::FromMilliseconds($Ms)
    $t.Tag = $frame
    $t.Add_Tick({ param($s, $e) $s.Stop(); $s.Tag.Continue = $false })
    $t.Start()
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

# 나눠 그리기가 끝날 때까지 돌린다. -Check면 사이사이 문서 약속을 본다
function Complete-EdRender($Ed, [switch]$Check, [string]$Where = '나눠 그리는 중') {
    # 확인하는 것은 「멈추지 않고 끝까지 그린다」다. 걸린 시간은 PC · 프로세스 상태(전체 검사 안에서는 두 배 가까이)에 따라 달라
    # 벽시계 한도 대신 15초 동안 한 단위도 더 못 그리면 멈춘 것으로 본다(11-17: 혼자 30초 · 전체 검사 안 60초 넘나듦). 5분은 무한 루프 막이
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $ok = $true
    $last = $Ed.Rendered; $lastAt = 0
    while ($Ed.Rendered -lt $Ed.Units.Count -and $sw.ElapsedMilliseconds - $lastAt -lt 15000 -and $sw.ElapsedMilliseconds -lt 300000) {
        Wait-EdUi 10
        # 검사 타이머(Normal)가 그리기(Background)보다 먼저 돌아오면 같은 우선순위까지 처리할 기회를 준다.
        # 그리기를 직접 부르지 않는다. 진행이 없는 차례도 문서 약속을 검사하고 위의 정지 한도는 그대로 둔다.
        if ($Ed.Rendered -eq $last) {
            try {
                [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::Background,
                    [Threading.CancellationToken]::None, [TimeSpan]::FromMilliseconds(250))
            } catch [TimeoutException] { }
        }
        if ($Check -and $ok) { $ok = Test-EdContract $Ed $Where }
        if ($Ed.Rendered -ne $last) { $last = $Ed.Rendered; $lastAt = $sw.ElapsedMilliseconds }
    }
    $Ed.Live.UpdateLayout()
    $Ed.Rendered -ge $Ed.Units.Count
}

function Set-EdText($Ed, [string]$Text) {
    $null = Set-WtMemoEditorText $Ed $Text
    [void](Complete-EdRender $Ed)
}

function Get-EdText($Ed) { ([string](Get-WtMemoEditorText $Ed)).Replace("`r`n", "`n") }
function Get-EdLines($Ed) { @((Get-EdText $Ed) -split "`n") }
function Join-EdLines([string[]]$Lines) { $Lines -join "`n" }

# 키 하나: PreviewKeyDown → 처리 안 됐으면 KeyDown. 받는 곳은 지금 고치는 칸(섬 · 원문 칸)
function Get-EdBox($Ed) { if ($Ed.Mode -eq 'source') { $Ed.Source } else { $Ed.IslandBox } }
function Send-EdKey($Ed, [string]$Key, [int]$Times = 1) {
    $src = [System.Windows.PresentationSource]::FromVisual($script:win)
    for ($n = 0; $n -lt $Times; $n++) {
        Wait-EdModifiers
        $target = Get-EdBox $Ed
        $handled = $false
        $enter = $Key -in 'Return', 'Enter'
        $space = $Key -eq 'Space'
        # Enter · 스페이스는 PreviewKeyDown만 올린다. 시험 창에서 TextBox의 KeyDown은 처리됨으로만 표시하고 글을 바로 넣지 않아서.
        # 실제 TextBox도 스페이스는 KeyDown에서 넣고 PreviewTextInput을 올리지 않는다(11-24 노트북) — 그래서 Send-EdText ' '가 아니라 이 길로 친다
        $events = if ($enter -or $space) { @([System.Windows.Input.Keyboard]::PreviewKeyDownEvent) } else { @([System.Windows.Input.Keyboard]::PreviewKeyDownEvent, [System.Windows.Input.Keyboard]::KeyDownEvent) }
        foreach ($ev in $events) {
            $a = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $src, 0, [System.Windows.Input.Key]$Key)
            $a.RoutedEvent = $ev
            $target.RaiseEvent($a)
            if ($a.Handled) { $handled = $true; break }
        }
        # 편집기가 처리하지 않은 Enter는 TextBox가 줄을 바꾼다. 그 일을 직접 한다
        if (-not $handled -and $enter) {
            $i = $target.SelectionStart
            $target.SelectedText = "`r`n"
            $target.Select($i + 2, 0)
        }
        if (-not $handled -and $space) {
            $i = $target.SelectionStart
            $target.SelectedText = ' '
            $target.Select($i + 1, 0)
        }
        Sync-EdUi
    }
}

# 편집기는 수정키를 실제 키보드(Keyboard.Modifiers)에서 읽는다. 검사 중에 누가 Ctrl · Alt · Shift를 누르고 있으면 뗄 때까지 기다린다
function Wait-EdModifiers {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while ([int][System.Windows.Input.Keyboard]::Modifiers -ne 0 -and $sw.ElapsedMilliseconds -lt 3000) { Wait-EdUi 50 }
    if ($sw.ElapsedMilliseconds -ge 3000) { Write-Host "  (수정키가 눌린 채로 보임: $([System.Windows.Input.Keyboard]::Modifiers))" -ForegroundColor Yellow }
}

# 쌓인 일(스크롤 맞추기 BringIntoView 등)을 처리한다. 실제로는 키와 키 사이에 디스패처가 돈다
function Sync-EdUi {
    [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([System.Action] {}, [System.Windows.Threading.DispatcherPriority]::Background)
}

# 실제 순서: PreviewTextInputStart → PreviewTextInput → 처리 안 됐으면 TextInput (TextBox가 넣는다)
function Send-EdText($Ed, [string]$Text) {
    $target = Get-EdBox $Ed
    $tc = [System.Windows.Input.TextComposition]::new([System.Windows.Input.InputManager]::Current, $target, $Text)
    $start = [System.Windows.Input.TextCompositionEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $tc)
    $start.RoutedEvent = [System.Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent
    $target.RaiseEvent($start)
    foreach ($ev in [System.Windows.Input.TextCompositionManager]::PreviewTextInputEvent, [System.Windows.Input.TextCompositionManager]::TextInputEvent) {
        $tc = [System.Windows.Input.TextComposition]::new([System.Windows.Input.InputManager]::Current, $target, $Text)
        $a = [System.Windows.Input.TextCompositionEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $tc)
        $a.RoutedEvent = $ev
        $target.RaiseEvent($a)
        if ($a.Handled) { break }
    }
}

# 수정키가 붙은 키: 키 처리기(Invoke-WtMemoIslandKey · Invoke-WtMemoBoxKey)가 그 키에서 부르는 것을 그대로 부른다
function Invoke-EdCommand($Ed, [string]$Name) {
    & $script:em {
        param($x, $cmd, $box)
        switch ($cmd) {
            'Ctrl+B' { [void](Invoke-WtMemoBoxEdit $box (Get-WtMemoWrapEdit (Get-WtMemoBoxState $box) '**')) }
            'Ctrl+I' { [void](Invoke-WtMemoBoxEdit $box (Get-WtMemoWrapEdit (Get-WtMemoBoxState $box) '*')) }
            'Ctrl+L' { [void](Invoke-WtMemoBoxEdit $box (Get-WtMemoTaskEdit (Get-WtMemoBoxState $box))) }
            'Shift+Tab' { [void](Invoke-WtMemoIndentKey $box $true) }
            'Alt+Up' { $b2 = Expand-WtMemoIslandFor $box 'Up'; [void](Invoke-WtMemoBoxEdit $b2 (Get-WtMemoMoveLinesEdit (Get-WtMemoBoxState $b2) -Up)) }
            'Alt+Down' { $b2 = Expand-WtMemoIslandFor $box 'Down'; [void](Invoke-WtMemoBoxEdit $b2 (Get-WtMemoMoveLinesEdit (Get-WtMemoBoxState $b2))) }
            'Ctrl+A' {
                # Invoke-WtMemoIslandKey의 'A' 그대로
                $x.Busy++
                try { Close-WtMemoIsland $x } finally { $x.Busy-- }
                $l = $x.Lines.Count - 1
                Open-WtMemoIsland $x 0 $x.Lines.Count 0 0 $l $x.Lines[$l].Length
            }
            'Ctrl+Z' { Invoke-WtMemoUndo $x }
            'Ctrl+Y' { Invoke-WtMemoRedo $x }
            'Ctrl+Home' { [void](Move-WtMemoIsland $x Home) }
            'Ctrl+End' { [void](Move-WtMemoIsland $x End) }
            'Shift+Up' { [void](Move-WtMemoIsland $x Up -Extend) }
            'Shift+Down' { [void](Move-WtMemoIsland $x Down -Extend) }
            'PageDown*' { [void](Move-WtMemoIslandPage $x 1) }   # PageDown 키 대신 (알려진 버그 pagedown-key)
            default { throw "모르는 명령: $cmd" }
        }
    } $Ed $Name (Get-EdBox $Ed)
    Sync-EdUi
}

function Open-EdAt($Ed, [int]$Line, [int]$Col) { & $script:em { param($x, $l, $c) Open-WtMemoIslandAt $x $l $c } $Ed $Line $Col }
function Close-Ed($Ed) { & $script:em { param($x) Close-WtMemoIsland $x } $Ed }
function Get-EdCaret($Ed) {
    $c = & $script:em { param($x) if ($x.Island) { Get-WtMemoIslandCaret $x } else { $x.Caret } } $Ed
    '{0}:{1}' -f $c.Line, $c.Col
}
# 섬 안 커서를 줄 · 칸으로 옮긴다
function Set-EdCaret($Ed, [int]$Line, [int]$Col) {
    $i = & $script:em { param($x, $l, $c) Get-WtMemoIslandIndex $x $l $c } $Ed $Line $Col
    $Ed.IslandBox.Select($i, 0)
}
# 섬 글꼴(스타일) 이름: Memo.Island · Memo.IslandH1..H6 · Memo.IslandCode
function Get-EdIslandStyle($Ed) {
    foreach ($n in @('Memo.Island', 'Memo.IslandCode') + @(1..6 | ForEach-Object { "Memo.IslandH$_" })) {
        if ([object]::ReferenceEquals($Ed.IslandBox.Style, $script:edHost.FindResource($n))) { return $n }
    }
    '(모름)'
}
# 섬에서 한글 조합이 시작 · 끝난 것처럼 알린다 (입력기 없이 TextCompositionManager 이벤트만 올린다)
function Send-EdComposition($Ed, [ValidateSet('Start', 'End')][string]$Stage, [string]$Text = '') {
    $box = $Ed.IslandBox
    $ev = if ($Stage -eq 'Start') { [System.Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent } else { [System.Windows.Input.TextCompositionManager]::PreviewTextInputEvent }
    $tc = [System.Windows.Input.TextComposition]::new([System.Windows.Input.InputManager]::Current, $box, $Text)
    $a = [System.Windows.Input.TextCompositionEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $tc)
    $a.RoutedEvent = $ev
    $box.RaiseEvent($a)
}
# 실행 취소 단위를 끊는다 (사용자가 쉬었다 치는 것처럼)
function Suspend-EdTyping($Ed) { $Ed.LastEdit = [datetime]::MinValue }
# 왼쪽 단추를 누른 채 움직인 MouseEventArgs 흉내. GetPosition은 묻는 요소와 상관없이 $X, $Y를 돌려준다
function New-EdMouseMove([double]$X, [double]$Y) {
    $o = [pscustomobject]@{ LeftButton = 'Pressed'; Point = [System.Windows.Point]::new($X, $Y) }
    $o | Add-Member ScriptMethod GetPosition { param($el) $this.Point }
    $o
}
function Send-EdMouseMove($Ed, [double]$X, [double]$Y) { & $script:em { param($s, $e) Invoke-WtMemoLiveMouseMove $s $e } $Ed.Live (New-EdMouseMove $X $Y) }

# 그린 글에서 $Needle이 든 Run을 문서 차례로 찾는다. 표는 가로 스크롤 칸 안 문서라서 그 블록 자리에서 안으로 들어간다.
# @{ Box(그 문서를 가진 상자); Pointer(Run 시작); Index(Run 안 자리) }
function Find-EdText($Box, [string]$Needle) {
    $tp = $Box.Document.ContentStart
    while ($tp) {
        $ctx = $tp.GetPointerContext('Forward')
        if ($ctx -eq 'Text') {
            $k = $tp.GetTextInRun('Forward').IndexOf($Needle, [StringComparison]::Ordinal)
            if ($k -ge 0) { return @{ Box = $Box; Pointer = $tp; Index = $k } }
        } elseif ($ctx -eq 'ElementStart') {
            $inner = Get-WtMarkdownTableView $tp.GetAdjacentElement('Forward')
            if ($inner) { $found = Find-EdText $inner $Needle; if ($found) { return $found } }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    $null
}
# 그린 글에서 $Needle의 $Index번째 글자 왼쪽 끝 + 1px (보기 좌표. 표 칸 안 글은 가로로 옮긴 만큼 따라간 좌표)
function Get-EdPoint($View, [string]$Needle, [int]$Index = 0) {
    $View.UpdateLayout()
    $found = Find-EdText $View $Needle
    if (-not $found) { throw "그린 글에서 '$Needle'을 찾지 못했습니다" }
    $r = $found.Pointer.GetPositionAtOffset($found.Index + $Index).GetCharacterRect('Forward')
    $p = [System.Windows.Point]::new($r.X + 1, $r.Y + $r.Height / 2)
    if (-not [object]::ReferenceEquals($found.Box, $View)) { $p = $found.Box.TranslatePoint($p, $View) }
    $p
}
# 보기 문서의 요소를 차례로 모은다(표 칸 안 문서까지)
function Get-EdElements($Box) {
    $tp = $Box.Document.ContentStart
    while ($tp) {
        if ($tp.GetPointerContext('Forward') -eq 'ElementStart') {
            $element = $tp.GetAdjacentElement('Forward')
            $element
            $inner = Get-WtMarkdownTableView $element
            if ($inner) { Get-EdElements $inner }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
}
function Find-EdHit($Ed, [string]$Needle, [int]$Index = 0) {
    $pt = Get-EdPoint $Ed.Live $Needle $Index
    $h = & $script:em { param($x, $p) Find-WtMemoLiveHit $x $p } $Ed $pt
    if (-not $h) { return '(없음)' }
    '{0}:{1}' -f $h.Line, $h.Col
}

# 보기 문서에서 할 일 체크 표시(Hyperlink, Tag.State)를 찾는다. $Line은 그릴 때 줄 번호(1부터)
function Find-EdTaskLink($View, [int]$Line) {
    $tp = $View.Document.ContentStart
    while ($tp) {
        if ($tp.GetPointerContext('Forward') -eq 'ElementStart') {
            $el = $tp.GetAdjacentElement('Forward')
            if ($el -is [System.Windows.Documents.Hyperlink] -and $el.Tag -is [hashtable] -and $el.Tag.ContainsKey('State') -and $el.Tag.Line -eq $Line) { return $el }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    $null
}
function Invoke-EdTaskClick($View, [int]$Line) {
    $h = Find-EdTaskLink $View $Line
    if (-not $h) { throw "할 일 체크 표시를 찾지 못했습니다 (줄 $Line)" }
    Assert-EdInputPath $View $h.Inlines.FirstInline $h "체크 줄 $Line"
    $h.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Documents.Hyperlink]::ClickEvent, $h))
}
# 실시간 보기에서 원문이 $UnitText인 단위의 할 일 체크 표시를 누른다 (그릴 때 줄 번호와 상관없이)
function Invoke-EdTaskClickOf($Ed, [string]$UnitText) {
    $sec = @($Ed.Sections | Where-Object { $_ -and $_.Tag.Text -ceq $UnitText })[0]
    if (-not $sec) { throw "단위를 찾지 못했습니다 ($UnitText)" }
    $tp = $sec.ContentStart
    while ($tp -and $tp.CompareTo($sec.ContentEnd) -lt 0) {
        if ($tp.GetPointerContext('Forward') -eq 'ElementStart') {
            $el = $tp.GetAdjacentElement('Forward')
            if ($el -is [System.Windows.Documents.Hyperlink] -and $el.Tag -is [hashtable] -and $el.Tag.ContainsKey('State')) {
                Assert-EdInputPath $Ed.Live $el.Inlines.FirstInline $el '다시 그린 체크 줄'
                $el.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Documents.Hyperlink]::ClickEvent, $el))
                return
            }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    throw "할 일 체크 표시를 찾지 못했습니다 ($UnitText)"
}

function Assert-EdInputPath($View, $Element, $Target, [string]$Name) {
    $route = Test-WtTestInputPath -View $View -Element $Element -Target $Target -BringIntoView -ClickThrough {
        param($hit, $view)
        & $script:em { param($el, $stop) Test-WtMemoClickThrough $el $stop } $hit $view
    }
    Assert-Ed "숨김 좌표 경로: $Name" $route.Ok $route.Path
}

# ---- 검사 글 ---------------------------------------------------------------------------------------

$sample = @(
    '# 제목 하나'                                       # 0  heading
    ''
    '첫 문단 **굵게** 와 [링크](https://example.com) 글.'  # 2  para (2..3)
    '둘째 줄'
    ''
    '- 항목 1'                                          # 5  list-item
    '- 항목 2'                                          # 6
    '  - 안쪽 2-1'                                      # 7  depth 1
    '  - 안쪽 2-2'                                      # 8  depth 1
    '- 항목 3'                                          # 9
    ''
    '```powershell'                                     # 11 code (11..13)
    'Get-Date'
    '```'
    ''
    '| 이름 | 값 |'                                     # 15 table (15..17)
    '|---|---|'
    '| 1 | 2 |'
    ''
    '> [!note] 콜아웃'                                  # 19 callout (19..20)
    '> 안의 글'
    ''
    '- [ ] 할 일'                                       # 22 list-item (task)
    '- [x] 끝난 일'                                     # 23
    ''
    '끝 문단'                                           # 25 para
)
$sampleText = Join-EdLines $sample

# 긴 글: 마디 하나에 단위 7개(제목 · 문단 · 목록 3 · 코드 · 할 일)
$long = [System.Collections.Generic.List[string]]::new()
for ($k = 1; $k -le 80; $k++) {
    $long.AddRange([string[]]@("## 마디 $k", '', "문단 $k 첫 줄", '둘째 줄', '', "- 가 $k", "- 나 $k", "  - 안 $k", '', '```', "code $k", '```', '', "- [ ] 할 일 $k", ''))
}
$longText = Join-EdLines $long

try {
    $win.Measure([System.Windows.Size]::new(900, 700))
    $win.Arrange([System.Windows.Rect]::new(0, 0, 900, 700))

    Invoke-EdCase 'Sublist-Return' {
        $ed = New-EdEditor
        Set-EdText $ed '3. 상위'
        Open-EdAt $ed 0 5
        Send-EdKey $ed Return; Send-EdKey $ed Tab
        Send-EdText $ed '*'; Sync-EdUi; Send-EdKey $ed Space
        Send-EdText $ed '자식'; Sync-EdUi
        Assert-Ed '번호 하위에서 별표와 공백을 치면 글머리표로 교체' (
            (Get-EdText $ed) -ceq "3. 상위`n   * 자식" -and $ed.Island.Prefix -ceq '   * ') (Get-EdText $ed)
        Send-EdKey $ed Return; Invoke-EdCommand $ed 'Shift+Tab'
        Assert-Ed '빈 글머리표를 밖으로 내면 부모 다음 번호' ((Get-EdText $ed) -ceq "3. 상위`n   * 자식`n4. " -and $ed.Island.Prefix -ceq '4. ') (Get-EdText $ed)
        Set-EdText $ed "3. 상위`n   1. 하위"
        Open-EdAt $ed 1 8; Send-EdKey $ed Return; Invoke-EdCommand $ed 'Shift+Tab'
        Assert-Ed '번호 하위 Enter 뒤 Shift+Tab은 부모 다음 번호로' ((Get-EdText $ed) -ceq "3. 상위`n   1. 하위`n4. ") (Get-EdText $ed)
    }
    Invoke-EdCase 'Sublist-Outline' {
        $ed = New-EdEditor
        $original = "1. 상위`n   1. 같은 글`n      1. 안쪽`n   2. 하위`n2. 다음`n   1. 같은 글"
        Set-EdText $ed $original
        try {
            Set-WtSetting 'memo.numberStyle' 'outline'
            [void](Complete-EdRender $ed)
            $labels = @(foreach ($s in $ed.Sections) { [string]$s.Blocks.FirstBlock.Tag }) -join '|'
            Assert-Ed '단계 번호: 부모가 다른 같은 글과 손자 번호를 구분' ($labels -ceq '|1.1 |1.1.1 |1.2 ||2.1 ') $labels
            Open-EdAt $ed 1 6
            Assert-Ed '단계 번호: 고칠 때 표지는 유지하고 원문에 넣지 않는다' (
                $ed.IslandMarker.Tag.Para.Inlines.FirstInline.Text -ceq '1.1 ' -and $ed.IslandBox.Text -ceq '같은 글' -and (Get-EdText $ed) -ceq $original)
            Close-Ed $ed
            Set-WtMemoEditorMode $ed 'read'
            $shown = [Windows.Documents.TextRange]::new($ed.View.Document.ContentStart, $ed.View.Document.ContentEnd).Text
            Assert-Ed '단계 번호: 읽기에도 같은 번호' ($shown.Contains('1.1 같은 글') -and $shown.Contains('1.1.1 안쪽') -and $shown.Contains('2.1 같은 글')) $shown
            Set-EdText $ed "1. 가`n   1. 나`n3. 다`n   1. 라"
            $skipped = [Windows.Documents.TextRange]::new($ed.View.Document.ContentStart, $ed.View.Document.ContentEnd).Text
            Assert-Ed '단계 번호: 건너뛴 부모 번호를 임의로 바꾸지 않는다' ($skipped.Contains('3. 다') -and $skipped.Contains('3.1 라')) $skipped
            Set-WtMemoEditorMode $ed 'live'
            Set-EdText $ed "1. 상위`n   1. 1차 점검"
            $numberClick = Find-EdHit $ed '1차 점검' 1
            Assert-Ed '단계 번호: 숫자로 시작하는 글을 눌러도 표지에 걸리지 않는다' ($numberClick -ceq '1:7') $numberClick
            Set-EdText $ed $original
            Set-WtMemoEditorMode $ed 'read'
            Set-WtSetting 'memo.numberStyle' 'plain'
            Assert-Ed '단계 번호: 원래 표시로 즉시 돌아가도 원문 유지' (
                -not [Windows.Documents.TextRange]::new($ed.View.Document.ContentStart, $ed.View.Document.ContentEnd).Text.Contains('1.1 같은 글') -and (Get-EdText $ed) -ceq $original)
        } finally { Set-WtSetting 'memo.numberStyle' 'plain' }
    }
    Invoke-EdCase 'MemoBody-Spacing' {
        $ed = New-EdEditor
        try {
            Set-EdText $ed "가`n`n나"
            Set-WtSetting 'ui.bodyLine' 'l'; Set-WtSetting 'ui.paragraphGap' 's'; Set-WtSetting 'ui.bodyWidth' 'l'
            [void](Complete-EdRender $ed)
            Assert-Ed '메모 간격: 그린 문단 · 빈 줄 · 글 폭 · 원문 일치' (
                $ed.Sections[0].Blocks.FirstBlock.Margin.Bottom -eq 4 -and (Get-WtFontSize 'BodyLine') -eq 28 -and
                $ed.Body.LayoutTransform.ScaleX -eq 1.04 -and (Get-EdText $ed) -ceq "가`n`n나")
            Set-EdText $ed '앞 문단'
            Open-EdAt $ed 0 4
            Send-EdKey $ed Return
            $win.UpdateLayout()
            $gap = $ed.Sections[0].Blocks.LastBlock.Margin.Bottom
            Assert-Ed '메모 개행: 마지막 본문과 새 빈 칸 사이에 문단 여백이 겹치지 않는다' (
                $gap -eq 0 -and $ed.Island.Start -eq 1 -and [Windows.Controls.TextBlock]::GetLineHeight($ed.IslandBox) -eq 28) "간격 $gap / $(Get-EdCaret $ed)"
        } finally { foreach ($key in 'ui.bodyLine','ui.paragraphGap','ui.bodyWidth') { Set-WtSetting $key 'm' } }
    }
    Invoke-EdCase 'MemoImage-Paste' {
        $ed = New-EdEditor
        & $em {
            $script:oldImage = ${function:Get-WtMemoClipboardImage}; $script:oldModifiers = ${function:Get-WtMemoEditorModifiers}
            function script:Get-WtMemoClipboardImage {
                [Windows.Media.Imaging.BitmapSource]::Create(2, 2, 96, 96, [Windows.Media.PixelFormats]::Bgra32, $null, [byte[]]::new(16), 8)
            }
            function script:Get-WtMemoEditorModifiers { [Windows.Input.ModifierKeys]::Control }
        }
        try {
            Set-EdText $ed '대상'
            Open-EdAt $ed 0 0
            $ed.IslandBox.SelectAll()
            Send-EdKey $ed V
            $link = Get-EdText $ed
            $isLink = $link -cmatch '^!\[그림\]\((memo-images/[0-9-]+\.png)\)$'
            $exists = $isLink -and [IO.File]::Exists((Join-Path $test.Data $Matches[1]))
            Assert-Ed '메모 그림: Ctrl+V로 임시 데이터 폴더에 PNG와 상대 링크 저장' $exists $link
            $pngBytes = [IO.File]::ReadAllBytes((Join-Path $test.Data $Matches[1]))
            $fromData = & $em {
                param($bytes)
                $data = [Windows.DataObject]::new()
                $data.SetData('PNG', $bytes)
                $a = & $script:oldImage $data
                $data.SetData('PNG', [IO.MemoryStream]::new($bytes, $false))
                $b = & $script:oldImage $data
                $data.SetImage($a)
                $data.SetData('PNG', [byte[]]@(0, 1, 2))
                $c = & $script:oldImage $data
                $data.SetText('가짜 표')
                $d = & $script:oldImage $data
                $files = [Windows.DataObject]::new()
                $files.SetData([Windows.DataFormats]::FileDrop, [string[]]@('C:\가짜 그림\확인.png'))
                $file = & $script:oldImage $files
                "$($a.PixelWidth)|$($b.PixelWidth)|$($c.PixelWidth)|$($null -eq $d)|$file"
            } $pngBytes
            Assert-Ed '메모 그림: 가짜 클립보드의 PNG 바이트 · 스트림 · 비트맵 대체 · 글 우선 · 파일' ($fromData -ceq '2|2|2|True|C:\가짜 그림\확인.png') $fromData
            Invoke-EdCommand $ed 'Ctrl+Z'
            Assert-Ed '메모 그림: 실행 취소 한 번으로 고른 글 복원' ((Get-EdText $ed) -ceq '대상') (Get-EdText $ed)
            Set-EdText $ed $link
            Set-WtMemoEditorMode $ed 'read'
            [void](Wait-WtWork -All -Milliseconds 3000)
            $picture = $ed.View.Document.Blocks.FirstBlock.Child.Child
            Assert-Ed '메모 그림: 읽기 보기에서 실제 이미지로 표시' ($picture -is [Windows.Controls.Image] -and $picture.Source.PixelWidth -eq 2) $ed.View.Tag.Error
            Set-WtMemoEditorMode $ed 'live'
            Set-EdText $ed ''; Open-EdAt $ed 0 0
            Send-EdKey $ed V; Sync-EdUi
            [void](Wait-WtWork -All -Milliseconds 3000)
            Assert-Ed '메모 그림: 빈 본문에 붙이면 그림이 바로 보이고 다음 줄에서 입력' (
                $ed.Island.Start -eq 1 -and $ed.Sections[0].Blocks.FirstBlock.Child.Child -is [Windows.Controls.Image]) (Get-EdText $ed)
            Set-WtMemoEditorMode $ed 'source'
            Set-EdText $ed ''
            & $em { function script:Get-WtMemoClipboardImage { 'C:\가짜 그림\확인.png' } }
            Send-EdKey $ed V
            Assert-Ed '메모 그림: 복사한 파일은 원래 그림에 연결' ((Get-EdText $ed) -ceq '![확인.png](<C:/가짜 그림/확인.png>)') (Get-EdText $ed)
        } finally {
            & $em { Set-Item function:script:Get-WtMemoClipboardImage $script:oldImage; Set-Item function:script:Get-WtMemoEditorModifiers $script:oldModifiers }
        }
    }
    Invoke-EdCase '링크 자동 완성' {
        $suggestions = & $em {
            $titles = @('', $null, 'DB') + @(foreach ($n in 1..35) { "점검 $n db" }) + @('DB 점검', 'DB 점검')
            @{
                Hits = @(Find-WtMemoSuggestTitles $titles ' db 점검 ')
                All = @(Find-WtMemoSuggestTitles $titles ' ')
                None = @(Find-WtMemoSuggestTitles $titles '없음')
                One = @(Find-WtMemoSuggestTitles $titles '점검 35')
            }
        }
        Assert-Ed '자동 완성: 뒤의 앞 일치와 중복을 먼저, 낱말 순서 무관, 30개까지' (
            $suggestions.Hits.Count -eq 30 -and ($suggestions.Hits[0..2] -join ',') -ceq 'DB 점검,DB 점검,점검 1 db' -and
            $suggestions.Hits[-1] -ceq '점검 28 db' -and $suggestions.All.Count -eq 30 -and $suggestions.All[0] -ceq 'DB' -and
            $suggestions.None.Count -eq 0 -and $suggestions.One.Count -eq 1 -and $suggestions.One[0] -ceq '점검 35 db')
    }

    Invoke-EdCase '인라인 코드 바탕' {
        $beforeColor = Get-WtSetting 'theme.color'
        try {
            $ed = New-EdEditor
            Set-EdText $ed '본문 `config.json`

> [!note] 안내
> 콜아웃 `config.json`'
            $findCode = {
                param($Blocks)
                foreach ($block in $Blocks) {
                    if ($block -is [System.Windows.Documents.Section]) { & $findCode $block.Blocks }
                    elseif ($block -is [System.Windows.Documents.Paragraph]) {
                        foreach ($inline in $block.Inlines) {
                            if ($inline -is [System.Windows.Documents.Run] -and $inline.Text -ceq 'config.json') { $inline }
                        }
                    }
                }
            }
            $codeRuns = @(& $findCode $ed.Live.Document.Blocks)
            $problems = @(foreach ($name in (Get-WtPalette).Keys) {
                Set-WtSetting 'theme.color' $name
                Sync-EdUi
                $colors = Get-WtThemeColors $name
                $tint = (Get-WtPalette)[$name].Tint
                if ($codeRuns.Count -ne 2 -or $colors['Code.InlineBg'] -cne $tint -or
                    (Get-WtContrast $colors['Text.Primary'] $colors['Code.InlineBg']) -lt 4.5 -or
                    @($codeRuns | Where-Object { $_.Background.Color.ToString() -cne ('#FF' + $tint.TrimStart('#')) }).Count -or
                    $colors['Code.Bg'] -cne $colors['Bg.Subtle']) { $name }
            })
            Assert-Ed '인라인 코드 바탕: 7색 T · 본문/콜아웃 반영 · 대비 4.5:1 · 블록 바탕 유지' (-not $problems) ($problems -join ', ')
        } finally { Set-WtSetting 'theme.color' $beforeColor }
    }

    # ---- 불러오기 · 돌려받기 ----
    Invoke-EdCase '불러오기' {
        $ed = New-EdEditor
        foreach ($nl in "`r`n", "`n") {
            $t = $sample -join $nl
            Set-EdText $ed $t
            $name = if ($nl -eq "`n") { '\n' } else { '\r\n' }
            Assert-Ed "편집기 불러오기($name): 글을 그대로 돌려준다" ((Get-WtMemoEditorText $ed) -ceq $t)
            Assert-Ed "편집기 불러오기($name): 단위 13개 · Section 13개 · 모두 그림" ($ed.Units.Count -eq 13 -and $ed.Sections.Count -eq 13 -and $ed.Rendered -eq 13 -and @($ed.Live.Document.Blocks).Count -eq 13) "($($ed.Units.Count)/$($ed.Rendered)/$(@($ed.Live.Document.Blocks).Count))"
            [void](Test-EdContract $ed "불러오기($name)")
        }
        $kinds = @($ed.Units | ForEach-Object { '{0}{1}' -f $_.Kind, $(if ($_.Depth) { $_.Depth } else { '' }) }) -join ','
        Assert-Ed '편집기 불러오기: 단위 종류 · 깊이' ($kinds -eq 'heading,para,list-item,list-item,list-item1,list-item1,list-item,code,table,callout,list-item,list-item,para') $kinds
        foreach ($t in '', 'a', "a`n", "`n`nb`n", "a`r`n`r`n") {
            Set-EdText $ed $t
            Assert-Ed "편집기 불러오기: 짧은 글 [$($t.Replace("`r", '\r').Replace("`n", '\n'))] 그대로" ((Get-WtMemoEditorText $ed) -ceq $t)
            [void](Test-EdContract $ed '짧은 글')
        }
        Assert-Ed '편집기 불러오기: OnChanged를 부르지 않는다' ($ed.TestChanged -eq 0) "$($ed.TestChanged)"
    }

    Invoke-EdCase '섬 읽기 전용' {
        $ed = New-EdEditor -AsIs
        Set-EdText $ed $sampleText
        Open-EdAt $ed 3 $sample[3].Length
        Send-EdText $ed 'X'
        Send-EdKey $ed Up
        Assert-Ed '편집기 섬: 섬에 글자가 들어가고 섬 안에서 커서가 움직인다 (보기의 읽기 전용을 물려받지 않는다)' (-not $ed.IslandBox.IsReadOnly -and (Get-EdLines $ed)[3] -ceq ($sample[3] + 'X') -and (Get-EdCaret $ed).StartsWith('2:')) "IsReadOnly=$($ed.IslandBox.IsReadOnly) 줄=[$((Get-EdLines $ed)[3])] 커서=$(Get-EdCaret $ed)"
    } -Bug 'island-readonly'

    # ---- 섬 열기 · 고치기 · 닫기 ----
    Invoke-EdCase '섬' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        $sec1 = $ed.Sections[1]
        Open-EdAt $ed 3 2
        [void](Test-EdContract $ed '섬 열기')
        Assert-Ed '편집기 섬: 줄이 든 단위 전체를 연다 (문단 2..3)' ($ed.Island.Start -eq 2 -and $ed.Island.End -eq 4 -and $ed.IslandBox.Text -ceq ($sample[2] + "`r`n" + $sample[3]) -and (Get-EdCaret $ed) -eq '3:2') "$($ed.Island.Start)..$($ed.Island.End) $(Get-EdCaret $ed)"
        Close-Ed $ed
        [void](Test-EdContract $ed '안 고치고 닫기')
        Assert-Ed '편집기 섬: 안 고치고 닫으면 그려 둔 Section을 그대로 돌려놓는다' ([object]::ReferenceEquals($ed.Sections[1], $sec1) -and (Get-EdText $ed) -ceq $sampleText -and $ed.TestChanged -eq 0)

        Open-EdAt $ed 3 $sample[3].Length
        Send-EdText $ed 'X'
        $want = $sample.Clone(); $want[3] += 'X'
        Assert-Ed '편집기 섬: 섬을 연 채로도 글 전체에 고친 것이 보인다' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and $ed.TestChanged -eq 1) "$($ed.TestChanged)"
        [void](Test-EdContract $ed '섬에서 고침')
        Close-Ed $ed
        [void](Test-EdContract $ed '고치고 닫기')
        Assert-Ed '편집기 섬: 고치고 닫으면 줄 목록 · 단위가 바뀐다' ((Join-EdLines @($ed.Lines)) -ceq (Join-EdLines $want) -and $ed.Units[1].Text -ceq ($want[2] + "`n" + $want[3]))

        # 빈 줄에 서면 그 빈 줄만 (앞 단위는 그린 그대로)
        Open-EdAt $ed 4 0
        Assert-Ed '편집기 섬: 빈 줄에서 열면 그 빈 줄만 연다' ($ed.Island.Start -eq 4 -and $ed.Island.End -eq 5 -and $ed.Island.First -eq 2 -and $ed.Island.Last -eq 1) "$($ed.Island.Start)..$($ed.Island.End) First $($ed.Island.First) Last $($ed.Island.Last)"
        [void](Test-EdContract $ed '빈 줄에서 섬')
        Close-Ed $ed

        # \r\n 글을 고쳐도 줄바꿈이 섞이지 않는다
        Set-EdText $ed ($sample -join "`r`n")
        Open-EdAt $ed 5 $sample[5].Length
        Send-EdKey $ed Return
        Send-EdText $ed '새 항목'
        Close-Ed $ed
        $raw = Get-WtMemoEditorText $ed
        Assert-Ed '편집기 섬: \r\n 글에서 고쳐도 줄바꿈은 \r\n 하나로' (-not $raw.Replace("`r`n", '').Contains("`n") -and $raw.Contains("- 항목 1`r`n- 새 항목`r`n- 항목 2"))
        [void](Test-EdContract $ed '\r\n 글 고침')
    }

    # ---- 위아래 · 좌우 이동 ----
    Invoke-EdCase '이동' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 0 0
        $seen = [System.Collections.Generic.List[string]]::new()
        $ok = $true
        for ($n = 0; $n -lt $sample.Count; $n++) {
            Send-EdKey $ed Down
            $seen.Add((Get-EdCaret $ed).Split(':')[0])
            if ($ok) { $ok = Test-EdContract $ed "아래로 $n" }
        }
        Assert-Ed '편집기 ↓: 제목 · 문단 · 목록 · 안쪽 목록 · 코드 · 표 · 콜아웃 · 할 일 · 빈 줄을 차례로 한 줄씩' (($seen -join ',') -eq ((@(1..25) + 25) -join ',')) ($seen -join ',')
        $seen.Clear()
        for ($n = 0; $n -lt $sample.Count; $n++) {
            Send-EdKey $ed Up
            $seen.Add((Get-EdCaret $ed).Split(':')[0])
            if ($ok) { $ok = Test-EdContract $ed "위로 $n" }
        }
        Assert-Ed '편집기 ↑: 빈 줄 포함 거꾸로 한 줄씩, 맨 위에서는 멈춘다' (($seen -join ',') -eq ((@(24..0) + 0) -join ',')) ($seen -join ',')
        Assert-Ed '편집기 이동: 옮겨 다니기만 하면 글 · OnChanged 그대로' ((Get-EdText $ed) -ceq $sampleText -and $ed.TestChanged -eq 0) "$($ed.TestChanged)"

        Set-EdCaret $ed 0 4
        Send-EdKey $ed Down
        Assert-Ed '편집기 ↓: 바로 아래 빈 줄은 0칸' ((Get-EdCaret $ed) -eq '1:0') (Get-EdCaret $ed)
        Open-EdAt $ed 5 4; Send-EdKey $ed Down
        Assert-Ed '편집기 ↓: 빈 줄 없는 이웃 단위에서는 칸을 지킨다' ((Get-EdCaret $ed) -eq '6:4') (Get-EdCaret $ed)
        $style = $null
        Open-EdAt $ed 12 0
        $style = $ed.IslandBox.Style
        Assert-Ed '편집기 섬: 코드 블록은 코드 글꼴 섬, 단위 전체(울타리 포함)' ($ed.Island.Start -eq 11 -and $ed.Island.End -eq 14 -and [object]::ReferenceEquals($style, $edHost.FindResource('Memo.IslandCode')))
        Open-EdAt $ed 0 3
        Assert-Ed '편집기 섬: 제목 하나는 그 단계 글꼴 섬' ([object]::ReferenceEquals($ed.IslandBox.Style, $edHost.FindResource('Memo.IslandH1')))

        Open-EdAt $ed 5 0
        Send-EdKey $ed Left
        Assert-Ed '편집기 ←: 단위 처음에서 바로 앞 빈 줄로' ((Get-EdCaret $ed) -eq '4:0') (Get-EdCaret $ed)
        Send-EdKey $ed Left
        Assert-Ed '편집기 ←: 빈 줄에서 앞 단위의 끝으로' ((Get-EdCaret $ed) -eq "3:$($sample[3].Length)") (Get-EdCaret $ed)
        Send-EdKey $ed Right
        Assert-Ed '편집기 →: 단위 끝에서 바로 뒤 빈 줄로' ((Get-EdCaret $ed) -eq '4:0') (Get-EdCaret $ed)
        Send-EdKey $ed Right
        # 다음 단위가 목록 항목이면 처음 = 글 맨 앞(표지 뒤). 표지는 그린 그대로 두고 글만 고치므로 커서가 표지 안에 서지 않는다
        Assert-Ed '편집기 →: 단위 끝에서 다음 단위의 처음으로(목록 항목은 글 맨 앞)' ((Get-EdCaret $ed) -eq '5:2' -and $ed.IslandBox.SelectionStart -eq 0 -and $ed.Island.Prefix -ceq '- ') (Get-EdCaret $ed)
        Invoke-EdCommand $ed 'Ctrl+End'
        Assert-Ed '편집기 Ctrl+End: 마지막 단위의 끝' ((Get-EdCaret $ed) -eq "25:$($sample[25].Length)") (Get-EdCaret $ed)
        Invoke-EdCommand $ed 'Ctrl+Home'
        Assert-Ed '편집기 Ctrl+Home: 첫 단위의 처음' ((Get-EdCaret $ed) -eq '0:0') (Get-EdCaret $ed)
        [void](Test-EdContract $ed 'Ctrl+Home')

        # Shift+↓: 섬을 다음 단위까지 넓혀 고른다
        Set-EdCaret $ed 0 2
        Invoke-EdCommand $ed 'Shift+Down'
        $sel = $ed.IslandBox.SelectedText.Replace("`r`n", "`n")
        Assert-Ed '편집기 Shift+↓: 다음 단위의 같은 칸까지 고른다' ($ed.Island.Start -eq 0 -and $ed.Island.End -ge 4 -and $sel -ceq ($sample[0].Substring(2) + "`n`n" + $sample[2].Substring(0, 2))) "[$sel]"
        [void](Test-EdContract $ed 'Shift+↓')
        Invoke-EdCommand $ed 'Shift+Down'
        $sel = $ed.IslandBox.SelectedText.Replace("`r`n", "`n")
        Assert-Ed '편집기 Shift+↓ 두 번: 그다음 단위까지' ($sel -ceq ($sample[0].Substring(2) + "`n`n" + $sample[2] + "`n" + $sample[3] + "`n`n" + $sample[5].Substring(0, 2))) "[$sel]"
        [void](Test-EdContract $ed 'Shift+↓ 두 번')

        # 빈 글
        Set-EdText $ed ''
        Open-EdAt $ed 0 0
        Send-EdKey $ed Down; Send-EdKey $ed Up; Send-EdKey $ed Left; Send-EdKey $ed Right
        Assert-Ed '편집기 빈 글: 화살표를 눌러도 오류 없이 그대로' ((Get-WtMemoEditorText $ed) -ceq '' -and $ed.Island)
        [void](Test-EdContract $ed '빈 글 이동')
        Send-EdText $ed 'abc'
        Close-Ed $ed
        Assert-Ed '편집기 빈 글: 쓰고 닫으면 단위가 생긴다' ((Get-WtMemoEditorText $ed) -ceq 'abc' -and $ed.Units.Count -eq 1)
        [void](Test-EdContract $ed '빈 글에 쓰기')
    }

    # ---- 지우기로 잇기 ----
    Invoke-EdCase '잇기' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 6 0
        Send-EdKey $ed Back
        # 목록 항목의 글 맨 앞: 위 항목과 잇지 않고 표지를 지워 보통 줄로 바꾼다(맨 바깥 항목). 위 줄이 글이라 사이에 빈 줄을 둔다
        $want = [System.Collections.Generic.List[string]]$sample
        $want[6] = '항목 2'; $want.Insert(6, '')
        Assert-Ed '편집기 Backspace: 목록 항목 글 맨 앞에서는 표지를 지워 보통 줄로(위 항목과 잇지 않는다)' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and (Get-EdCaret $ed) -eq '7:0' -and -not $ed.Island.Prefix) "$(Get-EdCaret $ed) [$((Get-EdLines $ed)[5..8] -join '¶')]"
        [void](Test-EdContract $ed 'Backspace 잇기')
        Close-Ed $ed
        [void](Test-EdContract $ed 'Backspace 잇기 후 닫기')
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 Backspace 잇기: 실행 취소 한 번에 되돌린다' ((Get-EdText $ed) -ceq $sampleText)
        [void](Test-EdContract $ed 'Backspace 실행 취소')
        # 목록 항목이 아닌 단위의 처음에서는 전처럼 앞 단위(목록 항목이어도)와 잇는다
        Set-EdText $ed "- 항목 1`n# 제목"
        Open-EdAt $ed 1 0
        Send-EdKey $ed Back
        Assert-Ed '편집기 Backspace: 단위 처음에서 앞 목록 항목과 잇는다' ((Get-EdText $ed) -ceq '- 항목 1# 제목' -and (Get-EdCaret $ed) -eq '0:6') "$(Get-EdCaret $ed) [$(Get-EdText $ed)]"
        [void](Test-EdContract $ed 'Backspace 잇기(문단)')
        Close-Ed $ed
        Set-EdText $ed $sampleText

        Open-EdAt $ed 2 0
        Send-EdKey $ed Back
        $want = [System.Collections.Generic.List[string]]$sample; $want.RemoveAt(1)
        Assert-Ed '편집기 Backspace: 빈 줄 뒤 문단 처음에서는 빈 줄을 지운다' ((Get-EdText $ed) -ceq (Join-EdLines $want))
        Close-Ed $ed
        [void](Test-EdContract $ed 'Backspace 빈 줄')

        Set-EdText $ed $sampleText
        Open-EdAt $ed 0 $sample[0].Length
        Send-EdKey $ed Delete
        Send-EdKey $ed Delete
        $want = [System.Collections.Generic.List[string]]$sample; $want[0] = $sample[0] + $sample[2]; $want.RemoveAt(2); $want.RemoveAt(1)
        Assert-Ed '편집기 Delete: 단위 끝에서 다음 단위와 잇는다 (빈 줄 → 문단 순서로)' ((Get-EdText $ed) -ceq (Join-EdLines $want)) ((Get-EdLines $ed)[0..2] -join ' / ')
        Close-Ed $ed
        [void](Test-EdContract $ed 'Delete 잇기')

        Set-EdText $ed "# H`nP"
        Open-EdAt $ed 0 3
        Send-EdKey $ed Delete
        Assert-Ed '편집기 Delete: 빈 줄 없이 붙은 다음 단위와 잇는다' ((Get-EdText $ed) -ceq '# HP')
        Close-Ed $ed
        [void](Test-EdContract $ed 'Delete 붙은 단위')
        # 섬이 닫혀 있으면 키는 보기(포커스가 있는 곳)로 간다. 보기는 커서 자리에 섬을 열 뿐 글은 바꾸지 않는다
        Sync-EdUi
        $src = [System.Windows.PresentationSource]::FromVisual($script:win)
        foreach ($ev in [System.Windows.Input.Keyboard]::PreviewKeyDownEvent, [System.Windows.Input.Keyboard]::KeyDownEvent) {
            $a = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $src, 0, [System.Windows.Input.Key]::Back)
            $a.RoutedEvent = $ev
            $ed.Live.RaiseEvent($a)
        }
        Sync-EdUi
        Assert-Ed '편집기: 섬이 닫혀 있을 때 키는 글을 바꾸지 않는다' ((Get-EdText $ed) -ceq '# HP') "$((Get-EdText $ed).Replace("`n", '\n'))"
    }
    Invoke-EdCase 'Delete: 섬에서 줄을 늘린 뒤 끝에서 Delete' {
        $ed = New-EdEditor
        Set-EdText $ed "# H`nP"
        Open-EdAt $ed 0 3
        Send-EdKey $ed Return
        Send-EdKey $ed Return
        Send-EdKey $ed Delete
        Assert-Ed '편집기 Delete: 섬에서 줄을 늘린 뒤에도 끝에서 다음 단위와 잇는다' ((Get-EdText $ed) -ceq "# H`n`nP") ((Get-EdText $ed).Replace("`n", '\n'))
        Close-Ed $ed
        [void](Test-EdContract $ed '줄 늘린 뒤 Delete')
    } -Bug 'delete-after-new-lines'

    # ---- 모두 선택 ----
    Invoke-EdCase 'Ctrl+A' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 9 2
        Invoke-EdCommand $ed 'Ctrl+A'
        Assert-Ed '편집기 Ctrl+A: 섬을 글 전체로 넓혀 모두 고른다' ($ed.Island.Start -eq 0 -and $ed.Island.End -eq $sample.Count -and $ed.IslandBox.SelectedText.Replace("`r`n", "`n") -ceq $sampleText)
        [void](Test-EdContract $ed 'Ctrl+A')
        Suspend-EdTyping $ed
        Send-EdText $ed 'z'
        Assert-Ed '편집기 Ctrl+A: 치면 글 전체가 바뀐다' ((Get-EdText $ed) -ceq 'z')
        Close-Ed $ed
        [void](Test-EdContract $ed 'Ctrl+A 후 치기')
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 Ctrl+A: 실행 취소로 돌아온다' ((Get-EdText $ed) -ceq $sampleText)
        [void](Test-EdContract $ed 'Ctrl+A 실행 취소')
    }

    # ---- 실행 취소 · 다시 실행 ----
    Invoke-EdCase 'Backspace-UndoCaret' {
        $ed = New-EdEditor
        foreach ($line in 1, 2) {
            $before = '첫 문단' + ("`n" * $line) + '둘째'
            $after = if ($line -eq 1) { '첫 문단둘째' } else { "첫 문단`n둘째" }
            $joined = if ($line -eq 1) { '0:4' } else { '1:0' }
            foreach ($confirm in $false, $true) {
                if ($confirm) {
                    Set-EdText $ed ''
                    Open-EdAt $ed 0 0
                    Send-EdText $ed '첫 문단'
                    Send-EdKey $ed Return $line
                    Send-EdText $ed '둘째'
                    # 쉰 뒤 마지막 글자가 같은 글자로 확정되면 줄 끝에 같은 본문 기록이 남는다.
                    Suspend-EdTyping $ed
                    $ed.IslandBox.Select($ed.IslandBox.CaretIndex - 1, 1)
                    Send-EdText $ed '째'
                } else {
                    Set-EdText $ed $before
                    Open-EdAt $ed $line 2
                }
                Set-EdCaret $ed $line 0
                Send-EdKey $ed Back
                $name = "줄 앞 지우기(줄바꿈 $line, 마지막 글자 확정 $confirm)"
                Invoke-EdCommand $ed 'Ctrl+Z'
                Assert-Ed "$name 취소하면 지우기 전 자리" ((Get-EdText $ed) -ceq $before -and (Get-EdCaret $ed) -eq "${line}:0") (Get-EdCaret $ed)
                Invoke-EdCommand $ed 'Ctrl+Y'
                Assert-Ed "$name 다시 실행하면 지운 자리" ((Get-EdText $ed) -ceq $after -and (Get-EdCaret $ed) -eq $joined) (Get-EdCaret $ed)
                Invoke-EdCommand $ed 'Ctrl+Z'
                Send-EdText $ed '+'
                Assert-Ed "$name 취소 뒤 둘째 앞에 이어 친다" ((Get-EdText $ed) -ceq $before.Replace('둘째', '+둘째')) (Get-EdText $ed)
            }
        }
    }

    Invoke-EdCase 'Source-UndoPause' {
        $ed = New-EdEditor
        Set-WtMemoEditorText $ed '' 'source'
        Sync-EdUi
        $box = $ed.Source
        Send-EdText $ed '하'
        Send-EdText $ed '나'
        # 시각만 앞당겨 1.4초 쉰 간격을 만든다.
        $ed.SourceUndoAt = $ed.SourceUndoAt.AddMilliseconds(-1400)
        Send-EdText $ed 't'
        Send-EdText $ed 'w'
        Send-EdText $ed 'o'
        $ed.SourceUndoAt = $ed.SourceUndoAt.AddMilliseconds(-1400)
        # 공백도 입력칸이 직접 넣어야 다음 글자와 한 단위가 된다.
        $space = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $testSource, 0, 'Space')
        $space.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
        $box.RaiseEvent($space)
        $space.RoutedEvent = [Windows.Input.Keyboard]::KeyDownEvent
        $box.RaiseEvent($space)
        Send-EdText $ed '셋'
        Assert-Ed '원문에서 쉰 뒤 공백부터 이어 친 글만 취소한다' ($box.Text -ceq '하나two 셋' -and $box.Undo() -and $box.Text -ceq '하나two') "[$($box.Text)]"
        Assert-Ed '원문에서 쉰 뒤 이어 친 글만 한 번에 취소한다' ($box.Undo() -and $box.Text -ceq '하나') "[$($box.Text)]"
        Assert-Ed '원문에서 쉬기 전 글도 한 번에 취소한다' ($box.Undo() -and $box.Text -ceq '') "[$($box.Text)]"
        foreach ($want in '하나', '하나two', '하나two 셋') {
            Assert-Ed "원문에서 쉰 자리마다 다시 실행한다 [$want]" ($box.Redo() -and $box.Text -ceq $want) "[$($box.Text)]"
        }
    }

    Invoke-EdCase '실행 취소' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        $states = [System.Collections.Generic.List[string]]::new()
        $states.Add((Get-EdText $ed))
        Open-EdAt $ed 3 $sample[3].Length
        Suspend-EdTyping $ed; Send-EdText $ed 'A'; $states.Add((Get-EdText $ed))
        Suspend-EdTyping $ed; Send-EdText $ed 'B'; $states.Add((Get-EdText $ed))
        Send-EdKey $ed Down
        Send-EdKey $ed Down   # 항목 2
        Suspend-EdTyping $ed; Send-EdText $ed 'C'; $states.Add((Get-EdText $ed))
        Open-EdAt $ed 25 0
        Suspend-EdTyping $ed; Send-EdText $ed 'D'; Send-EdText $ed 'E'; $states.Add((Get-EdText $ed))   # 쉬지 않고 친 둘은 한 단위
        $okU = $true
        for ($i = $states.Count - 2; $i -ge 0; $i--) {
            Invoke-EdCommand $ed 'Ctrl+Z'
            if ((Get-EdText $ed) -cne $states[$i]) { $okU = $false; Write-Host "  실행 취소 $i 번째가 다름" }
            [void](Test-EdContract $ed "실행 취소 $i")
        }
        Assert-Ed '편집기 실행 취소: 여러 번 (단위를 옮겨 다닌 편집 포함, 쉬지 않고 친 글은 한 번에)' $okU
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 실행 취소: 더 없으면 그대로' ((Get-EdText $ed) -ceq $sampleText)
        $okR = $true
        for ($i = 1; $i -lt $states.Count; $i++) {
            Invoke-EdCommand $ed 'Ctrl+Y'
            if ((Get-EdText $ed) -cne $states[$i]) { $okR = $false; Write-Host "  다시 실행 $i 번째가 다름" }
            [void](Test-EdContract $ed "다시 실행 $i")
        }
        Assert-Ed '편집기 다시 실행: 여러 번 (끝까지 왕복)' $okR
        Invoke-EdCommand $ed 'Ctrl+Z'; Invoke-EdCommand $ed 'Ctrl+Z'
        Suspend-EdTyping $ed; Send-EdText $ed 'Q'
        $afterNew = Get-EdText $ed
        Invoke-EdCommand $ed 'Ctrl+Y'
        Assert-Ed '편집기 다시 실행: 새로 고치면 다시 실행 기록을 비운다' ((Get-EdText $ed) -ceq $afterNew -and $ed.Redo.Count -eq 0)
        $caretAfter = Get-EdCaret $ed
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 실행 취소: 고친 자리로 섬을 연다' ($ed.Island -and (Get-EdCaret $ed) -ne '' ) $caretAfter
        Assert-Ed '편집기 실행 취소: OnChanged를 부른다' ($ed.TestChanged -gt 0)
    }

    # ---- 모드 ----
    Invoke-EdCase '모드' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 3 $sample[3].Length
        Send-EdText $ed 'X'
        $want = $sample.Clone(); $want[3] += 'X'
        $changed = $ed.TestChanged
        $null = Set-WtMemoEditorMode $ed 'source'
        Assert-Ed '편집기 모드 live → source: 섬에서 고친 글 그대로, 섬은 닫힘' ($ed.Source.Text.Replace("`r`n", "`n") -ceq (Join-EdLines $want) -and -not $ed.Island -and (Get-EdText $ed) -ceq (Join-EdLines $want) -and $ed.Source.Visibility -eq 'Visible' -and $ed.Live.Visibility -eq 'Collapsed')
        $ed.Source.CaretIndex = $ed.Source.Text.Length
        Send-EdText $ed 'Y'
        $want[25] += 'Y'
        Assert-Ed '편집기 원문 칸: 치면 글이 바뀌고 OnChanged' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and $ed.TestChanged -eq $changed + 1)
        $changed = $ed.TestChanged
        $null = Set-WtMemoEditorMode $ed 'read'
        Assert-Ed '편집기 모드 source → read: 글 그대로 · 읽기 보기' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and $ed.View.Visibility -eq 'Visible' -and $ed.View.Tag.Text.Replace("`r`n", "`n") -ceq (Join-EdLines $want))
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        Assert-Ed '편집기 모드 read → live: 글 그대로' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and $ed.Live.Visibility -eq 'Visible')
        [void](Test-EdContract $ed 'read → live')
        $null = Set-WtMemoEditorMode $ed 'read'
        $null = Set-WtMemoEditorMode $ed 'source'
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        [void](Test-EdContract $ed 'live → read → source → live')
        Assert-Ed '편집기 모드: 바꾸기만 하면 OnChanged를 부르지 않는다' ($ed.TestChanged -eq $changed) "$changed → $($ed.TestChanged)"

        # \n 글을 원문 칸에서 고칠 때
        Set-EdText $ed "a`nb"
        $null = Set-WtMemoEditorMode $ed 'source'
        Assert-Ed '편집기 원문 칸: \n 글 그대로' ((Get-WtMemoEditorText $ed) -ceq "a`nb")
        Set-EdText $ed "x`r`ny"
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        Assert-Ed '편집기 모드: 원문 모드에서 불러온 글을 실시간에서 그대로' ((Get-WtMemoEditorText $ed) -ceq "x`r`ny" -and $ed.Units.Count -eq 1)
        [void](Test-EdContract $ed '원문에서 불러온 뒤 live')
    }

    Invoke-EdCase '원문 칸 Enter: \n 글' {
        $ed = New-EdEditor
        $null = Set-WtMemoEditorMode $ed 'source'
        Set-EdText $ed "a`nb"
        $null = Set-WtMemoEditorFocus $ed   # TextBox 기본 Enter는 포커스가 있어야 들어간다
        $ed.Source.Select(1, 0)
        Send-EdKey $ed Return
        $raw = Get-WtMemoEditorText $ed
        Assert-Ed '편집기 원문 칸: \n 글에서 Enter를 쳐도 줄바꿈이 섞이지 않는다' ($raw -ceq "a`n`nb") $raw.Replace("`r", '\r').Replace("`n", '\n')
    } -Bug 'source-newline-mix'
    Invoke-EdCase '불러온 직후 실행 취소' {
        $ed = New-EdEditor
        Set-EdText $ed 'first'
        Open-EdAt $ed 0 5
        Send-EdText $ed 'X'            # 다른 메모에서 치다가
        Set-EdText $ed 'second'        # 1.2초 안에 다른 메모를 불러와서
        Open-EdAt $ed 0 6
        Send-EdText $ed 'Y'            # 바로 치면
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 실행 취소: 불러온 직후 친 글도 실행 취소로 불러온 글로 돌아간다' ((Get-EdText $ed) -ceq 'second') (Get-EdText $ed)
    } -Bug 'undo-after-load'
    Invoke-EdCase '원문 모드에서 고친 뒤 실시간 실행 취소' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 25 $sample[25].Length
        Suspend-EdTyping $ed
        Send-EdText $ed 'A'
        $afterA = Get-EdText $ed
        $null = Set-WtMemoEditorMode $ed 'source'
        $ed.Source.CaretIndex = 0
        Send-EdText $ed 'B'
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        Open-EdAt $ed 0 0
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 실행 취소: 원문 모드에서 고친 것(B)만 먼저 되돌리고 실시간에서 고친 것(A)은 남긴다' ((Get-EdText $ed) -ceq $afterA) "첫 줄 [$((Get-EdLines $ed)[0])] 끝 줄 [$((Get-EdLines $ed)[-1])] (기대: 첫 줄에 B 없음, 끝 줄에 A 있음)"
    } -Bug 'undo-after-source-edit'
    Invoke-EdCase '글자 크기 바꾸기' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        $old = Get-WtSetting 'ui.fontScale'
        try {
            Set-WtSetting 'ui.fontScale' 'l'
            [void](Complete-EdRender $ed)
            [void](Test-EdContract $ed '글자 크기 (섬 없음)')
            Open-EdAt $ed 6 0
            Set-WtSetting 'ui.fontScale' 's'
            [void](Test-EdContract $ed '글자 크기 (섬 열림)')
            Close-Ed $ed
            [void](Complete-EdRender $ed)
            [void](Test-EdContract $ed '글자 크기 뒤 섬 닫기')
            Assert-Ed '편집기 글자 크기: 바꿔도 글 · 문서 약속 그대로' ((Get-EdText $ed) -ceq $sampleText -and $ed.TestChanged -eq 0)
        } finally { Set-WtSetting 'ui.fontScale' $old }
    }

    # ---- 편집 명령: 섬과 원문 칸이 같은 글을 만들고, 실시간에서는 실행 취소 한 번에 ----
    $cmdCases = @(
        @{ Name = 'Ctrl+B (고른 글 굵게)'; Line = 3; Col = 0; Sel = 2; Do = { param($x) Invoke-EdCommand $x 'Ctrl+B' }; Want = { param($w) $w[3] = '**둘째** 줄' } }
        @{ Name = 'Enter (목록 이어 쓰기)'; Line = 5; Col = 6; Sel = 0; Do = { param($x) Send-EdKey $x Return }; Want = { param($w) $w[5] = "- 항목 1`n- " } }
        @{ Name = 'Tab (목록 들여쓰기)'; Line = 9; Col = 4; Sel = 0; Do = { param($x) Send-EdKey $x Tab }; Want = { param($w) $w[9] = '  - 항목 3' }; Depth = @(9, 1) }
        @{ Name = 'Shift+Tab (안쪽 목록 내어쓰기)'; Line = 8; Col = 4; Sel = 0; Do = { param($x) Invoke-EdCommand $x 'Shift+Tab' }; Want = { param($w) $w[8] = '- 안쪽 2-2' } }
        @{ Name = 'Alt+↑ (줄 옮기기)'; Line = 9; Col = 2; Sel = 0; Do = { param($x) Invoke-EdCommand $x 'Alt+Up' }; Want = { param($w) $w[8] = '- 항목 3'; $w[9] = '  - 안쪽 2-2' } }
        @{ Name = 'Ctrl+L (할 일)'; Line = 25; Col = 0; Sel = 0; Do = { param($x) Invoke-EdCommand $x 'Ctrl+L' }; Want = { param($w) $w[25] = '- [ ] 끝 문단' } }
    )
    foreach ($c in $cmdCases) {
        Invoke-EdCase "편집 명령 $($c.Name)" {
            $want = $sample.Clone()
            & $c.Want $want
            $wantText = Join-EdLines $want
            # 실시간 (섬)
            $ed = New-EdEditor
            Set-EdText $ed $sampleText
            Open-EdAt $ed $c.Line $c.Col
            if ($c.Sel) { $b = $ed.IslandBox; $b.Select($b.SelectionStart, $c.Sel) }
            & $c.Do $ed
            $liveText = Get-EdText $ed
            [void](Test-EdContract $ed "$($c.Name) 섬")
            Close-Ed $ed
            [void](Test-EdContract $ed "$($c.Name) 닫기")
            Assert-Ed "편집기 $($c.Name): 섬에서 글을 바르게 바꾼다" ($liveText -ceq $wantText) ($liveText.Replace("`n", '¶'))
            if ($c.Depth) {
                $u = @($ed.Units | Where-Object { $_.Start -eq $c.Depth[0] })[0]
                Assert-Ed "편집기 $($c.Name): 그 항목이 안쪽 목록 깊이 $($c.Depth[1])" ($u -and $u.Kind -eq 'list-item' -and $u.Depth -eq $c.Depth[1]) "$($u.Kind) d$($u.Depth)"
            }
            Invoke-EdCommand $ed 'Ctrl+Z'
            Assert-Ed "편집기 $($c.Name): 실시간에서 실행 취소 한 번에 되돌린다" ((Get-EdText $ed) -ceq $sampleText) ((Get-EdText $ed).Replace("`n", '¶'))
            [void](Test-EdContract $ed "$($c.Name) 실행 취소")
            # 원문 칸
            $null = Set-WtMemoEditorMode $ed 'source'
            Set-EdText $ed $sampleText
            $idx = 0
            for ($i = 0; $i -lt $c.Line; $i++) { $idx += $sample[$i].Length + 1 }
            $ed.Source.Select($idx + $c.Col, $c.Sel)
            & $c.Do $ed
            Assert-Ed "편집기 $($c.Name): 원문 칸에서 글을 바르게 바꾼다" ((Get-EdText $ed) -ceq $wantText) ((Get-EdText $ed).Replace("`n", '¶'))
        }
    }

    Invoke-EdCase '입력경로' {
        $picturePath = Join-Path $test.Root 'input-path.png'
        $pixels = [byte[]]::new(32 * 16 * 4)
        for ($i=3; $i -lt $pixels.Length; $i+=4) { $pixels[$i] = 255 }
        $bitmap = [Windows.Media.Imaging.BitmapSource]::Create(32,16,96,96,[Windows.Media.PixelFormats]::Bgra32,$null,$pixels,32*4)
        $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new(); $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
        $stream = [IO.File]::Create($picturePath); try { $encoder.Save($stream) } finally { $stream.Dispose() }
        $picture = $picturePath.Replace('\','/'); $missing = (Join-Path $test.Root 'missing-input.png').Replace('\','/')
        $body = @('[일반 링크](https://example.invalid/plain)', '', '[[시험 문서]]', '',
            "[![성공 그림](<$picture>)](https://example.invalid/image)", '',
            "[![실패 그림](<$missing>)](https://example.invalid/missing)", '',
            '| 열 | 그림 |', '|---|---|', "| 예 | [![표 그림](<$picture>)](https://example.invalid/table) |", '',
            '```text', 'callback sample', '```', '', '> [!note]+ 접기 제목', '> 접는 본문', '', '일반 본문') -join "`n"
        foreach ($mode in 'live','read') {
            $ed = New-EdEditor; $ed.TestLinks = [Collections.Generic.List[string]]::new()
            $ed.OnLink = { param($editor,$link,$how) $editor.TestLinks.Add($link.Kind); $true }
            Set-EdText $ed $body; $null = Set-WtMemoEditorMode $ed $mode
            $view = if ($mode -eq 'live') { $ed.Live } else { $ed.View }
            $links = [Collections.Generic.List[object]]::new(); $plain = $null
            foreach ($element in @(Get-EdElements $view)) {   # 표 칸 안 문서의 링크까지
                if ($element -is [Windows.Documents.Hyperlink]) { $links.Add($element) }
                if ($element -is [Windows.Documents.Run] -and $element.Text -ceq '일반 본문') { $plain = $element }
            }
            Assert-Ed "숨김 입력 경로 준비: $mode · 링크 6개" ($links.Count -eq 6)
            foreach ($link in $links) {
                $inline = $link.Inlines.FirstInline
                $element = if ($inline -is [Windows.Documents.InlineUIContainer]) { $inline.Child } else { $inline }
                if ($inline -is [Windows.Documents.InlineUIContainer]) {
                    $wait = [Diagnostics.Stopwatch]::StartNew()
                    while ($element.Tag.Work -and -not $element.Tag.Work.Finished -and $wait.ElapsedMilliseconds -lt 2000) { Update-WtWork; Wait-EdUi 10 }
                    $wanted = if ($link.Tag.Link.Target -like '*/missing') { [Windows.Controls.TextBlock] } else { [Windows.Controls.Image] }
                    Assert-Ed "이미지 링크 상태: $mode · $($link.Tag.Link.Target)" ($element.Child -is $wanted)
                    if ($mode -eq 'live') {
                        # 수정 전 판정 그대로: 시각 부모를 먼저 택해 논리 Hyperlink를 잃는다.
                        $old = Test-WtTestInputPath -View $view -Element $element -Target $link -BringIntoView -ClickThrough {
                            param($hit,$stop)
                            & $script:em {
                                param($node,$end)
                                while ($node -and $node -ne $end) {
                                    if ($node -is [Windows.Controls.Primitives.ButtonBase] -or $node -is [Windows.Documents.Hyperlink] -or $node -is [Windows.Controls.Primitives.ScrollBar] -or $node -is [Windows.Controls.TextBox]) { return $true }
                                    $node = Get-WtMemoParent $node
                                }
                                $false
                            } $hit $stop
                        }
                        Assert-Ed "이미지 링크 고장 대조군: $($link.Tag.Link.Target) · 이전 click-through=False" ($old.Reached -and $old.ClickThrough -eq $false -and -not $old.Ok) $old.Path
                    }
                }
                Assert-EdInputPath $view $element $link "$mode · $($link.ToolTip)"
                if ($link.ToolTip -ceq '접기 / 펼치기') {
                    $open = $link.Tag.Open; $link.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Documents.Hyperlink]::ClickEvent))
                    Assert-Ed "콜아웃 콜백: $mode · 접기" ($link.Tag.Open -ne $open)
                } else {
                    $count = $ed.TestLinks.Count; $link.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Documents.Hyperlink]::ClickEvent))
                    Assert-Ed "링크 콜백: $mode · $($link.Tag.Link.Kind)" ($ed.TestLinks.Count -eq $count + 1)
                }
            }
            $copy = Get-WtVisualChild $view ([Windows.Controls.Button])
            Assert-Ed "코드 복사 단추 준비: $mode" ($copy -and $copy.ToolTip -ceq '코드 복사')
            Assert-EdInputPath $view $copy $copy "$mode · 코드 복사"
            $markdown = Get-Module Markdown
            $originalCopy = & $markdown { (Get-Command Copy-WtMdCode).ScriptBlock }
            try {
                & $markdown { $script:inputTestCopied = ''; function script:Copy-WtMdCode($button) { $script:inputTestCopied = [string]$button.Tag } }
                $copy.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                Assert-Ed "코드 복사 콜백: $mode · 클립보드 통로는 대역" ((& $markdown { $script:inputTestCopied }) -clike '*callback sample*')
            } finally { & $markdown { param($original) Set-Item function:script:Copy-WtMdCode $original } $originalCopy }
            if ($mode -eq 'live') {
                $route = Test-WtTestInputPath -View $view -Element $plain -Target $plain -BringIntoView -ClickThrough { param($hit,$stop) & $script:em { param($el,$end) Test-WtMemoClickThrough $el $end } $hit $stop }
                Assert-Ed '일반 본문: 좌표 도달 · click-through=False 유지' ($route.Reached -and $route.ClickThrough -eq $false) $route.Path
            }
            Assert-Ed "입력 경로 확인: $mode · 본문·섬 그대로" ((Get-EdText $ed) -ceq $body -and -not $ed.Island)
        }
    }

    # ---- 할 일 콜백 + 숨김 좌표 경로 ----
    Invoke-EdCase '할 일' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Invoke-EdTaskClick $ed.Live 23
        $want = $sample.Clone(); $want[22] = '- [x] 할 일'
        Assert-Ed '편집기 할 일 콜백(실시간): [ ] → [x], 섬은 닫힘, OnChanged' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and -not $ed.Island -and $ed.TestChanged -eq 1) "$($ed.TestChanged)"
        [void](Test-EdContract $ed '할 일 누름')
        Invoke-EdTaskClick $ed.Live 24
        $want[23] = '- [ ] 끝난 일'
        Assert-Ed '편집기 할 일 콜백(실시간): [x] → [ ]' ((Get-EdText $ed) -ceq (Join-EdLines $want))
        [void](Test-EdContract $ed '할 일 해제')
        Invoke-EdCommand $ed 'Ctrl+Z'
        $want[23] = '- [x] 끝난 일'
        Assert-Ed '편집기 할 일(실시간): 실행 취소 한 번에 하나씩' ((Get-EdText $ed) -ceq (Join-EdLines $want))
        [void](Test-EdContract $ed '할 일 실행 취소')

        # 섬에서 위쪽 줄 수를 바꾼 채로 누르면 바뀐 줄 번호로
        Set-EdText $ed $sampleText
        Open-EdAt $ed 3 $sample[3].Length
        Send-EdKey $ed Return
        Send-EdText $ed '덧줄'
        Invoke-EdTaskClick $ed.Live 23
        $want = [System.Collections.Generic.List[string]]$sample; $want[22] = '- [x] 할 일'; $want.Insert(4, '덧줄')
        Assert-Ed '편집기 할 일 콜백(실시간): 위쪽 섬에서 줄을 늘려도 같은 항목' ((Get-EdText $ed) -ceq (Join-EdLines $want)) (((Get-EdLines $ed)[22..24]) -join ' / ')
        [void](Test-EdContract $ed '섬 연 채로 할 일')

        # 읽기 모드
        Set-EdText $ed $sampleText
        $null = Set-WtMemoEditorMode $ed 'read'
        $changed = $ed.TestChanged
        Invoke-EdTaskClick $ed.View 23
        $want = $sample.Clone(); $want[22] = '- [x] 할 일'
        Assert-Ed '편집기 할 일 콜백(읽기): [x], 보기를 다시 그리고 OnChanged' ((Get-EdText $ed) -ceq (Join-EdLines $want) -and $ed.TestChanged -eq $changed + 1 -and $ed.View.Tag.Text -ceq (Join-EdLines $want))
        Invoke-EdTaskClick $ed.View 23
        Assert-Ed '편집기 할 일 콜백(읽기): 다시 호출하면 [ ]' ((Get-EdText $ed) -ceq $sampleText)
        $null = Set-WtMemoEditorMode $ed 'live'
    }

    Invoke-EdCase '할 일: 위쪽에 항목을 더한 뒤' {
        $ed = New-EdEditor
        Set-EdText $ed "- [ ] a`n- [ ] b`n- [ ] c"
        Open-EdAt $ed 0 7
        Send-EdKey $ed Return
        Send-EdText $ed 'n'
        Close-Ed $ed
        Invoke-EdTaskClickOf $ed '- [ ] c'
        Assert-Ed '편집기 할 일 콜백(실시간): 위쪽 항목 추가 뒤에도 같은 항목 (다시 쓴 Section의 줄 번호)' ((Get-EdText $ed) -ceq "- [ ] a`n- [ ] n`n- [ ] b`n- [x] c") ((Get-EdText $ed).Replace("`n", '¶'))
        [void](Test-EdContract $ed '위쪽에 항목 더한 뒤 할 일')
    }

    # ---- 누른 자리 → 줄 · 칸 ----
    Invoke-EdCase '클릭 위치' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        $cases = @(
            @('제목', '제목 하나', 1, '0:3'), @('문단 첫 글자', '첫 문단', 0, '2:0'), @('굵게', '굵게', 1, '2:8'),
            @('링크', '링크', 1, "2:$($sample[2].IndexOf('크'))"), @('둘째 줄', '둘째', 1, '3:1'), @('목록', '항목 2', 1, '6:3'),
            @('안쪽 목록', '안쪽 2-1', 1, '7:5'), @('코드', 'Get-Date', 4, '12:4'),
            @('콜아웃', '안의 글', 1, '20:3'), @('할 일', '끝난 일', 1, '23:7')
        )
        foreach ($cs in $cases) {
            $got = Find-EdHit $ed $cs[1] $cs[2]
            Assert-Ed "편집기 클릭 위치($($cs[0])): 원문 줄 · 칸" ($got -eq $cs[3]) "기대 $($cs[3]) 결과 $got"
        }
        Open-EdAt $ed 3 $sample[3].Length
        Send-EdKey $ed Return
        Send-EdText $ed '덧줄'
        $got = Find-EdHit $ed '항목 2' 1
        Assert-Ed '편집기 클릭 위치: 위쪽 섬에서 줄이 늘었으면 그만큼 아래로' ($got -eq '7:3') $got
        $hit = & $em { param($x, $p) Find-WtMemoLiveHit $x $p } $ed (Get-EdPoint $ed.Live '항목 2' 1)
        Open-EdAt $ed $hit.Line $hit.Col
        Assert-Ed '편집기 클릭: 그 자리로 섬을 연다 (섬을 닫은 뒤 기준)' ((Get-EdCaret $ed) -eq '7:3' -and (Get-EdLines $ed)[7] -ceq '- 항목 2') (Get-EdCaret $ed)
        [void](Test-EdContract $ed '클릭으로 섬 옮김')
    }
    Invoke-EdCase '끌어 고르기' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 3 0
        $ed.Live.UpdateLayout()
        # 다른 단위를 누르면 섬을 그리로 옮기고 마우스를 잡는다. 잡는 순간 이동이 바로 온다(섬은 아직 배치 전)
        Open-EdAt $ed 6 2
        $ed.Drag = @{ Line = 6; Col = 2 }
        $err = $null
        try { Send-EdMouseMove $ed 5 5 } catch { $err = $_.Exception.Message }
        Assert-Ed '편집기 끌기: 섬을 옮긴 직후의 이동에 오류가 나지 않는다' (-not $err -and (Get-EdCaret $ed) -eq '6:2') "$err / 커서 $(Get-EdCaret $ed)"
        # 배치가 끝난 뒤 섬 안에서 끌면 누른 자리부터 고른다
        $ed.Live.UpdateLayout()
        $box = $ed.IslandBox
        $r = $box.GetRectFromCharacterIndex($box.Text.Length - 1)
        Send-EdMouseMove $ed ($r.X + 1) ($r.Y + $r.Height / 2)
        # 누른 자리는 6번 줄(- 항목 2)의 2칸 = 글 맨 앞. 항목 섬의 입력칸에는 글만 있으므로 상자 위치로는 0이다
        Assert-Ed '편집기 끌기: 섬 안에서 끌면 누른 자리부터 고른다' ($box.SelectionStart -eq 0 -and $box.SelectionLength -gt 0 -and $ed.Island.Prefix -ceq '- ') "Start $($box.SelectionStart) Length $($box.SelectionLength)"
        $ed.Drag = $null
        [void](Test-EdContract $ed '끌어 고르기')
    }
    Invoke-EdCase '클릭 위치: 공백 뒤 · 기호 뒤' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        # 그린 글자 바로 앞을 누르면 원문에서도 그 글자 바로 앞 (공백 · 표 칸 구분 앞이 아니라)
        $cases = @(@('공백 뒤 글자', '끝 문단', 2, '25:2'), @('표 둘째 칸', '값', 0, "15:$($sample[15].IndexOf('값'))"), @('제목 첫 글자 (# 뒤)', '제목 하나', 0, '0:2'), @('목록 첫 글자 (- 뒤)', '항목 3', 0, '9:2'))
        foreach ($cs in $cases) {
            $got = Find-EdHit $ed $cs[1] $cs[2]
            Assert-Ed "편집기 클릭 위치($($cs[0])): 원문 줄 · 칸" ($got -eq $cs[3]) "기대 $($cs[3]) 결과 $got"
        }
    } -Bug 'hit-offset'
    # 좁은 칸 표(11-24 베타 11): 열은 최소 폭까지만 줄고 표만 가로로 스크롤한다. 옮긴 뒤에도 누른 자리 · 링크 · 아래 체크 · 휠 · 읽기 찾기가
    # 실제 배치 좌표를 따라가는지 본다(숨김 호스트의 좌표 경로. OS 입력 · 실제 화면은 아님)
    Invoke-EdCase 'NarrowTable-ScrollPaths' {
        $ed = New-EdEditor
        $ed.TestLinks = [Collections.Generic.List[string]]::new()
        $ed.OnLink = { param($editor, $link, $how) $editor.TestLinks.Add([string]$link.Target); $true }
        $ed.Root.Width = 320
        $lines = @('# 좁은 칸', '', '| 호스트 | 구간 | 확인 포트 | 담당 역할 | 비고 |', '| --- | --- | --- | --- | --- |',
            '| SRV-01 | 내부망 | 443, 5985 | 웹 앞단 | [점검표](https://example.invalid/check) |', '| SRV-02 | 백업망 | 5432 | 데이터베이스 | 끝칸글 |', '',
            '- [ ] 표 아래 할 일') + @(1..40 | ForEach-Object { ''; "채움 문단 $_" })
        $layout = { $win.UpdateLayout(); Sync-EdUi; $ed.Live.UpdateLayout(); $ed.View.UpdateLayout() }
        $tableOf = { param($view) @(Get-EdElements $view | Where-Object { Get-WtMarkdownTableView $_ })[0] }
        $clickThrough = { param($hit, $view) & $script:em { param($el, $stop) Test-WtMemoClickThrough $el $stop } $hit $view }
        try {
            Set-EdText $ed (Join-EdLines $lines)
            & $layout
            $holder = & $tableOf $ed.Live; $box = Get-WtMarkdownTableView $holder; $scroll = $holder.Child
            Assert-Ed 'NarrowTable: 편집 보기 표는 가로 스크롤 칸 · 넘침 · 안쪽 상자는 포커스를 받지 않음' ($box -and $scroll.ScrollableWidth -gt 0 -and -not $box.Focusable) "넘침=$($scroll.ScrollableWidth)"
            # 옮기기 전에는 끝 칸 글이 칸 밖이라 그 자리를 눌러도 닿지 않는다(대조군)
            $endRun = (Find-EdText $box '끝칸글').Pointer.Parent
            $before = Test-WtTestInputPath -View $ed.Live -Element $endRun -Target $endRun
            $scroll.ScrollToRightEnd(); & $layout
            $after = Test-WtTestInputPath -View $ed.Live -Element $endRun -Target $endRun -ClickThrough $clickThrough
            $want = "5:$($lines[5].IndexOf('끝칸글') + 1)"
            $got = Find-EdHit $ed '끝칸글' 1
            Assert-Ed 'NarrowTable: 가로로 옮긴 뒤 끝 칸 글 좌표 → 원문 줄 · 칸 (옮기기 전 대조군=닿지 않음)' (
                $got -eq $want -and -not $before.Reached -and $after.Reached -and $after.ClickThrough -eq $false) "기대 $want 결과 $got 전=$($before.Path) 뒤=$($after.Path)"
            # 누름 처리 그대로: 그 좌표의 실제 맞은 요소로 누르면 그 자리에 섬(원문)이 열린다
            $pt = Get-EdPoint $ed.Live '끝칸글' 1
            $mouse = [pscustomobject]@{ OriginalSource = $ed.Live.InputHitTest($pt); Point = $pt; Handled = $false }
            $mouse | Add-Member ScriptMethod GetPosition { param($el) $this.Point }
            & $em { param($s, $e) Invoke-WtMemoLiveMouseDown $s $e } $ed.Live $mouse
            & $em { param($s, $e) Invoke-WtMemoLiveMouseUp $s $e } $ed.Live $mouse
            Sync-EdUi
            Assert-Ed 'NarrowTable: 옮긴 뒤 끝 칸을 누르면 그 자리에 섬' ($mouse.Handled -and $ed.Island -and (Get-EdCaret $ed) -eq $want) (Get-EdCaret $ed)
            Close-Ed $ed; & $layout
            [void](Test-EdContract $ed '좁은 칸 표 누름')
            # 표 안 링크: 옮긴 뒤 좌표 경로가 링크에 닿고(편집기는 누름을 넘김), 누르면 링크 처리
            $holder = & $tableOf $ed.Live; $box = Get-WtMarkdownTableView $holder; $scroll = $holder.Child
            $scroll.ScrollToRightEnd(); & $layout
            $link = @(Get-EdElements $box | Where-Object { $_ -is [Windows.Documents.Hyperlink] })[0]
            $route = Test-WtTestInputPath -View $ed.Live -Element $link.Inlines.FirstInline -Target $link -ClickThrough $clickThrough
            $link.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Documents.Hyperlink]::ClickEvent))
            Assert-Ed 'NarrowTable 숨김 좌표 경로: 옮긴 뒤 표 안 링크 · 누르면 링크 처리' ($route.Ok -and $scroll.HorizontalOffset -gt 0 -and $ed.TestLinks -contains 'https://example.invalid/check') $route.Path
            # 표를 옮긴 뒤에도 아래 할 일 체크는 그 자리 그대로
            Invoke-EdTaskClickOf $ed '- [ ] 표 아래 할 일'
            Assert-Ed 'NarrowTable: 표를 옮긴 뒤 아래 할 일 체크' ((Get-EdLines $ed)[7] -ceq '- [x] 표 아래 할 일') (Get-EdLines $ed)[7]
            # 표 위 세로 휠은 본문이 스크롤한다(실제 순서: 미리 보기 → 보통 이벤트)
            & $layout
            $holder = & $tableOf $ed.Live; $box = Get-WtMarkdownTableView $holder
            $sv = & $em { param($v) Get-WtMemoScroller $v } $ed.Live
            $sv.ScrollToTop(); & $layout
            $run = (Find-EdText $box 'SRV-01').Pointer.Parent
            foreach ($ev in [Windows.UIElement]::PreviewMouseWheelEvent, [Windows.UIElement]::MouseWheelEvent) {
                $a = [Windows.Input.MouseWheelEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, -120); $a.RoutedEvent = $ev; $run.RaiseEvent($a); if ($a.Handled) { break }
            }
            & $layout
            Assert-Ed 'NarrowTable: 표 위 세로 휠 → 본문 스크롤' ($sv.VerticalOffset -gt 0) "세로=$($sv.VerticalOffset)"
            # 읽기 보기 찾기: 표 칸 안에서 고르고 찾은 곳이 보이게 표를 가로로 옮긴다. 표 밖을 찾으면 표 칸 선택은 지운다
            $null = Set-WtMemoEditorMode $ed 'read'; & $layout
            $rholder = & $tableOf $ed.View; $rbox = Get-WtMarkdownTableView $rholder; $rscroll = $rholder.Child
            Open-WtMemoFind $ed
            $ed.Find.Query.Text = '끝칸글'; Sync-EdUi
            & $em { param($x) Invoke-WtMemoFind $x -Here } $ed
            & $layout
            $r = $rbox.Selection.Start.GetCharacterRect('Forward'); $x = $rbox.TranslatePoint([Windows.Point]::new($r.X, 0), $rscroll).X
            Assert-Ed 'NarrowTable 읽기 찾기: 표 칸 안에서 고르고 찾은 곳이 보이게 가로로 옮김' (
                $rbox.Selection.Text -ceq '끝칸글' -and $ed.View.Selection.IsEmpty -and $rscroll.HorizontalOffset -gt 0 -and $x -ge 0 -and $x -lt $rscroll.ViewportWidth -and $ed.Find.Count.Text -ceq '1/1') "선택=[$($rbox.Selection.Text)] 가로=$($rscroll.HorizontalOffset) x=$x 개수=$($ed.Find.Count.Text)"
            $ed.Find.Query.Text = '채움 문단 3'; Sync-EdUi
            & $em { param($x) Invoke-WtMemoFind $x -Here } $ed
            Assert-Ed 'NarrowTable 읽기 찾기: 표 밖을 찾으면 표 칸 선택을 지운다' ($rbox.Selection.IsEmpty -and $ed.View.Selection.Text -ceq '채움 문단 3') "표=[$($rbox.Selection.Text)] 본문=[$($ed.View.Selection.Text)]"
            $ed.Find.Regex.IsChecked = $true; $ed.Find.Query.Text = 'SRV-0\d'; Sync-EdUi
            & $em { param($x) Update-WtMemoFindCount $x } $ed
            Assert-Ed 'NarrowTable 읽기 찾기: 정규식도 표 칸 안 글을 센다' ($ed.Find.Total -eq 2) "개수=$($ed.Find.Total)"
        } finally {
            $ed.Find.Regex.IsChecked = $false
            & $em { param($x) Close-WtMemoFind $x } $ed
            Set-WtSetting 'memo.find.regex' $false
        }
    }
    # 편집 보기 표 가로 위치 기억(11-24 사용자): 섬을 열고 닫거나(고친 표는 새로 그려짐) 보기를 다시 그려도 표마다 그대로,
    # 창을 넓혀 칸에 다 들어가면 0, 다른 메모를 열면 처음부터
    Invoke-EdCase 'NarrowTable-RememberScroll' {
        $ed = New-EdEditor
        $ed.Root.Width = 320
        $rows = @('| 호스트 | 구간 | 확인 포트 | 담당 역할 | 비고 |', '| --- | --- | --- | --- | --- |', '| SRV-01 | 내부망 | 443, 5985 | 웹 앞단 | 첫칸글 |', '| SRV-02 | 백업망 | 5432 | 데이터베이스 | 끝칸글 |')
        $text = Join-EdLines (@('# 두 표', '') + $rows + @('', '가운데 문단', '') + $rows)   # 표 줄 2..5 · 9..12
        $layout = { $win.UpdateLayout(); Sync-EdUi; $ed.Live.UpdateLayout(); Sync-EdUi; $win.UpdateLayout() }
        $scrolls = { @(Get-EdElements $ed.Live | Where-Object { Get-WtMarkdownTableView $_ } | ForEach-Object { $_.Child }) }
        $offsets = { (& $scrolls | ForEach-Object { [Math]::Round($_.HorizontalOffset) }) -join ',' }
        Set-EdText $ed $text; & $layout
        $s = & $scrolls
        $s[0].ScrollToHorizontalOffset(60); $s[1].ScrollToRightEnd(); & $layout
        $want = & $offsets
        Open-EdAt $ed 4 2; Send-EdText $ed 'X'; Close-Ed $ed; & $layout
        $afterEdit = & $offsets
        Open-EdAt $ed 11 2; Close-Ed $ed; & $layout
        $afterOpen = & $offsets
        $null = Set-WtMemoEditorMode $ed 'read'; $null = Set-WtMemoEditorMode $ed 'live'; & $layout
        $afterMode = & $offsets
        Assert-Ed 'NarrowTable-RememberScroll: 섬에서 고친 표 · 섬만 열고 닫은 표 · 보기를 다시 그린 뒤에도 표마다 가로 위치 그대로' (
            $want -match '^60,[1-9]' -and $afterEdit -ceq $want -and $afterOpen -ceq $want -and $afterMode -ceq $want) "처음=$want 고친 뒤=$afterEdit 열고 닫은 뒤=$afterOpen 보기 뒤=$afterMode"
        [void](Test-EdContract $ed '표 가로 위치 기억')
        $ed.Root.Width = 900; & $layout
        $wide = & $offsets
        $ed.Root.Width = 320; & $layout
        Open-EdAt $ed 4 2; Close-Ed $ed; & $layout
        Assert-Ed 'NarrowTable-RememberScroll: 창을 넓혀 칸에 다 들어가면 0, 다시 좁혀 섬을 열고 닫아도 0' ($wide -ceq '0,0' -and (& $offsets) -ceq '0,0') "넓힘=$wide 다시 좁힘=$(& $offsets)"
        $s = & $scrolls
        $s[0].ScrollToRightEnd(); & $layout
        Set-EdText $ed '다른 메모'; Set-EdText $ed $text; & $layout
        Assert-Ed 'NarrowTable-RememberScroll: 다른 메모를 열었다 오면 처음부터' ((& $offsets) -ceq '0,0') (& $offsets)
    }

    # ---- 상태 · 포커스 ----
    Invoke-EdCase '상태' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 6 3
        $st = Get-WtMemoEditorState $ed
        Assert-Ed '편집기 상태(실시간): 섬 커서의 줄 · 칸' ($st.Line -eq 6 -and $st.Col -eq 3) "$($st.Line):$($st.Col)"
        Set-EdText $ed $sampleText
        $null = Set-WtMemoEditorState $ed @{ Line = 9; Col = 2; Scroll = 0; Caret = $null }
        $null = Set-WtMemoEditorFocus $ed
        Assert-Ed '편집기 상태(실시간): 돌려놓고 포커스하면 그 자리에 섬' ((Get-EdCaret $ed) -eq '9:2') (Get-EdCaret $ed)
        Set-EdText $ed $sampleText
        $null = Set-WtMemoEditorState $ed @{ Line = 999; Col = 999; Scroll = 0 }
        Assert-Ed '편집기 상태: 범위 밖 줄 · 칸은 끝으로 줄인다' ($ed.Caret.Line -eq 25 -and $ed.Caret.Col -eq $sample[25].Length) "$($ed.Caret.Line):$($ed.Caret.Col)"
        $null = Set-WtMemoEditorMode $ed 'source'
        # 상태는 모드와 상관없이 줄 · 칸 (원문 칸에서는 그 자리의 글자 위치로 바꿔 넣는다)
        $null = Set-WtMemoEditorState $ed @{ Line = 2; Col = 3; Scroll = 0 }
        $st = Get-WtMemoEditorState $ed
        $want = (($ed.Source.Text -split "`r?`n")[0..1] | ForEach-Object { $_.Length + $(if ($ed.Source.Text.Contains("`r`n")) { 2 } else { 1 }) } | Measure-Object -Sum).Sum + 3
        Assert-Ed '편집기 상태(원문): 커서 줄 · 칸' ($st.Line -eq 2 -and $st.Col -eq 3 -and $ed.Source.CaretIndex -eq $want) "$($st.Line):$($st.Col) 커서 $($ed.Source.CaretIndex) 기대 $want"
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        Assert-Ed '편집기 상태: OnChanged를 부르지 않는다' ($ed.TestChanged -eq 0)
    }
    Invoke-EdCase '포커스 -End (섬이 열려 있을 때)' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 0 0
        $null = Set-WtMemoEditorFocus $ed -End
        Assert-Ed '편집기 포커스 -End: 섬이 열려 있어도 글 끝으로' ((Get-EdCaret $ed) -eq "25:$($sample[25].Length)") (Get-EdCaret $ed)
    } -Bug 'focus-end-with-island'

    # ---- 코드 울타리 ----
    Invoke-EdCase '코드 울타리 열기' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 3 $sample[3].Length
        Send-EdKey $ed Return
        Send-EdText $ed '```'
        Close-Ed $ed
        [void](Complete-EdRender $ed)
        [void](Test-EdContract $ed '울타리 열기')
        $kinds = @($ed.Units | ForEach-Object Kind) -join ','
        Assert-Ed '편집기 울타리: ``` 하나를 새로 열면 전체를 다시 나눈다 (아래가 코드로)' ($ed.Units[1].Kind -eq 'para' -and $ed.Units[2].Kind -eq 'code' -and $ed.Units[2].Start -eq 4) $kinds
        Invoke-EdCommand $ed 'Ctrl+Z'
        [void](Complete-EdRender $ed)
        Assert-Ed '편집기 울타리: 실행 취소로 원래대로' ((Get-EdText $ed) -ceq $sampleText -and $ed.Units.Count -eq 13)
        [void](Test-EdContract $ed '울타리 실행 취소')
        Open-EdAt $ed 13 3
        Send-EdKey $ed Back
        Close-Ed $ed
        [void](Complete-EdRender $ed)
        [void](Test-EdContract $ed '닫는 울타리 지우기')
    }
    Invoke-EdCase '코드 울타리 종류 바꾸기' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 11 0
        $b = $ed.IslandBox
        $b.Select(0, 3); $b.SelectedText = '~~~'
        Close-Ed $ed
        [void](Complete-EdRender $ed)
        Assert-EdContract $ed '편집기 울타리: ``` → ~~~ 로 바꾸면 아래도 다시 나눈다'
        Set-EdText $ed $sampleText
        Open-EdAt $ed 11 0
        $b = $ed.IslandBox
        $b.Select(0, 0); $b.SelectedText = '`'
        Close-Ed $ed
        [void](Complete-EdRender $ed)
        Assert-EdContract $ed '편집기 울타리: ``` → ```` 로 늘리면 아래도 다시 나눈다'
    } -Bug 'fence-kind-change'
    Invoke-EdCase '목록 아래 들여쓴 줄' {
        $ed = New-EdEditor
        Set-EdText $ed "- a`n`nb`n`nc"
        Open-EdAt $ed 2 0
        Send-EdText $ed '  '
        Close-Ed $ed
        Assert-EdContract $ed '편집기: 목록 아래 빈 줄 다음 줄을 들여쓰면(목록 항목에 이어지는 문단) 그 목록과 같이 다시 나눈다'
    } -Bug 'list-continuation'
    Invoke-EdCase '빈 목록 항목 옆 고치기' {
        $ed = New-EdEditor
        Set-EdText $ed "x`n`n1. `n> q"
        Open-EdAt $ed 3 3
        Send-EdText $ed 'a'
        Close-Ed $ed
        Assert-EdContract $ed '편집기: 빈 목록 항목(1. ) 바로 아래를 고쳐도 글 전체로 나눈 것과 같다'
    } -Bug 'empty-list-item'
    Invoke-EdCase 'HTML 주석 열기' {
        $ed = New-EdEditor
        Set-EdText $ed $sampleText
        Open-EdAt $ed 3 $sample[3].Length
        Send-EdKey $ed Return
        Send-EdText $ed '<!--'
        Close-Ed $ed
        [void](Complete-EdRender $ed)
        Assert-EdContract $ed '편집기: <!-- 를 열면 아래(닫는 --> 까지)도 다시 나눈다'
    } -Bug 'html-comment-open'

    # ---- Enter로 블록이 나뉠 때: 커서가 있는 블록만 원문, 나머지는 바로 그린다 ----
    Invoke-EdCase 'Enter: 제목 뒤 · 코드 블록 쓰기' {
        $ed = New-EdEditor
        Set-EdText $ed '# 임'
        Open-EdAt $ed 0 3
        Send-EdKey $ed Return
        [void](Test-EdContract $ed '제목 뒤 Enter')
        Assert-Ed '편집기 Enter: 제목 끝에서 Enter를 치면 제목은 바로 그리고 섬은 새 줄만 (본문 글꼴)' ((Get-EdText $ed) -ceq "# 임`n" -and $ed.Island.Start -eq 1 -and $ed.Island.First -eq 1 -and (Get-EdCaret $ed) -eq '1:0' -and (Get-EdIslandStyle $ed) -eq 'Memo.Island') "섬 $($ed.Island.Start)..$($ed.Island.End) First $($ed.Island.First) 커서 $(Get-EdCaret $ed) $(Get-EdIslandStyle $ed)"
        # ``` 자동 닫기 → 언어 → Enter → 코드 (실제 입력처럼 ` 를 하나씩)
        foreach ($ch in '`', '`', '`') { Send-EdText $ed $ch }
        Send-EdText $ed 'python'
        Send-EdKey $ed Return
        Send-EdText $ed 'print(1)'
        [void](Test-EdContract $ed '코드 블록 쓰는 중')
        Assert-Ed '편집기 Enter: 코드 블록을 쓰는 동안 제목은 그린 그대로, 섬은 코드 블록만 (코드 글꼴)' ((Get-EdText $ed) -ceq "# 임`n``````python`nprint(1)`n``````" -and $ed.Island.Start -eq 1 -and @($ed.IslandBox.Text -split "\r?\n").Count -eq 3 -and (Get-EdIslandStyle $ed) -eq 'Memo.IslandCode') "글 [$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($ed.Island.Start)..$($ed.Island.End) $(Get-EdIslandStyle $ed)"
        # 닫는 울타리 뒤에서 Enter → 코드 블록 밖 글
        Set-EdCaret $ed 3 3
        Send-EdKey $ed Return
        Send-EdText $ed '뒤 글'
        [void](Test-EdContract $ed '닫는 울타리 뒤 Enter')
        $code = @($ed.Units | Where-Object { $_.Kind -eq 'code' })
        Assert-Ed '편집기 Enter: 닫는 ``` 뒤에서 Enter를 치면 코드 블록은 바로 그리고, 새 줄은 코드 바탕 없이 본문 글꼴' ((Get-EdText $ed) -ceq "# 임`n``````python`nprint(1)`n```````n뒤 글" -and $code.Count -eq 1 -and $ed.Island.Start -eq 4 -and $ed.Island.First -eq 2 -and (Get-EdIslandStyle $ed) -eq 'Memo.Island') "섬 $($ed.Island.Start)..$($ed.Island.End) First $($ed.Island.First) $(Get-EdIslandStyle $ed)"
        # 둘째 백틱은 커서만 옮기므로 변경 알림을 만들지 않는다.
        Assert-Ed '편집기 Enter: 블록을 나눠도 OnChanged는 고칠 때마다 한 번씩' ($ed.TestChanged -eq 8) "$($ed.TestChanged)"
        Close-Ed $ed
        [void](Test-EdContract $ed '코드 블록 쓰고 닫기')
        $guard = 0
        while ($ed.Undo.Count -and $guard -lt 50) { Invoke-EdCommand $ed 'Ctrl+Z'; $guard++ }
        Assert-Ed '편집기 Enter: 블록을 나눈 뒤에도 실행 취소를 끝까지 하면 처음 글' ((Get-EdText $ed) -ceq '# 임') "($guard 번) [$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '코드 블록 실행 취소 끝')
    }
    Invoke-EdCase 'Enter-InFence' {
        $ed = New-EdEditor
        foreach ($mark in '```', '~~~') {
            Set-EdText $ed ("$($mark)xml", '앞', '뒤', $mark, '', '다음' -join "`n")
            Open-EdAt $ed 1 1
            $island = $ed.Island
            $next = $ed.Units[1]
            Send-EdKey $ed Return
            Send-EdText $ed '<!--'
            Sync-EdUi
            Assert-Ed "코드 안 Enter: $mark 한 블록이면 같은 입력칸과 포커스 유지" (
                (& $em { param($x) Test-WtMemoSingleFence $x } $ed.IslandBox.Text) -and
                [object]::ReferenceEquals($island, $ed.Island) -and $ed.IslandBox.IsKeyboardFocused -and
                (Get-EdText $ed) -ceq "$($mark)xml`n앞`n<!--`n뒤`n$mark`n`n다음")
            Close-Ed $ed
            Assert-Ed '코드 안 HTML 주석: 뒤 문단은 그대로 둔다' ([object]::ReferenceEquals($next, $ed.Units[1]))
            Assert-EdContract $ed '코드 안 줄바꿈 뒤 문서 약속'
            Open-EdAt $ed 1 1
            $ed.IslandBox.SelectedText = "`r`n$mark`r`n문단"
            $ed.IslandBox.Select($ed.IslandBox.Text.IndexOf('문단'), 0)
            Sync-EdUi
            Assert-Ed '중간에 닫는 울타리를 넣으면 코드 밖의 편집 칸으로 바뀐다' (
                $ed.Island.Start -eq 3 -and $ed.Island.Style -ne 'Memo.IslandCode')
            Close-Ed $ed
            Assert-EdContract $ed '중간의 닫는 울타리 뒤 문서 약속'
        }
    }
    Invoke-EdCase 'Enter: 코드 블록 섬에서 닫는 울타리 뒤' {
        $ed = New-EdEditor
        Set-EdText $ed "``````ps`nGet-Date`n``````"
        Open-EdAt $ed 2 3
        $codeSection = $ed.Sections[0]
        $before = Get-EdIslandStyle $ed
        Send-EdKey $ed Return
        Assert-Ed '닫는 울타리 뒤 Enter: 그대로인 코드 블록은 다시 그리지 않는다' ([object]::ReferenceEquals($codeSection, $ed.Sections[0]))
        Send-EdText $ed 'abc'
        [void](Test-EdContract $ed '코드 섬 닫는 울타리 뒤')
        Assert-Ed '편집기 Enter: 코드 블록 섬의 닫는 ``` 뒤 Enter → 그 줄은 코드 섬 밖 (코드 바탕 없음)' ($before -eq 'Memo.IslandCode' -and $ed.Island.Start -eq 3 -and $ed.Island.First -eq 1 -and (Get-EdIslandStyle $ed) -eq 'Memo.Island') "처음 $before → 섬 $($ed.Island.Start)..$($ed.Island.End) First $($ed.Island.First) $(Get-EdIslandStyle $ed)"
        Close-Ed $ed
        Assert-Ed '편집기 Enter: 닫는 ``` 뒤 글은 코드 블록 밖 문단' ((Get-EdText $ed) -ceq "``````ps`nGet-Date`n```````nabc" -and (@($ed.Units | ForEach-Object Kind) -join ',') -eq 'code,para') (@($ed.Units | ForEach-Object Kind) -join ',')
        [void](Test-EdContract $ed '코드 섬 닫기')
    }
    Invoke-EdCase '코드 블록 아래 빈 줄 누르기' {
        $ed = New-EdEditor
        Set-EdText $ed "``````ps`nGet-Date`n```````n"
        Open-EdAt $ed 3 0
        [void](Test-EdContract $ed '코드 아래 빈 줄 섬')
        Assert-Ed '편집기 섬: 코드 블록 아래 빈 줄에서 열면 그 빈 줄만 (코드 블록은 그린 그대로, 본문 글꼴)' ($ed.Island.Start -eq 3 -and $ed.Island.End -eq 4 -and $ed.Island.First -eq 1 -and (Get-EdIslandStyle $ed) -eq 'Memo.Island') "섬 $($ed.Island.Start)..$($ed.Island.End) First $($ed.Island.First) $(Get-EdIslandStyle $ed)"
        Send-EdText $ed 'abc'
        Close-Ed $ed
        Assert-Ed '편집기 섬: 코드 블록 아래 빈 줄에 쓴 글은 문단' ((Get-EdText $ed) -ceq "``````ps`nGet-Date`n```````nabc" -and $ed.Units.Count -eq 2 -and $ed.Units[1].Kind -eq 'para')
        [void](Test-EdContract $ed '코드 아래 빈 줄에 쓰기')
    }
    Invoke-EdCase 'Enter: 목록 · 문단' {
        $ed = New-EdEditor
        Set-EdText $ed '- a'
        Open-EdAt $ed 0 3
        Send-EdKey $ed Return
        [void](Test-EdContract $ed '목록 Enter')
        Assert-Ed '편집기 Enter: 목록 이어 쓰기 뒤 앞 항목은 바로 그리고 섬은 새 항목만' ((Get-EdText $ed) -ceq "- a`n- " -and $ed.Island.Start -eq 1 -and $ed.Island.First -eq 1 -and (Get-EdCaret $ed) -eq '1:2') "섬 $($ed.Island.Start)..$($ed.Island.End) 커서 $(Get-EdCaret $ed)"
        Send-EdText $ed 'b'
        Invoke-EdCommand $ed 'Ctrl+Z'
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed '편집기 Enter: 목록 이어 쓰기를 나눈 뒤에도 실행 취소로 처음 글' ((Get-EdText $ed) -ceq '- a') (Get-EdText $ed)
        [void](Test-EdContract $ed '목록 Enter 실행 취소')
        Set-EdText $ed 'abc'
        Open-EdAt $ed 0 1
        Send-EdKey $ed Return
        Assert-Ed '편집기 Enter: 문단 가운데 Enter(같은 문단)는 섬 그대로' ((Get-EdText $ed) -ceq "a`nbc" -and $ed.Island.Start -eq 0 -and $ed.Island.End -eq 1 -and (Get-EdCaret $ed) -eq '1:0') "섬 $($ed.Island.Start)..$($ed.Island.End) 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '문단 가운데 Enter')
    }
    Invoke-EdCase 'Enter: 한글 조합 중' {
        $ed = New-EdEditor
        Set-EdText $ed '# 임'
        Open-EdAt $ed 0 3
        # 조합이 이어지는 동안 줄이 바뀌어도(입력기가 넣은 줄바꿈) 섬을 옮기지 않는다
        Send-EdComposition $ed Start
        $b = $ed.IslandBox
        $b.SelectedText = "`r`n"; $b.Select($b.Text.Length, 0)
        Sync-EdUi
        Assert-Ed '편집기 한글 조합: 조합 중에는 줄이 바뀌어도 섬을 나누지 않는다' ($ed.Island.Start -eq 0 -and [object]::ReferenceEquals($ed.IslandPanel.Parent, $ed.Island.Holder)) "섬 $($ed.Island.Start)..$($ed.Island.End)"
        Send-EdComposition $ed End '임'
        Sync-EdUi
        Assert-Ed '편집기 한글 조합: 조합이 끝나면 섬을 나눈다 (제목을 그림)' ($ed.Island.Start -eq 1 -and (Get-EdCaret $ed) -eq '1:0') "섬 $($ed.Island.Start)..$($ed.Island.End) 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '조합 끝난 뒤')
        # 조합 중 Enter(목록): 입력기가 줄을 바꾼 뒤의 목록 이어 쓰기가 먼저, 섬 나누기는 그 뒤
        Set-EdText $ed '- 가'
        Open-EdAt $ed 0 3
        & $em { param($x) Add-WtMemoImePending $x 'enter' } $ed.IslandBox
        $b = $ed.IslandBox
        $b.SelectedText = "`r`n"; $b.Select($b.Text.Length, 0)
        Sync-EdUi
        Assert-Ed '편집기 한글 조합 Enter(목록): 목록 이어 쓰기를 한 뒤 새 항목만 섬' ((Get-EdText $ed) -ceq "- 가`n- " -and $ed.Island.Start -eq 1 -and (Get-EdCaret $ed) -eq '1:2') "글 [$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($ed.Island.Start)..$($ed.Island.End) 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '조합 중 Enter 목록')
    }

    Invoke-EdCase 'Window-Deactivate' {
        # 숨은 HwndSource에는 Window가 없다. 활성 상태와 Activated만 대신하고 포커스 이동은 WPF를 거친다.
        $ed = New-EdEditor
        $ed.OnLeave = { param($one) $one.TestLeft++; $one.Saved = Get-WtMemoEditorText $one }
        $outside = [Windows.Controls.Button]::new()
        [void]$edHost.Children.Add($outside)
        $owner = [pscustomobject]@{ IsActive = $true; Dispatcher = $ed.Root.Dispatcher; Handler = $null }
        $owner | Add-Member ScriptMethod Add_Activated { param($handler) $this.Handler = $handler }
        $owner | Add-Member ScriptMethod Remove_Activated { param($handler) if ($this.Handler -eq $handler) { $this.Handler = $null } }
        $ed.TestWindow = $owner
        $original = & $em { ${function:Get-WtMemoEditorWindow} }
        try {
            & $em { function script:Get-WtMemoEditorWindow($Ed) { $Ed.TestWindow } }
            Set-EdText $ed ('```ps', 'Get-Date', '```' -join "`n")
            Open-EdAt $ed 1 8
            Sync-EdUi
            $island = $ed.Island
            $section = $ed.Sections[0]
            $ed.IslandBox.SelectedText = ' # 한글'
            $ed.IslandBox.Select(7, 4)
            [System.Windows.Input.Keyboard]::ClearFocus()
            $owner.IsActive = $false
            Sync-EdUi
            Assert-Ed '창 비활성화: 쓰던 칸이 붙어 있고 코드 블록을 다시 그리지 않은 채 마지막 입력까지 저장' (
                [object]::ReferenceEquals($island, $ed.Island) -and [object]::ReferenceEquals($island.Holder.Child, $ed.IslandPanel) -and
                [object]::ReferenceEquals($section, $ed.Sections[0]) -and $ed.TestLeft -eq 1 -and $ed.Saved.Contains('Get-Date # 한글') -and
                -not $ed.IslandBox.IsKeyboardFocused -and $owner.Handler)
            $owner.IsActive = $true
            $owner.Handler.Invoke($owner, [EventArgs]::Empty)
            Sync-EdUi
            Assert-Ed '창 복귀: 같은 입력칸 · 선택 영역 · 키보드 포커스 유지, 복귀 처리는 한 번만' (
                $ed.IslandBox.IsKeyboardFocused -and $ed.IslandBox.SelectedText -ceq 'Get-' -and -not $owner.Handler)
            [System.Windows.Input.Keyboard]::ClearFocus()
            $owner.IsActive = $false
            Sync-EdUi
            $owner.IsActive = $true
            $owner.Handler.Invoke($owner, [EventArgs]::Empty)
            [void]$ed.Live.Focus()
            Sync-EdUi
            Assert-Ed '창 복귀: 읽기 전용 본문으로 돌아온 키보드 포커스도 입력칸으로 옮긴다' (
                $ed.IslandBox.IsKeyboardFocused -and $ed.IslandBox.SelectedText -ceq 'Get-')
            [System.Windows.Input.Keyboard]::ClearFocus()
            $owner.IsActive = $false
            Sync-EdUi
            $owner.IsActive = $true
            $owner.Handler.Invoke($owner, [EventArgs]::Empty)
            [void]$outside.Focus()
            Sync-EdUi
            Assert-Ed '창 복귀: 다른 칸을 눌렀으면 포커스를 뺏지 않고 편집을 마친다' (
                $outside.IsKeyboardFocused -and -not $ed.Island -and $ed.TestLeft -eq 3)
            Assert-EdContract $ed '창 복귀 뒤 문서 약속'

            Open-EdAt $ed 1 0
            Sync-EdUi
            [System.Windows.Input.Keyboard]::ClearFocus()
            $owner.IsActive = $false
            Sync-EdUi
            Set-EdText $ed '다른 메모'
            & $em { param($x) Open-WtMemoIslandAt $x 0 1 -NoFocus } $ed
            $owner.IsActive = $true
            $owner.Handler.Invoke($owner, [EventArgs]::Empty)
            Sync-EdUi
            Assert-Ed '창 복귀: 다른 메모로 바뀌었으면 이전 포커스 요청은 무시' (
                -not $ed.IslandBox.IsKeyboardFocused -and $ed.Island -and (Get-EdText $ed) -ceq '다른 메모')
        } finally { & $em { param($body) Set-Item function:script:Get-WtMemoEditorWindow $body } $original }
    }

    Invoke-EdCase 'Section-Cache' {
        $ed = New-EdEditor
        Set-EdText $ed ('# 제목', '', '```ps', 'Get-Date', '```', '', '끝' -join "`n")
        $heading = $ed.Sections[0]
        foreach ($n in 1..5) {
            Open-EdAt $ed 3 8
            $ed.IslandBox.SelectedText = " # $n"
            Close-Ed $ed
        }
        Assert-Ed '부분 갱신: 수정 전 코드 블록은 캐시에 남지 않고 다른 블록은 그대로' (
            $ed.Cache.Count -eq 3 -and [object]::ReferenceEquals($heading, $ed.Sections[0]) -and
            -not @($ed.Cache.Values | Where-Object { -not $ed.Sections.Contains($_) }).Count) "캐시 $($ed.Cache.Count)개"
        Invoke-EdCommand $ed 'Ctrl+Z'
        Close-Ed $ed
        Assert-Ed '전체 갱신: 실행 취소 뒤에도 지금 문서의 블록만 남기고 제목 재사용' (
            $ed.Cache.Count -eq 3 -and [object]::ReferenceEquals($heading, $ed.Sections[0]) -and
            -not @($ed.Cache.Values | Where-Object { -not $ed.Sections.Contains($_) }).Count)
        Assert-EdContract $ed '캐시 정리 뒤 문서 약속'
        # 선택 영역이 같은 문단 두 개를 덮으면 두 Section 모두 Parent가 비어도 각자 자리가 있다.
        Set-EdText $ed '첫째'
        Open-EdAt $ed 0 0
        $ed.IslandBox.Text = "같음`r`n`r`n같음`r`n`r`n뒤"
        $ed.IslandBox.Select(0, 8)
        Sync-EdUi
        Assert-Ed '같은 원문의 두 문단을 함께 고를 때도 서로 다른 Section을 쓴다' (
            $ed.Island.Last -eq 1 -and -not [object]::ReferenceEquals($ed.Sections[0], $ed.Sections[1]))
        Close-Ed $ed
        Assert-EdContract $ed '같은 문단 두 개를 돌려놓은 뒤 문서 약속'
    }

    Invoke-EdCase 'Ime-DeferredLeave' {
        $ed = New-EdEditor
        $ed.OnLeave = { param($one) $one.TestLeft++; $one.Saved = Get-WtMemoEditorText $one }
        $outside = [System.Windows.Controls.Button]::new()
        [void]$edHost.Children.Add($outside)
        Set-EdText $ed ('```text', '가', '```' -join "`n")
        Open-EdAt $ed 1 1
        Sync-EdUi
        $island = $ed.Island
        Send-EdComposition $ed Start
        [void]$outside.Focus()
        Assert-Ed '한글 입력 중 이탈: 포커스 이벤트가 돌아올 때까지 입력칸이 원래 문서에 붙어 있다' (
            $outside.IsKeyboardFocused -and [object]::ReferenceEquals($island.Holder.Child, $ed.IslandPanel) -and $ed.TestLeft -eq 0)
        # 입력기가 마지막 음절과 줄바꿈을 반영한 뒤에만 원문을 거두고 저장해야 한다.
        $ed.IslandBox.SelectedText = "나`r`n다"
        Sync-EdUi
        $expected = '```text', '가나', '다', '```' -join "`n"
        Assert-Ed '한글 입력 중 이탈: 마지막 음절까지 한 번 저장하고 포커스는 밖에 둔다' (
            $ed.Saved -ceq $expected -and (Get-EdText $ed) -ceq $expected -and -not $ed.Island -and $ed.TestLeft -eq 1 -and $outside.IsKeyboardFocused
        ) "저장=[$($ed.Saved)] 본문=[$(Get-EdText $ed)] 섬=$([bool]$ed.Island) 횟수=$($ed.TestLeft) 외부포커스=$($outside.IsKeyboardFocused)"
        [void](Test-EdContract $ed '한글 코드 블록 이탈')

        Open-EdAt $ed 1 0
        Sync-EdUi
        $island = $ed.Island
        $ed.IslandBox.Select(0, 3)
        [void]$outside.Focus()
        [void]$ed.IslandBox.Focus()
        Sync-EdUi
        Assert-Ed '이탈 직후 복귀: 입력칸과 선택을 유지한다' (
            [object]::ReferenceEquals($ed.Island, $island) -and $ed.IslandBox.SelectionLength -eq 3 -and $ed.TestLeft -eq 1)
        [void]$outside.Focus()
        Set-WtMemoEditorText $ed '다음 메모'
        Open-EdAt $ed 0 0
        Sync-EdUi
        Assert-Ed '메모 교체: 이전 이탈 예약은 새 메모를 닫거나 저장하지 않는다' (
            $ed.IslandBox.IsKeyboardFocused -and $ed.Island -and (Get-EdText $ed) -ceq '다음 메모' -and $ed.TestLeft -eq 1)
    }

    Invoke-EdCase 'Ime-PendingTarget' {
        $ed = New-EdEditor
        Set-EdText $ed '- 가'
        Open-EdAt $ed 0 3
        Send-EdComposition $ed Start
        & $em { param($box) Add-WtMemoImePending $box 'enter' } $ed.IslandBox
        $ed.IslandBox.SelectedText = "`r`n"; $ed.IslandBox.Select($ed.IslandBox.Text.Length, 0)
        Sync-EdUi
        Assert-Ed '한글 목록: 디스패처가 돌아도 조합이 계속되는 동안에는 줄을 고치지 않는다' ((Get-EdText $ed) -ceq "- 가`n")
        Send-EdComposition $ed End '가'
        Sync-EdUi
        Assert-Ed '한글 목록: 조합이 확정되면 한 번만 목록을 이어 쓴다' ((Get-EdText $ed) -ceq "- 가`n- ")

        foreach ($mode in 'live', 'source') {
            Set-WtMemoEditorMode $ed $mode
            Set-WtMemoEditorText $ed '- 가'
            Set-WtMemoEditorFocus $ed -End
            $box = Get-EdBox $ed
            & $em { param($b) Add-WtMemoImePending $b 'enter' } $box
            # 같은 TextBox를 쓰는 다음 메모가 마침 줄바꿈으로 끝나도 옛 Enter를 적용하면 안 된다.
            Set-WtMemoEditorText $ed "- 다른 항목`r`n"
            if ($mode -eq 'live') {
                & $em { param($x) Open-WtMemoIsland $x 0 2 1 0 } $ed
            }
            $box.Select($box.Text.Length, 0)
            Sync-EdUi
            Assert-Ed "한글 Enter 예약: $mode 새 메모에는 이전 목록 처리를 하지 않는다" ((Get-EdText $ed) -ceq "- 다른 항목`n")
        }
    }

    Invoke-EdCase 'Ime-BlockFocusHandoff' {
        $ed = New-EdEditor
        $ed.IslandBox.Add_LostKeyboardFocus({
            param($s, $e)
            $x = $s.Tag
            if ($x.CommitOnBlur -and $x.Island -and $x.Live.Document.Blocks.Contains($x.Island.Holder)) {
                $s.SelectedText = '글'
                $x.CommitOnBlur = $false
            }
        })
        foreach ($target in 'block', 'undo', 'source') {
            Set-EdText $ed "한`n`n다음"
            Open-EdAt $ed 0 1
            Sync-EdUi
            $ed.CommitOnBlur = $true
            $expected = "한글`n`n다음"
            switch ($target) {
                'block' { Open-EdAt $ed 2 0 }
                'source' { Set-WtMemoEditorMode $ed 'source' }
                'undo' {
                    $ed.IslandBox.SelectedText = ' '
                    $ed.IslandBox.Select($ed.IslandBox.Text.Length, 0)
                    Invoke-EdCommand $ed 'Ctrl+Z'
                    Assert-Ed '실행 취소: 포커스 이동 중 확정된 글자로 실행 취소 기록이 섞이지 않는다' ((Get-EdText $ed) -ceq "한`n`n다음")
                    Invoke-EdCommand $ed 'Ctrl+Y'
                    $expected = "한 글`n`n다음"
                }
            }
            Sync-EdUi
            Assert-Ed "입력 중 $target 이동: 입력칸이 붙어 있을 때 포커스를 넘겨 마지막 글자를 보존한다" (
                -not $ed.CommitOnBlur -and (Get-EdText $ed) -ceq $expected -and (Get-EdBox $ed).IsKeyboardFocused)
        }
    }

    # ---- 긴 글: 나눠 그리기 ----
    Invoke-EdCase '긴 글' {
        $ed = New-EdEditor
        $null = Set-WtMemoEditorText $ed $longText
        $partial = $ed.Rendered -lt $ed.Units.Count
        [void](Test-EdContract $ed '긴 글 처음')
        Assert-Ed '편집기 긴 글: 처음에는 앞쪽만 그린다' $partial "($($ed.Rendered)/$($ed.Units.Count))"
        Assert-Ed '편집기 긴 글: 나눠 그리기가 끝나고 사이사이 문서 약속이 지켜진다' (Complete-EdRender $ed -Check) "($($ed.Rendered)/$($ed.Units.Count))"
        Assert-Ed '편집기 긴 글: 단위 560개 · 글 그대로' ($ed.Units.Count -eq 560 -and @($ed.Live.Document.Blocks).Count -eq 560 -and (Get-EdText $ed) -ceq $longText) "($($ed.Units.Count))"
        [void](Test-EdContract $ed '긴 글 다 그림')

        # 섬을 연 채로 나눠 그리기
        $null = Set-WtMemoEditorText $ed $longText
        Open-EdAt $ed 2 0
        Send-EdText $ed '앞'
        [void](Test-EdContract $ed '긴 글 위쪽 섬')
        Assert-Ed '편집기 긴 글: 위쪽 섬을 연 채로 나눠 그리기' (Complete-EdRender $ed -Check -Where '섬 연 채로 나눠 그리기')
        Close-Ed $ed
        [void](Test-EdContract $ed '긴 글 위쪽 섬 닫기')

        # 아직 안 그린 곳에 섬 열기 · 줄 늘리기 · 닫기
        $null = Set-WtMemoEditorText $ed $longText
        $target = $ed.Units[[Math]::Min($ed.Units.Count - 1, $ed.Rendered + 20)]
        Open-EdAt $ed $target.Start 0
        [void](Test-EdContract $ed '안 그린 곳에 섬')
        Send-EdText $ed '- 새 항목'
        Send-EdKey $ed Return
        Close-Ed $ed
        [void](Test-EdContract $ed '안 그린 곳 섬 닫기')
        Assert-Ed '편집기 긴 글: 안 그린 곳을 고쳐도 끝까지 그린다' (Complete-EdRender $ed -Check -Where '안 그린 곳 고친 뒤')
        $lineAt = $target.Start
        # 어느 단위가 걸리는지는 처음에 그린 양(시간)에 따라 다르다. 목록 항목이면 줄 처음 = 글 맨 앞(표지 뒤)이라 친 글이 표지 뒤에 들어간다
        Assert-Ed '편집기 긴 글: 고친 줄이 그 자리에' ((Get-EdLines $ed)[$lineAt] -match '^(?:[ \t]*(?:[-*+]|\d+[.)])[ \t]+(?:\[[ xX]\][ \t]+)?)?- 새 항목') "[$((Get-EdLines $ed)[$lineAt])] ($($target.Kind))"

        # 그린 끝 바로 앞 단위에서 줄을 늘려 닫기 (이웃이 아직 안 그린 단위)
        $null = Set-WtMemoEditorText $ed $longText
        $u = $ed.Units[$ed.Rendered - 1]
        Open-EdAt $ed ($u.End - 1) 0
        Send-EdKey $ed Return
        Send-EdKey $ed Return
        Close-Ed $ed
        [void](Test-EdContract $ed '그린 끝에서 줄 늘림')
        [void](Complete-EdRender $ed -Check -Where '그린 끝 고친 뒤')

        # Ctrl+End · PageUp/PageDown
        $null = Set-WtMemoEditorText $ed $longText
        Open-EdAt $ed 0 0
        Invoke-EdCommand $ed 'Ctrl+End'
        [void](Test-EdContract $ed '긴 글 Ctrl+End')
        Assert-Ed '편집기 긴 글: Ctrl+End는 끝까지 그리고 마지막 단위로' ($ed.Island.Start -eq ($long.Count - 2)) "$($ed.Island.Start)"
        Open-EdAt $ed 0 0
        $ed.Live.UpdateLayout()
        $seen = [System.Collections.Generic.List[int]]::new()
        $seen.Add($ed.Island.Start)
        # PageDown 키는 알려진 버그 pagedown-key로 처리되지 않아서, 키 처리기가 부를 함수를 직접 부른다
        foreach ($k in 'PageDown*', 'PageDown*', 'PageUp') {
            if ($k -eq 'PageUp') { Send-EdKey $ed PageUp } else { Invoke-EdCommand $ed $k }
            [void](Test-EdContract $ed $k)
            $seen.Add($(if ($ed.Island) { $ed.Island.Start } else { -1 }))
        }
        Assert-Ed '편집기 PageDown · PageUp: 한 화면씩 아래 · 위 단위로 섬을 옮긴다' ($seen[1] -gt $seen[0] -and $seen[2] -gt $seen[1] -and $seen[3] -lt $seen[2] -and $seen[3] -gt $seen[0]) ($seen -join ' → ')
        Assert-Ed '편집기 긴 글: 옮겨 다니기만 하면 글 그대로' ((Get-EdText $ed) -ceq $longText)
    }
    Invoke-EdCase 'PageDown 키' {
        $ed = New-EdEditor
        Set-EdText $ed $longText
        Open-EdAt $ed 0 0
        Sync-EdUi
        Send-EdKey $ed PageDown
        Assert-Ed '편집기 PageDown 키: 한 화면 아래 단위로 섬을 옮긴다' ($ed.Island.Start -gt 0) "섬 $($ed.Island.Start)"
    } -Bug 'pagedown-key'
    Invoke-EdCase 'PageDown: 끝에서 한 화면이 안 남았을 때' {
        $ed = New-EdEditor
        Set-EdText $ed $longText
        Open-EdAt $ed 0 0
        Invoke-EdCommand $ed 'Ctrl+End'
        Send-EdKey $ed PageUp
        $mid = $ed.Island.Start
        Invoke-EdCommand $ed 'PageDown*'
        Assert-Ed '편집기 PageDown: 마지막 화면에서는 마지막 단위로 간다' ($ed.Island.Start -eq ($long.Count - 2)) "PageUp 뒤 $mid → PageDown 뒤 $($ed.Island.Start) (마지막 단위 $($long.Count - 2))"
    } -Bug 'pagedown-near-end'

    Invoke-EdCase '닫히지 않은 코드 울타리' {
        $ed = New-EdEditor
        Set-EdText $ed "``````ps`ncode`n`npara"
        $kinds = @($ed.Units | ForEach-Object { '{0}-{1} {2}' -f $_.Start, $_.End, $_.Kind }) -join ', '
        Assert-Ed '편집기 단위: 닫히지 않은 ``` 는 글 끝까지 코드 한 단위 (읽기 모드와 같게)' ($kinds -eq '0-4 code') $kinds
    } -Bug 'unclosed-fence'

    Invoke-EdCase 'Callout-NewMemoKeepsFocus' {
        $ed = New-EdEditor
        Set-EdText $ed ''
        Open-EdAt $ed 0 0
        Sync-EdUi
        Send-EdText $ed '> [!note] Fresh Callout'
        Send-EdKey $ed Return
        Assert-Ed 'Callout-NewMemoKeepsFocus: 첫 Enter 뒤 인용 섬 · 커서 · 키보드 포커스 유지' (
            $ed.Island -and $ed.IslandBox.IsKeyboardFocused -and (Get-EdCaret $ed) -ceq '1:2' -and
            $ed.IslandBox.Text -ceq "> [!note] Fresh Callout`r`n> ") "섬=$([bool]$ed.Island) 포커스=$($ed.IslandBox.IsKeyboardFocused)"
        if (-not $ed.IslandBox.IsKeyboardFocused) { throw '둘째 줄을 받을 키보드 포커스가 없습니다.' }
        Send-EdText $ed 'Callout line content'
        Send-EdKey $ed Return 2
        # 인용 탈출은 빈 줄을 남긴다: 바로 아래 줄에 쓰면 콜아웃 문단에 이어지는 줄(lazy)이 되어 콜아웃 안에 그려진다(11-22 실사용 13)
        $exitFocus = $ed.Island -and $ed.IslandBox.IsKeyboardFocused -and (Get-EdCaret $ed) -ceq '3:0'
        if (-not $ed.IslandBox.IsKeyboardFocused) { throw '다음 문단을 받을 키보드 포커스가 없습니다.' }
        Send-EdText $ed 'Next paragraph text'
        Sync-EdUi
        Assert-Ed 'Callout-NewMemoKeepsFocus: 인용 탈출 뒤 다음 문단까지 입력 보존 · 포커스 유지' (
            $exitFocus -and $ed.Island -and $ed.IslandBox.IsKeyboardFocused -and
            (Get-EdText $ed) -ceq "> [!note] Fresh Callout`n> Callout line content`n`nNext paragraph text") "글=$((Get-EdText $ed).Replace("`n", '¶')) 커서=$(Get-EdCaret $ed)"
        Assert-EdContract $ed 'Callout-NewMemoKeepsFocus: 문서 약속'
        Close-Ed $ed
        $kinds = @($ed.Units | ForEach-Object { '{0}-{1} {2}' -f $_.Start, $_.End, $_.Kind }) -join ', '
        Assert-Ed 'QuoteExit-NextBlockOutside: 탈출 뒤 쓴 문단은 콜아웃 밖 단위' ($kinds -ceq '0-2 callout, 3-4 para') $kinds
    }
    # 11-22 재확인: 편집 보기에서 빈 목록 항목 Enter가 빈 줄을 안 남겨 다음 줄이 앞 항목 안으로 들어갔다(원문 보기는 됨).
    # 새 메모처럼 한 줄씩 쳐서 섬이 목록 항목 하나일 때도 원문 보기와 같은 글이 되어야 한다
    Invoke-EdCase 'ListExit-NewMemoBlankLine' {
        foreach ($item in '- 슬롯 확인', '- [ ] 슬롯 확인', '1. 슬롯 확인') {
            $ed = New-EdEditor
            Set-EdText $ed ''
            Open-EdAt $ed 0 0
            Sync-EdUi
            Send-EdText $ed '목록 시험'
            Send-EdKey $ed Return
            Send-EdText $ed $item
            Send-EdKey $ed Return 2
            $exitFocus = $ed.Island -and $ed.IslandBox.IsKeyboardFocused -and (Get-EdCaret $ed) -ceq '3:0'
            if (-not $ed.IslandBox.IsKeyboardFocused) { throw '다음 문단을 받을 키보드 포커스가 없습니다.' }
            Send-EdText $ed '문단 줄'
            Sync-EdUi
            Assert-Ed "ListExit-NewMemoBlankLine: $item 빈 항목 Enter = 빈 줄 · 다음 줄은 문단 · 포커스 유지" (
                $exitFocus -and $ed.IslandBox.IsKeyboardFocused -and (Get-EdText $ed) -ceq "목록 시험`n$item`n`n문단 줄") "글=$((Get-EdText $ed).Replace("`n", '¶')) 커서=$(Get-EdCaret $ed)"
            Assert-EdContract $ed "ListExit-NewMemoBlankLine: $item 문서 약속"
            Close-Ed $ed
            $kinds = @($ed.Units | ForEach-Object { '{0}-{1} {2}' -f $_.Start, $_.End, $_.Kind }) -join ', '
            Assert-Ed "ListExit-NewMemoBlankLine: $item 뒤 문단은 목록 밖 단위" ($kinds -match ', 3-4 para$') $kinds
        }
        # 위가 빈 줄이면 빈 줄을 더하지 않고 표지만 지운다(원문 보기 규칙과 같게)
        $ed = New-EdEditor
        Set-EdText $ed "메모`n`n- "
        Open-EdAt $ed 2 2
        Sync-EdUi
        Send-EdKey $ed Return
        Assert-Ed 'ListExit-NewMemoBlankLine: 빈 줄 아래 빈 항목은 표지만 지운다' ((Get-EdText $ed) -ceq "메모`n`n" -and (Get-EdCaret $ed) -ceq '2:0') "글=$((Get-EdText $ed).Replace("`n", '¶')) 커서=$(Get-EdCaret $ed)"
        Close-Ed $ed
    }
    Invoke-EdCase 'BlankCaret-EnterUpType' {
        foreach ($block in @(@('```ps', 'Get-Service', 'Get-Process', '```'), @('middle line'), @('## Heading'))) {
            $ed = New-EdEditor
            $initial = (@('intro line', '') + $block + @('', 'after line')) -join "`n"
            Set-EdText $ed $initial
            Open-EdAt $ed 2 0
            Send-EdKey $ed Return
            $afterEnter = (@('intro line', '', '') + $block + @('', 'after line')) -join "`n"
            Assert-Ed "BlankCaret-EnterUpType: $($block[0]) Enter는 블록 앞에 빈 줄 · 블록 커서 유지" (
                (Get-EdText $ed) -ceq $afterEnter -and (Get-EdCaret $ed) -ceq '3:0')
            Send-EdKey $ed Up
            Assert-Ed "BlankCaret-EnterUpType: $($block[0]) 바로 위 빈 줄 섬" (
                (Get-EdCaret $ed) -ceq '2:0' -and $ed.IslandBox.Text -ceq '' -and $ed.Island.Last -lt $ed.Island.First)
            Send-EdText $ed 'new text'
            $expected = (@('intro line', '', 'new text') + $block + @('', 'after line')) -join "`n"
            Assert-Ed "BlankCaret-EnterUpType: $($block[0]) 사이에 입력 · 원문 일치" ((Get-EdText $ed) -ceq $expected)
            Invoke-EdCommand $ed 'Ctrl+Z'
            Assert-Ed "BlankCaret-EnterUpType: $($block[0]) 입력 한 번 실행 취소" ((Get-EdText $ed) -ceq $afterEnter)
            Invoke-EdCommand $ed 'Ctrl+Z'
            Assert-Ed "BlankCaret-EnterUpType: $($block[0]) Enter 한 번 실행 취소" ((Get-EdText $ed) -ceq $initial)
            Invoke-EdCommand $ed 'Ctrl+Y'; Invoke-EdCommand $ed 'Ctrl+Y'
            Set-WtMemoEditorMode $ed source
            Assert-Ed "BlankCaret-EnterUpType: $($block[0]) 다시 실행 · 저장용 본문 · 원문 보기 일치" (
                (Get-EdText $ed) -ceq $expected -and $ed.Source.Text.Replace("`r`n", "`n") -ceq $expected)
            Set-WtMemoEditorMode $ed live
            Assert-EdContract $ed "BlankCaret-EnterUpType: $($block[0]) 문서 약속"
        }
    }
    Invoke-EdCase 'BlankCaret-Arrows' {
        $ed = New-EdEditor
        Set-EdText $ed (@('intro line', '', '', '```ps', 'Get-Service', 'Get-Process', '```', '', '', 'after line') -join "`n")
        Open-EdAt $ed 0 10
        foreach ($line in 1, 2, 3) {
            Send-EdKey $ed Down
            Assert-Ed "BlankCaret-Arrows: 아래로 $line 줄" ((Get-EdCaret $ed) -ceq "${line}:0")
        }
        Set-EdCaret $ed 6 3
        foreach ($line in 7, 8, 9) {
            Send-EdKey $ed Down
            Assert-Ed "BlankCaret-Arrows: 코드 아래 $line 줄" ((Get-EdCaret $ed) -ceq "${line}:0")
        }
        foreach ($line in 8, 7, 6) {
            Send-EdKey $ed Up
            Assert-Ed "BlankCaret-Arrows: 위로 $line 줄" ((Get-EdCaret $ed) -ceq "${line}:0")
        }
        Open-EdAt $ed 3 0
        foreach ($line in 2, 1) { Send-EdKey $ed Left; Assert-Ed "BlankCaret-Arrows: 왼쪽 빈 줄 $line" ((Get-EdCaret $ed) -ceq "${line}:0") }
        Send-EdKey $ed Left
        Assert-Ed 'BlankCaret-Arrows: 왼쪽 앞 블록 줄 끝' ((Get-EdCaret $ed) -ceq '0:10')
        foreach ($line in 1, 2, 3) { Send-EdKey $ed Right; Assert-Ed "BlankCaret-Arrows: 오른쪽 $line" ((Get-EdCaret $ed) -ceq "${line}:0") }
        foreach ($key in 'Up', 'Left', 'Down', 'Right') {
            $line = if ($key -in 'Up', 'Left') { 3 } else { 0 }
            $col = if ($key -eq 'Right') { 10 } else { 0 }
            Open-EdAt $ed $line $col; Close-Ed $ed
            [void]$ed.Live.Focus(); Sync-EdUi; Wait-EdModifiers
            $a = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $testSource, 0, [Windows.Input.Key]$key)
            $a.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
            $ed.Live.RaiseEvent($a); Sync-EdUi
            $want = if ($line) { '2:0' } else { '1:0' }
            Assert-Ed "BlankCaret-Arrows: 그린 보기 $key 빈 줄" ((Get-EdCaret $ed) -ceq $want -and $ed.IslandBox.Text -ceq '')
        }
        Assert-EdContract $ed 'BlankCaret-Arrows: 문서 약속'
    }
    Invoke-EdCase 'BlankCaret-ClickHeight' {
        foreach ($block in @(@('```ps', 'Get-Service', 'Get-Process', '```'), @('middle line'), @('## Heading'))) {
            $ed = New-EdEditor
            Set-EdText $ed ((@('intro line', '', '', '') + $block + @('', 'after line')) -join "`n")
            $h = [double]$ed.Live.FindResource('F.Memo.Body.LineHeight')
            $top = (Get-EdPoint $ed.Live 'intro line').Y + $h / 2
            $sec = $ed.Sections[1]
            $bottom = $sec.ContentStart.GetCharacterRect('Forward').Top
            if ($sec.Tag.Kind -eq 'code') { $bottom -= $sec.Blocks.FirstBlock.BorderThickness.Top }
            foreach ($line in 1..3) {
                $y = if ($line -eq 1) { ($top + $bottom - 2 * $h) / 2 } else { $bottom - (3.5 - $line) * $h }
                $p = [Windows.Point]::new(4, $y)
                $mouse = [pscustomobject]@{ OriginalSource = $ed.Live; Point = $p; Handled = $false }
                $mouse | Add-Member ScriptMethod GetPosition { param($el) $this.Point }
                & $em { param($s, $e) Invoke-WtMemoLiveMouseDown $s $e } $ed.Live $mouse
                & $em { param($s, $e) Invoke-WtMemoLiveMouseUp $s $e } $ed.Live $mouse
                Sync-EdUi
                Assert-Ed "BlankCaret-ClickHeight: $($block[0]) 높이별 빈 줄 $line" (
                    $mouse.Handled -and (Get-EdCaret $ed) -ceq "${line}:0" -and $ed.IslandBox.Text -ceq '' -and $ed.Island.Last -lt $ed.Island.First)
                Close-Ed $ed; $ed.Live.UpdateLayout()
            }
            # 섬을 열어 둔 상태에서도 남은 여백을 다른 빈 줄로 고른다.
            Open-EdAt $ed 1 0; $ed.Live.UpdateLayout()
            $p = [Windows.Point]::new(4, $bottom - $h / 2)
            $hit = & $em { param($x, $p) Find-WtMemoLiveHit $x $p } $ed $p
            Assert-Ed "BlankCaret-ClickHeight: $($block[0]) 빈 섬 뒤 남은 간격" ($hit.Line -eq 3 -and $hit.Col -eq 0)
            Close-Ed $ed
            Assert-EdContract $ed "BlankCaret-ClickHeight: $($block[0]) 문서 약속"
        }
    }
    Invoke-EdCase 'BlankCaret-DeleteLine' {
        foreach ($key in 'Back', 'Delete') {
            foreach ($line in 1..3) {
                $ed = New-EdEditor
                $initial = "intro line`n`n`n`n## Heading`n`nafter line"
                Set-EdText $ed $initial; Open-EdAt $ed $line 0
                Send-EdKey $ed $key
                Assert-Ed "BlankCaret-DeleteLine: $key 빈 줄 $line 한 줄만 삭제" (
                    (Get-EdText $ed) -ceq "intro line`n`n`n## Heading`n`nafter line")
                Assert-EdContract $ed "BlankCaret-DeleteLine: $key $line 문서 약속"
                Invoke-EdCommand $ed 'Ctrl+Z'
                Assert-Ed "BlankCaret-DeleteLine: $key $line 한 번 실행 취소" ((Get-EdText $ed) -ceq $initial -and (Get-EdCaret $ed) -ceq "${line}:0")
            }
        }
        foreach ($block in @(@('```ps', 'Get-Service', 'Get-Process', '```'), @('middle line'), @('## Heading'))) {
            $ed = New-EdEditor
            $initial = (@('intro line', '') + $block + @('', 'after line')) -join "`n"
            Set-EdText $ed $initial; Open-EdAt $ed 2 0
            Send-EdKey $ed Back
            Assert-Ed "BlankCaret-DeleteLine: $($block[0]) 앞 빈 줄만 삭제 · 블록 커서 유지" (
                (Get-EdText $ed) -ceq ((@('intro line') + $block + @('', 'after line')) -join "`n") -and (Get-EdCaret $ed) -ceq '1:0')
            Assert-EdContract $ed "BlankCaret-DeleteLine: $($block[0]) 문서 약속"
            Invoke-EdCommand $ed 'Ctrl+Z'
            Assert-Ed "BlankCaret-DeleteLine: $($block[0]) 블록 지우기 한 번 실행 취소" ((Get-EdText $ed) -ceq $initial)
        }
    }
    Invoke-EdCase 'BlankCaret-StableHeight' {
        foreach ($block in @(@('```ps', 'Get-Service', 'Get-Process', '```'), @('middle line'), @('## Heading'))) {
            foreach ($count in 1..3) {
                $ed = New-EdEditor
                Set-EdText $ed ((@('intro line') + @('') * $count + $block + @('', 'after line')) -join "`n")
                $y = (Get-EdPoint $ed.Live 'after line').Y
                foreach ($line in 1..$count) {
                    Open-EdAt $ed $line 0
                    $openY = (Get-EdPoint $ed.Live 'after line').Y
                    Close-Ed $ed
                    $closeY = (Get-EdPoint $ed.Live 'after line').Y
                    Assert-Ed "BlankCaret-StableHeight: $($block[0]) 빈 줄 $line/$count 열고 닫기" (
                        [Math]::Abs($openY - $y) -lt 2 -and [Math]::Abs($closeY - $y) -lt 2) "닫힘=$y 열림=$openY 다시닫힘=$closeY"
                }
            }
        }
    }
    Invoke-EdCase 'BlankCaret-RemainingLines' {
        foreach ($insert in 'new text', '## New heading', '- new item') {
            $ed = New-EdEditor
            Set-EdText $ed "intro line`r`n`r`n`r`n`r`n`r`n## Heading`r`n`r`nafter line"
            Open-EdAt $ed 2 0; Send-EdText $ed $insert; Close-Ed $ed
            $expected = "intro line`r`n`r`n$insert`r`n`r`n`r`n## Heading`r`n`r`nafter line"
            Assert-Ed "BlankCaret-RemainingLines: $insert 입력한 블록 · 위아래 남은 빈 줄 · 줄바꿈 유지" (
                (Get-WtMemoEditorText $ed) -ceq $expected -and $ed.Units.Count -eq 4 -and $ed.Units[1].Text -ceq $insert -and
                $ed.Units[1].Start -eq 2 -and $ed.Units[2].Start -eq 5)
            Assert-EdContract $ed "BlankCaret-RemainingLines: $insert 문서 약속"
        }
        foreach ($initial in "`n`n", "`n## Heading", "## Heading`n", '') {
            foreach ($key in 'Back', 'Delete') {
                $ed = New-EdEditor; Set-EdText $ed $initial
                $line = if ($initial.StartsWith('##')) { 1 } else { 0 }
                Open-EdAt $ed $line 0; Send-EdKey $ed $key
                $expected = if ($initial.Contains("`n")) { $initial.Remove($initial.IndexOf("`n"), 1) } else { '' }
                Assert-Ed "BlankCaret-RemainingLines: $key 처음 · 끝 · 빈 글에서 한 줄 삭제" ((Get-EdText $ed) -ceq $expected)
                Assert-EdContract $ed "BlankCaret-RemainingLines: $key 가장자리 문서 약속"
            }
        }
        $ed = New-EdEditor; Set-EdText $ed "`n`n"
        Open-EdAt $ed 2 0; Send-EdKey $ed Down; Send-EdKey $ed Right
        Assert-Ed 'BlankCaret-RemainingLines: 빈 글 끝에서 이동해도 같은 줄' ((Get-EdCaret $ed) -ceq '2:0')
    }
    Invoke-EdCase 'BlankSpacing-DefaultSeparator' {
        foreach ($blank in 0, 1, 3) {
            $ed = New-EdEditor
            $text = 'first paragraph' + ("`n" * ($blank + 1)) + "## Next`n`nafter"
            Set-EdText $ed $text
            $liveY = (Get-EdPoint $ed.Live 'Next').Y
            Set-WtMemoEditorMode $ed 'read'
            $readY = (Get-EdPoint $ed.View 'Next').Y
            Set-WtMemoEditorMode $ed 'live'
            [void](Complete-EdRender $ed)
            Open-EdAt $ed 0 0
            $openY = (Get-EdPoint $ed.Live 'Next').Y
            Close-Ed $ed
            $closeY = (Get-EdPoint $ed.Live 'Next').Y
            $h = [double]$ed.Live.FindResource('F.Memo.Body.LineHeight')
            $ok = [Math]::Abs($liveY - $readY - [Math]::Max(0, $blank - 1) * $h) -lt 2 -and
                [Math]::Abs($openY - $liveY) -lt 2 -and [Math]::Abs($closeY - $liveY) -lt 2
            $afterY = (Get-EdPoint $ed.Live 'after').Y
            Open-EdAt $ed ($blank + 1) 0
            $headingY = (Get-EdPoint $ed.Live 'after').Y
            Close-Ed $ed
            $ok = $ok -and [Math]::Abs($headingY - $afterY) -lt 2 -and [Math]::Abs((Get-EdPoint $ed.Live 'after').Y - $afterY) -lt 2
            if ($blank) {
                Open-EdAt $ed 1 0
                $blankY = (Get-EdPoint $ed.Live 'Next').Y
                Close-Ed $ed
                $ok = $ok -and [Math]::Abs($blankY - $liveY) -lt 2 -and [Math]::Abs((Get-EdPoint $ed.Live 'Next').Y - $liveY) -lt 2
            }
            Assert-Ed "BlankSpacing-DefaultSeparator: 빈 줄 $blank · 읽기 대비 추가 높이 · 섬 열고 닫기" $ok "읽기=$readY 편집=$liveY 열림=$openY 닫힘=$closeY 빈섬=$blankY 제목섬=$headingY/$afterY"
        }
    }
    Invoke-EdCase 'IslandContextMenu-KeepsEditing' {
        $ed = New-EdEditor
        Set-EdText $ed '본문'
        Open-EdAt $ed 0 1
        $ed.IslandBox.Select(0, 2)
        $island = $ed.Island
        $menu = $ed.IslandBox.ContextMenu
        # 팝업을 띄우지 않고 메뉴로의 LostKeyboardFocus 이벤트를 실제 입력칸에서 올린다.
        $menu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $menu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $outside = [System.Windows.Controls.Button]::new()
        [void]$edHost.Children.Add($outside)
        $ed.Busy++
        try { [void]$outside.Focus() } finally { $ed.Busy-- }
        $focusArgs = [System.Windows.Input.KeyboardFocusChangedEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, 0, $ed.IslandBox, $menu.Items[1])
        $focusArgs.RoutedEvent = [System.Windows.Input.Keyboard]::LostKeyboardFocusEvent
        $ed.IslandBox.RaiseEvent($focusArgs)
        # 11-24 둘째 판: 서식 › 하위 메뉴 항목으로 포커스가 가도 같은 편집기 메뉴다(하위 항목 → 서식 머리 → 메뉴)
        $format = @($menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '서식' })[0]
        $subArgs = [System.Windows.Input.KeyboardFocusChangedEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, 0, $ed.IslandBox, $format.Items[0])
        $subArgs.RoutedEvent = [System.Windows.Input.Keyboard]::LostKeyboardFocusEvent
        $ed.IslandBox.RaiseEvent($subArgs)
        Assert-Ed 'IslandContextMenu-KeepsEditing: 메뉴 · 서식 하위 메뉴 포커스가 섬을 닫지 않고 선택 · 한글 메뉴 유지' (
            [object]::ReferenceEquals($ed.Island, $island) -and $ed.IslandBox.SelectedText -ceq '본문' -and
            ($menu.Items.Header -join ',') -ceq '잘라내기,복사,붙여넣기,서식 없이 붙여넣기,서식,모두 선택' -and $ed.TestLeft -eq 0) "섬=$([bool]$ed.Island) 저장이탈=$($ed.TestLeft)"
        [void]$edHost.Children.Remove($outside)
        [void]$ed.IslandBox.Focus()
        $menu.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.ContextMenu]::ClosedEvent))
        Sync-EdUi
        Assert-Ed 'IslandContextMenu-KeepsEditing: 메뉴 닫은 뒤에도 섬 포커스 · 선택 유지' (
            [object]::ReferenceEquals($ed.Island, $island) -and $ed.IslandBox.IsKeyboardFocused -and $ed.IslandBox.SelectedText -ceq '본문')
    }

    Invoke-EdCase 'ListEnter-BeforeCallout' {
        $ed = New-EdEditor
        $initial = "- first`n- second`n`n> [!note] Notice`n> detail"
        Set-EdText $ed $initial
        $y = (Get-EdPoint $ed.Live 'Notice').Y
        Open-EdAt $ed 1 8
        # Enter 셋: 새 항목 · 빈 항목 끝내기(빈 줄을 남김, 11-22 규칙 · 원문 보기와 같게) · 빈 줄 = 줄 셋 늘어남
        Send-EdKey $ed Return 3
        Assert-Ed 'ListEnter-BeforeCallout: 원문 · 빈 줄 섬 · 블록 순서' (
            (Get-EdText $ed) -ceq "- first`n- second`n`n`n`n`n> [!note] Notice`n> detail" -and
            $ed.Island.Start -eq 2 -and @($ed.IslandBox.Text -split "\r?\n").Count -eq 3 -and $ed.Island.Last -lt $ed.Island.First -and
            ($ed.Units.Kind -join ',') -ceq 'list-item,list-item,callout') "글=$((Get-EdText $ed).Replace("`n", '¶')) 섬=$($ed.Island.Start)..$($ed.Island.End) 섬줄=$(@($ed.IslandBox.Text -split "\r?\n").Count)"
        $openY = (Get-EdPoint $ed.Live 'Notice').Y
        $boxHeight = $ed.IslandBox.ActualHeight; $holderPadding = $ed.Island.Holder.Padding
        Close-Ed $ed
        $closedY = (Get-EdPoint $ed.Live 'Notice').Y
        $h = [double]$ed.Live.FindResource('F.Memo.Body.LineHeight')
        Assert-Ed 'ListEnter-BeforeCallout: 빈 줄 높이 · 섬 닫아도 같은 간격' (
            [Math]::Abs($closedY - $y - 3 * $h) -lt 2 -and [Math]::Abs($openY - $closedY) -lt 2) "처음=$y 열림=$openY 닫힘=$closedY 줄=$h 상자=$boxHeight 여백=$holderPadding"
        Assert-EdContract $ed 'ListEnter-BeforeCallout: 문서 약속'
    }
    Invoke-EdCase 'HeadingEnter-BeforeCallout' {
        $ed = New-EdEditor
        Set-EdText $ed "# Section`r`n> [!note] Header Note`r`n> detail"
        $y = (Get-EdPoint $ed.Live 'Header Note').Y
        Open-EdAt $ed 0 9
        Send-EdKey $ed Return 3
        $openY = (Get-EdPoint $ed.Live 'Header Note').Y
        Assert-Ed 'HeadingEnter-BeforeCallout: 빈 줄 세 개 · 섬 범위 · 블록 순서' (
            (Get-EdText $ed) -ceq "# Section`n`n`n`n> [!note] Header Note`n> detail" -and
            $ed.Island.Start -eq 1 -and @($ed.IslandBox.Text -split "\r?\n").Count -eq 3 -and ($ed.Units.Kind -join ',') -ceq 'heading,callout') "글=$((Get-EdText $ed).Replace("`n", '¶')) 섬=$($ed.Island.Start)..$($ed.Island.End)"
        Close-Ed $ed
        $closedY = (Get-EdPoint $ed.Live 'Header Note').Y
        $h = [double]$ed.Live.FindResource('F.Memo.Body.LineHeight')
        Assert-Ed 'HeadingEnter-BeforeCallout: 기본 빈 줄을 뺀 두 줄 높이 · 섬 닫아도 같은 간격' (
            [Math]::Abs($closedY - $y - 2 * $h) -lt 2 -and [Math]::Abs($openY - $closedY) -lt 2) "처음=$y 열림=$openY 닫힘=$closedY"
        Assert-EdContract $ed 'HeadingEnter-BeforeCallout: 문서 약속'
    }
    Invoke-EdCase 'HeadingStartEnter-PreservesBlank' {
        $ed = New-EdEditor
        $initial = "## 제목`n`n본문"
        Set-EdText $ed $initial
        $y = (Get-EdPoint $ed.Live '본문').Y
        Open-EdAt $ed 0 0
        Send-EdKey $ed Return
        $openY = (Get-EdPoint $ed.Live '본문').Y
        Assert-Ed 'HeadingStartEnter-PreservesBlank: 앞 빈 줄 · 제목 섬 · 커서' (
            (Get-EdText $ed) -ceq "`n## 제목`n`n본문" -and $ed.Island.Start -eq 1 -and $ed.Island.End -eq 2 -and (Get-EdCaret $ed) -ceq '1:0')
        Close-Ed $ed
        $closedY = (Get-EdPoint $ed.Live '본문').Y
        $h = [double]$ed.Live.FindResource('F.Memo.Body.LineHeight')
        Assert-Ed 'HeadingStartEnter-PreservesBlank: 앞 빈 줄 높이 유지' (
            [Math]::Abs($closedY - $y - $h) -lt 2 -and [Math]::Abs($openY - $closedY) -lt 2) "처음=$y 열림=$openY 닫힘=$closedY"
        Invoke-EdCommand $ed 'Ctrl+Z'
        Close-Ed $ed
        Assert-Ed 'HeadingStartEnter-PreservesBlank: 실행 취소로 원문과 간격 복원' (
            (Get-EdText $ed) -ceq $initial -and [Math]::Abs((Get-EdPoint $ed.Live '본문').Y - $y) -lt 2)
        Assert-EdContract $ed 'HeadingStartEnter-PreservesBlank: 문서 약속'
    }
    Invoke-EdCase 'Callout-RenderOnExit' {
        $ed = New-EdEditor
        Set-EdText $ed "> [!note] Notice`n> detail"
        Open-EdAt $ed 1 8
        Send-EdKey $ed Return
        Assert-Ed 'Callout-RenderOnExit: 인용 안 작성 중에는 원문' ($ed.Island.Start -eq 0 -and $ed.IslandBox.Text.EndsWith('> '))
        Send-EdKey $ed Return
        Assert-Ed 'Callout-RenderOnExit: 두 번째 Enter 즉시 콜아웃을 그리고 빈 줄만 섬' (
            (Get-EdText $ed) -ceq "> [!note] Notice`n> detail`n`n" -and $ed.Island.Start -eq 2 -and $ed.Island.End -eq 4 -and (Get-EdCaret $ed) -ceq '3:0' -and
            $ed.Units[0].Kind -ceq 'callout' -and [object]::ReferenceEquals($ed.Live.Document.Blocks.FirstBlock, $ed.Sections[0]) -and
            (Get-EdPoint $ed.Live 'Notice').Y -ge 0) "글=$((Get-EdText $ed).Replace("`n", '¶')) 섬=$($ed.Island.Start)..$($ed.Island.End) 커서=$(Get-EdCaret $ed)"
        Assert-EdContract $ed 'Callout-RenderOnExit: 문서 약속'
        Set-EdText $ed '> plain'
        Open-EdAt $ed 0 7
        Send-EdKey $ed Return 2
        Assert-Ed 'Callout-RenderOnExit: 일반 인용도 탈출 즉시 그리고 빈 줄만 섬' (
            (Get-EdText $ed) -ceq "> plain`n`n" -and $ed.Island.Start -eq 1 -and $ed.Units[0].Kind -ceq 'quote' -and
            [object]::ReferenceEquals($ed.Live.Document.Blocks.FirstBlock, $ed.Sections[0])) "글=$((Get-EdText $ed).Replace("`n", '¶')) 섬=$($ed.Island.Start)..$($ed.Island.End)"
        # 탈출 뒤 바로 표를 쓰면 콜아웃 밖의 표다 (11-22 실사용 13: 표가 콜아웃 안으로 흡수됨). 편집 단위 · 읽기 보기가 같은 규칙
        Set-EdText $ed "> [!note] 주의사항`n> SRV-03 확인"
        Open-EdAt $ed 1 11
        Send-EdKey $ed Return 2
        foreach ($row in '| 서버 | 상태 |', '| --- | --- |', '| SRV-03 | 교체 |') { Send-EdText $ed $row; if ($row -notlike '*교체*') { Send-EdKey $ed Return } }
        Close-Ed $ed
        $kinds = @($ed.Units | ForEach-Object { '{0}-{1} {2}' -f $_.Start, $_.End, $_.Kind }) -join ', '
        $model = (ConvertTo-WtMarkdownModel (Get-EdText $ed)).Blocks
        Set-WtMemoEditorMode $ed 'read'
        $readTable = $null
        # 표는 가로 스크롤 칸(블록) 안 문서에 있다
        foreach ($b in $ed.View.Document.Blocks) { if ((Get-WtMarkdownTableView $b) -or ($b -is [System.Windows.Documents.Section] -and (Get-WtMarkdownTableView $b.Blocks.FirstBlock))) { $readTable = $b } }
        Assert-Ed 'QuoteExit-TableOutsideCallout: 콜아웃 → Enter 두 번 → 표는 콜아웃 밖 (편집 단위 · 모델 · 읽기 보기 맨 위 블록)' (
            $kinds -ceq '0-2 callout, 3-6 table' -and $model.Count -eq 2 -and $model[0].T -ceq 'callout' -and $model[1].T -ceq 'table' -and
            @($model[0].Blocks | Where-Object { $_.T -ceq 'table' }).Count -eq 0 -and $null -ne $readTable) "단위=$kinds 모델=$(@($model | ForEach-Object T) -join ',') 글=$((Get-EdText $ed).Replace("`n", '¶'))"
        Set-WtMemoEditorMode $ed 'live'
    }
    Invoke-EdCase 'BlankSpacing-LiveOnly' {
        $ed = New-EdEditor
        Set-EdText $ed "# Section`n`n`n`n> [!note] Notice`n> detail"
        $y = (Get-EdPoint $ed.Live 'Notice').Y
        Open-EdAt $ed 2 0
        $openY = (Get-EdPoint $ed.Live 'Notice').Y
        Close-Ed $ed
        Assert-Ed 'BlankSpacing-LiveOnly: 빈 간격 가운데 한 줄을 열고 닫아도 같은 높이' (
            [Math]::Abs($openY - $y) -lt 2 -and [Math]::Abs((Get-EdPoint $ed.Live 'Notice').Y - $y) -lt 2) "처음=$y 열림=$openY"
        Set-WtMemoEditorMode $ed 'read'
        $readY = (Get-EdPoint $ed.View 'Notice').Y
        Set-WtMemoEditorText $ed "# Section`n`n> [!note] Notice`n> detail"
        Assert-Ed 'BlankSpacing-LiveOnly: 읽기 보기의 복수 빈 줄 접기는 그대로' ([Math]::Abs((Get-EdPoint $ed.View 'Notice').Y - $readY) -lt 2)
    }
    Invoke-EdCase 'Backtick-Selection' {
        foreach ($mode in 'live', 'source') {
            $ed = New-EdEditor
            Set-WtMemoEditorMode $ed $mode
            Set-EdText $ed ' a '
            if ($mode -eq 'live') { Open-EdAt $ed 0 0 }
            $box = Get-EdBox $ed; $box.SelectAll()
            Send-EdText $ed '`'
            $wrapped = (Get-EdText $ed) -ceq ' `a` ' -and $box.SelectedText -ceq 'a'
            if ($mode -eq 'live') { Invoke-EdCommand $ed 'Ctrl+Z' } else { $box.Undo() }
            Assert-Ed "Backtick-Selection: $mode 앞뒤 공백은 밖에 · 안쪽 선택 · 한 번 취소" ($wrapped -and (Get-EdText $ed) -ceq ' a ')
            Set-EdText $ed "a`nb"
            if ($mode -eq 'live') { & $em { param($x) Open-WtMemoIsland $x 0 2 0 0 1 1 } $ed }
            $box = Get-EdBox $ed; $box.SelectAll()
            Send-EdText $ed '`'
            $wrapped = (Get-EdText $ed) -ceq ('```' + "`na`nb`n" + '```') -and $box.SelectedText.Replace("`r`n", "`n") -ceq "a`nb"
            if ($mode -eq 'live') { Invoke-EdCommand $ed 'Ctrl+Z' } else { $box.Undo() }
            Assert-Ed "Backtick-Selection: $mode 여러 줄 코드 블록 · 안쪽 선택 · 한 번 취소" ($wrapped -and (Get-EdText $ed) -ceq "a`nb")
        }
    }
    Invoke-EdCase 'Backtick-Pair' {
        foreach ($mode in 'live', 'source') {
            $ed = New-EdEditor
            Set-WtMemoEditorMode $ed $mode
            Set-EdText $ed ''
            if ($mode -eq 'live') { Open-EdAt $ed 0 0 }
            Send-EdText $ed '`'
            $box = Get-EdBox $ed
            $pair = $box.Text -ceq '``' -and $box.SelectionStart -eq 1
            Send-EdText $ed '`'
            $skip = $box.Text -ceq '``' -and $box.SelectionStart -eq 2
            Send-EdText $ed '`'
            $fence = (Get-EdText $ed) -ceq ('```' + "`n" + '```') -and $box.SelectionStart -eq 3
            if ($mode -eq 'live') { Invoke-EdCommand $ed 'Ctrl+Z' } else { $box.Undo() }
            Assert-Ed "Backtick-Pair: $mode 빈 짝 · 넘기기 · 세 번으로 여닫는 울타리 · 입력 한 번 취소" ($pair -and $skip -and $fence -and (Get-EdText $ed) -ceq '``')
            Set-EdText $ed ''
            if ($mode -eq 'live') { Open-EdAt $ed 0 0 }
            Send-EdText $ed '`'
            Send-EdKey $ed Back
            $deleted = (Get-EdText $ed) -ceq ''
            if ($mode -eq 'live') { Invoke-EdCommand $ed 'Ctrl+Z' } else { $box.Undo() }
            Assert-Ed "Backtick-Pair: $mode 직후 Backspace로 짝 삭제 · 삭제 한 번 취소" ($deleted -and (Get-EdText $ed) -ceq '``')
        }
    }
    # 실제 타자에서는 보통 글자도 PreviewTextInputStart → PreviewTextInput 순서로 온다. 시작 이벤트가 온 뒤에도 입력 보조는 돌아야 하고
    # (11-17 실제 화면에서 「조합 중」 검사 때문에 입력 보조가 모두 꺼졌던 회귀), 한글 확정 글에는 반응하지 않는다
    Invoke-EdCase 'Backtick-Ime' {
        foreach ($mode in 'live', 'source') {
            foreach ($typed in '`', '가') {
                $ed = New-EdEditor
                Set-WtMemoEditorMode $ed $mode
                Set-EdText $ed ''
                if ($mode -eq 'live') { Open-EdAt $ed 0 0 }
                $box = Get-EdBox $ed
                $tc = [System.Windows.Input.TextComposition]::new([System.Windows.Input.InputManager]::Current, $box, $typed)
                $start = [System.Windows.Input.TextCompositionEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $tc)
                $start.RoutedEvent = [System.Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent
                $box.RaiseEvent($start)
                $probe = @{ Handled = $false; Text = $typed }
                & $em { param($b, $e) Invoke-WtMemoBoxText $b $e } $box $probe
                if ($typed -ceq '`') { Assert-Ed "Backtick-Ime: $mode 시작 이벤트 뒤에도 백틱은 짝" ($probe.Handled -and $box.Text -ceq '``') "[$($box.Text)]" }
                else { Assert-Ed "Backtick-Ime: $mode 한글 확정 글에는 입력 보조 없음" (-not $probe.Handled -and $box.Text -ceq '') "[$($box.Text)]" }
            }
        }
    }
    Invoke-EdCase 'Ime-InputStartKeepsCommands' {
        foreach ($mode in 'live', 'source') {
            $ed = New-EdEditor; Set-WtMemoEditorMode $ed $mode
            Set-EdText $ed '- a'
            if ($mode -eq 'live') { Open-EdAt $ed 0 3 }
            $box = Get-EdBox $ed; $box.Select($box.Text.Length, 0)
            $tc = [Windows.Input.TextComposition]::new([Windows.Input.InputManager]::Current, $box, '')
            $args = [Windows.Input.TextCompositionEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $tc)
            $args.RoutedEvent = [Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent
            $box.RaiseEvent($args)
            Send-EdKey $ed Return
            $changed = (Get-EdText $ed) -ceq "- a`n- "
            $args = [Windows.Input.TextCompositionEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $tc)
            $args.RoutedEvent = [Windows.Input.TextCompositionManager]::PreviewTextInputEvent
            $box.RaiseEvent($args); Sync-EdUi
            Assert-Ed "Ime-InputStartKeepsCommands: $mode 일반 Enter는 시작 표시만으로 막지 않음 · 섬 나누기 정상" (
                $changed -and -not $ed.Composing -and (Get-EdText $ed) -ceq "- a`n- ")
        }
    }
    Invoke-EdCase 'FindRegex-Replacements' {
        $variants = @(
            @('(a)(b)', '\2-\1', 'b-a'), @('(a)(b)', '$2-$1', 'b-a'),
            @('(?<part>a)b', '${part}$$', 'a$'), @('(a)b', '\\1|\1|\n|\t|$$|\q', "\1|a|`n|`t|`$|\q")
        )
        foreach ($mode in 'live', 'source') {
            $ed = New-EdEditor; Set-WtMemoEditorMode $ed $mode
            Open-WtMemoFind $ed -Replace
            $ed.Find.Regex.IsChecked = $true; $ed.Find.Case.IsChecked = $false
            foreach ($variant in $variants) {
                Set-EdText $ed 'ab ab'
                $ed.Find.Query.Text = $variant[0]; $ed.Find.Replace.Text = $variant[1]
                & $em { param($x) Invoke-WtMemoReplace $x -All } $ed
                $changed = (Get-EdText $ed) -ceq ($variant[2] + ' ' + $variant[2]) -and $ed.Find.Count.Text -ceq '2개 바꿈'
                if ($mode -eq 'live') { Invoke-EdCommand $ed 'Ctrl+Z' } else { $ed.Source.Undo() }
                Assert-Ed "FindRegex-Replacements: $mode [$($variant[1])] · 모두 바꾸기 한 번 취소" ($changed -and (Get-EdText $ed) -ceq 'ab ab')
            }
            $ed.Find.Regex.IsChecked = $false
            Set-EdText $ed 'ab AB'; $ed.Find.Query.Text = 'ab'; $ed.Find.Replace.Text = '\1$n\n'
            & $em { param($x) Invoke-WtMemoReplace $x -All } $ed
            Assert-Ed "FindRegex-Replacements: $mode 일반 모드는 대소문자 무시 · 바꾸기 글 그대로" ((Get-EdText $ed) -ceq '\1$n\n \1$n\n')
        }
        Set-WtSetting 'memo.find.regex' $false
    }
    Invoke-EdCase 'FindRegex-Matches' {
        $ed = New-EdEditor; Set-WtMemoEditorMode $ed source
        Open-WtMemoFind $ed -Replace
        $ed.Find.Case.IsChecked = $false; $ed.Find.Regex.IsChecked = $false
        Set-EdText $ed 'a.b A.B axb'; $ed.Find.Query.Text = 'a.b'
        $literal = $ed.Find.Count.Text -match '(?:2개|/2)$'
        $ed.Find.Case.IsChecked = $true; $exact = $ed.Find.Count.Text -match '(?:1개|/1)$'
        $ed.Find.Regex.IsChecked = $true
        Assert-Ed 'FindRegex-Matches: 기본 글자 찾기 · 대소문자 · 정규식 토글' ($literal -and $exact -and $ed.Find.Count.Text -match '(?:2개|/2)$') "기본=$literal 구분=$exact 개수=$($ed.Find.Count.Text)"
        foreach ($nl in "`n", "`r`n") {
            Set-EdText $ed ("row1${nl}ROW2${nl}row3")
            $ed.Find.Case.IsChecked = $false; $ed.Find.Query.Text = '^row\d$'
            & $em { param($x) Invoke-WtMemoFind $x -Here } $ed
            $anchors = $ed.Find.Count.Text -match '/3$' -and $ed.Source.SelectedText -ceq 'row1'
            & $em { param($x) Invoke-WtMemoFind $x -Back } $ed
            $prev = $ed.Source.SelectedText -ceq 'row3'
            & $em { param($x) Invoke-WtMemoFind $x } $ed
            $next = $ed.Source.SelectedText -ceq 'row1'
            $ed.Find.Replace.Text = 'x'
            & $em { param($x) Invoke-WtMemoReplace $x } $ed
            Assert-Ed 'FindRegex-Matches: ^ $ 줄마다 · 이전/다음 순환 · 하나 바꾸기 실제 길이' ($anchors -and $prev -and $next -and (Get-EdText $ed) -ceq "x`nROW2`nrow3" -and $ed.Source.SelectedText -ceq 'ROW2')
        }
        Set-EdText $ed "a`nb"; $ed.Find.Query.Text = '^'; $ed.Find.Replace.Text = '>'
        & $em { param($x) Invoke-WtMemoFind $x } $ed
        $zeroNext = $ed.Source.SelectionStart -eq 2
        & $em { param($x) Invoke-WtMemoReplace $x -All } $ed
        Assert-Ed 'FindRegex-Matches: 길이 0인 일치도 다음으로 이동 · 모두 바꾸기 종료' ($zeroNext -and (Get-EdText $ed) -ceq ">a`n>b")
        Set-WtSetting 'memo.find.regex' $false; Set-WtSetting 'memo.find.case' $false
    }
    Invoke-EdCase 'FindRegex-Errors' {
        $ed = New-EdEditor; Set-WtMemoEditorMode $ed source; Set-EdText $ed 'ab'
        Open-WtMemoFind $ed -Replace; $ed.Find.Regex.IsChecked = $true
        foreach ($bad in '(', '[') {
            $ed.Find.Query.Text = $bad
            & $em { param($x) Invoke-WtMemoReplace $x -All } $ed
            Assert-Ed 'FindRegex-Errors: 틀린 식은 칸 오류 · 이유 툴팁 · 두 바꾸기 비활성 · 본문 보존' (
                $ed.Find.Count.Text -ceq '식 오류' -and $ed.Find.Count.ToolTip -and
                [Windows.Controls.Validation]::GetHasError($ed.Find.Query) -and $ed.Find.Query.ToolTip -and
                -not $ed.Find.One.IsEnabled -and -not $ed.Find.All.IsEnabled -and (Get-EdText $ed) -ceq 'ab')
        }
        $ed.Find.Query.Text = 'z'
        Assert-Ed 'FindRegex-Errors: 올바른 식으로 복구하면 0개 · 오류 지움 · 바꾸기 비활성 이유' (
            $ed.Find.Count.Text -ceq '0개' -and -not [Windows.Controls.Validation]::GetHasError($ed.Find.Query) -and
            -not $ed.Find.One.IsEnabled -and -not $ed.Find.All.IsEnabled -and
            $ed.Find.One.ToolTip -ceq '찾은 것이 없습니다.' -and $ed.Find.All.ToolTip -ceq '찾은 것이 없습니다.')
        $ed.Find.Query.Text = 'ab'
        Assert-Ed 'FindReplace-DisabledTips: 일치하면 활성 · 정상 툴팁 복원 · 꺼진 단추도 툴팁 표시' (
            $ed.Find.One.IsEnabled -and $ed.Find.All.IsEnabled -and $ed.Find.One.ToolTip -ceq '고른 곳을 바꾸고 다음을 찾습니다 (Enter)' -and
            $ed.Find.All.ToolTip -ceq '찾은 것을 모두 바꿉니다' -and
            [Windows.Controls.ToolTipService]::GetShowOnDisabled($ed.Find.One) -and [Windows.Controls.ToolTipService]::GetShowOnDisabled($ed.Find.All))
        Set-EdText $ed (('a' * 50000) + '!')
        foreach ($slow in '(a+)+$', '^(a|aa)+$') {
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $ed.Find.Query.Text = $slow
            Assert-Ed 'FindRegex-Errors: 500ms 시간 한도 · 시간 초과 이유 · 바꾸기 비활성' (
                $ed.Find.Count.Text -ceq '식 오류' -and $ed.Find.Query.ToolTip -ceq '식이 너무 오래 걸립니다. 식을 좁히세요.' -and
                -not $ed.Find.One.IsEnabled -and -not $ed.Find.All.IsEnabled -and $watch.ElapsedMilliseconds -lt 3000) $watch.ElapsedMilliseconds
        }
        $ed.Find.Query.Clear(); Set-WtSetting 'memo.find.regex' $false
    }
    Invoke-EdCase 'FindRegex-KoreanReasons' {
        $ed = New-EdEditor; Set-EdText $ed 'SRV-01'
        Open-WtMemoFind $ed -Replace; $ed.Find.Regex.IsChecked = $true
        $cases = @(
            @('SRV-(', '닫는 괄호 )가 모자랍니다.'), @(')', '여는 괄호 (가 모자랍니다.'),
            @('[', '[ ]의 닫는 ]가 없습니다.'), @('*', '반복(* + ? {})할 글자가 앞에 없습니다.'),
            @('\', '끝의 \가 혼자 있습니다.'), @('\q', '정규식을 확인하세요. (2번째 글자 근처)')
        )
        $ok = $true; $details = [Collections.Generic.List[string]]::new()
        foreach ($case in $cases) {
            $ed.Find.Query.Text = $case[0]
            $ok = $ok -and $ed.Find.Query.ToolTip -ceq $case[1] -and $ed.Find.Count.ToolTip -ceq $case[1] -and
                $ed.Find.Count.Text -ceq '식 오류' -and $ed.Find.Count.Foreground.Color -eq $ed.Root.FindResource('B.Status.Error.Text').Color -and
                -not $ed.Find.One.IsEnabled -and -not $ed.Find.All.IsEnabled -and
                $ed.Find.One.ToolTip -ceq '찾기 식을 고치면 바꿀 수 있습니다.' -and $ed.Find.All.ToolTip -ceq '찾기 식을 고치면 바꿀 수 있습니다.'
            $details.Add("$($case[0])=$($ed.Find.Query.ToolTip)")
        }
        Assert-Ed 'FindRegex-KoreanReasons: Error별 한국어 · Offset 대체 문구 · 오류 글자색 · 비활성 이유' $ok ($details -join ' | ')
        $ed.Find.Query.Clear(); Set-WtSetting 'memo.find.regex' $false
    }
    Invoke-EdCase 'FindRegex-Read' {
        $ed = New-EdEditor; Set-EdText $ed "one **Target** end`nTarget"
        Set-WtMemoEditorMode $ed read; Open-WtMemoFind $ed
        $ed.Find.Case.IsChecked = $false; $ed.Find.Regex.IsChecked = $true
        $ed.Find.Query.Text = '^target$'
        Assert-Ed 'FindRegex-Read: 줄 단위 앵커 · 굵게 Run 경계는 줄 시작 아님' ($ed.Find.Count.Text -ceq '1/1' -and $ed.View.Selection.Text -ceq 'Target')
        $ed.Find.Query.Text = 'one Target'; $across = $ed.Find.Count.Text -ceq '1/1'
        $ed.Find.Case.IsChecked = $true; $ed.Find.Query.Text = 'target'
        Assert-Ed 'FindRegex-Read: Run 사이 일치 · 대소문자 옵션' ($across -and $ed.Find.Count.Text -ceq '0개')
        Set-EdText $ed ''; $ed.Find.Query.Text = '('
        Assert-Ed 'FindRegex-Read: 빈 문서도 틀린 식 표시' ($ed.Find.Count.Text -ceq '식 오류')
        $ed.Find.Query.Clear(); Set-WtSetting 'memo.find.case' $false; Set-WtSetting 'memo.find.regex' $false
    }
    Invoke-EdCase 'FindOptions-Remember' {
        Set-WtSetting 'memo.find.case' $false; Set-WtSetting 'memo.find.regex' $false
        $ed = New-EdEditor; Set-EdText $ed 'ab'; Open-WtMemoFind $ed -Replace
        $original = & $em { ${function:Get-WtMemoEditorModifiers} }
        try {
            & $em { function script:Get-WtMemoEditorModifiers { [Windows.Input.ModifierKeys]::Alt } }
            foreach ($key in 'C', 'R') {
                $args = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $testSource, 0, [Windows.Input.Key]$key)
                $args.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
                $ed.Find.Query.RaiseEvent($args)
                Assert-Ed "FindOptions-Remember: Alt+$key 찾기 막대 키 경로로 토글" ($args.Handled -and (Get-WtSetting $(if ($key -ceq 'C') { 'memo.find.case' } else { 'memo.find.regex' })))
            }
            Wait-WtTestWrites; Initialize-WtSettings
            $restored = New-EdEditor
            Set-WtMemoEditorMode $restored source
            [void]$restored.Source.Focus(); Sync-EdUi
            $outside = & $em { param($x) Invoke-WtMemoFindOptionKey $x 'C' ([Windows.Input.ModifierKeys]::Alt) } $restored
            Assert-Ed 'FindOptions-Remember: 다시 읽은 설정 · 새 편집기 기억 · 막대 밖 키 무시 · 접근성 이름' (
                $restored.Find.Case.IsChecked -and $restored.Find.Regex.IsChecked -and -not $outside -and
                [Windows.Automation.AutomationProperties]::GetAutomationId($restored.Find.Case) -ceq 'Memo-Find-Case' -and
                [Windows.Automation.AutomationProperties]::GetAutomationId($restored.Find.Regex) -ceq 'Memo-Find-Regex' -and
                [Windows.Automation.AutomationProperties]::GetName($restored.Find.Case) -ceq '대소문자 구분' -and
                [Windows.Automation.AutomationProperties]::GetName($restored.Find.Regex) -ceq '정규식')
        } finally {
            & $em { param($fn) Set-Item function:script:Get-WtMemoEditorModifiers $fn } $original
            Set-WtSetting 'memo.find.case' $false; Set-WtSetting 'memo.find.regex' $false
        }
    }
    Invoke-EdCase 'FindOptions-KeepsFocus' {
        $original = & $em { ${function:Get-WtMemoEditorModifiers} }
        function Send-FindKey([string]$Key, [Windows.Input.ModifierKeys]$Mods) {
            & $em { param($m) $script:findTestMods = $m } $Mods
            try {
                $target = [Windows.Input.Keyboard]::FocusedElement
                $args = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $testSource, 0, [Windows.Input.Key]$Key)
                if ($Mods -eq [Windows.Input.ModifierKeys]::Alt) {
                    [void][Windows.Input.KeyEventArgs].GetMethod('MarkSystem', [Reflection.BindingFlags]'Instance,NonPublic').Invoke($args, $null)
                }
                $args.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
                $target.RaiseEvent($args)
                $args.Handled
            } finally { & $em { $script:findTestMods = [Windows.Input.ModifierKeys]::None } }
        }
        function Drain-FindUi {
            $win.UpdateLayout()
            [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
            Wait-EdUi 20
            [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
        function Type-FindText([string]$Text) {
            foreach ($letter in $Text.ToCharArray()) {
                $target = [Windows.Input.Keyboard]::FocusedElement
                $tc = [Windows.Input.TextComposition]::new([Windows.Input.InputManager]::Current, $target, [string]$letter)
                foreach ($ev in [Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent,
                    [Windows.Input.TextCompositionManager]::PreviewTextInputEvent, [Windows.Input.TextCompositionManager]::TextInputEvent) {
                    $args = [Windows.Input.TextCompositionEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $tc)
                    $args.RoutedEvent = $ev; $target.RaiseEvent($args)
                    if ($ev -ne [Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent -and $args.Handled) { break }
                }
                Drain-FindUi
            }
        }
        try {
            & $em {
                $script:findTestMods = [Windows.Input.ModifierKeys]::None
                function script:Get-WtMemoEditorModifiers { $script:findTestMods }
            }
            foreach ($mode in 'live', 'source') {
                Set-WtSetting 'memo.find.case' $false; Set-WtSetting 'memo.find.regex' $false
                $ed = New-EdEditor; Set-WtMemoEditorMode $ed $mode
                $body = "# 서버`n`nSRV-01`n`nsrv-02`n`nSRV-03"
                Set-EdText $ed $body
                if ($mode -eq 'live') { Open-EdAt $ed 2 0 } else { [void]$ed.Source.Focus() }
                Drain-FindUi
                [void](Get-EdBox $ed).Focus()
                $opened = Send-FindKey H Control
                Drain-FindUi
                foreach ($option in $ed.Find.Case, $ed.Find.Regex) {
                    [void]$option.Focus(); $option.IsChecked = $true; Drain-FindUi
                }
                [void]$ed.Find.Query.Focus(); Type-FindText '^SRV'
                $typed = $opened -and $ed.Find.Bar.IsKeyboardFocusWithin -and $ed.Find.Query.Text -ceq '^SRV' -and
                    $ed.Find.Count.Text -match '(?:2개|/2)$' -and (Get-EdText $ed) -ceq $body
                $holder = if ($ed.Island) { $ed.Island.Holder } else { $null }
                # 글이 있는 상태의 옵션 클릭과 뒤따르는 입력도 실제 포커스를 받는 곳으로 보낸다.
                [void]$ed.Find.Case.Focus(); $ed.Find.Case.IsChecked = $false; Drain-FindUi
                Type-FindText '-'
                Assert-Ed "FindOptions-KeepsFocus: $mode 옵션 클릭 · 글자마다 Dispatcher 뒤에도 막대 포커스 · 본문 보존" (
                    $typed -and $ed.Find.Bar.IsKeyboardFocusWithin -and $ed.Find.Query.Text -ceq '^SRV-' -and
                    (Get-EdText $ed) -ceq $body -and ($mode -eq 'source' -or [object]::ReferenceEquals($holder, $ed.Island.Holder))) "찾기=[$($ed.Find.Query.Text)] 포커스=$([Windows.Input.Keyboard]::FocusedElement.GetType().Name) 막대=$($ed.Find.Bar.IsKeyboardFocusWithin)"
                [void]$ed.Find.Query.Focus(); $ed.Find.Query.Text = '^SRV'; $ed.Find.Case.IsChecked = $true; Drain-FindUi
                $steps = [Collections.Generic.List[string]]::new(); $kept = $true
                foreach ($step in @(@('C', 3), @('C', 2), @('R', 0), @('R', 2))) {
                    # 중간에 포커스를 다시 주지 않는다. 다음 키도 그때 실제 포커스가 있는 요소에서 출발한다.
                    # 섬 재부착 때 WPF가 남기는 늦은 본문 포커스 요청을 같은 Dispatcher 경로로 재현한다.
                    $lateTarget = Get-EdBox $ed
                    [void]$lateTarget.Dispatcher.BeginInvoke([Action[object]] { param($b) [void]$b.Focus() },
                        [Windows.Threading.DispatcherPriority]::Input, [object[]]@($lateTarget))
                    $handled = Send-FindKey $step[0] Alt; Drain-FindUi
                    $total = $step[1]; $count = $ed.Find.Count.Text
                    $ok = $handled -and $ed.Find.Bar.IsKeyboardFocusWithin -and $count -match "(?:${total}개|/$total)$"
                    $kept = $kept -and $ok
                    $steps.Add("$($step[0]):$handled/$($ed.Find.Bar.IsKeyboardFocusWithin)/$count")
                }
                Assert-Ed "FindOptions-KeepsFocus: $mode Alt+C → Alt+C → Alt+R → Alt+R 실제 System 키 경로 · 포커스 유지" (
                    $kept -and $ed.Find.Case.IsChecked -and $ed.Find.Regex.IsChecked -and (Get-EdText $ed) -ceq $body) ($steps -join ' | ')
                $box = Get-EdBox $ed
                $mouse = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, [Windows.Input.MouseButton]::Left)
                $mouse.RoutedEvent = [Windows.Input.Mouse]::PreviewMouseDownEvent
                $box.RaiseEvent($mouse); [void]$box.Focus(); Drain-FindUi
                Assert-Ed "FindOptions-KeepsFocus: $mode 본문을 직접 클릭하면 본문으로 이동 가능" ($box.IsKeyboardFocused -and -not $ed.Find.Bar.IsKeyboardFocusWithin)
            }
        } finally {
            & $em { param($fn) Set-Item function:script:Get-WtMemoEditorModifiers $fn } $original
            Set-WtSetting 'memo.find.case' $false; Set-WtSetting 'memo.find.regex' $false
        }
    }
    Invoke-EdCase 'FindLayout-OptionGap' {
        $ed = New-EdEditor; Set-EdText $ed '본문'; Open-WtMemoFind $ed -Replace
        $win.UpdateLayout(); Sync-EdUi; $win.UpdateLayout()
        $caseX = $ed.Find.Case.TranslatePoint([Windows.Point]::new(0, 0), $ed.Find.Query).X
        $regexX = $ed.Find.Regex.TranslatePoint([Windows.Point]::new(0, 0), $ed.Find.Case).X
        Assert-Ed 'FindLayout-OptionGap: 찾기 칸 → Aa 4 · Aa → .* 4 · 두 입력칸 같은 폭' (
            [Math]::Abs($caseX - $ed.Find.Query.ActualWidth - 4) -lt 0.5 -and
            [Math]::Abs($regexX - $ed.Find.Case.ActualWidth - 4) -lt 0.5 -and
            [Math]::Abs($ed.Find.Query.ActualWidth - $ed.Find.Replace.ActualWidth) -lt 0.5)
    }
    Invoke-EdCase 'FindOptions-VisibleBorder' {
        $ed = New-EdEditor; Set-EdText $ed '본문'; Open-WtMemoFind $ed
        foreach ($checked in $false, $true) {
            $ok = $true
            foreach ($button in $ed.Find.Case, $ed.Find.Regex) {
                $button.IsChecked = $checked; $button.ApplyTemplate() | Out-Null
                $border = [Windows.Media.VisualTreeHelper]::GetChild($button, 0)
                $brush = if ($checked) { 'B.Accent' } else { 'B.Border.Default' }
                $text = if ($checked) { 'B.Accent.Text' } else { 'B.Text.Secondary' }
                $ok = $ok -and $button.BorderThickness.Equals([Windows.Thickness]::new(1)) -and
                    $button.BorderBrush.Color -eq $ed.Root.FindResource($brush).Color -and
                    $button.Foreground.Color -eq $ed.Root.FindResource($text).Color -and $border.CornerRadius.TopLeft -eq 4 -and
                    $border.BorderThickness.Equals([Windows.Thickness]::new(1))
                $ok = $ok -and $(if ($checked) { $button.Background.Color -eq $ed.Root.FindResource('B.Bg.Selected').Color } else { $button.Background.Color.A -eq 0 })
            }
            Assert-Ed "FindOptions-VisibleBorder: 켜짐=$checked · 선 1 · 모서리 4 · 지정한 바탕/선/글자색" $ok
        }
        Set-WtSetting 'memo.find.case' $false; Set-WtSetting 'memo.find.regex' $false
    }
    Invoke-EdCase 'FindSelection-Inactive' {
        foreach ($mode in 'live', 'source') {
            $ed = New-EdEditor; Set-WtMemoEditorMode $ed $mode
            Set-EdText $ed "# 제목`n`n선택 needle 본문"; Open-WtMemoFind $ed
            $ed.Find.Query.Text = 'needle'; Sync-EdUi; $win.UpdateLayout()
            $box = Get-EdBox $ed
            Assert-Ed "FindSelection-Inactive: $mode 그린 블록을 선택 · 비활성 선택 표시 · 찾기 포커스 범위 분리" (
                $box.IsInactiveSelectionHighlightEnabled -and $box.SelectedText -ceq 'needle' -and -not $box.IsKeyboardFocusWithin -and
                $ed.Find.Query.IsKeyboardFocusWithin -and [Windows.Input.FocusManager]::GetIsFocusScope($ed.Find.Bar) -and
                ($mode -eq 'source' -or ($ed.Island -and $ed.Island.Start -eq 2)))
        }
    }
    Invoke-EdCase 'InputFocus-SingleOutline' {
        $ed = New-EdEditor; Set-EdText $ed '본문'; Open-WtMemoFind $ed -Replace
        $win.UpdateLayout(); Sync-EdUi
        $ok = $null -eq $ed.Find.Query.FocusVisualStyle -and $null -eq $ed.Find.Replace.FocusVisualStyle -and
            $ed.Find.Query.BorderThickness.Equals([Windows.Thickness]::new(2)) -and
            $ed.Find.Query.BorderBrush.Color -eq $ed.Root.FindResource('B.Accent').Color
        foreach ($mode in 'source', 'live') {
            & $em { param($x) Close-WtMemoFind $x } $ed
            Set-WtMemoEditorMode $ed $mode
            if ($mode -eq 'live') { Open-EdAt $ed 0 0 }
            $win.UpdateLayout(); $box = Get-EdBox $ed; [void]$box.Focus(); Sync-EdUi
            # 메모 원문 · 섬은 문서 면이라 포커스가 있어도 테두리 · 강조선이 없다(11-17 사용자: 줄 둘레 파란 네모가 어색)
            $ok = $ok -and $null -eq $box.FocusVisualStyle -and $null -eq $box.Template.FindName('FocusBorder', $box) -and
                $box.BorderThickness.Equals([Windows.Thickness]::new(0))
        }
        foreach ($key in 'Btn', 'Row', 'Check') {
            $focus = @((Get-WtStyleDictionary)[$key].Setters | Where-Object { $_.Property.Name -ceq 'FocusVisualStyle' })
            $ok = $ok -and $focus.Count -eq 1 -and $null -ne $focus[0].Value
        }
        Assert-Ed 'InputFocus-SingleOutline: Input은 2 Accent 하나 · 원문 · 섬은 테두리 없음 · 단추/행/체크 포커스 유지' $ok
    }
    Invoke-EdCase 'FindHint-HidesWhileTyping' {
        $ed = New-EdEditor
        Set-EdText $ed 'target'
        Open-WtMemoFind $ed -Replace
        $ed.Find.Query.Text = 'target'
        $ed.Find.Replace.Text = 'next'
        $win.UpdateLayout()
        Assert-Ed 'FindHint-HidesWhileTyping: 입력 즉시 두 안내 글자 숨김 · 같은 폭' (
            $ed.Find.Query.Tag.Text -ceq '찾기' -and $ed.Find.Query.Tag.Visibility -eq 'Collapsed' -and
            $ed.Find.Replace.Tag.Text -ceq '바꿀 글' -and $ed.Find.Replace.Tag.Visibility -eq 'Collapsed' -and
            [Math]::Abs($ed.Find.Query.ActualWidth - $ed.Find.Replace.ActualWidth) -lt 1 -and
            $ed.Find.Replace.Parent.Children.Count -eq 2 -and $ed.Find.Replace.Padding.Left -eq 10 -and
            [object]::ReferenceEquals($ed.Find.Replace.Style, $ed.Root.FindResource('Input'))) "찾기=$($ed.Find.Query.ActualWidth) 바꾸기=$($ed.Find.Replace.ActualWidth)"
        $ed.Find.Query.Clear(); $ed.Find.Replace.Clear()
        Assert-Ed 'FindHint-HidesWhileTyping: 비우면 두 안내 글자 복원' ($ed.Find.Query.Tag.Visibility -eq 'Visible' -and $ed.Find.Replace.Tag.Visibility -eq 'Visible')
    }
    Invoke-EdCase 'FindReplace-ModeVisibility' {
        $ed = New-EdEditor
        Set-EdText $ed 'target'
        foreach ($mode in 'live', 'source', 'read') {
            Set-WtMemoEditorMode $ed $mode
            Open-WtMemoFind $ed
            $findOnly = $ed.Find.ReplaceRow.Visibility -eq 'Collapsed' -and $ed.Mode -eq $mode
            Open-WtMemoFind $ed -Replace
            Assert-Ed "FindReplace-ModeVisibility: $mode 찾기 · 바꾸기" (
                $findOnly -and $ed.Find.ReplaceRow.Visibility -eq 'Visible' -and $ed.Mode -eq $(if ($mode -eq 'read') { 'live' } else { $mode }))
        }
    }
    Invoke-EdCase 'BodyContextMenu-KoreanCommands' {
        $ed = New-EdEditor
        Set-EdText $ed '본문'
        foreach ($target in $ed.Live, $ed.IslandBox, $ed.Source) {
            $target.ContextMenu.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
            $target.ContextMenu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
            & $em { param($m) Update-WtMemoContextMenu $m } $target.ContextMenu
            # 11-24 둘째 판: 고치기 ─ 서식 › ─ 모두 선택 묶음, 서식 없이 붙여넣기를 더함 (.Header 모으기는 구분선을 건너뛴다)
            $items = $target.ContextMenu.Items
            Assert-Ed 'BodyContextMenu-KoreanCommands: 한글 · 단축키 · 묶음 구분선 · 공통 스타일 · 선택 전 비활성' (
                ($items.Header -join ',') -ceq '잘라내기,복사,붙여넣기,서식 없이 붙여넣기,서식,모두 선택' -and
                ($items.InputGestureText -join ',') -ceq 'Ctrl+X,Ctrl+C,Ctrl+V,Ctrl+Shift+V,,Ctrl+A' -and $items.Count -eq 8 -and
                $items[4] -is [System.Windows.Controls.Separator] -and $items[6] -is [System.Windows.Controls.Separator] -and
                -not $items[0].IsEnabled -and -not $items[1].IsEnabled -and $items[5].IsEnabled -and
                [object]::ReferenceEquals($target.ContextMenu.Style, $edHost.FindResource('Home.PinMenu'))) (($items.Header -join ',') + ' / ' + ($items.InputGestureText -join ','))
        }
        & $em { param($x) Invoke-WtMemoContextAction $x 'SelectAll'; Update-WtMemoContextMenu $x.IslandBox.ContextMenu } $ed
        Assert-Ed 'BodyContextMenu-KoreanCommands: 모두 선택은 본문 전체 섬 · 잘라내기와 복사 가능' (
            $ed.IslandBox.SelectedText -ceq '본문' -and $ed.IslandBox.ContextMenu.Items[0].IsEnabled -and $ed.IslandBox.ContextMenu.Items[1].IsEnabled)
        $ed.IslandBox.SelectedText = "본문`r`n둘째"
        & $em { param($x) Invoke-WtMemoContextAction $x 'SelectAll' } $ed
        Assert-Ed 'BodyContextMenu-KoreanCommands: 아직 저장하지 않은 새 줄도 모두 선택' ($ed.IslandBox.SelectedText -ceq "본문`r`n둘째")
    }
    # 11-24 둘째 판 그룹 D: 본문 메뉴 아이콘 · 서식 › 하위 메뉴(단축키와 같은 편집 명령) · 서식 없이 붙여넣기 · 비활성 이유.
    # 항목 누름은 UIA 누르기(MenuItem 클릭 경로)다. 팝업 창 · OS 입력은 보지 않는다
    Invoke-EdCase 'BodyContextMenu-FormatCommands' {
        $invoke = { param($Item) ([Windows.Automation.Provider.IInvokeProvider]([Windows.Automation.Peers.MenuItemAutomationPeer]::new($Item).GetPattern([Windows.Automation.Peers.PatternInterface]::Invoke))).Invoke() }
        $ed = New-EdEditor
        Set-EdText $ed '본문'
        $menu = $ed.Source.ContextMenu
        $menu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $menu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $format =@($menu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] -and $_.Header -ceq '서식' })[0]
        $codes = { param($list) @($list | Where-Object { $_ -is [Windows.Controls.MenuItem] } | ForEach-Object { if ($_.Icon) { '{0:X4}' -f [int][char]$_.Icon.Text } else { '-' } }) -join ',' }
        $topIcons = & $codes $menu.Items; $subIcons = & $codes $format.Items
        Assert-Ed 'BodyContextMenu-FormatCommands: 모든 항목에 아이콘(9절 표) · 서식은 하위 메뉴 · 하위 항목 이름과 단축키' (
            $topIcons -ceq 'E8C6,E8C8,E77F,F0E3,E8D2,E8B3' -and $subIcons -ceq 'E8DD,E8DB,EDE0,E943,E71B,E73A' -and
            [object]::ReferenceEquals($format.Style, $edHost.FindResource('Home.PinSubmenuItem')) -and
            (@($format.Items.Header) -join ',') -ceq '굵게,기울임,취소선,인라인 코드,링크,할 일' -and
            (@($format.Items.InputGestureText) -join ',') -ceq 'Ctrl+B,Ctrl+I,Alt+Shift+5,Ctrl+Shift+`,Ctrl+K,Ctrl+L') "$topIcons / $subIcons"
        # 서식 항목 = 같은 상태에 MemoText 명령을 바로 적용한 결과(원문 보기 · 편집 보기의 섬 · 섬 없이 커서 블록)
        $commands = @{ '굵게' = { param($st) Get-WtMemoWrapEdit $st '**' }; '기울임' = { param($st) Get-WtMemoWrapEdit $st '*' }; '취소선' = { param($st) Get-WtMemoWrapEdit $st '~~' }
            '인라인 코드' = { param($st) Get-WtMemoWrapEdit $st '`' }; '링크' = { param($st) Get-WtMemoLinkEdit $st }; '할 일' = { param($st) Get-WtMemoTaskEdit $st } }
        $bad = @()
        foreach ($mode in 'source', 'live', 'live-closed') {
            foreach ($name in '굵게', '기울임', '취소선', '인라인 코드', '링크', '할 일') {
                Set-WtMemoEditorMode $ed $(if ($mode -eq 'source') { 'source' } else { 'live' })
                Set-EdText $ed '본문'
                if ($mode -eq 'source') { $box = $ed.Source; $box.Select(0, 1) }
                elseif ($mode -eq 'live') { & $em { param($x) Open-WtMemoIslandAt $x 0 0 } $ed; $box = $ed.IslandBox; $box.Select(0, 1) }
                else { & $em { param($x) if ($x.Island) { Close-WtMemoIsland $x }; $x.Caret = @{ Line = 0; Col = 1 } } $ed; $box = $null }
                $st = if ($box) { @{ Text = '본문'; Start = 0; Length = 1 } } else { @{ Text = '본문'; Start = 1; Length = 0 } }
                $edit = & $commands[$name] $st
                $want = $st.Text.Substring(0, $edit.Start) + $edit.Insert + $st.Text.Substring($edit.Start + $edit.Length)
                $target = if ($mode -eq 'source') { $ed.Source } else { $ed.Live }
                $item = @(@($target.ContextMenu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] -and $_.Header -ceq '서식' })[0].Items | Where-Object Header -CEQ $name)[0]
                & $invoke $item; Sync-EdUi
                $got = Get-EdText $ed
                if ($got -cne $want) { $bad += "$mode $name 기대=$want 실제=$got" }
            }
        }
        Set-WtMemoEditorMode $ed 'source'
        Assert-Ed 'BodyContextMenu-FormatCommands: 굵게 · 기울임 · 취소선 · 인라인 코드 · 링크 · 할 일 = 단축키와 같은 편집 (원문 · 섬 · 커서 블록)' (-not $bad.Count) ($bad -join ' | ')
        Set-EdText $ed '본문'; $ed.Source.Select(0, 2)
        & $invoke @($format.Items)[0]; Sync-EdUi   # UIA 누르기는 디스패처에 올라간 뒤 처리된다
        Assert-Ed 'BodyContextMenu-FormatCommands: 고른 글 굵게 = **본문**' ((Get-EdText $ed) -ceq '**본문**') (Get-EdText $ed)
        # 서식 없이 붙여넣기는 Ctrl+Shift+V 명령(Invoke-WtMemoPlainPaste)을 그 칸에 부른다. 사용자 클립보드는 건드리지 않게 바꿔 끼운다
        & $em { $script:realPlainPaste = ${function:Invoke-WtMemoPlainPaste}; $script:plainPasteBox = $null; Set-Item function:script:Invoke-WtMemoPlainPaste { param($Box) $script:plainPasteBox = $Box } }
        try {
            & $invoke @($menu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] -and $_.Header -ceq '서식 없이 붙여넣기' })[0]; Sync-EdUi
            $plainBox = & $em { $script:plainPasteBox }
        } finally { & $em { Set-Item function:script:Invoke-WtMemoPlainPaste $script:realPlainPaste } }
        Assert-Ed 'BodyContextMenu-FormatCommands: 서식 없이 붙여넣기 = Ctrl+Shift+V 명령을 원문 칸에' ([object]::ReferenceEquals($plainBox, $ed.Source))
        # 비활성 이유: 메모 없음은 모두 「메모를 먼저 선택하세요」, 빈 본문의 모두 선택은 「선택할 글이 없습니다」
        Set-EdText $ed ''
        & $em { param($m) Update-WtMemoContextMenu $m } $menu
        $selectAll = @($menu.Items)[-1]
        $emptyTip = "$($selectAll.IsEnabled)|$($selectAll.ToolTip)|$($format.IsEnabled)"
        Set-WtMemoEditorEnabled $ed $false
        & $em { param($m) Update-WtMemoContextMenu $m } $menu
        $offTips = @(@($menu.Items) | Where-Object { $_ -is [Windows.Controls.MenuItem] } | ForEach-Object { "$($_.IsEnabled)|$($_.ToolTip)" } | Select-Object -Unique)
        Set-WtMemoEditorEnabled $ed $true
        Assert-Ed 'BodyContextMenu-FormatCommands: 비활성 이유 툴팁 (빈 본문 · 메모 없음)' (
            $emptyTip -ceq 'False|선택할 글이 없습니다|True' -and ($offTips -join ',') -ceq 'False|메모를 먼저 선택하세요' -and
            [Windows.Controls.ToolTipService]::GetShowOnDisabled($format)) "$emptyTip / $($offTips -join ',')"
    }

    # ---- 11-22 실사용 보고 회귀 (번호 = 보고서 번호) ----
    Invoke-EdCase 'MemoView-NoFocusOutline' {
        $ed = New-EdEditor
        Set-EdText $ed "# 제목`n`n본문"
        $ok = $true; $detail = @()
        foreach ($mode in 'live', 'read') {
            Set-WtMemoEditorMode $ed $mode
            $surface = if ($mode -eq 'live') { $ed.Live } else { $ed.View }
            [void]$surface.Focus(); Sync-EdUi
            $ok = $ok -and $surface.IsKeyboardFocused -and $null -eq $surface.FocusVisualStyle
            $detail += "$mode 포커스=$($surface.IsKeyboardFocused) 포커스모양=$($surface.FocusVisualStyle)"
        }
        Assert-Ed 'MemoView-NoFocusOutline: 편집 · 읽기 보기 문서 면은 포커스가 있어도 바깥 포커스 네모 없음 (16)' $ok ($detail -join ' / ')
        Set-WtMemoEditorMode $ed 'live'
    }
    Invoke-EdCase 'ReadTask-KeepsFocus' {
        $ed = New-EdEditor
        Set-EdText $ed "# 할 일`n`n- [ ] 하나`n- [ ] 둘"
        Set-WtMemoEditorMode $ed 'read'
        $win.UpdateLayout()
        $link = Find-EdTaskLink $ed.View 3
        if (-not $link) { throw '읽기 보기 체크 표시를 찾지 못했습니다' }
        Assert-EdInputPath $ed.View $link.Inlines.FirstInline $link '읽기 보기 체크 줄 3'
        [void]$link.Focus()   # 실제로 누르면 체크 표시(링크)가 포커스를 받는다
        $linkFocused = $link.IsKeyboardFocused
        $link.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Documents.Hyperlink]::ClickEvent, $link))
        Sync-EdUi
        $focused = [System.Windows.Input.Keyboard]::FocusedElement
        Assert-Ed 'ReadTask-KeepsFocus: 읽기 보기 체크를 누른 뒤에도 키보드 포커스가 보기에 남는다 (5②)' (
            $linkFocused -and $ed.Lines[2] -ceq '- [x] 하나' -and $ed.View.IsKeyboardFocusWithin) "링크포커스=$linkFocused 줄=[$($ed.Lines[2])] 포커스=$(if ($focused) { $focused.GetType().Name } else { '없음' })"
        Set-WtMemoEditorMode $ed 'live'
    }
    Invoke-EdCase 'FindBar-SideMargin' {
        $ed = New-EdEditor; Set-EdText $ed '본문 target'
        Set-WtMemoEditorSide $ed 44
        Open-WtMemoFind $ed -Replace
        $win.UpdateLayout(); Sync-EdUi; $win.UpdateLayout()
        $rectOf = { param($el) $el.TransformToAncestor($ed.Root).TransformBounds([Windows.Rect]::new([Windows.Point]::new(0, 0), $el.RenderSize)) }
        $actions = $ed.Find.Count.Parent
        $close = $actions.Children[$actions.Children.Count - 1]
        $q = & $rectOf $ed.Find.Query; $r = & $rectOf $ed.Find.Replace; $c = & $rectOf $close; $a = & $rectOf $ed.Find.All
        $width = $ed.Root.ActualWidth
        Assert-Ed 'FindBar-SideMargin: 찾기 막대는 글과 같은 좌우 44 · 닫기와 모두 바꾸기 오른쪽 끝 같음 · 두 칸 같은 폭 · 아래 선은 칸 끝까지 (18)' (
            [Math]::Abs($q.Left - 44) -lt 0.5 -and [Math]::Abs($r.Left - 44) -lt 0.5 -and
            [Math]::Abs($c.Right - ($width - 44)) -lt 0.5 -and [Math]::Abs($a.Right - ($width - 44)) -lt 0.5 -and
            [Math]::Abs($q.Width - $r.Width) -lt 0.5 -and [Math]::Abs($ed.Find.Bar.ActualWidth - $width) -lt 0.5) "찾기 왼쪽=$($q.Left) 바꾸기 왼쪽=$($r.Left) 닫기 오른쪽=$($c.Right) 모두 오른쪽=$($a.Right) 폭=$width"
        & $em { param($x) Close-WtMemoFind $x } $ed
    }
    Invoke-EdCase 'FindReplace-AfterIslandClosed' {
        $ed = New-EdEditor
        Set-EdText $ed "# SRV-03 작업`n`n대상 서버 ``SRV-03`` 점검`n`n| 서버 | 상태 |`n| --- | --- |`n| SRV-03 | 교체 |`n| SRV-01 | 정상 |"
        try {
            Open-EdAt $ed 2 6
            Open-WtMemoFind $ed -Replace
            $ed.Find.Regex.IsChecked = $true
            $ed.Find.Query.Text = 'SRV-0[0-9]'   # 찾기 칸에 치면 커서부터 첫 일치를 고른다
            Sync-EdUi
            $ed.Find.Replace.Text = 'SRV-99'
            $before = "$($ed.Find.Count.Text)|$($ed.IslandBox.SelectedText)"
            [System.Windows.Input.Keyboard]::ClearFocus(); Sync-EdUi   # 창 전환 등으로 포커스가 편집기 밖으로 나가 섬이 닫힌다
            $closed = -not $ed.Island
            Assert-EdInputPath $ed.Root $ed.Find.One $ed.Find.One '바꾸기 단추'
            [void]$ed.Find.One.Focus()
            $ed.Find.One.GetType().GetMethod('OnClick', [Reflection.BindingFlags]'Instance,NonPublic').Invoke($ed.Find.One, @())
            Sync-EdUi
            $text = Get-EdText $ed
            Assert-Ed 'FindReplace-AfterIslandClosed: 섬이 닫혀도 첫 바꾸기가 찾아 둔 SRV-03을 바로 바꾸고 다음 일치로 (6)' (
                $before -ceq '4개|SRV-03' -and $closed -and $text.Contains('대상 서버 `SRV-99` 점검') -and ([regex]::Matches($text, 'SRV-99')).Count -eq 1 -and
                $ed.Find.Count.Text -ceq '2/3' -and $ed.IslandBox.SelectedText -ceq 'SRV-03') "전=$before 닫힘=$closed 개수=$($ed.Find.Count.Text) 선택=[$($ed.IslandBox.SelectedText)] 글=$($text.Replace("`n", '¶'))"
            # 본문을 눌러 커서를 옮겼으면 찾아 둔 곳은 버린다: 바꾸지 않고 커서부터 다음을 찾는다
            Open-EdAt $ed 0 0
            & $em { param($x) $x.Find.LastMatch = $null } $ed   # 본문 누름(PreviewMouseDown)이 하는 일
            [System.Windows.Input.Keyboard]::ClearFocus(); Sync-EdUi
            & $em { param($x) Invoke-WtMemoReplace $x } $ed
            Assert-Ed 'FindReplace-AfterIslandClosed: 커서를 옮긴 뒤 닫힌 섬에서는 바꾸지 않고 다음을 찾는다' (([regex]::Matches((Get-EdText $ed), 'SRV-99')).Count -eq 1) (Get-EdText $ed)
        } finally {
            & $em { param($x) Close-WtMemoFind $x } $ed
            Set-WtSetting 'memo.find.regex' $false
        }
    }
    Invoke-EdCase 'FindCount-RefreshOnChange' {
        $ed = New-EdEditor
        Set-EdText $ed 'SRV-01 SRV-02 SRV-03'
        Open-EdAt $ed 0 0
        Open-WtMemoFind $ed -Replace
        $ed.Find.Query.Text = 'SRV'; Sync-EdUi
        $ed.Find.Replace.Text = 'HOST'
        & $em { param($x) Invoke-WtMemoReplace $x -All } $ed
        Sync-EdUi
        $afterAll = "$($ed.Find.Count.Text)|$($ed.Find.One.IsEnabled)|$($ed.Find.All.IsEnabled)|$($ed.Find.One.ToolTip)"
        Set-EdText $ed '외부 구간 10.0.0.20:8443 허용 규칙'   # 다른 메모를 연 것처럼 글을 불러온다
        Sync-EdUi
        $other = "$($ed.Find.Count.Text)|$($ed.Find.One.IsEnabled)|$($ed.Find.All.IsEnabled)"
        Set-EdText $ed 'SRV-07 하나'
        Sync-EdUi
        $again = "$($ed.Find.Count.Text)|$($ed.Find.One.IsEnabled)"
        Assert-Ed 'FindCount-RefreshOnChange: 모두 바꾸기 뒤 남은 0개로 단추 꺼짐 · 다른 메모로 바꾸면 다시 센다 (7)' (
            $afterAll -ceq '3개 바꿈|False|False|찾은 것이 없습니다.' -and $other -ceq '0개|False|False' -and $again -ceq '1개|True') "모두 뒤=$afterAll 다른 메모=$other 다시=$again"
        Open-EdAt $ed 0 0
        Send-EdText $ed 'SRV-08 '
        Wait-EdUi 30; Sync-EdUi
        Assert-Ed 'FindCount-RefreshOnChange: 막대가 열린 채 글을 고치면 한가할 때 다시 센다' ($ed.Find.Count.Text -ceq '2개') $ed.Find.Count.Text
        & $em { param($x) Close-WtMemoFind $x } $ed
    }
    Invoke-EdCase 'Island-BlockHeight' {
        $ed = New-EdEditor
        $bad = @()
        foreach ($sample in '> 인용', "> [!warning]`n> 설명", "| 이름 | 값 |`n|---|---|`n| 가 | 나 |", "```````n첫 줄`n``````", '---') {
            Set-EdText $ed "앞`n`n$sample`n`n뒤"
            $before = (Get-EdPoint $ed.Live '뒤').Y
            Open-EdAt $ed 2 0
            $opened = (Get-EdPoint $ed.Live '뒤').Y - $before
            # 구분선은 입력칸 한 줄이 더 높아 아래 여백을 모두 써도 3 DIP가 남는다.
            $usedMargin = $sample -eq '---' -and $ed.Island.Holder.Margin.Bottom -eq 0 -and $opened -gt 2 -and $opened -le 3.01
            Close-Ed $ed
            $closed = (Get-EdPoint $ed.Live '뒤').Y - $before
            if (([Math]::Abs($opened) -gt 1 -and -not $usedMargin) -or [Math]::Abs($closed) -gt 1) { $bad += "$sample 열기 $opened 닫기 $closed" }
        }
        Assert-Ed '구조 블록을 열고 닫아도 다음 문단이 제자리에 있다' (-not $bad.Count) ($bad -join ' / ')
        Set-EdText $ed "> [!warning] 경고`n> 설명`n`n뒤"
        $before = (Get-EdPoint $ed.Live '뒤').Y
        Open-EdAt $ed 1 4
        $ed.Live.UpdateLayout()
        $minimum = $ed.IslandPanel.MinHeight
        $ed.IslandBox.AppendText("`r`n> 한 줄")
        Sync-EdUi
        $oneLine = (Get-EdPoint $ed.Live '뒤').Y - $before
        $ed.IslandBox.AppendText("`r`n> 두 줄`r`n> 세 줄")
        Sync-EdUi
        $growth = (Get-EdPoint $ed.Live '뒤').Y - $before
        $natural = $ed.IslandBox.DesiredSize.Height
        Close-Ed $ed
        Assert-Ed '콜아웃 원문은 남는 높이를 먼저 쓰고 넘친 만큼 자란다' ($minimum -gt 0 -and
            [Math]::Abs($oneLine) -le 1 -and $growth -gt 0 -and [Math]::Abs($growth - ($natural - $minimum)) -le 1 -and
            $ed.IslandPanel.MinHeight -eq 0) "최소 $minimum 한 줄 $oneLine 증가 $growth 원문 $natural"
    }
    Invoke-EdCase 'Island-TextPosition' {
        $saved = Get-WtSetting 'ui.fontScale'
        $errors = @()
        try {
            foreach ($scale in 's','m','l') {
                Set-WtSetting 'ui.fontScale' $scale
                $ed = New-EdEditor
                $lines = @(('문단 내용 ' * 60), '다음 문단') + @(1..6 | ForEach-Object { ('#' * $_) + " 제목$_" })
                Set-EdText $ed ($lines -join "`n`n")
                for ($i = 0; $i -lt $lines.Count; $i++) {
                    $ed.Live.UpdateLayout()
                    $pos = $ed.Sections[$i].ContentStart.GetInsertionPosition('Forward')
                    $before = $pos.GetCharacterRect('Forward')
                    $wraps = @(if ($i -eq 0) {
                        $at = $pos
                        while (($at = $at.GetLineStartPosition(1)) -and $at.CompareTo($pos.Paragraph.ContentEnd) -lt 0) { $pos.GetOffsetToPosition($at) }
                    })
                    Open-EdAt $ed ($i * 2) 0
                    $ed.Live.UpdateLayout()
                    $box = $ed.IslandBox
                    $r = $box.GetRectFromCharacterIndex(0)
                    $pt = $box.TranslatePoint($r.TopLeft, $ed.Live)
                    $dx = $pt.X - $before.X
                    $dy = $pt.Y + $r.Height / 2 - $before.Y - $before.Height / 2
                    $inputWraps = @(if ($i -eq 0) {
                        $y = $r.Y
                        for ($col = 1; $col -lt $box.Text.Length; $col++) {
                            $glyph = $box.GetRectFromCharacterIndex($col, $true)
                            if ($glyph.Y -gt $y + 0.5) { $col; $y = $glyph.Y }
                        }
                    })
                    if ([Math]::Abs($dx) -gt 0.5 -or [Math]::Abs($dy) -gt 0.5 -or ($wraps -join ',') -cne ($inputWraps -join ',')) {
                        $errors += "$scale/$i ($dx,$dy) 줄바꿈 [$wraps]/[$inputWraps]"
                    }
                    Close-Ed $ed
                }
            }
        } finally { Set-WtSetting 'ui.fontScale' $saved }
        Assert-Ed '문단·제목 첫 글자와 줄바꿈 자리' (-not $errors.Count) ($errors -join ' / ')
    }
    Invoke-EdCase 'BodyHint-EmptyMemo' {
        $ed = New-EdEditor
        Set-WtMemoEditorSide $ed 44
        $ok = $true; $detail = @()
        foreach ($mode in 'live', 'source') {
            Set-WtMemoEditorMode $ed $mode
            Set-EdText $ed ''
            $win.UpdateLayout()
            $hintStart = $ed.Hint.ContentStart.GetNextInsertionPosition('Forward').GetCharacterRect('Backward')
            $before = $ed.Hint.TranslatePoint($hintStart.TopLeft, $ed.Body)
            if ($mode -eq 'live') { Open-EdAt $ed 0 0 }
            $win.UpdateLayout(); Sync-EdUi
            $box = Get-EdBox $ed
            $caret = $box.GetRectFromCharacterIndex(0); $cp = $box.TranslatePoint($caret.TopLeft, $ed.Body)
            $glyph = $ed.Hint.ContentStart.GetNextInsertionPosition('Forward').GetCharacterRect('Backward'); $hp = $ed.Hint.TranslatePoint($glyph.TopLeft, $ed.Body)
            $shown = $ed.Hint.Visibility -eq 'Visible' -and $ed.Hint.Text -ceq '내용을 입력하세요' -and
                $ed.Hint.Foreground.Color -eq $ed.Root.FindResource('B.Text.Tertiary').Color -and $ed.Hint.FontSize -eq $ed.Root.FindResource('F.Memo.Body')
            $aligned = [Math]::Abs($cp.X - $hp.X) -le 0.5 -and [Math]::Abs($cp.Y - $hp.Y) -le 0.5 -and
                [Math]::Abs($cp.X - $before.X) -le 0.5 -and [Math]::Abs($cp.Y - $before.Y) -le 0.5
            $surface = if ($mode -eq 'live') { $ed.Live } else { $ed.Source }
            $route = Test-WtTestInputPath -View $ed.Root -Element $ed.Hint -Target $surface
            Send-EdText $ed '가'; Sync-EdUi
            $hidden = $ed.Hint.Visibility -eq 'Collapsed'
            $ok = $ok -and $shown -and $aligned -and $route.Reached -and $hidden
            $detail += "$mode 보임=$shown 맞춤=$aligned(커서 $($cp.X),$($cp.Y) 글자 $($hp.X),$($hp.Y) 열기 전 $before) 누름=$($route.Reached) 숨김=$hidden"
        }
        Set-EdText $ed ''; Set-WtMemoEditorMode $ed 'read'
        $ok = $ok -and $ed.Hint.Visibility -eq 'Collapsed'
        Assert-Ed 'BodyHint-EmptyMemo: 빈 본문은 첫 글자 자리에 예시 글자 · 누름은 본문으로 · 쓰면 숨김 · 읽기 보기 없음 (헤맨 곳)' $ok ($detail -join ' / ')
        Set-WtMemoEditorMode $ed 'live'
    }
    # 11-24 실사용: 목록 항목의 첫 내용이 또 목록인 줄(- - 글)이 편집 보기에서 빈 점만 그려지고 글자가 사라졌다.
    # 읽기 보기와 같은 모양(• ○ 글)으로 그리는지, 글자가 실제 배치에서 안쪽 기호 뒤에 놓이는지, 누르면 글자 앞으로 가는지 본다
    Invoke-EdCase 'NestedFirstList-LiveShowsText' {
        $ed = New-EdEditor
        Set-EdText $ed (Join-EdLines @('- 첫째 줄', '- - 둘째 줄', '- - 셋째 줄', '', '1. - 번호 안 글', '', '- > 인용 안 글', '', '문단', '', '- [ ] - 할 일 안 글'))
        if ($ed.Island) { Close-Ed $ed }
        [void](Test-EdContract $ed '- - 글 불러오기')
        # 문단마다 「위쪽 목록 기호 · 인용 > 글」. 항목마다 따로 그린 편집 보기와 한 번에 그린 읽기 보기를 같은 글로 견준다
        $quoteStyle = (Get-WtStyleDictionary)['Md.Quote']
        # 문단의 글은 Run만 모은다 (TextRange.Text는 자리에 따라 목록 기호 글자를 넣기도 해서 견줄 수 없다)
        function Get-EdParaPaths($Blocks, [string]$Chain) {
            foreach ($b in @($Blocks)) {
                if ($b -is [System.Windows.Documents.Paragraph]) {
                    $sb = [System.Text.StringBuilder]::new(); $tp = $b.ContentStart
                    while ($tp -and $tp.CompareTo($b.ContentEnd) -lt 0) {
                        if ($tp.GetPointerContext('Forward') -eq 'Text') { [void]$sb.Append($tp.GetTextInRun('Forward')) }
                        $tp = $tp.GetNextContextPosition('Forward')
                    }
                    "$Chain$($sb.ToString().Trim())"
                } elseif ($b -is [System.Windows.Documents.List]) {
                    foreach ($li in $b.ListItems) { Get-EdParaPaths $li.Blocks "$Chain$($b.MarkerStyle)>" }
                } elseif ($b -is [System.Windows.Documents.Section]) {
                    Get-EdParaPaths $b.Blocks $(if ([object]::ReferenceEquals($b.Style, $quoteStyle)) { "${Chain}인용>" } else { $Chain })
                }
            }
        }
        $live = @(Get-EdParaPaths $ed.Live.Document.Blocks '') -join ' | '
        $null = Set-WtMemoEditorMode $ed 'read'
        $ed.View.UpdateLayout()
        $read = @(Get-EdParaPaths $ed.View.Document.Blocks '') -join ' | '
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        if ($ed.Island) { Close-Ed $ed }
        Assert-Ed 'NestedFirstList-LiveShowsText: 편집 보기도 읽기 보기처럼 • ○ 글 (번호 · 인용 · 할 일 겹침 포함)' ($live -ceq $read -and
            $live.StartsWith('Disc>첫째 줄 | Disc>Circle>둘째 줄 | Disc>Circle>셋째 줄 | Decimal>Circle>번호 안 글 | Disc>인용>인용 안 글 | 문단 | None>', [StringComparison]::Ordinal) -and
            $live.EndsWith('- 할 일 안 글', [StringComparison]::Ordinal)) "편집 [$live] 읽기 [$read]"
        # 실제 배치: 글자가 그려졌고(폭 있음) 안쪽 기호만큼 첫째 줄보다 오른쪽, 보기 안
        $ed.Live.UpdateLayout()
        $rectOf = {
            param($needle)
            $p = Get-EdPoint $ed.Live $needle 0
            $tp = $ed.Live.GetPositionFromPoint($p, $true)
            @{ P = $p; R = $tp.GetCharacterRect('Forward') }
        }
        $first = & $rectOf '첫째'; $second = & $rectOf '둘째'; $third = & $rectOf '셋째'
        $laid = $second.P.X -gt $first.P.X + 8 -and [Math]::Abs($second.P.X - $third.P.X) -lt 0.5 -and $second.P.Y -gt $first.P.Y -and
            $third.P.Y -gt $second.P.Y -and $second.R.Height -gt 0 -and $second.P.X -lt $ed.Live.ActualWidth
        Assert-Ed 'NestedFirstList-LiveShowsText: 둘째 · 셋째 줄 글자가 실제 배치에서 안쪽 기호 뒤, 줄마다 아래로' $laid "첫째 $($first.P) 둘째 $($second.P) 셋째 $($third.P)"
        # 글자 첫머리를 누르면 겹친 기호 뒤(글자 앞)에 커서
        $hits = @((Find-EdHit $ed '둘째' 0), (Find-EdHit $ed '번호 안 글' 0), (Find-EdHit $ed '인용 안 글' 0)) -join ','
        Assert-Ed 'NestedFirstList-LiveShowsText: 글자 첫머리를 누르면 겹친 기호 뒤 (- - · 1. - · - >)' ($hits -ceq '1:4,4:5,6:4') $hits
    }
    # 11-24 실사용: Enter가 붙인 - 뒤에 습관대로 - 를 또 치면 - - 로 겹쳤다(편집 · 원문 둘 다). 실제 키 경로(Enter · 글자 입력)로 친다
    Invoke-EdCase 'ListMarker-TypedAgain' {
        $ed = New-EdEditor
        $detail = @(); $ok = $true
        foreach ($mode in 'live', 'source') {
            $null = Set-WtMemoEditorMode $ed $mode
            Set-EdText $ed '- 첫째 줄'
            if ($mode -eq 'live') { Open-EdAt $ed 0 6 } else { $ed.Source.Select($ed.Source.Text.Length, 0) }
            Send-EdKey $ed Return
            Send-EdText $ed '-'; Send-EdKey $ed Space; foreach ($ch in '둘', '째') { Send-EdText $ed $ch }
            Send-EdKey $ed Return
            Send-EdText $ed '1'; Send-EdText $ed '.'; Send-EdKey $ed Space   # 다른 종류 표지는 그대로 (하위 목록)
            $typed = Get-EdText $ed
            # Tab으로 하위 목록 만들기는 그대로
            Set-EdText $ed '- 첫째 줄'
            if ($mode -eq 'live') { Open-EdAt $ed 0 6 } else { $ed.Source.Select($ed.Source.Text.Length, 0) }
            Send-EdKey $ed Return
            Send-EdKey $ed Tab
            foreach ($ch in '안', '쪽') { Send-EdText $ed $ch }
            $tabbed = Get-EdLines $ed
            $one = $typed -ceq "- 첫째 줄`n- 둘째`n- 1. " -and $tabbed.Count -eq 2 -and $tabbed[1] -match '^\s+- 안쪽$'
            $ok = $ok -and $one
            $detail += "$mode [$($typed.Replace("`n", '¶'))] Tab [$($tabbed -join '¶')]"
            if ($mode -eq 'live') {
                Close-Ed $ed
                [void](Test-EdContract $ed '표지 겹침 막기')
            }
        }
        $null = Set-WtMemoEditorMode $ed 'live'
        Assert-Ed 'ListMarker-TypedAgain: 편집 · 원문 보기에서 Enter가 붙인 - 뒤에 - 를 또 쳐도 - - 로 겹치지 않고, 다른 표지 · Tab 하위 목록은 그대로' $ok ($detail -join ' / ')
    }

    # ---- 목록 항목 그 자리 편집 (항목 섬) ----
    # 12-06 사용자: 옵시디언처럼 * 치고 Tab을 누르면 그 자리에서 하위로 들어가야 한다. 전에는 고치는 동안 목록이 통째로 원문(*)으로 바뀌고
    # 하위 항목이 공백 2칸만 들어가 눈에 보이지 않았다. 이제 한 줄짜리 항목은 표지 · 들여쓰기를 그린 그대로 두고 글만 고친다
    Invoke-EdCase 'ItemIsland-KeepsMarker' {
        $ed = New-EdEditor
        $bad = @()
        $oldScale = Get-WtSetting 'ui.fontScale'
        try {
          # 글자 크기 작게 · 보통 · 크게 모두에서 자리가 맞아야 한다
          foreach ($scale in 's', 'l', 'm') {
            Set-WtSetting 'ui.fontScale' $scale
            Set-EdText $ed "글`n`n- 가나`n- 다라`n  - 마바`n`n1. 하나`n2. 둘`n`n- [ ] 할 일`n- [x] 끝낸 일`n`n맨 끝"
            $ed.Live.UpdateLayout()
            $drawn = @{}
            foreach ($t in '가나', '다라', '마바', '하나', '할 일', '끝낸 일', '맨 끝') { $drawn[$t] = Get-EdPoint $ed.Live $t 0 }
            $markers = @{}
            for ($i = 0; $i -lt $ed.Units.Count; $i++) { if ($ed.Units[$i].Kind -eq 'list-item') { $markers[$ed.Units[$i].Start] = [string]$ed.Sections[$i].Blocks.FirstBlock.MarkerStyle } }
            foreach ($c in @(@(2, '가나', '- '), @(3, '다라', '- '), @(4, '마바', '  - '), @(6, '하나', '1. '), @(9, '할 일', '- [ ] '), @(10, '끝낸 일', '- [x] '))) {
            Open-EdAt $ed $c[0] ($c[2].Length + 1)
            $ed.Live.UpdateLayout()
            $isl = $ed.Island; $box = $ed.IslandBox
            $r = $box.GetRectFromCharacterIndex(0)
            $x = $box.TranslatePoint([System.Windows.Point]::new($r.X + 1, 0), $ed.Live).X
            # 세로: 섬 판의 위 끝 + 글자 높이의 반 = 그린 글자의 가운데(블록이 움직이지 않았다). 입력칸 글자는 Lift만큼 올려 그린다
            $center = $ed.IslandPanel.TranslatePoint([System.Windows.Point]::new(0, 0), $ed.Live).Y + $box.FontFamily.LineSpacing * $box.FontSize / 2
            $lift = if ($ed.IslandLift) { - $ed.IslandLift.Y } else { 0 }
            $want = $drawn[$c[1]]
            $end = Get-EdPoint $ed.Live '맨 끝' 0
            $ok = $isl.Start -eq $c[0] -and $isl.End -eq $c[0] + 1 -and $isl.Prefix -ceq $c[2] -and $box.Text -ceq $c[1] -and $box.SelectionStart -eq 1 -and
                (Get-EdCaret $ed) -eq "$($c[0]):$($c[2].Length + 1)" -and $ed.IslandMarker.Visibility -eq 'Visible' -and
                [string]$ed.IslandMarker.Tag.List.MarkerStyle -ceq $markers[$c[0]] -and
                [Math]::Abs($x - $want.X) -le 1 -and [Math]::Abs($center - $want.Y) -le 1 -and $lift -ge 2 -and $lift -le 5 -and
                [Math]::Abs($end.Y - $drawn['맨 끝'].Y) -le 0.5 -and [object]::ReferenceEquals($box.RenderTransform, $ed.IslandLift)
            if (-not $ok) { $bad += "[$scale] $($c[1]): 섬 $($isl.Start)..$($isl.End) 앞머리 [$($isl.Prefix)] 상자 [$($box.Text)] 표지 $($ed.IslandMarker.Tag.List.MarkerStyle)/$($markers[$c[0]]) x $x/$($want.X) y $center/$($want.Y) 올림 $lift 끝 문단 $($end.Y)/$($drawn['맨 끝'].Y)" }
            if (-not (Test-EdContract $ed "항목 섬 $($c[1]) ($scale)")) { $bad += "[$scale] $($c[1]) 문서 약속" }
            }
            if ($scale -ne 'm') { Close-Ed $ed }
          }
        } finally { if ((Get-WtSetting 'ui.fontScale') -cne $oldScale) { Set-WtSetting 'ui.fontScale' $oldScale } }
        Assert-Ed 'ItemIsland-KeepsMarker: 한 줄짜리 항목은 표지를 그린 그대로 두고 글만 고친다(글자 자리 · 아래 글 자리가 그대로, 글자 크기 작게 · 보통 · 크게)' (-not $bad.Count) ($bad -join ' / ')
        # 끝낸 할 일은 고치는 동안에도 흐린 글자색(그린 글과 같음), 닫으면 보통 섬 글꼴로 돌아온다
        $done = Get-EdIslandStyle $ed
        Open-EdAt $ed 0 0
        Assert-Ed 'ItemIsland-KeepsMarker: 끝낸 할 일은 흐린 글자색으로 고치고, 다른 블록으로 가면 표지 보기를 숨기고 보통 글꼴' ([object]::ReferenceEquals($ed.IslandBox.Style, $edHost.FindResource('Memo.IslandDone')) -eq $false -and
            (Get-EdIslandStyle $ed) -eq 'Memo.Island' -and $ed.IslandMarker.Visibility -eq 'Collapsed' -and -not $ed.Island.Prefix -and $ed.IslandBox.Text -ceq '글' -and
            $ed.IslandBox.RenderTransform -is [System.Windows.Media.TranslateTransform]) "끝낸 일 글꼴 $done · 지금 $(Get-EdIslandStyle $ed)"
        Close-Ed $ed
        [void](Test-EdContract $ed '항목 섬 닫기')
        # 하위 단계 표지(동그라미 · 네모)는 표지용 작은 크기로, 항목 안 글 · 첫 단계 점 · 번호는 본문 크기로 그린다(편집 · 읽기 보기 같음)
        Set-EdText $ed "- 하나`n  - 둘`n    - 셋`n      - 넷`n`n1. 번호`n   1. 안 번호"
        [void](Complete-EdRender $ed)
        $ed.Live.UpdateLayout()
        $bodySize = Get-WtFontSize 'Memo.Body'; $markSize = Get-WtFontSize 'Memo.Marker'
        $sizes = @(for ($i = 0; $i -lt $ed.Units.Count; $i++) { $l = $ed.Sections[$i].Blocks.FirstBlock; "$($l.MarkerStyle):$($l.FontSize):$($l.ListItems.FirstListItem.FontSize)" }) -join ' '
        $null = Set-WtMemoEditorMode $ed 'read'
        $ed.View.UpdateLayout()
        $l0 = $ed.View.Document.Blocks.FirstBlock
        $l1 = @($l0.ListItems.FirstListItem.Blocks | Where-Object { $_ -is [System.Windows.Documents.List] })[0]
        $readSizes = "$($l0.MarkerStyle):$($l0.FontSize) $($l1.MarkerStyle):$($l1.FontSize):$($l1.ListItems.FirstListItem.FontSize)"
        $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        Assert-Ed 'ItemIsland-KeepsMarker: 하위 단계 표지(동그라미 · 네모)만 작은 크기, 글 · 점 · 번호는 본문 크기(편집 · 읽기 보기)' ($markSize -lt $bodySize -and
            $sizes -ceq "Disc:${bodySize}:$bodySize Circle:${markSize}:$bodySize Square:${markSize}:$bodySize Disc:${bodySize}:$bodySize Decimal:${bodySize}:$bodySize Decimal:${bodySize}:$bodySize" -and
            $readSizes -ceq "Disc:$bodySize Circle:${markSize}:$bodySize") "편집 [$sizes] 읽기 [$readSizes] 본문 $bodySize 표지 $markSize"
        # 그 자리에서 다루지 않는 항목은 전처럼 원문 섬
        $raw = @()
        foreach ($c in @(@("- 가`n  이어진 줄", 0, '이어진 줄이 있는 항목'), @('- - 겹친 목록', 0, '내용이 또 목록'), @('- # 제목', 0, '내용이 제목'), @('- > 인용', 0, '내용이 인용'), @("-`t탭 뒤 글", 0, '표지 뒤 탭'))) {
            Set-EdText $ed $c[0]
            Open-EdAt $ed $c[1] 2
            if ($ed.Island.Prefix -or $ed.IslandMarker.Visibility -ne 'Collapsed' -or ($ed.IslandBox.Text.Replace("`r`n", "`n")) -cne $c[0]) { $raw += "$($c[2]): 앞머리 [$($ed.Island.Prefix)] 상자 [$($ed.IslandBox.Text)]" }
            if (-not (Test-EdContract $ed "원문 섬 $($c[2])")) { $raw += "$($c[2]) 문서 약속" }
            Close-Ed $ed
        }
        Set-EdText $ed "- 가`n- 나"
        & $script:em { param($x) Open-WtMemoIslandAt $x 0 2 1 3 } $ed
        if ($ed.Island.Prefix -or $ed.IslandBox.Text -cne "- 가`r`n- 나") { $raw += "여러 항목 선택: 앞머리 [$($ed.Island.Prefix)]" }
        Assert-Ed 'ItemIsland-KeepsMarker: 이어진 줄 · 겹친 블록 · 여러 항목 선택은 원문 섬 그대로' (-not $raw.Count) ($raw -join ' / ')
        Close-Ed $ed
    }
    Invoke-EdCase 'ItemIsland-Tab' {
        $ed = New-EdEditor
        $text = "- 가`n- 나`n  - 나1`n- 다"
        Set-EdText $ed $text
        Open-EdAt $ed 1 3
        $holder = $ed.Island.Holder
        $ed.IslandBox.Select(0, 1)   # 고른 글도 그대로여야 한다
        Send-EdKey $ed Tab
        $isl = $ed.Island
        Assert-Ed 'ItemIsland-Tab: Tab은 그 자리에서 하위로(자식 항목도 같이), 섬 · 입력칸 글 · 고른 글은 그대로' ((Get-EdText $ed) -ceq "- 가`n  - 나`n    - 나1`n- 다" -and
            $isl.Start -eq 1 -and $isl.End -eq 2 -and $isl.Prefix -ceq '  - ' -and $ed.IslandBox.Text -ceq '나' -and $ed.IslandBox.SelectionStart -eq 0 -and $ed.IslandBox.SelectionLength -eq 1 -and
            [object]::ReferenceEquals($holder, $isl.Holder) -and $ed.Units[1].Depth -eq 1 -and $ed.Units[2].Depth -eq 2 -and
            [string]$ed.IslandMarker.Tag.List.MarkerStyle -ceq 'Circle' -and [string]$ed.Sections[2].Blocks.FirstBlock.MarkerStyle -ceq 'Square') "[$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($isl.Start)..$($isl.End) 앞머리 [$($isl.Prefix)] 상자 [$($ed.IslandBox.Text)]"
        [void](Test-EdContract $ed 'Tab 하위로')
        $ed.IslandBox.Select(1, 0)
        Send-EdKey $ed Tab
        Assert-Ed 'ItemIsland-Tab: 더 들일 수 없으면(위에 같은 깊이 항목 없음) 아무 일도 없고 탭 문자도 안 들어간다' ((Get-EdText $ed) -ceq "- 가`n  - 나`n    - 나1`n- 다" -and $ed.IslandBox.Text -ceq '나') "[$((Get-EdText $ed).Replace("`n", '¶').Replace("`t", '→'))]"
        Invoke-EdCommand $ed 'Shift+Tab'
        Assert-Ed 'ItemIsland-Tab: Shift+Tab은 그 자리에서 밖으로(자식도 같이)' ((Get-EdText $ed) -ceq $text -and $ed.Island.Prefix -ceq '- ' -and $ed.Island.Start -eq 1 -and
            (Get-EdCaret $ed) -eq '1:3' -and [object]::ReferenceEquals($holder, $ed.Island.Holder) -and [string]$ed.IslandMarker.Tag.List.MarkerStyle -ceq 'Disc') "[$((Get-EdText $ed).Replace("`n", '¶'))] 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed 'Shift+Tab 밖으로')
        Invoke-EdCommand $ed 'Shift+Tab'
        Assert-Ed 'ItemIsland-Tab: 맨 바깥에서 Shift+Tab은 아무 일도 없다' ((Get-EdText $ed) -ceq $text -and $ed.Island.Prefix -ceq '- ')
        Invoke-EdCommand $ed 'Ctrl+Z'
        $one = Get-EdText $ed
        Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed 'ItemIsland-Tab: 실행 취소는 한 번에 한 동작(Shift+Tab → Tab 순서로 되돌린다)' ($one -ceq "- 가`n  - 나`n    - 나1`n- 다" -and (Get-EdText $ed) -ceq $text) "[$($one.Replace("`n", '¶'))] → [$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed 'Tab 실행 취소')
        # 첫 항목: 들일 곳이 없다. 탭 문자도 넣지 않는다
        Open-EdAt $ed 0 3
        Send-EdKey $ed Tab
        Assert-Ed 'ItemIsland-Tab: 목록 첫 항목에서 Tab은 아무 일도 없고 탭 문자도 안 들어간다' ((Get-EdText $ed) -ceq $text -and $ed.IslandBox.Text -ceq '가') "[$((Get-EdText $ed).Replace("`n", '¶').Replace("`t", '→'))]"
        # 두 단계: 다 → 나 아래(나1과 형제) → 나1 아래
        Open-EdAt $ed 3 3
        Send-EdKey $ed Tab
        $once = (Get-EdText $ed).Replace("`n", '¶')
        Send-EdKey $ed Tab
        Assert-Ed 'ItemIsland-Tab: Tab 한 번이면 앞 항목의 자식과 형제, 또 누르면 그 아래로(두 단계)' ($once -ceq '- 가¶- 나¶  - 나1¶  - 다' -and (Get-EdText $ed) -ceq "- 가`n- 나`n  - 나1`n    - 다" -and
            $ed.Island.Prefix -ceq '    - ' -and $ed.Units[3].Depth -eq 2) "[$once] → [$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed 'Tab 두 번')
        # 번호 항목: 하위로 넣으면 그 단계 번호를 1부터(그대로 두면 앞 항목에 이어지는 글이 된다)
        Set-EdText $ed "1. 하나`n2. 둘`n3. 셋"
        Open-EdAt $ed 1 4
        Send-EdKey $ed Tab
        Assert-Ed 'ItemIsland-Tab: 번호 항목을 하위로 넣으면 1부터 다시 매기고 항목 섬 그대로' ((Get-EdText $ed) -ceq "1. 하나`n   1. 둘`n3. 셋" -and $ed.Island.Prefix -ceq '   1. ' -and
            $ed.IslandBox.Text -ceq '둘' -and $ed.Units[1].Depth -eq 1 -and [string]$ed.IslandMarker.Tag.List.MarkerStyle -ceq 'Decimal') "[$((Get-EdText $ed).Replace("`n", '¶'))] 앞머리 [$($ed.Island.Prefix)]"
        [void](Test-EdContract $ed '번호 Tab')
        # 할 일: 체크 상자째로 들어간다
        Set-EdText $ed "- [ ] 하나`n- [x] 둘"
        Open-EdAt $ed 1 7
        Send-EdKey $ed Tab
        Assert-Ed 'ItemIsland-Tab: 할 일 항목도 체크 상자째로 하위로' ((Get-EdText $ed) -ceq "- [ ] 하나`n  - [x] 둘" -and $ed.Island.Prefix -ceq '  - [x] ' -and $ed.IslandBox.Text -ceq '둘') "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '할 일 Tab')
        # 탭 문자 · 공백 4칸으로 들여 쓴 옛 글도 같은 깊이로 그리고 그 자리에서 고친다
        Set-EdText $ed "- 가`n`t- 탭`n- 나`n    - 넷"
        Open-EdAt $ed 1 4
        $tabItem = "$($ed.Island.Prefix.Replace("`t", '→'))|$($ed.IslandBox.Text)|$($ed.Units[1].Depth)"
        Open-EdAt $ed 3 7
        Assert-Ed 'ItemIsland-Tab: 탭 문자 · 공백 4칸 들여쓰기 항목도 항목 섬(깊이 1)' ($tabItem -ceq '→- |탭|1' -and $ed.Island.Prefix -ceq '    - ' -and $ed.IslandBox.Text -ceq '넷' -and $ed.Units[3].Depth -eq 1) "$tabItem / [$($ed.Island.Prefix)] 깊이 $($ed.Units[3].Depth)"
        Invoke-EdCommand $ed 'Shift+Tab'
        Assert-Ed 'ItemIsland-Tab: 공백 4칸 항목을 밖으로' ((Get-EdLines $ed)[3] -ceq '- 넷' -and $ed.Island.Prefix -ceq '- ') "[$((Get-EdLines $ed)[3])]"
        [void](Test-EdContract $ed '옛 들여쓰기')
        Close-Ed $ed
        # 긴 목록: Tab 한 번에 목록 전체를 문서에서 빼고 다시 넣지 않는다(바뀌지 않은 항목의 Section은 그 자리 그대로)
        $many = @(1..300 | ForEach-Object { "- 항목 $_" })
        Set-EdText $ed (Join-EdLines $many)
        [void](Complete-EdRender $ed)
        Open-EdAt $ed 150 5
        $before = @($ed.Sections)
        Send-EdKey $ed Tab
        $kept = 0
        for ($i = 0; $i -lt 300; $i++) { if ($i -ne 150 -and [object]::ReferenceEquals($before[$i], $ed.Sections[$i]) -and $ed.Sections[$i].Parent) { $kept++ } }
        Assert-Ed 'ItemIsland-Tab: 긴 목록(300 항목)에서 Tab은 바뀐 항목만 다시 그린다' ((Get-EdLines $ed)[150] -ceq '  - 항목 151' -and $kept -ge 297 -and $ed.Island.Prefix -ceq '  - ') "그대로 둔 Section $kept / 299"
        [void](Test-EdContract $ed '긴 목록 Tab')
        Close-Ed $ed
    }
    Invoke-EdCase 'ItemIsland-TypedLineLead' {
        $ed = New-EdEditor
        foreach ($case in @(
            @{ Text = "문단1`n문단2"; Line = 1; Mark = '1. ' }
            @{ Text = "문단1`n문단2"; Line = 1; Mark = '- ' }
            @{ Text = "문단1`n문단2"; Line = 1; Mark = '1)  ' }
            @{ Text = "문단1`n문단2"; Line = 1; Mark = '1. '; Ime = $true }
            @{ Text = "문단1`n문단2"; Line = 1; Mark = '2. '; Correct = $true }
            @{ Text = "문단1`n`n"; Line = 2; Mark = '1. ' }
            @{ Text = "문단1`n`n"; Line = 2; Mark = '10. ' }
        )) {
            Set-EdText $ed $case.Text
            Open-EdAt $ed $case.Line 0
            $box = $ed.IslandBox
            if ($case.Ime) {
                Send-EdComposition $ed Start
                $i = $box.SelectionStart
                $box.SelectedText = '한'
                $box.Select($i, 0)
                Send-EdComposition $ed End '한'
            }
            foreach ($ch in $case.Mark.ToCharArray()) {
                $i = $box.SelectionStart
                $box.SelectedText = [string]$ch
                $box.Select($i + 1, 0)
                Sync-EdUi
            }
            $mark = $case.Mark
            if ($case.Correct) {
                Assert-Ed '문단 바로 다음 줄의 2. 는 문단 이어쓰기' (-not $ed.Island.Prefix -and $ed.Units[0].Kind -eq 'para')
                $i = $box.Text.IndexOf('2. ', [StringComparison]::Ordinal)
                $box.Select($i, 1); $box.SelectedText = '1'; $box.Select($i + 3, 0)
                Sync-EdUi
                $mark = '1. '
            }
            $lines = $case.Text -split "`n"
            if ($case.Ime) { $lines[$case.Line] = '한' + $lines[$case.Line] }
            $lines[$case.Line] = $mark + $lines[$case.Line]
            Assert-Ed "입력한 줄을 목록 항목으로 (줄 $($case.Line), [$mark], 한글 조합 $([bool]$case.Ime))" (
                $ed.Island.Start -eq $case.Line -and $ed.Island.First -eq $ed.Island.Last -and
                $ed.Units[$ed.Island.First].Kind -eq 'list-item' -and $ed.Island.Prefix -ceq $mark -and
                (Get-EdCaret $ed) -eq "$($case.Line):$($mark.Length)" -and (Get-EdText $ed) -ceq ($lines -join "`n")
            ) "앞머리 [$($ed.Island.Prefix)] 커서 $(Get-EdCaret $ed)"
            [void](Test-EdContract $ed '표지를 입력한 줄')
        }
        Close-Ed $ed
    }
    Invoke-EdCase 'ItemIsland-TypeAndKeys' {
        $ed = New-EdEditor
        # 빈 줄에 표지를 치면 그 자리에서 목록 항목이 된다(표지 보기가 보이고 입력칸에는 글만)
        $made = @()
        foreach ($mk in '*', '-', '+', '1.') {
            Set-EdText $ed "글`n`n"
            Open-EdAt $ed 2 0
            $holder = $ed.Island.Holder
            foreach ($ch in $mk.ToCharArray()) { Send-EdText $ed ([string]$ch) }
            $before = [string]$ed.Island.Prefix
            Send-EdKey $ed Space
            $empty = "$($ed.Island.Prefix)|$($ed.IslandBox.Text)|$($ed.IslandMarker.Visibility)"   # 글을 치기 전(표지만 있는 빈 항목)에도 표지가 그려진다
            foreach ($ch in '글', '자') { Send-EdText $ed $ch }
            Sync-EdUi
            if ($before -or $empty -cne "$mk ||Visible" -or $ed.Island.Prefix -cne "$mk " -or $ed.IslandBox.Text -cne '글자' -or (Get-EdText $ed) -cne "글`n`n$mk 글자" -or $ed.IslandMarker.Visibility -ne 'Visible' -or
                -not [object]::ReferenceEquals($holder, $ed.Island.Holder) -or (Get-EdCaret $ed) -ne "2:$($mk.Length + 3)") { $made += "[$mk] 빈 항목 [$empty] 앞머리 [$($ed.Island.Prefix)] 상자 [$($ed.IslandBox.Text)] 글 [$((Get-EdText $ed).Replace("`n", '¶'))] 커서 $(Get-EdCaret $ed) 같은 자리 $([object]::ReferenceEquals($holder, $ed.Island.Holder))" }
            if (-not (Test-EdContract $ed "표지 치기 $mk")) { $made += "[$mk] 문서 약속" }
        }
        Assert-Ed 'ItemIsland-TypeAndKeys: 빈 줄에 * · - · + · 1. 과 공백을 치면 그 자리에서 목록 항목(같은 섬 자리, 커서 그대로)' (-not $made.Count) ($made -join ' / ')
        # 빈 글(단위가 하나도 없음)에서도 된다. 이때는 문서를 새로 꾸리므로 섬 자리 블록은 바뀔 수 있다
        Set-EdText $ed ''
        Open-EdAt $ed 0 0
        $holder = $ed.Island.Holder
        Send-EdText $ed '*'; Send-EdKey $ed Space
        $emptyDoc = "$($ed.Island.Prefix)|$($ed.Units.Count)|$([object]::ReferenceEquals($holder, $ed.Island.Holder))"
        Send-EdText $ed '가'
        Sync-EdUi
        # 새 메모의 첫 줄: 섬 자리 블록을 그대로 둔다(섬 상자를 떼었다 붙이면 포커스가 잠깐 끊겨 바로 이어 친 글자가 빠질 수 있다)
        Assert-Ed 'ItemIsland-TypeAndKeys: 빈 글의 첫 줄에 * 과 공백을 쳐도 목록 항목(섬 자리 그대로)' ($emptyDoc -ceq '* |1|True' -and $ed.Island.Prefix -ceq '* ' -and $ed.IslandBox.Text -ceq '가' -and
            (Get-EdText $ed) -ceq '* 가' -and (Get-EdCaret $ed) -eq '0:3') "빈 항목 [$emptyDoc] 앞머리 [$($ed.Island.Prefix)] 상자 [$($ed.IslandBox.Text)] 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '빈 글 표지 치기')
        Send-EdKey $ed Return; Send-EdKey $ed Tab; Send-EdText $ed '나'
        Close-Ed $ed
        Assert-Ed 'ItemIsland-TypeAndKeys: 빈 글에서 시작해 * 가 Enter Tab 나 → 하위 항목' ((Get-EdText $ed) -ceq "* 가`n  * 나" -and $ed.Units.Count -eq 2 -and $ed.Units[1].Depth -eq 1) "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '빈 글에서 하위 항목')
        # Enter: 아래에 같은 깊이 새 항목. 앞 항목은 바로 그리고 섬(같은 자리 블록)은 새 항목으로
        Set-EdText $ed "- 가"
        Open-EdAt $ed 0 3
        $holder = $ed.Island.Holder
        Send-EdKey $ed Return
        Send-EdText $ed '나'
        Assert-Ed 'ItemIsland-TypeAndKeys: Enter는 아래에 새 항목(항목 섬 · 같은 섬 자리)' ((Get-EdText $ed) -ceq "- 가`n- 나" -and $ed.Island.Start -eq 1 -and $ed.Island.Prefix -ceq '- ' -and $ed.IslandBox.Text -ceq '나' -and
            [object]::ReferenceEquals($holder, $ed.Island.Holder) -and $ed.Sections[0].Parent) "[$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($ed.Island.Start) 앞머리 [$($ed.Island.Prefix)]"
        [void](Test-EdContract $ed '항목 Enter')
        # 글 가운데 Enter: 뒤 글이 새 항목으로
        $ed.IslandBox.Select(0, 0)
        Send-EdText $ed '다'
        $ed.IslandBox.Select(1, 0)
        Send-EdKey $ed Return
        Assert-Ed 'ItemIsland-TypeAndKeys: 글 가운데 Enter는 뒤 글을 새 항목으로' ((Get-EdText $ed) -ceq "- 가`n- 다`n- 나" -and $ed.Island.Start -eq 2 -and $ed.IslandBox.Text -ceq '나' -and (Get-EdCaret $ed) -eq '2:2') "[$((Get-EdText $ed).Replace("`n", '¶'))] 커서 $(Get-EdCaret $ed)"
        # 하위 항목 만들기: Enter → Tab → 글 (목록이 원문으로 바뀌지 않는다)
        $ed.IslandBox.Select(1, 0)
        Send-EdKey $ed Return
        Send-EdKey $ed Tab
        foreach ($ch in '안', '쪽') { Send-EdText $ed $ch }
        Assert-Ed 'ItemIsland-TypeAndKeys: Enter → Tab → 글로 하위 항목을 만든다(섬은 그 항목만)' ((Get-EdText $ed) -ceq "- 가`n- 다`n- 나`n  - 안쪽" -and $ed.Island.Start -eq 3 -and $ed.Island.End -eq 4 -and
            $ed.Island.Prefix -ceq '  - ' -and $ed.IslandBox.Text -ceq '안쪽') "[$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($ed.Island.Start)..$($ed.Island.End)"
        [void](Test-EdContract $ed '하위 항목 만들기')
        # 12-06 사용자가 말한 그대로: * 치고(빈 항목) 바로 Tab. 빈 하위 항목은 마크다운으로는 위 줄에 이어진 글(- 면 제목 밑줄)이지만
        # 고치는 동안에는 하위 항목으로 그린다(표지가 그 자리에서 안으로 들어간다). 글을 치면 진짜 항목이 된다
        foreach ($mk in '*', '-', '1.') {
            Set-EdText $ed "$mk 상위"
            Open-EdAt $ed 0 ($mk.Length + 3)
            Send-EdKey $ed Return
            Send-EdKey $ed Tab
            $isl = $ed.Island
            $sub = if ($mk -eq '1.') { '   1. ' } else { "  $mk " }
            $emptyOk = (Get-EdLines $ed)[1] -ceq $sub -and $isl.Start -eq 1 -and $isl.End -eq 2 -and $isl.Prefix -ceq $sub -and $ed.IslandBox.Text -ceq '' -and
                $ed.IslandMarker.Visibility -eq 'Visible' -and $ed.Units.Count -eq 2 -and $ed.Units[1].Depth -eq 1 -and $ed.Sections[0].Parent -and (Test-EdContract $ed "빈 하위 항목 $mk")
            Send-EdText $ed '하'; Send-EdText $ed '위'
            Close-Ed $ed
            Assert-Ed "ItemIsland-TypeAndKeys: [$mk] 빈 항목에서 Tab을 누르면 그 자리에서 하위 항목(위 항목은 그린 그대로), 글을 치면 하위 항목으로 남는다" ($emptyOk -and
                (Get-EdText $ed) -ceq "$mk 상위`n$($sub)하위" -and $ed.Units.Count -eq 2 -and $ed.Units[1].Depth -eq 1) "[$((Get-EdText $ed).Replace("`n", '¶'))] 빈 항목 때 $emptyOk · 단위 $($ed.Units.Count)"
            [void](Test-EdContract $ed "빈 하위 항목 뒤 $mk")
        }
        # 빈 하위 항목을 그대로 두고 떠나면 마크다운 그대로 다시 나눈다(문서 약속이 지켜진다)
        Set-EdText $ed "* 상위`n`n끝"
        Open-EdAt $ed 0 4
        Send-EdKey $ed Return; Send-EdKey $ed Tab
        Open-EdAt $ed 3 0
        Assert-Ed 'ItemIsland-TypeAndKeys: 빈 하위 항목을 두고 떠나면 마크다운 그대로 다시 나눈다' ((Get-EdText $ed) -ceq "* 상위`n  * `n`n끝" -and $ed.Island.Start -eq 3) "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '빈 하위 항목 두고 떠나기')
        Set-EdText $ed "- 가`n- 다`n- 나`n  - 안쪽"
        Open-EdAt $ed 3 6
        # 빈 안쪽 항목에서 Enter: 한 단계 밖으로(섬을 넓히지 않고), 빈 맨 바깥 항목에서 Enter: 목록 끝
        Send-EdKey $ed Return
        $holder = $ed.Island.Holder
        Send-EdKey $ed Return
        $out = "$((Get-EdText $ed).Replace("`n", '¶'))|$($ed.Island.Prefix)|$($ed.Island.Start)|$([object]::ReferenceEquals($holder, $ed.Island.Holder))"
        Send-EdKey $ed Return
        Assert-Ed 'ItemIsland-TypeAndKeys: 빈 안쪽 항목 Enter는 한 단계 밖으로, 빈 맨 바깥 항목 Enter는 목록을 끝낸다' ($out -ceq '- 가¶- 다¶- 나¶  - 안쪽¶- |- |4|True' -and
            (Get-EdText $ed) -ceq "- 가`n- 다`n- 나`n  - 안쪽`n`n" -and -not $ed.Island.Prefix -and $ed.IslandMarker.Visibility -eq 'Collapsed') "$out → [$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '빈 항목 Enter')
        # 글 맨 앞 Backspace: 안쪽 항목은 밖으로, 맨 바깥 항목은 표지를 지운다(위 줄과 잇지 않는다)
        Set-EdText $ed "- 가`n  - 나`n    - 나1"
        Open-EdAt $ed 1 4
        Send-EdKey $ed Back
        $step1 = "$((Get-EdText $ed).Replace("`n", '¶'))|$($ed.Island.Prefix)|$(Get-EdCaret $ed)"
        [void](Test-EdContract $ed 'Backspace 밖으로')
        Send-EdKey $ed Back
        Assert-Ed 'ItemIsland-TypeAndKeys: 글 맨 앞 Backspace는 안쪽 항목을 밖으로(자식도 같이), 맨 바깥 항목은 표지를 지워 보통 줄로' ($step1 -ceq '- 가¶- 나¶  - 나1|- |1:2' -and
            (Get-EdText $ed) -ceq "- 가`n`n나`n  - 나1" -and (Get-EdCaret $ed) -eq '2:0' -and -not $ed.Island.Prefix) "$step1 → [$((Get-EdText $ed).Replace("`n", '¶'))] 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed 'Backspace 표지 지우기')
        Invoke-EdCommand $ed 'Ctrl+Z'; Invoke-EdCommand $ed 'Ctrl+Z'
        Assert-Ed 'ItemIsland-TypeAndKeys: Backspace 두 번을 실행 취소 두 번으로 되돌린다' ((Get-EdText $ed) -ceq "- 가`n  - 나`n    - 나1") "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        # 글 가운데 Backspace는 편집기가 가로채지 않는다(글자 지우기는 입력칸 몫): 표지 · 다른 줄은 그대로
        Open-EdAt $ed 1 5
        Send-EdKey $ed Back
        $lines = Get-EdLines $ed
        Assert-Ed 'ItemIsland-TypeAndKeys: 글 가운데 Backspace는 표지와 다른 줄을 건드리지 않는다' ($lines.Count -eq 3 -and $lines[0] -ceq '- 가' -and $lines[1].StartsWith('  - ') -and $lines[2] -ceq '    - 나1' -and $ed.Island.Prefix -ceq '  - ') "[$($lines -join '¶')]"
        # ↑ ↓: 지키는 칸은 글 기준(표지 뒤부터). 깊이가 다른 항목 사이를 오가도 글자 자리가 이어진다
        Set-EdText $ed "- 가나다라`n  - 마바사아`n- 자차카타"
        Open-EdAt $ed 0 4
        Send-EdKey $ed Down
        $down1 = Get-EdCaret $ed
        Send-EdKey $ed Down
        $down2 = Get-EdCaret $ed
        Send-EdKey $ed Up; Send-EdKey $ed Up
        Assert-Ed 'ItemIsland-TypeAndKeys: ↑ ↓는 글 기준 칸을 지킨다(- 가나|다라 → 마바|사아 → 자차|카타 → 다시 위로)' ($down1 -eq '1:6' -and $down2 -eq '2:4' -and (Get-EdCaret $ed) -eq '0:4') "$down1 → $down2 → $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '위아래 이동')
        # ← →: 글 맨 앞에서 ←는 앞 줄 끝, 줄 끝에서 →는 다음 항목 글 맨 앞
        Open-EdAt $ed 1 4
        Send-EdKey $ed Left
        $left = Get-EdCaret $ed
        Send-EdKey $ed Right
        Assert-Ed 'ItemIsland-TypeAndKeys: 글 맨 앞 ←는 앞 항목 끝, →는 다음 항목 글 맨 앞' ($left -eq '0:6' -and (Get-EdCaret $ed) -eq '1:4') "$left → $(Get-EdCaret $ed)"
        Close-Ed $ed
    }
    Invoke-EdCase 'ItemIsland-Task' {
        $ed = New-EdEditor
        Set-EdText $ed "- [ ] 할 일`n- 보통"
        Open-EdAt $ed 0 8
        $holder = $ed.Island.Holder
        # 고치는 항목의 체크 상자를 누른 것과 같은 길
        & $script:em { param($x) Switch-WtMemoIslandTask $x } $ed
        Assert-Ed 'ItemIsland-Task: 고치는 항목의 체크 상자를 누르면 완료 표시가 바뀌고 글 · 커서는 그대로' ((Get-EdText $ed) -ceq "- [x] 할 일`n- 보통" -and $ed.Island.Prefix -ceq '- [x] ' -and
            $ed.IslandBox.Text -ceq '할 일' -and (Get-EdCaret $ed) -eq '0:8' -and [object]::ReferenceEquals($holder, $ed.Island.Holder) -and
            [object]::ReferenceEquals($ed.IslandBox.Style, $edHost.FindResource('Memo.IslandDone'))) "[$((Get-EdText $ed).Replace("`n", '¶'))] 앞머리 [$($ed.Island.Prefix)] 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '체크 상자 누르기')
        # Ctrl+L(할 일 ↔ 완료): 앞머리 안을 고치는 명령도 고친 뒤 항목 섬으로 돌아온다
        Invoke-EdCommand $ed 'Ctrl+L'
        Assert-Ed 'ItemIsland-Task: Ctrl+L로 완료를 풀어도 항목 섬(체크 상자) 그대로' ((Get-EdText $ed) -ceq "- [ ] 할 일`n- 보통" -and $ed.Island.Prefix -ceq '- [ ] ' -and $ed.IslandBox.Text -ceq '할 일' -and
            (Get-EdCaret $ed) -eq '0:8' -and (Get-EdIslandStyle $ed) -eq 'Memo.Island') "[$((Get-EdText $ed).Replace("`n", '¶'))] 앞머리 [$($ed.Island.Prefix)] 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed 'Ctrl+L 풀기')
        # 보통 항목에서 Ctrl+L: 체크 상자가 생긴다. 글 앞에 [ ] 를 쳐도 같다
        Open-EdAt $ed 1 4
        Invoke-EdCommand $ed 'Ctrl+L'
        $made = "$((Get-EdLines $ed)[1])|$($ed.Island.Prefix)|$($ed.IslandBox.Text)"
        Set-EdText $ed '- 글'
        Open-EdAt $ed 0 2
        Send-EdText $ed '['; Send-EdKey $ed Space; Send-EdText $ed ']'; Send-EdKey $ed Space
        Sync-EdUi
        Assert-Ed 'ItemIsland-Task: 보통 항목에 Ctrl+L · [ ] 치기로 체크 상자가 생긴다(항목 섬 그대로)' ($made -ceq '- [ ] 보통|- [ ] |보통' -and (Get-EdText $ed) -ceq '- [ ] 글' -and
            $ed.Island.Prefix -ceq '- [ ] ' -and $ed.IslandBox.Text -ceq '글' -and (Get-EdCaret $ed) -eq '0:6') "$made / [$(Get-EdText $ed)] 앞머리 [$($ed.Island.Prefix)] 커서 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '체크 상자 만들기')
        # 그린 체크 표시(다른 항목)를 누르는 길은 그대로: 원문 섬을 거쳐 바꾸고 닫는다
        Set-EdText $ed "- [ ] 하나`n- [ ] 둘"
        Open-EdAt $ed 0 7
        $link = Find-EdTaskLink $ed.Live 2
        & $script:em { param($l, $el) Invoke-WtMemoTaskClick $l $el } 2 $link
        Assert-Ed 'ItemIsland-Task: 그린 체크 표시를 누르면 그 줄만 바뀐다' ((Get-EdText $ed) -ceq "- [ ] 하나`n- [x] 둘") "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '그린 체크 표시')
        # 고치는 항목의 표지 자리(입력칸 왼쪽)를 누른다. 섬 판은 그린 단위가 아니라서 보기의 누름 처리기가 따로 받는다(글 끝으로 튀지 않는다)
        # 누름 흉내: 좌표는 섬 판 기준. GetPosition은 묻는 요소 기준으로 옮겨 준다
        function New-EdPanelDown($Ed, [double]$X, [double]$Y) {
            $o = [pscustomobject]@{ OriginalSource = $Ed.Live; Handled = $false; Panel = $Ed.IslandPanel; Point = [System.Windows.Point]::new($X, $Y) }
            $o | Add-Member ScriptMethod GetPosition { param($el) if ([object]::ReferenceEquals($el, $this.Panel)) { $this.Point } else { $this.Panel.TranslatePoint($this.Point, $el) } }
            $o
        }
        Set-EdText $ed "- [ ] 할 일 글자`n- 끝"
        Open-EdAt $ed 0 9
        $ed.Live.UpdateLayout()
        $from = $ed.Island.TaskFrom
        $down = New-EdPanelDown $ed ($from + 6) 8
        & $script:em { param($s, $e) Invoke-WtMemoLiveMouseDown $s $e } $ed.Live $down
        $toggled = "$((Get-EdLines $ed)[0])|$(Get-EdCaret $ed)|$($down.Handled)"
        $ed.Live.UpdateLayout()
        $down = New-EdPanelDown $ed 3 8                                    # 체크 상자 왼쪽 빈 곳: 글 맨 앞으로
        & $script:em { param($s, $e) Invoke-WtMemoLiveMouseDown $s $e } $ed.Live $down
        $front = "$(Get-EdCaret $ed)|$($down.Handled)|$((Get-EdLines $ed)[0])"
        $down = New-EdPanelDown $ed ($ed.IslandPanel.ActualWidth - 4) ($ed.IslandPanel.ActualHeight - 0.5)   # 입력칸 아래 틈 · 글 오른쪽: 글 끝으로
        & $script:em { param($s, $e) Invoke-WtMemoLiveMouseDown $s $e } $ed.Live $down
        Assert-Ed 'ItemIsland-Task: 고치는 항목의 체크 상자를 누르면 완료 표시가 바뀌고, 표지 왼쪽을 누르면 글 맨 앞, 글 오른쪽 틈을 누르면 글 끝' ($from -gt 0 -and
            $toggled -ceq '- [x] 할 일 글자|0:9|True' -and $front -ceq '0:6|True|- [x] 할 일 글자' -and (Get-EdCaret $ed) -eq '0:12' -and $down.Handled -and $ed.Island.Start -eq 0) "체크 상자 자리 $from · [$toggled] [$front] 끝 $(Get-EdCaret $ed)"
        [void](Test-EdContract $ed '표지 자리 누르기')
    }
    Invoke-EdCase 'ItemIsland-FindAndCommands' {
        $ed = New-EdEditor
        Set-EdText $ed "- 가 - 나`n- 다"
        Open-EdAt $ed 0 3
        $text = (Get-WtMemoEditorText $ed).Replace("`r`n", "`n")
        # 찾은 곳이 표지 안이면 원문 섬으로 바꿔 그 글자를 고른다. 그 섬은 닫을 때까지 원문 섬
        & $script:em { param($x, $t) Select-WtMemoTextRange $x $t 0 2 } $ed $text
        $inLead = "$($ed.Island.Prefix)|$($ed.IslandBox.SelectedText)|$($ed.IslandMarker.Visibility)"
        & $script:em { param($x, $t) Select-WtMemoTextRange $x $t 2 1 } $ed $text
        Assert-Ed 'ItemIsland-FindAndCommands: 찾은 곳이 표지 안이면 원문 섬에서 고르고, 글 안이면 그 글을 고른다' ($inLead -ceq '|- |Collapsed' -and $ed.IslandBox.SelectedText -ceq '가' -and -not $ed.Island.Prefix) "$inLead → [$($ed.IslandBox.SelectedText)]"
        [void](Test-EdContract $ed '찾기 표지 안')
        # 다른 항목의 글 안을 찾으면 항목 섬으로 열고 그 글만 고른다
        & $script:em { param($x, $t) Select-WtMemoTextRange $x $t 10 1 } $ed $text
        Assert-Ed 'ItemIsland-FindAndCommands: 글 안의 일치는 항목 섬에서 고른다' ($ed.Island.Prefix -ceq '- ' -and $ed.IslandBox.SelectedText -ceq '다' -and $ed.Island.Start -eq 1) "앞머리 [$($ed.Island.Prefix)] 고른 글 [$($ed.IslandBox.SelectedText)]"
        # 서식 명령 · 붙여넣기는 글 자리 기준으로 그대로 된다
        Set-EdText $ed '- 굵게 글'
        Open-EdAt $ed 0 2
        $ed.IslandBox.Select(0, 2)
        Invoke-EdCommand $ed 'Ctrl+B'
        $bold = Get-EdText $ed
        $ed.IslandBox.Select($ed.IslandBox.Text.Length, 0)
        $ed.IslandBox.SelectedText = "붙임`r`n- 둘째"   # 입력칸의 붙여넣기(여러 줄)
        $ed.IslandBox.Select($ed.IslandBox.Text.Length, 0)
        Sync-EdUi
        Assert-Ed 'ItemIsland-FindAndCommands: 굵게 · 여러 줄 붙여넣기가 글 자리에 들어가고 섬은 커서가 있는 항목으로' ($bold -ceq '- **굵게** 글' -and (Get-EdText $ed) -ceq "- **굵게** 글붙임`n- 둘째" -and
            $ed.Island.Start -eq 1 -and $ed.Island.Prefix -ceq '- ' -and $ed.IslandBox.Text -ceq '둘째') "[$bold] → [$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($ed.Island.Start) 앞머리 [$($ed.Island.Prefix)]"
        [void](Test-EdContract $ed '서식 · 붙여넣기')
        # 모드 왕복 · 실행 취소 · 다시 실행에도 글이 그대로
        $t0 = Get-EdText $ed
        $null = Set-WtMemoEditorMode $ed 'source'; $null = Set-WtMemoEditorMode $ed 'live'
        [void](Complete-EdRender $ed)
        Assert-Ed 'ItemIsland-FindAndCommands: 원문 보기에 다녀와도 글이 그대로' ((Get-EdText $ed) -ceq $t0)
    }
    Invoke-EdCase 'ItemIsland-Ime' {
        $ed = New-EdEditor
        Set-EdText $ed "- 가`n- 나"
        Open-EdAt $ed 1 3
        # 한글 조합 중 Tab: 조합 중에는 글을 건드리지 않고, 확정 뒤 입력기가 넣은 탭 문자를 빼고 들여쓴다
        Send-EdComposition $ed Start
        $box = $ed.IslandBox
        $box.SelectedText = '한'; $box.Select($box.Text.Length, 0)
        & $script:em { param($b) Add-WtMemoImePending $b 'tab' $false } $box
        $during = "$(Get-EdText $ed)".Replace("`n", '¶')
        $box.SelectedText = "`t"; $box.Select($box.Text.Length, 0)
        Send-EdComposition $ed End '한'
        Sync-EdUi
        Assert-Ed 'ItemIsland-Ime: 한글 조합 중 Tab은 확정 뒤에 들여쓴다(글자는 한 번, 탭 문자는 남지 않는다)' ($during -ceq '- 가¶- 나한' -and (Get-EdText $ed) -ceq "- 가`n  - 나한" -and
            $ed.Island.Prefix -ceq '  - ' -and $ed.IslandBox.Text -ceq '나한') "조합 중 [$during] → [$((Get-EdText $ed).Replace("`n", '¶').Replace("`t", '→'))] 앞머리 [$($ed.Island.Prefix)]"
        [void](Test-EdContract $ed '조합 중 Tab')
        # 입력기가 확정 뒤 Tab 키를 보통 키로 다시 보내는 경우: 그 키가 이미 옮겼으므로 뒤처리가 또 옮기지 않는다(Shift+Tab 두 번 방지)
        Set-EdText $ed "- 가`n  - 나`n    - 다"
        Open-EdAt $ed 2 7
        Send-EdComposition $ed Start
        $box.SelectedText = '한'; $box.Select($box.Text.Length, 0)
        & $script:em { param($b) Add-WtMemoImePending $b 'tab' $true } $box
        Send-EdComposition $ed End '한'
        & $script:em { param($x, $b) $x.TabKeyAt = [datetime]::UtcNow; [void](Invoke-WtMemoIndentKey $b $true) } $ed $box   # 다시 온 Shift+Tab(보통 키)
        Sync-EdUi
        Assert-Ed 'ItemIsland-Ime: 조합 중 Shift+Tab을 입력기가 보통 키로 다시 보내도 한 단계만 밖으로' ((Get-EdText $ed) -ceq "- 가`n  - 나`n  - 다한" -and $ed.Island.Prefix -ceq '  - ') "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        # 다시 보내지 않는 경우: 뒤처리가 한 단계 밖으로
        Send-EdComposition $ed Start
        $box.SelectedText = '글'; $box.Select($box.Text.Length, 0)
        & $script:em { param($b) Add-WtMemoImePending $b 'tab' $true } $box
        Send-EdComposition $ed End '글'
        Sync-EdUi
        Assert-Ed 'ItemIsland-Ime: 조합 중 Shift+Tab(다시 보내지 않음)은 확정 뒤 한 단계 밖으로, 글자는 한 번' ((Get-EdText $ed) -ceq "- 가`n  - 나`n- 다한글" -and $ed.Island.Prefix -ceq '- ') "[$((Get-EdText $ed).Replace("`n", '¶'))]"
        [void](Test-EdContract $ed '조합 중 Shift+Tab')
        Set-EdText $ed "- 가`n  - 나한"
        Open-EdAt $ed 1 6
        # 조합 중 Enter: 확정 뒤 입력기가 넣은 줄바꿈을 목록 이어 쓰기로 바꾼다
        Send-EdComposition $ed Start
        $box.SelectedText = '글'; $box.Select($box.Text.Length, 0)
        & $script:em { param($b) Add-WtMemoImePending $b 'enter' } $box
        $box.SelectedText = "`r`n"; $box.Select($box.Text.Length, 0)
        Send-EdComposition $ed End '글'
        Sync-EdUi
        Assert-Ed 'ItemIsland-Ime: 한글 조합 중 Enter는 확정 뒤 같은 깊이 새 항목(글자는 한 번)' ((Get-EdText $ed) -ceq "- 가`n  - 나한글`n  - " -and $ed.Island.Start -eq 2 -and $ed.Island.Prefix -ceq '  - ' -and $ed.IslandBox.Text -ceq '') "[$((Get-EdText $ed).Replace("`n", '¶'))] 섬 $($ed.Island.Start) 앞머리 [$($ed.Island.Prefix)]"
        [void](Test-EdContract $ed '조합 중 Enter')
        # 조합 중에는 항목 섬 ↔ 원문 섬을 바꾸지 않는다: 빈 줄에서 '* '를 친 직후 조합이 시작돼도 확정 뒤에 맞춘다
        Set-EdText $ed ''
        Open-EdAt $ed 0 0
        Send-EdText $ed '*'
        Send-EdComposition $ed Start
        $box.SelectedText = ' '; $box.Select($box.Text.Length, 0)
        Sync-EdUi
        $mid = "$($ed.Island.Prefix)|$($box.Text)"
        Send-EdComposition $ed End ' '
        Sync-EdUi
        Assert-Ed 'ItemIsland-Ime: 조합 중에는 섬 모양을 바꾸지 않고 확정 뒤에 항목 섬으로' ($mid -ceq '|* ' -and $ed.Island.Prefix -ceq '* ' -and $ed.IslandBox.Text -ceq '' -and (Get-EdText $ed) -ceq '* ') "조합 중 [$mid] → 앞머리 [$($ed.Island.Prefix)] 상자 [$($ed.IslandBox.Text)]"
        [void](Test-EdContract $ed '조합 중 표지')
    }

    Invoke-EdCase 'Region-YamlOpening' {
        $ed = New-EdEditor
        Set-EdText $ed "---# 제목`n`n본문`n`n---`n끝"
        Open-EdAt $ed 0 3
        Send-EdKey $ed Return
        Sync-EdUi
        Assert-EdContract $ed '첫 줄에서 Enter로 속성을 열면 닫는 줄까지 한 단위'
    }
    Invoke-EdCase 'Region-OverlappingTable' {
        $ed = New-EdEditor
        Set-EdText $ed "앞`n`n**| 이**름 | 값 |`n|---|---|`n| 1 - | 2 |`n`n> 인용"
        Open-EdAt $ed 5 0
        Send-EdText $ed 'x'
        Send-EdKey $ed Up
        Sync-EdUi
        Assert-EdContract $ed '표와 시작 줄이 같던 문단을 함께 다시 나눈다'
    }

    # ---- 무작위 편집 (고정 시드) ----
    # 코드 블록 없는 글로 돌린다 (울타리 짝이 깨지면 알려진 버그 fence-kind-change에 걸려 그 뒤를 못 봐서)
    $randSample = @($sample[0..10]) + @($sample[15..25])
    $randText = Join-EdLines $randSample
    foreach ($seed in $Seeds) {
        Invoke-EdCase "무작위 편집 (시드 $seed)" {
            $ed = New-EdEditor
            Set-EdText $ed $randText
            $rnd = [System.Random]::new($seed)
            $snips = @('a', '가', '- ', '# ', '> ', '1. ', '**', '[[x]]', '|', '[', ' ', '    ', '- [ ] ', '---')
            $keys = @('Up', 'Down', 'Left', 'Right', 'Back', 'Delete', 'Return', 'Tab', 'Home', 'End', 'PageUp')
            $cmds = @('Ctrl+B', 'Shift+Tab', 'Alt+Up', 'Alt+Down', 'Ctrl+Home', 'Ctrl+End', 'Shift+Down', 'Shift+Up', 'Ctrl+L')
            $log = [System.Collections.Generic.List[string]]::new()
            $okAll = $true
            $lastTyped = $false
            $steps = $Steps
            for ($n = 0; $n -lt $steps -and $okAll; $n++) {
                $r = $rnd.Next(100)
                # 실행 취소 단위(쉬었다 치기)를 시각이 아니라 시드로 정한다 (같은 시드면 같은 결과).
                # 바로 앞이 글자 치기였을 때만 이어 친 것으로 본다
                if ($lastTyped -and $rnd.Next(3)) { $ed.LastEdit = [datetime]::UtcNow } else { Suspend-EdTyping $ed }
                $lastTyped = $false
                $what = ''
                $prevText = Get-EdText $ed
                $prevIsl = if ($ed.Island) { "섬 $($ed.Island.Start)..$($ed.Island.End) 커서 $(Get-EdCaret $ed) 섬 글 [$($ed.IslandBox.Text.Replace("`r`n", '¶'))]" } else { '섬 없음' }
                if (-not $ed.Island -or $r -lt 8) {
                    $l = $rnd.Next($ed.Lines.Count); $c = $rnd.Next($ed.Lines[$l].Length + 1)
                    $what = "열기 $l`:$c"; Open-EdAt $ed $l $c
                } elseif ($r -lt 40) {
                    $k = $keys[$rnd.Next($keys.Count)]; $what = "키 $k"; Send-EdKey $ed $k
                } elseif ($r -lt 62) {
                    $s = $snips[$rnd.Next($snips.Count)]; $what = "치기 [$s]"; Send-EdText $ed $s
                    $lastTyped = $true
                } elseif ($r -lt 74) {
                    $c = $cmds[$rnd.Next($cmds.Count)]
                    $b = $ed.IslandBox
                    if ($c -eq 'Ctrl+B' -and $b.Text.Length) { $p = $rnd.Next($b.Text.Length); $b.Select($p, [Math]::Min(3, $b.Text.Length - $p)) }
                    $what = "명령 $c"; Invoke-EdCommand $ed $c
                } elseif ($r -lt 82) {
                    $what = '실행 취소'; Invoke-EdCommand $ed 'Ctrl+Z'
                } elseif ($r -lt 87) {
                    $what = '다시 실행'; Invoke-EdCommand $ed 'Ctrl+Y'
                } elseif ($r -lt 92) {
                    $what = '닫기'; Close-Ed $ed
                } elseif ($r -lt 95) {
                    $what = '모드 왕복'
                    $t0 = Get-EdText $ed
                    $null = Set-WtMemoEditorMode $ed 'source'; $null = Set-WtMemoEditorMode $ed 'live'
                    [void](Complete-EdRender $ed)
                    if ((Get-EdText $ed) -cne $t0) { $okAll = $false; Write-Host '  모드 왕복에서 글이 바뀜' }
                } else {
                    $b = $ed.IslandBox
                    $p = $rnd.Next($b.Text.Length + 1)
                    $what = "커서 $p"; $b.Select($p, 0)
                }
                $log.Add($what)
                if (-not (Test-EdContract $ed "무작위 $seed/$n ($what)")) {
                    $okAll = $false
                    Write-Host "  지나온 단계: $(($log | Select-Object -Last 8) -join ' → ')"
                    Write-Host "  앞 상태: $prevIsl"
                    Write-Host "  앞 글: $($prevText.Replace("`n", '¶'))"
                    Write-Host "  뒤 글: $((Get-EdText $ed).Replace("`n", '¶'))"
                }
            }
            Assert-Ed "편집기 무작위 편집 (시드 $seed, ${steps}단계): 문서 약속이 깨지지 않는다" $okAll
            Close-Ed $ed
            # 마지막 단계가 실행 취소였으면 다시 실행할 것이 남아 있다. 끝까지 다시 실행한 글을 마지막 글로 본다
            while ($ed.Redo.Count) { Invoke-EdCommand $ed 'Ctrl+Y' }
            $final = Get-EdText $ed
            $guard = 0
            while ($ed.Undo.Count -and $guard -lt 400) { Invoke-EdCommand $ed 'Ctrl+Z'; $guard++ }
            Assert-Ed "편집기 무작위 편집 (시드 $seed): 실행 취소를 끝까지 하면 처음 글" ((Get-EdText $ed) -ceq $randText) "($guard 번)"
            [void](Test-EdContract $ed '무작위 실행 취소 끝')
            $guard = 0
            while ($ed.Redo.Count -and $guard -lt 400) { Invoke-EdCommand $ed 'Ctrl+Y'; $guard++ }
            $got = Get-EdText $ed
            Assert-Ed "편집기 무작위 편집 (시드 $seed): 다시 실행을 끝까지 하면 마지막 글" ($got -ceq $final) "($guard 번) 기대 [$($final.Replace("`n", '¶'))] 결과 [$($got.Replace("`n", '¶'))]"
            [void](Test-EdContract $ed '무작위 다시 실행 끝')
        }
    }

    Assert-Ed '편집기: 오류 창(Show-WtError · Show-WtMessage)이 뜨지 않았다' ($script:edErrors.Count -eq 0)
} finally {
    $testSource.Dispose()
    $dispatcher.remove_UnhandledException($onUnhandled)
    & (Get-Module Ui) { param($o) Set-Item function:script:Show-WtError $o.Error; Set-Item function:script:Show-WtMessage $o.Message } $origUi
    & (Get-Module Markdown) { Remove-Item function:script:Show-WtError, function:script:Show-WtMessage -ErrorAction SilentlyContinue }
    Remove-WtTestData $test
}

$skipped = if ($script:edSkip.Count) { " · 건너뜀 $($script:edSkip.Count)건 (알려진 버그: $($script:edSkip -join ', '))" } else { '' }
Write-Host "메모 편집기: 통과 $script:edPass · 실패 $($script:edFail.Count) · 문서 약속 검사 $script:edContract 번$skipped"
if ($script:edFail.Count) { throw "FAIL 메모 편집기 $($script:edFail.Count)건: $($script:edFail -join ' || ')" }
