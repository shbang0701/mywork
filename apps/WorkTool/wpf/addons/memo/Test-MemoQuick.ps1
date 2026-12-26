<#
.SYNOPSIS
    메모 탭의 빠른 메모 창(코어 빠른 적기 등록 -QuickCapture)을 임시 데이터로 검사한다.

.DESCRIPTION
    창을 띄우지 않는다. 창 보이기 · 닫기 · 작업 영역 · 메모 탭 열기만 가짜로 바꿔 끼우고, 창 안 내용은 숨김 호스트(WindowStyle 0인 HwndSource)에
    옮겨 실제 배치 좌표 · 키 경로를 본다. 보조 키(Ctrl · Shift)는 Get-WtMemoModifiers를 바꿔 흉내 낸다.
    탭 글자 · 새 메모(제목 규칙 · 폴더) · 이어 고치기 · 비우면 지우기 · 저장 실패 때 창 남기기 · 열어 둔 탭 기억 · 탭 닫기(메모는 남음) ·
    다시 부르면 새 탭 · 탭 옮기기 · 찾아 열기 · 글자 크기 · 삭제와 실행 취소 · 창 크기 기억 · 메모 화면 목록 · 끝낼 때 저장을 본다.
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/memo/Test-MemoQuick.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 빠른 메모 (Windows STA에서만)'; return }
Import-Module (Join-Path $PSScriptRoot 'MemoEditor.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'Memo.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'MemoData.psm1') -Force -DisableNameChecking
$memoModule = Get-Module Memo
$test = New-WtTestData 'memo-quick'
$global:wtQuickProbe = @{ Shown = 0; Closed = 0; Opened = [System.Collections.Generic.List[string]]::new() }
& $memoModule {
    $script:testMods = [System.Windows.Input.ModifierKeys]::None
    function script:Get-WtMemoModifiers { $script:testMods }
    $script:captureShow = { param($Window) $global:wtQuickProbe.Shown++ }
    $script:captureClose = { param($Window) $global:wtQuickProbe.Closed++ }
    $script:captureArea = { [System.Windows.Rect]::new(0, 0, 1920, 1040) }
    $script:captureOpenPage = { param($Id) $global:wtQuickProbe.Opened.Add($Id) }
}
$hostSource = $null; $viewSource = $null
$cap = $null

function Get-TestQuick { & $memoModule { $script:capture } }
function Save-TestQuick { & $memoModule { Save-WtMemoCapture } }
function Get-TestLive { @(Get-WtMemoItems) }
function Get-TestRaw([string]$Id) { @((Open-WtMemoStore).Items | Where-Object { [string]$_.id -ceq $Id })[0] }
function Get-TestSetting { Get-WtSetting 'memo.quick' }
function Get-TestTabIds { @((Get-TestQuick).Tabs | ForEach-Object { [string]$_.Id }) }
function Get-TestLabels { @((Get-TestQuick).Tabs | ForEach-Object { if ($_.Text) { $_.Text.Text } else { "($($_.Label))" } }) }
# 뒤로 미룬 일(열어 둔 탭 불러오기)까지 마친다
function Wait-TestIdle { [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle) }
# 부른다(바로 가기 키 신호와 같은 길). 창 안 내용은 숨김 호스트로 옮겨 배치한다(창은 보이지 않는다)
function Open-TestQuick([switch]$NoHost) {
    [void](& $script:cap.QuickCapture.Open)
    Wait-TestIdle
    $q = Get-TestQuick
    if (-not $NoHost -and $q -and $q.Window.Content) { Set-TestHosted $q }
    $q
}
function Set-TestHosted($Q) {
    $Q.Window.Content = $null
    $script:hostRoot.Child = $Q.Frame
    Update-TestLayout
}
function Update-TestLayout {
    $script:hostRoot.Measure([System.Windows.Size]::new(560, 320)); $script:hostRoot.Arrange([System.Windows.Rect]::new(0, 0, 560, 320)); $script:hostRoot.UpdateLayout()
    Wait-TestIdle
    $script:hostRoot.UpdateLayout()
}
function Send-TestKey($Target, [string]$Key, [string]$Mods = 'None') {
    & $memoModule { param($m) $script:testMods = [System.Enum]::Parse([System.Windows.Input.ModifierKeys], $m) } $Mods
    $a = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $script:hostSource, 0, [System.Windows.Input.Key]$Key)
    $a.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $Target.RaiseEvent($a)
    & $memoModule { $script:testMods = [System.Windows.Input.ModifierKeys]::None }
    $a.Handled
}
function Send-TestClick($Button) { $Button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent)) }
function Get-TestRect($Element) { $Element.TransformToAncestor($script:hostRoot).TransformBounds([System.Windows.Rect]::new(0, 0, $Element.ActualWidth, $Element.ActualHeight)) }
function Get-TestMenu($Tab) {
    & $memoModule { param($t) Set-WtMemoCaptureTabMenu $t.Button.ContextMenu $t } $Tab
    @($Tab.Button.ContextMenu.Items)
}

try {
    $script:hostRoot = [System.Windows.Controls.Border]::new()
    $script:hostRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $script:hostRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $parameters = [System.Windows.Interop.HwndSourceParameters]::new('Memo quick test'); $parameters.WindowStyle = 0; $parameters.Width = 560; $parameters.Height = 320
    $script:hostSource = [System.Windows.Interop.HwndSource]::new($parameters); $script:hostSource.RootVisual = $script:hostRoot

    # ---- 화면 없이: 탭 글자 · 빠른 메모 가르기 · 찾기 ----
    $labels = & $memoModule {
        @(
            (Get-WtMemoCaptureLabel "SRV_01 재부팅 요청`r`n둘째 줄"), (Get-WtMemoCaptureLabel "# 점검 순서`n- 하나"), (Get-WtMemoCaptureLabel "- [ ] 할 일 하나"),
            (Get-WtMemoCaptureLabel "`r`n   `r`n> 인용한 글"), (Get-WtMemoCaptureLabel "2. 번호`t목록"), (Get-WtMemoCaptureLabel "- - 겹친 표지"), (Get-WtMemoCaptureLabel "---`n``````powershell`n본문 줄"),
            (Get-WtMemoCaptureLabel "#태그 로 시작"), (Get-WtMemoCaptureLabel "  `r`n`t"), (Get-WtMemoCaptureLabel ('가' * 300)).Length)
    }
    Assert-WtTest '빠른 메모 탭 글자: 글이 있는 첫 줄 · 줄 앞 표지(# - [ ] > 1.)는 떼고 · 탭 문자는 공백 · 기호뿐인 줄은 건너뛰고 · _ 는 그대로 · 200자까지' (
        ($labels -join '|') -ceq 'SRV_01 재부팅 요청|점검 순서|할 일 하나|인용한 글|번호 목록|겹친 표지|본문 줄|#태그 로 시작||200') ($labels -join '|')
    $kinds = & $memoModule {
        @(
            (Test-WtMemoCaptureItem ([pscustomobject]@{ title = '20261125-091230-빠른메모'; body = 'a' })), (Test-WtMemoCaptureItem ([pscustomobject]@{ title = '회의'; folder = 'quick' })),
            (Test-WtMemoCaptureItem ([pscustomobject]@{ title = '회의'; folder = 'work' })), (Test-WtMemoCaptureItem ([pscustomobject]@{ title = '20261125-091230-빠른메모 정리' })))
    }
    Assert-WtTest '빠른 메모 가르기: 폴더가 「빠른 메모」이거나 제목이 옛 무늬(숫자8-숫자6-빠른메모)인 메모만' (($kinds -join ',') -ceq 'True,True,False,False') ($kinds -join ',')
    $found = & $memoModule {
        $items = @([pscustomobject]@{ id = 'a'; title = '회의'; folder = 'quick'; body = 'SRV-01 디스크 교체' }, [pscustomobject]@{ id = 'b'; title = '보통 메모'; body = 'SRV-01 메모' },
            [pscustomobject]@{ id = 'c'; title = '20261201-101010-빠른메모'; body = "srv-02 메모리`n디스크 아님" })
        @((@(Find-WtMemoCaptureItems $items '').id -join ''), (@(Find-WtMemoCaptureItems $items 'srv 디스크').id -join ''), (@(Find-WtMemoCaptureItems $items '메모리').id -join ''), (@(Find-WtMemoCaptureItems $items '없는말').id -join ''))
    }
    Assert-WtTest '빠른 메모 찾기: 빠른 메모만 · 띄어 쓴 낱말이 본문에 모두 든 것(대소문자 무시) · 빈 찾기는 전부' (($found -join ',') -ceq 'ac,ac,c,') ($found -join ',')

    # ---- 등록 · 띄우기 ----
    $script:cap = Get-WtQuickCapture
    Assert-WtTest '빠른 메모 등록: 메모 탭이 코어 빠른 적기 자리에 이름 · 권하는 키 · 여는 함수를 등록한다' (
        $cap.Id -ceq 'memo' -and $cap.QuickCapture.Name -ceq '빠른 메모' -and $cap.QuickCapture.Key -ceq 'Ctrl + Alt + M' -and $cap.QuickCapture.Open -is [scriptblock])
    $before = (Get-TestLive).Count
    $q = Open-TestQuick -NoHost
    $w = $q.Window
    $focused = [System.Windows.Input.FocusManager]::GetFocusedElement($w)
    $box = $q.Current.Box
    Assert-WtTest '빠른 메모 창: 560 × 320 · 맨 위 · 작업 표시줄 단추 · 작업 영역 가로 가운데 위 96 · 빈 탭 하나의 글 칸에 포커스 · 아직 메모 없음' (
        $q -and $global:wtQuickProbe.Shown -eq 1 -and $w.Width -eq 560 -and $w.Height -eq 320 -and $w.MinWidth -eq 360 -and $w.MinHeight -eq 200 -and $w.Topmost -and $w.ShowInTaskbar -and $w.ShowActivated -and
        $null -eq $w.Owner -and $w.Left -eq 680 -and $w.Top -eq 96 -and $w.Title -ceq 'WorkTool · 빠른 메모' -and $q.Tabs.Count -eq 1 -and -not $q.Current.Id -and [object]::ReferenceEquals($focused, $box) -and
        $box.AcceptsReturn -and -not $box.AcceptsTab -and $box.TextWrapping -eq 'Wrap' -and $box.Visibility -eq 'Visible' -and -not $q.Status.Text -and
        -not $q.Open.IsEnabled -and [string]$q.Open.ToolTip -ceq '글을 쓰면 열 수 있습니다.' -and $q.Restored -and (Get-TestLive).Count -eq $before) "($($w.Width)x$($w.Height) @ $($w.Left),$($w.Top) · 탭 $($q.Tabs.Count) · 포커스 $($focused.GetType().Name))"
    $again = Open-TestQuick -NoHost
    Assert-WtTest '빠른 메모 창: 떠 있는데 또 부르면 새 창 없이 그 창을 앞으로 가져오고, 빈 탭이 있으면 탭을 더 만들지 않는다' (
        [object]::ReferenceEquals($again, $q) -and [object]::ReferenceEquals($again.Window, $w) -and $q.Tabs.Count -eq 1)

    # ---- 배치 · 좌표 경로 (숨김 호스트) ----
    Set-TestHosted $q
    $tab = $q.Current
    $bodyRows = @(Get-WtAddonSettingRows '본문')
    Assert-WtTest '본문 설정: 줄 간격 · 문단 간격 · 글 폭 · 하위 번호' (
        ($bodyRows.Label -join ',') -ceq '줄 간격,문단 간격,글 폭,하위 번호' -and -not @($bodyRows | Where-Object Error).Count)
    try {
        foreach ($row in $bodyRows) { $row.Control.Child.Children[$row.Control.Child.Children.Count - 1].IsChecked = $true }
        Update-TestLayout
        Assert-WtTest '본문 설정: 네 값이 따로 저장되고 빠른 메모에도 즉시 반영된다' (
            (Get-WtSetting 'ui.bodyLine') -ceq 'l' -and (Get-WtSetting 'ui.paragraphGap') -ceq 'l' -and
            (Get-WtSetting 'ui.bodyWidth') -ceq 'l' -and (Get-WtSetting 'memo.numberStyle') -ceq 'outline' -and
            $q.Boxes.LayoutTransform.ScaleX -eq 1.04 -and [Windows.Controls.TextBlock]::GetLineHeight($box) -eq 28)
    } finally {
        foreach ($key in 'ui.bodyLine','ui.bodyWidth','ui.paragraphGap') { Set-WtSetting $key 'm' }
        Set-WtSetting 'memo.numberStyle' 'plain'
    }
    $em = Get-Module MemoEditor
    & $em {
        $script:priorImage = ${function:Get-WtMemoClipboardImage}
        function script:Get-WtMemoClipboardImage {
            [Windows.Media.Imaging.BitmapSource]::Create(2, 2, 96, 96, [Windows.Media.PixelFormats]::Bgra32, $null, [byte[]]::new(16), 8)
        }
    }
    try {
        [void]$box.Focus()
        $pasted = Send-TestKey $box V Control
        Assert-WtTest '빠른 메모에 Ctrl+V로 그림을 붙여 넣으면 상대 경로가 들어간다' (
            $pasted -and $box.Text -cmatch '^!\[그림\]\(memo-images/[0-9-]+\.png\)$') $box.Text
    } finally { & $em { Set-Item function:script:Get-WtMemoClipboardImage $script:priorImage } }
    $box.Text = "SRV_01 재부팅 요청`r`n내용 한 줄"
    Update-TestLayout
    $boxRect = Get-TestRect $box; $tabRect = Get-TestRect $tab.Button; $xRect = Get-TestRect $tab.Close; $addRect = Get-TestRect $q.AddTab
    $openRect = Get-TestRect $q.Open; $statusRect = Get-TestRect $q.Status; $chromeRect = Get-TestRect $q.ChromeClose; $barRect = Get-TestRect $q.BarGrid
    Assert-WtTest '빠른 메모 배치: 제목 줄 32 · 흰 카드 좌우 · 아래 8 · 탭 줄 40 + 아래 선 1(탭 28) · 탭 옆 4에 새 탭 단추 · 상태 글과 열기 단추는 오른쪽 끝 · 아래 단추 줄 없음' (
        $boxRect.X -eq 8 -and $boxRect.Y -eq 73 -and $boxRect.Width -eq 544 -and $boxRect.Bottom -eq 312 -and $barRect.Y -eq 38 -and $tabRect.X -eq 17 -and $tabRect.Y -eq 38 -and $tabRect.Height -eq 28 -and
        [Math]::Abs($xRect.Right - $tabRect.Right) -lt 0.01 -and $xRect.Width -eq 24 -and [Math]::Abs($addRect.Left - $tabRect.Right - 4) -lt 0.01 -and $addRect.Width -eq 28 -and $openRect.Right -eq 544 -and $openRect.Width -eq 28 -and
        $statusRect.Right + 4 -eq $openRect.Left -and $statusRect.Width -ge 56 -and $chromeRect.Right -eq 560 -and $chromeRect.Top -eq 0 -and $chromeRect.Height -eq 32) "(글 칸 $boxRect · 탭 $tabRect · X $xRect · 새 탭 $addRect · 상태 $statusRect · 열기 $openRect · 제목 줄 닫기 $chromeRect · 탭 줄 $barRect)"
    $routes = foreach ($pair in @(@('글 칸', $box), @('탭', $tab.Button), @('탭 X', $tab.Close), @('새 탭', $q.AddTab), @('메모 탭에서 열기', $q.Open), @('제목 줄 닫기', $q.ChromeClose))) {
        $r = Test-WtTestInputPath -View $script:hostRoot -Element $pair[1] -Target $pair[1]
        [pscustomobject]@{ Name = $pair[0]; Ok = $r.Ok; Path = $r.Path }
    }
    Assert-WtTest '빠른 메모 좌표 경로: 글 칸 · 탭 · 탭 X · 새 탭 · 메모 탭에서 열기 · 제목 줄 닫기가 실제 배치 좌표에서 닿는다' (-not @($routes | Where-Object { -not $_.Ok }).Count) (($routes | ForEach-Object { "$($_.Name)=$($_.Ok) $($_.Path)" }) -join ' / ')

    # ---- 쓰기: 탭 글자 · 쉬면 저장 · 제목은 쓰기 시작한 시각 · 폴더 「빠른 메모」 · 홈 바로 가기 ----
    Assert-WtTest '빠른 메모 쓰기: 치면 탭 글자가 첫 줄(_ 는 그대로) · 「저장 중…」 · 1초 쉬면 저장하는 타이머 · 열기 단추 켜짐' (
        $tab.Text.Text -ceq 'SRV_01 재부팅 요청' -and [string]$tab.Button.ToolTip -ceq 'SRV_01 재부팅 요청' -and $q.Status.Text -ceq '저장 중…' -and $q.Timer.IsEnabled -and $q.Timer.Interval.TotalSeconds -eq 1 -and
        $q.Open.IsEnabled -and [string]$q.Open.ToolTip -ceq '메모 탭에서 열기') "($($tab.Text.Text) · $($q.Status.Text))"
    $saved = Save-TestQuick
    Wait-WtTestWrites
    & $memoModule { Update-WtMemoCaptureStatus }
    $live = Get-TestLive
    $made = @($live | Where-Object { [string]$_.id -ceq $tab.Id })
    $raw = Get-TestRaw $tab.Id
    $folders = @(Get-WtMemoFolders)
    $shortcut = @(Get-WtShortcuts | Where-Object { $_.Page -ceq 'memo' -and $_.Key -ceq $tab.Id })
    $timeTitle = $tab.Started.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture) + '-빠른메모'
    Assert-WtTest "빠른 메모 저장: 새 메모 하나(제목 「$timeTitle」, 적은 글은 첫 줄까지 본문) · 폴더 「빠른 메모」(없으면 맨 뒤에 만듦) · 「저장됨」 · 홈 바로 가기 · 열어 둔 탭 기억" (
        $saved -and $live.Count -eq $before + 1 -and $made.Count -eq 1 -and $made[0].title -ceq $timeTitle -and $timeTitle -match '^\d{8}-\d{6}-빠른메모$' -and $made[0].body -ceq "SRV_01 재부팅 요청`r`n내용 한 줄" -and
        [string]$raw.folder -ceq 'quick' -and $folders.Count -eq 5 -and [string]$folders[-1].id -ceq 'quick' -and [string]$folders[-1].name -ceq '빠른 메모' -and [string]$folders[0].id -ceq 'work' -and
        $q.Status.Text -ceq '저장됨' -and -not $q.Timer.IsEnabled -and $shortcut.Count -eq 1 -and $shortcut[0].Title -ceq $timeTitle -and
        (@((Get-TestSetting).tabs) -join ',') -ceq $tab.Id) "($($live.Count) · $($made.title) · 폴더 $($raw.folder)/$($folders.Count) · $($q.Status.Text) · 바로 가기 $($shortcut.Count) · 설정 $(@((Get-TestSetting).tabs) -join ','))"
    $firstId = $tab.Id
    $box.Text = "SRV_01 재부팅 고침`r`n둘째 줄`r`n셋째 줄"
    $handled = Send-TestKey $box 'S' 'Control'
    $live = Get-TestLive
    $made = @($live | Where-Object { [string]$_.id -ceq $firstId })
    Assert-WtTest '빠른 메모 Ctrl+S: 같은 메모의 본문만 바꾸고(제목 · 폴더는 그대로) 창은 그대로 · 탭 글자도 바뀐다' (
        $handled -and $tab.Id -ceq $firstId -and $live.Count -eq $before + 1 -and $made[0].title -ceq $timeTitle -and $made[0].body -ceq "SRV_01 재부팅 고침`r`n둘째 줄`r`n셋째 줄" -and
        [string](Get-TestRaw $firstId).folder -ceq 'quick' -and @(Get-WtMemoFolders).Count -eq 5 -and $tab.Text.Text -ceq 'SRV_01 재부팅 고침' -and
        $global:wtQuickProbe.Closed -eq 0 -and [object]::ReferenceEquals((Get-TestQuick), $q)) "(처리 $handled · $($live.Count) · $($made.title) · $($made.body -replace "`r`n", '⏎') · 닫힘 $($global:wtQuickProbe.Closed) · 상태 $($q.Status.Text))"
    $enter = Send-TestKey $box 'Return'
    $ime = Send-TestKey $box 'ImeProcessed'
    Assert-WtTest '빠른 메모 키: Enter는 글 칸이 받고(줄 바꿈), 한글 조합 중 키는 건드리지 않는다' (-not $enter -and -not $ime -and $global:wtQuickProbe.Closed -eq 0)

    # 저장하지 못하면 닫지 않고 글을 남긴다(이유는 툴팁)
    & $memoModule { $script:realSave = ${function:Save-WtMemoItems}; function script:Save-WtMemoItems { param([object[]]$Items) throw '파일이 잠겨 있습니다.' } }
    $box.Text = "SRV_01 재부팅 고침`r`n저장 실패 중에 쓴 줄"
    $escFail = Send-TestKey $box 'Escape'
    $closeFail = & $memoModule { Close-WtMemoCaptureTab $script:capture.Current }
    Assert-WtTest '빠른 메모 저장 실패: Esc · 탭 닫기를 해도 창과 탭을 닫지 않고 글을 남기며 「저장하지 못했습니다」 + 이유 툴팁' (
        $escFail -and -not $closeFail -and $global:wtQuickProbe.Closed -eq 0 -and [object]::ReferenceEquals((Get-TestQuick), $q) -and [object]::ReferenceEquals($q.Current, $tab) -and $q.Tabs.Count -eq 1 -and
        $q.Status.Text -ceq '저장하지 못했습니다' -and [string]$q.Status.ToolTip -like '*파일이 잠겨 있습니다.*' -and $tab.Box.Text -like '*저장 실패 중에 쓴 줄' -and $tab.Box.Visibility -eq 'Visible') "(Esc $escFail · 닫기 $closeFail · 탭 $($q.Tabs.Count) · $($q.Status.Text))"
    & $memoModule { Set-Item function:script:Save-WtMemoItems $script:realSave }
    $closed = Send-TestKey $tab.Box 'Return' 'Control'
    $made = @(Get-TestLive | Where-Object { [string]$_.id -ceq $firstId })
    Assert-WtTest '빠른 메모 Ctrl+Enter: 다시 저장하고 창을 닫는다' ($closed -and $global:wtQuickProbe.Closed -eq 1 -and $null -eq (Get-TestQuick) -and $made[0].body -ceq "SRV_01 재부팅 고침`r`n저장 실패 중에 쓴 줄")

    # ---- 다시 부르면: 새 창 · 빈 새 탭이 맨 왼쪽 · 열어 둔 탭은 그 오른쪽에 그대로 ----
    $q = Open-TestQuick
    Assert-WtTest '빠른 메모 다시 부르기: 빈 새 탭(맨 왼쪽)에 커서 · 앞에 쓴 메모는 옆 탭에 그대로(글 칸은 고를 때 만든다)' (
        $q -and $global:wtQuickProbe.Shown -ge 3 -and $q.Tabs.Count -eq 2 -and -not $q.Tabs[0].Id -and [object]::ReferenceEquals($q.Current, $q.Tabs[0]) -and -not $q.Current.Box.Text -and
        $q.Tabs[1].Id -ceq $firstId -and $null -eq $q.Tabs[1].Box -and ((Get-TestLabels) -join '|') -ceq '새 메모|SRV_01 재부팅 고침' -and (Get-TestLive).Count -eq $before + 1) "($((Get-TestLabels) -join '|') · 탭 $($q.Tabs.Count))"
    $q.Current.Box.Text = "`r`n- [ ] 본문만 적음"
    [void](Save-TestQuick)
    $second = $q.Current
    $made = @(Get-TestLive | Where-Object { [string]$_.id -ceq $second.Id })
    $wantTitle = $second.Started.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture) + '-빠른메모'
    Assert-WtTest "빠른 메모 제목: 새 탭은 그 탭에 쓰기 시작한 시각 「$wantTitle」, 첫 줄이 빈 글도 그대로 본문 · 탭 글자는 표지를 뗀 첫 줄" (
        $made.Count -eq 1 -and $made[0].title -ceq $wantTitle -and $made[0].body -ceq "`r`n- [ ] 본문만 적음" -and (Get-TestLive).Count -eq $before + 2 -and $second.Text.Text -ceq '본문만 적음' -and
        ((Get-TestSetting).tabs -join ',') -ceq "$($second.Id),$firstId") "($($made.title) · $($second.Text.Text) · $((Get-TestSetting).tabs -join ','))"
    $secondId = $second.Id
    $second.Box.Text = "  `r`n "
    [void](Save-TestQuick)
    Assert-WtTest '빠른 메모 비우기: 만든 메모를 비우면 지우고(빈 메모 규칙) 탭은 다시 「새 메모」 · 기억한 탭에서도 빠진다' (
        -not @(Get-TestLive | Where-Object { [string]$_.id -ceq $secondId }).Count -and (Get-TestLive).Count -eq $before + 1 -and -not $second.Id -and $second.Text.Text -ceq '새 메모' -and
        ((Get-TestSetting).tabs -join ',') -ceq $firstId) "($((Get-TestLive).Count) · $($second.Text.Text) · $((Get-TestSetting).tabs -join ','))"

    # ---- 탭: 새 탭 · 옮기기 · 닫기 ----
    $second.Box.Text = '둘째 메모: 10.0.0.10 접속 확인'
    $handledNew = Send-TestKey $second.Box 'N' 'Control'
    $third = $q.Current
    $secondId = $second.Id
    Assert-WtTest '빠른 메모 Ctrl+N: 빈 새 탭을 맨 왼쪽에 만들어 옮기고, 떠난 탭의 글은 그때 저장한다(글 칸은 탭마다 따로)' (
        $handledNew -and $q.Tabs.Count -eq 3 -and [object]::ReferenceEquals($q.Tabs[0], $third) -and -not $third.Id -and -not $third.Box.Text -and $third.Box.Visibility -eq 'Visible' -and
        $second.Box.Visibility -eq 'Collapsed' -and -not [object]::ReferenceEquals($second.Box, $third.Box) -and $secondId -and
        @(Get-TestLive | Where-Object { [string]$_.id -ceq $secondId })[0].body -ceq '둘째 메모: 10.0.0.10 접속 확인') "(탭 $($q.Tabs.Count) · $((Get-TestLabels) -join '|'))"
    $handledSame = Send-TestKey $third.Box 'N' 'Control'
    Assert-WtTest '빠른 메모 Ctrl+N: 지금 탭이 빈 탭이면 탭을 더 만들지 않는다' ($handledSame -and $q.Tabs.Count -eq 3 -and [object]::ReferenceEquals($q.Current, $third))
    # 떠난 칸에 늦게 맺힌 글(한글 조합 확정)은 그 탭의 메모로 간다: 새 탭의 글과 섞이지 않는다
    $second.Box.Text = '둘째 메모: 10.0.0.10 접속 확인함'
    $third.Box.Text = '셋째 메모'
    [void](Save-TestQuick)
    $liveNow = Get-TestLive
    Assert-WtTest '빠른 메모 글 칸: 떠난 탭의 칸에 늦게 들어온 글은 그 탭의 메모에, 지금 탭의 글은 새 메모에 저장된다(섞이지 않음)' (
        @($liveNow | Where-Object { [string]$_.id -ceq $secondId })[0].body -ceq '둘째 메모: 10.0.0.10 접속 확인함' -and $third.Id -and $third.Id -cne $secondId -and
        @($liveNow | Where-Object { [string]$_.id -ceq $third.Id })[0].body -ceq '셋째 메모' -and $liveNow.Count -eq $before + 3)
    $thirdId = $third.Id
    $next = Send-TestKey $third.Box 'Tab' 'Control'
    $atNext = $q.Tabs.IndexOf($q.Current)
    $prev2 = (Send-TestKey $q.Current.Box 'Tab' 'Control, Shift') -and (Send-TestKey $q.Current.Box 'Tab' 'Control, Shift')
    $atPrev = $q.Tabs.IndexOf($q.Current)
    $firstTab = $q.Tabs[2]
    Assert-WtTest '빠른 메모 Ctrl+Tab · Ctrl+Shift+Tab: 다음 · 이전 탭으로(끝에서 돌아온다) · 처음 고른 탭은 글 끝에 커서' (
        $next -and $atNext -eq 1 -and $prev2 -and $atPrev -eq 2 -and [object]::ReferenceEquals($q.Current, $firstTab) -and $firstTab.Id -ceq $firstId -and $firstTab.Box -and
        $firstTab.Box.Text -ceq "SRV_01 재부팅 고침`r`n저장 실패 중에 쓴 줄" -and $firstTab.Box.CaretIndex -eq $firstTab.Box.Text.Length -and $firstTab.Box.Visibility -eq 'Visible' -and $third.Box.Visibility -eq 'Collapsed') "(다음 $atNext · 이전 $atPrev)"
    $handledW = Send-TestKey $firstTab.Box 'W' 'Control'
    Assert-WtTest '빠른 메모 Ctrl+W: 탭만 닫고 메모는 남긴다 · 옆 탭으로 옮기고 기억한 탭에서 뺀다' (
        $handledW -and $q.Tabs.Count -eq 2 -and -not $q.Tabs.Contains($firstTab) -and [object]::ReferenceEquals($q.Current, $second) -and @(Get-TestLive | Where-Object { [string]$_.id -ceq $firstId }).Count -eq 1 -and
        (Get-TestLive).Count -eq $before + 3 -and ((Get-TestSetting).tabs -join ',') -ceq "$thirdId,$secondId" -and $q.Boxes.Children.Count -eq 2) "(탭 $($q.Tabs.Count) · $((Get-TestSetting).tabs -join ',') · 칸 $($q.Boxes.Children.Count))"
    Send-TestClick $third.Close
    Assert-WtTest '빠른 메모 탭 X: 지금 탭이 아닌 탭도 닫는다(메모는 남음, 지금 탭은 그대로)' (
        $q.Tabs.Count -eq 1 -and [object]::ReferenceEquals($q.Current, $second) -and @(Get-TestLive | Where-Object { [string]$_.id -ceq $thirdId }).Count -eq 1 -and ((Get-TestSetting).tabs -join ',') -ceq $secondId)
    $middle = [System.Windows.Input.MouseButtonEventArgs]::new([System.Windows.Input.Mouse]::PrimaryDevice, 0, [System.Windows.Input.MouseButton]::Middle)
    $middle.RoutedEvent = [System.Windows.UIElement]::PreviewMouseDownEvent
    $second.Button.RaiseEvent($middle)
    $lone = $q.Current
    Assert-WtTest '빠른 메모 가운데 클릭: 마지막 탭을 닫으면 빈 탭 하나가 남는다(창은 그대로, 메모는 남음)' (
        $middle.Handled -and [object]::ReferenceEquals((Get-TestQuick), $q) -and $q.Tabs.Count -eq 1 -and -not $lone.Id -and -not [object]::ReferenceEquals($lone, $second) -and
        @(Get-TestLive | Where-Object { [string]$_.id -ceq $secondId }).Count -eq 1 -and @((Get-TestSetting).tabs).Count -eq 0 -and $global:wtQuickProbe.Closed -eq 1) "(탭 $($q.Tabs.Count) · 닫힘 $($global:wtQuickProbe.Closed))"
    $handledLast = Send-TestKey $lone.Box 'W' 'Control'
    Assert-WtTest '빠른 메모 Ctrl+W: 하나 남은 빈 탭을 닫으면 창을 닫는다(메모 수는 그대로)' ($handledLast -and $null -eq (Get-TestQuick) -and $global:wtQuickProbe.Closed -eq 2 -and (Get-TestLive).Count -eq $before + 3)

    # ---- 떠 있는 창을 또 부르면: 쓰던 탭은 저장해 두고 빈 새 탭으로 (옛 글에 새 글이 섞이지 않게) ----
    $q = Open-TestQuick
    $q.Current.Box.Text = '쓰던 글'
    $writing = $q.Current
    $q2 = Open-TestQuick
    Assert-WtTest '빠른 메모 다시 부르기(창이 떠 있을 때): 쓰던 탭의 글을 저장하고 빈 새 탭에 커서를 둔다' (
        [object]::ReferenceEquals($q2, $q) -and $q.Tabs.Count -eq 2 -and -not $q.Current.Id -and -not $q.Current.Box.Text -and [object]::ReferenceEquals($q.Tabs[0], $q.Current) -and
        [object]::ReferenceEquals($q.Tabs[1], $writing) -and $writing.Id -and @(Get-TestLive | Where-Object { [string]$_.id -ceq $writing.Id })[0].body -ceq '쓰던 글' -and $writing.Box.Visibility -eq 'Collapsed') "(탭 $($q.Tabs.Count) · $((Get-TestLabels) -join '|'))"
    $writingId = $writing.Id

    # ---- 찾아 열기 (Ctrl+O): 닫은 것까지 빠른 메모 전부 · 보통 메모는 빼고 · 옛 제목 무늬는 넣는다 ----
    & $memoModule {
        $old = New-WtMemo; [void](Set-WtMemoContent $old '20261101-090000-빠른메모' "옛 빠른 메모: SRV-03 점검`r`n둘째 줄" ([datetime]'2026-11-01 09:00'))
        $plain = New-WtMemo; [void](Set-WtMemoContent $plain '보통 메모' 'SRV-03 은 여기에도 있다' ([datetime]'2026-11-02 09:00'))
        Save-WtMemoItems (@(Get-WtMemoItems) + @($old, $plain))
    }
    $handledO = Send-TestKey $q.Current.Box 'O' 'Control'
    Update-TestLayout
    $rows = @($q.Quick.List.ItemsSource)
    $hostRect = Get-TestRect $q.Quick.Host
    $rowPath = Test-WtTestInputPath -View $script:hostRoot -Element $q.Quick.Box -Target $q.Quick.Box
    Assert-WtTest '빠른 메모 Ctrl+O: 카드 위에 목록이 뜬다 · 빠른 메모 전부(닫은 것 · 옛 제목 무늬 포함, 보통 메모 제외)를 최근 고친 순으로 · 줄은 첫 줄 + 수정 시각' (
        $handledO -and $q.QuickOpen -and $q.Quick.Host.Visibility -eq 'Visible' -and $rows.Count -eq 5 -and $rows[0].Id -ceq $writingId -and $rows[0].Title -ceq '쓰던 글' -and $rows[0].Stamp -match '^\d\d:\d\d$' -and
        $rows[-1].Title -ceq '옛 빠른 메모: SRV-03 점검' -and $rows[-1].Stamp -ceq '11-01' -and -not @($rows | Where-Object { $_.Title -like '*보통*' -or $_.Title -like '*여기에도*' }).Count -and
        @($rows | Where-Object { $_.Id -ceq $firstId })[0].Title -ceq 'SRV_01 재부팅 고침' -and $q.Quick.List.SelectedIndex -eq 0 -and $hostRect.X -eq 32 -and $hostRect.Y -eq 40 -and $hostRect.Width -eq 496 -and $rowPath.Ok) "(줄 $($rows.Count): $(($rows | ForEach-Object { "$($_.Title)@$($_.Stamp)" }) -join ' / ') · 자리 $hostRect)"
    $q.Quick.Box.Text = 'srv 점검'
    $rows = @($q.Quick.List.ItemsSource)
    $down = Send-TestKey $q.Quick.Box 'Down'; $up = Send-TestKey $q.Quick.Box 'Up'
    Assert-WtTest '빠른 메모 찾기 칸: 띄어 쓴 낱말이 본문에 모두 든 빠른 메모만 남고(대소문자 무시) ↑↓ 로 고른다' (
        $rows.Count -eq 1 -and $rows[0].Title -ceq '옛 빠른 메모: SRV-03 점검' -and $down -and $up -and $q.Quick.List.SelectedIndex -eq 0) "(줄 $($rows.Count))"
    $q.Quick.Box.Text = '없는 낱말'
    $emptyShown = $q.Quick.Empty.Visibility -eq 'Visible' -and $q.Quick.Empty.Text -ceq '찾은 메모가 없습니다.' -and $q.Quick.List.Visibility -eq 'Collapsed'
    $q.Quick.Box.Text = 'srv 점검'
    $picked = Send-TestKey $q.Quick.Box 'Return'
    $oldTab = $q.Current
    Assert-WtTest '빠른 메모 찾아 열기 Enter: 고른 메모를 맨 왼쪽 탭으로 열고 목록을 닫는다 · 찾은 것이 없으면 「찾은 메모가 없습니다.」' (
        $emptyShown -and $picked -and -not $q.QuickOpen -and $q.Quick.Host.Visibility -eq 'Collapsed' -and $q.Tabs.Count -eq 3 -and [object]::ReferenceEquals($q.Tabs[0], $oldTab) -and
        $oldTab.Box.Text -ceq "옛 빠른 메모: SRV-03 점검`r`n둘째 줄" -and $oldTab.Text.Text -ceq '옛 빠른 메모: SRV-03 점검' -and $oldTab.Box.Visibility -eq 'Visible') "(탭 $($q.Tabs.Count) · $((Get-TestLabels) -join '|'))"
    $oldId = $oldTab.Id
    $oldTab.Box.Text = "옛 빠른 메모: SRV-03 점검`r`n고친 둘째 줄"
    [void](Save-TestQuick)
    $rawOld = Get-TestRaw $oldId
    Assert-WtTest '빠른 메모 옛 메모 고치기: 제목은 그대로 두고 본문만 바꾼다(폴더를 새로 달지 않는다)' (
        [string]$rawOld.title -ceq '20261101-090000-빠른메모' -and [string]$rawOld.body -ceq "옛 빠른 메모: SRV-03 점검`r`n고친 둘째 줄" -and -not [string]$rawOld.folder) "($($rawOld.title) · 폴더 '$($rawOld.folder)')"
    [void](Send-TestKey $oldTab.Box 'O' 'Control')
    $q.Quick.Box.Text = '쓰던'
    [void](Send-TestKey $q.Quick.Box 'Return')
    $esc1 = $q.QuickOpen
    [void](Send-TestKey $q.Current.Box 'O' 'Control')
    $escQuick = Send-TestKey $q.Quick.Box 'Escape'
    Assert-WtTest '빠른 메모 찾아 열기: 이미 열린 메모는 그 탭으로 옮기고(탭을 더 만들지 않음), Esc는 목록만 닫는다(창은 그대로)' (
        -not $esc1 -and $q.Tabs.Count -eq 3 -and [object]::ReferenceEquals($q.Current, $writing) -and $escQuick -and -not $q.QuickOpen -and [object]::ReferenceEquals((Get-TestQuick), $q) -and $global:wtQuickProbe.Closed -eq 2)

    # ---- 글자 크기 (Ctrl + + · - · 0) ----
    $base = [double]$writing.Box.FontSize
    $plus = Send-TestKey $writing.Box 'OemPlus' 'Control, Shift'
    $size110 = [double]$writing.Box.FontSize; $line110 = [System.Windows.Controls.TextBlock]::GetLineHeight($writing.Box); $note = $q.Status.Text
    $plus2 = Send-TestKey $writing.Box 'Add' 'Control'
    $zoomSet = [int](Get-TestSetting).zoom
    $otherSize = [double]$oldTab.Box.FontSize
    $minus = (Send-TestKey $writing.Box 'OemMinus' 'Control') -and (Send-TestKey $writing.Box 'Subtract' 'Control') -and (Send-TestKey $writing.Box 'OemMinus' 'Control')
    $size90 = [double]$writing.Box.FontSize
    foreach ($n in 1..9) { [void](Send-TestKey $writing.Box 'OemMinus' 'Control') }
    $low = [int]$q.Zoom
    $zero = Send-TestKey $writing.Box 'D0' 'Control'
    $local = $writing.Box.ReadLocalValue([System.Windows.Controls.Control]::FontSizeProperty)
    Assert-WtTest '빠른 메모 글자 크기: Ctrl + + · - 로 한 단계씩(80~200%), 모든 탭의 글 칸에 · 잠깐 「글자 110%」 · 설정에 기억 · Ctrl+0은 원래대로(모양 값)' (
        $base -eq 15 -and $plus -and $size110 -eq 16.5 -and $line110 -eq 26 -and $note -ceq '글자 110%' -and $plus2 -and $zoomSet -eq 125 -and $otherSize -eq 18.8 -and $minus -and $size90 -eq 13.5 -and
        $low -eq 80 -and $zero -and $q.Zoom -eq 100 -and [double]$writing.Box.FontSize -eq 15 -and $local -eq [System.Windows.DependencyProperty]::UnsetValue -and [int](Get-TestSetting).zoom -eq 100) "(기본 $base · 110% $size110/$line110 · '$note' · 설정 $zoomSet · 다른 탭 $otherSize · 90% $size90 · 바닥 $low)"

    # ---- 탭 우클릭: 메모 탭에서 열기 ─ 닫기 ─ 삭제(위험) · 삭제하면 실행 취소 10초 ----
    $items = Get-TestMenu $writing
    $emptyTab = @($q.Tabs | Where-Object { -not $_.Id })[0]
    $emptyItems = Get-TestMenu $emptyTab
    Assert-WtTest '빠른 메모 탭 우클릭: 메모 탭에서 열기 ─ 닫기(Ctrl+W) ─ 삭제 · 글이 없는 탭은 열기 · 삭제가 꺼지고 이유는 툴팁' (
        $items.Count -eq 5 -and $items[0].Header -ceq '메모 탭에서 열기' -and $items[1] -is [System.Windows.Controls.Separator] -and $items[2].Header -ceq '닫기' -and $items[2].InputGestureText -ceq 'Ctrl+W' -and
        $items[3] -is [System.Windows.Controls.Separator] -and $items[4].Header -ceq '삭제' -and $items[0].IsEnabled -and $items[4].IsEnabled -and $items[0].Icon -and $items[2].Icon -and $items[4].Icon -and
        -not $emptyItems[0].IsEnabled -and [string]$emptyItems[0].ToolTip -ceq '글을 쓰면 열 수 있습니다.' -and $emptyItems[2].IsEnabled -and -not $emptyItems[4].IsEnabled -and [string]$emptyItems[4].ToolTip -ceq '지울 글이 없습니다.')
    $countBefore = (Get-TestLive).Count
    $items[4].RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
    Update-TestLayout
    $undoRect = Get-TestRect $q.Undo
    $undoPath = Test-WtTestInputPath -View $script:hostRoot -Element $q.Undo -Target $q.Undo
    Assert-WtTest '빠른 메모 삭제: 메모를 지우고 탭을 닫으며 글 칸 아래에 「''첫 줄'' 삭제함 [실행 취소]」를 10초 둔다' (
        -not @(Get-TestLive | Where-Object { [string]$_.id -ceq $writingId }).Count -and (Get-TestLive).Count -eq $countBefore - 1 -and -not $q.Tabs.Contains($writing) -and $q.Tabs.Count -eq 2 -and
        $q.UndoBar.Visibility -eq 'Visible' -and $q.UndoText.Text -ceq "'쓰던 글" -and $q.UndoTimer.IsEnabled -and $q.UndoTimer.Interval.TotalSeconds -eq 10 -and $undoPath.Ok -and $undoRect.Bottom -le 312) "(탭 $($q.Tabs.Count) · '$($q.UndoText.Text)' · 실행 취소 $undoRect)"
    Send-TestClick $q.Undo
    $back = $q.Current
    Assert-WtTest '빠른 메모 실행 취소: 지운 메모와 탭을 되살리고 줄을 숨긴다' (
        @(Get-TestLive | Where-Object { [string]$_.id -ceq $writingId })[0].body -ceq '쓰던 글' -and (Get-TestLive).Count -eq $countBefore -and $q.Tabs.Count -eq 3 -and $back.Id -ceq $writingId -and
        $back.Box.Text -ceq '쓰던 글' -and $q.UndoBar.Visibility -eq 'Collapsed' -and -not $q.UndoTimer.IsEnabled -and $null -eq $q.Deleted) "(탭 $($q.Tabs.Count) · $((Get-TestLabels) -join '|'))"

    # ---- 창 크기 기억 · Esc로 닫기 · 메모 탭에서 열기 ----
    & $memoModule { $script:capture.Width = 640; $script:capture.Height = 400 }
    $esc = Send-TestKey $back.Box 'Escape'
    $set = Get-TestSetting
    Assert-WtTest '빠른 메모 Esc: 저장하고 창을 닫는다 · 열어 둔 탭(왼쪽부터) · 창 크기를 설정에 남긴다' (
        $esc -and $null -eq (Get-TestQuick) -and $global:wtQuickProbe.Closed -eq 3 -and [int]$set.width -eq 640 -and [int]$set.height -eq 400 -and ($set.tabs -join ',') -ceq "$oldId,$writingId") "($($set.width)x$($set.height) · $($set.tabs -join ','))"
    $q = Open-TestQuick -NoHost
    Assert-WtTest '빠른 메모 창 크기: 다시 띄우면 기억한 크기로, 자리는 그 크기의 가로 가운데 위 96 · 탭도 그대로' (
        $q.Window.Width -eq 640 -and $q.Window.Height -eq 400 -and $q.Window.Left -eq 640 -and $q.Window.Top -eq 96 -and $q.Tabs.Count -eq 3 -and -not $q.Tabs[0].Id -and $q.Tabs[1].Id -ceq $oldId -and $q.Tabs[2].Id -ceq $writingId) "($($q.Window.Width)x$($q.Window.Height) @ $($q.Window.Left) · 탭 $($q.Tabs.Count))"
    & $memoModule { $script:capture.Width = 560; $script:capture.Height = 320 }
    Send-TestClick $q.ChromeClose
    Assert-WtTest '빠른 메모 제목 줄 닫기: 한 자도 안 쓰고 닫으면 메모 수는 그대로' ($global:wtQuickProbe.Closed -eq 4 -and $null -eq (Get-TestQuick) -and (Get-TestLive).Count -eq $countBefore)
    $q = Open-TestQuick
    $q.Current.Box.Text = '전화: SRV-01 재부팅 요청'
    $openTab = $q.Current
    Send-TestClick $q.Open
    $made = @(Get-TestLive | Where-Object { [string]$_.id -ceq $openTab.Id })
    Assert-WtTest '빠른 메모 [메모 탭에서 열기]: 저장하고 창을 닫은 뒤 메모 탭에서 그 메모를 연다' (
        $made.Count -eq 1 -and $made[0].title -match '^\d{8}-\d{6}-빠른메모$' -and $made[0].body -ceq '전화: SRV-01 재부팅 요청' -and $global:wtQuickProbe.Closed -eq 5 -and $null -eq (Get-TestQuick) -and
        $global:wtQuickProbe.Opened.Count -eq 1 -and $global:wtQuickProbe.Opened[0] -ceq $openTab.Id)

    # ---- 메모 화면이 떠 있을 때: 목록에 바로 보이고, 메모 탭에서 고친 글을 가져오고, 끝낼 때 저장 · 닫기 ----
    $addon = Get-WtAddon -Id 'memo'
    $viewRoot = [System.Windows.Controls.Border]::new(); $viewRoot.Width = 1280; $viewRoot.Height = 720
    $viewParams = [System.Windows.Interop.HwndSourceParameters]::new('Memo quick view test'); $viewParams.WindowStyle = 0; $viewParams.Width = 1280; $viewParams.Height = 720
    $viewSource = [System.Windows.Interop.HwndSource]::new($viewParams); $viewSource.RootVisual = $viewRoot
    $view = New-WtTestView 'memo'
    $viewRoot.Child = $view
    $viewRoot.Measure([System.Windows.Size]::new(1280, 720)); $viewRoot.Arrange([System.Windows.Rect]::new(0, 0, 1280, 720))
    [void](& $addon.Refresh $view)
    $viewRoot.UpdateLayout()
    $q = Open-TestQuick
    $q.Current.Box.Text = "목록에 보일 메모`r`n본문"
    [void](Save-TestQuick)
    $listTab = $q.Current
    $rows = & $memoModule { @($script:ui.List.Items) }
    $top = & $memoModule { [string]$script:items[0].id }
    $inFolder = & $memoModule { @((Find-WtMemo -Index (Get-WtMemoIndex) -Query 'folder:"빠른 메모"').Items | ForEach-Object { [string]$_.Id }) }
    Assert-WtTest '빠른 메모 + 메모 화면: 저장하면 메모 목록 맨 위에 바로 보이고, 폴더 「빠른 메모」 조건으로 찾힌다' (
        $top -ceq $listTab.Id -and @($rows | Where-Object { $_.Id -ceq $listTab.Id }).Count -eq 1 -and $inFolder -ccontains $listTab.Id -and $inFolder -cnotcontains $oldId) "(맨 위 $top · 줄 $($rows.Count) · 폴더 조건 $($inFolder.Count))"
    # 메모 탭에서 같은 메모를 고친 뒤 창이 앞으로 오면(Activated) 고치지 않은 탭의 글을 가져온다
    & $memoModule {
        param($id)
        $next = @($script:items | ForEach-Object { if ([string]$_.id -ceq $id) { $c = Copy-WtItem $_; [void](Set-WtMemoContent $c ([string]$c.title) "메모 탭에서 고친 글`r`n본문"); $c } else { $_ } })
        Save-WtMemoItems $next
        $script:items = @(Get-WtMemoSorted $next); $script:viewStamp = Get-WtMemoViewStamp
        Sync-WtMemoCaptureTabs
    } $listTab.Id
    Wait-WtTestWrites
    Wait-TestIdle
    Assert-WtTest '빠른 메모 + 메모 화면: 메모 탭에서 고친 글을 가져온다(이 창에서 고치는 중이 아닌 탭만) · 탭 글자도 바뀐다' (
        $listTab.Box.Text -ceq "메모 탭에서 고친 글`r`n본문" -and $listTab.Text.Text -ceq '메모 탭에서 고친 글' -and -not $listTab.Dirty -and $q.Status.Text -ceq '저장됨') "($($listTab.Text.Text) · $($q.Status.Text))"
    $listTab.Box.Text = "목록에 보일 메모`r`n끝내기 직전에 쓴 줄"
    $pending = @(& $addon.SavePending)[-1]
    [void](& $addon.OnExit)
    $made = @(Get-TestLive | Where-Object { [string]$_.id -ceq $listTab.Id })
    Assert-WtTest '빠른 메모 끝내기: 저장 확인(SavePending)이 창의 글을 저장하고, 정리(OnExit)가 창을 닫는다' (
        $pending -eq $true -and $made[0].body -ceq "목록에 보일 메모`r`n끝내기 직전에 쓴 줄" -and $null -eq (Get-TestQuick) -and $global:wtQuickProbe.Closed -eq 6)

    # ---- 바로 가기 「실행: 최소화」로 켜면 Windows가 앱 프로세스의 첫 창을 최소화해 띄울 수 있다 → 빠른 메모 창은 원래 크기로 ----
    & $memoModule { $script:testShow = $script:captureShow; $script:captureShow = { param($Window) $global:wtQuickProbe.Shown++; $Window.WindowState = 'Minimized' } }
    $q = Open-TestQuick -NoHost
    $state = [string]$q.Window.WindowState
    [void](& $memoModule { Close-WtMemoCapture })
    & $memoModule { $script:captureShow = $script:testShow }
    Assert-WtTest '빠른 메모 창: 최소화로 떠도(바로 가기 「실행: 최소화」) 원래 크기로 띄운다' ($state -ceq 'Normal') $state

    # ---- 탭이 줄에 다 안 들어갈 때: 최소 폭으로 줄이고 ‹ › 로 가로 스크롤 · 새 탭 단추와 오른쪽 도구는 늘 보인다 ----
    $q = Open-TestQuick
    foreach ($n in 1..5) { $q.Current.Box.Text = "넘침 시험 메모 $n 번 긴 첫 줄"; [void](Send-TestKey $q.Current.Box 'N' 'Control') }
    Update-TestLayout
    $widths = @($q.Tabs | ForEach-Object { [Math]::Round($_.Button.ActualWidth) } | Sort-Object -Unique)
    $currentRect = Get-TestRect $q.Current.Button; $scrollRect = Get-TestRect $q.Scroll; $addRect = Get-TestRect $q.AddTab; $toolsRect = Get-TestRect $q.Tools; $rightRect = Get-TestRect $q.ScrollRight
    $leftOff = -not $q.ScrollLeft.IsEnabled -and $q.ScrollRight.IsEnabled
    & $memoModule { Select-WtMemoCaptureTab $script:capture.Tabs[$script:capture.Tabs.Count - 1] }
    Update-TestLayout
    $lastRect = Get-TestRect $q.Current.Button; $scrollRect2 = Get-TestRect $q.Scroll
    Assert-WtTest '빠른 메모 탭 넘침: 탭을 최소 폭 120으로 두고 ‹ › 단추로 가로 스크롤 · 새 탭 단추 · 상태 글 · 열기 단추는 스크롤 밖 · 고른 탭이 보이게 옮기고 끝에 닿은 쪽 단추는 꺼진다' (
        $q.Tabs.Count -ge 6 -and ($widths -join ',') -ceq '120' -and $q.ScrollLeft.Visibility -eq 'Visible' -and $q.ScrollRight.Visibility -eq 'Visible' -and $leftOff -and $q.ScrollLeft.IsEnabled -and -not $q.ScrollRight.IsEnabled -and
        $currentRect.Left -ge $scrollRect.Left - 0.5 -and $currentRect.Right -le $scrollRect.Right + 0.5 -and $rightRect.Left -ge $scrollRect.Right - 0.5 -and $addRect.Left -ge $rightRect.Right -and
        $addRect.Right -le $toolsRect.Left + 0.5 -and $toolsRect.Right -eq 544 -and $q.Scroll.HorizontalOffset -gt 0 -and
        $lastRect.Left -ge $scrollRect2.Left - 0.5 -and $lastRect.Right -le $scrollRect2.Right + 0.5) "(탭 $($q.Tabs.Count) · 폭 $($widths -join ',') · 지금 $currentRect · 스크롤 $scrollRect · › $rightRect · 새 탭 $addRect · 도구 $toolsRect · 끝 탭 $lastRect / $scrollRect2 · 위치 $($q.Scroll.HorizontalOffset))"
    [void](& $memoModule { Close-WtMemoCapture })

    # ---- 도움말 → 단축키 ----
    $keys = @($addon.Shortcuts | Where-Object { @($_).Count -gt 2 -and $_[2] -ceq '빠른 메모' } | ForEach-Object { $_[0] })
    Assert-WtTest '빠른 메모 도움말: 단축키 목록의 메모 쪽에 「빠른 메모」 주제(여는 키 · 탭 · 찾아 열기 · 글자 크기 · 닫기 · 저장 · 인쇄)' (
        ($keys -join ',') -ceq 'Ctrl + Alt + M,Ctrl + N / Ctrl + W,Ctrl + Tab / Ctrl + Shift + Tab,Ctrl + O,Ctrl + + / Ctrl + - / Ctrl + 0,Esc / Ctrl + Enter,Ctrl + S,Ctrl + P') ($keys -join ',')
} finally {
    $quick = Get-TestQuick
    if ($quick) { & $memoModule { $script:capture.Timer.Stop(); $script:capture.NoteTimer.Stop(); $script:capture.UndoTimer.Stop(); $script:capture = $null } }
    if ($viewSource) { $viewSource.RootVisual = $null; $viewSource.Dispose() }
    if ($script:hostSource) { $script:hostRoot.Child = $null; $script:hostSource.RootVisual = $null; $script:hostSource.Dispose() }
    Wait-WtTestWrites
    Remove-WtTestData $test
}
