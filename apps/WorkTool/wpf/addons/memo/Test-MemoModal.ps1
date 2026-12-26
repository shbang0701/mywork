<#
.SYNOPSIS
    메모 모달 창(다른 탭이 메모 하나를 그 자리에서 보고 고치는 창, 코어 등록 -Related의 Edit)을 임시 데이터로 검사한다.

.DESCRIPTION
    창을 띄우지 않는다. 창 보이기 · 닫기 · 저장 실패 때 묻기 · 메모 탭 열기만 가짜로 바꿔 끼우고, 창 안 내용은 숨김 호스트(WindowStyle 0인 HwndSource)에
    옮겨 실제 키 경로(창 안 전체 → 편집기)를 본다. 보조 키(Ctrl · Alt)는 Get-WtMemoModifiers를 바꿔 흉내 낸다.
    열기(있던 메모 · 새 메모 · 지운 메모) · 저절로 저장 · 보기/편집 · 닫기(저장 · 실패 때 묻기) · 메모 탭에서 열기 · 메모 링크와 뒤로 · 태그 ·
    창 크기 기억 · 메모 화면과 빠른 메모 탭 맞추기 · 끝낼 때 저장을 본다.
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/memo/Test-MemoModal.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 메모 모달 창 (Windows STA에서만)'; return }
Import-Module (Join-Path $PSScriptRoot 'MemoEditor.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'Memo.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'MemoData.psm1') -Force -DisableNameChecking
$memoModule = Get-Module Memo
$test = New-WtTestData 'memo-modal'
$global:wtModalProbe = @{ Shown = 0; Closed = 0; Asked = [System.Collections.Generic.List[string]]::new(); Answers = [System.Collections.Generic.Queue[string]]::new()
    Opened = [System.Collections.Generic.List[string]]::new(); Errors = [System.Collections.Generic.List[string]]::new(); OnShow = $null; Quick = 0 }
& $memoModule {
    $script:testMods = [System.Windows.Input.ModifierKeys]::None
    function script:Get-WtMemoModifiers { $script:testMods }
    # 오류 창 · 알림 창은 띄우지 않고 적기만 한다
    function script:Show-WtError { param($ErrorRecord, [string]$Where) $global:wtModalProbe.Errors.Add("$Where|$ErrorRecord") }
    function script:Show-WtMessage { param([string]$Text) $global:wtModalProbe.Errors.Add("message|$Text") }
    $script:memoModalShow = { param($Window) $global:wtModalProbe.Shown++; if ($global:wtModalProbe.OnShow) { & $global:wtModalProbe.OnShow } }
    $script:memoModalClose = { param($Window) $global:wtModalProbe.Closed++ }
    $script:memoModalAsk = { param($Text) $global:wtModalProbe.Asked.Add($Text); if ($global:wtModalProbe.Answers.Count) { $global:wtModalProbe.Answers.Dequeue() } else { 'cancel' } }
    $script:memoModalOpenPage = { param($OpenArgs) $global:wtModalProbe.Opened.Add("$($OpenArgs.Key)|$($OpenArgs.Search)") }
    $script:captureShow = { param($Window) $global:wtModalProbe.Quick++ }
    $script:captureClose = { param($Window) }
    $script:captureArea = { [System.Windows.Rect]::new(0, 0, 1920, 1040) }
}
& (Get-Module MemoEditor) { function script:Show-WtError { param($ErrorRecord, [string]$Where) $global:wtModalProbe.Errors.Add("editor $Where|$ErrorRecord") } }
$hostSource = $null; $viewSource = $null

function Get-TestModal { & $memoModule { $script:memoModal } }
function Get-TestLive { @(Get-WtMemoItems) }
function Get-TestMemo([string]$Id) { @(Get-TestLive | Where-Object { [string]$_.id -ceq $Id })[0] }
function Wait-TestIdle { [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle) }
function Update-TestLayout {
    $script:hostRoot.Measure([System.Windows.Size]::new(760, 600)); $script:hostRoot.Arrange([System.Windows.Rect]::new(0, 0, 760, 600)); $script:hostRoot.UpdateLayout()
    Wait-TestIdle
    $script:hostRoot.UpdateLayout()
}
# 모달을 만들고(띄우지 않음) 창 안 내용을 숨김 호스트로 옮겨 배치한다
function Open-TestModal([string]$Id, [bool]$New) {
    $m = & $memoModule { param($i, $n) Open-WtMemoModal $i $n } $Id $New
    $m.Window.Content = $null
    $script:hostRoot.Child = $m.Frame
    Update-TestLayout
    $m
}
# 창이 닫힌 뒤의 정리(Show-WtMemoModal의 끝)까지. 닫은 뒤 메모 탭에서 열 것을 돌려준다
function Complete-TestModal { $script:hostRoot.Child = $null; & $memoModule { Complete-WtMemoModal } }
function Close-TestModal { $ok = & $memoModule { Close-WtMemoModal }; if ($ok) { [void](Complete-TestModal) }; $ok }
function Send-TestKey($Target, [string]$Key, [string]$Mods = 'None', [switch]$Bubble) {
    & $memoModule { param($m) $script:testMods = [System.Enum]::Parse([System.Windows.Input.ModifierKeys], $m) } $Mods
    $a = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $script:hostSource, 0, [System.Windows.Input.Key]$Key)
    $a.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $Target.RaiseEvent($a)
    # 실제 키는 미리 보기(위 → 아래)에서 아무도 쓰지 않으면 같은 요소에서 아래 → 위로 다시 올라간다
    if ($Bubble -and -not $a.Handled) {
        $a = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $script:hostSource, 0, [System.Windows.Input.Key]$Key)
        $a.RoutedEvent = [System.Windows.Input.Keyboard]::KeyDownEvent
        $Target.RaiseEvent($a)
    }
    & $memoModule { $script:testMods = [System.Windows.Input.ModifierKeys]::None }
    $a.Handled
}
function Send-TestClick($Button) { $Button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent)) }
function Get-TestSeg($M) { (@($M.Seg.Child.Children | Where-Object IsChecked | ForEach-Object { [string]$_.Tag.Value }) -join ',') }
function Set-TestBody($M, [string]$Text) { $M.Editor.Source.Text = $Text }   # 원문 보기의 글 칸(사용자가 친 것처럼 TextChanged가 온다)

try {
    $script:hostRoot = [System.Windows.Controls.Border]::new()
    $script:hostRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $script:hostRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $parameters = [System.Windows.Interop.HwndSourceParameters]::new('Memo modal test'); $parameters.WindowStyle = 0; $parameters.Width = 760; $parameters.Height = 600
    $script:hostSource = [System.Windows.Interop.HwndSource]::new($parameters); $script:hostSource.RootVisual = $script:hostRoot

    $a = New-WtMemo; $a.title = '12-07 SRV-01 정기 점검'; $a.body = "## 점검 전`r`n- 예비 디스크 재고 확인`r`n- 콘솔 접속 확인 (10.0.0.10)`r`n`r`n[[점검 순서]] #점검"
    $b = New-WtMemo; $b.title = '점검 순서'; $b.body = "1. 전원`r`n2. 디스크"
    Save-WtMemoItems @($a, $b)
    Wait-WtTestWrites
    # 편집 보기는 원문으로 맞춘다(검사가 글 칸에 바로 쓸 수 있게). 메모 탭에서 마지막으로 쓴 보기를 따르는지도 같이 본다
    [void](Set-WtSetting 'memo.tabs' @{ mode = 'source' })

    # ---- 등록 · 코어 창 틀 ----
    $addon = Get-WtAddon -Id 'memo'
    $source = @(Get-WtRelatedSource -Page 'memo')[0]
    $found = @(Find-WtMemoRelated @($a.id, 'no-such-memo'))
    Assert-WtTest '메모 모달 등록: 메모 탭이 코어 연결 등록에 모달로 여는 함수(Edit)를 두고, Find는 고르기 창 아랫줄(수정 시각 · 글이 있는 첫 줄)을 같이 준다' (
        $source.Edit -is [scriptblock] -and $null -eq $source.PSObject.Properties['Window'] -and $found[0].Detail -clike '* · 점검 전' -and $found[0].Sub -clike '수정일 *' -and
        $found[1].Missing -and $found[1].Detail -ceq '') "$($found[0].Detail) / $($found[0].Sub)"
    $fit = Get-WtWindowFit ([System.Windows.Rect]::new(0, 0, 1280, 680)) 900 -40 760 800
    $fitIn = Get-WtWindowFit ([System.Windows.Rect]::new(0, 0, 1920, 1040)) 580 220 760 600
    Assert-WtTest '편집 모달 창 자리: 화면보다 크면 줄이고 화면 밖으로 나가면 안으로 당긴다, 안에 있으면 그대로' (
        "$($fit.Left),$($fit.Top),$($fit.Width),$($fit.Height)" -ceq '520,0,760,680' -and "$($fitIn.Left),$($fitIn.Top),$($fitIn.Width),$($fitIn.Height)" -ceq '580,220,760,600') "$($fit.Left),$($fit.Top),$($fit.Width),$($fit.Height)"

    # ---- 열기: 있던 메모 ----
    $m = Open-TestModal $a.id $false
    $firstWindow=$m.Window
    Assert-WtTest '원문 모달은 찾기 · 읽기 · 자동 완성 없이 시작한다' (
        $m.Editor.SourceBox -and !$m.Editor.ReadView -and !$m.Editor.FindBar -and !$m.Editor.Suggest)
    $shape = "$($m.Window.Title)|$($m.Window.Width)x$($m.Window.Height)|$($m.Window.MinWidth)x$($m.Window.MinHeight)|$($m.Window.ResizeMode)|$($m.Window.ShowInTaskbar)"
    $loaded = "$($m.TitleBox.Text)|$($m.Mode)|$($m.Editor.Mode)|$(Get-TestSeg $m)|$($m.TitleBox.IsReadOnly)|$($m.Status.Text)|$($m.Back.Visibility)|$($m.Dirty)"
    $bodyLoaded = (& $memoModule { Get-WtMemoEditorText $script:memoModal.Editor }) -ceq [string]$a.body
    $names = "$([System.Windows.Automation.AutomationProperties]::GetName($m.TitleBox))|$([System.Windows.Automation.AutomationProperties]::GetName($m.Open))|$($m.Open.ToolTip)|$($m.CloseButton.Content)|$($m.CloseButton.ToolTip)"
    Assert-WtTest '메모 모달 열기: 창 760 × 600(최소 480 × 360, 크기 바꾸기, 작업 표시줄 단추 없음)에 제목 · 본문을 채우고 메모 탭의 편집 보기(원문)로 연다 · 상태 「저장됨」' (
        $shape -ceq '메모|760x600|480x360|CanResize|False' -and $loaded -ceq '12-07 SRV-01 정기 점검|edit|source|edit|False|저장됨|Collapsed|False' -and $bodyLoaded -and
        $names -ceq '메모 제목|메모 탭에서 열기|메모 탭에서 열기|닫기|저장하고 닫기 (Esc)') "$shape / $loaded / $bodyLoaded / $names"
    $headRect = $m.HeadRow.TransformToAncestor($script:hostRoot).TransformBounds([System.Windows.Rect]::new(0, 0, $m.HeadRow.ActualWidth, $m.HeadRow.ActualHeight))
    $titleRect = $m.TitleBox.TransformToAncestor($script:hostRoot).TransformBounds([System.Windows.Rect]::new(0, 0, $m.TitleBox.ActualWidth, $m.TitleBox.ActualHeight))
    $closeRect = $m.CloseButton.TransformToAncestor($script:hostRoot).TransformBounds([System.Windows.Rect]::new(0, 0, $m.CloseButton.ActualWidth, $m.CloseButton.ActualHeight))
    $statusRect = $m.Status.TransformToAncestor($script:hostRoot).TransformBounds([System.Windows.Rect]::new(0, 0, $m.Status.ActualWidth, $m.Status.ActualHeight))
    Assert-WtTest '메모 모달 배치: 제목 줄 32 아래 흰 카드(좌우 8), 제목 칸은 본문 글과 같은 왼쪽 여백(44), 아래 줄 48에 상태 글(왼쪽 16) · [닫기](오른쪽 8)' (
        $headRect.Top -eq 32 -and $titleRect.Left -eq 52 -and $m.Editor.Source.Padding.Left -eq 44 -and $closeRect.Right -eq 752 -and $closeRect.Top -ge 552 -and $closeRect.Bottom -le 600 -and
        $statusRect.Left -eq 16) "(머리 $headRect · 제목 $titleRect · 닫기 $closeRect · 상태 $statusRect · 본문 여백 $($m.Editor.Source.Padding.Left))"

    [void]$m.TitleBox.Focus()
    $titleTab = Send-TestKey $m.TitleBox Tab
    Assert-WtTest '메모 모달 제목 Tab: 원문 첫 글자 앞으로 이동' ($titleTab -and $m.Editor.Source.IsKeyboardFocused -and $m.Editor.Source.CaretIndex -eq 0)

    $linkIndex=& $memoModule { Invoke-WtReadAction { Get-WtMemoRelatedIndex } }
    $oldFingerprint=$linkIndex.Columns.Fingerprint[$linkIndex.Slots[$a.id]]
    # ---- 저절로 저장: 고치면 「저장 중…」, 저장하면 메모가 바뀌고 「저장됨」 ----
    Set-TestBody $m "## 점검 전`r`n- 예비 디스크 재고 확인`r`n- 슬롯 3번 경고등 다시 보기"
    $dirty = "$($m.Dirty)|$($m.Status.Text)|$($m.Timer.IsEnabled)"
    $m.TitleBox.Text = '12-07 SRV-01 점검(바꿈)'
    $saved = & $memoModule { Save-WtMemoModal }
    Wait-WtTestWrites
    Wait-TestIdle
    $stored = Get-TestMemo $a.id
    Assert-WtTest '메모 모달 저장: 본문 · 제목을 고치면 「저장 중…」과 저장 타이머, 저장하면 그 메모의 제목 · 본문 · 태그가 바뀌고 「저장됨」' (
        $dirty -ceq 'True|저장 중…|True' -and $saved -and $stored.title -ceq '12-07 SRV-01 점검(바꿈)' -and $stored.body -ceq "## 점검 전`r`n- 예비 디스크 재고 확인`r`n- 슬롯 3번 경고등 다시 보기" -and
        -not @($stored.tags).Count -and -not $m.Dirty -and $m.Status.Text -ceq '저장됨' -and -not $m.Timer.IsEnabled -and (Get-TestLive).Count -eq 2) "$dirty / $($stored.title) / $($m.Status.Text)"
    $afterIndex=& $memoModule { Invoke-WtReadAction { Get-WtMemoRelatedIndex } }
    Assert-WtTest '메모 탭을 열기 전에도 모달 저장은 선택창의 기존 색인 한 칸을 갱신한다' (
        [object]::ReferenceEquals($linkIndex,$afterIndex) -and
        $afterIndex.Columns.Fingerprint[$afterIndex.Slots[$a.id]] -cne $oldFingerprint -and
        $afterIndex.Columns.Title[$afterIndex.Slots[$a.id]] -ceq $stored.title)
    $stampBefore = [string]$stored.updated
    $again = & $memoModule { Save-WtMemoModal }
    Assert-WtTest '메모 모달 저장: 고친 것이 없으면 다시 쓰지 않는다(수정 시각 그대로)' ($again -and [string](Get-TestMemo $a.id).updated -ceq $stampBefore)

    # ---- 보기 | 편집: 나눔 버튼 · Ctrl+E. 바꾸기 전에 저장한다 ----
    Set-TestBody $m "보기로 바꾸기 전에 쓴 글"
    $handled = Send-TestKey $m.TitleBox 'E' 'Control'
    $read = "$handled|$($m.Mode)|$($m.Editor.Mode)|$(Get-TestSeg $m)|$($m.TitleBox.IsReadOnly)|$((Get-TestMemo $a.id).body)|$($m.Dirty)"
    @($m.Seg.Child.Children)[1].IsChecked = $true
    $edit = "$($m.Mode)|$($m.Editor.Mode)|$(Get-TestSeg $m)|$($m.TitleBox.IsReadOnly)"
    Assert-WtTest '메모 모달 보기 | 편집: Ctrl+E로 읽기 보기(제목 칸 읽기 전용)로 바꾸며 먼저 저장하고, 나눔 버튼으로 편집에 돌아온다' (
        $read -ceq 'True|read|read|read|True|보기로 바꾸기 전에 쓴 글|False' -and $edit -ceq 'edit|source|edit|False') "$read / $edit"

    # ---- 키: Ctrl+S 저장, Esc는 편집기가 쓰고 남은 것만 창을 닫는다 ----
    Set-TestBody $m "Ctrl+S로 저장할 글"
    $ctrlS = Send-TestKey $m.Editor.Source 'S' 'Control'
    $afterS = [string](Get-TestMemo $a.id).body
    & $memoModule { Open-WtMemoFind $script:memoModal.Editor }
    Update-TestLayout
    $escFind = Send-TestKey $m.Editor.Source 'Escape' -Bubble
    $findClosed = "$escFind|$($m.Editor.Find.Bar.Visibility)|$($global:wtModalProbe.Closed)|$($null -ne (Get-TestModal))"
    Set-TestBody $m "Esc로 닫으며 저장할 글"
    $escClose = Send-TestKey $m.Editor.Source 'Escape' -Bubble
    $after = Complete-TestModal
    Assert-WtTest '메모 모달 키: Ctrl+S는 바로 저장 · 찾기 막대가 떠 있으면 Esc는 막대만 닫고 · 그다음 Esc는 저장하고 창을 닫는다(닫은 뒤 갈 곳 없음)' (
        $ctrlS -and $afterS -ceq 'Ctrl+S로 저장할 글' -and $findClosed -ceq 'True|Collapsed|0|True' -and $escClose -and $global:wtModalProbe.Closed -eq 1 -and
        $null -eq (Get-TestModal) -and $null -eq $after -and (Get-TestMemo $a.id).body -ceq 'Esc로 닫으며 저장할 글') "$ctrlS / $afterS / $findClosed / $escClose / $($global:wtModalProbe.Closed)"

    # ---- 열기: 방금 만든 메모는 편집, 읽기 보기를 쓰던 사람의 있던 메모는 보기로 ----
    [void](Set-WtSetting 'memo.tabs' @{ mode = 'read' })
    $m = Open-TestModal $a.id $false
    $openRead = "$($m.Mode)|$($m.Editor.Mode)|$(Get-TestSeg $m)|$($m.TitleBox.IsReadOnly)"
    [void](Close-TestModal)
    $newId = New-WtMemoRelated @{ Template = 'call'; Title = '12-07 백업 정책 회의'; Subject = '백업 정책 회의' }
    Wait-WtTestWrites   # 막 만든 메모가 파일에 쓰이는 동안은 상태가 「저장 중…」이다
    $m = Open-TestModal $newId $true
    Assert-WtTest '다른 메모를 열 때 같은 창에서 이전 메모 기록과 찾기 상태를 지운다' (
        [object]::ReferenceEquals($firstWindow,$m.Window) -and $m.Id -ceq $newId -and !$m.After -and !$m.Error -and
        !$m.History.Count -and !$m.Timer.IsEnabled -and !$m.TitleBox.CanUndo -and !$m.Editor.Find.Query.Text -and
        $m.Editor.Find.Bar.Visibility -eq 'Collapsed' -and !$m.Editor.Undo.Count -and !$m.Editor.Redo.Count)
    $openNew = "$($m.Mode)|$($m.Editor.Mode)|$($m.New)|$($m.TitleBox.Text)|$($m.Status.Text)"
    [void](Close-TestModal)
    $missing = try { [void](& $memoModule { Open-WtMemoModal 'no-such-memo' $false }); 'opened' } catch { $_.Exception.Message }
    Assert-WtTest '메모 모달 열기: 읽기 보기를 쓰던 메모 탭이면 있던 메모는 보기로, 방금 만든 메모는 편집으로 열고, 지운 메모는 열지 않고 알린다' (
        $openRead -ceq 'read|read|read|True' -and $openNew -ceq 'edit|live|True|12-07 백업 정책 회의|저장됨' -and $missing -ceq '메모를 찾을 수 없습니다. 지웠는지 확인하세요.' -and
        $null -eq (Get-TestModal)) "$openRead / $openNew / $missing"
    [void](Set-WtSetting 'memo.tabs' @{ mode = 'source' })

    # ---- 닫기: 저장하지 못하면 닫지 않고 묻는다 ----
    $closedBefore = $global:wtModalProbe.Closed
    $m = Open-TestModal $b.id $false
    Set-TestBody $m "지워진 메모에 쓴 글"
    Save-WtMemoItems @(Get-TestLive | Where-Object { [string]$_.id -cne $b.id })   # 다른 창에서 지웠다
    $global:wtModalProbe.Asked.Clear()
    $stay = & $memoModule { Close-WtMemoModal }
    $stayState = "$stay|$($global:wtModalProbe.Closed - $closedBefore)|$($m.Status.Text)|$($m.Status.ToolTip)|$($global:wtModalProbe.Asked[0])|$($null -ne (Get-TestModal))"
    $global:wtModalProbe.Answers.Enqueue('save'); $global:wtModalProbe.Answers.Enqueue('discard')
    $leave = Close-TestModal
    Assert-WtTest '메모 모달 닫기 실패: 저장하지 못하면 이유를 보이고 묻는다 — 취소면 남고(글 그대로), 저장은 다시 해 보고, 저장 안 함이면 닫는다' (
        $stayState -ceq 'False|0|저장하지 못했습니다|메모를 찾을 수 없습니다. 다른 창에서 지웠는지 확인하세요. Ctrl+S로 다시 저장합니다.|「점검 순서」 메모를 저장하지 못했습니다. 메모를 찾을 수 없습니다. 다른 창에서 지웠는지 확인하세요.|True' -and
        $leave -and $global:wtModalProbe.Asked.Count -eq 3 -and $global:wtModalProbe.Closed - $closedBefore -eq 1 -and $null -eq (Get-TestModal)) "$stayState / $leave / $($global:wtModalProbe.Asked.Count)"
    Save-WtMemoItems (@($b) + @(Get-TestLive))

    # ---- 메모 탭에서 열기 · Show-WtMemoModal의 흐름(띄우기 → 닫힘 → 메모 탭) ----
    $global:wtModalProbe.Opened.Clear(); $shownBefore = $global:wtModalProbe.Shown
    $global:wtModalProbe.OnShow = {
        # 창이 떠 있는 동안 사용자가 한 일: 글을 고치고 [메모 탭에서 열기]
        $mm = & $memoModule { $script:memoModal }
        $mm.Editor.Source.Text = "메모 탭에서 열기 전에 쓴 글"
        $mm.Open.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
    }
    & $source.Edit $a.id $false
    $global:wtModalProbe.OnShow = $null
    Assert-WtTest '메모 모달 [메모 탭에서 열기]: 저장하고 창을 닫은 뒤 메모 탭에서 그 메모를 연다(등록한 Edit는 닫힐 때까지 돌아오지 않는다)' (
        $global:wtModalProbe.Shown - $shownBefore -eq 1 -and ($global:wtModalProbe.Opened -join ',') -ceq "$($a.id)|" -and $null -eq (Get-TestModal) -and
        (Get-TestMemo $a.id).body -ceq '메모 탭에서 열기 전에 쓴 글') "$($global:wtModalProbe.Opened -join ',') / $((Get-TestMemo $a.id).body)"

    # ---- 본문 링크: [[메모]]는 이 창 안에서 바꿔 열고 「뒤로」, 없는 제목은 만들고, #태그는 닫고 메모 탭에서 찾는다 ----
    $m = Open-TestModal $a.id $false
    Set-TestBody $m "링크로 옮기기 전에 쓴 글 [[점검 순서]]"
    $went = & $memoModule { Invoke-WtMemoModalLink @{ Kind = 'wiki'; Target = '점검 순서' } }
    $atB = "$went|$($m.Id -ceq $b.id)|$($m.TitleBox.Text)|$($m.Back.Visibility)|$($m.History.Count)|$((Get-TestMemo $a.id).body)"
    $countBefore = (Get-TestLive).Count
    [void](& $memoModule { Invoke-WtMemoModalLink @{ Kind = 'wiki'; Target = '없던 메모#머리' } })
    $created = Get-TestMemo $m.Id
    $atNew = "$($created.title)|$((Get-TestLive).Count - $countBefore)|$($m.History.Count)"
    $backKey = Send-TestKey $m.Editor.Source 'Left' 'Alt'
    $atBack1 = "$backKey|$($m.Id -ceq $b.id)|$($m.History.Count)|$($m.Back.Visibility)"
    Send-TestClick $m.Back
    $atBack2 = "$($m.Id -ceq $a.id)|$($m.History.Count)|$($m.Back.Visibility)"
    $global:wtModalProbe.Opened.Clear(); $closedBefore = $global:wtModalProbe.Closed
    $tag = & $memoModule { Invoke-WtMemoModalLink @{ Kind = 'tag'; Target = '점검' } }
    $afterTag = Complete-TestModal
    $other = & $memoModule { $script:memoModal = @{ Id = 'x' }; try { Invoke-WtMemoModalLink @{ Kind = 'url'; Target = 'https://example.com' } } finally { $script:memoModal = $null } }
    Assert-WtTest '메모 모달 링크: [[메모]]는 저장하고 이 창 안에서 그 메모로(뒤로 생김), 없는 제목은 만들어 열고, Alt+← · 단추로 돌아오고, #태그는 닫은 뒤 메모 탭에서 찾고, 다른 링크는 보기가 처리하게 둔다' (
        $atB -ceq 'True|True|점검 순서|Visible|1|링크로 옮기기 전에 쓴 글 [[점검 순서]]' -and $atNew -ceq '없던 메모|1|2' -and $atBack1 -ceq 'True|True|1|Visible' -and $atBack2 -ceq 'True|0|Collapsed' -and
        $tag -and $global:wtModalProbe.Closed - $closedBefore -eq 1 -and $afterTag.Search -ceq '#점검' -and $other -eq $false) "$atB / $atNew / $atBack1 / $atBack2 / $($afterTag.Search) / $other"

    # ---- 창 크기: 바꾼 크기를 기억한다(자리는 늘 앱 창 가운데) ----
    $m = Open-TestModal $a.id $false
    $noSetting = $null -eq (Get-WtSetting 'memo.modal')
    $m.Width = 900; $m.Height = 620
    [void](Close-TestModal)
    $sized = Get-WtSetting 'memo.modal'
    $m = Open-TestModal $a.id $false
    $reopened = "$($m.Window.Width)x$($m.Window.Height)"
    [void](Close-TestModal)
    Assert-WtTest '메모 모달 창 크기: 바꾸지 않으면 설정을 쓰지 않고, 바꾼 크기는 기억해 다음에 그 크기로 연다' (
        $noSetting -and [int]$sized.width -eq 900 -and [int]$sized.height -eq 620 -and $reopened -ceq '900x620') "$noSetting / $($sized.width)x$($sized.height) / $reopened"

    # ---- 빠른 메모 창에 같은 메모가 열려 있을 때: 모달이 저장한 글을 그 탭에 가져온다(고치는 중이 아닌 탭만) ----
    $cap = Get-WtQuickCapture
    [void](& $cap.QuickCapture.Open); Wait-TestIdle
    $q = & $memoModule { $script:capture }
    & $memoModule { param($id, $body) $t = New-WtMemoCaptureTab $id $body; $script:capture.Tabs.Add($t); Update-WtMemoCaptureTabStrip } $b.id ([string](Get-TestMemo $b.id).body)
    $quickTab = @($q.Tabs | Where-Object { [string]$_.Id -ceq $b.id })[0]
    $m = Open-TestModal $b.id $false
    Set-TestBody $m "모달에서 고친 글`r`n둘째 줄"
    [void](& $memoModule { Save-WtMemoModal })
    $quickSynced = "$($quickTab.Saved -ceq "모달에서 고친 글`r`n둘째 줄")|$($quickTab.Label)|$($quickTab.Dirty)"
    [void](Close-TestModal)
    [void](& $memoModule { Close-WtMemoCapture })
    Assert-WtTest '메모 모달 + 빠른 메모 창: 같은 메모를 연 탭(고치는 중이 아님)이 모달에서 저장한 글과 탭 글자로 바뀐다' ($quickSynced -ceq 'True|모달에서 고친 글|False') $quickSynced

    # ---- 메모 화면이 떠 있을 때: 메모 탭에서 고치던 것을 먼저 저장하고, 저장한 뒤 목록 · 같은 메모를 연 칸을 새 글로 맞춘다. 끝낼 때 저장 · 닫기 ----
    $viewRoot = [System.Windows.Controls.Border]::new(); $viewRoot.Width = 1280; $viewRoot.Height = 720
    $viewParams = [System.Windows.Interop.HwndSourceParameters]::new('Memo modal view test'); $viewParams.WindowStyle = 0; $viewParams.Width = 1280; $viewParams.Height = 720
    $viewSource = [System.Windows.Interop.HwndSource]::new($viewParams); $viewSource.RootVisual = $viewRoot
    $view = New-WtTestView 'memo'
    $viewRoot.Child = $view
    $viewRoot.Measure([System.Windows.Size]::new(1280, 720)); $viewRoot.Arrange([System.Windows.Rect]::new(0, 0, 1280, 720))
    [void](& $addon.Refresh $view)
    $viewRoot.UpdateLayout()
    & $memoModule { param($id) [void](Open-WtMemo $id) } $a.id
    $pane = & $memoModule { Get-WtMemoActivePane }
    $m = Open-TestModal $a.id $false
    $m.TitleBox.Text = '12-07 SRV-01 점검(모달 제목)'
    Set-TestBody $m "메모 화면이 떠 있을 때 모달에서 쓴 글"
    [void](& $memoModule { Save-WtMemoModal })
    $paneSynced = "$($pane.TitleBox.Text)|$((& $memoModule { param($p) Get-WtMemoEditorText $p.Editor } $pane))|$($pane.Dirty)"
    $rowTitle = & $memoModule { param($id) [string]@($script:ui.List.Items | Where-Object { $_.Id -ceq $id })[0].Title } $a.id
    Assert-WtTest '메모 모달 + 메모 화면: 저장하면 같은 메모를 연 칸의 제목 · 본문과 목록 줄이 새 글로 바뀐다' (
        $paneSynced -ceq '12-07 SRV-01 점검(모달 제목)|메모 화면이 떠 있을 때 모달에서 쓴 글|False' -and $rowTitle -ceq '12-07 SRV-01 점검(모달 제목)') "$paneSynced / $rowTitle"
    Set-TestBody $m "끝내기 직전에 모달에서 쓴 줄"
    $pending = @(& $addon.SavePending)[-1]
    [void](& $addon.OnExit)
    Assert-WtTest '메모 모달 끝내기: 저장 확인(SavePending)이 모달의 글을 저장하고, 정리(OnExit)가 창을 닫는다' (
        $pending -eq $true -and (Get-TestMemo $a.id).body -ceq '끝내기 직전에 모달에서 쓴 줄' -and $m.Closing) "$pending / $((Get-TestMemo $a.id).body) / $($m.Closing)"
    [void](Complete-TestModal)

    # ---- 도움말 → 단축키 ----
    $keys = @($addon.Shortcuts | Where-Object { @($_).Count -gt 2 -and $_[2] -ceq '메모 창 (일정에서 연 메모)' } | ForEach-Object { $_[0] })
    Assert-WtTest '메모 모달 도움말: 단축키 목록의 메모 쪽에 「메모 창」 주제(보기/편집 · 닫기 · 저장 · 인쇄 · 뒤로)' (($keys -join ',') -ceq 'Ctrl + E,Esc,Ctrl + S,Ctrl + P,Alt + ←') ($keys -join ',')
    Assert-WtTest '메모 모달 검사: 오류 창을 부른 적이 없다' ($global:wtModalProbe.Errors.Count -eq 0) ($global:wtModalProbe.Errors -join ' / ')
} finally {
    & $memoModule {
        if ($script:memoModal) { $script:memoModal.Timer.Stop(); $script:memoModal = $null }
        if ($script:capture) { $script:capture.Timer.Stop(); $script:capture.NoteTimer.Stop(); $script:capture.UndoTimer.Stop(); $script:capture = $null }
    }
    if ($viewSource) { $viewSource.RootVisual = $null; $viewSource.Dispose() }
    if ($script:hostSource) { $script:hostRoot.Child = $null; $script:hostSource.RootVisual = $null; $script:hostSource.Dispose() }
    Wait-WtTestWrites
    Remove-WtTestData $test
}
