<#
.SYNOPSIS
    업무 탭의 틀을 가짜 모듈 둘로 검사한다: 고르기 · 기억 · 처음 고를 때만 만들기 · 항목 키 나누기 · 단축키 · 저장 · 끝내기 묻기 · 한 모듈 실패.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    진짜 모듈은 부르지 않는다(모듈의 검사는 그 모듈 폴더에 있다). 화면은 숨김 호스트(WindowStyle=0)에 놓고 창을 띄우지 않는다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/workflows/Test-Workflows.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
$test = New-WtTestData 'workflows-frame'
$source = $null

# 가짜 모듈 하나. 부른 일은 $log에 'id:일'로 남고, $act에서 일마다 할 짓을 바꾼다 (던지기 · 돌려줄 값)
$log = [System.Collections.Generic.List[string]]::new()
$act = @{}
function Register-WtTestPart([string]$Id, [int]$Order, [string[]]$KeyPrefix, [switch]$Bare) {
    $seen = $log; $todo = $act   # 닫힌 블록은 이 함수의 변수만 가져간다 (전체 검사가 이 파일을 안에서 부를 때도 보이게)
    $do = {
        param($What, $Default)
        $seen.Add("$($Id):$What")
        $step = $todo["$($Id):$What"]
        if ($step -is [scriptblock]) { & $step } elseif ($todo.ContainsKey("$($Id):$What")) { $step } else { $Default }
    }.GetNewClosure()
    $part = @{
        NewList = { [void](& $do 'list'); New-WtText "목록 $Id" }.GetNewClosure()
        NewView = { [void](& $do 'view'); New-WtText "화면 $Id" }.GetNewClosure()
        KeyPrefix = $KeyPrefix
    }
    if (-not $Bare) {
        $part.Refresh = { [void](& $do 'refresh') }.GetNewClosure()
        $part.OnOpen = { param($OpenArgs) [void](& $do "open $($OpenArgs.Key)") }.GetNewClosure()
        $part.ShortcutExists = { param($Key) & $do "exists $Key" $true }.GetNewClosure()
        $part.PageKey = { param($Key, $Modifiers) & $do "key $Key $Modifiers" ("$Key" -eq 'F9') }.GetNewClosure()
        $part.SavePending = { & $do 'save' $true }.GetNewClosure()
        $part.ConfirmExit = @{ Pending = { & $do 'pending' $false }.GetNewClosure(); Confirm = { & $do 'confirm' $true }.GetNewClosure() }
        $part.OnExit = { [void](& $do 'exit') }.GetNewClosure()
    }
    Register-WtPart -Parent 'workflows' -Id $Id -Title "가짜 $Id" -Icon 0xE8A5 -Order $Order @part
}
function Get-WtTestLog { $text = $log -join ','; $log.Clear(); $text }

try {
    # ---- 등록 (WPF 없이) ----
    # 하나는 틀보다 먼저, 하나는 나중에 불린다 (앱은 전체 경로 순서로 부른다)
    Register-WtTestPart 'two' 20 'two:', 'extra:'
    Import-Module (Join-Path $PSScriptRoot 'Workflows.psm1') -Force -DisableNameChecking
    Register-WtTestPart 'one' 10 'one:'
    $mod = Get-Module Workflows
    & $mod { $script:testErrors = [System.Collections.Generic.List[string]]::new(); function script:Show-WtError { param($ErrorRecord, $Where) $script:testErrors.Add("$Where · $($ErrorRecord.Exception.Message)") } }
    function Get-WtTestErrors { & $mod { $text = $script:testErrors -join ','; $script:testErrors.Clear(); $text } }
    $addon = Get-WtAddon -Id 'workflows'
    Assert-WtTest '업무 틀: 메뉴 아이콘 Work E821, 모듈은 틀보다 먼저 · 나중에 불려도 순서대로 받는다' (
        $addon.Icon -eq 0xE821 -and $addon.Title -ceq '업무' -and (@(Get-WtPart -Parent 'workflows').Id -join ',') -ceq 'one,two')
    # 틀은 모듈 이름을 모른다: 하위 폴더(모듈) 이름이 코드에 없다
    $frameText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Workflows.psm1'))
    $named = @(Get-ChildItem -LiteralPath $PSScriptRoot -Directory | Where-Object { $frameText -match "['""]$([regex]::Escape($_.Name))['""]" } | ForEach-Object Name)
    Assert-WtTest '업무 틀: 코드에 모듈 이름이 없다' (-not $named.Count) ($named -join ', ')
    Assert-WtTest '업무 틀: 항목 키는 앞 글로 모듈을 찾는다 (없는 앞 글 · 빈 키는 없는 항목)' (
        (& $addon.ShortcutExists 'two:7') -eq $true -and (& $addon.ShortcutExists 'extra:7') -eq $true -and (& $addon.ShortcutExists 'one:7') -eq $true -and
        (& $addon.ShortcutExists 'none:7') -eq $false -and (& $addon.ShortcutExists 'two') -eq $false -and (& $addon.ShortcutExists '') -eq $false -and
        (Get-WtTestLog) -ceq 'two:exists two:7,two:exists extra:7,one:exists one:7')
    $act['two:exists two:8'] = $false
    Assert-WtTest '업무 틀: 남아 있는지는 그 모듈이 정한다' ((& $addon.ShortcutExists 'two:8') -eq $false)
    $act.Clear(); $log.Clear()

    # 저장 · 끝내기는 화면을 만들지 않아도, 탭을 꺼도 모든 모듈에 묻는다. 하나가 실패해도 나머지는 부른다
    Set-WtSetting 'addons.disabled' @('workflows')
    $saved = & $addon.SavePending
    & $addon.OnExit
    Set-WtSetting 'addons.disabled' @()
    Assert-WtTest '업무 틀: 꺼진 탭이어도 모든 모듈의 저장 마무리 · 정리를 부른다' ($saved -eq $true -and (Get-WtTestLog) -ceq 'one:save,two:save,one:exit,two:exit')
    $act['one:save'] = { throw '저장 실패' }; $act['one:exit'] = { throw '정리 실패' }
    $saved = & $addon.SavePending
    & $addon.OnExit
    $errors = Get-WtTestErrors
    Assert-WtTest '업무 틀: 한 모듈의 저장 · 정리가 실패해도 다른 모듈은 부르고, 저장 실패는 $false로 알린다' (
        $saved -eq $false -and (Get-WtTestLog) -ceq 'one:save,two:save,one:exit,two:exit' -and $errors -ceq '저장 확인: 가짜 one · 저장 실패,끝내기 전 정리: 가짜 one · 정리 실패') $errors
    $act.Clear(); $act['two:save'] = $false
    Assert-WtTest '업무 틀: 모듈 하나가 저장하지 못하면 탭도 $false' ((& $addon.SavePending) -eq $false)
    $act.Clear(); $log.Clear()
    $none = & $addon.ConfirmExit.Pending
    $act['one:pending'] = { throw '묻기 실패' }; $act['two:pending'] = $true
    $some = & $addon.ConfirmExit.Pending
    $errors = Get-WtTestErrors
    Assert-WtTest '업무 틀: 물을 모듈이 하나라도 있으면 묻고, 묻기가 실패한 모듈은 끝내기를 막지 않는다' ($none -eq $false -and $some -eq $true -and $errors -ceq '끝내기 확인: 가짜 one · 묻기 실패') $errors
    $act.Clear(); $log.Clear()

    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 업무 틀 화면 (Windows STA에서만)'; return }

    # ---- 화면 ----
    function Get-WtTestFrame { & $mod { @{ Part = $script:part.Id; Ready = $script:ready; List = $script:ui.ListHost.Content; View = $script:ui.ViewHost.Content; Rows = $script:ui.Rows; RowBox = $script:ui.RowBox; Divider = $script:ui.Divider; Left = $script:ui.Left } } }
    function Invoke-WtTestRow([string]$Id) { (Get-WtTestFrame).Rows[$Id].RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
    $view = New-WtTestView 'workflows'
    $built = Get-WtTestLog
    [void](& $addon.Refresh $view)
    $f = Get-WtTestFrame
    Assert-WtTest 'WPF 업무 틀: 고른 적이 없으면 맨 위 모듈을 만들고, 갱신은 들어올 때 부르며, 다른 모듈은 만들지 않는다' (
        $built -ceq 'one:list,one:view' -and (Get-WtTestLog) -ceq 'one:refresh' -and $f.Part -ceq 'one' -and $f.List.Text -ceq '목록 one' -and $f.View.Text -ceq '화면 one' -and
        $f.Rows['one'].IsChecked -and -not $f.Rows['two'].IsChecked -and (Get-WtSetting 'workflows.part') -ceq '') $built
    $oneList = $f.List; $oneView = $f.View
    Invoke-WtTestRow 'two'
    $f = Get-WtTestFrame
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 다른 모듈을 고르면 앞 모듈이 저장하고, 그때 만들어 갱신하고, 고른 것을 기억한다' (
        $calls -ceq 'one:save,two:list,two:view,two:refresh' -and $f.List.Text -ceq '목록 two' -and $f.View.Text -ceq '화면 two' -and
        $f.Rows['two'].IsChecked -and -not $f.Rows['one'].IsChecked -and (Get-WtSetting 'workflows.part') -ceq 'two') $calls
    $act['two:save'] = $false
    Invoke-WtTestRow 'one'
    $f = Get-WtTestFrame
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 다시 고르면 만든 요소를 그대로 쓰고 갱신만 한다 (앞 모듈이 저장하지 못해도 화면은 남으므로 옮긴다)' (
        $calls -ceq 'two:save,one:refresh' -and [object]::ReferenceEquals($f.List, $oneList) -and [object]::ReferenceEquals($f.View, $oneView) -and (Get-WtSetting 'workflows.part') -ceq 'one') $calls
    $act.Clear()
    Invoke-WtTestRow 'one'
    Assert-WtTest 'WPF 업무 틀: 고른 모듈을 또 눌러도 아무것도 다시 하지 않는다' ((Get-WtTestLog) -ceq '' -and (Get-WtTestFrame).Rows['one'].IsChecked)
    Set-WtSetting 'workflows.part' 'two'
    Initialize-WtSettings
    $view = New-WtTestView 'workflows'
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 다시 켜면 마지막으로 고른 모듈로 열고, 그 모듈만 만든다' ($calls -ceq 'two:list,two:view' -and (Get-WtTestFrame).Part -ceq 'two') $calls
    Set-WtSetting 'workflows.part' 'gone'
    $view = New-WtTestView 'workflows'
    Assert-WtTest 'WPF 업무 틀: 기억한 모듈이 없어졌으면 맨 위 모듈로 연다' ((Get-WtTestFrame).Part -ceq 'one')
    Set-WtSetting 'workflows.part' ''; $log.Clear()

    # ---- 항목 열기 ----
    & $addon.OnOpen @{ Key = 'extra:3' }
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 항목을 열면 그 키를 맡은 모듈을 고르고 갱신한 뒤 넘긴다 (기억도 한다)' (
        $calls -ceq 'one:save,two:list,two:view,two:refresh,two:open extra:3' -and (Get-WtTestFrame).Part -ceq 'two' -and (Get-WtSetting 'workflows.part') -ceq 'two') $calls
    & $addon.OnOpen @{ Key = 'two:4' }
    & $addon.OnOpen @{ Key = 'none:1' }
    & $addon.OnOpen @{}
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 이미 고른 모듈이면 다시 갱신하지 않고, 맡은 모듈이 없는 키 · 빈 인자는 그대로 둔다' ($calls -ceq 'two:open two:4' -and (Get-WtTestFrame).Part -ceq 'two') $calls

    # ---- 끝내기 전 묻기: 물을 모듈을 골라 보인 다음 묻는다 ----
    $act['one:pending'] = $true; $act['two:pending'] = $true
    $ok = & $addon.ConfirmExit.Confirm
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 끝내기 전에 물을 모듈을 순서대로 골라 묻는다' (
        $ok -eq $true -and $calls -ceq 'one:pending,two:pending,two:save,one:refresh,one:confirm,one:save,two:refresh,two:confirm') $calls
    $act['one:confirm'] = $false
    $ok = & $addon.ConfirmExit.Confirm
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 한 모듈이 취소하면 뒤 모듈은 묻지 않고 끝내지 않는다' ($ok -eq $false -and $calls -notlike '*two:confirm*' -and (Get-WtTestFrame).Part -ceq 'one') $calls
    $act['one:confirm'] = { throw '묻다 실패' }
    $ok = & $addon.ConfirmExit.Confirm
    $errors = Get-WtTestErrors
    Assert-WtTest 'WPF 업무 틀: 묻다 실패한 모듈은 알리고 끝내기를 막지 않는다' ($ok -eq $true -and $errors -ceq '끝내기 확인: 가짜 one · 묻다 실패') $errors
    $act.Clear(); $log.Clear()

    # ---- 한 모듈이 실패해도 다른 모듈은 돈다 ----
    $act['two:view'] = { throw '화면 실패' }
    Set-WtSetting 'workflows.part' 'two'
    $view = New-WtTestView 'workflows'
    [void](& $addon.Refresh $view)
    $f = Get-WtTestFrame
    $texts = @(Get-WtTestTexts $f.View)
    Assert-WtTest 'WPF 업무 틀: 모듈을 만들지 못하면 이유와 [다시 시도]를 그 자리에 보이고, 모듈 줄은 그대로다' (
        -not $f.Ready -and $null -eq $f.List -and $texts -contains '가짜 two 화면을 만들지 못했습니다: 화면 실패' -and $texts -contains '다시 시도' -and $f.Rows['two'].IsChecked -and $f.Rows.Count -eq 2) ($texts -join ' / ')
    $log.Clear()
    & $addon.OnOpen @{ Key = 'two:9' }
    $key = & $mod { Invoke-WtFrameKey ([System.Windows.Input.Key]::F9) ([System.Windows.Input.ModifierKeys]::None) }
    Assert-WtTest 'WPF 업무 틀: 만들지 못한 모듈에는 항목 · 키를 넘기지 않는다' ($key -eq $false -and (Get-WtTestLog) -notmatch 'open|key')
    Invoke-WtTestRow 'one'
    $f = Get-WtTestFrame
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: 다른 모듈은 그대로 고를 수 있다' ($f.Ready -and $f.View.Text -ceq '화면 one' -and $calls -ceq 'two:save,one:list,one:view,one:refresh') $calls
    Invoke-WtTestRow 'two'
    $act.Clear(); $log.Clear()
    $retry = Get-WtVisualChild (Get-WtTestFrame).View ([System.Windows.Controls.Button])
    if (-not $retry) {
        # 배치 전이면 시각 트리가 없다 → 논리 트리로 찾는다
        $walk = [System.Collections.Generic.Queue[object]]::new(); $walk.Enqueue((Get-WtTestFrame).View)
        while ($walk.Count -and -not $retry) { $node = $walk.Dequeue(); if ($node -is [System.Windows.Controls.Button]) { $retry = $node } else { foreach ($child in [System.Windows.LogicalTreeHelper]::GetChildren($node)) { if ($child -is [System.Windows.DependencyObject]) { $walk.Enqueue($child) } } } }
    }
    $retry.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
    $f = Get-WtTestFrame
    $calls = Get-WtTestLog
    Assert-WtTest 'WPF 업무 틀: [다시 시도]가 되면 화면을 보이고 갱신한다' ($f.Ready -and $f.View.Text -ceq '화면 two' -and $calls -ceq 'two:list,two:view,two:refresh') $calls
    $act['two:refresh'] = { throw '갱신 실패' }
    [void](& $addon.Refresh $view)
    $errors = Get-WtTestErrors
    Invoke-WtTestRow 'one'
    Assert-WtTest 'WPF 업무 틀: 갱신이 실패하면 알리기만 하고, 탭과 다른 모듈은 그대로 쓴다' ($errors -ceq '업무 · 가짜 two · 갱신 실패' -and (Get-WtTestFrame).View.Text -ceq '화면 one') $errors
    $act['one:key F9 None'] = { throw '키 실패' }
    $key = & $mod { Invoke-WtFrameKey ([System.Windows.Input.Key]::F9) ([System.Windows.Input.ModifierKeys]::None) }
    $errors = Get-WtTestErrors
    Assert-WtTest 'WPF 업무 틀: 키 처리가 실패하면 알리고 처리하지 않은 것으로 둔다' ($key -eq $false -and $errors -ceq '업무 · 가짜 one · 키 실패') $errors
    $act.Clear(); $log.Clear()

    # ---- 배치 · 단축키: 숨김 호스트에 놓고 본다. 내용 크기는 창 1280×672 · 1024×640에서 메뉴 48 · 오른쪽 8 · 제목 줄 32 · 상태 줄 쪽 32를 뺀 것 ----
    Register-WtPart -Parent 'workflows' -Id 'three' -Title '보조 칸이 있는 가짜' -Order 30 -NewList { (New-WtPartListHead '가짜 목록' (New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '더하기') '6').Root } -NewView {
        $g = [System.Windows.Controls.Grid]::new()
        foreach ($w in [System.Windows.GridLength]::new(1, 'Star'), [System.Windows.GridLength]::Auto) { $c = [System.Windows.Controls.ColumnDefinition]::new(); $c.Width = $w; $g.ColumnDefinitions.Add($c) }
        $s = New-WtSidePanel -Content (New-WtText '보조') -Key 'test.frame.side' -Title '보조' -Width 288
        [System.Windows.Controls.Grid]::SetColumn($s, 1)
        [void]$g.Children.Add((New-WtCard)); [void]$g.Children.Add($s)
        $g
    }
    Set-WtSetting 'workflows.part' 'three'
    $view = New-WtTestView 'workflows'
    [void](& $addon.Refresh $view)
    $shell = Get-Module Shell
    $savedWindow = & $shell { $script:window }
    $place = {
        param([double]$WinWidth, [double]$W, [double]$H)
        & $shell { param($x, $v) $script:window = [pscustomobject]@{ ActualWidth = $x; Width = $x }; foreach ($p in @(Get-WtSidePanels $v)) { Update-WtSidePanel $p } } $WinWidth $view
        for ($pass = 0; $pass -lt 2; $pass++) {
            $view.Measure([System.Windows.Size]::new($W, $H)); $view.Arrange([System.Windows.Rect]::new(0, 0, $W, $H)); $view.UpdateLayout()
            [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
        $f = Get-WtTestFrame
        $box = { param($e) $e.TransformToAncestor($view).TransformBounds([System.Windows.Rect]::new(0, 0, $e.ActualWidth, $e.ActualHeight)) }
        @{ Left = (& $box $f.Left.FindName('Expanded')); LeftShown = "$($f.Left.FindName('Expanded').Visibility)"; Rail = "$($f.Left.FindName('Rail').Visibility)"; Rows = @(foreach ($id in 'one', 'two', 'three') { & $box $f.Rows[$id] })
            Divider = (& $box $f.Divider); List = (& $box $f.List); View = (& $box $f.View); Bar = $f.Rows['three'].Template.FindName('SelectedBar', $f.Rows['three']); Back = [string]$f.Rows['three'].Background.Color
            OtherBar = "$($f.Rows['one'].Template.FindName('SelectedBar', $f.Rows['one']).Visibility)"; Selected = [string]$view.FindResource('B.Bg.Selected').Color; Weight = $f.Rows['three'].FontWeight.ToOpenTypeWeight()
            Title = $f.Left.FindName('Title').Text; Head = @(foreach ($run in $f.List.Children[1].Inlines) { $run.Text }) -join ''; HeadButton = [string]$f.List.Children[0].ToolTip }
    }
    try {
        $params = [System.Windows.Interop.HwndSourceParameters]::new('Workflows frame test')
        $params.WindowStyle = 0; $params.Width = 1224; $params.Height = 608
        $source = [System.Windows.Interop.HwndSource]::new($params); $source.RootVisual = $view
        $wide = & $place 1280 1224 608
        $small = & $place 1024 968 576
        Assert-WtTest 'WPF 업무 틀 숨김 배치: 왼쪽 카드 240 · 모듈 줄 32씩 좌우 8 · 구분선 · 목록, 오른쪽 화면은 8 띄워 나머지' (
            $wide.Title -ceq '업무' -and $wide.Left.Width -eq 240 -and $wide.Left.Left -eq 0 -and $wide.View.Left -eq 248 -and [Math]::Abs($wide.View.Right - 1224) -le 0.5 -and $wide.View.Height -eq 608 -and
            $wide.Rows[0].Top -eq 56 -and $wide.Rows[0].Left -eq 8 -and $wide.Rows[0].Width -eq 224 -and -not @($wide.Rows | Where-Object { $_.Height -ne 32 }).Count -and $wide.Rows[1].Top -eq 88 -and
            $wide.Divider.Top -ge $wide.Rows[2].Bottom + 8 -and $wide.Divider.Height -eq 1 -and $wide.List.Top -eq $wide.Divider.Bottom + 4) "왼쪽 $($wide.Left) · 줄 $($wide.Rows -join ' / ') · 선 $($wide.Divider) · 목록 $($wide.List) · 화면 $($wide.View)"
        Assert-WtTest 'WPF 업무 틀 숨김 배치: 고른 줄은 선택 바탕 + 3×16 막대, 굵기는 그대로다' (
            $wide.Back -ceq $wide.Selected -and "$($wide.Bar.Visibility)" -eq 'Visible' -and $wide.Bar.Width -eq 3 -and $wide.Bar.Height -eq 16 -and $wide.OtherBar -eq 'Collapsed' -and $wide.Weight -eq 400) "$($wide.Back) / $($wide.Selected) / $($wide.Weight)"
        Assert-WtTest 'WPF 업무 틀 숨김 배치: 최소 창 1024×640에서도 왼쪽 카드가 접히지 않고 모듈 줄 · 목록이 보인다' (
            $small.LeftShown -eq 'Visible' -and $small.Rail -eq 'Collapsed' -and $small.Left.Width -eq 240 -and $small.Left.Height -eq 576 -and $small.Rows[2].Bottom -lt $small.List.Top -and $small.List.Height -ge 40 -and
            [Math]::Abs($small.View.Right - 968) -le 0.5) "왼쪽 $($small.Left) · 목록 $($small.List) · 화면 $($small.View)"
        Assert-WtTest 'WPF 업무 틀: 목록 머리는 이름 + 개수 + 오른쪽 단추' ($small.Head -ceq '가짜 목록  6' -and $small.HeadButton -ceq '더하기') "$($small.Head) / $($small.HeadButton)"
        # Ctrl+Shift+B가 고르는 보조 칸은 나누기 전과 같이 모듈 화면의 오른쪽 칸이다. 왼쪽 카드는 자기 단추로만 접는다
        $panels = & $shell { param($v) @(Get-WtSidePanels $v) } $view
        $cycle = @($panels | Where-Object { -not $_.Independent })
        Assert-WtTest 'WPF 업무 틀: Ctrl+Shift+B는 모듈 화면의 오른쪽 보조 칸을 접는다 (왼쪽 카드는 빼고)' ($panels.Count -eq 2 -and $cycle.Count -eq 1 -and $cycle[0].Key -ceq 'test.frame.side' -and $cycle[0].Side -eq 'Right') (@($panels.Key) -join ',')
        $leftPanel = @($panels | Where-Object Independent)[0]
        $leftPanel.Collapse.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
        $folded = & $place 1280 1224 608
        $foldedSetting = [bool](Get-WtSetting 'workflows.listCollapsed')
        $leftPanel.Open.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
        $opened = & $place 1280 1224 608
        Assert-WtTest 'WPF 업무 틀: 왼쪽 카드를 접으면 레일 28만 남고 화면이 넓어지며, 펴면 그대로 돌아온다 (설정 workflows.listCollapsed)' (
            $foldedSetting -and $folded.Rail -eq 'Visible' -and $folded.View.Left -eq 36 -and -not [bool](Get-WtSetting 'workflows.listCollapsed') -and $opened.View.Left -eq 248 -and $opened.Rail -eq 'Collapsed') "$($folded.View) → $($opened.View)"
        # 키: 화면 맨 위 요소에 온 키(셸이 다시 올린 키 포함)를 고른 모듈에만 넘긴다. 보조 키는 아무것도 안 누른 상태로 바꿔 본다(사용자 키보드와 상관없게)
        & $mod { function script:Get-WtKeyModifiers { [System.Windows.Input.ModifierKeys]::Control } }
        Invoke-WtTestRow 'two'; $log.Clear()
        $send = {
            param($Key)
            $e = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $source, 0, $Key)
            $e.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
            $view.RaiseEvent($e)
            $e.Handled
        }
        $handled = @((& $send ([System.Windows.Input.Key]::F9)), (& $send ([System.Windows.Input.Key]::N)), (& $send ([System.Windows.Input.Key]::ImeProcessed)))
        $calls = Get-WtTestLog
        Invoke-WtTestRow 'three'; $log.Clear()
        $bare = & $send ([System.Windows.Input.Key]::F9)
        Assert-WtTest 'WPF 업무 틀: 키는 고른 모듈에만 보조 키와 함께 넘기고 처리했을 때만 막는다 (한글 조합 중인 키 · 키를 안 받는 모듈은 그냥 둠)' (
            ($handled -join ',') -ceq 'True,False,False' -and $calls -ceq 'two:key F9 Control,two:key N Control' -and $bare -eq $false) "$($handled -join ',') / $calls"
    } finally {
        & $shell { param($w) $script:window = $w } $savedWindow
        if ($source) { $source.RootVisual = $null; $source.Dispose(); $source = $null }
    }

    # ---- 모듈이 하나 · 없음 ----
    & (Get-Module Addons) { for ($i = $script:parts.Count - 1; $i -ge 0; $i--) { if ($script:parts[$i].Id -cne 'two') { $script:parts.RemoveAt($i) } } }
    $act.Clear(); $log.Clear()
    $view = New-WtTestView 'workflows'
    $f = Get-WtTestFrame
    Assert-WtTest 'WPF 업무 틀: 모듈이 하나면 모듈 줄 · 구분선 없이 그 모듈을 연다' ($f.Part -ceq 'two' -and "$($f.RowBox.Visibility)/$($f.Divider.Visibility)" -ceq 'Collapsed/Collapsed' -and $f.View.Text -ceq '화면 two')
    & (Get-Module Addons) { $script:parts.Clear() }
    $view = New-WtTestView 'workflows'
    [void](& $addon.Refresh $view)
    & $addon.OnOpen @{ Key = 'two:1' }
    $f = Get-WtTestFrame
    Assert-WtTest 'WPF 업무 틀: 모듈이 하나도 없어도 탭이 열리고 한 줄로 알린다' (@(Get-WtTestTexts $f.View) -contains '업무 모듈이 없습니다.' -and (& $addon.SavePending) -eq $true -and (& $addon.ConfirmExit.Pending) -eq $false)
    # 받는 것이 NewList · NewView뿐인 모듈도 된다
    Register-WtTestPart 'bare' 10 'bare:' -Bare
    $view = New-WtTestView 'workflows'
    [void](& $addon.Refresh $view)
    & $addon.OnOpen @{ Key = 'bare:1' }
    & $addon.OnExit
    Assert-WtTest 'WPF 업무 틀: 목록 · 화면만 주는 모듈도 된다 (남아 있는지 안 주면 남아 있는 것으로 봄)' (
        (Get-WtTestFrame).View.Text -ceq '화면 bare' -and (& $addon.ShortcutExists 'bare:1') -eq $true -and (& $addon.SavePending) -eq $true -and -not (Get-WtTestErrors))
} finally {
    if ($source) { $source.RootVisual = $null; $source.Dispose() }
    Remove-WtTestData $test
}
