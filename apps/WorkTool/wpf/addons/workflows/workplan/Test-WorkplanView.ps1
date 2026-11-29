<#
.SYNOPSIS
    작업계획서 화면을 임시 데이터로 검사한다: 목록 · 칸 고치기와 저장 · 자리표 바탕 · @ 메뉴 · 작업 일자 · 단계 다루기 · 확인 · 바깥에서 바뀐 파일 · 끝내기.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    화면은 업무 탭의 틀에 얹어 숨김 호스트(WindowStyle=0인 HwndSource)에 배치하고 창 · 팝업을 띄우지 않는다(팝업은 여는 함수를 바꿔 끼운다).
    실제 한글 입력기의 조합은 흉내 내지 못한다. 조합 중에 온 키의 뒤처리만 가짜 키로 본다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/workflows/workplan/Test-WorkplanView.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../tests/TestKit.ps1')
Import-WtTestCore
# 앱과 같은 순서(전체 경로 순). 다른 모듈은 부르지 않는다
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Workflows.psm1') -Force -DisableNameChecking
foreach ($file in 'Workplan', 'WorkplanData', 'WorkplanDoc', 'WorkplanSide') { Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking }
$mod = Get-Module Workplan; $docMod = Get-Module WorkplanDoc; $sideMod = Get-Module WorkplanSide
$today = [datetime]::new(2026, 11, 29)
$at = '2026-11-28T09:00:00+09:00'
$tests = [System.Collections.Generic.List[object]]::new()
$hosts = [System.Collections.Generic.List[object]]::new()

function New-WtTestStep([string]$Id, [string]$Phase, [string]$Title, [string[]]$Lines = @(), [string]$Time = '', [string]$Who = '작업 담당') {
    [pscustomobject]@{ id = $Id; phase = $Phase; time = $Time; title = $Title; lines = @($Lines | ForEach-Object { [pscustomobject]@{ text = $_ } }); who = $Who }
}
function New-WtTestPlan([string]$Title, $Date, [object[]]$Steps = @(), [int]$Builds = 0) {
    $plan = New-WtWorkplan -Author '홍길동' -Owner '김철수' -At $at
    $plan.title = $Title; $plan.date = $Date; $plan.steps = @($Steps)
    foreach ($name in 'dept', 'number', 'reason', 'impact', 'prepare', 'criteria', 'procedure', 'notify', 'deadline') { $plan.fields.$name = '없음' }
    $plan.builds = @(for ($i = 1; $i -le $Builds; $i++) { [pscustomobject]@{ at = '2026-11-28T10:00:00+09:00'; path = "plan_v$i.docx"; n = $i } })
    $plan
}
function Get-WtTestSteps {
    New-WtTestStep 'a1b2' '사전' '설정 백업' @('여유 확인', 'df -h /tmp', 'tar czpf /tmp/cfg_{작업일8}.tar.gz /etc') '18:00 전'
    New-WtTestStep 'b2c3' '작업' '서비스 정지' @('systemctl status app', '비정상 시 {단계:a1b2} 복구 [   ]')
    New-WtTestStep 'c3d4' '작업' '패치 적용' @('dnf update -y', '{단계:b2c3} 다시 확인 {현장}')
}
function Get-WtTestPlanJson($Value) { ConvertTo-Json -InputObject $Value -Depth 20 -Compress }

try {
    # ---- 화면 없이: 작업 일자 글 · 고치는 글의 자리 · 합치기 -------------------------------------------
    $read = { param($text) $r = ConvertFrom-WtWorkplanDateInput $text $today; if ($r.Empty) { '빈' } elseif ($null -eq $r.Date) { '못 읽음' } else { ConvertTo-WtDateText $r.Date } }
    $forms = @('2026-12-04', '20261204', '12/4', '12-4', ' 2026/12/4 ', '2026.12.04', '', '   ', '12/45', '2026-13-01', '내일', '2026-12', '2/29', '1204', '2026', '124' | ForEach-Object { & $read $_ }) -join ','
    Assert-WtTest '작업 일자 글: 다섯 꼴과 앞뒤 띄어쓰기를 읽고(해가 없으면 올해), 없는 날 · 날짜 아닌 글은 못 읽는다' (
        $forms -ceq '2026-12-04,2026-12-04,2026-12-04,2026-12-04,2026-12-04,2026-12-04,빈,빈,못 읽음,못 읽음,못 읽음,못 읽음,못 읽음,2026-12-04,못 읽음,못 읽음') $forms
    $plan = New-WtTestPlan '계획' '2026-12-04' (Get-WtTestSteps)
    $edit = ConvertTo-WtWorkplanEdit -Plan $plan -Text '{작업일8} {단계:b2c3} {단계:zzzz} {현장} [   ]'
    $tokens = @(Find-WtWorkplanEditTokens $edit "$($edit.Text) {9단계} `${요일} {3}")
    Assert-WtTest '고치는 글의 자리표: 날짜 · 단계 · 없는 단계 · 현장 · 빈칸, 없는 번호는 없는 단계, 셸 중괄호는 아니다' (
        ($tokens.Kind -join ',') -ceq 'date,step,missing,site,blank,missing' -and $edit.Text.Substring($tokens[1].Start, $tokens[1].Length) -ceq '{2단계}') ($tokens.Kind -join ',')
    $numbers = Get-WtWorkplanNumbers $plan
    $line = '앞 {단계:b2c3} 뒤'
    $spots = @(0, 2, 5, 11, 13 | ForEach-Object { ConvertTo-WtWorkplanEditOffset $line $_ $numbers }) -join ','
    Assert-WtTest '저장한 글의 자리 → 고치는 글의 자리: 자리표 앞 · 안(앞) · 뒤' ($spots -ceq '0,2,2,7,9' -and (ConvertTo-WtWorkplanEditOffset $line 5 $numbers -After) -eq 7) $spots

    $base = New-WtTestPlan '원본' '2026-12-04' (Get-WtTestSteps)
    $mine = Copy-WtItem $base; $theirs = Copy-WtItem $base
    $mine.title = '내 제목'; $mine.fields.reason = '내 이유'; $mine.steps[0].lines[0].text = '내 줄'
    $theirs.fields.impact = '남의 영향'; $theirs.steps[1].title = '남의 이름'; $theirs.steps[2].who = '남'
    $merged = Merge-WtWorkplan $base $mine $theirs
    Assert-WtTest '합치기: 다른 칸은 양쪽 것을 모두 남기고 부딪침이 없다' (
        $merged.Plan.title -ceq '내 제목' -and $merged.Plan.fields.reason -ceq '내 이유' -and $merged.Plan.fields.impact -ceq '남의 영향' -and $merged.Plan.steps[0].lines[0].text -ceq '내 줄' -and
        $merged.Plan.steps[1].title -ceq '남의 이름' -and $merged.Plan.steps[2].who -ceq '남' -and $merged.Changed -and -not $merged.Conflicts.Count)
    $theirs.title = '남의 제목'; $theirs.steps[0].lines[0].text = '남의 줄'
    $merged = Merge-WtWorkplan $base $mine $theirs
    Assert-WtTest '합치기: 같은 칸을 다르게 고쳤으면 내 글을 지키고 자리를 알린다' (
        $merged.Plan.title -ceq '내 제목' -and $merged.Plan.steps[0].lines[0].text -ceq '내 줄' -and (@($merged.Conflicts | ForEach-Object { "$($_.Step)/$($_.Field)" }) -join ',') -ceq '/title,a1b2/lines')
    $mine = Copy-WtItem $base; $theirs = Copy-WtItem $base
    $mine.steps = @($mine.steps[0], $mine.steps[2]); $mine.steps[1].title = '고친 셋째'
    $theirs.steps = @($theirs.steps[0], $theirs.steps[1], (New-WtTestStep 'd4e5' '작업' '남이 넣은 단계'), $theirs.steps[2])
    $merged = Merge-WtWorkplan $base $mine $theirs
    Assert-WtTest '합치기: 내가 지운 단계는 빠지고 남이 넣은 단계는 제자리에 들어온다' ((@($merged.Plan.steps | ForEach-Object id) -join ',') -ceq 'a1b2,d4e5,c3d4' -and $merged.Plan.steps[2].title -ceq '고친 셋째') (@($merged.Plan.steps | ForEach-Object id) -join ',')
    $mine = Copy-WtItem $base; $theirs = Copy-WtItem $base
    $mine.steps[1].title = '내가 고친 단계'; $theirs.steps = @($theirs.steps[0], $theirs.steps[2])
    $merged = Merge-WtWorkplan $base $mine $theirs
    Assert-WtTest '합치기: 남이 지운 단계라도 내가 고쳤으면 남긴다' ((@($merged.Plan.steps | ForEach-Object id) -join ',') -ceq 'a1b2,b2c3,c3d4' -and $merged.Conflicts.Count -eq 1)
    $mine = Copy-WtItem $base; $theirs = Copy-WtItem $base
    $mine.steps = @($mine.steps[2], $mine.steps[0], $mine.steps[1]); $theirs.fields.kind = '긴급'; $theirs | Add-Member -NotePropertyName future -NotePropertyValue @(1)
    $merged = Merge-WtWorkplan $base $mine $theirs
    Assert-WtTest '합치기: 나만 바꾼 순서 · 남의 칸 · 모르는 칸이 함께 남고, 받은 것은 고치지 않는다' (
        (@($merged.Plan.steps | ForEach-Object id) -join ',') -ceq 'c3d4,a1b2,b2c3' -and $merged.Plan.fields.kind -ceq '긴급' -and $merged.Plan.future -is [array] -and $mine.fields.kind -ceq '' -and -not $merged.Conflicts.Count)
    $count = Get-WtWorkplanCounts $base
    $part = Get-WtWorkplanCounts $base 'c3d4'
    Assert-WtTest '자리표 수: 전체와 단계 하나' ("$($count.Dates),$($count.Refs),$($count.Sites)" -ceq '1,2,1' -and "$($part.Dates),$($part.Refs),$($part.Sites)" -ceq '0,1,1' -and (Get-WtWorkplanReferences $base 'a1b2') -eq 1)
    $all = @(Find-WtWorkplanIssues $base -Today $today)
    $scoped = @('', 'a1b2', 'b2c3', 'c3d4' | ForEach-Object { Find-WtWorkplanIssues $base -Today $today -Scope $_ })
    Assert-WtTest '확인을 나눠 돌려도 모은 결과가 같다' (($all.Count -eq $scoped.Count) -and (@($all | ForEach-Object { "$($_.Check)/$($_.Step)/$($_.Field)/$($_.Line)/$($_.Start)" } | Sort-Object) -join ';') -ceq (@($scoped | ForEach-Object { "$($_.Check)/$($_.Step)/$($_.Field)/$($_.Line)/$($_.Start)" } | Sort-Object) -join ';'))

    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 작업계획서 화면 (Windows STA에서만)'; return }

    # ---- 화면 준비 ----------------------------------------------------------------------------------
    & $mod { param($t) $script:testToday = $t; function script:Get-WtPlanToday { $script:testToday }
        $script:testErrors = [System.Collections.Generic.List[string]]::new()
        function script:Show-WtError { param($ErrorRecord, $Where) $script:testErrors.Add("$Where · $($ErrorRecord.Exception.Message)") }
        function script:Show-WtMessage { param($Text, $Title, $Icon) $script:testErrors.Add("알림 · $Text") } } $today
    # 팝업은 따로 뜨는 창이라 열지 않고 연 것만 적는다
    & $docMod { param($t) $script:testToday = $t; function script:Get-WtPlanDocToday { $script:testToday }
        $script:testPopup = @(); function script:Set-WtPlanPopup { param($Popup, $Open) $script:testPopup += $Open }
        function script:Open-WtDayPicker { param($Picker, $Selected, $Today) $Picker.Selected = $Selected; $Picker.Today = $Today; $Picker.Month = $(if ($Selected) { $Selected } else { $Today }); Update-WtDayPicker $Picker }
        $script:testMenus = 0; function script:Open-WtButtonMenu { param($Button) $script:testMenus++ } } $today
    $uiMod = Get-Module Ui
    & $uiMod { $script:realMods = (Get-Item function:Get-WtKeyModifiers).ScriptBlock; $script:testMods = [System.Windows.Input.ModifierKeys]::None; function script:Get-WtKeyModifiers { $script:testMods } }
    foreach ($m in $docMod, $sideMod, $mod) { & $m { $script:testMods = [System.Windows.Input.ModifierKeys]::None; function script:Get-WtKeyModifiers { $script:testMods } } }
    function Set-WtTestMods([string]$Mods = 'None') { $value = [Enum]::Parse([System.Windows.Input.ModifierKeys], $Mods); foreach ($m in $docMod, $sideMod, $mod) { & $m { param($v) $script:testMods = $v } $value } }

    function Sync-WtTestView([int]$Pass = 2) {
        $k = $hosts[$hosts.Count - 1]
        for ($i = 0; $i -lt $Pass; $i++) {
            $k.Root.Measure([System.Windows.Size]::new($k.W, $k.H)); $k.Root.Arrange([System.Windows.Rect]::new(0, 0, $k.W, $k.H)); $k.Root.UpdateLayout()
            [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
    }
    # 화면을 만들어 숨김 호스트에 넣고 처음 들어온 것처럼 읽는다. 타이머는 멈춰 두고 검사가 부른다
    function Open-WtTestView([double]$Width = 1224, [double]$Height = 736) {
        Close-WtTestView
        $view = New-WtTestView 'workflows'
        $params = [System.Windows.Interop.HwndSourceParameters]::new('Workplan view test'); $params.WindowStyle = 0; $params.Width = [int]$Width; $params.Height = [int]$Height
        $source = [System.Windows.Interop.HwndSource]::new($params); $source.RootVisual = $view
        $hosts.Add(@{ Root = $view; Source = $source; W = $Width; H = $Height })
        foreach ($name in 'Save', 'Check', 'Notice', 'Day') { & $mod { param($n) $script:timers[$n].Interval = [TimeSpan]::FromHours(1) } $name }
        Sync-WtTestView
        [void](& (Get-WtAddon -Id 'workflows').Refresh $view)
        & $mod { Complete-WtPlanLoad }
        Sync-WtTestView
        & $docMod { Complete-WtPlanBuild }
        Sync-WtTestView 1
        & $mod { Invoke-WtPlanCheck }
        $view
    }
    function Close-WtTestView { foreach ($k in $hosts) { if ($k.Source) { $k.Source.RootVisual = $null; $k.Source.Dispose(); $k.Source = $null } } }
    function New-WtTestStore([string]$Name, [object[]]$Plans) {
        $test = New-WtTestData $Name
        $tests.Add($test)
        $store = (Get-WtWorkplanStore).Store
        foreach ($one in $Plans) { $store = Save-WtWorkplan -Store $store -Plan $one -At $at }
        Wait-WtTestWrites
        $test
    }
    # 파일에 쓰인 것 (저장 통로가 다 쓴 뒤)
    function Get-WtTestFile { Wait-WtTestWrites; ([System.IO.File]::ReadAllText((Get-WtStorePath 'workplans')) | ConvertFrom-Json -Depth 20 -DateKind String).items }
    function Get-WtTestSaved([string]$Id) { @(Get-WtTestFile | Where-Object { $_.id -ceq $Id })[0] }
    # 다른 프로그램이 파일을 바꾼 것처럼 바로 쓴다
    function Edit-WtTestFile([scriptblock]$Change) {
        Wait-WtTestWrites
        $path = Get-WtStorePath 'workplans'
        $doc = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json -Depth 20 -DateKind String
        $doc.items = @(& $Change $doc.items)
        [System.IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject $doc -Depth 20), [System.Text.UTF8Encoding]::new($false))
    }
    function Get-WtTestPlan { & $mod { $script:plan } }
    function Get-WtTestDoc { & $docMod { $script:doc } }
    function Open-WtTestCell([string]$Key, $Where) { $ok = & $docMod { param($k, $a) Open-WtPlanCell $k -At $a } $Key $Where; Sync-WtTestView 1; $ok }
    function Get-WtTestBox { (Get-WtTestDoc).Edit.Box }
    function Close-WtTestCell([switch]$Cancel) { & $docMod { param($c) Close-WtPlanCell -Cancel:$c } ([bool]$Cancel) }
    function Set-WtTestCell([string]$Key, [string]$Text) { [void](Open-WtTestCell $Key); (Get-WtTestBox).Text = $Text; Close-WtTestCell }
    function Get-WtTestRuns([string]$Key) {
        $content = (Get-WtTestDoc).Cells[$Key].Button.Content
        $blocks = if ($content -is [System.Windows.Controls.Panel]) { $content.Children } else { $content }
        foreach ($block in $blocks) { foreach ($run in $block.Inlines) { if ($run -is [System.Windows.Documents.Run]) { [pscustomobject]@{ Text = $run.Text; Kind = [string]$run.Tag[3]; Line = $run.Tag[0]; Back = [string]$run.Background; Block = $block } } } }
    }
    function Get-WtTestCellText([string]$Key) { (@(Get-WtTestRuns $Key | Group-Object Line | ForEach-Object { @($_.Group | ForEach-Object Text) -join '' }) -join "`n") }
    function Get-WtTestNotice { & $mod { if ($script:ui.Notice.Visibility -eq 'Visible') { $script:ui.NoticeText.Text } else { '' } } }
    function Get-WtTestStatus { & $mod { $script:ui.StatusText.Text } }
    function Get-WtTestRowsText { @(& $mod { $script:rows } | ForEach-Object { if ($_.IsHead) { "[$($_.Title)]" } else { "$($_.Title)|$($_.Sub)$(if ($_.Icon) { '|!' })" } }) -join ' / ' }
    function Get-WtTestMods { & $mod { @($script:testErrors) } }
    function Send-WtTestKey([string]$Key, [string]$Mods = 'None') {
        Set-WtTestMods $Mods
        $k = $hosts[$hosts.Count - 1]
        $e = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $k.Source, 0, [System.Windows.Input.Key]$Key)
        $e.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
        [void][System.Windows.Input.InputManager]::Current.ProcessInput($e)
        Set-WtTestMods
        $e.Handled
    }
    function Invoke-WtTestClick($Element) { $Element.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
    $brush = { param($name) [string]$hosts[$hosts.Count - 1].Root.TryFindResource($name) }

    # ---- 목록 ---------------------------------------------------------------------------------------
    $main = New-WtTestPlan 'SRV-01 패치' '2026-12-04' (Get-WtTestSteps)
    $far = New-WtTestPlan '먼 작업' '2027-01-08'
    $none = New-WtTestPlan '' $null
    $late = New-WtTestPlan '지난 예정' '2026-09-04'
    $done1 = New-WtTestPlan '끝난 작업' '2026-11-20' @() 3
    $done2 = New-WtTestPlan '더 앞 작업' '2026-10-30' @() 1
    [void](New-WtTestStore 'workplan-list' @($far, $main, $none, $done2, $late, $done1))
    $readonlyId = 'f00000000001'; $brokenId = 'f00000000002'
    Edit-WtTestFile { param($items) $items; $x = Copy-WtItem $items[1]; $x.id = $readonlyId; $x.title = '새 버전 계획'; $x.steps[0].phase = '새구간'; $x; $y = Copy-WtItem $items[1]; $y.id = $brokenId; $y.title = '깨진 계획'; $y.date = '2026-99-99'; $y }
    Set-WtSetting 'workplan.last' $main.id
    $view = Open-WtTestView
    $listText = Get-WtTestRowsText
    Assert-WtTest 'WPF 작업계획서 목록: 예정(날짜 없음 → 지난 것 → 가까운 날짜 → 고칠 수 없는 것) · 지난 작업(최근부터), 둘째 줄 글과 오류 아이콘' (
        $listText -ceq '[예정] / 제목 없음|작업 일자 없음|! / 지난 예정|9월 4일 (금) · 86일 지남|! / SRV-01 패치|12월 4일 (금) · 5일 뒤 / 먼 작업|2027년 1월 8일 (금) · 40일 뒤 / 새 버전 계획|읽기 전용 / 깨진 계획|읽지 못한 항목|! / [지난 작업] / 끝난 작업|11월 20일 (금) · v3 / 더 앞 작업|10월 30일 (금) · v1') $listText
    $list = & $mod { $script:listUi.List }
    $headText = & $mod { $script:listUi.Head.Count.Text }
    $tips = @(& $mod { $script:rows } | Where-Object { $_.Id -cin $readonlyId, $brokenId } | ForEach-Object Tip) -join ' / '
    Assert-WtTest 'WPF 작업계획서 목록: 개수 · 마지막에 연 것을 고른다 · 고칠 수 없는 이유는 툴팁 · 줄 높이 48' (
        $headText.Trim() -ceq '8' -and $list.SelectedItem.Id -ceq $main.id -and $tips -match "새구간" -and $tips -match '작업 일자' -and
        [Math]::Round($list.ItemContainerGenerator.ContainerFromItem($list.SelectedItem).ActualHeight) -ge 48) "$headText / $tips"
    $addon = Get-WtAddon -Id 'workflows'
    $part = @(Get-WtPart -Parent 'workflows')[0]
    Assert-WtTest 'WPF 작업계획서 모듈: 스크립트보다 위 · 아이콘 Page E8A5 · 키 앞 글 plan: · 단축키와 도움말' (
        $part.Id -ceq 'workplan' -and $part.Order -lt 50 -and $part.Icon -eq 0xE8A5 -and $part.KeyPrefix -ccontains 'plan:' -and $part.Shortcuts.Count -ge 8 -and $part.Help.Count)
    $shortTitle = & $addon.ShortcutTitle "plan:$($main.id)"
    Assert-WtTest 'WPF 작업계획서 바로 가기: 남아 있는지 · 지금 이름' ((& $addon.ShortcutExists "plan:$($main.id)") -eq $true -and (& $addon.ShortcutExists 'plan:없음') -eq $false -and $shortTitle -ceq 'SRV-01 패치')

    # 새로 만들기 메뉴 · 우클릭 메뉴
    $menu = & $mod { $script:listUi.Add.ContextMenu }
    & $mod { Update-WtPlanAddMenu $script:listUi.Add.ContextMenu }
    $row = @(& $mod { $script:rows } | Where-Object Id -CEQ $main.id)[0]; $lockedRow = @(& $mod { $script:rows } | Where-Object Id -CEQ $brokenId)[0]
    $ctx = & $mod { $script:listUi.List.ContextMenu }
    & $mod { param($r) Update-WtPlanListMenu $script:listUi.List.ContextMenu $r } $row
    $names = @($ctx.Items | ForEach-Object { if ($_ -is [System.Windows.Controls.MenuItem]) { [string]$_.Header } else { '-' } }) -join ','
    $icons = @($ctx.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and -not $_.Icon }).Count
    & $mod { param($r) Update-WtPlanListMenu $script:listUi.List.ContextMenu $r } $lockedRow
    $locked = @($ctx.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { [int]$_.IsEnabled }) -join ''
    Assert-WtTest 'WPF 작업계획서 메뉴: + 는 빈 계획서 · 지금 계획서 복사, 우클릭은 열기 · 복사 ─ 고정 ─ 삭제(위험)이고 깨진 것은 열기만 된다' (
        (@($menu.Items | ForEach-Object { [string]$_.Header }) -join ',') -ceq '빈 계획서,지금 계획서 복사' -and $names -ceq '열기,복사해서 만들기,-,홈에 고정,-,삭제' -and -not $icons -and $locked -ceq '1000') "$names / $locked"
    # 읽기 전용 · 깨진 항목
    & $mod { param($id) Open-WtPlanItem $id } $readonlyId; Sync-WtTestView
    $opened = Open-WtTestCell 'title'
    $state1 = "$(Get-WtTestStatus)|$opened|$(Get-WtTestCellText 'title')|$(& $mod { $script:ui.AddStep.IsEnabled })|$((Get-WtTestDoc).Cells['title'].Button.Focusable)"
    & $mod { param($id) Open-WtPlanItem $id } $brokenId; Sync-WtTestView
    $state2 = & $mod { "$($script:ui.State.Visibility)|$($script:ui.Doc.Visibility)|$($script:ui.State.Content.Children[0].Text)" }
    $listBefore = Get-WtTestPlanJson (Get-WtTestFile)
    & $mod { param($a, $b) Remove-WtPlanItem $a; Remove-WtPlanItem $b; Copy-WtPlanItem 'x' } $readonlyId $brokenId
    Assert-WtTest 'WPF 작업계획서 읽기 전용 · 깨진 항목: 내용은 보이되 칸이 열리지 않고, 깨진 것은 이유만 보이며, 지우기도 하지 않는다' (
        $state1 -ceq '읽기 전용|False|새 버전 계획|False|False' -and $state2 -match '^Visible\|Collapsed\|읽지 못한 계획서입니다\.' -and (Get-WtTestPlanJson (Get-WtTestFile)) -ceq $listBefore) "$state1 / $state2"

    # ---- 칸 열고 닫기 · 저장 왕복 ---------------------------------------------------------------------
    & $mod { param($id) Open-WtPlanItem $id } $main.id; Sync-WtTestView; & $docMod { Complete-WtPlanBuild }; Sync-WtTestView 1
    $doc = Get-WtTestDoc
    # 누른 자리: 실제 배치 좌표의 입력 경로가 칸 단추에 닿는다
    $route = Test-WtTestInputPath -View $hosts[$hosts.Count - 1].Root -Element $doc.Cells['reason'].Button -Target $doc.Cells['reason'].Button
    $opened = Open-WtTestCell 'reason'
    $box = Get-WtTestBox
    $slotHeight = $doc.Cells['reason'].Slot.ActualHeight
    $box.Text = '  분기 점검 {작업일}  '
    $during = "$(Get-WtTestStatus)|$((Get-WtTestPlan).fields.reason)"
    Close-WtTestCell
    $saved = Get-WtTestSaved $main.id
    Assert-WtTest 'WPF 작업계획서 칸: 누르면 그 칸만 고치는 칸이 되고(줄 높이 그대로), 닫으면 그 글 그대로 파일에 저장된다' (
        $route.Ok -and $opened -eq $true -and [Math]::Abs($slotHeight - 30) -le 1 -and $during -ceq '저장 중…|없음' -and $saved.fields.reason -ceq '  분기 점검 {작업일}  ' -and $saved.rev -eq 1 -and $null -eq $doc.Edit -and (Get-WtTestCellText 'reason') -ceq '  분기 점검 2026-12-04  ') "$($route.Path) / $slotHeight / $during / $($saved.fields.reason)"
    $rev = $saved.rev
    [void](Open-WtTestCell 'target'); Close-WtTestCell
    Assert-WtTest 'WPF 작업계획서 칸: 고치지 않고 닫으면 저장하지 않는다' ((Get-WtTestSaved $main.id).rev -eq $rev)
    # 여러 줄: 줄바꿈 · 빈 줄 · 끝 띄어쓰기
    Set-WtTestCell 'impact' "첫 줄`r`n`r`n  셋째 줄 "
    Set-WtTestCell 'b2c3/who' "작업 담당`r`n서비스 담당"
    $saved = Get-WtTestSaved $main.id
    Assert-WtTest 'WPF 작업계획서 여러 줄: 줄바꿈은 LF로, 빈 줄과 띄어쓰기는 그대로 저장한다' ($saved.fields.impact -ceq "첫 줄`n`n  셋째 줄 " -and $saved.steps[1].who -ceq "작업 담당`n서비스 담당")
    # 단계 칸: 첫 줄 = 이름, 나머지 = 줄. 명령 줄은 Consolas
    [void](Open-WtTestCell 'b2c3/body')
    $shown = (Get-WtTestBox).Text
    (Get-WtTestBox).Text = "서비스 멈춤`r`nsystemctl stop app`r`n정지 확인`r`n비정상 시 {1단계} 복구 [   ]"
    Close-WtTestCell
    $saved = (Get-WtTestSaved $main.id).steps[1]
    $fonts = @(Get-WtTestRuns 'b2c3/body' | Group-Object Line | ForEach-Object { $_.Group[0].Block.FontFamily.Source.Split(',')[0] }) -join ','
    Assert-WtTest 'WPF 작업계획서 단계 칸: 첫 줄이 이름이고 나머지가 줄이며, 번호 자리표는 단계 id로 저장하고, 명령 줄만 Consolas로 보인다' (
        $shown -ceq "서비스 정지`r`nsystemctl status app`r`n비정상 시 {1단계} 복구 [   ]" -and $saved.title -ceq '서비스 멈춤' -and (@($saved.lines.text) -join '|') -ceq 'systemctl stop app|정지 확인|비정상 시 {단계:a1b2} 복구 [   ]' -and
        $fonts -ceq 'Segoe UI Variable Text,Consolas,Segoe UI Variable Text,Segoe UI Variable Text') "$shown / $fonts"
    # 자리표 바탕과 값
    $runs = @(Get-WtTestRuns 'a1b2/body' | Where-Object Kind -CNE 'text'); $runs2 = @(Get-WtTestRuns 'b2c3/body' | Where-Object Kind -CNE 'text'); $runs3 = @(Get-WtTestRuns 'c3d4/body' | Where-Object Kind -CNE 'text')
    Assert-WtTest 'WPF 작업계획서 자리표: 값과 바탕 (날짜 · 단계 = T, 빈칸 = 경고, 현장 빈칸 = 중립)' (
        $runs[0].Text -ceq '20261204' -and $runs[0].Back -ceq (& $brush 'B.Fill.Selected.Nav') -and $runs2[0].Text -ceq '1단계' -and $runs2[0].Back -ceq (& $brush 'B.Fill.Selected.Nav') -and
        $runs2[1].Kind -ceq 'blank' -and $runs2[1].Back -ceq (& $brush 'B.Status.Warning.Bg') -and $runs3[1].Kind -ceq 'site' -and $runs3[1].Text -ceq '[      ]' -and $runs3[1].Back -ceq (& $brush 'B.Status.Neutral.Bg')) "$($runs[0].Back) / $($runs2.Kind -join ',')"
    [void](Open-WtTestCell 'b2c3/body')
    (Get-WtTestBox).Text = "이름`r`n{작업일8} {1단계} {없는 단계:zzzz} {9단계} {현장} [   ] 끝"; Sync-WtTestView
    $marks = @($doc.Edit.Marks.Children)
    $kinds = @($marks | ForEach-Object { [string]$_.Background }) -join ','
    $want = @('B.Fill.Selected.Nav', 'B.Fill.Selected.Nav', 'B.Status.Error.Bg', 'B.Status.Error.Bg', 'B.Status.Neutral.Bg', 'B.Status.Warning.Bg' | ForEach-Object { & $brush $_ }) -join ','
    $first = $doc.Edit.Box.GetRectFromCharacterIndex($doc.Edit.Box.Text.IndexOf('{작업일8}'))
    $placed = [Math]::Abs([System.Windows.Controls.Canvas]::GetLeft($marks[0]) + 1 - $first.X) -lt 0.6 -and [Math]::Abs([System.Windows.Controls.Canvas]::GetTop($marks[0]) - $first.Y) -lt 0.6
    $before = [System.Windows.Controls.Canvas]::GetLeft($marks[0])
    $doc.Edit.Box.Select(4, 0); $doc.Edit.Box.SelectedText = '앞글자 '; Sync-WtTestView
    $moved = [System.Windows.Controls.Canvas]::GetLeft($doc.Edit.Marks.Children[0]) - $before
    $inside = [bool]($doc.Edit.Root.Children | Where-Object { $_ -is [System.Windows.Documents.InlineUIContainer] })
    Assert-WtTest 'WPF 작업계획서 고치는 칸: 자리표 글자 뒤의 바탕이 글자 자리에 맞고 글을 치면 따라 옮긴다' ($kinds -ceq $want -and $placed -and $moved -gt 10 -and $doc.Edit.Marks.Children.Count -eq 6 -and -not $inside) "$kinds / $placed / $moved"
    Close-WtTestCell -Cancel
    # 다시 열 때 커서: 누른 글자 자리
    Sync-WtTestView 1
    $cell = $doc.Cells['b2c3/body']
    $lastBlock = $cell.Button.Content.Children[$cell.Button.Content.Children.Count - 1]
    $end = $lastBlock.TranslatePoint([System.Windows.Point]::new(2, $lastBlock.ActualHeight - 6), $cell.Button)
    $hit = & $docMod { param($c, $p) Get-WtPlanHit $c $p } $cell $end
    [void](Open-WtTestCell 'b2c3/body' $hit)
    $caret = (Get-WtTestBox).CaretIndex
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 작업계획서 칸: 누른 줄의 누른 글자 자리에 커서를 둔다' ($hit.Line -eq 3 -and $hit.Offset -le 1 -and $caret -eq "서비스 멈춤`r`nsystemctl stop app`r`n정지 확인`r`n".Length + $hit.Offset) "$($hit.Line) $($hit.Offset) $caret"

    # ---- 키 -----------------------------------------------------------------------------------------
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = '엔터로 닫은 제목'
    [void](Send-WtTestKey 'Return')
    $enter = "$($null -eq $doc.Edit)|$((Get-WtTestSaved $main.id).title)|$($doc.Cells['title'].Button.IsKeyboardFocused)"
    [void](Open-WtTestCell 'impact'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length
    [void](Send-WtTestKey 'Return'); $many = "$($null -ne $doc.Edit)|$($box.Text.EndsWith("`r`n"))"
    [void](Send-WtTestKey 'Return' 'Control'); $ctrl = $null -eq $doc.Edit
    [void](Open-WtTestCell 'title'); [void](Send-WtTestKey 'Tab'); $tab1 = $doc.Edit.Cell.Key
    [void](Send-WtTestKey 'Tab'); $tab2 = $doc.Edit.Cell.Key
    [void](Send-WtTestKey 'Tab' 'Shift'); $tab3 = $doc.Edit.Cell.Key
    Close-WtTestCell
    [void](Open-WtTestCell 'prepare'); [void](Send-WtTestKey 'Tab'); $tab4 = $doc.Edit.Cell.Key; [void](Send-WtTestKey 'Tab'); $tab5 = $doc.Edit.Cell.Key
    Close-WtTestCell
    Assert-WtTest 'WPF 작업계획서 키: 한 줄 칸 Enter · 어디서나 Ctrl+Enter는 닫기, 여러 줄 칸 Enter는 줄바꿈, Tab · Shift+Tab은 다음 · 앞 칸' (
        $enter -ceq 'True|엔터로 닫은 제목|True' -and $many -ceq 'True|True' -and $ctrl -and "$tab1,$tab2,$tab3,$tab4,$tab5" -ceq 'author,date,author,a1b2/time,a1b2/body') "$enter / $many / $ctrl / $tab1,$tab2,$tab3,$tab4,$tab5"
    # Esc: 그 칸만 열 때로. 초안이 이미 저장됐어도 파일까지 되돌린다
    $titleBefore = (Get-WtTestPlan).title
    Set-WtTestCell 'vendor' '그대로 둘 협력업체'
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = '버릴 제목'
    & $mod { Save-WtPlanDraft }
    $midFile = (Get-WtTestSaved $main.id).title
    [void](Send-WtTestKey 'Escape')
    $saved = Get-WtTestSaved $main.id
    Assert-WtTest 'WPF 작업계획서 Esc: 초안이 저장된 뒤여도 그 칸만 열 때로 되돌리고 닫는다(다른 칸은 그대로)' ($midFile -ceq '버릴 제목' -and $saved.title -ceq $titleBefore -and $saved.fields.vendor -ceq '그대로 둘 협력업체' -and $null -eq $doc.Edit) "$midFile / $($saved.title)"
    # 잘못 누른 Esc: 버린 글은 Ctrl+Z로 되찾고 Ctrl+Y로 다시 버린다 (초안을 저장하기 전 · 뒤 모두)
    $escBack = @(
        & $mod { Invoke-WtPlanUndo $script:undo $script:redo } | Out-Null; (Get-WtTestPlan).title
        & $mod { Invoke-WtPlanUndo $script:redo $script:undo } | Out-Null; (Get-WtTestPlan).title -ceq $titleBefore
        [void](Open-WtTestCell 'a1b2/body'); $bodyBefore = (Get-WtTestBox).Text; (Get-WtTestBox).Text = "$bodyBefore`r`n길게 친 줄"; [void](Send-WtTestKey 'Escape'); (Get-WtTestCellText 'a1b2/body').Contains('길게 친 줄')
        & $mod { Invoke-WtPlanUndo $script:undo $script:redo } | Out-Null; (Get-WtTestCellText 'a1b2/body').Contains('길게 친 줄'); (Get-WtTestSaved $main.id).steps[0].lines[-1].text
        & $mod { Invoke-WtPlanUndo $script:redo $script:undo } | Out-Null; (Get-WtTestCellText 'a1b2/body').Contains('길게 친 줄')
        $count = & $mod { $script:undo.Count }; [void](Open-WtTestCell 'owner'); [void](Send-WtTestKey 'Escape'); (& $mod { $script:undo.Count }) - $count
    ) -join '|'
    Assert-WtTest 'WPF 작업계획서 Esc: 잘못 눌러 버린 글은 실행 취소로 되찾는다(안 고친 칸의 Esc는 남기지 않는다)' ($escBack -ceq '버릴 제목|True|False|True|길게 친 줄|False|0') $escBack
    # 쳤다가 도로 지운 글이 초안으로 남지 않는다
    [void](Open-WtTestCell 'owner'); (Get-WtTestBox).Text = '잠깐'
    & $mod { Save-WtPlanDraft }
    (Get-WtTestBox).Text = '김철수'
    Close-WtTestCell
    Assert-WtTest 'WPF 작업계획서 칸: 초안을 저장한 뒤 열 때 글로 되돌려 닫으면 그 글로 저장한다' ((Get-WtTestSaved $main.id).fields.owner -ceq '김철수')
    # 칸을 연 채 저장: 칸 · 커서 · 고른 것이 그대로다
    [void](Open-WtTestCell 'impact'); $box = Get-WtTestBox; $box.Text = "치는 중인 글`r`n둘째"; $box.Select(2, 3); $undoBefore = $box.CanUndo
    $drawsBefore = $doc.Draws
    & $docMod { $script:doc.Edit.Composing = $true }
    & $mod { Save-WtPlanDraft }
    $kept = "$($null -ne $doc.Edit)|$($box.SelectionStart)|$($box.SelectionLength)|$($doc.Edit.Composing)|$($doc.Draws - $drawsBefore)|$($box.Text.Replace("`r`n", '/'))"
    Assert-WtTest 'WPF 작업계획서 1초 쉼 저장: 칸을 닫지 않고 지금 글을 저장하며 커서 · 고른 글 · 조합 표시를 건드리지 않고 아무 칸도 다시 그리지 않는다' (
        $kept -ceq 'True|2|3|True|0|치는 중인 글/둘째' -and (Get-WtTestSaved $main.id).fields.impact -ceq "치는 중인 글`n둘째" -and $box.CanUndo -eq $undoBefore) $kept
    & $docMod { $script:doc.Edit.Composing = $false }
    # 타이머로도 저장한다
    $box.Text = '타이머가 저장할 글'
    & $mod { $script:timers.Save.Interval = [TimeSpan]::FromMilliseconds(20); $script:timers.Save.Stop(); $script:timers.Save.Start() }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($watch.ElapsedMilliseconds -lt 5000 -and (& $mod { $script:plan.fields.impact }) -cne '타이머가 저장할 글') { Start-Sleep -Milliseconds 20; Sync-WtTestView 1 }
    & $mod { $script:timers.Save.Stop(); $script:timers.Save.Interval = [TimeSpan]::FromHours(1) }
    Assert-WtTest 'WPF 작업계획서 저장 타이머: 쉬면 열린 칸의 글이 파일에 있다' ((Get-WtTestSaved $main.id).fields.impact -ceq '타이머가 저장할 글' -and $null -ne $doc.Edit)
    Close-WtTestCell
    # 조합 중에 온 키: 확정 뒤에 닫는다. 그사이 실제 키로 닫혔으면 아무것도 하지 않는다
    [void](Open-WtTestCell 'title')
    $fake = [pscustomobject]@{ Handled = $false; Key = [System.Windows.Input.Key]::ImeProcessed; ImeProcessedKey = [System.Windows.Input.Key]::Return }
    & $docMod { param($e) Invoke-WtPlanBoxKey $script:doc.Edit $e } $fake
    $stillOpen = $null -ne $doc.Edit
    (Get-WtTestBox).Text = '조합이 끝난 제목'
    Sync-WtTestView
    $imeClose = "$stillOpen|$($null -eq $doc.Edit)|$((Get-WtTestPlan).title)|$($fake.Handled)"
    [void](Open-WtTestCell 'impact')
    & $docMod { param($e) Invoke-WtPlanBoxKey $script:doc.Edit $e } $fake
    Sync-WtTestView
    $imeMany = $null -ne $doc.Edit
    $fake.ImeProcessedKey = [System.Windows.Input.Key]::Tab
    & $docMod { param($e) Invoke-WtPlanBoxKey $script:doc.Edit $e } $fake
    Sync-WtTestView
    $imeTab = $doc.Edit.Cell.Key
    Close-WtTestCell
    Assert-WtTest 'WPF 작업계획서 한글 조합 중 키: 한 줄 칸의 Enter · Tab은 확정 뒤에 닫고 옮기며(확정된 글 저장), 여러 줄 칸의 Enter는 건드리지 않는다' ($imeClose -ceq 'True|True|조합이 끝난 제목|False' -and $imeMany -and $imeTab -ceq 'prepare') "$imeClose / $imeMany / $imeTab"
    # 닫은 뒤에 확정된 글도 잃지 않는다
    [void](Open-WtTestCell 'title'); $box = Get-WtTestBox; $box.Text = '서비'
    Close-WtTestCell
    $box.Text = '서비스'
    Assert-WtTest 'WPF 작업계획서 늦은 글: 칸을 닫은 뒤 조합이 확정돼 들어온 글도 그 칸에 저장한다' ((Get-WtTestSaved $main.id).title -ceq '서비스' -and (Get-WtTestCellText 'title') -ceq '서비스')
    # 한 줄 칸에 여러 줄 붙여넣기
    [void](Open-WtTestCell 'title'); $box = Get-WtTestBox; $box.SelectAll()
    $pasteArgs = [System.Windows.DataObjectPastingEventArgs]::new([System.Windows.DataObject]::new([System.Windows.DataFormats]::UnicodeText, "첫 줄`r`n둘째 줄`r`n"), $false, [System.Windows.DataFormats]::UnicodeText)
    $pasteArgs.RoutedEvent = [System.Windows.DataObject]::PastingEvent
    $box.RaiseEvent($pasteArgs)
    $pasted = $box.Text
    Close-WtTestCell
    Assert-WtTest 'WPF 작업계획서 붙여넣기: 한 줄 칸에 여러 줄을 넣으면 첫 줄 뒤를 버리지 않고 한 줄로 잇는다' ($pasted -ceq '첫 줄 둘째 줄' -and $pasteArgs.CommandCancelled -and (Get-WtTestSaved $main.id).title -ceq '첫 줄 둘째 줄') $pasted
    # 칸 밖의 실행 취소 · 다시 실행
    $steps0 = @(& $mod { $script:undo.Count })[0]
    Set-WtTestCell 'title' '하나'; Set-WtTestCell 'title' '둘'
    [void](Open-WtTestCell 'title')
    $inBox = & $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Z) ([System.Windows.Input.ModifierKeys]::Control) }
    Close-WtTestCell -Cancel
    $u1 = & $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Z) ([System.Windows.Input.ModifierKeys]::Control) }; $t1 = (Get-WtTestSaved $main.id).title
    $u2 = & $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Z) ([System.Windows.Input.ModifierKeys]::Control) }; $t2 = (Get-WtTestPlan).title
    $u3 = & $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Y) ([System.Windows.Input.ModifierKeys]::Control) }; $t3 = (Get-WtTestSaved $main.id).title
    Assert-WtTest 'WPF 작업계획서 실행 취소: 칸 하나를 닫은 것이 한 단위이고, 저장까지 되돌리며, 칸이 열려 있으면 계획서를 되돌리지 않는다' (
        $inBox -eq $false -and $u1 -and $u2 -and $u3 -and "$t1,$t2,$t3" -ceq '하나,첫 줄 둘째 줄,하나' -and (Get-WtTestCellText 'title') -ceq '하나') "$inBox $t1,$t2,$t3"
    Assert-WtTest 'WPF 작업계획서: 칸을 고치는 동안 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')

    # ---- @ 메뉴 --------------------------------------------------------------------------------------
    # 치는 것처럼 글을 넣고 @ 메뉴의 상태를 본다
    function Add-WtTestTyping([string]$Text) { $b = Get-WtTestBox; foreach ($ch in $Text.ToCharArray()) { $i = $b.CaretIndex; $b.BeginChange(); $b.Select($i, 0); $b.SelectedText = [string]$ch; $b.Select($i + 1, 0); $b.EndChange() } }
    function Get-WtTestSuggest { $sg = (Get-WtTestDoc).Edit.Suggest; if ($sg -and $sg.Open) { @($sg.List.ItemsSource | ForEach-Object { "$($_.Label)=$($_.Note)" }) -join ',' } else { '' } }
    [void](Open-WtTestCell 'b2c3/body')
    (Get-WtTestBox).Text = "이름`r`n이상 시 "; (Get-WtTestBox).CaretIndex = (Get-WtTestBox).Text.Length
    Add-WtTestTyping '@'
    $open = Get-WtTestSuggest
    $lineAt = @($doc.Edit.Suggest.List.ItemsSource | ForEach-Object { [int]$_.Line }) -join ''
    Assert-WtTest 'WPF @ 메뉴: 자기를 뺀 단계 → 작업 일자 세 가지 → 현장 빈칸, 오른쪽에 번호 · 넣을 값, 고정 항목 위에 구분선' (
        $open -ceq '설정 백업=1단계,패치 적용=3단계,작업 일자=2026-12-04 (금),작업 일자, 파일 이름용=20261204,작업 일자, 문장용=12월 4일 (금),현장에서 적을 빈칸=[      ]' -and $lineAt -ceq '001000') "$open / $lineAt"
    Add-WtTestTyping '패치'
    $filtered = Get-WtTestSuggest
    [void](Send-WtTestKey 'Return')
    $inserted = (Get-WtTestBox).Text
    Add-WtTestTyping ' @'; [void](Send-WtTestKey 'Down'); [void](Send-WtTestKey 'Down'); [void](Send-WtTestKey 'Down'); [void](Send-WtTestKey 'Up'); $picked = $doc.Edit.Suggest.List.SelectedItem.Label
    [void](Send-WtTestKey 'Tab')
    $inserted2 = (Get-WtTestBox).Text
    Close-WtTestCell
    Assert-WtTest 'WPF @ 메뉴: 치면 걸러지고 Enter · Tab으로 넣으며, 단계는 id로 저장한다' (
        $filtered -ceq '패치 적용=3단계' -and $inserted -ceq "이름`r`n이상 시 {3단계}" -and $picked -ceq '작업 일자' -and $inserted2 -ceq "이름`r`n이상 시 {3단계} {작업일} ({요일})" -and
        (Get-WtTestSaved $main.id).steps[1].lines[0].text -ceq '이상 시 {단계:c3d4} {작업일} ({요일})') "$filtered / $inserted / $picked / $inserted2"
    # 안 뜨는 때
    [void](Open-WtTestCell 'impact'); (Get-WtTestBox).Text = ''
    $quiet = @(foreach ($text in 'user@', 'root1@', '관리자@', 'a.b@', '10.0.0.10@') { (Get-WtTestBox).Text = ''; Add-WtTestTyping $text; [bool](Get-WtTestSuggest) }) -join ','
    $inName = @(foreach ($text in 'cfg_@', 'before-@', '/tmp/@', 'v1.@') { (Get-WtTestBox).Text = ''; Add-WtTestTyping $text; [bool](Get-WtTestSuggest) }) -join ','
    (Get-WtTestBox).Text = ''; Add-WtTestTyping '(@'; $shown1 = [bool](Get-WtTestSuggest)
    Add-WtTestTyping '없는낱말'; $noHit = [bool](Get-WtTestSuggest)
    (Get-WtTestBox).Text = ''; Add-WtTestTyping '@'; [void](Send-WtTestKey 'Escape'); $esc = "$($null -ne $doc.Edit)|$([bool](Get-WtTestSuggest))"
    Add-WtTestTyping '패'; $escMore = [bool](Get-WtTestSuggest)
    (Get-WtTestBox).Select(0, 0); Add-WtTestTyping '앞 '; (Get-WtTestBox).CaretIndex = (Get-WtTestBox).Text.Length; Add-WtTestTyping '치'; $escShift = [bool](Get-WtTestSuggest)
    Add-WtTestTyping ' @'; $escNew = [bool](Get-WtTestSuggest)
    (Get-WtTestBox).Text = ''; $pasteBox = Get-WtTestBox; $pasteBox.BeginChange(); $pasteBox.SelectedText = 'dnf install @작업'; $pasteBox.CaretIndex = $pasteBox.Text.Length; $pasteBox.EndChange(); $byPaste = [bool](Get-WtTestSuggest)
    (Get-WtTestBox).Text = ''; Add-WtTestTyping '@'; $caretOut = [bool](Get-WtTestSuggest); (Get-WtTestBox).CaretIndex = 0; $caretOut = "$caretOut|$([bool](Get-WtTestSuggest))"
    Close-WtTestCell -Cancel
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = ''; Add-WtTestTyping '@'; $plain = [bool](Get-WtTestSuggest); Close-WtTestCell -Cancel
    Assert-WtTest 'WPF @ 메뉴: 글자 · 숫자 바로 뒤(메일 · 명령) · 맞는 것 없음 · 붙여 넣은 글 · 자리표를 쓰지 않는 칸에서는 뜨지 않고, Esc한 @에서는 앞에 글을 더해도 다시 뜨지 않으며 새 @ · 파일 이름 안(_ · - · / 뒤)에서는 뜬다' (
        $quiet -ceq 'False,False,False,False,False' -and $inName -ceq 'True,True,True,True' -and $shown1 -and -not $noHit -and $esc -ceq 'True|False' -and -not $escMore -and -not $escShift -and $escNew -and -not $byPaste -and $caretOut -ceq 'True|False' -and -not $plain) "$quiet / $inName / $shown1 $noHit / $esc $escMore $escShift $escNew / $byPaste / $caretOut / $plain"
    # 조합 중에는 거르지 않고 확정 뒤에 거른다
    [void](Open-WtTestCell 'impact'); (Get-WtTestBox).Text = ''; Add-WtTestTyping '@'
    $beforeCompose = Get-WtTestSuggest
    & $docMod { $script:doc.Edit.Composing = $true }; Add-WtTestTyping '패'
    $composing = (Get-WtTestSuggest) -ceq $beforeCompose
    & $docMod { $script:doc.Edit.Composing = $false; Complete-WtPlanComposition }
    $composed = Get-WtTestSuggest
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF @ 메뉴: 한글 조합 중에는 그대로 두고 조합이 끝난 뒤에 거른다' ($composing -and $composed -ceq '패치 적용=3단계') "$composing / $composed"

    # ---- 작업 일자 ------------------------------------------------------------------------------------
    $rowHeight = $doc.Cells['date'].Slot.ActualHeight
    $dates = @(foreach ($text in '2026-12-11', '20261212', '12/13', '12-14') { Set-WtTestCell 'date' $text; (Get-WtTestSaved $main.id).date }) -join ','
    $listDate = @(& $mod { $script:rows } | Where-Object Id -CEQ $main.id)[0].Sub
    $chip = @(Get-WtTestRuns 'a1b2/body' | Where-Object Kind -CEQ 'date')[0].Text
    Assert-WtTest 'WPF 작업 일자: 네 꼴을 읽어 저장하고, 문서의 날짜 자리표와 목록이 바로 따라 바뀐다' ($dates -ceq '2026-12-11,2026-12-12,2026-12-13,2026-12-14' -and $listDate -ceq '12월 14일 (월) · 15일 뒤' -and $chip -ceq '20261214') "$dates / $listDate / $chip"
    # 칸을 고치다 목록의 다른 줄을 누르면, 누르는 순간 저장돼 순서가 바뀐다. 누른 줄의 객체와 컨테이너가 살아 있어야 누름이 먹는다
    $farRow = @(& $mod { $script:rows } | Where-Object Id -CEQ $far.id)[0]
    $farBox = $list.ItemContainerGenerator.ContainerFromItem($farRow)
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2027-03-01'
    Close-WtTestCell
    $order = @(& $mod { $script:rows } | Where-Object { -not $_.IsHead } | ForEach-Object Title) -join ','
    $alive = "$([object]::ReferenceEquals($farRow, @(& $mod { $script:rows } | Where-Object Id -CEQ $far.id)[0]))|$([object]::ReferenceEquals($farBox, $list.ItemContainerGenerator.ContainerFromItem($farRow)))|$($list.SelectedItem.Id -ceq $main.id)"
    Assert-WtTest 'WPF 작업계획서 목록: 작업 일자를 고쳐 순서가 바뀌어도 다른 줄은 같은 줄이고(누른 줄이 살아 있음) 고른 것이 그대로다' (
        $order.IndexOf('먼 작업') -lt $order.IndexOf((Get-WtTestPlan).title) -and $alive -ceq 'True|True|True') "$order / $alive"
    # 지난 날짜: 저장하되 같은 줄에 오류
    Set-WtTestCell 'date' '2026-09-04'; Sync-WtTestView 1
    $v = $doc.Cells['date'].Date
    $pastState = "$($v.Text.Text)|$($v.Side.Visibility)|$($v.Error.Text)|$($v.Frame.Visibility)|$([Math]::Abs($doc.Cells['date'].Slot.ActualHeight - $rowHeight) -lt 1)"
    [void](Open-WtTestCell 'date')
    $editState = "$($doc.Edit.Error.Text)|$($doc.Edit.Weekday.Text)|$([Math]::Abs($doc.Cells['date'].Slot.ActualHeight - $rowHeight) -lt 1)"
    Close-WtTestCell
    Assert-WtTest 'WPF 작업 일자: 지난 날짜는 저장하되 칸 안 같은 줄에 오류를 보이고 줄 높이는 그대로다' (
        $pastState -ceq '2026-09-04 (금)|Visible|86일 지난 날짜입니다.|Visible|True' -and $editState -ceq '86일 지난 날짜입니다.|(금)|True' -and (Get-WtTestSaved $main.id).date -ceq '2026-09-04') "$pastState / $editState"
    # 못 읽는 글: 저장하지 않고 글은 남는다
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '12/45'
    [void](Send-WtTestKey 'Return')
    $stay = "$($null -ne $doc.Edit)|$($doc.Edit.Error.Text)"
    [void](Send-WtTestKey 'Tab'); $stay += "|$($doc.Edit.Cell.Key)"
    Close-WtTestCell
    $kept = "$((Get-WtTestSaved $main.id).date)|$($v.Text.Text)|$($v.Error.Text)"
    $pending = & $addon.ConfirmExit.Pending
    & $mod { param($id) Open-WtPlanItem $id } $far.id; Sync-WtTestView; & $mod { param($id) Open-WtPlanItem $id } $main.id; Sync-WtTestView; & $docMod { Complete-WtPlanBuild }; Sync-WtTestView 1
    $doc = Get-WtTestDoc; $v = $doc.Cells['date'].Date
    $again = $v.Text.Text
    [void](Open-WtTestCell 'date'); $reopened = (Get-WtTestBox).Text
    Close-WtTestCell -Cancel
    $dropped = "$($v.Text.Text)|$(& $addon.ConfirmExit.Pending)"
    Assert-WtTest 'WPF 작업 일자: 못 읽는 글은 저장하지 않고 칸에 오류만 보이며, 다른 계획서에 다녀와도 그 글이 남고, Esc로 버린다' (
        $stay -ceq 'True|날짜는 2026-12-04처럼 적으세요.|date' -and $kept -ceq '2026-09-04|12/45|날짜는 2026-12-04처럼 적으세요.' -and $pending -eq $true -and $again -ceq '12/45' -and $reopened -ceq '12/45' -and $dropped -ceq '2026-09-04 (금)|False') "$stay / $kept / $pending / $again / $reopened / $dropped"
    # 달력
    [void](Open-WtTestCell 'date')
    & $docMod { Open-WtPlanPicker $script:doc.Edit }
    $picker = $doc.Edit.Picker
    $pickState = "$($picker.MonthText.Text)|$(@($picker.Days | Where-Object { $_.Date -eq [datetime]'2026-09-04' }).Count)"
    $target = & $uiMod { param($p) $p.Month = $p.Month.AddMonths(3); Update-WtDayPicker $p; @($p.Days | Where-Object { $_.Date -eq [datetime]'2026-12-04' })[0].Button } $picker
    Invoke-WtTestClick $target
    Assert-WtTest 'WPF 작업 일자: 달력에서 고르면 그 날짜로 저장하고 칸을 닫는다' ($pickState -ceq '2026년 9월|1' -and $null -eq $doc.Edit -and (Get-WtTestSaved $main.id).date -ceq '2026-12-04' -and $v.Text.Text -ceq '2026-12-04 (금)') "$pickState / $($v.Text.Text)"
    Set-WtTestCell 'date' ''
    $empty = "$($null -eq (Get-WtTestSaved $main.id).date)|$(@(Get-WtTestRuns 'a1b2/body' | Where-Object Kind -CEQ 'missing')[0].Text)"
    Set-WtTestCell 'date' '12/4'
    Assert-WtTest 'WPF 작업 일자: 비우면 없음으로 저장하고 자리표 자리는 [작업 일자]로 보인다' ($empty -ceq 'True|[작업 일자]' -and (Get-WtTestSaved $main.id).date -ceq '2026-12-04') $empty

    # ---- 단계 다루기 ----------------------------------------------------------------------------------
    function Get-WtTestHeads { $d = Get-WtTestDoc; @(for ($i = 1; $i -lt $d.Steps.Children.Count; $i++) { $r = $d.Steps.Children[$i].Tag; "$($r.Number.Text)$($r.Phase.Content):$($r.Id)" }) -join ',' }
    Set-WtTestCell 'b2c3/body' "서비스 정지`r`n비정상 시 {1단계} 복구 [   ]"
    Set-WtTestCell 'c3d4/body' "패치 적용`r`n{2단계} 다시 확인 {현장}"
    $drawsBefore = $doc.Draws
    & $mod { Invoke-WtPlanAct 'insert' 1 }; Sync-WtTestView 1
    $newId = (Get-WtTestPlan).steps[1].id
    $afterInsert = "$(Get-WtTestHeads)|$(Get-WtTestCellText 'c3d4/body')|$($doc.Edit.Cell.Key -ceq "$newId/body")"
    $insertDraws = $doc.Draws - $drawsBefore
    $notice = Get-WtTestNotice
    Assert-WtTest 'WPF 단계 끼우기: 구간은 바로 위와 같고, 뒤 번호와 참조가 바뀌고, 새 단계 칸이 열리고, 몇 곳이 바뀌었는지 알린다(새 줄만 그린다)' (
        $afterInsert -ceq "1사전:a1b2,2사전:$newId,3작업:b2c3,4작업:c3d4|패치 적용`n3단계 다시 확인 [      ]|True" -and $notice -ceq '2단계를 넣었습니다. 뒤 단계 2개와 참조 1곳의 번호가 바뀌었습니다.' -and $insertDraws -le 4) "$afterInsert / $notice / $insertDraws"
    (Get-WtTestBox).Text = '끼운 단계'
    # 알림의 실행 취소: 그 일만 되돌리고 그 뒤에 고친 다른 칸은 그대로
    Set-WtTestCell 'notify' '끼운 뒤에 고친 글'
    & $mod { Undo-WtPlanNotice }; Sync-WtTestView 1
    $undone = "$(Get-WtTestHeads)|$((Get-WtTestPlan).fields.notify)|$(Get-WtTestCellText 'c3d4/body')"
    & $mod { [void](Invoke-WtPlanUndo $script:undo $script:redo) }; Sync-WtTestView 1
    $back = "$(@((Get-WtTestPlan).steps).Count)|$((Get-WtTestPlan).steps[1].title)"
    & $mod { [void](Invoke-WtPlanUndo $script:redo $script:undo) }; Sync-WtTestView 1
    Assert-WtTest 'WPF 단계 끼우기: 알림의 실행 취소는 끼운 것만 되돌리고, Ctrl+Z로 그 단계와 글이 돌아온다' ($undone -ceq "1사전:a1b2,2작업:b2c3,3작업:c3d4|끼운 뒤에 고친 글|패치 적용`n2단계 다시 확인 [      ]" -and $back -ceq '4|끼운 단계') "$undone / $back"
    # 옮기기 · 삭제
    & $mod { Invoke-WtPlanAct 'shift' @('c3d4', -1) }; Sync-WtTestView 1
    $shift = "$(Get-WtTestHeads)|$(Get-WtTestNotice)|$(Get-WtTestCellText 'c3d4/body')"
    & $mod { Invoke-WtPlanAct 'move' @('a1b2', 2) }; Sync-WtTestView 1
    $move = "$(Get-WtTestHeads)|$(Get-WtTestNotice)"
    & $mod { Invoke-WtPlanAct 'remove' 'a1b2' }; Sync-WtTestView 1
    $removed = "$(Get-WtTestHeads)|$(Get-WtTestNotice)|$(Get-WtTestCellText 'b2c3/body')"
    & $mod { Undo-WtPlanNotice }; Sync-WtTestView 1
    $restored = "$(Get-WtTestHeads)|$(Get-WtTestCellText 'b2c3/body')"
    Assert-WtTest 'WPF 단계 옮기기: 번호 · 참조가 따라 바뀌고 구간은 그대로다' (
        $shift -ceq "1사전:a1b2,2작업:c3d4,3작업:b2c3|3단계를 2단계로 옮겼습니다. 단계 2개와 참조 1곳의 번호가 바뀌었습니다.|패치 적용`n3단계 다시 확인 [      ]" -and
        $move -ceq '1작업:c3d4,2작업:b2c3,3사전:a1b2|1단계를 3단계로 옮겼습니다. 단계 3개와 참조 2곳의 번호가 바뀌었습니다.') "$shift / $move"
    Assert-WtTest 'WPF 단계 삭제: 가리키던 참조가 끊긴 것을 알리고 [없는 단계]로 보이며, 실행 취소하면 다시 이어진다' (
        $removed -ceq "1작업:c3d4,2작업:b2c3|3단계를 삭제했습니다. 이 단계를 가리키던 참조 1곳이 끊겼습니다.|서비스 정지`n비정상 시 [없는 단계] 복구 [   ]" -and $restored -ceq "1작업:c3d4,2작업:b2c3,3사전:a1b2|서비스 정지`n비정상 시 3단계 복구 [   ]") "$removed / $restored"
    & $mod { Invoke-WtPlanAct 'shift' @('c3d4', -1) }   # 맨 위에서 위로: 아무 일도 없다
    $edges = & $docMod { Get-WtPlanEdges }
    $drops = @(($edges[0] - 5), ($edges[0] + 3), ($edges[1] + 3), ($edges[3] + 30) | ForEach-Object { & $docMod { param($y) Get-WtPlanDropEdge $y } $_ }) -join ','
    & $docMod { param($y) Start-WtPlanDrag 'a1b2'; Move-WtPlanDrag $y; Stop-WtPlanDrag } ($edges[0] + 2); Sync-WtTestView 1
    $dragged = Get-WtTestHeads
    & $docMod { param($y) Start-WtPlanDrag 'a1b2'; Move-WtPlanDrag $y; Stop-WtPlanDrag -Cancel } ($edges[3] + 30)
    $edges = & $docMod { Get-WtPlanEdges }
    & $docMod { param($y) Update-WtPlanHandles 10 $y } ($edges[1] - 4)
    $handles = "$($doc.Grip.Visibility)|$($doc.Grip.Tag)|$($doc.Plus.Visibility)|$($doc.Plus.Tag)|$($doc.Plus.ToolTip)"
    & $docMod { param($y) Update-WtPlanHandles 300 $y } ($edges[1] - 4)
    $handles += "|$($doc.Plus.Visibility)"
    $gripRoute = & $docMod { param($y) Update-WtPlanHandles 10 $y } ($edges[0] + 20); Sync-WtTestView 1
    $gripHit = Test-WtTestInputPath -View $hosts[$hosts.Count - 1].Root -Element $doc.Grip -Target $doc.Grip -BringIntoView
    Assert-WtTest 'WPF 단계 손잡이: 줄에 올리면 손잡이, 왼쪽에 올리면 줄 사이 +가 보이고, 끌어 놓은 자리로 옮기며 취소하면 그대로다' (
        $drops -ceq '0,0,1,3' -and $dragged -ceq '1사전:a1b2,2작업:c3d4,3작업:b2c3' -and (Get-WtTestHeads) -ceq $dragged -and $handles -ceq 'Visible|a1b2|Visible|1|여기에 단계 추가|Collapsed' -and $gripHit.Ok) "$drops / $dragged / $handles / $($gripHit.Path)"
    # 우클릭 메뉴 · 구간 · 명령 · 빈칸
    $menuText = {
        param($key, $hit)
        $m = [System.Windows.Controls.ContextMenu]::new()
        & $docMod { param($m, $c, $h, $id) Add-WtPlanMenuItems $m $(if ($c) { $script:doc.Cells[$c] }) $h $id } $m $key $hit $(if ($key -and $key.Contains('/')) { $key.Split('/')[0] } else { '' })
        $m
    }
    $m1 = & $menuText 'b2c3/body' @{ Line = 1; Offset = 0; Kind = 'blank'; Start = 21; Length = 5 }
    $m1Text = @($m1.Items | ForEach-Object { if ($_ -is [System.Windows.Controls.MenuItem]) { "$($_.Header)$(if (-not $_.IsEnabled) { '(끔)' })" } else { '-' } }) -join ','
    $m2 = & $menuText 'reason' $null
    Assert-WtTest 'WPF 단계 우클릭: 명령 ↔ 글 · 빈칸 ↔ 현장 빈칸 ─ 위 · 아래에 추가 ─ 위로 · 아래로 · 구간 ─ 삭제, 할 것이 없는 칸은 메뉴가 없다' (
        $m1Text -ceq '명령으로,현장 빈칸으로,-,위에 단계 추가,아래에 단계 추가,-,위로,아래로(끔),구간,-,삭제' -and -not $m2.Items.Count) $m1Text
    $raw = (Get-WtTestPlan).steps[2].lines[0].text
    & $mod { param($r) Invoke-WtPlanAct 'blank' @{ Key = 'b2c3/body'; Line = 1; Start = $r.IndexOf('['); Length = 5; To = '{현장}' } } $raw
    $blank1 = (Get-WtTestSaved $main.id).steps[2].lines[0].text
    & $mod { Invoke-WtPlanAct 'command' @{ Key = 'b2c3/body'; Line = 0; Command = $true } }
    $cmd1 = (Get-WtTestSaved $main.id).steps[2].lines[0].command
    & $mod { Invoke-WtPlanAct 'command' @{ Key = 'b2c3/body'; Line = 0; Command = $false } }
    $cmd2 = $null -eq (Get-WtTestSaved $main.id).steps[2].lines[0].PSObject.Properties['command']
    & $mod { Invoke-WtPlanAct 'phase' @('b2c3', '사후') }; & $mod { Invoke-WtPlanAct 'kind' '기타' }; Sync-WtTestView 1
    $kindState = "$((Get-WtTestSaved $main.id).fields.kind)|$($doc.Cells['kindText'].Slot.Visibility)|$($doc.Kinds[2].IsChecked)"
    & $mod { Invoke-WtPlanAct 'kind' '' }
    Assert-WtTest 'WPF 단계: 현장 빈칸으로 · 명령으로 · 글로(자동과 같아지면 표시를 지움) · 구간 · 작업 구분(기타면 내용 칸)' (
        $blank1.Contains('{현장}') -and -not $blank1.Contains('[') -and $cmd1 -eq $true -and $cmd2 -and (Get-WtTestSaved $main.id).steps[2].phase -ceq '사후' -and $kindState -ceq '기타|Visible|True' -and $doc.Cells['kindText'].Slot.Visibility -eq 'Collapsed') "$blank1 / $cmd1 / $cmd2 / $kindState"
    # 고치는 칸의 우클릭: 열린 채로 명령 표시 · 빈칸
    [void](Open-WtTestCell 'c3d4/body'); (Get-WtTestBox).Text = "패치 적용`r`n한글 줄 [   ]`r`nls -l"; (Get-WtTestBox).CaretIndex = "패치 적용`r`n한글 줄 [".Length
    & $docMod { Update-WtPlanBoxMenu $script:doc.Edit }
    $boxMenu = @($doc.Edit.Menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { "$($_.Header)$([int]$_.IsEnabled)" }) -join ','
    & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'command' }
    $openText = (Get-WtTestBox).Text
    & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'site' }
    Close-WtTestCell
    $line = (Get-WtTestSaved $main.id).steps[1].lines
    Assert-WtTest 'WPF 고치는 칸의 우클릭: 명령으로는 열린 글을 건드리지 않고 저장에만 남고, 현장 빈칸으로는 그 빈칸을 바꾼다' (
        $boxMenu -match '^명령으로1,글로0,현장 빈칸으로1,빈칸으로0,잘라내기0,복사0,붙여넣기\d,모두 선택1$' -and $openText -ceq "패치 적용`r`n한글 줄 [   ]`r`nls -l" -and $line[0].text -ceq '한글 줄 {현장}' -and $null -eq $line[1].PSObject.Properties['command']) "$boxMenu / $($line[0].text)"
    # 칸 밖의 키: 번호 칸에서 Alt+아래 · Delete, 그 줄의 칸에서 Alt+위, F2
    [void]$doc.Rows['a1b2'].No.Focus()
    $altKey = & $docMod { param($s) Invoke-WtPlanDocKey ([System.Windows.Input.Key]::Down) $null ([System.Windows.Input.ModifierKeys]::Alt) $s } $doc.Rows['a1b2'].No; Sync-WtTestView 1
    $k1 = Get-WtTestHeads
    $focusKept = $doc.Rows['a1b2'].No.IsKeyboardFocused
    $altUp = & $docMod { param($s) Invoke-WtPlanDocKey ([System.Windows.Input.Key]::Up) $null ([System.Windows.Input.ModifierKeys]::Alt) $s } $doc.Cells['a1b2/body'].Button
    $delCell = & $docMod { param($s) Invoke-WtPlanDocKey ([System.Windows.Input.Key]::Delete) $null ([System.Windows.Input.ModifierKeys]::None) $s } $doc.Cells['a1b2/body'].Button
    $k2 = Get-WtTestHeads
    $delNo = & $docMod { param($s) Invoke-WtPlanDocKey ([System.Windows.Input.Key]::Delete) $null ([System.Windows.Input.ModifierKeys]::None) $s } $doc.Rows['c3d4'].No
    $k3 = @((Get-WtTestPlan).steps).Count
    & $mod { Undo-WtPlanNotice }
    $f2 = & $docMod { param($s) Invoke-WtPlanDocKey ([System.Windows.Input.Key]::F2) $null ([System.Windows.Input.ModifierKeys]::None) $s } $doc.Cells['reason'].Button
    $f2Key = $doc.Edit.Cell.Key; Close-WtTestCell
    Assert-WtTest 'WPF 단계 키: Alt+위 · 아래로 옮기고(포커스 유지), Delete는 번호 칸에서만 지우고, F2는 칸을 연다' (
        $altKey -and $k1 -ceq '1작업:c3d4,2사전:a1b2,3사후:b2c3' -and $focusKept -and $altUp -and -not $delCell -and $k2 -ceq '1사전:a1b2,2작업:c3d4,3사후:b2c3' -and $delNo -and $k3 -eq 2 -and @((Get-WtTestPlan).steps).Count -eq 3 -and $f2 -and $f2Key -ceq 'reason') "$k1 / $focusKept / $k2 / $k3 / $f2Key"
    # 목차에서 옮기기 · 가기
    & $sideMod { $script:side.Tabs['steps'].IsChecked = $true }; Sync-WtTestView
    $outline = @(& $sideMod { $script:side.Items } | ForEach-Object { if ($_.IsHead) { "[$($_.Title)]" } else { "$($_.Number) $($_.Title)" } }) -join ','
    & $sideMod { $script:side.Drag = @{ Id = 'b2c3'; Edge = -1 }; Move-WtPlanOutlineDrag 0; Stop-WtPlanOutlineDrag }; Sync-WtTestView 1
    $outDrag = Get-WtTestHeads
    $outKey = & $sideMod { Set-WtPlanOutlineCurrent 'b2c3'; Invoke-WtPlanOutlineKey ([System.Windows.Input.Key]::Down) $null ([System.Windows.Input.ModifierKeys]::Alt) }; Sync-WtTestView 1
    $outKeyHeads = Get-WtTestHeads
    & $sideMod { Invoke-WtPlanSideOn 'Go' 'c3d4' }; Sync-WtTestView 1
    $went = & $sideMod { $script:side.List.SelectedItem.Id }
    Assert-WtTest 'WPF 단계 목차: 구간마다 묶어 보이고, 끌기 · Alt+아래로 순서를 바꾸고, 누르면 그 단계로 간다' (
        $outline -ceq '[사전],1 설정 백업,[작업],2 패치 적용,[사후],3 서비스 정지' -and $outDrag -ceq '1사후:b2c3,2사전:a1b2,3작업:c3d4' -and $outKey -and $outKeyHeads -ceq '1사전:a1b2,2사후:b2c3,3작업:c3d4' -and $went -ceq 'c3d4' -and $doc.Rows['c3d4'].No.IsKeyboardFocused) "$outline / $outDrag / $outKeyHeads / $went"
    & $sideMod { $script:side.Tabs['checks'].IsChecked = $true }
    Assert-WtTest 'WPF 작업계획서: 단계를 다루는 동안 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')

    # ---- 확인 ----------------------------------------------------------------------------------------
    $bad = New-WtTestPlan '확인 시험' '2026-12-04' @(
        (New-WtTestStep 'a1b2' '사전' '백업' @('tar czpf /tmp/cfg_20261120.tar.gz /etc', '2026-11-20 확인', '{단계:zzzz} 참조', '{9단계} 글로 친 번호'))
        (New-WtTestStep 'b2c3' '작업' '작업' @('1단계 확인', '재기동 → 확인', '{작업일} (목)', '[   ]'))
    )
    $bad.copiedFrom = [pscustomobject]@{ id = 'x'; dates = @('2026-11-20') }
    $bad.fields.dept = '[   ]'
    [void](New-WtTestStore 'workplan-check' @($bad))
    $view = Open-WtTestView
    $doc = Get-WtTestDoc
    function Get-WtTestChecks { @(& $sideMod { $script:side.Checks.Children } | ForEach-Object {
                if ($_ -is [System.Windows.Controls.DockPanel]) { "$($_.Children[2].Text)=$($_.Children[1].Text)" }
                elseif ($_ -is [System.Windows.Controls.Grid]) { "- $($_.FindName('Place').Text):$($_.FindName('Text').Text)" }
                elseif ($_ -is [System.Windows.Controls.Button]) { "<$($_.Content)>" } elseif ($_ -is [System.Windows.Controls.TextBlock]) { $_.Text } }) -join "`n" }
    $checks = Get-WtTestChecks
    $wantChecks = @('12월 4일 금요일=5일 뒤', '요일=1', '- 2단계:2026-12-04 (목)', '지난 계획서 날짜=2', '- 1단계:cfg_20261120.tar.gz', '- 1단계:2026-11-20 확인', '<모두 작업 일자로>', '단계 참조=2', '- 1단계:[없는 단계] 참조', '- 1단계:{9단계} 글로 친 번호',
        '글로 적은 단계 번호=1', '- 2단계:1단계 확인', '<모두 잇기>', '빈칸=2', '- 기본:요청 부서', '- 2단계:[   ]', '쓰지 않는 기호=1', '- 2단계:재기동 → 확인') -join "`n"
    Assert-WtTest 'WPF 확인: 작업 일자 줄 → 걸린 확인(자리와 글) → 한꺼번에 바꾸는 단추, 건수' ($checks -ceq $wantChecks -and (& $sideMod { $script:side.Counts['checks'].Text }) -ceq '9') $checks
    $badRuns = @(Get-WtTestRuns 'a1b2/body' | Where-Object { $_.Back -ceq (& $brush 'B.Status.Error.Bg') } | ForEach-Object Text) -join ','
    $badDay = @(Get-WtTestRuns 'b2c3/body' | Where-Object { $_.Back -ceq (& $brush 'B.Status.Error.Bg') } | ForEach-Object Text) -join ','
    Assert-WtTest 'WPF 확인: 지난 계획서 날짜 · 없는 단계 · 틀린 요일은 문서에서 오류 바탕이다' ($badRuns -ceq '20261120,2026-11-20,[없는 단계],{9단계}' -and $badDay -ceq '(목)') "$badRuns / $badDay"
    # 누르면 그 자리로 가서 칸을 열고 걸린 글을 고른다
    $rowsNow = & $sideMod { $script:side.Rows }
    $pick = { param($i) Invoke-WtTestClick (& $sideMod { param($n) $script:side.Rows[$n].Button } $i); Sync-WtTestView 1; "$($doc.Edit.Cell.Key)|$($doc.Edit.Box.SelectedText)" }
    $c1 = & $pick 1; $c2 = & $pick 3; $c3 = & $pick 6
    Close-WtTestCell
    Assert-WtTest 'WPF 확인 누르기: 그 칸을 열고 걸린 글(자리표는 고치는 글)을 골라 둔다' ($c1 -ceq 'a1b2/body|20261120' -and $c2 -ceq 'a1b2/body|{없는 단계:zzzz}' -and $c3 -ceq 'dept|[   ]') "$c1 / $c2 / $c3"
    # 괜찮음
    $allowRow = @($rowsNow | Where-Object { $_.Issue.Check -ceq '쓰지 않는 기호' })[0]
    $noAllow = @($rowsNow | Where-Object { $_.Issue.Check -ceq '빈칸' -and $_.Allow }).Count
    $hidden = $allowRow.Allow.Opacity
    Invoke-WtTestClick $allowRow.Allow
    $afterAllow = (Get-WtTestChecks) -match '쓰지 않는 기호'
    $allowed = (Get-WtTestSaved $bad.id).allowed
    $allowNotice = Get-WtTestNotice
    & $mod { Undo-WtPlanNotice; Invoke-WtPlanCheck }
    $backAllow = (Get-WtTestChecks) -match '쓰지 않는 기호'
    Assert-WtTest 'WPF 괜찮음: 받는 확인에만 있고(평소 숨김) 누르면 넘어가 저장되며, 실행 취소할 수 있다' (-not $noAllow -and $hidden -eq 0 -and $allowRow.Button.ContextMenu.Items[0].Header -ceq '괜찮음' -and -not $afterAllow -and @($allowed).Count -eq 1 -and $allowNotice -ceq '괜찮음으로 넘겼습니다.' -and $backAllow) "$noAllow / $hidden / $allowNotice"
    # 한꺼번에 바꾸기. 열린 칸의 글도 먼저 넣는다
    [void](Open-WtTestCell 'a1b2/body'); $box = Get-WtTestBox; $box.AppendText("`r`n2026.11.20 덧붙임")
    & $mod { Convert-WtPlanCheck '지난 계획서 날짜' }
    $conv = @((Get-WtTestSaved $bad.id).steps[0].lines.text) -join '|'
    $convNotice = Get-WtTestNotice
    & $mod { Convert-WtPlanCheck '글로 적은 단계 번호' }
    $conv2 = (Get-WtTestSaved $bad.id).steps[1].lines[0].text
    & $mod { [void](Invoke-WtPlanUndo $script:undo $script:redo) }
    Assert-WtTest 'WPF 모두 바꾸기: 열린 칸의 글을 먼저 넣고 모두 작업 일자로 · 모두 잇기를 하며, 한 번에 실행 취소한다' (
        $conv -ceq 'tar czpf /tmp/cfg_{작업일8}.tar.gz /etc|{작업일} 확인|{단계:zzzz} 참조|{9단계} 글로 친 번호|{작업일} 덧붙임' -and $convNotice -ceq '3곳을 작업 일자로 바꿨습니다.' -and $conv2 -ceq '{단계:a1b2} 확인' -and (Get-WtTestPlan).steps[1].lines[0].text -ceq '1단계 확인') "$conv / $convNotice / $conv2"
    # 치는 동안은 고치는 단계만 다시 본다. 결과는 전체를 본 것과 같다
    [void](Open-WtTestCell 'b2c3/body'); (Get-WtTestBox).Text = "작업`r`n3단계 ·`r`n[   ] [   ]"
    & $mod { [void]$script:checkScopes.Add('b2c3'); $script:checkAll = $false; Invoke-WtPlanCheck }
    $scopedKeys = @(& $mod { $script:issues } | ForEach-Object { "$($_.Check)/$($_.Step)/$($_.Field)/$($_.Line)/$($_.Start)" }) -join ';'
    Close-WtTestCell
    $allKeys = @(Find-WtWorkplanIssues (Get-WtTestPlan) -Today $today | ForEach-Object { "$($_.Check)/$($_.Step)/$($_.Field)/$($_.Line)/$($_.Start)" }) -join ';'
    Assert-WtTest 'WPF 확인: 치는 동안 고치는 단계만 다시 본 결과가 전체를 본 것과 차례까지 같다' ($scopedKeys -ceq $allKeys) "$scopedKeys // $allKeys"
    # 쉬는 날 · 깨끗한 줄 · 만든 파일
    Set-WtTestCell 'date' '2026-12-05'; & $mod { $script:checkAll = $true; Invoke-WtPlanCheck }
    $weekend = (Get-WtTestChecks).Split("`n")[0..1] -join '|'
    Assert-WtTest 'WPF 확인: 쉬는 날이면 작업 일자 줄 아래에 이유를 보인다' ($weekend -ceq '12월 5일 토요일=6일 뒤|- 기본:작업 일자가 쉬는 날입니다.') $weekend

    # ---- 저장 실패 · 바깥에서 바뀐 파일 ------------------------------------------------------------------
    $a = New-WtTestPlan '가' '2026-12-04' (Get-WtTestSteps); $b = New-WtTestPlan '나' '2026-12-05' (Get-WtTestSteps)
    [void](New-WtTestStore 'workplan-save' @($a, $b))
    Set-WtSetting 'workplan.last' $a.id
    $view = Open-WtTestView
    $doc = Get-WtTestDoc
    & $mod { $script:testFail = $true; function script:Save-WtWorkplan { if ($script:testFail) { throw '가짜 저장 실패' }; WorkplanData\Save-WtWorkplan @args } }
    Set-WtTestCell 'reason' '저장하지 못한 글'
    $failState = "$(Get-WtTestStatus)|$((Get-WtTestPlan).fields.reason)|$(Get-WtTestCellText 'reason')|$(& $mod { $script:ui.Status.ToolTip -like '*가짜 저장 실패*' })"
    $pendingFail = & $addon.SavePending
    & $mod { param($id) Open-WtPlanItem $id } $b.id; Sync-WtTestView
    $moved = "$((Get-WtTestPlan).title)|$(Get-WtTestStatus)"
    $pendingAway = & $addon.SavePending
    & $mod { param($id) Open-WtPlanItem $id } $a.id; Sync-WtTestView
    $backText = "$(Get-WtTestCellText 'reason')|$(Get-WtTestStatus)"
    & $mod { $script:testFail = $false }
    $retry = & $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) }
    $okState = "$(Get-WtTestSaved $a.id | ForEach-Object { $_.fields.reason })|$(& $addon.SavePending)"; Wait-WtTestWrites; Sync-WtTestView
    Assert-WtTest 'WPF 저장 실패: 화면에 알리고 글은 남으며(떠나기 전 저장 확인은 실패), 다른 계획서에 다녀와도 남고, Ctrl+S로 다시 저장한다' (
        $failState -ceq '저장하지 못했습니다|저장하지 못한 글|저장하지 못한 글|True' -and $pendingFail -is [hashtable] -and -not $pendingFail.Saved -and $pendingFail.Title -ceq '작업계획서' -and $moved -match '^나\|' -and $pendingAway -is [hashtable] -and
        $backText -ceq '저장하지 못한 글|저장하지 못했습니다' -and $retry -and $okState -ceq '저장하지 못한 글|True') "$failState / $moved / $backText / $okState / $(& $mod { $script:saveError + [string]$script:held.Count + [string]$script:dirty })"
    # 저장 통로의 늦은 실패: 앱이 내용을 가지고 있고 화면에 보인다
    $storage = Get-Module Storage
    & $storage { $script:realJob = $script:writeJob; $script:writeJob = { param($p, $json, [bool]$fingerprint = $true) throw '가짜 디스크 실패' }; function script:Show-WtMessage { } }
    Set-WtTestCell 'reason' '늦게 실패할 글'
    Wait-WtTestWrites; Sync-WtTestView
    $lateState = Get-WtTestStatus
    & $storage { $script:writeJob = $script:realJob }
    [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
    Wait-WtTestWrites; Sync-WtTestView
    Assert-WtTest 'WPF 저장 실패: 늦게 실패하면 저장하지 못했습니다로 보이고 Ctrl+S로 그 내용을 다시 쓴다' ($lateState -ceq '저장하지 못했습니다' -and (Get-WtTestSaved $a.id).fields.reason -ceq '늦게 실패할 글' -and (Get-WtTestStatus) -ceq '저장됨') "$lateState / $(Get-WtTestStatus)"
    # 바깥에서 다른 칸을 바꿈: 합친다
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $a.id) { $x.fields.impact = '바깥 글'; $x.steps[2].title = '바깥 이름'; $x.rev = 9 }; $x } }
    Set-WtTestCell 'prepare' '내 글'
    $saved = Get-WtTestSaved $a.id
    Assert-WtTest 'WPF 바깥에서 바뀐 파일: 다른 칸이면 합쳐 저장하고 화면에도 보인다' ($saved.fields.impact -ceq '바깥 글' -and $saved.steps[2].title -ceq '바깥 이름' -and $saved.fields.prepare -ceq '내 글' -and $saved.rev -eq 10 -and (Get-WtTestCellText 'impact') -ceq '바깥 글' -and (Get-WtTestCellText 'c3d4/body').StartsWith('바깥 이름') -and -not (Get-WtTestNotice)) "$($saved.fields.impact) $($saved.rev) $(Get-WtTestNotice)"
    # 같은 칸: 내 글을 지키고 알린다 (고치는 중에 바뀐 것)
    [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '내가 친 글'
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $a.id) { $x.fields.reason = '바깥이 친 글'; $x.fields.notify = '바깥 통보' }; $x } }
    & $mod { Save-WtPlanDraft }
    $openKept = "$($null -ne $doc.Edit)|$((Get-WtTestBox).Text)"
    Close-WtTestCell
    $saved = Get-WtTestSaved $a.id
    Assert-WtTest 'WPF 바깥에서 바뀐 파일: 같은 칸이면 내 글을 지키고 알리며 열린 칸은 그대로다' ($openKept -ceq 'True|내가 친 글' -and $saved.fields.reason -ceq '내가 친 글' -and $saved.fields.notify -ceq '바깥 통보' -and (Get-WtTestNotice) -match '작업 이유') "$openKept / $(Get-WtTestNotice)"
    # 고치지 않고 연 칸의 글은 바깥 글을 덮지 않는다
    [void](Open-WtTestCell 'criteria')
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $a.id) { $x.fields.criteria = '바깥 기준' }; $x } }
    Set-WtTestCell 'deadline' '20:00'
    Assert-WtTest 'WPF 바깥에서 바뀐 파일: 열어만 본 칸이 바깥에서 고친 글을 덮지 않는다' ((Get-WtTestSaved $a.id).fields.criteria -ceq '바깥 기준' -and (Get-WtTestCellText 'criteria') -ceq '바깥 기준')
    # 탭에 다시 들어올 때
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $a.id) { $x.title = '바깥 제목' }; $x } }
    [void](& $addon.Refresh $view)
    Assert-WtTest 'WPF 바깥에서 바뀐 파일: 탭에 다시 들어오면 바뀐 글을 보인다' ((Get-WtTestCellText 'title') -ceq '바깥 제목' -and (Get-WtTestRowsText) -match '바깥 제목')
    # 바깥에서 지움: 고친 것이 있으면 되살리고, 없으면 닫는다
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $a.id) { $x.deleted = '2026-11-29T10:00:00+09:00' }; $x } }
    Set-WtTestCell 'reason' '지운 뒤에 친 글'
    $saved = Get-WtTestSaved $a.id
    $revived = "$($null -eq $saved.deleted)|$($saved.fields.reason)|$(Get-WtTestNotice)"
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $a.id) { [pscustomobject]@{ id = $a.id; deleted = '2026-01-01T10:00:00+09:00' } } else { $x } } }
    Set-WtTestCell 'reason' '빈 껍데기만 남은 뒤'
    $newOne = @(Get-WtTestFile | Where-Object { $_.fields.reason -ceq '빈 껍데기만 남은 뒤' })
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $newOne[0].id) { $x.deleted = '2026-11-29T10:00:00+09:00' }; $x } }
    [void](& $addon.Refresh $view)
    Assert-WtTest 'WPF 바깥에서 지운 계획서: 친 글이 있으면 되살려(내용이 비었으면 새로) 저장하고, 고친 것이 없으면 목록에서 빠진다' (
        $revived -ceq 'True|지운 뒤에 친 글|다른 곳에서 삭제한 계획서라 되살려 저장했습니다.' -and $newOne.Count -eq 1 -and $newOne[0].id -cne $a.id -and $newOne[0].title -ceq '바깥 제목' -and -not (Get-WtTestRowsText).Contains('바깥 제목')) "$revived / $($newOne.Count)"
    # 읽을 수 없게 깨진 파일: 덮어쓰지 않고 글을 지킨다
    & $mod { param($id) Open-WtPlanItem $id } $b.id; Sync-WtTestView; & $docMod { Complete-WtPlanBuild }
    Wait-WtTestWrites
    $path = Get-WtStorePath 'workplans'
    $good = [System.IO.File]::ReadAllText($path)
    [System.IO.File]::WriteAllText($path, '{ 깨짐')
    Set-WtTestCell 'reason' '깨진 동안 친 글'
    $broken = "$(Get-WtTestStatus)|$([System.IO.File]::ReadAllText($path))|$((Get-WtTestPlan).fields.reason)"
    [System.IO.File]::WriteAllText($path, $good)
    [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
    Assert-WtTest 'WPF 깨진 파일: 덮어쓰지 않고 글을 지키며, 파일이 돌아오면 Ctrl+S로 저장한다' ($broken -ceq '저장하지 못했습니다|{ 깨짐|깨진 동안 친 글' -and (Get-WtTestSaved $b.id).fields.reason -ceq '깨진 동안 친 글') $broken

    # ---- 열린 칸을 둔 채 떠나기 ---------------------------------------------------------------------------
    [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '다른 모듈로 옮기기 전'
    $ok = & $addon.SavePending
    $leave1 = "$ok|$($null -eq $doc.Edit)|$((Get-WtTestSaved $b.id).fields.reason)"
    [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '트레이로 숨기기 전'
    & $mod { Save-WtPlanDraft }   # 숨김(IsVisibleChanged) · 창이 뒤로 감(포커스 없음)이 부르는 것
    $leave2 = "$($null -ne $doc.Edit)|$((Get-WtTestSaved $b.id).fields.reason)"
    Close-WtTestCell; [void](& $docMod { Open-WtPlanCell 'reason' -NoFocus })   # 포커스가 없는 열린 칸도 (포커스를 잃는 길이 아니라 숨는 길로)
    (Get-WtTestBox).Text = '화면에서 빠지기 전'
    $k = $hosts[$hosts.Count - 1]; $k.Root.Visibility = 'Collapsed'; Sync-WtTestView 1; $k.Root.Visibility = 'Visible'; Sync-WtTestView 1
    $leave3 = (Get-WtTestSaved $b.id).fields.reason
    (Get-WtTestBox).Text = '계획서를 바꾸기 전'
    & $mod { New-WtPlanItem }
    $leave4 = (Get-WtTestSaved $b.id).fields.reason
    $newPlan = Get-WtTestPlan
    (Get-WtTestBox).Text = '새 계획서 제목'
    [void](& $mod { Stop-WtPlan })
    $leave5 = & $addon.SavePending
    Assert-WtTest 'WPF 떠나기: 모듈 · 탭을 옮길 때 · 트레이로 숨길 때 · 화면에서 빠질 때 · 계획서를 바꿀 때 · 끝낼 때 열린 칸의 글이 파일에 있다' (
        $leave1 -ceq 'True|True|다른 모듈로 옮기기 전' -and $leave2 -ceq 'True|트레이로 숨기기 전' -and $leave3 -ceq '화면에서 빠지기 전' -and $leave4 -ceq '계획서를 바꾸기 전' -and $leave5 -eq $true -and (Get-WtTestSaved $newPlan.id).title -ceq '새 계획서 제목') "$leave1 / $leave2 / $leave3 / $leave4 / $leave5"
    Assert-WtTest 'WPF 새 계획서: 작성자 · 담당은 가장 최근에 고친 계획서의 것이고 제목 칸부터 연다' ($newPlan.fields.author -ceq '홍길동' -and $newPlan.fields.owner -ceq '김철수' -and $newPlan.title -ceq '' -and $null -eq $newPlan.date)
    # 셸이 창을 옮기며 화면에 남아 있는 동안: 포커스가 다른 칸 밖 요소로 가면 닫고, 포커스가 없어지면(창이 뒤로 감) 열어 둔 채 저장
    [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '창이 뒤로 감'
    & $docMod { Invoke-WtPlanBoxLeave $script:doc.Edit $null }
    $away = "$($null -ne $doc.Edit)|$((Get-WtTestSaved $newPlan.id).fields.reason)"
    (Get-WtTestBox).Text = '다른 곳을 누름'
    & $docMod { Invoke-WtPlanBoxLeave $script:doc.Edit $script:doc.Cells['title'].Button }
    $away += "|$($null -eq $doc.Edit)|$((Get-WtTestSaved $newPlan.id).fields.reason)"
    Assert-WtTest 'WPF 포커스: 창이 뒤로 가면 칸을 열어 둔 채 저장하고, 다른 곳으로 가면 닫고 저장한다' ($away -ceq 'True|창이 뒤로 감|True|다른 곳을 누름') $away
    # 끝내기 전 묻기: 못 읽은 작업 일자만
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '모레'
    $ask1 = & $addon.ConfirmExit.Pending
    & $mod { $script:testChoice = 'fix'; $script:testAsked = @(); function script:Read-WtPlanDateChoice { param($Title, $Text) $script:testAsked += "$Title/$Text"; $script:testChoice } }
    $ask2 = & $addon.ConfirmExit.Confirm
    $ask3 = "$($doc.Edit.Cell.Key)|$((Get-WtTestBox).Text)"
    & $mod { $script:testChoice = 'drop' }
    $ask4 = & $addon.ConfirmExit.Confirm
    $ask5 = & $addon.ConfirmExit.Pending
    Assert-WtTest 'WPF 끝내기 묻기: 날짜로 읽지 못한 글이 있으면 묻고, 고치기면 그 칸을 열고 끝내지 않으며, 버리면 끝낸다' ($ask1 -eq $true -and $ask2 -eq $false -and $ask3 -ceq 'date|모레' -and $ask4 -eq $true -and $ask5 -eq $false -and (& $mod { $script:testAsked -join ',' }) -match '새 계획서 제목/모레') "$ask1 $ask2 $ask3 $ask4 $ask5"

    # ---- 삭제 · 되살리기 · 복사 ---------------------------------------------------------------------------
    [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '지우기 직전에 친 글'
    $id = $newPlan.id
    & $mod { param($i) Remove-WtPlanItem $i } $id; Sync-WtTestView
    $gone = "$($null -ne (Get-WtTestSaved $id).deleted)|$((Get-WtTestRowsText).Contains('새 계획서 제목'))|$(Get-WtTestNotice)|$((Get-WtTestPlan).id -ceq $b.id)"
    & $mod { Undo-WtPlanNotice }; Sync-WtTestView
    $saved = Get-WtTestSaved $id
    $alive = "$($null -eq $saved.deleted)|$($saved.fields.reason)|$((Get-WtTestPlan).id -ceq $id)|$(Get-WtTestNotice)"
    Assert-WtTest 'WPF 삭제: 묻지 않고 지우고(옆 계획서를 보임) 실행 취소하면 지우기 직전에 친 글까지 돌아온다' ($gone -ceq "True|False|'새 계획서 제목' 삭제함|True" -and $alive -ceq 'True|지우기 직전에 친 글|True|') "$gone / $alive"
    & $mod { param($i) Open-WtPlanItem $i } $b.id; Sync-WtTestView
    [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '복사 직전에 친 글'
    & $mod { Copy-WtPlanItem $script:planId }; Sync-WtTestView
    $copy = Get-WtTestPlan
    Assert-WtTest 'WPF 복사해서 만들기: 열린 칸의 글까지 복사하고 작업 일자 칸부터 열며 지난 날짜를 기억한다' ($copy.id -cne $b.id -and $copy.fields.reason -ceq '복사 직전에 친 글' -and $null -eq $copy.date -and (@($copy.copiedFrom.dates) -join ',') -ceq '2026-12-05' -and $doc.Edit.Cell.Key -ceq 'date')
    Close-WtTestCell
    Assert-WtTest 'WPF 작업계획서: 저장 · 떠나기 · 삭제 동안 뜻밖의 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')
    # 항목 열기 (홈 바로 가기)
    & $addon.OnOpen @{ Key = "plan:$($b.id)" }; Sync-WtTestView
    Assert-WtTest 'WPF 항목 열기: 홈 바로 가기로 그 계획서를 연다' ((Get-WtTestPlan).id -ceq $b.id)

    # ---- 비어 있음 · 읽지 못한 파일 --------------------------------------------------------------------------
    [void](New-WtTestStore 'workplan-empty' @())
    Set-WtSetting 'workplan.last' ''
    $view = Open-WtTestView
    $newButton = & $mod { $script:ui.State.Content.Children[1] }
    [void]$newButton.Focus()
    $emptyState = & $mod { "$($script:ui.State.Visibility)|$($script:ui.State.Content.Children[0].Text)|$($script:ui.Head.Visibility)|$($script:ui.Side.Visibility)" }
    Invoke-WtTestClick $newButton; Sync-WtTestView
    $made = "$((Get-WtTestBox).IsKeyboardFocused)|$((Get-WtTestDoc).Edit.Cell.Key)|$(@(Get-WtTestFile).Count)|$(& $mod { $script:ui.State.Visibility })"
    Close-WtTestCell
    $test = New-WtTestData 'workplan-bad'; $tests.Add($test)
    [System.IO.File]::WriteAllText((Get-WtStorePath 'workplans'), '[]')
    $view = Open-WtTestView
    $badState = & $mod { "$($script:ui.State.Content.Children[0].Text)" }
    $retryButton = & $mod { $script:ui.State.Content.Children[1] }
    Assert-WtTest 'WPF 상태: 비어 있으면 한 줄과 빈 계획서 단추(누르면 제목 칸에 바로 칠 수 있음), 읽지 못한 파일은 이유와 다시 시도' (
        $emptyState -ceq 'Visible|작업계획서가 없습니다.|Collapsed|Collapsed' -and $made -ceq 'True|title|1|Collapsed' -and $badState -like '작업계획서를 읽지 못했습니다.*' -and $retryButton -is [System.Windows.Controls.Button]) "$emptyState / $made / $badState"
    [System.IO.File]::Delete((Get-WtStorePath 'workplans'))

    # ---- 큰 계획서 · 좁은 창 · 글자 크기 · 파스텔 ------------------------------------------------------------
    $big = New-WtTestPlan '큰 계획서' '2026-12-04' @(for ($i = 0; $i -lt 60; $i++) {
            New-WtTestStep ('a{0:x4}' -f $i) '작업' "단계 $i" @(for ($n = 0; $n -lt 10; $n++) { switch ($n % 5) { 0 { "설명 $n" } 1 { 'tar czpf /tmp/cfg_{작업일8}.tar.gz /etc' } 2 { "systemctl status app$n" } 3 { '비정상 시 {단계:a0000} 복구' } 4 { 'rpm -qa | sort' } } }) })
    [void](New-WtTestStore 'workplan-big' @($big))
    Set-WtSetting 'workplan.last' $big.id
    Close-WtTestView
    $view = New-WtTestView 'workflows'
    $params = [System.Windows.Interop.HwndSourceParameters]::new('Workplan view test'); $params.WindowStyle = 0; $params.Width = 1224; $params.Height = 736
    $source = [System.Windows.Interop.HwndSource]::new($params); $source.RootVisual = $view
    $hosts.Add(@{ Root = $view; Source = $source; W = 1224; H = 736 })
    [void](& $addon.Refresh $view); & $mod { Complete-WtPlanLoad }
    $doc = Get-WtTestDoc
    $firstBuilt = $doc.Built
    Sync-WtTestView 1
    $offset = 0
    $doc.Scroll.ScrollToVerticalOffset(300); Sync-WtTestView 1; $offset = $doc.Scroll.VerticalOffset
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($doc.Building -and $watch.ElapsedMilliseconds -lt 60000) { Sync-WtTestView 1 }
    $rowsBuilt = "$firstBuilt|$($doc.Built)|$($doc.Steps.Children.Count)|$($doc.Scroll.VerticalOffset -eq $offset)|$($null -ne $doc.Tail)"
    Assert-WtTest 'WPF 큰 계획서: 첫 화면은 여덟 단계만 바로 그리고 나머지를 나눠 그리며, 그동안 보던 자리가 튀지 않는다' ($rowsBuilt -ceq '8|60|61|True|True') $rowsBuilt
    foreach ($name in 'Save', 'Check', 'Notice', 'Day') { & $mod { param($n) $script:timers[$n].Stop(); $script:timers[$n].Interval = [TimeSpan]::FromHours(1) } $name }
    & $mod { Invoke-WtPlanCheck }
    [void](Open-WtTestCell 'a0010/body')
    $draws = $doc.Draws
    & $mod { $script:testFinds = 0; function script:Find-WtWorkplanIssues { $script:testFinds++; WorkplanData\Find-WtWorkplanIssues @args } }
    $box = Get-WtTestBox
    for ($i = 0; $i -lt 5; $i++) { $box.AppendText('가'); Sync-WtTestView 1 }
    $typed = "$($doc.Draws - $draws)|$(& $mod { $script:testFinds })"
    Close-WtTestCell
    $commit = $doc.Draws - $draws
    $draws = $doc.Draws
    & $mod { Invoke-WtPlanAct 'insert' 30 }; Close-WtTestCell
    $insertDraws = $doc.Draws - $draws
    Assert-WtTest 'WPF 큰 계획서: 글자를 칠 때는 아무 칸도 다시 그리지 않고 확인도 돌지 않으며, 칸을 닫으면 그 칸만, 끼우면 새 줄만 그린다' ($typed -ceq '0|0' -and $commit -eq 1 -and $insertDraws -le 4 -and (Get-WtTestCellText 'a003b/body').Contains('1단계')) "$typed / $commit / $insertDraws"
    Assert-WtTest 'WPF 큰 계획서: 60단계 600줄이 파일에 그대로 있다' (@((Get-WtTestSaved $big.id).steps).Count -eq 61 -and (Get-WtTestSaved $big.id).steps[16].lines[9].text -ceq 'rpm -qa | sort가가가가가')
    # 좁은 창 · 글자 크게: 문서가 옆으로 넘치지 않고, 오른쪽 카드는 레일로 접힌다
    $shell = Get-Module Shell
    $fits = @(foreach ($case in @(1280, 672, 'm'), @(1024, 640, 'm'), @(1024, 640, 'l'), @(1280, 800, 's')) {
            & $shell { param($w) $script:window = [pscustomobject]@{ ActualWidth = $w; Width = $w } } $case[0]
            Set-WtSetting 'ui.fontScale' $case[2]
            $view = Open-WtTestView ($case[0] - 56) ($case[1] - 64)
            $doc = Get-WtTestDoc
            $side = & $sideMod { $script:side.Root }
            $cut = @($doc.Cells.Values | Where-Object { $_.Kind -eq 'one' -and $_.Button.Content -is [System.Windows.Controls.TextBlock] -and $_.Button.Content.DesiredSize.Width -gt $_.Slot.ActualWidth + 1 }).Count
            $buttons = & $mod { @($script:ui.AddStep, $script:ui.Docx, $script:ui.More | Where-Object { $p = $_.TranslatePoint([System.Windows.Point]::new($_.ActualWidth, 0), $script:ui.Card); $p.X -gt $script:ui.Card.ActualWidth }).Count }
            "$($doc.Scroll.ScrollableWidth -eq 0 -and $doc.Flow.ActualWidth -le $doc.Scroll.ViewportWidth)|$cut|$buttons|$([Math]::Round($side.ActualWidth))"
        }) -join ' '
    # 다른 탭에 다녀와도 보던 자리가 그대로다. 실제 앱처럼 스타일은 화면 바깥(창)에만 있고, 화면이 떨어졌다 붙는다
    $view = Open-WtTestView
    $doc = Get-WtTestDoc
    $slot = [System.Windows.Controls.ContentControl]::new(); $slot.Focusable = $false
    $frame = [System.Windows.Controls.Border]::new(); $frame.Child = $slot
    foreach ($d in @($view.Resources.MergedDictionaries)) { [void]$view.Resources.MergedDictionaries.Remove($d); $frame.Resources.MergedDictionaries.Add($d) }
    $hosts[-1].Source.RootVisual = $frame; $hosts[-1].Root = $frame
    $slot.Content = $view; Sync-WtTestView
    $doc.Scroll.ScrollToVerticalOffset(240); Sync-WtTestView
    $kept = @(foreach ($n in 1, 2) {
            [void](Open-WtTestCell 'deadline'); Close-WtTestCell; $doc.Scroll.ScrollToVerticalOffset(240); Sync-WtTestView
            $slot.Content = [System.Windows.Controls.TextBlock]::new(); Sync-WtTestView
            [void](& (Get-WtAddon -Id 'workflows').Refresh $view); $slot.Content = $view; Sync-WtTestView
            $doc.Scroll.VerticalOffset
        }) -join ','
    Assert-WtTest 'WPF 작업계획서: 다른 탭에 다녀와도 문서의 보던 자리가 그대로다' ($kept -ceq '240,240') $kept
    # 좁은 창에서 겹쳐 열기: 카드가 레일 폭으로 잘리지 않고 문서 위에서 눌리며, 확인 줄을 누르면 접히고 접힘 설정은 그대로다
    & $shell { $script:window = [pscustomobject]@{ ActualWidth = 1024; Width = 1024 } }
    Set-WtSetting 'ui.fontScale' 'm'
    Set-WtSetting 'workplan.sideCollapsed' $false
    $view = Open-WtTestView 968 576
    $side = & $sideMod { $script:side.Root }
    $card = $side.FindName('Expanded')
    Invoke-WtTestClick $side.FindName('Open'); Sync-WtTestView
    $at = $card.TranslatePoint([System.Windows.Point]::new(20, 300), $view)
    $hit = $view.InputHitTest($at)
    $node = $hit; while ($node -and -not [object]::ReferenceEquals($node, $card)) { $node = [System.Windows.Media.VisualTreeHelper]::GetParent($node) }
    $over = "$($card.ActualWidth)|$($null -eq [System.Windows.Controls.Primitives.LayoutInformation]::GetLayoutClip($card))|$($null -ne $node)"
    & $mod { Open-WtPlanIssue ([pscustomobject]@{ Start = $null }) }; Sync-WtTestView
    $over += "|$($card.Visibility)|$((Get-WtTestDoc).Edit.Cell.Key)|$([bool](Get-WtSetting 'workplan.sideCollapsed'))"
    Close-WtTestCell
    Assert-WtTest 'WPF 좁은 창: 겹쳐 연 오른쪽 카드가 잘리지 않고 문서 위에서 눌리며, 확인 줄을 누르면 접히고 그 칸이 열린다 (접힘 설정은 그대로)' ($over -ceq '288|True|True|Collapsed|date|False') $over
    & $shell { $script:window = $null }
    Set-WtSetting 'ui.fontScale' 'm'
    Assert-WtTest 'WPF 좁은 창 · 글자 크기: 1280 × 672 · 1024 × 640에서 문서와 머리 단추가 넘치지 않고, 1200 미만이면 오른쪽 카드가 레일(28)이다' ($fits -ceq 'True|0|0|288 True|0|0|28 True|0|0|28 True|0|0|288') $fits
    $inkSame = @(foreach ($color in 'sky', 'black', 'yellow') { Set-WtSetting 'theme.color' $color; "$(& $brush 'Doc.StepName')|$(& $brush 'Doc.Line')" }) | Select-Object -Unique
    Set-WtSetting 'theme.color' 'sky'
    $hexes = @(foreach ($name in 'Workplan', 'WorkplanDoc', 'WorkplanSide') { [regex]::Matches([System.IO.File]::ReadAllText((Join-Path $PSScriptRoot "$name.psm1")), '#[0-9A-Fa-f]{6}|Consolas''|Malgun').Count })
    Assert-WtTest 'WPF 문서 색: 파스텔을 바꿔도 같고, 모듈 코드에 색 값 · 글꼴 이름이 없다' (@($inkSame).Count -eq 1 -and @($inkSame)[0] -ceq '#FF6EADFF|#FFA6A6A6' -and -not ($hexes | Where-Object { $_ })) "$inkSame / $hexes"
    Assert-WtTest 'WPF 작업계획서: 끝까지 뜻밖의 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')
} finally {
    foreach ($k in $hosts) { if ($k.Source) { $k.Source.RootVisual = $null; $k.Source.Dispose() } }
    if ($uiMod) { & $uiMod { if ($script:realMods) { Set-Item function:script:Get-WtKeyModifiers $script:realMods } } }
    & (Get-Module Shell) { $script:window = $null }
    foreach ($test in $tests) { Remove-WtTestData $test }
}
