<#
.SYNOPSIS
    작업계획서 화면을 임시 데이터로 검사한다: 목록 · 칸 고치기와 저장 · 자리표 바탕 · @ 메뉴 · 작업 일자 · 단계 다루기 · 확인 · 바깥에서 바뀐 파일 · 끝내기.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    화면은 업무 탭의 틀에 얹어 숨김 호스트(WindowStyle=0인 HwndSource)에 배치하고 창 · 팝업을 띄우지 않는다(팝업은 여는 함수를 바꿔 끼운다).
    실제 한글 입력기의 조합은 흉내 내지 못한다. 조합 이벤트(시작 · 갱신 · 확정)와 입력기가 가져간 키 · 우클릭 이벤트를 실제로 올려 그 뒤처리를 본다.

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
foreach ($file in 'Workplan', 'WorkplanData', 'WorkplanDoc', 'WorkplanDocx', 'WorkplanFind', 'WorkplanSide') { Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking }
$mod = Get-Module Workplan; $docMod = Get-Module WorkplanDoc; $sideMod = Get-Module WorkplanSide; $findMod = Get-Module WorkplanFind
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

    # 줄마다 든 것을 글을 따라 옮긴다: @(바뀐 자리, 지운 글자 수, 넣은 글, 결과의 줄)
    $moveBad = @(foreach ($case in @(4, 0, 'x', 'AA,BB,CC'), @(5, 0, "`n", 'AA,BB,-,CC'), @(3, 0, "`n", 'AA,-,BB,CC'), @(4, 0, "`n", 'AA,BB,-,CC'), @(3, 3, '', 'AA,CC'), @(2, 3, '', 'AA,CC'), @(5, 1, '', 'AA,BB'), @(3, 2, 'ZZ', 'AA,BB,CC'), @(0, 5, 'Z', 'AA,CC'),
                @(0, 0, "N`n", '-,AA,BB,CC'), @(8, 0, "`nN", 'AA,BB,CC,-'), @(3, 2, "1`n2`n3", 'AA,-,-,-,CC')) {
            $was = "AA`nBB`nCC"; $objects = @($was.Split("`n") | ForEach-Object { [pscustomobject]@{ text = $_ } })
            $next = Move-WtWorkplanEditObjects $objects $was $was.Remove($case[0], $case[1]).Insert($case[0], $case[2]) $case[0] $case[1] $case[2].Length
            $got = @($next | ForEach-Object { if ($_) { $_.text } else { '-' } }) -join ','
            if ($got -cne $case[3]) { "$($case[0..2] -join '/') $got" }
        })
    Assert-WtTest '고치는 글의 줄마다 든 것: 글자를 더하고 줄을 나누고 잇고 넣고 빼도 그 줄을 따라간다' (-not $moveBad.Count) ($moveBad -join ' · ')
    $editNow = ConvertTo-WtWorkplanEdit -Plan $base -Text '{단계:a1b2} {단계:c3d4}'
    $turned = Copy-WtItem $base; $turned.steps = @($turned.steps[2], $turned.steps[0])   # c3d4, a1b2 (b2c3은 없어짐)
    $movesNow = @(Get-WtWorkplanEditMoves $editNow '{1단계} {2단계} {3단계} {9단계} {없는 단계:a1b2} {작업일}' $turned | ForEach-Object { "$($_.Start)+$($_.Length)=$($_.Text)" }) -join ' '
    Assert-WtTest '고치는 글의 번호: 순서가 바뀌면 같은 단계의 새 번호, 없어진 단계는 없는 단계, 돌아온 단계는 번호로 바꾸고 없는 번호 · 다른 자리표는 그대로다' ($movesNow -ceq '0+5={2단계} 6+5={없는 단계:b2c3} 12+5={1단계} 24+12={2단계}') $movesNow
    $convPlan = New-WtTestPlan '바꾸기' '2026-12-04' @((New-WtTestStep 'a1b2' '작업' '하나' @('2026-12-04 확인', '1단계', '5단계', "`$20261204", 'x 2026-12-04 y')))
    $convPlan.title = '2026-12-04 제목'; $convPlan.steps[0].who = '2026-12-04'
    $convBad = @(foreach ($issue in (Find-WtWorkplanIssues $convPlan -Today $today)) { $want = [bool](Convert-WtWorkplanIssue $convPlan @($issue)).Changed; if ((Test-WtWorkplanConvert $convPlan @($issue)) -ne $want) { "$($issue.Check)/$($issue.Field)/$($issue.Match)" } })
    Assert-WtTest '한꺼번에 바꿀 것이 있는지: 계획서를 복사하지 않고 본 것이 실제로 바꾼 결과와 같다' (-not $convBad.Count -and (Test-WtWorkplanConvert $convPlan @(Find-WtWorkplanIssues $convPlan -Today $today))) ($convBad -join ' · ')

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
    foreach ($m in $docMod, $sideMod, $findMod, (Get-Module Workflows), $mod) { & $m { $script:testMods = [System.Windows.Input.ModifierKeys]::None; function script:Get-WtKeyModifiers { $script:testMods } } }
    function Set-WtTestMods([string]$Mods = 'None') { $value = [Enum]::Parse([System.Windows.Input.ModifierKeys], $Mods); foreach ($m in $docMod, $sideMod, $findMod, (Get-Module Workflows), $mod) { & $m { param($v) $script:testMods = $v } $value } }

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
        $stay -ceq 'True|없는 날짜입니다.|date' -and $kept -ceq '2026-09-04|12/45|없는 날짜입니다.' -and $pending -eq $true -and $again -ceq '12/45' -and $reopened -ceq '12/45' -and $dropped -ceq '2026-09-04 (금)|False') "$stay / $kept / $pending / $again / $reopened / $dropped"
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
    $m2 = & $menuText 'title' $null
    Assert-WtTest 'WPF 단계 우클릭: 명령 ↔ 글 · 빈칸 ↔ 현장 빈칸 ─ 위 · 아래에 추가 ─ 위로 · 아래로 · 구간 ─ 넣기 ─ 삭제, 할 것이 없는 칸은 메뉴가 없다' (
        $m1Text -ceq '명령으로,현장 빈칸으로,-,위에 단계 추가,아래에 단계 추가,-,위로,아래로(끔),구간,-,넣기,-,삭제' -and -not $m2.Items.Count) $m1Text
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
        $boxMenu -match '^넣기1,명령으로1,글로0,현장 빈칸으로1,빈칸으로0,잘라내기0,복사0,붙여넣기\d,모두 선택1$' -and $openText -ceq "패치 적용`r`n한글 줄 [   ]`r`nls -l" -and $line[0].text -ceq '한글 줄 {현장}' -and $null -eq $line[1].PSObject.Properties['command']) "$boxMenu / $($line[0].text)"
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
        $failState -ceq '저장하지 못했습니다|저장하지 못한 글|저장하지 못한 글|True' -and $pendingFail -is [hashtable] -and -not $pendingFail.Saved -and $pendingFail.Title -ceq '작업계획서 「가」' -and $moved -match '^나\|' -and $pendingAway -is [hashtable] -and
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
    $spot = $card.TranslatePoint([System.Windows.Point]::new(20, 300), $view)
    $hit = $view.InputHitTest($spot)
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

    # ---- 쉬었다 닫기 · 합치기 · 조합 · 메뉴: 타이머와 실제 라우팅 이벤트를 거친다 ------------------------------
    # 칸을 연 채 쉰 것: 글을 친 뒤 켜진 확인(300ms) · 저장(1초) 타이머가 실제로 돌 때까지 기다린다(간격만 줄인다)
    function Wait-WtTestRest([string[]]$Names = @('Check', 'Save')) {
        $ms = @{ Check = 15; Save = 45 }
        & $mod { param($n, $m) foreach ($x in $n) { $t = $script:timers[$x]; $on = $t.IsEnabled; $t.Stop(); $t.Interval = [TimeSpan]::FromMilliseconds($m[$x]); if ($on) { $t.Start() } } } $Names $ms
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        while ($clock.ElapsedMilliseconds -lt 5000 -and (& $mod { param($n) @($n | Where-Object { $script:timers[$_].IsEnabled }).Count } $Names)) { Start-Sleep -Milliseconds 10; Sync-WtTestView 1 }
        & $mod { param($n) foreach ($x in $n) { $t = $script:timers[$x]; $on = $t.IsEnabled; $t.Stop(); $t.Interval = [TimeSpan]::FromHours(1); if ($on) { $t.Start() } } } $Names
    }
    # 조합 이벤트 · 조합 중 키 · 우클릭(키보드) 이벤트를 실제로 올린다
    function Send-WtTestComposition([string]$Name, [string]$Text = '') {
        $b = Get-WtTestBox
        $c = [System.Windows.Input.TextComposition]::new([System.Windows.Input.InputManager]::Current, $b, $Text)
        if ($Name -cne 'PreviewTextInput') { [void][System.Windows.Input.TextComposition].GetProperty('CompositionText').GetSetMethod($true).Invoke($c, @($Text)) }
        $e = [System.Windows.Input.TextCompositionEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $c)
        $e.RoutedEvent = [System.Windows.Input.TextCompositionManager]::"${Name}Event"
        $b.RaiseEvent($e)
    }
    # 입력기가 가져간 키. 글자를 넣는 KeyDown은 올리지 않는다: 그 길의 줄바꿈은 실제 키보드의 Ctrl · Shift를 타므로 Add-WtTestImeBreak로 따로 넣는다
    function Send-WtTestImeKey([string]$Key) {
        $k = $hosts[$hosts.Count - 1]
        $e = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $k.Source, 0, [System.Windows.Input.Key]$Key)
        [void][System.Windows.Input.KeyEventArgs].GetMethod('MarkImeProcessed', [System.Reflection.BindingFlags]'NonPublic,Instance').Invoke($e, @())
        $e.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
        (Get-WtTestBox).RaiseEvent($e)
        $e.Handled
    }
    function Add-WtTestImeBreak { $b = Get-WtTestBox; $i = $b.CaretIndex; $b.Select($i, 0); $b.SelectedText = "`r`n"; $b.Select($i + 2, 0) }   # 입력기가 확정 뒤에 이어 넣은 줄바꿈
    function Send-WtTestMenu($Element, [double]$At = -1) {   # $At: 마우스로 연 자리(없으면 키보드)
        $e = [Activator]::CreateInstance([System.Windows.Controls.ContextMenuEventArgs], [System.Reflection.BindingFlags]'NonPublic,Instance', $null, [object[]]@($Element, $true, $At, $At), $null)
        $e.RoutedEvent = [System.Windows.Controls.ContextMenuService]::ContextMenuOpeningEvent
        $Element.RaiseEvent($e)
        $e.Handled
    }
    function Get-WtTestStored([string]$Key, $Id = $rest.id) {
        $p = Get-WtTestSaved $Id
        if ($Key -cin 'title', 'date') { return [string]$p.$Key }
        if (-not $Key.Contains('/')) { return [string]$p.fields.$Key }
        $sid, $part = $Key.Split('/')
        $s = @($p.steps | Where-Object id -CEQ $sid)[0]
        if ($part -ceq 'body') { return (@([string]$s.title) + @($s.lines | ForEach-Object text)) -join "`n" }
        [string]$s.$part
    }
    # 저장 통로가 다 쓴 뒤의 저장 표시
    function Get-WtTestSettled { Wait-WtTestWrites; Sync-WtTestView 1; Get-WtTestStatus }
    function Invoke-WtTestUndo { [void](& $mod { Invoke-WtPlanUndo $script:undo $script:redo }) }
    function Invoke-WtTestRedo { [void](& $mod { Invoke-WtPlanUndo $script:redo $script:undo }) }
    function Get-WtTestUndoCount { & $mod { $script:undo.Count } }
    function Get-WtTestRestPlan {
        $p = New-WtTestPlan '쉼 시험' '2026-12-04' @(
            (New-WtTestStep 'a1b2' '사전' '설정 백업' @('cfg_{작업일8}', '{작업일} (금) 확인', '{작업월일} {요일}'))
            (New-WtTestStep 'b2c3' '작업' '서비스 정지' @('systemctl status app', '비정상 시 {단계:a1b2} 복구') '18:00')
            (New-WtTestStep 'c3d4' '작업' '패치 적용' @('dnf update -y', '{단계:b2c3} 다시 확인')))
        $p.fields.vendor = '협력'
        $p
    }
    $rest = Get-WtTestRestPlan
    $other = New-WtTestPlan '다른 계획서' '2026-12-08'
    function Reset-WtTestRest {
        $script:restCount++
        [void](New-WtTestStore "workplan-rest$($script:restCount)" @($rest, $other))
        Set-WtSetting 'workplan.last' $rest.id
        & $mod { $script:testErrors.Clear() }
        [void](Open-WtTestView)
    }
    $script:restCount = 0
    & $mod { $script:testFail = $false; function script:Save-WtWorkplan { if ($script:testFail) { throw '가짜 저장 실패' }; WorkplanData\Save-WtWorkplan @args }
        $script:testMenus = 0; function script:Open-WtButtonMenu { param($Button) $script:testMenus++ } }

    # 칸 종류마다 쉬었다 닫기
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $restStates = @(foreach ($spec in @('title', '쉰 제목', '쉰 제목 둘'), @('reason', '쉰 이유 {작업일}', '쉰 이유 둘'), @('impact', "첫 줄`r`n둘째", "첫 줄`r`n둘째`r`n셋째"), @('number', 'C-1', 'C-12'), @('b2c3/time', '19:00', "19:00`r`n30분"), @('b2c3/who', "가`r`n나", '다'), @('b2c3/body', "서비스 멈춤`r`nsystemctl stop app", "서비스 멈춤`r`nsystemctl stop app`r`n{1단계} 확인")) {
            $key, $one, $two = $spec
            $was = Get-WtTestStored $key
            $want = { param($t) $t.Replace("`r`n", "`n").Replace('{1단계}', '{단계:a1b2}') }
            $n = Get-WtTestUndoCount
            # 가: 쉬었다 닫기 → 저장, 실행 취소 한 단위
            [void](Open-WtTestCell $key); (Get-WtTestBox).Text = $one; Wait-WtTestRest
            $open = (Get-WtTestStored $key) -ceq (& $want $one)
            [void](Send-WtTestKey 'Return' 'Control'); Sync-WtTestView 1
            $a = "$open$($null -eq $doc.Edit)$((Get-WtTestStored $key) -ceq (& $want $one))$((Get-WtTestUndoCount) - $n)$(Get-WtTestSettled)"
            Invoke-WtTestUndo; $a += (Get-WtTestStored $key) -ceq $was
            Invoke-WtTestRedo; $a += (Get-WtTestStored $key) -ceq (& $want $one)
            Invoke-WtTestUndo
            # 나: 쉬었다 더 치고 닫기 → 마지막 글, 실행 취소는 열 때로
            [void](Open-WtTestCell $key); (Get-WtTestBox).Text = $one; Wait-WtTestRest; (Get-WtTestBox).Text = $two; Close-WtTestCell
            $b = "$((Get-WtTestStored $key) -ceq (& $want $two))"
            Invoke-WtTestUndo; $b += (Get-WtTestStored $key) -ceq $was
            # 다: 쉬었다 Esc → 열 때 글, 실행 취소로 되찾기
            [void](Open-WtTestCell $key); (Get-WtTestBox).Text = $one; Wait-WtTestRest; [void](Send-WtTestKey 'Escape')
            $c = "$((Get-WtTestStored $key) -ceq $was)"
            Invoke-WtTestUndo; $c += (Get-WtTestStored $key) -ceq (& $want $one)
            Invoke-WtTestRedo; $c += (Get-WtTestStored $key) -ceq $was
            # 라: 쉬었다 되돌려 쉬고 닫기(저장까지 · 확인까지만)
            $n = Get-WtTestUndoCount
            $d = foreach ($names in @('Check', 'Save'), @('Check')) {
                [void](Open-WtTestCell $key); $text = (Get-WtTestBox).Text
                (Get-WtTestBox).Text = $one; Wait-WtTestRest $names; (Get-WtTestBox).Text = $text; Wait-WtTestRest $names; Close-WtTestCell
                "$((Get-WtTestStored $key) -ceq $was)$((Get-WtTestUndoCount) - $n)$(& $mod { $script:dirty })$(Get-WtTestSettled)"
            }
            "$key $a $b $c $($d -join ' ')"
        })
    $restWrong = @($restStates | Where-Object { $_ -cnotmatch '^\S+ TrueTrueTrue1저장됨TrueTrue TrueTrue TrueTrueTrue True0False저장됨 True0False저장됨$' })
    Assert-WtTest 'WPF 쉬었다 닫기: 칸 종류마다 300ms 확인 · 1초 저장이 돈 뒤 닫기 · 더 치고 닫기 · Esc · 되돌려 닫기가 저장 · 실행 취소 · 표시까지 맞다' (-not $restWrong.Count -and -not (Get-WtTestMods).Count) ("$($restWrong -join ' // ') $((Get-WtTestMods) -join '; ')")

    # 작업 일자를 치고 쉬었다 닫기
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-05'; Wait-WtTestRest
    $openDate = "$(Get-WtTestStored 'date')|$((Get-WtTestPlan).date)"
    [void](Send-WtTestKey 'Return'); Sync-WtTestView 1
    $closedText = "$((Get-WtTestCellText 'a1b2/body').Split("`n")[1])|"
    & $mod { Invoke-WtPlanCheck }
    $closedDate = "$closedText$(Get-WtTestStored 'date')|$((Get-WtTestCellText 'a1b2/body').Replace("`n", '/'))|$(Get-WtTestSettled)|$(@(& $mod { $script:issues } | Where-Object Check -CEQ '요일').Count)"
    Invoke-WtTestUndo
    $undoDate = "$(Get-WtTestStored 'date')|$((Get-WtTestCellText 'a1b2/body').Replace("`n", '/'))"
    Assert-WtTest 'WPF 작업 일자: 치고 쉬어도 닫을 때까지 넣지 않고, 닫으면 모든 단계의 날짜 · 요일 확인이 따라 바뀌며 한 번에 실행 취소한다' (
        $openDate -ceq '2026-12-04|2026-12-04' -and $closedDate -ceq 'cfg_20261205|2026-12-05|설정 백업/cfg_20261205/2026-12-05 (금) 확인/12월 5일 토|저장됨|1' -and $undoDate -ceq '2026-12-04|설정 백업/cfg_20261204/2026-12-04 (금) 확인/12월 4일 금') "$openDate / $closedDate / $undoDate"
    $n = Get-WtTestUndoCount
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-3'; Wait-WtTestRest; (Get-WtTestBox).Text = '2026-12-35'; Close-WtTestCell
    $wrong = "$(Get-WtTestStored 'date')|$((Get-WtTestPlan).date)|$($doc.Cells['date'].Date.Text.Text)|$(Get-WtTestSettled)|$((Get-WtTestUndoCount) - $n)"
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-20'; Wait-WtTestRest; [void](Send-WtTestKey 'Escape')
    $escDate = "$(Get-WtTestStored 'date')|$($doc.Cells['date'].Date.Text.Text)|$(Get-WtTestSettled)"
    Invoke-WtTestUndo; $escDate += "|$(Get-WtTestStored 'date')|$((Get-WtTestCellText 'a1b2/body').Contains('20261220'))"; Invoke-WtTestRedo
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-05'; [void](Send-WtTestKey 'S' 'Control'); Sync-WtTestView 1; & $mod { Invoke-WtPlanCheck }
    $saveDate = "$(Get-WtTestStored 'date')|$(@(& $mod { $script:issues } | Where-Object Check -CEQ '요일').Count)|$(Get-WtTestSettled)"
    Close-WtTestCell; Invoke-WtTestUndo
    Assert-WtTest 'WPF 작업 일자: 치다 쉰 중간 날짜가 저장되지 않고(못 읽는 글로 닫아도 열 때 날짜), Esc는 열 때로, Ctrl+S는 바로 저장 · 확인한다' (
        $wrong -ceq '2026-12-04|2026-12-04|2026-12-35|저장됨|0' -and $escDate -ceq '2026-12-04|2026-12-04 (금)|저장됨|2026-12-20|True' -and $saveDate -ceq '2026-12-05|1|저장됨') "$wrong / $escDate / $saveDate"

    # 못 읽은 작업 일자 글과 실행 취소 · 삭제
    Reset-WtTestRest; $doc = Get-WtTestDoc
    Set-WtTestCell 'date' '2026-12-10'; Set-WtTestCell 'date' '12/45'
    Invoke-WtTestUndo
    $undoText = "$(Get-WtTestStored 'date')|$($doc.Cells['date'].Date.Text.Text)|$($doc.Cells['date'].Date.Error.Text)|$(& $mod { $script:dateTexts.Count })"
    Set-WtTestCell 'date' '12/45'
    & $mod { param($id) Remove-WtPlanItem $id } $rest.id; Sync-WtTestView 1
    $gone = "$(& $mod { $script:dateTexts.Count })|$(& $addon.ConfirmExit.Pending)"
    Assert-WtTest 'WPF 작업 일자: 실행 취소로 날짜가 바뀌면 못 읽은 글을 치우고, 삭제한 계획서의 못 읽은 글은 끝낼 때 묻지 않는다' ($undoText -ceq '2026-12-04|2026-12-04 (금)||0' -and $gone -ceq '0|False') "$undoText / $gone"

    # 저장하지 못한 다른 계획서 삭제
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { $script:testFail = $true }
    Set-WtTestCell 'reason' '보류된 글'
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView
    & $mod { param($id) Remove-WtPlanItem $id } $rest.id
    $blocked = "$((Get-WtTestMods) -join ';')|$(& $mod { param($id) $script:held.ContainsKey($id) } $rest.id)|$((& $addon.SavePending) -is [hashtable])"
    & $mod { $script:testErrors.Clear() }
    & $mod { param($id) Open-WtPlanItem $id } $rest.id; Sync-WtTestView
    $reopened = Get-WtTestCellText 'reason'
    & $mod { param($id) Remove-WtPlanItem $id } $rest.id   # 지금 열린 것이어도 막고 글을 남긴다
    $blocked2 = "$((Get-WtTestPlan).fields.reason)|$(& $mod { $script:dirty })|$(& $mod { $script:held.Count })"
    & $mod { $script:testFail = $false; $script:testErrors.Clear() }
    [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
    Assert-WtTest 'WPF 저장 실패: 저장하지 못한 계획서의 삭제를 막고 그 글을 그대로 들고 있다 (다른 계획서를 보는 중 · 열린 중)' (
        $blocked -match '(?s)^알림 · 저장하지 못한 내용이 있어.*\|True\|True$' -and $reopened -ceq '보류된 글' -and $blocked2 -ceq '보류된 글|True|0' -and (Get-WtTestStored 'reason') -ceq '보류된 글') "$blocked / $reopened / $blocked2"

    # 저장하지 못한 계획서의 목록 · 복사 · 바깥 삭제
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { $script:testFail = $true }
    Set-WtTestCell 'title' '보류된 제목'
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView
    $heldRow = @(& $mod { $script:rows } | Where-Object Id -CEQ $rest.id)[0]
    $heldList = "$($heldRow.Title)|$($heldRow.Sub)|$([bool]$heldRow.Icon)"
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x | Add-Member -NotePropertyName deleted -NotePropertyValue '2026-11-29T10:00:00+09:00' -Force }; $x } }
    & $mod { $script:testFail = $false }
    [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
    $heldBack = "$(Get-WtTestStored 'title')|$([string](Get-WtTestSaved $rest.id).deleted)|$(& $mod { $script:held.Count })"
    & $mod { $script:testFail = $true; $script:testErrors.Clear() }
    & $mod { param($id) Open-WtPlanItem $id } $rest.id; Sync-WtTestView; Set-WtTestCell 'title' '또 보류'
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView
    & $mod { $script:testFail = $false }
    & $mod { param($id) Copy-WtPlanItem $id } $rest.id; Sync-WtTestView 1
    $copyTitle = (Get-WtTestPlan).title; Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 저장 실패: 들고 있는 계획서는 목록 · 복사에서도 그 글을 쓰고, 바깥에서 삭제됐으면 되살려 저장한다 (Ctrl+S가 함께 다시 저장)' (
        $heldList -ceq '보류된 제목|저장하지 못했습니다|True' -and $heldBack -ceq '보류된 제목||0' -and $copyTitle -ceq '또 보류') "$heldList / $heldBack / $copyTitle"

    # 합치기: 열린 칸의 번호
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $insertFront = { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.steps = @((New-WtTestStep 'x000' '사전' '바깥 단계' @('바깥'))) + @($x.steps) }; $x } }
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.IndexOf('{2단계}') + 5; Add-WtTestTyping '가'
    $session = $doc.Edit; $focusBefore = $box.IsKeyboardFocused
    Edit-WtTestFile $insertFront
    Wait-WtTestRest
    $mergedBox = "$($box.Text.Replace("`r`n", '/'))|$([object]::ReferenceEquals($doc.Edit, $session))|$($box.IsKeyboardFocused -eq $focusBefore)|$($box.CaretIndex - $box.Text.IndexOf('가'))|$($box.CanUndo)"
    $box.CaretIndex = $box.Text.Length; Add-WtTestTyping ' @'
    $mergedMenu = Get-WtTestSuggest
    Add-WtTestTyping '설정'; [void](Send-WtTestKey 'Return')
    $mergedPick = $box.Text.Replace("`r`n", '/')
    Close-WtTestCell
    $mergedSaved = Get-WtTestStored 'c3d4/body'
    Assert-WtTest 'WPF 합치기: 열린 칸의 {n단계}를 새 번호로 다시 쓰고(글 · 커서 · 포커스 그대로, 칸 안 되돌리기는 비움), @ 메뉴와 저장이 맞는 단계를 가리킨다' (
        $mergedBox -ceq '패치 적용/dnf update -y/{3단계}가 다시 확인|True|True|1|False' -and $mergedMenu -match '^바깥 단계=1단계,설정 백업=2단계,서비스 정지=3단계,' -and $mergedPick -ceq '패치 적용/dnf update -y/{3단계}가 다시 확인 {2단계}' -and
        $mergedSaved -ceq "패치 적용`ndnf update -y`n{단계:b2c3}가 다시 확인 {단계:a1b2}") "$mergedBox / $mergedMenu / $mergedPick / $mergedSaved"

    # 합치기: 조합 중
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length
    Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' '가'; Add-WtTestTyping '가'
    Edit-WtTestFile $insertFront
    Wait-WtTestRest
    $whileText = $box.Text.Replace("`r`n", '/')
    Send-WtTestComposition 'PreviewTextInput' '가'; Sync-WtTestView 1
    $afterText = $box.Text.Replace("`r`n", '/')
    Close-WtTestCell
    $afterSaved = Get-WtTestStored 'c3d4/body'
    Assert-WtTest 'WPF 합치기: 조합 중에는 열린 글을 건드리지 않고 조합이 끝난 뒤에 번호를 맞춘다' (
        $whileText -ceq '패치 적용/dnf update -y/{2단계} 다시 확인가' -and $afterText -ceq '패치 적용/dnf update -y/{3단계} 다시 확인가' -and $afterSaved -ceq "패치 적용`ndnf update -y`n{단계:b2c3} 다시 확인가") "$whileText / $afterText / $afterSaved"

    # 합치기: 같은 단계의 다른 조각 · 같은 칸
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length; Add-WtTestTyping '내'
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.steps[1].title = '남이 바꾼 이름'; $x.fields.reason = '남의 이유' }; $x } }
    Wait-WtTestRest
    Add-WtTestTyping '글'; Close-WtTestCell
    $partSaved = (Get-WtTestStored 'b2c3/body').Replace("`n", '/')
    [void](Open-WtTestCell 'impact'); [void](Open-WtTestCell 'vendor'); Close-WtTestCell
    # 열어만 둔 칸을 바깥에서 고쳤다: 닫으면 바깥 글 그대로, 그 뒤에 치면 내 글로 저장하고 알리며 Ctrl+Z로 바깥 글
    [void](Open-WtTestCell 'vendor')
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.fields.vendor = '남의 협력업체' }; $x } }
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $boxKept = (Get-WtTestBox).Text
    Close-WtTestCell
    $untouched = "$boxKept|$(Get-WtTestStored 'vendor')|$(Get-WtTestCellText 'vendor')"
    [void](Open-WtTestCell 'vendor')
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.fields.vendor = '남이 또 고침' }; $x } }
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    (Get-WtTestBox).Text = '내 협력업체'; Close-WtTestCell
    $mineWins = "$(Get-WtTestStored 'vendor')|$(Get-WtTestNotice)"
    Invoke-WtTestUndo; $mineWins += "|$(Get-WtTestStored 'vendor')"
    Assert-WtTest 'WPF 합치기: 열린 단계의 이름을 바깥에서 고쳐도 내가 고친 줄만 쓰고, 열어만 둔 칸은 바깥 글이 남으며, 그 위에 치면 내 글로 저장하고 알린다' (
        $partSaved -ceq '남이 바꾼 이름/systemctl status app/비정상 시 {단계:a1b2} 복구내글' -and $untouched -ceq '협력|남의 협력업체|남의 협력업체' -and $mineWins -match '^내 협력업체\|.*협력업체.*\|남이 또 고침$') "$partSaved / $untouched / $mineWins"

    # 합치기: 열린 단계를 바깥에서 지움 · 순서 바꿈
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $dropStep = { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.steps = @($x.steps | Where-Object id -CNE 'b2c3') }; $x } }
    [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length; Add-WtTestTyping ' 친 글'
    Wait-WtTestRest   # 친 글이 이미 저장된 뒤에
    Edit-WtTestFile $dropStep
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $keptStep = "$(Get-WtTestHeads)|$($null -ne $doc.Edit)|$($box.IsKeyboardFocused)"
    Add-WtTestTyping ' 더'; Close-WtTestCell
    $keptSaved = "$((Get-WtTestStored 'b2c3/body').Split("`n")[-1])|$([bool](Get-WtTestNotice))"
    [void](Open-WtTestCell 'b2c3/body')
    Edit-WtTestFile $dropStep
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $closedStep = "$(Get-WtTestHeads)|$($null -eq $doc.Edit)|$((Get-WtTestMods).Count)"
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox; $session = $doc.Edit
    # 칸이 화면에서 한 번이라도 떨어지면 조합이 끊긴다
    $script:testDetached = 0; [System.Windows.PresentationSource]::AddSourceChangedHandler($box, [System.Windows.SourceChangedEventHandler]{ $script:testDetached++ }); $script:testDetached = 0
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.steps = @($x.steps[1], $x.steps[0]) }; $x } }
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $reorder = "$(Get-WtTestHeads)|$([object]::ReferenceEquals($doc.Edit, $session))|$($box.IsKeyboardFocused)|$([System.Windows.Automation.AutomationProperties]::GetName($box))|$script:testDetached"
    Close-WtTestCell
    Assert-WtTest 'WPF 합치기: 글을 친 단계를 바깥에서 지워도 남기고, 열어만 둔 단계면 닫으며, 순서가 바뀌어도 열린 칸의 포커스가 그대로다' (
        $keptStep -ceq '1사전:a1b2,2작업:b2c3,3작업:c3d4|True|True' -and $keptSaved -ceq '비정상 시 {단계:a1b2} 복구 친 글 더|True' -and $closedStep -ceq '1사전:a1b2,2작업:c3d4|True|0' -and $reorder -ceq '1작업:c3d4,2사전:a1b2|True|True|1단계 상세 작업|0') "$keptStep / $keptSaved / $closedStep / $reorder"

    # 더 보기 · 구간 · 목록 메뉴는 열 때의 것
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $more = & $mod { $script:ui.More }
    Invoke-WtTestClick $more
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView
    [void](Open-WtTestCell 'reason')
    $menus = & $mod { $script:testMenus }
    $handled = Send-WtTestMenu $more   # 키보드로 열면 누를 때와 같은 자리에 연다
    $moreIds = @($more.ContextMenu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -in '복사해서 만들기', '삭제' } | ForEach-Object { $_.Tag.Value }) -join ','
    $moreState = "$handled$((& $mod { $script:testMenus }) - $menus)|$($moreIds -ceq "$($other.id),$($other.id)")|$($null -eq $doc.Edit)"
    & $mod { param($id) Open-WtPlanItem $id } $rest.id; Sync-WtTestView
    $phase = $doc.Rows['b2c3'].Phase
    Invoke-WtTestClick $phase
    $phaseMenu = $phase.ContextMenu
    & $mod { Invoke-WtPlanAct 'phase' @('b2c3', '사후') }; Sync-WtTestView 1
    [void](Send-WtTestMenu $phase)
    $phaseChecked = if ($phase.ContextMenu) { @($phase.ContextMenu.Items | Where-Object { $_.Header -like '✓*' } | ForEach-Object Header) -join ',' } else { '문서 메뉴' }
    # 메뉴가 열린 사이 순서가 바뀌어도 누른 단계의 위 · 아래에 넣는다
    [void](Send-WtTestMenu $doc.Cells['b2c3/body'].Button)
    $docMenu = $doc.Paper.ContextMenu
    $below = @($docMenu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '아래에 단계 추가' })[0]
    Edit-WtTestFile $insertFront
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $below.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)); Sync-WtTestView 1
    Close-WtTestCell
    $ids = @((Get-WtTestPlan).steps | ForEach-Object id)
    $menuState = "$($ids.Count)|$($ids.IndexOf('b2c3'))|$($ids.IndexOf('c3d4'))"
    Assert-WtTest 'WPF 메뉴: 더 보기를 우클릭 · Shift+F10으로 열어도 지금 계획서의 것이고(열린 칸은 닫음), 구간 · 단계 메뉴도 열 때 · 누를 때의 단계를 쓴다' (
        $moreState -ceq 'True1|True|True' -and $phaseChecked -in '✓ 사후', '문서 메뉴' -and $menuState -ceq '5|2|4') "$moreState / $phaseChecked / $menuState"

    # @ 메뉴: 조합 중 Enter · Tab
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $composePick = @(foreach ($case in @('Return', $true), @('Return', $false), @('Tab', $false)) {
            [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length; Add-WtTestTyping ' @'
            Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' '패'; Add-WtTestTyping '패'
            [void](Send-WtTestImeKey $case[0])
            Send-WtTestComposition 'PreviewTextInput' '패'
            if ($case[1]) { Add-WtTestImeBreak }   # 입력기가 줄바꿈을 넣은 때 · 가져가기만 한 때
            Sync-WtTestView 1
            ($box.Text -split "`r`n")[-1]
            Close-WtTestCell -Cancel
        }) -join '|'
    # 거른 것이 없으면 넣지 않고 글은 그대로
    [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length; Add-WtTestTyping ' @'
    Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' '쀍'; Add-WtTestTyping '쀍'
    [void](Send-WtTestImeKey 'Return'); Send-WtTestComposition 'PreviewTextInput' '쀍'; Add-WtTestImeBreak; Sync-WtTestView 1
    $composeNone = "$(($box.Text -split "`r`n" | Select-Object -Last 2) -join '/')|$($null -ne $doc.Edit)"
    Close-WtTestCell -Cancel
    # 실제 Enter가 따로 온 때: 한 번만 넣는다
    [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length; Add-WtTestTyping ' @'
    Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' '패'; Add-WtTestTyping '패'
    [void](Send-WtTestImeKey 'Return'); Send-WtTestComposition 'PreviewTextInput' '패'
    $real = Send-WtTestKey 'Return'; Sync-WtTestView 1
    $composeReal = "$real|$(($box.Text -split "`r`n")[-1])"
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF @ 메뉴: 조합 중 Enter · Tab은 확정된 글로 거른 뒤 고른 것을 넣고, 거른 것이 없으면 글을 그대로(줄바꿈도) 두며, 실제 키가 따로 와도 한 번만 넣는다' (
        $composePick -ceq '비정상 시 {1단계} 복구 {3단계}|비정상 시 {1단계} 복구 {3단계}|비정상 시 {1단계} 복구 {3단계}' -and $composeNone -ceq '비정상 시 {1단계} 복구 @쀍/|True' -and $composeReal -ceq 'True|비정상 시 {1단계} 복구 {3단계}') "$composePick / $composeNone / $composeReal"

    # 조합 취소로 조합 표시가 남는 것
    [void](Open-WtTestCell 'impact'); $box = Get-WtTestBox; $box.Text = ''; Add-WtTestTyping '@'
    Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' 'ㅎ'; Add-WtTestTyping 'ㅎ'
    $compOn = $doc.Edit.Composing
    $box.Select(1, 1); $box.SelectedText = ''; Send-WtTestComposition 'PreviewTextInputUpdate' ''
    $compOff = $doc.Edit.Composing
    $box.Select(0, 1); $box.SelectedText = ''; Sync-WtTestView 1
    $down = "$(Get-WtTestSuggest)|$(Send-WtTestKey 'Down')"
    # 취소를 알리지 않는 입력기: 조합이 아닌 키가 오면 조합이 끝난 것이다
    $box.Text = ''; Add-WtTestTyping '@'; Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' 'ㅎ'
    $box.Select(0, 1); $box.SelectedText = ''
    [void](Send-WtTestKey 'LeftShift'); $shiftKeeps = $doc.Edit.Composing
    $enterPass = Send-WtTestKey 'Return'
    $plainKey = "$shiftKeeps|$($doc.Edit.Composing)|$(Get-WtTestSuggest)|$enterPass"   # 넣은 글은 보지 않는다: 글 상자의 Enter는 실제 키보드의 Ctrl · Shift를 본다
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 한글 조합: 글자를 지워 조합이 취소되면 조합 표시가 풀리고 @ 메뉴가 닫혀 화살표 · Enter를 가로채지 않는다' ($compOn -and -not $compOff -and $down -ceq '|False' -and $plainKey -ceq 'True|False||False') "$compOn $compOff / $down / $plainKey"

    # Esc로 버린 칸에 늦게 온 글
    $titleWas = Get-WtTestStored 'title'
    $late8 = @(foreach ($typed in '', '친 글') {
            [void](Open-WtTestCell 'title'); $box = Get-WtTestBox; if ($typed) { $box.Text = $typed }
            Close-WtTestCell -Cancel
            $box.Text = "$($box.Text)가"
            "$(Get-WtTestStored 'title')/$((Get-WtTestPlan).title)"
        }) -join '|'
    Assert-WtTest 'WPF 늦은 글: Esc로 버린 칸에 늦게 확정된 조합 글은 넣지 않는다' ($late8 -ceq "$titleWas/$titleWas|$titleWas/$titleWas") $late8

    # @ 메뉴 마우스: 조합 중이면 확정한 뒤 바꾼다
    [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.Length; Add-WtTestTyping ' @'
    Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' '패'; Add-WtTestTyping '패'
    $list9 = $doc.Edit.Suggest.List
    $pick9 = @($list9.ItemsSource | Where-Object Label -CEQ '패치 적용')[0]
    $lost = 0; $box.Add_LostKeyboardFocus({ $script:lost9++ }); $script:lost9 = 0
    & $docMod { param($s, $i) Select-WtPlanSuggest $s $i } $doc.Edit $pick9; Sync-WtTestView 1
    $mouse = "$(($box.Text -split "`r`n")[-1])|$($script:lost9 -gt 0)|$($box.IsKeyboardFocused)|$($doc.Edit.Composing)"
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF @ 메뉴 마우스: 조합 중에 누르면 조합을 먼저 끝내고 @ 글 전체를 고른 것으로 바꾼다' ($mouse -ceq '비정상 시 {1단계} 복구 {3단계}|True|True|False') $mouse

    # 조합 중 키: 작업 일자 · 위아래
    [void](Open-WtTestCell 'date'); $box = Get-WtTestBox; $box.Text = '모레'
    [void](Send-WtTestImeKey 'Return'); Sync-WtTestView 1
    $imeDate = "$($null -ne $doc.Edit)|$($doc.Edit.Error.Text)"
    [void](Send-WtTestImeKey 'Tab'); Sync-WtTestView 1; $imeDate += "|$($doc.Edit.Cell.Key)"
    Close-WtTestCell -Cancel
    [void](Open-WtTestCell 'impact'); $box = Get-WtTestBox; $box.Text = ''; Add-WtTestTyping '@'
    Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' '작'; Add-WtTestTyping '작'
    [void](Send-WtTestImeKey 'Down'); Send-WtTestComposition 'PreviewTextInput' '작'; Sync-WtTestView 1
    $imeDown = "$($doc.Edit.Suggest.List.SelectedItem.Label)|$($doc.Edit.Suggest.List.Items.Count)"
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 한글 조합 중 키: 작업 일자를 못 읽으면 Enter · Tab에도 칸에 남고, @ 메뉴의 위 · 아래는 거른 뒤 고른 줄을 옮긴다' ($imeDate -ceq 'True|날짜가 아닙니다.|date' -and $imeDown -ceq '작업 일자, 파일 이름용|3') "$imeDate / $imeDown"

    # 명령으로 바꾼 줄을 더 고침
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox; $box.Text = "패치 적용`r`n한글 줄`r`n같은 줄`r`n같은 줄"; $box.CaretIndex = "패치 적용`r`n한글 줄".Length
    & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'command' }
    Add-WtTestTyping '2'
    $box.CaretIndex = $box.Text.Length; & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'command' }   # 넷째 줄(둘째 같은 줄)
    $box.CaretIndex = "패치 적용`r`n한글 줄2`r`n같은 줄".Length; Add-WtTestTyping '가'          # 앞의 같은 줄을 고침
    $flags = { (@((Get-WtTestSaved $rest.id).steps[2].lines) | ForEach-Object { "$($_.text)$(if ($_.command -is [bool]) { "=$($_.command)" })" }) -join ',' }
    Close-WtTestCell
    $flag1 = & $flags
    # 줄을 나누고 · 잇고 · 앞에 넣고 · 지우고 · 옮겨 붙여도 표시가 그 줄에 남는다
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox
    $box.Select("패치 적용`r`n".Length, 0); $box.SelectedText = "새 줄`r`n"
    $box.CaretIndex = $box.Text.IndexOf('같은 줄가'); $box.Select($box.CaretIndex, '같은 줄가'.Length + 2); $box.SelectedText = ''
    $box.CaretIndex = $box.Text.Length; $box.Select($box.Text.Length, 0); $box.SelectedText = "`r`n끝"
    Close-WtTestCell
    $flag2 = & $flags
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox
    $at9 = $box.Text.IndexOf('한글 줄2'); $cutText = "한글 줄2`r`n"; $box.Select($at9, $cutText.Length); $box.SelectedText = ''
    $box.Select($box.Text.IndexOf('끝'), 0); $box.SelectedText = $cutText
    Close-WtTestCell
    $flag3 = & $flags
    Assert-WtTest 'WPF 고치는 칸의 명령 표시: 명령으로 바꾼 줄을 더 고쳐도, 같은 글의 줄이 있어도, 줄을 넣고 빼고 옮겨도 그 줄에 남는다' (
        $flag1 -ceq '한글 줄2=True,같은 줄가,같은 줄=True' -and $flag2 -ceq '새 줄,한글 줄2=True,같은 줄=True,끝' -and $flag3 -ceq '새 줄,같은 줄=True,한글 줄2=True,끝') "$flag1 / $flag2 / $flag3"

    # 숨은 기타 내용
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { Invoke-WtPlanAct 'kind' '기타' }; Set-WtTestCell 'kindText' '[   ] {현장}'; & $mod { Invoke-WtPlanCheck }
    $shownKind = @(& $mod { $script:issues } | Where-Object Field -CEQ 'kindText').Count
    & $mod { Invoke-WtPlanAct 'kind' '정기'; Invoke-WtPlanCheck }
    $hiddenKind = "$(@(& $mod { $script:issues } | Where-Object Field -CEQ 'kindText').Count)|$((Get-WtWorkplanCounts (Get-WtTestPlan)).Sites)|$(Get-WtTestStored 'kindText')"
    $openHidden = "$(Open-WtTestCell 'kindText')|$($null -eq $doc.Edit)"
    & $mod { Invoke-WtPlanAct 'kind' '기타' }
    [void](Open-WtTestCell 'kindText')
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.fields.kind = '긴급' }; $x } }
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $mergeHidden = "$($null -eq $doc.Edit)|$((Get-WtTestPlan).fields.kind)"
    Assert-WtTest 'WPF 작업 구분: 기타가 아니면 기타 내용을 확인 · 수에서 빼고(글은 남김) 숨은 칸은 열지 않는다' ($shownKind -eq 1 -and $hiddenKind -ceq '0|0|[   ] {현장}' -and $openHidden -ceq 'False|True' -and $mergeHidden -ceq 'True|긴급') "$shownKind / $hiddenKind / $openHidden / $mergeHidden"

    # 긴 목차 끌기
    $long = New-WtTestPlan '긴 계획' '2026-12-04' @(foreach ($i in 1..60) { New-WtTestStep ('a{0:000}b' -f $i) '작업' "단계 $i" @('df -h') })
    [void](New-WtTestStore 'workplan-long' @($long)); Set-WtSetting 'workplan.last' $long.id
    [void](Open-WtTestView); $doc = Get-WtTestDoc
    & $sideMod { $script:side.Tabs['steps'].IsChecked = $true }; Sync-WtTestView
    $listHeight = & $sideMod { $script:side.List.ActualHeight }
    # 마우스를 잡은 채 목차 아래로 벗어난 자리
    $edgeAt = & $sideMod { param($y) $script:side.Drag = @{ Id = 'a002b'; Edge = -1 }; Move-WtPlanOutlineDrag $y; "$($script:side.Drag.Edge)|$([int]$script:side.Line.Margin.Top)" } ($listHeight + 40)
    $seen = @(& $sideMod { $script:side.Items } | Where-Object { $b = & $sideMod { param($i) $script:side.List.ItemContainerGenerator.ContainerFromItem($i) } $_; $b -and -not $_.IsHead }).Count
    & $sideMod { Stop-WtPlanOutlineDrag }; Sync-WtTestView 1
    $landed = [array]::IndexOf(@((Get-WtTestPlan).steps | ForEach-Object id), 'a002b') + 1
    $lineOk = [int]$edgeAt.Split('|')[1] -gt $listHeight - 60
    Assert-WtTest 'WPF 단계 목차: 긴 목차에서 보이는 마지막 줄 아래에 놓으면 선이 보인 그 자리로 간다(보이지 않는 줄을 넘지 않음)' ($seen -lt 45 -and $landed -le $seen -and $landed -ge $seen - 3 -and $lineOk) "보이는 줄 $seen / 놓을 자리 $edgeAt / 간 곳 $landed / 높이 $listHeight"

    # 확인: 단계 수 · 우클릭 괜찮음
    $one = New-WtTestPlan '잇기 시험' '2026-12-04' @((New-WtTestStep 'a1b2' '작업' '하나' @('2단계 확인', 'tar czpf /tmp/cfg_20261120.tar.gz /etc')))
    $one.copiedFrom = [pscustomobject]@{ id = 'x'; dates = @('2026-11-20') }
    [void](New-WtTestStore 'workplan-sign' @($one)); Set-WtSetting 'workplan.last' $one.id
    [void](Open-WtTestView); $doc = Get-WtTestDoc
    $before14 = (Get-WtTestChecks) -match '<모두 잇기>'
    & $mod { Invoke-WtPlanAct 'insert' 1 }; Close-WtTestCell; & $mod { Invoke-WtPlanCheck }
    $after14 = (Get-WtTestChecks) -match '<모두 잇기>'
    & $mod { Invoke-WtPlanAct 'remove' $script:plan.steps[1].id; Invoke-WtPlanCheck }
    $removed14 = (Get-WtTestChecks) -match '<모두 잇기>'
    $row14 = @(& $sideMod { $script:side.Rows } | Where-Object { $_.Issue.Check -ceq '지난 계획서 날짜' })[0]
    $menu14 = $row14.Button.ContextMenu
    [void](Open-WtTestCell 'a1b2/body'); (Get-WtTestBox).Text = "하나`r`n2단계 확인`r`ntar czpf /tmp/cfg_20261120.tar.gz /var"; Close-WtTestCell; & $mod { Invoke-WtPlanCheck }
    [void](Send-WtTestMenu $row14.Button)
    $menu14.Items[0].RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
    $allowed14 = "$(@((Get-WtTestSaved $one.id).allowed | ForEach-Object text) -join ',')|$((Get-WtTestChecks) -match '지난 계획서 날짜')"
    # 칸을 고치던 중에 괜찮음을 눌러도 지금 글로 넘긴다
    Invoke-WtTestUndo; & $mod { Invoke-WtPlanCheck }
    [void](Open-WtTestCell 'a1b2/body'); (Get-WtTestBox).Text = "하나`r`n2단계 확인`r`ntar czpf /tmp/cfg_20261120.tar.gz /opt"
    $row14 = @(& $sideMod { $script:side.Rows } | Where-Object { $_.Issue.Check -ceq '지난 계획서 날짜' })[0]
    Invoke-WtTestClick $row14.Allow
    $allowed14 += "|$(@((Get-WtTestSaved $one.id).allowed | ForEach-Object text) -join ',')|$((Get-WtTestChecks) -match '지난 계획서 날짜')"
    Assert-WtTest 'WPF 확인: 단계 수가 바뀌면 모두 잇기 단추가 바로 생기고 없어지며, 우클릭 괜찮음 · 고치던 중 괜찮음도 지금 글로 넘긴다' (
        -not $before14 -and $after14 -and -not $removed14 -and $allowed14 -ceq 'tar czpf /tmp/cfg_20261120.tar.gz /var|False|tar czpf /tmp/cfg_20261120.tar.gz /opt|False') "$before14 $after14 $removed14 / $allowed14"

    # 달력을 키보드로
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $docMod { $script:testPickers = 0; function script:Open-WtDayPicker { param($Picker, $Selected, $Today) $script:testPickers++; $Picker.Selected = $Selected; $Picker.Today = $Today; $Picker.Month = $(if ($Selected) { $Selected } else { $Today }); Update-WtDayPicker $Picker } }
    [void]$doc.Cells['date'].Button.Focus(); [void](Send-WtTestKey 'F2'); if (-not $doc.Edit) { [void](Open-WtTestCell 'date') }
    $f4 = Send-WtTestKey 'F4'; $opened16 = & $docMod { $script:testPickers }
    Set-WtTestMods 'Alt'
    $k = $hosts[$hosts.Count - 1]
    $e16 = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $k.Source, 0, [System.Windows.Input.Key]::Down)
    [void][System.Windows.Input.KeyEventArgs].GetMethod('MarkSystem', [System.Reflection.BindingFlags]'NonPublic,Instance').Invoke($e16, @())
    $e16.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    [void][System.Windows.Input.InputManager]::Current.ProcessInput($e16)
    $altDown = "$($e16.Key)|$($e16.Handled)|$(& $docMod { $script:testPickers })"
    Set-WtTestMods
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 작업 일자: 열린 칸에서 F4 · Alt+↓로 달력을 연다' ($f4 -and $opened16 -eq 1 -and $altDown -ceq 'System|True|2') "$f4 $opened16 / $altDown"

    # 모두 바꾸기 단추를 정할 때 계획서를 통째 복사하지 않는다
    $conv = New-WtTestPlan '바꾸기 시험' '2026-12-04' @((New-WtTestStep 'a1b2' '작업' '하나' @('2026-12-04 확인', '1단계 확인', 'cfg_20261120')))
    $conv.copiedFrom = [pscustomobject]@{ id = 'x'; dates = @('2026-11-20') }
    [void](New-WtTestStore 'workplan-conv' @($conv)); Set-WtSetting 'workplan.last' $conv.id
    [void](Open-WtTestView); $doc = Get-WtTestDoc
    $dataMod = Get-Module WorkplanData
    & $dataMod { $script:testCopies = 0; function script:Copy-WtItem { if ($args[0].PSObject.Properties['steps']) { $script:testCopies++ }; Records\Copy-WtItem @args } }
    [void](Open-WtTestCell 'a1b2/body'); (Get-WtTestBox).AppendText("`r`n2026-12-04 또"); $null = & $dataMod { $script:testCopies = 0 }
    Wait-WtTestRest @('Check')
    $copies = & $dataMod { $script:testCopies }
    $buttons17 = (Get-WtTestChecks).Split("`n") -match '^<' -join ','
    Close-WtTestCell
    & $dataMod { Remove-Item function:script:Copy-WtItem -ErrorAction Ignore; function script:Copy-WtItem { Records\Copy-WtItem @args } }
    Assert-WtTest 'WPF 확인: 글을 치는 동안 모두 바꾸기 단추를 정하려고 계획서를 복사하지 않는다' ($copies -eq 0 -and $buttons17 -ceq '<모두 작업 일자로>,<모두 작업 일자로>,<모두 잇기>') "$copies / $buttons17"

    # @ 메뉴와 커서 보정 스크롤
    Reset-WtTestRest; [void](Open-WtTestView 1224 420); $doc = Get-WtTestDoc
    & $mod { Invoke-WtPlanAct 'insert' $script:plan.steps.Count }; Sync-WtTestView
    $box = Get-WtTestBox; $box.Text = "이름`r`n" + ((1..6 | ForEach-Object { "줄 $_" }) -join "`r`n"); $box.CaretIndex = $box.Text.Length; Sync-WtTestView
    # 커서 줄이 알림 줄에 가리게 조금 위로 올려 둔 뒤 친다
    $doc.Scroll.ScrollToVerticalOffset([Math]::Max(0, $doc.Scroll.VerticalOffset - 30)); Sync-WtTestView
    $offset18 = $doc.Scroll.VerticalOffset
    Add-WtTestTyping ' @'
    $at18 = [bool](Get-WtTestSuggest); Sync-WtTestView
    $kept18 = "$at18|$($doc.Scroll.VerticalOffset -gt $offset18)|$([bool](Get-WtTestSuggest))"
    $doc.Scroll.ScrollToTop(); Sync-WtTestView
    $kept18 += "|$([bool](Get-WtTestSuggest))"
    Close-WtTestCell -Cancel
    Assert-WtTest 'WPF @ 메뉴: 커서를 보이려고 문서가 스크롤돼도 닫히지 않고, 그 줄이 화면 밖으로 나가면 닫힌다' ($kept18 -ceq 'True|True|True|False') $kept18

    # 합치기: 만든 파일 · 괜찮음 · 부딪친 칸 이름
    $b0 = Get-WtTestRestPlan; $b0.builds = @([pscustomobject]@{ at = '2026-11-28T10:00:00+09:00'; path = 'a_v1.docx'; n = 1 })
    $allow = { param($m) [pscustomobject][ordered]@{ check = '다른 날짜'; step = $null; field = 'reason'; text = $m; match = $m } }
    $b0.allowed = @((& $allow '처음'), (& $allow '뺄 것'))
    $m0 = Copy-WtItem $b0; $t0 = Copy-WtItem $b0
    $m0.builds += [pscustomobject]@{ at = '2026-11-29T10:00:00+09:00'; path = 'mine_v2.docx'; n = 2 }
    $t0.builds += [pscustomobject]@{ at = '2026-11-29T11:00:00+09:00'; path = 'theirs_v2.docx'; n = 2 }
    $m0.allowed = @($m0.allowed[0], (& $allow '내 것')); $t0.allowed += (& $allow '남의 것')
    $m0.fields.kind = '정기'; $t0.fields.kind = '긴급'
    $g0 = Merge-WtWorkplan $b0 $m0 $t0
    $mergedLists = "$(@($g0.Plan.builds | ForEach-Object { "$($_.n):$($_.path)" }) -join ',')|$(@($g0.Plan.allowed | ForEach-Object match) -join ',')|$(@($g0.Conflicts | ForEach-Object Field) -join ',')"
    $names20 = @('kind', 'reason', 'title', 'steps' | ForEach-Object { & $mod { param($p, $f) Get-WtPlanPlaceName $p $null $f } $g0.Plan $_ }) -join ','
    Assert-WtTest '합치기: 만든 파일 · 괜찮음은 양쪽이 더한 것을 모두 남기고(같은 번호라도 경로가 다르면 둘 다) 한쪽이 뺀 것은 빼며, 부딪친 칸은 이름으로 알린다' (
        $mergedLists -ceq '1:a_v1.docx,2:theirs_v2.docx,2:mine_v2.docx|처음,남의 것,내 것|kind' -and $names20 -ceq '작업 구분,작업 이유,작업 제목,단계 순서') "$mergedLists / $names20"

    # 포커스
    $fo = New-WtTestPlan '포커스 시험' '2026-12-04' @((New-WtTestStep 'a1b2' '작업' '하나' @('1단계 확인')))
    [void](New-WtTestStore 'workplan-focus' @($fo, $other)); Set-WtSetting 'workplan.last' $fo.id
    [void](Open-WtTestView); $doc = Get-WtTestDoc
    $side = & $sideMod { $script:side }
    $allButton = @($side.Checks.Children | Where-Object { $_ -is [System.Windows.Controls.Button] -and $_.Tag -ceq '글로 적은 단계 번호' })[0]
    [void]$allButton.Focus(); Invoke-WtTestClick $allButton; Sync-WtTestView 1
    $focus1 = "$($side.Root.IsKeyboardFocusWithin)|$((Get-WtTestPlan).steps[0].lines[0].text)"
    $listBox = & $mod { $script:listUi.List }
    [void]$listBox.ItemContainerGenerator.ContainerFromItem($listBox.SelectedItem).Focus()
    [void](Send-WtTestKey 'Delete'); Sync-WtTestView
    $focus2 = "$((Get-WtTestPlan).title)|$([bool]$listBox.ItemContainerGenerator.ContainerFromItem($listBox.SelectedItem).IsKeyboardFocused)"
    [void](Send-WtTestKey 'Delete'); Sync-WtTestView
    $stateButton = & $mod { $script:ui.State.Content.Children[1] }
    $focus3 = "$($null -eq (Get-WtTestPlan))|$($stateButton.IsKeyboardFocusWithin)"
    Assert-WtTest 'WPF 포커스: 모두 잇기 뒤에는 오른쪽 카드에, 목록에서 지운 뒤에는 새로 고른 줄(없으면 빈 계획서 단추)에 남는다' ($focus1 -ceq 'True|{단계:a1b2} 확인' -and $focus2 -ceq '다른 계획서|True' -and $focus3 -ceq 'True|True') "$focus1 / $focus2 / $focus3"

    # 해 없는 날짜 · 단계 추가 자리 · 담당
    $read30 = { param($text, $day) $r = ConvertFrom-WtWorkplanDateInput $text ([datetime]$day); if ($null -eq $r.Date) { '못 읽음' } else { ConvertTo-WtDateText $r.Date } }
    $years = @((& $read30 '1/5' '2026-12-10'), (& $read30 '9/4' '2026-11-29'), (& $read30 '0227' '2026-11-29'), (& $read30 '2/28' '2026-11-29'), (& $read30 '12-9' '2026-12-10'), (& $read30 '12/10' '2026-12-10'), (& $read30 '2/29' '2027-12-15'), (& $read30 '2/29' '2026-12-15'), (& $read30 '2026-01-05' '2026-12-10')) -join ','
    Assert-WtTest '작업 일자 글: 해가 없으면 올해, 이미 지났고 내년이 오늘부터 90일 안이면 내년이다' ($years -ceq '2027-01-05,2026-09-04,2027-02-27,2026-02-28,2026-12-09,2026-12-10,2028-02-29,못 읽음,2026-01-05') $years
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $addButton = & $mod { $script:ui.AddStep }
    Set-WtTestCell 'a1b2/who' "백업 담당`r`n둘째"
    [void](Open-WtTestCell 'a1b2/time'); Invoke-WtTestClick $addButton; Sync-WtTestView 1
    $new1 = $doc.Edit.Cell.Step; $add1 = "$([array]::IndexOf(@((Get-WtTestPlan).steps | ForEach-Object id), $new1))|$((Get-WtTestPlan).steps[1].who.Replace("`n", '/'))|$(@((Get-WtTestPlan).steps).Count)"
    Close-WtTestCell; [void]$doc.Rows['b2c3'].No.Focus(); Invoke-WtTestClick $addButton; Sync-WtTestView 1
    $add2 = "$([array]::IndexOf(@((Get-WtTestPlan).steps | ForEach-Object id), $doc.Edit.Cell.Step))"
    Close-WtTestCell; [void]$doc.Cells['title'].Button.Focus(); $tip30 = $addButton.ToolTip; Invoke-WtTestClick $addButton; Sync-WtTestView 1
    $add3 = "$([array]::IndexOf(@((Get-WtTestPlan).steps | ForEach-Object id), $doc.Edit.Cell.Step))|$(@((Get-WtTestPlan).steps).Count)|$tip30"
    Close-WtTestCell; [void]$doc.Rows['a1b2'].No.Focus(); $add3 += "|$($addButton.ToolTip)"
    $empty30 = (Add-WtWorkplanStep (New-WtTestPlan '빈' $null) 0).Plan.steps[0].who
    Assert-WtTest 'WPF 단계 추가: 열린 칸의 단계 · 고른 단계 바로 아래, 없으면 맨 뒤에 넣고, 담당은 바로 위 단계를 따른다(맨 위면 빈 글)' (
        $add1 -ceq '1|백업 담당/둘째|4' -and $add2 -ceq '3' -and $add3 -ceq '5|6|맨 뒤에 단계 추가|고른 단계 아래에 단계 추가' -and $empty30 -ceq '' -and (Add-WtWorkplanStep (Get-WtTestRestPlan) 0).Plan.steps[0].who -ceq '') "$add1 / $add2 / $add3"
    # ---- 작업 일자 칸을 연 채 떠나기 · 저장하지 못한 계획서 · 자정 · 그 밖의 열린 칸 ------------------------------
    # 창이 뒤로 감(포커스가 아무 데도 없음). -Old: 친 지 1초가 지난 것으로
    function Invoke-WtTestBehind([switch]$Old) { if ($Old -and (Get-WtTestDoc).Edit) { (Get-WtTestDoc).Edit.TypedAt = [Environment]::TickCount64 - 1500 }; [System.Windows.Input.Keyboard]::ClearFocus(); Sync-WtTestView 1 }
    function Set-WtTestToday([datetime]$Day) { foreach ($m in $mod, $docMod) { & $m { param($d) $script:testToday = $d } $Day } }

    # 못 읽은 작업 일자 글과 다른 칸의 Esc
    Reset-WtTestRest; $doc = Get-WtTestDoc
    Set-WtTestCell 'date' '12/45'
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = '버릴 제목'; [void](Send-WtTestKey 'Escape')
    $escOther = "$(& $addon.ConfirmExit.Pending)|$($doc.Cells['date'].Date.Text.Text)"
    [void](Open-WtTestCell 'date'); $escOther += "|$((Get-WtTestBox).Text)"; [void](Send-WtTestKey 'Escape')
    $escOther += "|$(& $addon.ConfirmExit.Pending)|$($doc.Cells['date'].Date.Text.Text)"
    Assert-WtTest 'WPF 작업 일자: 다른 칸의 Esc는 못 읽은 작업 일자 글을 지우지 않고, 작업 일자 칸의 Esc만 지운다' ($escOther -ceq 'True|12/45|12/45|False|2026-12-04 (금)') $escOther

    # 작업 일자 칸을 연 채 떠나기
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-25'
    $typing = Get-WtTestStatus; Wait-WtTestRest; $typing += "|$(Get-WtTestSettled)"
    # 숨으면 닫아 저장하고, 다시 보이면 고치던 칸으로 돌아온다
    $k = $hosts[$hosts.Count - 1]; $k.Root.Visibility = 'Collapsed'; Sync-WtTestView 1; $closedHidden = $null -eq $doc.Edit; $k.Root.Visibility = 'Visible'; Sync-WtTestView 1
    $closedHidden = $closedHidden -and $doc.Edit.Cell.Key -ceq 'date'; Close-WtTestCell
    $hide = "$(Get-WtTestStored 'date')|$closedHidden|$(Get-WtTestSettled)|$((Get-WtTestCellText 'a1b2/body').Contains('20261225'))|$(@(& $mod { $script:rows } | Where-Object Id -CEQ $rest.id)[0].Sub)"
    Invoke-WtTestUndo; $hide += "|$(Get-WtTestStored 'date')"
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '모레'
    $k.Root.Visibility = 'Collapsed'; Sync-WtTestView 1; $k.Root.Visibility = 'Visible'; Sync-WtTestView 1; Close-WtTestCell
    $hideBad = "$(Get-WtTestStored 'date')|$($doc.Cells['date'].Date.Text.Text)|$(& $addon.ConfirmExit.Pending)"
    [void](Open-WtTestCell 'date'); [void](Send-WtTestKey 'Escape')
    Assert-WtTest 'WPF 작업 일자: 치는 동안은 저장 안 됨, 화면이 숨으면(트레이 · 탭 · 모듈) 읽히는 날짜는 닫아 저장하고 못 읽는 글은 남기며 실행 취소할 수 있다' (
        $typing -ceq '저장 안 됨|저장 안 됨' -and $hide -ceq '2026-12-25|True|저장됨|True|12월 25일 (금) · 26일 뒤|2026-12-04' -and $hideBad -ceq '2026-12-04|모레|True') "$typing / $hide / $hideBad"
    $behind = @(foreach ($text in '2026-12-11', '2026-12-3', '12/1', '12/4', '1219', '모레') {
            & $mod { $script:undo.Clear(); $script:redo.Clear() }
            [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = $text
            Invoke-WtTestBehind; $soon = Get-WtTestStored 'date'
            Invoke-WtTestBehind -Old; & $docMod { Invoke-WtPlanBoxLeave $script:doc.Edit $null }
            $late = "$soon>$(Get-WtTestStored 'date')|$($null -ne $doc.Edit)"
            # 돌아와 Esc: 저장한 날짜로 닫히고 실행 취소로 앞 날짜. 저장하지 않은 것은 Esc가 버리고 실행 취소로 되찾는다
            [void](Get-WtTestBox).Focus(); [void](Send-WtTestKey 'Escape')
            "$text=$late>$(Get-WtTestStored 'date')"
            Invoke-WtTestUndo; if ((Get-WtTestPlan).date -cne '2026-12-04') { '되돌리면 친 글' }
            if ((Get-WtTestPlan).date -cne '2026-12-04') { Set-WtTestCell 'date' '2026-12-04' }
        }) -join ' '
    Assert-WtTest 'WPF 작업 일자: 창이 뒤로 가면 열어 둔 채, 다 친 날짜만 1초 뒤 저장하고(더 이어 칠 수 있는 12/1 · 2026-12-3은 저장 안 함) 실행 취소로 되돌린다' (
        $behind -ceq '2026-12-11=2026-12-04>2026-12-11|True>2026-12-11 2026-12-3=2026-12-04>2026-12-04|True>2026-12-04 되돌리면 친 글 12/1=2026-12-04>2026-12-04|True>2026-12-04 되돌리면 친 글 12/4=2026-12-04>2026-12-04|True>2026-12-04 1219=2026-12-04>2026-12-19|True>2026-12-19 모레=2026-12-04>2026-12-04|True>2026-12-04') $behind
    # 1초 전에 뒤로 가도 남은 시간이 지나면 저장한다(타이머). 앞에 있는 동안은 저장하지 않는다
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-18'; Invoke-WtTestBehind
    $doc.Edit.TypedAt = [Environment]::TickCount64 - 1500; Wait-WtTestRest @('Save')
    $timerDate = "$(Get-WtTestStored 'date')|$($null -ne $doc.Edit)"
    [void](Get-WtTestBox).Focus(); (Get-WtTestBox).Text = '2026-12-19'; $doc.Edit.TypedAt = [Environment]::TickCount64 - 1500; Wait-WtTestRest
    $timerDate += "|$(Get-WtTestStored 'date')"
    [void](Send-WtTestKey 'Return'); $timerDate += "|$(Get-WtTestStored 'date')"
    Invoke-WtTestUndo; $timerDate += "|$(Get-WtTestStored 'date')"; Invoke-WtTestUndo; $timerDate += "|$(Get-WtTestStored 'date')"
    Assert-WtTest 'WPF 작업 일자: 뒤로 간 뒤 1초가 지나면 저장하고, 앞에 있는 동안은 닫을 때까지 저장하지 않으며, 저장한 것마다 실행 취소 한 단위다' ($timerDate -ceq '2026-12-18|True|2026-12-18|2026-12-19|2026-12-18|2026-12-04') $timerDate

    # 자정 · 절전
    Reset-WtTestRest; $doc = Get-WtTestDoc
    Set-WtTestToday ([datetime]'2026-12-31')
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '12/31'
    $night = "$($doc.Edit.Weekday.Text)|$($doc.Edit.Error.Text)"
    Set-WtTestToday ([datetime]'2027-01-01'); & $mod { Update-WtPlanDay }
    $night += "|$($doc.Edit.Weekday.Text)|$($doc.Edit.Error.Text)"
    [void](Send-WtTestKey 'Return'); $night += "|$(Get-WtTestStored 'date')"
    Set-WtTestToday $today; & $mod { Update-WtPlanDay }
    Assert-WtTest 'WPF 작업 일자: 자정을 넘기면 열린 칸의 오류도 다시 보이고, 해 없이 친 날짜는 칠 때의 해로 저장한다' ($night -ceq '(목)||(목)|1일 지난 날짜입니다.|2026-12-31') $night

    # 저장 실패 때 탭 진입
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { $script:testFail = $true; $script:testSaves = 0; function script:Save-WtWorkplan { $script:testSaves++; if ($script:testFail) { throw '가짜 저장 실패' }; WorkplanData\Save-WtWorkplan @args } }
    Set-WtTestCell 'reason' '실패한 글'
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView; Set-WtTestCell 'reason' '여기도 실패'
    & $mod { $script:testSaves = 0; Update-WtPlanView }
    $tries = & $mod { $script:testSaves }
    & $mod { $script:testFail = $false; $script:testSaves = 0; Update-WtPlanView }
    $okTries = "$(& $mod { $script:testSaves })|$(Get-WtTestStored 'reason')|$(Get-WtTestStored 'reason' $other.id)|$(& $mod { $script:held.Count })"
    Assert-WtTest 'WPF 저장 실패: 탭에 들어올 때 한 번만 다시 저장해 보고, 되면 들고 있던 것도 저장한다' ($tries -eq 1 -and $okTries -ceq '2|실패한 글|여기도 실패|0') "$tries / $okTries"

    # 보류한 계획서를 다시 열기
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { $script:testFail = $true }
    Set-WtTestCell 'reason' '보류한 이유'
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView
    & $mod { $script:testFail = $false }
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.fields.impact = '바깥 글' }; $x } }
    Set-WtTestCell 'reason' 'B를 고침'
    & $mod { param($id) Open-WtPlanItem $id } $rest.id; Sync-WtTestView
    $heldOpen = "$(Get-WtTestCellText 'reason')|$(Get-WtTestCellText 'impact')"
    [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
    $heldOpen += "|$(Get-WtTestStored 'reason')|$(Get-WtTestStored 'impact')"
    Assert-WtTest 'WPF 저장 실패: 들고 있던 계획서를 다시 열면 그사이 바깥에서 바뀐 칸과 합친다' ($heldOpen -ceq '보류한 이유|바깥 글|보류한 이유|바깥 글') $heldOpen

    # 보류한 계획서가 바깥에서 없어짐 · 읽기 전용이 됨
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $markDeleted = { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x | Add-Member -NotePropertyName deleted -NotePropertyValue '2026-11-29T10:00:00+09:00' -Force }; $x } }
    & $mod { $script:testFail = $true }
    Set-WtTestCell 'reason' '보류한 이유'
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView
    Edit-WtTestFile $markDeleted
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $gone = "$(Get-WtTestRowsText)"
    $ask = & $addon.SavePending
    $goneAsk = "$($ask.Saved)|$($ask.Title)"
    & $mod { param($id) Open-WtPlanItem $id } $rest.id; Sync-WtTestView
    $goneOpen = "$((Get-WtTestPlan).title)|$(Get-WtTestCellText 'reason')|$(Open-WtTestCell 'reason')|$((Get-WtTestBox).Text)|$(Get-WtTestStatus)"
    Close-WtTestCell
    & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView   # 다녀와도 목록에 있다
    $gone2 = @(& $mod { $script:rows } | Where-Object Id -CEQ $rest.id).Count
    & $mod { $script:testFail = $false }
    [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
    $goneSaved = "$(Get-WtTestStored 'reason')|$([string](Get-WtTestSaved $rest.id).deleted)|$(& $mod { $script:held.Count })|$(& $addon.SavePending)"
    Assert-WtTest 'WPF 저장 실패: 들고 있는 계획서는 바깥에서 지워져도 목록에 남아 열어 볼 수 있고, 떠날 때 물음에 그 제목이 나오며, 저장되면 되살아난다' (
        $gone -match '쉼 시험\|저장하지 못했습니다\|!' -and $goneAsk -ceq 'False|작업계획서 「쉼 시험」' -and $goneOpen -match '^쉼 시험\|보류한 이유\|True\|보류한 이유\|저장하지 못했습니다$' -and $gone2 -eq 1 -and $goneSaved -ceq '보류한 이유||0|True') "$gone / $goneAsk / $goneOpen / $gone2 / $goneSaved"
    # 바깥에서 고칠 수 없게(더 새 판) 바뀌면 여기 글을 새 계획서로 저장한다: 다른 계획서를 보던 중 · 열어 고치던 중
    $lockPlan = { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.steps[0].phase = '새구간' }; $x } }
    $locked = @(foreach ($away in $true, $false) {
            Reset-WtTestRest; $doc = Get-WtTestDoc
            & $mod { $script:testFail = $true }
            Set-WtTestCell 'reason' '고칠 수 없게 된 글'
            if ($away) { & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView }
            Edit-WtTestFile $lockPlan
            & $mod { $script:testFail = $false }
            [void](& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::S) ([System.Windows.Input.ModifierKeys]::Control) })
            $mine = @(Get-WtTestFile | Where-Object { $_.fields.reason -ceq '고칠 수 없게 된 글' })
            "$($mine.Count)|$($mine[0].id -cne $rest.id)|$($mine[0].steps[0].phase)|$((Get-WtTestSaved $rest.id).steps[0].phase)|$(& $addon.SavePending)|$([bool](Get-WtTestNotice))"
        }) -join ' '
    Assert-WtTest 'WPF 바깥 변경: 바깥에서 고칠 수 없게 된 계획서에 쓴 글은 새 계획서로 저장하고 알린다(원본은 그대로)' ($locked -ceq '1|True|사전|새구간|True|True 1|True|사전|새구간|True|True') $locked

    # 합치기: 초안을 저장한 뒤 같은 칸을 바깥에서 고침
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $draftWins = @(foreach ($spec in @('vendor', '내 글', { param($p) $p.fields.vendor = '바깥 글' }, '바깥 글'), @('b2c3/body', "내 이름`r`n내 줄", { param($p) $p.steps[1].lines[0].text = '바깥 줄' }, "서비스 정지`n바깥 줄"), @('b2c3/who', '내 담당', { param($p) $p.steps[1].who = '바깥 담당' }, '바깥 담당')) {
            [void](Open-WtTestCell $spec[0]); (Get-WtTestBox).Text = $spec[1]; Wait-WtTestRest
            & $mod { Hide-WtPlanNotice }
            Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { & $spec[2] $x }; $x } }
            & $mod { Update-WtPlanView }; Sync-WtTestView 1
            Close-WtTestCell
            $one = "$((Get-WtTestStored $spec[0]) -ceq $spec[1].Replace("`r`n", "`n"))|$([bool](Get-WtTestNotice))"
            Invoke-WtTestUndo; "$one|$((Get-WtTestStored $spec[0]) -ceq $spec[3])"
        }) -join ' '
    Assert-WtTest 'WPF 합치기: 친 글이 1초 저장된 뒤 같은 칸을 바깥에서 고쳐도 내 글로 저장하고 알리며, 실행 취소하면 바깥 글이다' ($draftWins -ceq 'True|True|True True|True|True True|True|True') $draftWins

    # 명령 표시: 번호 다시 쓰기 · 글로 바꾼 줄
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $flags2 = { (@((Get-WtTestSaved $rest.id).steps | Where-Object id -CEQ 'c3d4').lines | ForEach-Object { "$($_.text)$(if ($_.command -is [bool]) { "=$($_.command)" })" }) -join ',' }
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox; $box.Text = "패치 적용`r`n{1단계} 앞`r`n한글 명령줄`r`n{2단계} 뒤`r`n영문 ls"
    $box.CaretIndex = $box.Text.IndexOf('한글') + 1; & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'command' }
    Edit-WtTestFile $insertFront
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $renumbered = $box.Text.Replace("`r`n", '/')
    Close-WtTestCell
    $keptFlag = & $flags2
    [void](Open-WtTestCell 'c3d4/body'); $box = Get-WtTestBox; $box.CaretIndex = $box.Text.IndexOf('한글 명령줄') + '한글 명령줄'.Length
    & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'text' }
    $i = $box.CaretIndex; $box.Select($i, 0); $box.SelectedText = "`r`n한글 명령줄"
    Close-WtTestCell
    $asText = & $flags2
    Assert-WtTest 'WPF 고치는 칸의 명령 표시: 합치기로 번호를 여럿 다시 써도 남고, 글로 바꾼 줄과 같은 글을 새로 쳐도 옛 표시가 붙지 않는다' (
        $renumbered -ceq '패치 적용/{2단계} 앞/한글 명령줄/{3단계} 뒤/영문 ls' -and $keptFlag -ceq '{단계:a1b2} 앞,한글 명령줄=True,{단계:b2c3} 뒤,영문 ls' -and $asText -ceq '{단계:a1b2} 앞,한글 명령줄,한글 명령줄,{단계:b2c3} 뒤,영문 ls') "$renumbered / $keptFlag / $asText"

    # 이름 아래 빈 줄
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { Invoke-WtPlanAct 'insert' 3 }; Sync-WtTestView 1
    $newStep = $doc.Edit.Cell.Step
    $box = Get-WtTestBox; $box.Text = "백업`r`n"; $box.CaretIndex = $box.Text.Length
    & $docMod { Update-WtPlanBoxMenu $script:doc.Edit }
    $blankMenu = @($doc.Edit.Menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '명령으로' })[0].IsEnabled
    & $docMod { Invoke-WtPlanBoxAction $script:doc.Edit 'command' }; Close-WtTestCell
    $blankLine = (Get-WtTestSaved $rest.id).steps[3].lines
    $blankSaved = "$($blankLine.Count)|$($blankLine[0].text)|$($blankLine[0].command)"
    [void](Open-WtTestCell "$newStep/body"); $blankSaved += "|$((Get-WtTestBox).Text.Replace("`r`n", '/'))"
    (Get-WtTestBox).Text = '백업'; Close-WtTestCell; $blankSaved += "|$(@((Get-WtTestSaved $rest.id).steps[3].lines).Count)"
    Assert-WtTest 'WPF 단계 상세: 이름 아래 빈 줄 하나도 줄이다(명령으로를 쓸 수 있고 닫아도 남으며, 줄을 지우면 없어짐)' ($blankMenu -and $blankSaved -ceq '1||True|백업/|0') "$blankMenu / $blankSaved"

    # 조합 중 Shift+Enter · 거른 것이 없을 때의 줄바꿈
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $typeAt = { param($word) [void](Open-WtTestCell 'b2c3/body'); $b = Get-WtTestBox; $b.CaretIndex = $b.Text.Length; Add-WtTestTyping ' @'; Send-WtTestComposition 'PreviewTextInputStart'; Send-WtTestComposition 'PreviewTextInputUpdate' $word; Add-WtTestTyping $word }
    $imeBreak = @(foreach ($case in @('패', 'None'), @('패', 'Shift'), @('쀍', 'None')) {
            & $typeAt $case[0]
            Set-WtTestMods $case[1]; [void](Send-WtTestImeKey 'Return'); Set-WtTestMods
            Send-WtTestComposition 'PreviewTextInput' $case[0]; Add-WtTestImeBreak
            Sync-WtTestView 1
            ((Get-WtTestBox).Text -split "`r`n" | Select-Object -Skip 2) -join '/'
            Close-WtTestCell -Cancel
        }) -join ' | '
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = '조합 중'
    Set-WtTestMods 'Shift'; [void](Send-WtTestImeKey 'Return'); Set-WtTestMods; Sync-WtTestView 1
    $imeOne = $null -ne $doc.Edit; Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 한글 조합 중 Enter: 고른 것이 있으면 입력기의 줄바꿈을 빼고 넣고, Shift+Enter와 거른 것이 없을 때는 줄바꿈이 그대로이며, 한 줄 칸은 Shift+Enter로 닫히지 않는다' (
        $imeBreak -ceq '비정상 시 {1단계} 복구 {3단계} | 비정상 시 {1단계} 복구 @패/ | 비정상 시 {1단계} 복구 @쀍/' -and $imeOne) "$imeBreak / $imeOne"

    # @ 마우스 선택 때 중간 글
    & $mod { $script:testDrafts = 0; $script:realDraft = (Get-Item function:Save-WtPlanDraft).ScriptBlock; function script:Save-WtPlanDraft { $script:testDrafts++; & $script:realDraft } }
    & $typeAt '패'
    $pick13 = @($doc.Edit.Suggest.List.ItemsSource | Where-Object Label -CEQ '패치 적용')[0]
    & $docMod { param($s, $i) Select-WtPlanSuggest $s $i } $doc.Edit $pick13
    $middle = "$(& $mod { $script:testDrafts })|$(($doc.Edit.Box.Text -split "`r`n")[-1])|$((Get-WtTestStored 'b2c3/body').Contains('@'))"
    Close-WtTestCell -Cancel
    & $mod { Set-Item function:script:Save-WtPlanDraft $script:realDraft }
    Assert-WtTest 'WPF @ 메뉴 마우스: 조합을 끝내려고 포커스를 떼는 동안 중간 글을 저장하지 않는다' ($middle -ceq '0|비정상 시 {1단계} 복구 {3단계}|False') $middle

    # 확인 줄: 고치던 중 누르기
    $two = New-WtTestPlan '같은 날짜 둘' '2026-12-04' @((New-WtTestStep 'a1b2' '작업' '하나' @('2026-11-20 백업', '2026-11-20 삭제')))
    $two.copiedFrom = [pscustomobject]@{ id = 'x'; dates = @('2026-11-20') }
    $dateRow = { param($n) @(& $sideMod { $script:side.Rows } | Where-Object { $_.Issue.Check -ceq '지난 계획서 날짜' })[$n] }
    $allowCases = @(foreach ($case in @("하나`r`n{작업일} 백업`r`n2026-11-20 삭제", 0), @("하나`r`n2026-11-20 삭제", 0), @("하나`r`n{작업일} 백업`r`n2026-11-20 삭제", 1), @("하나`r`n2026-11-20 백업 끝`r`n2026-11-20 삭제", 0)) {
            $script:restCount++; [void](New-WtTestStore "workplan-two$($script:restCount)" @($two)); Set-WtSetting 'workplan.last' $two.id; [void](Open-WtTestView); $doc = Get-WtTestDoc
            [void](Open-WtTestCell 'a1b2/body'); (Get-WtTestBox).Text = $case[0]
            Invoke-WtTestClick (& $dateRow $case[1]).Allow
            @((Get-WtTestSaved $two.id).allowed | ForEach-Object text) -join ';'
        }) -join ' | '
    $script:restCount++; [void](New-WtTestStore "workplan-two$($script:restCount)" @($two)); Set-WtSetting 'workplan.last' $two.id; [void](Open-WtTestView); $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'a1b2/body'); (Get-WtTestBox).Text = "하나`r`n앞에 더한 줄`r`n2026-11-20 백업`r`n2026-11-20 삭제"
    Invoke-WtTestClick (& $dateRow 1).Button; Sync-WtTestView 1
    $jump = "$($doc.Edit.Box.SelectedText)|$(($doc.Edit.Box.Text.Substring(0, $doc.Edit.Box.SelectionStart) -split "`r`n").Count)"
    (Get-WtTestBox).Text = "하나`r`n앞에 더한 줄`r`n2026-11-20 백업"
    Invoke-WtTestClick (& $dateRow 1).Button; Sync-WtTestView 1
    $jump += "|$(if ($doc.Edit) { $doc.Edit.Box.SelectedText } else { '닫힘' })"
    if ($doc.Edit) { Close-WtTestCell }
    Assert-WtTest 'WPF 확인: 고치던 중에 누른 괜찮음 · 줄은 지금 글에서 같은 것을 가리키고, 이미 고쳤으면 다른 줄을 넘기거나 고르지 않는다' (
        $allowCases -ceq ' |  | 2026-11-20 삭제 | 2026-11-20 백업 끝' -and $jump -ceq '2026-11-20|4|닫힘') "$allowCases / $jump"

    # 목차 끌기
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $sideMod { $script:side.Tabs['steps'].IsChecked = $true }; Sync-WtTestView
    $escDrag = & $sideMod { $script:side.List.SelectedItem = $null; $script:side.Drag = @{ Id = 'b2c3'; Edge = -1; Before = '' }; Start-WtPlanOutlineScroll; $ok = Invoke-WtPlanOutlineKey ([System.Windows.Input.Key]::Escape) $null ([System.Windows.Input.ModifierKeys]::None); "$ok|$($null -eq $script:side.Drag)|$($script:side.Timer.IsEnabled)" }
    $noCapture = & $sideMod { function script:Set-WtPlanOutlineCapture { $false }; Start-WtPlanOutlineDrag 'b2c3'; "$($null -eq $script:side.Drag)|$($script:side.Timer.IsEnabled)" }
    & $sideMod { function script:Set-WtPlanOutlineCapture { $script:side.List.CaptureMouse() } }
    & $sideMod { $script:side.Tabs['checks'].IsChecked = $true }
    Assert-WtTest 'WPF 단계 목차: 끄는 중에는 고른 줄이 없어도 Esc로 취소하고, 마우스를 잡지 못하면 끌기를 시작하지 않는다' ($escDrag -ceq 'True|True|False' -and $noCapture -ceq 'True|False') "$escDrag / $noCapture"

    # 없어진 단계의 메뉴 · 바깥에서 지운 단계의 포커스와 알림
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Send-WtTestMenu $doc.Cells['b2c3/body'].Button)
    $stale = @(foreach ($item in $doc.Paper.ContextMenu.Items) { if ($item -is [System.Windows.Controls.MenuItem]) { if ($item.Items.Count) { $item.Items[0] } else { $item } } })
    [void]$doc.Rows['b2c3'].No.Focus()
    & $mod { Invoke-WtPlanAct 'shift' @('c3d4', -1); Invoke-WtPlanAct 'shift' @('c3d4', 1) }; $noticeBefore = [bool](Get-WtTestNotice)
    [void]$doc.Rows['b2c3'].No.Focus()
    Edit-WtTestFile { param($items) foreach ($x in $items) { if ($x.id -ceq $rest.id) { $x.steps = @($x.steps | Where-Object id -CNE 'b2c3') }; $x } }
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    $lostFocus = "$noticeBefore|$([bool](Get-WtTestNotice))|$($doc.Cells['title'].Button.IsKeyboardFocused)|$($doc.Current)|$(& $mod { $script:ui.AddStep.ToolTip })"
    foreach ($item in $stale) { try { $item.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)) } catch { & $mod { param($m) $script:testErrors.Add($m) } "$($item.Header): $($_.Exception.Message)" } }
    & $mod { foreach ($pair in @('command', @{ Key = 'b2c3/body'; Line = 0; Command = $true }), @('blank', @{ Key = 'b2c3/body'; Line = 1; Start = 0; Length = 5; To = '{현장}' })) { try { Invoke-WtPlanAct $pair[0] $pair[1] } catch { $script:testErrors.Add("$($pair[0]): $($_.Exception.Message)") } } }
    $staleState = "$(Get-WtTestHeads)|$((Get-WtTestMods) -join ';')"
    & $mod { $script:testErrors.Clear() }
    & $docMod { $e = Get-WtPlanEdges; Update-WtPlanHandles 10 ($e[1] - 4) }
    Edit-WtTestFile $insertFront
    $plusBefore = $doc.Plus.Tag
    & $mod { Update-WtPlanView }; Sync-WtTestView 1
    Invoke-WtTestClick $doc.Plus; Sync-WtTestView 1; Close-WtTestCell
    $ids = @((Get-WtTestPlan).steps | ForEach-Object id)
    $plusAt = "$($ids[0..1] -join ',')|$($ids[3])|$($ids.Count)"
    Assert-WtTest 'WPF 바깥 변경: 없어진 단계의 메뉴는 아무 일도 하지 않고, 포커스 · 알림 · 단계 추가 자리를 정리하며, 줄 사이 +는 보던 단계 옆에 넣는다' (
        $lostFocus -ceq 'True|False|True||맨 뒤에 단계 추가' -and $staleState -ceq '1사전:a1b2,2작업:c3d4|' -and $plusAt -ceq 'x000,a1b2|c3d4|4') "$lostFocus / $staleState / $plusAt"

    # 빠른 키 입력으로 단계 넣기
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $mod { Invoke-WtPlanAct 'insert' 3 }; Sync-WtTestView 1
    $quick = @(foreach ($n in 1..12) {
            (Get-WtTestBox).Text = "n`r`nls"
            [void](Send-WtTestKey 'Return' 'Control')
            [void](Send-WtTestMenu $doc.Cells["$($doc.Current)/body"].Button)
            $item = @($doc.Paper.ContextMenu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] })[1]
            $item.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)); Sync-WtTestView 1
            "$($item.Header)"
        }) | Select-Object -Unique
    Close-WtTestCell
    $phases = (@((Get-WtTestPlan).steps | Select-Object -Skip 3 | ForEach-Object phase) | Select-Object -Unique) -join ','
    Assert-WtTest 'WPF 빠른 입력: 칸을 닫고 메뉴로 아래에 단계를 잇달아 넣으면 모두 들어가고 구간이 그대로다' ($quick -ceq '아래에 단계 추가' -and $phases -ceq '작업' -and @((Get-WtTestPlan).steps).Count -eq 16 -and -not (Get-WtTestMods).Count) "$quick / $phases / $(@((Get-WtTestPlan).steps).Count) / $((Get-WtTestMods) -join ';')"

    # 키보드로 연 문서 메뉴는 고른 칸 아래에 연다(멈춰 있는 마우스를 보지 않게 하는 것은 공통: core/Ui.psm1)
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Send-WtTestMenu $doc.Cells['b2c3/body'].Button)
    Assert-WtTest 'WPF 메뉴: 키보드로 연 문서 메뉴는 고른 칸 아래에 연다' ([string][System.Windows.Controls.ContextMenuService]::GetPlacement($doc.Paper) -ceq 'Bottom') ([System.Windows.Controls.ContextMenuService]::GetPlacement($doc.Paper))
    Assert-WtTest 'WPF 작업계획서: 쉬었다 닫기 · 합치기 · 메뉴를 돌리는 동안 뜻밖의 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')

    # ---- docx 만들기 ---------------------------------------------------------------------------------
    # 파일은 임시 폴더에만 쓴다. 여는 것 · 클립보드 · 묻는 창은 바꿔 끼워 부른 것만 본다
    Reset-WtTestRest
    $docxRoot = $tests[$tests.Count - 1].Root; $docxOut = Join-Path $docxRoot 'docx 결과'
    & $mod {
        $script:testOpens = [System.Collections.Generic.List[string]]::new(); function script:Open-WtPath { param($Path, [switch]$Reveal, $NotFound) $script:testOpens.Add("$(if ($Reveal) { '보기' } else { '열기' }) $Path $($NotFound -like '찾을 수 없습니다*')") }
        $script:testClip = ''; $script:realClipboard = $script:setClipboard; $script:setClipboard = { param($Text) $script:testClip = $Text }
        $script:testChoice = 'cancel'; $script:testAsks = [System.Collections.Generic.List[string]]::new(); function script:Read-WtPlanDocxChoice { param($Title, $Lines) $script:testAsks.Add("$Title|$($Lines -join '|')"); $script:testChoice }
    }
    function Wait-WtTestDocx { $limit = [datetime]::UtcNow.AddSeconds(15); do { Sync-WtTestView 1; Update-WtWork; Start-Sleep -Milliseconds 5 } while ((& $mod { $script:making }) -and [datetime]::UtcNow -lt $limit); Sync-WtTestView 1 }
    function Invoke-WtTestDocx { Invoke-WtTestClick (& $mod { $script:ui.Docx }); Wait-WtTestDocx }
    function Get-WtTestDocxLook { & $mod { "$([int]$script:ui.Docx.IsEnabled)|$($script:ui.Docx.ToolTip)" } }
    function Get-WtTestDocxFiles { @(Get-ChildItem -LiteralPath $docxOut -Force -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object Name) -join ',' }
    function Get-WtTestNoticeLook { & $mod { "$($script:ui.NoticeText.Text)|$($script:ui.Notice.Visibility)|$($script:ui.NoticeUndo.Visibility)|$($script:ui.NoticeOpen.Visibility)|$($script:ui.NoticeReveal.Visibility)" } }
    function Get-WtTestBuilds($Id = $rest.id) { Wait-WtTestWrites; @((Get-WtTestSaved $Id).builds | ForEach-Object { "$($_.n):$([System.IO.Path]::GetFileName($_.path))" }) -join ',' }
    function Reset-WtTestDocx { Reset-WtTestRest; Set-WtSetting 'workplan.outFolder' $docxOut; & $mod { Update-WtPlanDocx; $script:testAsks.Clear(); $script:testOpens.Clear(); $script:testChoice = 'cancel'; $script:testFail = $false } }
    try {
        # 누를 수 없는 이유
        Reset-WtTestDocx; $doc = Get-WtTestDoc
        $looks = @(Get-WtTestDocxLook)
        [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = ''; Close-WtTestCell; Sync-WtTestView 1; $looks += Get-WtTestDocxLook
        [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '12/45'; Close-WtTestCell; Sync-WtTestView 1; $looks += Get-WtTestDocxLook
        [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-04'; Close-WtTestCell; Sync-WtTestView 1; & $mod { Invoke-WtPlanCheck }; $looks += Get-WtTestDocxLook
        & $mod { Invoke-WtPlanAct 'remove' 'a1b2'; Invoke-WtPlanCheck }; $looks += Get-WtTestDocxLook
        $titleOnly = & $mod { $script:readOnly = $true; $script:problem = '새 버전'; Update-WtPlanDocx; $x = "$([int]$script:ui.Docx.IsEnabled)|$($script:ui.Docx.ToolTip)"; $script:readOnly = $false; $script:problem = ''; Update-WtPlanDocx; $x }
        Assert-WtTest 'WPF docx: 작업 일자가 없거나 못 읽은 글이거나 없는 단계를 가리키거나 고칠 수 없으면 비활성이고 이유가 툴팁이다' (
            ($looks -join ' / ') -ceq "1|저장 폴더: $docxOut / 0|작업 일자를 적으면 만들 수 있습니다. / 0|작업 일자를 날짜로 읽지 못했습니다. / 1|저장 폴더: $docxOut / 0|없는 단계를 가리키는 곳이 1곳 있습니다." -and $titleOnly -ceq '0|고칠 수 없는 계획서라 만들지 않습니다. (새 버전)' -and
            (& $mod { [System.Windows.Controls.ToolTipService]::GetShowOnDisabled($script:ui.Docx) })) "$($looks -join ' / ') / $titleOnly"

        # 만들기: 열린 칸의 글까지 저장한 것으로, 새 파일 하나, 두 번 눌러도 하나, 만든 파일에 적고 알린다. Word를 켜거나 열지 않는다
        Reset-WtTestDocx; $doc = Get-WtTestDoc
        [void](Open-WtTestCell 'reason'); (Get-WtTestBox).Text = '친 이유 {작업일8}'
        $before = Get-WtTestPlan
        Invoke-WtTestClick (& $mod { $script:ui.Docx }); Invoke-WtTestClick (& $mod { $script:ui.Docx }); Wait-WtTestDocx
        $files = Get-WtTestDocxFiles; $notice = Get-WtTestNoticeLook; $builds = Get-WtTestBuilds
        $stored = (Get-WtTestSaved $rest.id).fields.reason
        $zip = [System.IO.Compression.ZipFile]::OpenRead((Join-Path $docxOut ($files -split ',')[0]))
        try { $reader = [System.IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open()); $inside = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
        $side1 = & $sideMod { "$($script:side.Builds.Count)|$($script:side.Builds[0].Texts[0][0].Text)|$($script:side.Builds[0].Row.IsEnabled)" }
        $undoLeft = & $mod { $script:undo.Count }
        $undone = & $mod { Invoke-WtPlanUndo $script:undo $script:redo }
        $afterUndo = "$(Get-WtTestBuilds)|$((Get-WtTestPlan).fields.reason -ceq $before.fields.reason)"
        $stem = "작업계획서_$($rest.title -replace ' ', '_')_20261204_v"
        Assert-WtTest 'WPF docx: 열린 칸을 닫고 저장한 글로 새 파일 하나를 만들고(두 번 눌러도 하나), 만든 파일에 적고 알린다. 실행 취소로 기록이 빠지지 않는다' (
            $files -ceq "${stem}1.docx" -and $builds -ceq "1:${stem}1.docx" -and $stored -ceq '친 이유 {작업일8}' -and $inside.Contains('>친 이유 </w:t>') -and $inside.Contains('>20261204</w:t>') -and $notice -ceq 'v1을 저장했습니다.|Visible|Collapsed|Visible|Visible' -and
            $side1 -ceq '1|v1|True' -and $undoLeft -eq 1 -and $undone -and $afterUndo -ceq "1:${stem}1.docx|True" -and -not (& $mod { $script:testOpens.Count }) -and -not (Get-WtTestMods).Count) "$files / $builds / $stored / $notice / $side1 / $undoLeft $afterUndo / $((Get-WtTestMods) -join ';')"
        # 다시 만들면 다음 번호, 알림의 열기 · 폴더에서 보기, 오른쪽 줄의 열기 · 메뉴
        Invoke-WtTestDocx
        $second = "$(Get-WtTestBuilds)|$((Get-WtTestNoticeLook).Split('|')[0])"
        Invoke-WtTestClick (& $mod { $script:ui.NoticeOpen }); Invoke-WtTestClick (& $mod { $script:ui.NoticeReveal })
        $rowsNow = & $sideMod { , $script:side.Builds.ToArray() }
        Invoke-WtTestClick $rowsNow[1].Row
        $menuHeads = @($rowsNow[1].Row.ContextMenu.Items | ForEach-Object { [string]$_.Header }) -join ','
        foreach ($item in $rowsNow[1].Row.ContextMenu.Items) { $item.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)) }
        $opens = & $mod { $script:testOpens -join ' ; ' }; $clip = & $mod { $script:testClip }
        $p1 = Join-Path $docxOut "${stem}1.docx"; $p2 = Join-Path $docxOut "${stem}2.docx"
        Assert-WtTest 'WPF docx: 다음 번호로 만들고, 알림과 만든 파일 줄의 열기 · 폴더에서 보기 · 경로 복사가 그 파일로 간다' ($second -ceq "1:${stem}1.docx,2:${stem}2.docx|v2를 저장했습니다." -and $menuHeads -ceq '폴더에서 보기,경로 복사' -and
            $opens -ceq "열기 $p2 True ; 보기 $p2 True ; 열기 $p1 True ; 보기 $p1 True" -and $clip -ceq $p1 -and $rowsNow[0].Texts[0][0].Text -ceq 'v2') "$second / $menuHeads / $opens / $clip"
        # 없어진 파일은 비활성과 이유. 다시 있으면 풀린다
        $moved = Join-Path $docxRoot '옮긴.docx'
        [System.IO.File]::Move($p1, $moved)
        & $sideMod { Test-WtPlanBuilds -Again }; $limit = [datetime]::UtcNow.AddSeconds(5); while ((& $sideMod { $script:side.Builds[1].Row.IsEnabled }) -and [datetime]::UtcNow -lt $limit) { Update-WtWork; Start-Sleep -Milliseconds 10 }
        $gone = & $sideMod { "$($script:side.Builds[0].Row.IsEnabled)|$($script:side.Builds[1].Row.IsEnabled)|$($script:side.Builds[1].Row.ToolTip.Split([char]10)[0])|$([System.Windows.Controls.ToolTipService]::GetShowOnDisabled($script:side.Builds[1].Row))" }
        [System.IO.File]::Move($moved, $p1)
        & $sideMod { Test-WtPlanBuilds -Again }; $limit = [datetime]::UtcNow.AddSeconds(5); while (-not (& $sideMod { $script:side.Builds[1].Row.IsEnabled }) -and [datetime]::UtcNow -lt $limit) { Update-WtWork; Start-Sleep -Milliseconds 10 }
        $back = & $sideMod { "$($script:side.Builds[1].Row.IsEnabled)" }
        Assert-WtTest 'WPF docx: 만든 파일이 없어지면 그 줄만 비활성이고 이유가 툴팁이며, 다시 있으면 풀린다' ($gone -ceq 'True|False|파일을 찾지 못했습니다. 옮기거나 지웠거나 연결되지 않은 폴더입니다.|True' -and $back -ceq 'True') "$gone / $back"

        # 묻는 창: 지난 날짜 · 다른 오류. 경고만 있으면 묻지 않는다
        Reset-WtTestDocx; $doc = Get-WtTestDoc
        Set-WtTestCell 'reason' '확인 [   ]'; & $mod { Invoke-WtPlanCheck }
        $warn = & $mod { "$(@($script:issues | Where-Object Level -CEQ 'warning').Count)|$(@($script:issues | Where-Object Level -CEQ 'error').Count)" }
        Invoke-WtTestDocx; $warn += "|$(& $mod { $script:testAsks.Count })|$(@((Get-WtTestSaved $rest.id).builds).Count)"
        Set-WtTestCell 'impact' '2026-12-04 (월) 확인'; & $mod { Invoke-WtPlanCheck }
        $countBefore = (Get-WtTestDocxFiles).Split(',').Count
        Invoke-WtTestDocx; $asked = & $mod { $script:testAsks -join ' ; ' }; $canceled = (Get-WtTestDocxFiles).Split(',').Count -eq $countBefore
        & $mod { $script:testAsks.Clear(); $script:testChoice = 'fix' }; Invoke-WtTestDocx; $fixCell = (Get-WtTestDoc).Edit.Cell.Key; $fixSelect = (Get-WtTestBox).SelectedText; Close-WtTestCell
        & $mod { $script:testChoice = 'make' }; Invoke-WtTestDocx; $madeAnyway = (Get-WtTestDocxFiles).Split(',').Count -eq $countBefore + 1
        Set-WtTestCell 'date' '2026-09-04'; & $mod { $script:testAsks.Clear(); $script:testChoice = 'fix' }
        Invoke-WtTestDocx; $askedPast = & $mod { $script:testAsks -join ' ; ' }; $fixDate = (Get-WtTestDoc).Edit.Cell.Key; Close-WtTestCell
        Assert-WtTest 'WPF docx: 오류가 남았거나 작업 일자가 지났으면(만든 적이 있어도) 묻고, 고치기는 첫 오류 자리, 이대로 만들기는 만들고, 취소는 만들지 않는다' (
            $asked -ceq '오류가 1건 있습니다. 이대로 만들까요?|요일 1건' -and $canceled -and $fixCell -ceq 'impact' -and $fixSelect -ceq '(월)' -and $warn -ceq '1|0|0|1' -and $madeAnyway -and
            $askedPast -ceq '작업 일자가 86일 지났습니다. 이대로 만들까요?|작업 일자 2026-09-04 (금), 오늘 2026-11-29 (일)|요일 1건' -and $fixDate -ceq 'date') "$warn / $asked / $canceled / $fixCell $fixSelect / $madeAnyway / $askedPast / $fixDate"
        $dialog = & $mod { New-WtPlanDocxDialog '제목' @('첫 줄', '둘째 줄') }
        $dialogLook = "$(@(Get-WtTestTexts $dialog.Window.Content) -join '|') / $(@($dialog.Buttons.Children | ForEach-Object { "$([string]$_.Content)$([int]$_.IsDefault)$([int]$_.IsCancel)" }) -join ' ')"
        $dialog.Window.Close()
        Assert-WtTest 'WPF docx 묻는 창: 제목 · 오류 줄 · 고치기(기본) · 이대로 만들기 · 취소(Esc)' ($dialogLook -ceq '제목|첫 줄|둘째 줄| / 고치기10 이대로 만들기00 취소01') $dialogLook

        # 저장하지 못했으면 만들지 않는다 · 폴더에 쓰지 못함 · 만든 뒤 기록을 저장하지 못함
        Reset-WtTestDocx; $count = (Get-WtTestDocxFiles).Split(',').Count
        Set-WtTestCell 'reason' '저장 안 될 글'
        & $mod { $script:testFail = $true; $script:dirty = $true }; Invoke-WtTestDocx
        $notSaved = "$((Get-WtTestNoticeLook).Split('|')[0])|$((Get-WtTestDocxFiles).Split(',').Count -eq $count)|$(& $mod { $null -eq $script:making })"
        & $mod { $script:testFail = $false; [void](Save-WtPlanNow) }
        $blockFile = Join-Path $docxRoot 'docx 막힘'; [System.IO.File]::WriteAllText($blockFile, '파일')
        Set-WtSetting 'workplan.outFolder' $blockFile; Invoke-WtTestDocx
        $noFolder = "$((Get-WtTestNoticeLook).Split('|')[0])"; $noBuild = Get-WtTestBuilds
        Set-WtSetting 'workplan.outFolder' $docxOut
        & $mod { $script:realDone = ${function:Complete-WtPlanDocx}; function script:Complete-WtPlanDocx { param($Result) $script:testFail = $true; & $script:realDone $Result } }
        try { Invoke-WtTestDocx } finally { & $mod { Set-Item function:script:Complete-WtPlanDocx $script:realDone } }
        $lost = "$(Get-WtTestNoticeLook)|$(Get-WtTestStatus)"; $lostPath = & $mod { $script:notice.Path }; $lostBuilds = Get-WtTestBuilds
        & $mod { $script:testFail = $false; [void](Save-WtPlanNow) }; $laterBuilds = Get-WtTestBuilds
        $lostName = [System.IO.Path]::GetFileName($lostPath)
        Assert-WtTest 'WPF docx: 계획서를 저장하지 못했으면 만들지 않고, 폴더에 쓰지 못하면 이유를, 파일만 저장됐으면 파일 이름을 알리며 기록은 다음 저장에 남는다' (
            $notSaved -ceq '계획서를 저장하지 못해 docx를 만들지 않았습니다.|True|True' -and $noFolder -like 'docx를 만들지 못했습니다. *' -and $noBuild -ceq '' -and
            $lost -ceq "파일은 저장했지만 계획서에 적지 못했습니다: $lostName|Visible|Collapsed|Visible|Visible|저장하지 못했습니다" -and (Test-Path -LiteralPath $lostPath) -and $lostBuilds -ceq '' -and $laterBuilds -like "*:$lostName") "$notSaved / $noFolder / $noBuild / $lost / $lostBuilds / $laterBuilds"

        # 느린 폴더: 그동안 글을 치고 다른 계획서로 옮겨도 되고, 또 눌러도 하나이며, 만든 계획서에 적는다
        Reset-WtTestDocx
        $storage = Get-Module Storage
        $realOutput = & $storage { $script:io.Output }
        $gate = New-WtTestGate
        try {
            & $storage { param($real) $script:io.Output = "`$given = `$args; `$g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]`$g.Entered.Set(); [void]`$g.Gate.WaitOne(); & {`n$real`n} @given" } $realOutput
            Invoke-WtTestClick (& $mod { $script:ui.Docx })
            $limit = [datetime]::UtcNow.AddSeconds(5); while (-not $gate.Entered.WaitOne(0) -and [datetime]::UtcNow -lt $limit) { Sync-WtTestView 1; Start-Sleep -Milliseconds 5 }
            $waiting = "$((Get-WtTestNoticeLook).Split('|')[0])|$(& $mod { $null -ne $script:making.Work })|$(& $mod { $script:ui.Docx.IsEnabled })"
            Invoke-WtTestClick (& $mod { $script:ui.Docx })
            [void](Open-WtTestCell 'impact'); (Get-WtTestBox).Text = '기다리며 친 글'
            & $mod { param($id) Open-WtPlanItem $id } $other.id; Sync-WtTestView 1
            [void]$gate.Gate.Set(); Wait-WtTestDocx
            $moved = "$((Get-WtTestNoticeLook).Split('|')[0])|$(& $mod { $script:planId -ceq $args[0] } $other.id)|$((Get-WtTestSaved $rest.id).fields.impact)|$(@((Get-WtTestSaved $rest.id).builds).Count)|$(@((Get-WtTestSaved $other.id).builds).Count)"
        } finally { Remove-WtTestGate $gate; & $storage { param($real) $script:io.Output = $real } $realOutput }
        Assert-WtTest 'WPF docx: 느린 폴더에서도 글을 치고 다른 계획서로 옮길 수 있고, 또 눌러도 하나이며, 만든 계획서에 적는다' ($waiting -ceq 'docx를 만드는 중…|True|True' -and $moved -like "「$($rest.title)」 v*저장했습니다.|True|기다리며 친 글|1|0") "$waiting / $moved"
        # 만드는 사이 계획서를 지웠다 · 끝내기
        Reset-WtTestDocx
        & $mod { $script:realDone = ${function:Complete-WtPlanDocx}; function script:Complete-WtPlanDocx { param($Result) Remove-WtPlanItem $script:planId; & $script:realDone $Result } }
        try { Invoke-WtTestDocx } finally { & $mod { Set-Item function:script:Complete-WtPlanDocx $script:realDone } }
        $deleted = (Get-WtTestNoticeLook).Split('|')[0]
        $exits = foreach ($slowMs in 0, 600) {
            Reset-WtTestDocx
            & $storage { param($real, $ms) $script:io.Output = "`$given = `$args; [System.Threading.Thread]::Sleep($ms); & {`n$real`n} @given" } $realOutput $slowMs
            try {
                Invoke-WtTestClick (& $mod { $script:ui.Docx })
                if ($slowMs) { $limit = [datetime]::UtcNow.AddSeconds(5); while (-not (& $mod { $script:making.Work }) -and [datetime]::UtcNow -lt $limit) { Sync-WtTestView 1 } }   # 쓰는 중
                & $mod { Stop-WtPlan }; Wait-WtTestWrites
            } finally { & $storage { param($real) $script:io.Output = $real } $realOutput }
            "$(& $mod { $null -eq $script:making })|$(@((Get-WtTestSaved $rest.id).builds).Count)"
        }
        $atExit = $exits -join ' '
        Assert-WtTest 'WPF docx: 만드는 사이 계획서를 지웠으면 파일 이름을 알리고, 만들다 끝내면 마저 써서 적는다' ($deleted -like '파일은 저장했지만 계획서에 적지 못했습니다: *.docx' -and $atExit -ceq 'True|1 True|1') "$deleted / $atExit"
        Assert-WtTest 'WPF docx: 임시 파일이 남지 않고 뜻밖의 오류가 없었다' (-not @(Get-ChildItem -LiteralPath $docxOut -Force -Filter '~*').Count -and -not (Get-WtTestMods).Count) ((Get-WtTestMods) -join ';')
    } finally {
        & $mod { $script:setClipboard = $script:realClipboard }
        Set-WtSetting 'workplan.outFolder' ''
    }

    # ---- 실사용 베타(11-30)에서 나온 것 -----------------------------------------------------------------
    # 지운 계획서: 알림이 사라진 뒤에도 + 메뉴의 「지운 계획서」에서 되살린다. 알림이 보이는 동안은 Ctrl+Z로
    Reset-WtTestRest
    function Get-WtTestAddMenu { [void](Send-WtTestMenu (& $mod { $script:listUi.Add })); , @((& $mod { $script:listUi.Add.ContextMenu }).Items) }
    function Get-WtTestDeletedHeads { $head = @((Get-WtTestAddMenu) | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '지운 계획서' })[0]; if ($head) { (@($head.Items | ForEach-Object { "$($_.Header):$($_.InputGestureText)" }) -join ',') } }
    $goneNone = Get-WtTestDeletedHeads
    & $mod { param($id) Remove-WtPlanItem $id } $rest.id
    & $mod { Hide-WtPlanNotice }
    $goneOne = Get-WtTestDeletedHeads
    $head = @((Get-WtTestAddMenu) | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '지운 계획서' })[0]
    $head.Items[0].RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)); Sync-WtTestView 1
    $goneBack = "$(& $mod { $script:planId -ceq $args[0] } $rest.id)|$(Get-WtTestDeletedHeads)|$(-not (Test-WtDeleted (Get-WtTestSaved $rest.id)))"
    # 열넷을 지우면 최근 열 개
    $many = @(1..14 | ForEach-Object { New-WtTestPlan "지울 $_" '2026-12-04' })
    Edit-WtTestFile { param($items) $items; $many }; & $mod { Update-WtPlanView }
    $stampAt = 0
    & $mod { $script:realStamp = ${function:Get-WtStamp}; $script:testStampAt = 0; function script:Get-WtStamp { $script:testStampAt++; '2026-11-29T10:{0:00}:00+09:00' -f $script:testStampAt } }
    try { foreach ($plan in $many) { & $mod { param($id) Remove-WtPlanItem $id } $plan.id } } finally { & $mod { Remove-Item function:script:Get-WtStamp } }
    $goneMany = (Get-WtTestDeletedHeads) -split ','
    Assert-WtTest 'WPF 지운 계획서: 알림이 사라진 뒤에도 + 메뉴에서 최근 지운 것부터 열 개까지 보이고, 고르면 되살려 연다' (
        $null -eq $goneNone -and $goneOne -match "^$([regex]::Escape($rest.title)):11월 \d+일|^$([regex]::Escape($rest.title)):" -and $goneBack -ceq 'True||True' -and $goneMany.Count -eq 10 -and $goneMany[0] -like '지울 14:*' -and $goneMany[9] -like '지울 5:*') "$goneNone / $goneOne / $goneBack / $($goneMany -join ' ')"
    Reset-WtTestRest
    & $mod { param($id) Remove-WtPlanItem $id } $rest.id
    $zKey = & $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Z) ([System.Windows.Input.ModifierKeys]::Control) }
    $zBack = "$zKey|$(& $mod { $script:planId -ceq $args[0] } $rest.id)"
    # 지운 뒤 지금 계획서를 고쳤으면 Ctrl+Z는 그 계획서의 실행 취소다. 알림이 사라진 뒤에도 되살리지 않는다
    & $mod { param($id) Remove-WtPlanItem $id } $rest.id
    Set-WtTestCell 'reason' '남은 것을 고침'
    $zPlan = "$(& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Z) ([System.Windows.Input.ModifierKeys]::Control) })|$(& $mod { $script:planId -ceq $args[0] } $other.id)|$((Get-WtTestPlan).fields.reason -cne '남은 것을 고침')"
    & $mod { Hide-WtPlanNotice }
    $zLate = "$(& $mod { Invoke-WtPlanKey ([System.Windows.Input.Key]::Z) ([System.Windows.Input.ModifierKeys]::Control) })|$(& $mod { $script:planId -ceq $args[0] } $other.id)"
    Assert-WtTest 'WPF 지운 계획서: 지운 알림이 보이는 동안 Ctrl+Z로 되살리고, 그 뒤 고쳤으면 지금 계획서의 실행 취소다' ($zBack -ceq 'True|True' -and $zPlan -ceq 'True|True|True' -and $zLate -ceq 'False|True') "$zBack / $zPlan / $zLate"

    # 빈칸뿐인 칸은 어느 길로 열어도 모두 고른다
    Reset-WtTestRest; $doc = Get-WtTestDoc
    Set-WtTestCell 'impact' '[   ]'; Set-WtTestCell 'number' '[      ]'; Set-WtTestCell 'c3d4/body' '[   ]'; Set-WtTestCell 'reason' '앞 [   ] 뒤 [   ]'
    function Get-WtTestPicked { (Get-WtTestBox).SelectedText }
    function Open-WtTestAt([string]$Key, [string]$Text, [double]$Dx) {
        # 보는 칸에서 그 글의 가운데(또는 Dx만큼 옆)를 누른 자리로 연다
        $cell = (Get-WtTestDoc).Cells[$Key]; $block = if ($cell.Button.Content -is [System.Windows.Controls.TextBlock]) { $cell.Button.Content } else { $cell.Button.Content.Children[0] }
        $run = @($block.Inlines | Where-Object { $_ -is [System.Windows.Documents.Run] -and $_.Text -ceq $Text })[0]
        $from = $run.ContentStart.GetCharacterRect('Forward'); $to = $run.ContentEnd.GetCharacterRect('Backward')
        $point = $block.TranslatePoint([System.Windows.Point]::new(($from.X + $to.X) / 2 + $Dx, $from.Y + $from.Height / 2), $cell.Button)
        $hit = & $docMod { param($c, $p) Get-WtPlanHit $c $p } $cell $point
        [void](Open-WtTestCell $Key $hit)
    }
    $picks = @()
    [void](Open-WtTestCell 'impact'); $picks += Get-WtTestPicked; Close-WtTestCell
    [void](Open-WtTestCell 'impact' 'all'); $picks += Get-WtTestPicked; Close-WtTestCell
    Open-WtTestAt 'impact' '[   ]' 0; $picks += Get-WtTestPicked; Close-WtTestCell
    Open-WtTestAt 'impact' '[   ]' 300; $picks += Get-WtTestPicked; Close-WtTestCell
    [void](Open-WtTestCell 'c3d4/body'); $picks += Get-WtTestPicked; Close-WtTestCell
    [void](Open-WtTestCell 'number' 'all'); $picks += Get-WtTestPicked; Close-WtTestCell
    & $mod { Invoke-WtPlanCheck }
    $issue = @(& $mod { $script:issues } | Where-Object { $_.Field -ceq 'impact' -and $_.Check -ceq '빈칸' })[0]
    & $mod { param($i) Open-WtPlanIssue $i } $issue; $picks += Get-WtTestPicked; Close-WtTestCell
    $between = @()
    Open-WtTestAt 'reason' '[   ]' 0; $between += "$(Get-WtTestPicked)@$((Get-WtTestBox).SelectionStart)"; Close-WtTestCell
    Open-WtTestAt 'reason' '앞 ' 0; $between += "$(Get-WtTestPicked)"; Close-WtTestCell
    [void](Open-WtTestCell 'reason'); $between += "$(Get-WtTestPicked)"; Close-WtTestCell
    Open-WtTestAt 'reason' '[   ]' 400; $between += "$(Get-WtTestPicked)"; Close-WtTestCell
    Assert-WtTest 'WPF 빈칸: 빈칸뿐인 칸은 누르기 · Tab · 확인 줄 어느 길로 열어도 모두 고르고, 글 사이의 빈칸은 그 위를 눌러 연 때만 고른다' (
        ($picks -join ',') -ceq '[   ],[   ],[   ],[   ],[   ],[      ],[   ]' -and ($between -join ',') -ceq '[   ]@2,,,') "$($picks -join ',') / $($between -join ',')"

    # Tab으로 보는 칸에 들어오면 어느 방향이든 바로 고치는 칸이 열린다
    Reset-WtTestRest; $doc = Get-WtTestDoc
    & $docMod { $script:testTab = $false; $script:realTabbed = ${function:Test-WtPlanTabbed}; function script:Test-WtPlanTabbed { $script:testTab } }
    try {
        $focusCell = { param($key, $tab) & $docMod { param($t) $script:testTab = $t } $tab; [void](Get-WtTestDoc).Cells[$key].Button.Focus(); & $docMod { $script:testTab = $false }; $open = (Get-WtTestDoc).Edit; $look = if ($open) { "$($open.Cell.Key):$($open.Box.IsKeyboardFocused)" } else { '-' }; Close-WtTestCell; $look }
        $tabbed = "$(& $focusCell 'a1b2/time' $true) $(& $focusCell 'b2c3/body' $true) $(& $focusCell 'title' $true) $(& $focusCell 'a1b2/time' $false)"
        & $mod { $script:readOnly = $true }; & $docMod { $script:doc.ReadOnly = $true }; $tabLocked = & $focusCell 'a1b2/time' $true; & $docMod { $script:doc.ReadOnly = $false }; & $mod { $script:readOnly = $false }
        # 실제 Tab 이동(구간 단추 → 예정 구간)
        & $docMod { $script:testTab = $true }
        [void]$doc.Rows['a1b2'].Phase.Focus(); [void]$doc.Rows['a1b2'].Phase.MoveFocus([System.Windows.Input.TraversalRequest]::new([System.Windows.Input.FocusNavigationDirection]::Next)); $fromPhase = (Get-WtTestDoc).Edit.Cell.Key; Close-WtTestCell
        # Tab을 누른 채(실제처럼) 맨 뒤 담당 · 처음 · 끝 칸에서: 닫은 칸이 다시 열리지 않고, 끝에서는 문서 밖으로 나간다
        [void](Open-WtTestCell 'deadline'); [void](Send-WtTestKey 'Tab'); $tabEnd = "$($null -eq (Get-WtTestDoc).Edit)|$((Get-WtTestDoc).Root.IsKeyboardFocusWithin)"
        [void](Open-WtTestCell 'title'); [void](Send-WtTestKey 'Tab' 'Shift'); $tabEnd += "|$($null -eq (Get-WtTestDoc).Edit)|$((Get-WtTestDoc).Root.IsKeyboardFocusWithin)"
        [void](Open-WtTestCell 'c3d4/who'); [void](Send-WtTestKey 'Tab'); Sync-WtTestView 1; $tabEnd += "|$(@((Get-WtTestPlan).steps).Count)|$((Get-WtTestDoc).Edit.Cell.Key -like '*/time')"; Close-WtTestCell
        [void](Open-WtTestCell 'b2c3/body'); [void](Send-WtTestKey 'Escape'); $tabEnd += "|$($null -eq (Get-WtTestDoc).Edit)"
        & $docMod { $script:testTab = $false }
    } finally { & $docMod { Set-Item function:script:Test-WtPlanTabbed $script:realTabbed } }
    Assert-WtTest 'WPF Tab: 어느 방향이든 칸에 들어오면 바로 고치는 칸이 열리고, 코드가 준 포커스 · 읽기 전용은 그대로다' ($tabbed -ceq 'a1b2/time:True b2c3/body:True title:True -' -and $tabLocked -ceq '-' -and $fromPhase -ceq 'a1b2/time' -and $tabEnd -ceq 'True|False|True|False|4|True|True') "$tabbed / $tabLocked / $fromPhase / $tabEnd"
    # 작업 구분이 Tab 차례에 들고 Space로 고른다
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'dept'); [void](Send-WtTestKey 'Tab'); $kindFocus = "$($doc.Kinds[0].IsKeyboardFocused)|$($null -eq $doc.Edit)"
    Invoke-WtTestClick $doc.Kinds[0]; $kindSet = "$((Get-WtTestPlan).fields.kind)|$($doc.Kinds[0].IsKeyboardFocused)|$($doc.Kinds[0].IsTabStop -and $doc.Kinds[0].Focusable)"
    [void](Open-WtTestCell 'number'); [void](Send-WtTestKey 'Tab' 'Shift'); $kindBack = "$($doc.Kinds[2].IsKeyboardFocused)"
    & $mod { Invoke-WtPlanAct 'kind' '기타' }; Sync-WtTestView 1
    [void](Open-WtTestCell 'kindText'); [void](Send-WtTestKey 'Tab' 'Shift'); $kindBack += "$($doc.Kinds[2].IsKeyboardFocused)"
    Assert-WtTest 'WPF Tab: 요청 부서 다음에 작업 구분 단추로 가서 Space로 고르고, 작업 번호에서 Shift+Tab으로 돌아온다' ($kindFocus -ceq 'True|True' -and $kindSet -ceq '정기|True|True' -and $kindBack -ceq 'TrueTrue') "$kindFocus / $kindSet / $kindBack"
    # 맨 뒤 담당에서 Tab: 새 단계. 비어 있는 맨 뒤 단계면 다음 표로
    Reset-WtTestRest; $doc = Get-WtTestDoc
    [void](Open-WtTestCell 'c3d4/who'); (Get-WtTestBox).Text = '새 담당'; [void](Send-WtTestKey 'Tab'); Sync-WtTestView 1
    $added = @((Get-WtTestPlan).steps); $newId = $added[$added.Count - 1].id
    $tabAdd = "$($added.Count)|$($added[2].who)|$($added[3].who)|$((Get-WtTestDoc).Edit.Cell.Key -ceq "$newId/time")|$((Get-WtTestBox).IsKeyboardFocused)"
    [void](Send-WtTestKey 'Tab'); $tabNext = (Get-WtTestDoc).Edit.Cell.Key -ceq "$newId/body"; [void](Send-WtTestKey 'Tab')
    [void](Send-WtTestKey 'Tab'); $tabOut = "$((Get-WtTestDoc).Edit.Cell.Key)|$(@((Get-WtTestPlan).steps).Count)"; Close-WtTestCell
    [void](Open-WtTestCell 'b2c3/who'); [void](Send-WtTestKey 'Tab'); $tabMiddle = "$((Get-WtTestDoc).Edit.Cell.Key)|$(@((Get-WtTestPlan).steps).Count)"; Close-WtTestCell
    [void](Open-WtTestCell "$newId/who"); [void](Send-WtTestKey 'Tab' 'Shift'); $tabShift = "$((Get-WtTestDoc).Edit.Cell.Key -ceq "$newId/body")|$(@((Get-WtTestPlan).steps).Count)"; Close-WtTestCell
    $tabUndo = & $mod { Invoke-WtPlanUndo $script:undo $script:redo; @($script:plan.steps).Count }
    Assert-WtTest 'WPF Tab: 맨 뒤 단계의 담당에서 Tab이면 친 글을 넣고 새 단계를 더해 예정 구간으로, 맨 뒤가 빈 단계면 다음 표로 간다' ($tabAdd -ceq '4|새 담당|새 담당|True|True' -and $tabNext -and $tabOut -ceq 'criteria|4' -and $tabMiddle -ceq 'c3d4/time|4' -and $tabShift -ceq 'True|4' -and @($tabUndo)[-1] -eq 3) "$tabAdd / $tabNext / $tabOut / $tabMiddle / $tabShift / $tabUndo"

    # 작업 일자 오류 글: 없는 날 · 날짜가 아닌 글. 1024 폭 · 글자 크게에서도 잘리지 않는다
    Reset-WtTestRest
    $shellMod = Get-Module Shell
    $dateFits = @(foreach ($case in @(1280, 800, 'm'), @(1024, 640, 'm'), @(1024, 640, 'l')) {
            & $shellMod { param($w) $script:window = [pscustomobject]@{ ActualWidth = $w; Width = $w } } $case[0]
            Set-WtSetting 'ui.fontScale' $case[2]
            [void](Open-WtTestView ($case[0] - 56) ($case[1] - 64)); $doc = Get-WtTestDoc
            foreach ($text in '2026-12-32', '내일 오전쯤', '2026-09-04') {
                [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = $text; [void](Send-WtTestKey 'Return'); Sync-WtTestView 1
                $edit = (Get-WtTestDoc).Edit
                $cut = { param($block) $probe = [System.Windows.Controls.TextBlock]::new(); $probe.Text = $block.Text; $probe.FontFamily = $block.FontFamily; $probe.FontSize = $block.FontSize; $probe.FontWeight = $block.FontWeight; $probe.Measure([System.Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)); [int]($probe.DesiredSize.Width -gt $block.ActualWidth + 1) }
                if ($edit) { "$($edit.Error.Text)$(& $cut $edit.Error)"; Close-WtTestCell; Sync-WtTestView 1 } else { $view2 = (Get-WtTestDoc).Cells['date'].Date; "$($view2.Error.Text)$(& $cut $view2.Error)" }
                $view2 = (Get-WtTestDoc).Cells['date'].Date; "보기$(& $cut $view2.Error)"
                Close-WtTestCell; & $mod { $script:dateTexts.Clear() }; & $docMod { $script:doc.DateText = '' }
            }
        })
    Set-WtSetting 'ui.fontScale' 'm'; & $shellMod { $script:window = $null }
    $oneSize = '없는 날짜입니다.0,보기0,날짜가 아닙니다.0,보기0,86일 지난 날짜입니다.0,보기0'
    Assert-WtTest 'WPF 작업 일자: 없는 날짜와 날짜가 아닌 글을 나눠 알리고, 1280 · 1024 · 글자 크게에서 오류 글이 잘리지 않는다' (($dateFits -join ',') -ceq "$oneSize,$oneSize,$oneSize") ($dateFits -join ',')

    # 고른 단계가 표에서 보인다 · 알림 글이 잘리지 않는다
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $markOf = { (@($doc.Rows.Keys | Where-Object { $doc.Rows[$_].Mark.Visibility -eq 'Visible' } | Sort-Object) -join ',') + "|$($doc.Current)" }
    $marks = @(& $markOf)
    [void]$doc.Rows['b2c3'].No.Focus(); $marks += & $markOf
    [void](Open-WtTestCell 'c3d4/body'); $marks += & $markOf
    [void](Open-WtTestCell 'reason'); $marks += & $markOf; Close-WtTestCell
    $markBox = $doc.Rows['b2c3'].Mark; [void]$doc.Rows['b2c3'].No.Focus(); Sync-WtTestView 1
    $markLook = "$($markBox.ActualWidth)|$([string]$markBox.Background -ceq (& $brush 'B.Accent'))|$($markBox.ActualHeight -gt 20)"
    Assert-WtTest 'WPF 고른 단계: 번호 칸 왼쪽에 강조 막대가 하나만 보이고, 단계 밖이면 없다' (($marks -join ' ') -ceq '| b2c3|b2c3 c3d4|c3d4 |' -and $markLook -ceq '3|True|True') "$($marks -join ' ') / $markLook"
    & $shellMod { $script:window = [pscustomobject]@{ ActualWidth = 1024; Width = 1024 } }
    [void](Open-WtTestView 968 576); $doc = Get-WtTestDoc
    & $mod { Show-WtPlanNotice '13단계를 삭제했습니다. 뒤 단계 12개와 참조 18곳의 번호가 바뀌었습니다. 이 단계를 가리키던 참조 14곳이 끊겼습니다.' @{ Kind = 'plan'; Before = $script:plan; After = $script:plan; Step = '' } }; Sync-WtTestView 1
    $noticeLook = & $mod { $t = $script:ui.NoticeText; $probe = [System.Windows.Controls.TextBlock]::new(); $probe.Text = $t.Text; $probe.FontFamily = $t.FontFamily; $probe.FontSize = $t.FontSize; $probe.TextWrapping = 'Wrap'; $probe.Measure([System.Windows.Size]::new($t.ActualWidth, [double]::PositiveInfinity)); "$($probe.DesiredSize.Height -le $t.ActualHeight + 1)|$($t.ActualHeight -gt 20)|$($script:ui.NoticeUndo.IsVisible)|$((Get-WtPlanDocument).Room -ge $script:ui.Notice.ActualHeight)" }
    & $shellMod { $script:window = $null }
    Assert-WtTest 'WPF 알림 줄: 긴 글은 두 줄로 다 보이고 실행 취소도 보인다' ($noticeLook -ceq 'True|True|True|True') $noticeLook

    # 다른 화면에 다녀오면 고치던 칸과 커서로 돌아온다
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $slot = [System.Windows.Controls.ContentControl]::new(); $slot.Focusable = $false
    $navButton = [System.Windows.Controls.RadioButton]::new(); $navButton.Content = '메뉴'
    $frame = [System.Windows.Controls.DockPanel]::new(); [System.Windows.Controls.DockPanel]::SetDock($navButton, 'Left'); [void]$frame.Children.Add($navButton); [void]$frame.Children.Add($slot)
    $viewNow = $hosts[-1].Root
    foreach ($d in @($viewNow.Resources.MergedDictionaries)) { if ($d -isnot [type]) { $frame.Resources.MergedDictionaries.Add($d) } }
    $hosts[-1].Source.RootVisual = $frame; $hosts[-1].Root = $frame; $slot.Content = $viewNow; Sync-WtTestView
    function Invoke-WtTestAway([scriptblock]$Leave, [scriptblock]$Meanwhile) { & $Leave; $slot.Content = [System.Windows.Controls.TextBlock]::new(); Sync-WtTestView 1; if ($Meanwhile) { & $Meanwhile }; [void](& (Get-WtAddon -Id 'workflows').Refresh $viewNow); $slot.Content = $viewNow; Sync-WtTestView 1 }
    function Get-WtTestPlace { $edit = (Get-WtTestDoc).Edit; if ($edit) { "$($edit.Cell.Key)|$($edit.Box.IsKeyboardFocused)|$($edit.Box.CaretIndex)|$($edit.Box.Text)" } else { '-' } }
    $places = @()
    foreach ($leave in { }, { [void]$navButton.Focus() }) {
        [void](Open-WtTestCell 'b2c3/body'); $box = Get-WtTestBox; $box.Text = "서비스 정지`r`n친 글"; $box.CaretIndex = 4
        Invoke-WtTestAway $leave; $places += Get-WtTestPlace; Close-WtTestCell
    }
    [void](Open-WtTestCell 'date'); (Get-WtTestBox).Text = '2026-12-11'; (Get-WtTestBox).CaretIndex = 10; Invoke-WtTestAway { }; $places += Get-WtTestPlace; Close-WtTestCell
    [void](Open-WtTestCell 'reason'); Close-WtTestCell; [void]$doc.Cells['title'].Button.Focus(); Start-Sleep -Milliseconds 1600; Invoke-WtTestAway { [void]$navButton.Focus() }; $places += Get-WtTestPlace
    [void](Open-WtTestCell 'reason'); Invoke-WtTestAway { & $mod { param($id) Open-WtPlanItem $id } $other.id }; $places += Get-WtTestPlace
    & $mod { param($id) Open-WtPlanItem $id } $rest.id; Sync-WtTestView 1
    [void](Open-WtTestCell 'reason'); Invoke-WtTestAway { } { & $mod { param($id) Open-WtPlanItem $id } $other.id }; $places += Get-WtTestPlace
    $savedPlace = @((Get-WtTestSaved $rest.id).steps | Where-Object id -CEQ 'b2c3')[0]
    Assert-WtTest 'WPF 다른 화면에 다녀옴: 고치던 칸이 그 커서로 다시 열려 포커스를 받고, 고치지 않던 때 · 다른 계획서면 그대로다' (
        ($places -join ' ; ') -ceq "b2c3/body|True|4|서비스 정지`r`n친 글 ; b2c3/body|True|4|서비스 정지`r`n친 글 ; date|True|10|2026-12-11 ; - ; - ; -" -and (@($savedPlace.lines | ForEach-Object text) -join ',') -ceq '친 글') ($places -join ' ; ')
    # 다음에 열 글 칸은 미리 하나만 두고 옮겨 쓴다. 입력기는 배치된 글 칸에만 붙는다(붙기 전에 친 한글의 첫 글자는 빠진다)
    Reset-WtTestRest; $doc = Get-WtTestDoc; Sync-WtTestView
    # 입력기가 붙었는지는 WPF 안쪽에만 있다. 판이 바뀌어 못 보면 $null
    $hasStore = {
        param($b)
        $flags = [System.Reflection.BindingFlags]'NonPublic,Instance'
        $editor = [System.Windows.Controls.Primitives.TextBoxBase].GetProperty('TextEditor', $flags)
        $store = if ($editor) { $editor.PropertyType.GetField('_textstore', $flags) }
        if ($store) { $null -ne $store.GetValue($editor.GetValue($b)) }
    }
    $spareBox = { $doc.Spare.FindName('Box') }
    $spareOne = & $spareBox
    $spareLook = "$($doc.SpareHost.Children.Count)|$($spareOne.IsVisible)|$($doc.SpareHost.Opacity)|$($doc.SpareHost.IsHitTestVisible)|$($spareOne.IsKeyboardFocused)|$(& $hasStore $spareOne)"
    $usedHost = & $docMod { [void](Open-WtPlanCell 'b2c3/body'); $script:doc.SpareHost.Children.Count }; $usedBox = Get-WtTestBox
    $spareUsed = "$([object]::ReferenceEquals($usedBox, $spareOne))|$usedHost|$($usedBox.IsKeyboardFocused)|$($usedBox.CanUndo)|$(& $hasStore $usedBox)"
    Sync-WtTestView
    $nextBox = & $spareBox
    $spareNext = "$($doc.SpareHost.Children.Count)|$(-not [object]::ReferenceEquals($nextBox, $usedBox))|$($nextBox.Text)|$($nextBox.Tag)|$(& $hasStore $nextBox)"
    # 앞 칸의 글 · 실행 취소 · 손잡이가 다음 칸으로 넘어가지 않는다
    $usedBox.Text = "앞 칸`r`n글"; [void](Send-WtTestKey 'Tab'); Sync-WtTestView
    $tabBox = Get-WtTestBox
    $spareTab = "$([object]::ReferenceEquals($tabBox, $nextBox))|$((Get-WtTestDoc).Edit.Cell.Key)|$($tabBox.Text)|$($tabBox.CanUndo)|$($tabBox.SelectionStart)|$($doc.SpareHost.Children.Count)"
    Add-WtTestTyping '덧'; $spareTab += "|$((Get-WtTestDoc).Edit.Box.Text)"; [void]$tabBox.Undo(); $spareTab += "|$($tabBox.Text)|$($tabBox.CanUndo)"; Add-WtTestTyping '덧'
    [void](Send-WtTestKey 'Escape'); $spareEsc = "$($null -eq (Get-WtTestDoc).Edit)|$(@((Get-WtTestPlan).steps | Where-Object id -CEQ 'b2c3')[0].who)|$(@((Get-WtTestPlan).steps | Where-Object id -CEQ 'b2c3')[0].title)"
    # 쉴 틈 없이 이어 열면(미리 둔 것이 아직 없음) 그때 만든다. 작업 일자 칸은 자기 모양을 쓴다
    $quick = foreach ($key in 'title', 'author', 'date', 'reason', 'a1b2/body') { [void](Open-WtTestCell $key); "$((Get-WtTestDoc).Edit.Cell.Key):$((Get-WtTestBox).IsKeyboardFocused)" }
    Close-WtTestCell; Sync-WtTestView
    $spareEnd = "$($doc.SpareHost.Children.Count)|$(@((Get-WtTestDoc).Cells.Values | Where-Object { $_.Kind -cne 'date' -and -not [object]::ReferenceEquals($_.Slot.Child, $_.Button) }).Count)"
    # Tab으로 닿지 않는다: 제목 칸의 앞 · 끝 칸의 뒤로 나가도 미리 둔 칸에 서지 않는다
    $reach = foreach ($pair in @('title', 'Previous'), @('deadline', 'Next'), @('title', 'First'), @('title', 'Last')) { [void]$doc.Cells[$pair[0]].Button.Focus(); [void]$doc.Cells[$pair[0]].Button.MoveFocus([System.Windows.Input.TraversalRequest]::new($pair[1])); [object]::ReferenceEquals([System.Windows.Input.Keyboard]::FocusedElement, (& $spareBox)) }
    $noStore = $null -eq (& $hasStore $nextBox)
    if ($noStore) { Write-Host 'SKIP 입력기가 붙었는지(이 판의 WPF 안쪽을 볼 수 없음)'; $spareLook = $spareLook -replace '\|$', '|True'; $spareUsed = $spareUsed -replace '\|$', '|True'; $spareNext = $spareNext -replace '\|$', '|True' }
    Assert-WtTest 'WPF 글 칸: 다음에 열 칸 하나를 안 보이게 배치해 두고(입력기가 붙음) 옮겨 쓰며, 앞 칸의 글 · 실행 취소가 넘어가지 않고 Tab으로 닿지 않는다' (
        $spareLook -ceq '1|True|0|False|False|True' -and $spareUsed -ceq 'True|0|True|False|True' -and $spareNext -ceq '1|True|||True' -and $spareTab -ceq 'True|b2c3/who|작업 담당|False|5|1|작업 담당덧|작업 담당|False' -and
        $spareEsc -ceq 'True|작업 담당|앞 칸' -and ($quick -join ' ') -ceq 'title:True author:True date:True reason:True a1b2/body:True' -and $spareEnd -ceq '1|0' -and ($reach -join '') -ceq 'FalseFalseFalseFalse') "$spareLook / $spareUsed / $spareNext / $spareTab / $spareEsc / $($quick -join ' ') / $spareEnd / $($reach -join '')"
    Assert-WtTest 'WPF 작업계획서: 실사용 베타에서 나온 것을 돌리는 동안 뜻밖의 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')

    # ---- 찾아 바꾸기 ------------------------------------------------------------------------------------
    Reset-WtTestRest
    $findMod = Get-Module WorkplanFind
    function Get-WtTestFind { & $findMod { $script:find } }
    function Wait-WtTestFind { & $findMod { Complete-WtPlanFindTyping }; Sync-WtTestView 1 }
    function Set-WtTestQuery([string]$Text) { (Get-WtTestFind).Query.Text = $Text; Wait-WtTestFind }
    # 칠한 조각: 칸마다 글(지금 자리는 [ ]로)
    function Get-WtTestFound([string]$Key) {
        $doc2 = Get-WtTestDoc; $content = $doc2.Cells[$Key].Button.Content
        (@(foreach ($b in @(if ($content -is [System.Windows.Controls.TextBlock]) { $content } else { $content.Children })) {
                    foreach ($r in $b.Inlines) {
                        if ($r -isnot [System.Windows.Documents.Run]) { continue }
                        if ([object]::ReferenceEquals($r.Style, (& $docMod { $script:styles['Plan.Run.FoundNow'] }))) { "[$($r.Text)]$(if ($r.TextDecorations.Count) { '_' })" }
                        elseif ([object]::ReferenceEquals($r.Style, (& $docMod { $script:styles['Plan.Run.Found'] }))) { $r.Text }
                    }
                }) -join ',')
    }
    $findSteps = @(
        (New-WtTestStep 'f1a1' '작업' 'SRV-02 백업' @('ssh SRV-02', '백업본 확인', 'cp a{작업일8} SRV-02') '18:00'),
        (New-WtTestStep 'f2b2' '작업' '서비스 정지' @('SRV-02 정지 {단계:f1a1} 뒤', '[   ] 확인 SRV-02') '' 'SRV-02 담당'))
    $findSteps[0].lines[1] | Add-Member command $true
    $findPlan = New-WtTestPlan 'SRV-02 교체' '2026-12-04' $findSteps
    $findPlan.fields.target = "SRV-02 / 10.0.0.20`nsrv-02-mgmt"; $findPlan.fields.criteria = 'SRV-02 미기동'
    $findOther = New-WtTestPlan '다른 SRV-02' '2026-12-05' @((New-WtTestStep 'e1a1' '작업' 'x' @('SRV-02')))
    function Reset-WtTestFind([int]$Width = 1180, [int]$Height = 760) {
        [void](& $findMod { Close-WtPlanFind })
        foreach ($name in 'case', 'regex') { Set-WtSetting "workplan.find.$name" $false }
        Edit-WtTestFile { param($items) Copy-WtItem $findPlan; Copy-WtItem $findOther }
        [void](Open-WtTestView $Width $Height)
        & $mod { $script:loaded = $false; $script:planId = ''; $script:plan = $null; $script:held = @{}; Update-WtPlanView }
        Sync-WtTestView
        & $mod { param($id) Open-WtPlanItem $id } $findPlan.id
        Sync-WtTestView
    }
    $ctrlKey = { param($key) & $mod { param($k) Invoke-WtPlanKey ([System.Windows.Input.Key]$k) ([System.Windows.Input.ModifierKeys]::Control) } $key }
    Reset-WtTestFind; $doc = Get-WtTestDoc
    # 열기: 열린 칸을 닫아 저장하고, 고른 글로 그 칸부터 찾는다
    [void](Open-WtTestCell 'f1a1/body'); (Get-WtTestBox).Text = (Get-WtTestBox).Text.Replace('백업본', '백업본 파일'); (Get-WtTestBox).Select((Get-WtTestBox).Text.IndexOf('SRV-02'), 6)
    [void](Send-WtTestKey 'F' 'Control'); Sync-WtTestView 1
    $f = Get-WtTestFind
    $opened = "$($null -eq (Get-WtTestDoc).Edit)|$($f.Bar.Visibility)|$($f.ReplaceRow.Visibility)|$($f.Query.IsKeyboardFocused)|$($f.Query.Text)|$($f.Count.Text)|$(@((Get-WtTestSaved $findPlan.id).steps[0].lines)[1].text)"
    $marks = "$(Get-WtTestFound 'title')|$(Get-WtTestFound 'target')|$(Get-WtTestFound 'f1a1/body')|$(Get-WtTestFound 'f2b2/body')|$(Get-WtTestFound 'f2b2/who')|$(Get-WtTestFound 'criteria')"
    Assert-WtTest 'WPF 찾기: Ctrl+F로 열린 칸을 닫아 저장하고 고른 글로 그 칸부터 찾으며, 모두 옅게 · 지금 자리는 밑줄까지 칠한다' (
        $opened -ceq 'True|Visible|Collapsed|True|SRV-02|4/10|백업본 파일 확인' -and $marks -ceq 'SRV-02|SRV-02,srv-02|[SRV-02]_,SRV-02,SRV-02|SRV-02,SRV-02|SRV-02|SRV-02') "$opened / $marks"
    # 다음 · 이전 · 처음으로 돌기. 칸은 열지 않는다
    $walk = @(); foreach ($key in 'Return', 'Return', 'Return') { [void](Send-WtTestKey $key); $walk += $f.Count.Text }
    [void](Send-WtTestKey 'Return' 'Shift'); $walk += $f.Count.Text
    foreach ($i in 1..4) { [void](Send-WtTestKey 'F3') }; $walk += $f.Count.Text
    [void](Send-WtTestKey 'F3'); $walk += $f.Count.Text; [void](Send-WtTestKey 'F3' 'Shift'); $walk += $f.Count.Text
    $walked = "$(Get-WtTestFound 'criteria')|$($null -eq (Get-WtTestDoc).Edit)|$($f.Query.IsKeyboardFocused)"
    Assert-WtTest 'WPF 찾기: Enter · Shift+Enter · F3으로 문서 순서대로 다음 · 이전, 끝이면 처음으로 돌며 칸은 열지 않고 포커스는 찾기 칸에 있다' (($walk -join ' ') -ceq '5/10 6/10 7/10 6/10 10/10 1/10 10/10' -and $walked -ceq '[SRV-02]_|True|True') "$($walk -join ' ') / $walked"
    # 치는 동안: 멈춘 뒤 마지막 글로 찾는다. 빈 글 · 없는 글 · 틀린 식
    $f.Query.Text = '없'; $f.Query.Text = 'SRV-0'; $pendingCount = "$($f.Count.Text)$(Get-WtTestFound 'criteria')"; Wait-WtTestFind; $typedCount = $f.Count.Text
    Set-WtTestQuery '없는 글'; $noneLook = "$($f.Count.Text)|$($f.One.IsEnabled)|$($f.All.ToolTip)|$(Get-WtTestFound 'title')"
    Set-WtTestQuery ''; $emptyLook = "$($f.Count.Text)|$($f.All.IsEnabled)"
    $f.Regex.IsChecked = $true; Set-WtTestQuery '('; $badLook = "$($f.Count.Text)|$($f.Count.ToolTip)|$([System.Windows.Controls.Validation]::GetHasError($f.Query))|$($f.All.ToolTip)"
    Set-WtTestQuery '10\.0\.0\.\d+'; $regexLook = "$($f.Count.Text)|$([System.Windows.Controls.Validation]::GetHasError($f.Query))|$(Get-WtTestFound 'target')"
    $f.Regex.IsChecked = $false; Set-WtTestQuery 'srv-02'; $f.Case.IsChecked = $true; Sync-WtTestView 1; $caseLook = "$($f.Count.Text)|$(Get-WtSetting 'workplan.find.case')|$(Get-WtSetting 'memo.find.case')"
    $null = Send-WtTestKey 'C' 'Alt'; Sync-WtTestView 1; $caseLook += "|$($f.Case.IsChecked)|$($f.Count.Text)"
    Assert-WtTest 'WPF 찾기: 멈춘 뒤 찾고, 없는 글 · 빈 글 · 틀린 식은 이유와 함께 바꾸기를 끄며, 정규식 · 대소문자 구분을 기억한다(메모와 따로)' (
        $pendingCount -ceq '10/10[SRV-02]_' -and $typedCount -ceq '10/10' -and $noneLook -ceq '0개|False|찾은 것이 없습니다.|' -and $emptyLook -ceq '|False' -and
        $badLook -ceq '식 오류|닫는 괄호 )가 모자랍니다.|True|찾기 식을 고치면 바꿀 수 있습니다.' -and $regexLook -clike '*/1|False|*10.0.0.20*' -and $caseLook -ceq '1/1|True||False|3/10') "$pendingCount $typedCount / $noneLook / $emptyLook / $badLook / $regexLook / $caseLook"
    # 바꾸기: 하나씩, 모두. 한 번의 실행 취소, 명령 표시가 남고 자리표는 그대로, 확인이 다시 돈다
    Reset-WtTestFind; $doc = Get-WtTestDoc; $f = Get-WtTestFind
    $null = & $ctrlKey 'H'; $rowLook = "$($f.ReplaceRow.Visibility)|$($f.Query.IsKeyboardFocused)"
    Set-WtTestQuery 'SRV-02'; $f.Replace.Text = 'SRV-020'
    $before = (Get-WtTestPlan); $undoBefore = & $mod { $script:undo.Count }
    Invoke-WtTestClick $f.One; Sync-WtTestView 1; $oneLook = "$((Get-WtTestPlan).title)|$($f.Count.Text)|$(Get-WtTestFound 'target')"
    Invoke-WtTestClick $f.One; Sync-WtTestView 1; $oneLook += "|$((Get-WtTestPlan).fields.target.Replace("`n", '/'))|$($f.Count.Text)"
    Invoke-WtTestClick $f.All; Sync-WtTestView 1; Wait-WtTestRest
    $all = Get-WtTestPlan; $saved = Get-WtTestSaved $findPlan.id
    $allLook = "$($f.Count.Text)|$(& $mod { $script:ui.NoticeText.Text })|$(& $mod { $script:ui.NoticeUndo.IsVisible })|$((& $mod { $script:undo.Count }) - $undoBefore)|$(@($all.steps[0].lines | ForEach-Object text) -join '/')|$($all.steps[0].lines[1].command)|$(@($all.steps[1].lines | ForEach-Object text) -join '/')|$($all.steps[1].who)|$($saved.fields.criteria)"
    Invoke-WtTestUndo; Sync-WtTestView 1; $undone = "$((Get-WtTestPlan).fields.criteria)|$((Get-WtTestPlan).title)|$($f.Count.Text)"
    Invoke-WtTestUndo; Invoke-WtTestUndo; Sync-WtTestView 1; $undone += "|$((Get-WtTestPlan).title)|$((Get-WtTestPlan).fields.target.Replace("`n", '/'))"
    Assert-WtTest 'WPF 바꾸기: 하나씩 바꾸고 다음으로, 모두 바꾸기는 남은 것을 한 번의 실행 취소로 바꾸며(찾을 글을 품어도 끝남) 명령 표시 · 자리표가 남고 저장된다' (
        $rowLook -ceq 'Visible|True' -and $oneLook -ceq 'SRV-020 교체|2/10|[SRV-02]_,srv-02|SRV-020 / 10.0.0.20/srv-02-mgmt|3/10' -and
        $allLook -ceq '10개 바꿈|10곳을 바꿨습니다.|True|3|ssh SRV-0200/백업본 확인/cp a{작업일8} SRV-0200|True|SRV-0200 정지 {단계:f1a1} 뒤/[   ] 확인 SRV-0200|SRV-0200 담당|SRV-0200 미기동'.Replace('0200', '020') -and
        $undone -ceq 'SRV-02 미기동|SRV-020 교체|10개|SRV-02 교체|SRV-02 / 10.0.0.20/srv-02-mgmt') "$rowLook / $oneLook / $allLook / $undone"
    # 알림 줄의 실행 취소로도 한 번에. 자리표가 되는 곳은 두고 알린다. 빈 글로 바꾸기(지우기)
    Reset-WtTestFind; $f = Get-WtTestFind; $null = & $ctrlKey 'H'; Set-WtTestQuery '10.0.0.20'; $f.Replace.Text = '10.0.0.30'; Invoke-WtTestClick $f.All; Sync-WtTestView 1
    $noticeAll = (Get-WtTestPlan).fields.target.Replace("`n", '/'); & $mod { Undo-WtPlanNotice }; Sync-WtTestView 1; $noticeAll += "|$((Get-WtTestPlan).fields.target.Replace("`n", '/'))"
    Set-WtTestQuery '미기동'; $f.Replace.Text = '{작업일}'; Invoke-WtTestClick $f.All; Sync-WtTestView 1; $skipLook = "$((Get-WtTestPlan).fields.criteria)|$(& $mod { $script:ui.NoticeText.Text })|$(& $mod { $script:ui.NoticeUndo.Visibility })"
    Invoke-WtTestClick $f.One; Invoke-WtTestClick $f.One; Sync-WtTestView 1; $skipLook += "|$(& $mod { $script:ui.NoticeText.Text })"
    Set-WtTestQuery ' 미기동'; $f.Replace.Text = ''; Invoke-WtTestClick $f.All; Sync-WtTestView 1; $cutLook = (Get-WtTestPlan).fields.criteria
    $f.Regex.IsChecked = $true; Set-WtTestQuery '(SRV)-(\d+)'; $f.Replace.Text = '\2-$1'; Invoke-WtTestClick $f.One; Sync-WtTestView 1; $groupLook = (Get-WtTestPlan).title
    Assert-WtTest 'WPF 바꾸기: 알림 줄의 실행 취소, 자리표가 되는 곳은 두고 알림, 지우기, 정규식 그룹($1 · \1)' (
        $noticeAll -ceq 'SRV-02 / 10.0.0.30/srv-02-mgmt|SRV-02 / 10.0.0.20/srv-02-mgmt' -and $skipLook -ceq 'SRV-02 미기동|0곳을 바꿨습니다. 자리표가 되거나 깨지는 1곳은 그대로 두었습니다.|Collapsed|바꾸면 자리표가 되거나 깨져서 그대로 두었습니다.' -and
        $cutLook -ceq 'SRV-02' -and $groupLook -ceq '02-SRV 교체') "$noticeAll / $skipLook / $cutLook / $groupLook"
    # 계획서를 바꿔 열거나 고치거나 다른 곳에서 바뀌면 다시 찾는다
    Reset-WtTestFind; $doc = Get-WtTestDoc; $f = Get-WtTestFind; $null = & $ctrlKey 'F'; Set-WtTestQuery 'SRV-02'; Move-WtPlanFind; $again = @($f.Count.Text)
    Set-WtTestCell 'reason' 'SRV-02 SRV-02'; Sync-WtTestView 1; $again += $f.Count.Text
    & $mod { param($id) Open-WtPlanItem $id } $findOther.id; Sync-WtTestView 1; $again += "$($f.Count.Text):$(Get-WtTestFound 'title'):$(Get-WtTestFound 'e1a1/body')"
    & $mod { param($id) Open-WtPlanItem $id } $findPlan.id; Sync-WtTestView 1; $again += $f.Count.Text
    Edit-WtTestFile { param($items) foreach ($item in $items) { if ($item.id -ceq $findPlan.id) { $item.fields.vendor = 'SRV-02'; $item.rev = [int]$item.rev + 1; $item.updated = '2026-11-29T23:00:00+09:00' }; $item } }
    & $mod { Update-WtPlanView }; Sync-WtTestView; $again += "$($f.Count.Text):$(Get-WtTestFound 'vendor')"
    & $mod { param($id) Remove-WtPlanItem $id } $findPlan.id; & $mod { param($id) Remove-WtPlanItem $id } $findOther.id; Sync-WtTestView 1; $again += "$($f.Bar.Visibility)"
    Assert-WtTest 'WPF 찾기: 고치거나, 다른 계획서를 열거나, 다른 곳에서 바뀌면 다시 세고 칠하며, 계획서가 없으면 닫힌다' (($again -join ' ') -ceq '2/10 2/12 2개:SRV-02:SRV-02 12개 13개:SRV-02 Collapsed') ($again -join ' ')
    # 읽기 전용 · 저장하지 못한 계획서 · 닫기와 포커스 · 더 보기 · 글 칸 안의 Ctrl+H
    Reset-WtTestFind; $doc = Get-WtTestDoc; $f = Get-WtTestFind; $null = & $ctrlKey 'H'; Set-WtTestQuery 'SRV-02'
    & $mod { $script:readOnly = $true }; & $findMod { Show-WtPlanFind }; $f.Replace.Text = 'x'; $lockLook = "$($f.Count.Text)|$($f.All.IsEnabled)|$($f.One.ToolTip)"; & $findMod { Invoke-WtPlanReplace -All }; $lockLook += "|$((Get-WtTestPlan).title)"; & $mod { $script:readOnly = $false }; & $findMod { Show-WtPlanFind }
    [void](Send-WtTestKey 'F3'); [void](Send-WtTestKey 'F3'); $null = Send-WtTestKey 'Escape'; Sync-WtTestView 1
    $closeLook = "$($f.Bar.Visibility)|$($doc.Cells['target'].Button.IsKeyboardFocused)|$(Get-WtTestFound 'title')|$($null -eq (Get-WtTestDoc).Edit)"
    $null = Send-WtTestKey 'F3'; Sync-WtTestView 1; $closeLook += "|$($f.Bar.Visibility)|$($f.Count.Text)"
    [void](& $findMod { Close-WtPlanFind })
    [void](Open-WtTestCell 'f2b2/who'); $null = Send-WtTestKey 'H' 'Control'; Sync-WtTestView 1; $boxLook = "$($f.ReplaceRow.Visibility)|$($null -eq (Get-WtTestDoc).Edit)|$((Get-WtTestPlan).steps[1].who)|$($f.Count.Text)"
    $menu = [System.Windows.Controls.ContextMenu]::new(); & $mod { param($m) Update-WtPlanMoreMenu $m } $menu
    $menuLook = (@($menu.Items | Select-Object -First 5 | ForEach-Object { if ($_ -is [System.Windows.Controls.MenuItem]) { "$($_.Header):$($_.InputGestureText)" } else { '-' } }) -join ' ')
    Assert-WtTest 'WPF 찾기: 읽기 전용은 바꾸기만 막고, Esc로 닫으면 찾던 칸에 포커스, F3으로 다시 열며, 글 칸에서도 Ctrl+H, 더 보기에 있다' (
        $lockLook -ceq '1/10|False|고칠 수 없는 계획서입니다.|SRV-02 교체' -and $closeLook -ceq 'Collapsed|True||True|Visible|2/10' -and $boxLook -ceq 'Visible|True|SRV-02 담당|9/10' -and
        $menuLook -ceq '실행 취소:Ctrl+Z 다시 실행:Ctrl+Y - 찾아 바꾸기:Ctrl+H -') "$lockLook / $closeLook / $boxLook / $menuLook"
    # 오류 자리 · 빈칸 · 자리표와 겹친 표시, 아직 그리지 않은 단계로 가기, 글자마다 찾기
    Reset-WtTestFind; $doc = Get-WtTestDoc; $f = Get-WtTestFind
    Set-WtTestCell 'impact' '앞 {작업일} (월) 뒤'; Set-WtTestCell 'f2b2/who' '담당'; & $mod { $script:checkAll = $true; Invoke-WtPlanCheck }; Sync-WtTestView 1
    $null = & $ctrlKey 'F'; Set-WtTestQuery '월) 뒤'; $bothLook = Get-WtTestFound 'impact'; $badRuns = @($doc.Cells['impact'].Button.Content.Inlines | Where-Object { [object]::ReferenceEquals($_.Style, (& $docMod { $script:styles['Plan.Run.Bad'] })) } | ForEach-Object Text) -join ','
    Set-WtTestQuery ' ] 확'; $blankRuns = @($doc.Cells['f2b2/body'].Button.Content.Children[1].Inlines | Where-Object { $_ -is [System.Windows.Documents.Run] } | ForEach-Object { "$($_.Text)<$($_.Tag[3])>" }) -join ''
    $f.Regex.IsChecked = $true; Set-WtTestQuery '.'; $dotLook = Get-WtTestFound 'f1a1/body'; $f.Regex.IsChecked = $false
    $longSteps = @(1..60 | ForEach-Object { New-WtTestStep ('s{0:000}' -f $_) '작업' "단계 $_" @(1..6 | ForEach-Object { "줄 $_" }) })
    $longSteps[58].lines[4].text = 'SRV-99 여기'
    $long = New-WtTestPlan '긴 계획서' '2026-12-04' $longSteps
    Edit-WtTestFile { param($items) $items; $long }; & $mod { Update-WtPlanView }; & $mod { param($id) Open-WtPlanItem $id } $long.id
    # 보이는 칸은 바로, 나머지는 한가할 때 나눠 칠한다
    Set-WtTestQuery 'SRV-99'; Move-WtPlanFind
    $farNow = Get-WtTestFound 's059/body'; Sync-WtTestView
    $farRun = @((Get-WtTestDoc).Cells['s059/body'].Button.Content.Children | ForEach-Object { $_.Inlines } | Where-Object { $_ -is [System.Windows.Documents.Run] -and $_.Text -ceq 'SRV-99' })[0]
    $farY = $farRun.Parent.TranslatePoint([System.Windows.Point]::new(0, $farRun.ContentStart.GetCharacterRect('Forward').Y), (Get-WtTestDoc).Scroll).Y
    $farLook = "$($f.Count.Text)|$($farY -ge 0 -and $farY + 18 -le (Get-WtTestDoc).Scroll.ViewportHeight)|$((Get-WtTestDoc).Current)|$($null -eq (Get-WtTestDoc).Edit)"
    $f.Query.Text = '줄 3'; & $findMod { Complete-WtPlanFindTyping }
    $lazyLook = "$((Get-WtTestDoc).FoundWait.Count -gt 40)|$(Get-WtTestFound 's050/body')"; Sync-WtTestView; $lazyLook += "|$((Get-WtTestDoc).FoundWait.Count)|$(Get-WtTestFound 's050/body')"
    (Get-WtTestDoc).Scroll.ScrollToTop(); Sync-WtTestView; $f.Query.Text = 'SRV-99'; & $findMod { Complete-WtPlanFindTyping }; $lazyLook += "|$(Get-WtTestFound 's059/body')"; Sync-WtTestView
    Assert-WtTest 'WPF 찾기: 오류 · 빈칸과 겹쳐도 찾은 자리가 보이고 글은 그대로, 맞붙은 자리는 하나로 칠하며, 아직 그리지 않은 단계로도 간다' (
        $bothLook -ceq '[월)]_,[ 뒤]_' -and $badRuns -ceq '(' -and $blankRuns -ceq 'SRV-02 정지 <text>1단계<step> 뒤<text>[  <blank> ]<blank> 확<text>인 SRV-02<text>' -and $dotLook -clike '*RV-02 백업,ssh SRV-02,백업본 확인,cp a, SRV-02' -and $farLook -ceq '1/1|True|s059|True' -and $lazyLook -ceq 'True||0|줄 3|[SRV-99]_' -and $farNow -ceq '[SRV-99]_') "$lazyLook / $farNow / $bothLook / $badRuns / $blankRuns / $dotLook / $farLook"
    [void](& $findMod { Close-WtPlanFind })
    # ---- 빈 칸의 예시 글자 · 넣기 · 구간 단추 ---------------------------------------------------------------
    Reset-WtTestRest; $doc = Get-WtTestDoc
    Set-WtTestCell 'time' ''; Set-WtTestCell 'a1b2/time' ''; Set-WtTestCell 'date' ''
    $hintOf = { param($key) [void](Open-WtTestCell $key); $h = (Get-WtTestDoc).Edit.Root.FindName('Hint'); "$($h.Text):$($h.IsVisible):$($h.HorizontalAlignment)" }
    $hints = "$(& $hintOf 'time')|"; Add-WtTestTyping '1'; Sync-WtTestView 1; $hints += "$((Get-WtTestDoc).Edit.Root.FindName('Hint').IsVisible)|"; (Get-WtTestBox).Text = ''; Sync-WtTestView 1; $hints += "$((Get-WtTestDoc).Edit.Root.FindName('Hint').IsVisible)|"; Close-WtTestCell
    $hints += "$(& $hintOf 'a1b2/time')|"; Close-WtTestCell
    # 좁은 예정 구간: 잘리지 않고 두 줄이며, 이름뿐인 단계에서도 줄 높이가 그대로다
    Set-WtTestCell 'c3d4/body' '패치 적용'; Set-WtTestCell 'c3d4/time' ''; Sync-WtTestView 1; $rowHeight = (Get-WtTestDoc).Rows['c3d4'].Root.ActualHeight
    [void](Open-WtTestCell 'c3d4/time'); Sync-WtTestView 1; $hint = (Get-WtTestDoc).Edit.Root.FindName('Hint')
    $hintFit = "$($hint.TextWrapping)|$($hint.ActualHeight -ge 2 * $hint.FontSize)|$([Math]::Abs((Get-WtTestDoc).Rows['c3d4'].Root.ActualHeight - $rowHeight) -lt 0.1)|$($hint.ActualHeight -le $rowHeight)"; Close-WtTestCell
    $hints += "$(& $hintOf 'date')|"; Close-WtTestCell; $hints += "$(& $hintOf 'owner')"; Close-WtTestCell
    $hintLeft = "$((Get-WtTestPlan).fields.time)|$((Get-WtTestPlan).steps[0].time)|$(Get-WtTestCellText 'time')|$(Get-WtTestCellText 'a1b2/time')"
    $hintDocx = Copy-WtItem (Get-WtTestPlan); $hintDocx.date = '2026-12-04'
    $hintZip = [System.IO.Compression.ZipArchive]::new([System.IO.MemoryStream]::new((ConvertTo-WtWorkplanDocx $hintDocx)))
    $hintXml = [System.IO.StreamReader]::new($hintZip.GetEntry('word/document.xml').Open()).ReadToEnd(); $hintZip.Dispose()
    Assert-WtTest 'WPF 예시 글자: 작업 일자 · 작업 시간 · 예정 구간을 고치는 중에 비었을 때만 보이고, 저장 · 보는 칸 · docx에 들어가지 않는다' (
        $hints -ceq '예: 18:00 시작:True:Stretch|False|True|예: 18:00, 10분:True:Center|예: 2026-12-04:True:Stretch|:False:Stretch' -and $hintFit -ceq 'Wrap|True|True|True' -and $hintLeft -ceq '|||' -and -not $hintXml.Contains('예:')) "$hints / $hintFit / $hintLeft"
    # 넣기: 열린 칸의 우클릭 메뉴 · 보는 칸의 우클릭 메뉴. @ 메뉴와 같은 항목과 동작
    Reset-WtTestRest; $doc = Get-WtTestDoc
    $insertOf = {
        param($menu)
        $sub = @($menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '넣기' })[0]
        if ($sub) { $sub.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::SubmenuOpenedEvent)); $sub }
    }
    $labels = { param($sub) (@($sub.Items | ForEach-Object { if ($_ -is [System.Windows.Controls.MenuItem]) { "$($_.Header)=$($_.InputGestureText)" } else { '-' } }) -join ',') }
    $pickItem = { param($sub, $head) $entry = @($sub.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq $head })[0]; $entry.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)); Sync-WtTestView 1 }
    [void](Open-WtTestCell 'impact'); (Get-WtTestBox).Text = '이상 시 @'; (Get-WtTestBox).CaretIndex = 6; Add-WtTestTyping ''; & $docMod { Update-WtPlanSuggest $script:doc.Edit -Typed }
    $atItems = & $docMod { Get-WtPlanSuggestItems $script:doc.Edit '' }; $atLabels = @($atItems | ForEach-Object { $(if ($_.Line) { '-,' }) + "$($_.Label)=$($_.Note)" }) -join ','
    & $docMod { Hide-WtPlanSuggest $script:doc.Edit }
    (Get-WtTestBox).Text = '이상 시 여기 확인'; (Get-WtTestBox).Select(5, 2)
    & $docMod { Update-WtPlanBoxMenu $script:doc.Edit }; $sub = & $insertOf (Get-WtTestDoc).Edit.Menu; $subLabels = & $labels $sub
    $firstStep = [string]@($sub.Items)[0].Header
    & $pickItem $sub $firstStep; $inserted = "$((Get-WtTestBox).Text)|$((Get-WtTestBox).CaretIndex)|$((Get-WtTestBox).IsKeyboardFocused)"
    [void](Get-WtTestBox).Undo(); $inserted += "|$((Get-WtTestBox).Text)"
    # 커서가 빈칸 · 자리표 안이거나 그 일부를 골랐으면 그것 대신(쪼개지 않는다), 끝에 붙은 커서면 그 자리
    $inToken = foreach ($case in @('앞 [    ] 뒤', 4, 0), @('앞 {작업일} 뒤', 4, 0), @('앞 {작업일} 뒤', 3, 2), @('앞 {작업일} 뒤', 2, 0), @('앞 {작업일} 뒤', 7, 0)) {
        (Get-WtTestBox).Text = $case[0]; (Get-WtTestBox).Select($case[1], $case[2])
        & $pickItem (& $insertOf (Get-WtTestDoc).Edit.Menu) '현장에서 적을 빈칸'; (Get-WtTestBox).Text
    }
    Close-WtTestCell -Cancel
    [void](Open-WtTestCell 'title'); & $docMod { Update-WtPlanBoxMenu $script:doc.Edit }; $noInsert = $null -eq (& $insertOf (Get-WtTestDoc).Edit.Menu); Close-WtTestCell -Cancel
    $viewMenu = { param($key, $hit) $m = [System.Windows.Controls.ContextMenu]::new(); $c = (Get-WtTestDoc).Cells[$key]; & $docMod { param($menu, $cell, $h) Add-WtPlanMenuItems $menu $cell $h ([string]$cell.Step) } $m $c $hit; $m }
    Set-WtTestCell 'reason' '앞 뒤'; Set-WtTestCell 'impact' '[   ]'
    $m1 = & $viewMenu 'reason' @{ Line = 0; Offset = 2; Kind = 'text'; Start = 0; Length = 3; Over = $true }; & $pickItem (& $insertOf $m1) '작업 일자, 파일 이름용'; $viewLook = "$((Get-WtTestDoc).Edit.Cell.Key)|$((Get-WtTestBox).Text)"; Close-WtTestCell; $viewLook += "|$((Get-WtTestPlan).fields.reason)"
    $m2 = & $viewMenu 'impact' $null; & $pickItem (& $insertOf $m2) '현장에서 적을 빈칸'; Close-WtTestCell; $viewLook += "|$((Get-WtTestPlan).fields.impact)"
    $m3 = & $viewMenu 'b2c3/body' $null; $ownStep = -not (& $labels (& $insertOf $m3)).Contains('=2단계'); & $pickItem (& $insertOf $m3) $firstStep; Close-WtTestCell; $viewLook += "|$(@((Get-WtTestPlan).steps[1].lines)[-1].text)"
    $m4 = & $viewMenu 'a1b2/who' $null; $noInsert = $noInsert -and $null -eq (& $insertOf $m4)
    Assert-WtTest 'WPF 넣기: 열린 칸 · 보는 칸의 우클릭에 @ 메뉴와 같은 항목이 있고, 커서 자리(고른 글 · 빈칸뿐인 칸은 그 대신)에 넣으며, 자리표를 쓰지 않는 칸에는 없다' (
        $subLabels -ceq $atLabels -and $subLabels.Contains('-,작업 일자=') -and $inserted -ceq '이상 시 {1단계} 확인|10|True|이상 시 여기 확인' -and $noInsert -and $ownStep -and
        ($inToken -join '|') -ceq '앞 {현장} 뒤|앞 {현장} 뒤|앞 {현장} 뒤|앞 {현장}{작업일} 뒤|앞 {작업일}{현장} 뒤' -and
        $viewLook -ceq 'reason|앞 {작업일8}뒤|앞 {작업일8}뒤|{현장}|비정상 시 {단계:a1b2} 복구{단계:a1b2}') "$subLabels // $atLabels // $inserted // $noInsert $ownStep // $($inToken -join '|') // $viewLook"
    # 우클릭이 실제로 열리는 길: 칸의 메뉴 열기 신호는 문서까지 올라간다
    Reset-WtTestRest; $doc = Get-WtTestDoc; Set-WtTestCell 'reason' '앞 [   ] 뒤'; Sync-WtTestView
    [void](Open-WtTestCell 'impact'); $route = "$(Send-WtTestMenu (Get-WtTestBox))|$($doc.Edit.Cell.Key)|$($doc.Edit.Menu.Items[0].Header)|"
    (Get-WtTestBox).Text = '고치던 글'
    $route += "$(Send-WtTestMenu $doc.Cells['reason'].Button 5)|$($null -eq $doc.Edit)|$((Get-WtTestPlan).fields.impact)|$(@($doc.Paper.ContextMenu.Items | ForEach-Object Header) -contains '넣기')"
    Assert-WtTest 'WPF 고치는 칸의 우클릭: 그 칸의 메뉴가 열리고(문서가 막지 않는다), 다른 칸을 우클릭하면 고치던 칸을 닫고(저장) 그 칸의 메뉴가 열린다' (
        $route -ceq 'False|impact|넣기|False|True|고치던 글|True') $route
    # 단계가 없는 계획서
    & $mod { $next = $script:plan.PSObject.Copy(); $next.steps = @(); Set-WtPlan $next $script:plan @() }; Sync-WtTestView 1; $doc = Get-WtTestDoc
    $noStep = & $labels (& $insertOf (& $viewMenu 'reason' $null))
    [void](Open-WtTestCell 'reason'); & $docMod { Update-WtPlanBoxMenu $script:doc.Edit }; $noStep2 = & $labels (& $insertOf $doc.Edit.Menu); Close-WtTestCell -Cancel
    Assert-WtTest 'WPF 넣기: 단계가 없으면 작업 일자와 현장 빈칸만' ($noStep -ceq '작업 일자=2026-12-04 (금),작업 일자, 파일 이름용=20261204,작업 일자, 문장용=12월 4일 (금),현장에서 적을 빈칸=[      ]' -and $noStep2 -ceq $noStep) "$noStep / $noStep2"
    # 구간: 올리거나 포커스를 주면 펼침 표시가 보이고 자리 폭은 그대로다
    Reset-WtTestRest; $doc = Get-WtTestDoc; $phase = $doc.Rows['a1b2'].Phase; Sync-WtTestView
    $glyph = $phase.Template.FindName('Chevron', $phase)
    $phaseLook = "$($glyph.Visibility)|"; $phaseWidth = $phase.ActualWidth; [void]$phase.Focus(); Sync-WtTestView 1
    $phaseLook += "$($glyph.Visibility)|$([Math]::Abs($phase.ActualWidth - $phaseWidth) -lt 0.1)|$($glyph.Text -ceq [string][char]0xE70D)|$($glyph.TranslatePoint([System.Windows.Point]::new($glyph.ActualWidth, 0), $doc.Rows['a1b2'].Root).X -le 52.5)"
    [void]$doc.Cells['title'].Button.Focus(); Sync-WtTestView 1; $phaseLook += "|$($glyph.Visibility)"
    Assert-WtTest 'WPF 구간: 포커스를 주면(올림도) 펼침 표시가 단계 칸 안에 보이고 자리 폭은 그대로다' ($phaseLook -ceq 'Hidden|Visible|True|True|True|Hidden') $phaseLook
    Assert-WtTest 'WPF 작업계획서: 찾아 바꾸기를 돌리는 동안 뜻밖의 오류가 없었다' (-not (Get-WtTestMods).Count) ((Get-WtTestMods) -join '; ')
} finally {
    foreach ($k in $hosts) { if ($k.Source) { $k.Source.RootVisual = $null; $k.Source.Dispose() } }
    if ($uiMod) { & $uiMod { if ($script:realMods) { Set-Item function:script:Get-WtKeyModifiers $script:realMods } } }
    & (Get-Module Shell) { $script:window = $null }
    foreach ($test in $tests) { Remove-WtTestData $test }
}
