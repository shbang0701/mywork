<#
.SYNOPSIS
    작업계획서 화면을 임시 데이터로 검사한다: 목록, 3탭, 칸과 표, 단계, 자리표, 일시, 확인, 찾아 바꾸기, 내보내기, 저장과 합치기, 끝내기.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    화면은 업무 탭의 틀에 얹어 숨김 호스트(WindowStyle=0인 HwndSource)에 배치하고 창과 팝업을 띄우지 않는다(팝업과 묻는 창은 여는 함수를 바꿔 끼운다).
    실제 한글 입력기의 조합은 흉내 내지 못한다. 조합 이벤트와 입력기가 가져간 키를 올려 그 뒤처리를 본다.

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
foreach ($file in 'Workplan', 'WorkplanData', 'WorkplanDocx', 'WorkplanFind', 'WorkplanForm', 'WorkplanFormats', 'WorkplanSide') { Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking }
if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 작업계획서 화면 (Windows STA에서만)'; return }
$mod = Get-Module Workplan; $formMod = Get-Module WorkplanForm; $sideMod = Get-Module WorkplanSide; $findMod = Get-Module WorkplanFind; $shellMod = Get-Module Shell
$today = [datetime]::new(2026, 11, 29)
$at = '2026-11-28T09:00:00+09:00'
$tests = [System.Collections.Generic.List[object]]::new()
$hosts = [System.Collections.Generic.List[object]]::new()
$uiMod = $null

# ---- 자료
function New-WtTestStep([string]$Id, [string]$Phase, [string]$Title, [string[]]$Lines = @(), [string]$Time = '', [string]$Who = '담당 A') {
    [pscustomobject]@{ id = $Id; phase = $Phase; time = $Time; title = $Title; lines = @($Lines | ForEach-Object { [pscustomobject]@{ text = $_ } }); who = $Who }
}
function New-WtTestPlan([string]$Title, $Date, [object[]]$Steps = @(), [int]$Builds = 0) {
    $plan = New-WtWorkplan -Author '홍길동' -Owner '김철수' -At $at
    $plan.title = $Title; $plan.schedule.startDate = $Date; $plan.steps = @($Steps)
    foreach ($name in 'number', 'dept', 'prepare', 'risk', 'criteria', 'deadline', 'notify') { $plan.fields.$name = '없음' }
    $plan.people[1].name = '협력사 A'
    $plan.builds = @(for ($i = 1; $i -le $Builds; $i++) { [pscustomobject]@{ formatId = 'detail'; formatName = '상세 작업계획서'; n = $i; at = "2026-11-28T1$($i):00:00+09:00"; path = "C:\out\plan_v$i.docx" } })
    $plan
}
function Get-WtTestSteps {
    New-WtTestStep 'a1b2' '사전' '설정 백업' @('여유 확인', 'df -h /tmp', 'tar czpf /tmp/cfg_{작업일8}.tar.gz /etc') '18:00, 10분'
    New-WtTestStep 'b2c3' '작업' '서비스 정지' @('systemctl status app', '비정상 시 {단계:a1b2} 복구 [   ]')
    New-WtTestStep 'c3d4' '작업' '패치 적용' @('dnf update -y', '{단계:b2c3} 다시 확인 {현장}')
}
function Get-WtTestJson($Value) { ConvertTo-Json -InputObject $Value -Depth 20 -Compress }

try {
    # ---- 화면 준비 ----------------------------------------------------------------------------------
    & $mod { param($t) $script:testToday = $t; function script:Get-WtPlanToday { $script:testToday }
        $script:testErrors = [System.Collections.Generic.List[string]]::new(); $script:testFail = $false
        function script:Show-WtError { param($ErrorRecord, $Where) $script:testErrors.Add("$Where, $($ErrorRecord.Exception.Message)") }
        function script:Show-WtMessage { param($Text, $Title, $Icon) $script:testErrors.Add("알림, $Text") }
        function script:Save-WtWorkplan { if ($script:testFail) { throw '가짜 저장 실패' }; WorkplanData\Save-WtWorkplan @args }
        $script:testMenus = 0; function script:Open-WtButtonMenu { param($Button, [switch]$Right) $script:testMenus++ }
        $script:testOpens = [System.Collections.Generic.List[string]]::new(); function script:Open-WtPath { param($Path, [switch]$Reveal, $NotFound) $script:testOpens.Add("$(if ($Reveal) { '보기' } else { '열기' }) $Path") }
        $script:testClip = ''; $script:setClipboard = { param($Text) $script:testClip = $Text }
        $script:testChoice = 'cancel'; $script:testAsks = [System.Collections.Generic.List[string]]::new()
        function script:Read-WtPlanDocxChoice { param($Title, $Lines) $script:testAsks.Add("$Title|$($Lines -join '|')"); $script:testChoice }
        function script:Read-WtPlanDateChoice { param($Title, $Lines) $script:testAsks.Add("$Title|$($Lines -join '|')"); $script:testChoice } } $today
    # 팝업과 메뉴는 따로 뜨는 창이라 열지 않고 연 것만 적는다
    & $formMod { param($t) $script:testToday = $t; function script:Get-WtPlanFormToday { $script:testToday }
        $script:testPopup = 0; function script:Set-WtPlanPopup { param($Popup, $Open) if ($Open) { $script:testPopup++ } }
        function script:Open-WtDayPicker { param($Picker, $Selected, $Today) $script:testPopup++; $Picker.Selected = $Selected; $Picker.Today = $Today; $Picker.Month = $(if ($Selected) { $Selected } else { $Today }); Update-WtDayPicker $Picker }
        $script:testMenus = 0; function script:Open-WtButtonMenu { param($Button, [switch]$Right) $script:testMenus++ }
        $script:testTabbed = $false; function script:Test-WtPlanTabbed { $script:testTabbed } } $today
    $uiMod = Get-Module Ui
    & $uiMod { $script:realMods = (Get-Item function:Get-WtKeyModifiers).ScriptBlock; $script:testMods = [System.Windows.Input.ModifierKeys]::None; function script:Get-WtKeyModifiers { $script:testMods } }
    $modHolders = @($formMod, $sideMod, $findMod, (Get-Module Workflows), $mod)
    foreach ($m in $modHolders) { & $m { $script:testMods = [System.Windows.Input.ModifierKeys]::None; function script:Get-WtKeyModifiers { $script:testMods } } }
    function Set-WtTestMods([string]$Mods = 'None') { $value = [Enum]::Parse([System.Windows.Input.ModifierKeys], $Mods); foreach ($m in $modHolders) { & $m { param($v) $script:testMods = $v } $value } }

    function Sync-WtTestView([int]$Pass = 1) {
        $k = $hosts[$hosts.Count - 1]
        for ($i = 0; $i -lt $Pass; $i++) {
            $k.Root.Measure([System.Windows.Size]::new($k.W, $k.H)); $k.Root.Arrange([System.Windows.Rect]::new(0, 0, $k.W, $k.H)); $k.Root.UpdateLayout()
            [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
    }
    function Close-WtTestView { foreach ($k in $hosts) { if ($k.Source) { $k.Source.RootVisual = $null; $k.Source.Dispose(); $k.Source = $null } } }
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
        Sync-WtTestView 2
        & $mod { Invoke-WtPlanCheck }
        $view
    }
    function New-WtTestStore([string]$Name, [object[]]$Plans) {
        $test = New-WtTestData $Name
        $tests.Add($test)
        $store = (Get-WtWorkplanStore).Store
        foreach ($one in $Plans) { $store = WorkplanData\Save-WtWorkplan -Store $store -Plan $one -At $at }
        Wait-WtTestWrites
        $test
    }
    # 파일에 쓰인 것 (저장 통로가 다 쓴 뒤)
    function Get-WtTestFile { Wait-WtTestWrites; ([System.IO.File]::ReadAllText((Get-WtStorePath 'workplans')) | ConvertFrom-Json -Depth 20 -DateKind String).items }
    function Get-WtTestSaved([string]$Id = $main.id) { @(Get-WtTestFile | Where-Object { $_.id -ceq $Id })[0] }
    # 다른 프로그램이 파일을 바꾼 것처럼 바로 쓴다. $Change는 $main의 항목을 받아 고친다
    function Edit-WtTestFile([scriptblock]$Change, [string]$Id = $main.id) {
        Wait-WtTestWrites
        $path = Get-WtStorePath 'workplans'
        $doc = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json -Depth 20 -DateKind String
        foreach ($item in $doc.items) { if ($item.id -ceq $Id) { & $Change $item $doc } }
        [System.IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject $doc -Depth 20), [System.Text.UTF8Encoding]::new($false))
    }
    function Get-WtTestPlan { & $mod { $script:plan } }
    function Get-WtTestForm { & $formMod { $script:form } }
    function Get-WtTestCell([string]$Key) { & $formMod { param($k) Get-WtPlanCell $k } $Key }
    function Open-WtTestCell([string]$Key, $Where) { $ok = & $formMod { param($k, $a) Open-WtPlanCell $k -At $a } $Key $Where; Sync-WtTestView; $ok }
    function Get-WtTestBox { $f = Get-WtTestForm; if ($f.Edit) { $f.Edit.Box } else { [System.Windows.Input.Keyboard]::FocusedElement } }
    function Close-WtTestCell([switch]$Cancel) { & $formMod { param($c) Close-WtPlanCell -Cancel:$c } ([bool]$Cancel) }
    # 칸을 열어 글을 갈아 끼우고 닫는다 (사용자가 다 지우고 친 것)
    function Set-WtTestCell([string]$Key, [string]$Text) { [void](Open-WtTestCell $Key); (Get-WtTestCell $Key).Box.Text = $Text; Close-WtTestCell; Sync-WtTestView }
    # 커서 자리에 한 글자씩 친다
    function Add-WtTestTyping([string]$Text) { $b = Get-WtTestBox; foreach ($ch in $Text.ToCharArray()) { $i = $b.CaretIndex; $b.BeginChange(); $b.Select($i, 0); $b.SelectedText = [string]$ch; $b.Select($i + 1, 0); $b.EndChange() } }
    # 화면에 보이는 칸의 글: 글 상자면 그 글, 보는 칸이면 조각을 이은 것
    function Get-WtTestText([string]$Key) {
        $cell = Get-WtTestCell $Key
        if ($cell.Box) { return $cell.Box.Text.Replace("`r`n", "`n") }
        (@(Get-WtTestRuns $Key | Group-Object Line | ForEach-Object { @($_.Group | ForEach-Object Text) -join '' }) -join "`n")
    }
    function Get-WtTestRuns([string]$Key) {
        $content = (Get-WtTestCell $Key).View.Content
        if ($content -isnot [System.Windows.Controls.Panel]) { return }
        foreach ($child in $content.Children) {
            $block = if ($child -is [System.Windows.Controls.Border]) { $child.Child } else { $child }
            foreach ($run in $block.Inlines) { if ($run -is [System.Windows.Documents.Run]) { [pscustomobject]@{ Text = $run.Text; Kind = [string]$run.Tag[3]; Line = $run.Tag[0]; Back = [string]$run.Background; Font = $block.FontFamily.Source.Split(',')[0]; Command = $child -is [System.Windows.Controls.Border] } } }
        }
    }
    function Get-WtTestNotice { & $mod { if ($script:ui.Notice.Visibility -eq 'Visible') { $script:ui.NoticeText.Text } else { '' } } }
    function Get-WtTestStatus { Wait-WtTestWrites; Sync-WtTestView; & $mod { $script:ui.StatusText.Text } }
    function Get-WtTestErrors { & $mod { @($script:testErrors) -join '; ' } }
    function Get-WtTestRowsText { @(& $mod { $script:rows } | ForEach-Object { if ($_.IsHead) { "[$($_.Title)]" } else { "$($_.Title)|$($_.Sub)$(if ($_.Icon) { '|!' })" } }) -join ' / ' }
    function Get-WtTestSteps2 { @((Get-WtTestPlan).steps | ForEach-Object { "$($_.phase):$($_.id)" }) -join ',' }
    function Send-WtTestKey([string]$Key, [string]$Mods = 'None') {
        Set-WtTestMods $Mods
        $k = $hosts[$hosts.Count - 1]
        $e = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $k.Source, 0, [System.Windows.Input.Key]$Key)
        $e.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
        [void][System.Windows.Input.InputManager]::Current.ProcessInput($e)
        Set-WtTestMods; Sync-WtTestView
        $e.Handled
    }
    # 앱 단축키(창이 화면보다 먼저 받아 틀에 넘긴다)
    function Send-WtTestPageKey([string]$Key, [string]$Mods = 'Control') { $ok = & $mod { param($k, $m) Invoke-WtPlanKey ([System.Windows.Input.Key]$k) ([Enum]::Parse([System.Windows.Input.ModifierKeys], $m)) } $Key $Mods; Sync-WtTestView; $ok }
    function Send-WtTestAltKey([string]$Key) {
        $box = [System.Windows.Input.Keyboard]::FocusedElement
        $fake = [pscustomobject]@{ Handled = $false; Key = [System.Windows.Input.Key]::System; SystemKey = [System.Windows.Input.Key]$Key; OriginalSource = $box }
        Set-WtTestMods 'Alt'; & $formMod { param($e) Invoke-WtPlanKeyDown $e } $fake; Set-WtTestMods; Sync-WtTestView
        $fake.Handled
    }
    function Invoke-WtTestClick($Element) { $Element.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)); Sync-WtTestView }
    function Invoke-WtTestMenu($Item) { $Item.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent)); Sync-WtTestView }
    function Get-WtTestMenuText($Menu) { @($Menu.Items | ForEach-Object { if ($_ -is [System.Windows.Controls.MenuItem]) { [string]$_.Header } else { '-' } }) -join ',' }
    function Get-WtTestMenuItem($Menu, [string]$Header) { @($Menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq $Header })[0] }
    function Invoke-WtTestCheck { & $mod { $script:checkAll = $true; Invoke-WtPlanCheck }; Sync-WtTestView }
    function Get-WtTestIssue([string]$Check, [string]$Key) { @(& $mod { $script:issues } | Where-Object { $_.Check -ceq $Check -and (-not $Key -or $_.Key -ceq $Key) })[0] }
    # 그 계획서만 든 새 자료로 다시 시작한다
    function Reset-WtTestPlan([scriptblock]$Change) {
        $plan = New-WtTestPlan 'SRV-01 패치' '2026-12-04' (Get-WtTestSteps)
        if ($Change) { & $Change $plan }
        [void](New-WtTestStore 'workplan-view' @($plan))
        & $mod { $script:testFail = $false; $script:testErrors.Clear(); $script:testAsks.Clear(); $script:testOpens.Clear(); $script:testChoice = 'cancel' }
        $null = Open-WtTestView
        $plan
    }
    $brush = { param($name) [string]$hosts[$hosts.Count - 1].Root.TryFindResource($name) }
    function Assert-WtView([string]$Name, [string]$Got, [string]$Want) {
        $ok = $Got -ceq $Want; $errors = Get-WtTestErrors
        Assert-WtTest "WPF $Name" ($ok -and -not $errors) $(if ($errors) { "오류: $errors" } else { "`n  값: $Got`n  맞는 값: $Want" })
    }

    $addon = Get-WtAddon -Id 'workflows'; $part = @(Get-WtPart -Parent 'workflows')[0]

    # ---- 목록 ---------------------------------------------------------------------------------------
    $main = New-WtTestPlan 'SRV-01 패치' '2026-12-04' (Get-WtTestSteps)
    $active = New-WtTestPlan '여러 날 작업' '2026-11-28'; $active.schedule.endDate = '2026-12-01'
    $wrong = New-WtTestPlan '뒤바뀐 일정' '2026-12-10'; $wrong.schedule.endDate = '2026-12-08'
    $none = New-WtTestPlan '' $null
    $late = New-WtTestPlan '지난 예정' '2026-09-04'
    $done = New-WtTestPlan '끝난 작업' '2026-11-20' @() 2
    $done.builds += [pscustomobject]@{ formatId = 'customer'; formatName = '고객사용 작업계획서'; n = 1; at = '2026-11-28T18:00:00+09:00'; path = 'C:\out\c_v1.docx' }
    [void](New-WtTestStore 'workplan-list' @($active, $main, $none, $done, $late, $wrong, (New-WtTestPlan '먼 작업' '2027-01-08')))
    $lockedId = 'f00000000001'; $brokenId = 'f00000000002'
    Edit-WtTestFile { param($item, $doc) $x = Copy-WtItem $item; $x.id = $lockedId; $x.title = '새 버전 계획'; $x.steps[0].phase = '새구간'; $y = Copy-WtItem $item; $y.id = $brokenId; $y.title = '깨진 계획'; $y.schedule.startDate = '2026-99-99'; $doc.items += $x, $y }
    Set-WtSetting 'workplan.last' $main.id
    $view = Open-WtTestView
    Assert-WtView '목록: 일정 없음, 틀린 일정, 지난 것, 진행 중, 가까운 날짜, 고칠 수 없는 것 순서이고 끝난 작업은 마지막 양식과 판을 보인다' (Get-WtTestRowsText) (
        '[예정] / 제목 없음|작업 일시 없음|! / 지난 예정|09-04 (금), 86일 지남|! / 뒤바뀐 일정|12-10 (목), 일정 확인|! / 여러 날 작업|11-28 ~ 12-01, 진행 중 / SRV-01 패치|12-04 (금), 5일 뒤 / 먼 작업|2027-01-08, 40일 뒤 / 새 버전 계획|읽기 전용 / 깨진 계획|읽지 못한 항목|! / ' +
        '[지난 작업] / 끝난 작업|11-20 (금), 고객사용 작업계획서 v1')
    $list = & $mod { $script:listUi.List }
    Assert-WtView '모듈: 마지막에 연 계획서를 고르고, 목록 위에 있으며, 홈 바로 가기의 이름을 준다' "$($list.SelectedItem.Id -ceq $main.id)|$((& $mod { $script:listUi.Head.Count.Text }).Trim())|$($part.Id)|$($part.KeyPrefix)|$(& $addon.ShortcutTitle "plan:$($main.id)")|$(& $addon.ShortcutExists 'plan:없음')" 'True|9|workplan|plan:|SRV-01 패치|False'
    $menu = & $mod { $script:listUi.List.ContextMenu }
    & $mod { param($id) Update-WtPlanListMenu $script:listUi.List.ContextMenu @($script:rows | Where-Object Id -CEQ $id)[0] } $main.id; $names = Get-WtTestMenuText $menu
    & $mod { param($id) Update-WtPlanListMenu $script:listUi.List.ContextMenu @($script:rows | Where-Object Id -CEQ $id)[0] } $brokenId
    $enabled = @($menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { [int]$_.IsEnabled }) -join ''
    & $mod { Update-WtPlanAddMenu $script:listUi.Add.ContextMenu }
    Assert-WtView '메뉴: 우클릭과 새로 만들기, 깨진 항목은 열기만 된다' "$names|$enabled|$(Get-WtTestMenuText (& $mod { $script:listUi.Add.ContextMenu }))" '열기,복사해서 만들기,-,홈에 고정,-,삭제|1000|빈 계획서,지금 계획서 복사'
    & $mod { param($id) Open-WtPlanItem $id } $lockedId; Sync-WtTestView 2
    $form = Get-WtTestForm
    $look = "$(Get-WtTestStatus)|$(Open-WtTestCell 'title')|$($form.Cells['title'].Box.Text)|$($form.Cells['title'].Box.IsReadOnly)|$($form.Cells['purpose'].View.Focusable)|$($form.Tables['people'].Add.Visibility)|$($form.AddStep.IsEnabled)|$(& $mod { $script:ui.Docx.IsEnabled })"
    & $mod { param($id) Open-WtPlanItem $id } $brokenId; Sync-WtTestView
    $look += "|$(& $mod { "$($script:ui.State.Visibility) $($script:ui.Form.Visibility) $($script:ui.State.Content.Children[0].Text.Substring(0, 13))" })"
    $before = Get-WtTestJson (Get-WtTestFile)
    & $mod { param($a, $b) Remove-WtPlanItem $a; Remove-WtPlanItem $b } $lockedId $brokenId
    Assert-WtView '읽기 전용과 깨진 항목: 보이되 고칠 수 없고, 지우지 않는다' "$look|$((Get-WtTestJson (Get-WtTestFile)) -ceq $before)" '읽기 전용|False|새 버전 계획|True|False|Collapsed|False|False|Visible Collapsed 읽지 못한 계획서입니다.|True'

    # ---- 3탭 ----------------------------------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    $shown = { @('info', 'steps', 'impact' | ForEach-Object { "$_=$($form.Tabs[$_].Scroll.Visibility -eq 'Visible')" }) -join ' ' }
    $tabs = @(foreach ($id in 'info', 'steps', 'impact') { $form.Tabs[$id].Button.IsChecked = $true; Sync-WtTestView; "$($form.Tab) $(& $shown) $($form.AddStep.Visibility)" }) -join ' / '
    Assert-WtView '3탭: 나눔 단추로 한 탭씩 보이고, 단계 추가는 작업 절차에만 있다' "$tabs|$($form.Tabs['steps'].Count.Text)" (
        'info info=True steps=False impact=False Collapsed / steps info=False steps=True impact=False Visible / impact info=False steps=False impact=True Collapsed|3')
    $form.Tabs['info'].Button.IsChecked = $true; Sync-WtTestView
    $route = Test-WtTestInputPath -View $hosts[-1].Root -Element $form.Cells['title'].Box -Target $form.Cells['title'].Box
    $routeView = Test-WtTestInputPath -View $hosts[-1].Root -Element $form.Cells['purpose'].View -Target $form.Cells['purpose'].View
    $left = @('title', 'target', 'summary', 'purpose' | ForEach-Object { [Math]::Round($form.Cells[$_].Root.TranslatePoint([System.Windows.Point]::new(0, 0), $form.Root).X) } | Select-Object -Unique) -join ','
    Assert-WtView '기본 정보: 칸이 실제 좌표에서 눌리고 왼쪽 끝이 128에 맞는다' "$($route.Ok)|$($routeView.Ok)|$left|$([Math]::Round($form.Cells['title'].Box.ActualHeight))" 'True|True|128|32'

    # ---- 칸: 치고 떠나면 저장, 실행 취소, Esc -----------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = '고친 제목'
    $typing = "$(Get-WtTestStatus)|$(& $mod { $script:ui.Title.Text })|$((Get-WtTestPlan).title)"
    [void](Send-WtTestKey 'Return')
    $saved = Get-WtTestSaved
    Assert-WtView '한 줄 칸: 치는 동안 머리 제목이 따라가고, Enter면 저장하고 그 칸에 있는다' "$typing|$($saved.title)|$($saved.rev)|$($null -eq $form.Edit)|$($form.Cells['title'].Box.IsKeyboardFocused)|$(Get-WtTestStatus)" '저장 중…|고친 제목|SRV-01 패치|고친 제목|1|True|True|저장됨'
    [void](Open-WtTestCell 'target'); Close-WtTestCell; [void](Open-WtTestCell 'purpose'); Close-WtTestCell
    Set-WtTestCell 'purpose' "첫 줄`r`n`r`n  셋째 {작업일} "
    $saved = Get-WtTestSaved
    Assert-WtView '여러 줄 칸: 고치지 않으면 저장하지 않고, 줄바꿈과 띄어쓰기는 그대로, 보는 모양은 날짜 값이다' "$($saved.rev)|$($saved.fields.purpose.Replace("`n", '/'))|$((Get-WtTestText 'purpose').Replace("`n", '/'))" '2|첫 줄//  셋째 {작업일} |첫 줄//  셋째 2026-12-04 '
    [void](Open-WtTestCell 'summary'); (Get-WtTestBox).Text = '버릴 글'; & $mod { Save-WtPlanDraft }; $mid = (Get-WtTestSaved).fields.summary
    [void](Send-WtTestKey 'Escape'); $esc = "$mid|$((Get-WtTestSaved).fields.summary)|$((Get-WtTestText 'summary'))"
    $esc += "|$(Send-WtTestPageKey 'Z')|$((Get-WtTestText 'summary'))|$(Send-WtTestPageKey 'Y')|$((Get-WtTestSaved).fields.summary)"
    Assert-WtView 'Esc: 1초 저장된 뒤여도 열 때로 되돌리고, 버린 글은 Ctrl+Z로 되찾는다' $esc '버릴 글|||True|버릴 글|True|'
    Set-WtTestCell 'env' '하나'; Set-WtTestCell 'env' '둘'
    $form.Tabs['steps'].Button.IsChecked = $true; Sync-WtTestView
    $undo = "$(Send-WtTestPageKey 'Z')|$($form.Tab)|$((Get-WtTestSaved).fields.env)|$(Send-WtTestPageKey 'Z')|$((Get-WtTestPlan).fields.env)|$(Send-WtTestPageKey 'Y')|$((Get-WtTestText 'env'))"
    [void](Open-WtTestCell 'env'); Add-WtTestTyping 'x'
    $undo += "|$(Send-WtTestPageKey 'Z')"; Close-WtTestCell -Cancel
    Assert-WtView '실행 취소: 칸 하나가 한 단위이고, 다른 탭이면 바뀐 칸이 있는 탭으로 가며, 치던 글이 있으면 그 칸에 맡긴다' $undo 'True|info|하나|True||True|하나|False'
    [void](Open-WtTestCell 'title'); $box = Get-WtTestBox; $box.SelectAll()
    $paste = [System.Windows.DataObjectPastingEventArgs]::new([System.Windows.DataObject]::new([System.Windows.DataFormats]::UnicodeText, "첫 줄`r`n둘째 줄`r`n"), $false, [System.Windows.DataFormats]::UnicodeText)
    $paste.RoutedEvent = [System.Windows.DataObject]::PastingEvent; $box.RaiseEvent($paste); Close-WtTestCell
    Assert-WtView '붙여넣기: 한 줄 칸에 여러 줄을 넣으면 한 줄로 잇는다' "$((Get-WtTestSaved).title)|$($paste.CommandCancelled)" '첫 줄 둘째 줄|True'

    # 빈 자리를 눌러도 열린 칸이 닫힌다: 눌린 요소가 화면 안이고, 그 누름이 화면 맨 위까지 온다
    [void](Open-WtTestCell 'purpose'); (Get-WtTestBox).Text = '빈 자리를 누르기 전'
    $label = $form.Cells['purpose'].Root.TranslatePoint([System.Windows.Point]::new(-60, 36), $hosts[-1].Root)
    $hit = $hosts[-1].Root.InputHitTest($label); $inside = [object]::ReferenceEquals($hit, $form.Root) -or $form.Root.IsAncestorOf($hit)
    $press = [System.Windows.Input.MouseButtonEventArgs]::new([System.Windows.Input.Mouse]::PrimaryDevice, 0, 'Left'); $press.RoutedEvent = [System.Windows.Input.Mouse]::MouseDownEvent; $hit.RaiseEvent($press)
    Assert-WtView '빈 자리 누르기: 칸 사이를 눌러도 열린 칸을 닫아 저장한다' "$inside|$($null -eq $form.Edit)|$((Get-WtTestSaved).fields.purpose)" 'True|True|빈 자리를 누르기 전'

    # ---- 표: 추가, 편집, 삭제, 실행 취소 ----------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    $tableText = { param($name) @((& $formMod { param($p, $n) , (Get-WtPlanRowsOf $p $n) } (Get-WtTestPlan) $name) | ForEach-Object { $row = $_; @($row.PSObject.Properties | Where-Object Name -CNE 'id' | ForEach-Object Value) -join '=' }) -join ',' }
    $tableLog = @(foreach ($name in 'people', 'impacts', 'tests', 'custom') {
            [void](& $formMod { param($n) Show-WtPlanTarget $n } $name)
            $start = & $tableText $name
            Invoke-WtTestClick $form.Tables[$name].Add
            Add-WtTestTyping '가'; [void](Send-WtTestKey 'Return'); Add-WtTestTyping '나'; [void](Send-WtTestKey 'Return')   # 마지막 행이면 새 행을 더한다
            $grown = & $tableText $name
            [void](Send-WtTestKey 'Return'); [void](Send-WtTestKey 'Return')   # 빈 행에서는 표 밖으로
            $same = (& $tableText $name) -ceq $grown
            $rows = $form.Tables[$name].Rows.Children.Count
            $lastId = @((Get-WtTestCell "$name/$(@((& $formMod { param($p, $n) , (Get-WtPlanRowsOf $p $n) } (Get-WtTestPlan) $name))[-1].id)/$($form.Tables[$name].Spec.Fields[0])").Row)[0]
            Invoke-WtTestClick $form.Tables[$name].ById[$lastId].Remove
            $cut = & $tableText $name; $note = Get-WtTestNotice
            [void](Send-WtTestPageKey 'Z'); $back = (& $tableText $name) -ceq $grown
            [void](Send-WtTestPageKey 'Y')
            "$name $grown $same $rows $cut $note $back $((Get-WtTestFile)[0].PSObject.Properties.Name -ccontains 'people')"
        }) -join ' / '
    Assert-WtView '표 4개: 추가, Enter로 다음 칸과 새 행, 빈 행이면 멈춤, 삭제와 실행 취소' $tableLog (
        'people 내부 담당=김철수,협력업체=협력사 A,가=나,= True 4 내부 담당=김철수,협력업체=협력사 A,가=나 행을 삭제했습니다. True True / ' +
        'impacts 가=나,= True 2 가=나 행을 삭제했습니다. True True / tests 가=나,= True 2 가=나 행을 삭제했습니다. True True / custom 가=나,= True 2 가=나 행을 삭제했습니다. True True')
    # 구분 고르기
    [void](Open-WtTestCell "people/$((Get-WtTestPlan).people[1].id)/role")
    [void](Send-WtTestKey 'F4')
    $roleMenu = $form.Cells["people/$((Get-WtTestPlan).people[1].id)/role"].Button.ContextMenu
    $roles = Get-WtTestMenuText $roleMenu
    Invoke-WtTestMenu (Get-WtTestMenuItem $roleMenu '네트워크')
    Set-WtTestCell "people/$((Get-WtTestPlan).people[0].id)/role" '운영 총괄'
    Assert-WtView '참여 인원: 구분은 보기에서 고르거나(F4) 직접 치고, 고르면 이름 칸으로 간다' "$roles|$((& $tableText 'people'))|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key -like 'people/*')" '내부 담당,✓ 협력업체,DB,네트워크|운영 총괄=김철수,네트워크=협력사 A,가=나|True'

    # 기본 프리셋: 중복 방지
    $main = Reset-WtTestPlan { param($p) $p.tests = @([pscustomobject]@{ id = 'aaaaaa'; item = '백업  확인'; expected = '내가 쓴 결과' }, [pscustomobject]@{ id = 'bbbbbb'; item = '모니터링 확인'; expected = '' }) }; $form = Get-WtTestForm
    [void](& $formMod { Show-WtPlanTarget 'tests' })
    $action = $form.Tables['tests'].Action
    $preset = "$($action.IsEnabled)"; Invoke-WtTestClick $action
    $plan = Get-WtTestPlan
    $preset += "|$($plan.tests.Count)|$($plan.tests[0].expected)|$([bool]$plan.tests[1].expected)|$(Get-WtTestNotice)|$($action.IsEnabled)|$($action.ToolTip)"
    [void](Send-WtTestPageKey 'Z'); $preset += "|$((Get-WtTestPlan).tests.Count)|$($action.IsEnabled)"
    Assert-WtView '기본 프리셋: 같은 항목은 두고 빈 예상 결과만 채우며, 모두 있으면 누를 수 없고, 한 번에 되돌린다' $preset 'True|5|내가 쓴 결과|True|테스트 항목 3개를 넣었습니다.|False|기본 프리셋이 모두 들어 있습니다.|2|True'

    # ---- 확장 항목: 접힘, 무중단 ----------------------------------------------------------------------
    $main = Reset-WtTestPlan { param($p) $p.extra.downtime = '부분 중단'; $p.extra.downtimeText = '30분'; $p.extra.location = '원격'; $p.extra.backup = 'VM'; $p.extra.requestNo = 'REQ-1' }; $form = Get-WtTestForm
    $form.Tabs['impact'].Button.IsChecked = $true; Sync-WtTestView
    $fold = "$($form.FoldBody.Visibility)|$($form.Fold.Sum.Text)"; Invoke-WtTestClick $form.Fold.Root; $fold += "|$($form.FoldBody.Visibility)|$($form.Fold.Sum.Text)"
    $choice = { param($key, $value) Invoke-WtTestClick @((Get-WtTestCell $key).Choice | Where-Object { $_.Content -ceq $value })[0] }
    & $choice 'extra/downtime' '무중단'
    $down = "$((Get-WtTestSaved).extra.downtime) $((Get-WtTestSaved).extra.downtimeText)|$($form.Cells['extra/downtimeText'].Root.Visibility)"
    [void](Send-WtTestPageKey 'Z')
    $down += "|$((Get-WtTestSaved).extra.downtime) $((Get-WtTestSaved).extra.downtimeText)|$($form.Cells['extra/downtimeText'].Root.Visibility)|$($form.Cells['extra/downtimeText'].Box.Text)"
    Assert-WtView '확장 항목: 접으면 채운 것을 요약하고, 무중단이면 예상 시간을 비우고 숨기며, 한 번의 실행 취소로 돌아온다' "$fold|$down" 'Collapsed|부분 중단 30분, 원격, 백업 대상 외 1건|Visible||무중단 |Collapsed|부분 중단 30분|Visible|30분'
    & $choice 'extra/location' '원격'; & $choice 'kind' '기타'
    $pick = "$((Get-WtTestPlan).extra.location)|$((Get-WtTestPlan).fields.kind)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)"
    Add-WtTestTyping '이전'; & $choice 'kind' '정기'; $pick += "|$($form.Cells['kindText'].Root.Visibility)"
    & $choice 'status' '계획'; & $choice 'status' '완료'; $pick += "|$((Get-WtTestPlan).fields.status)"
    Set-WtTestCell 'kindText' ''; $pick += "|$($form.Cells['kindText'].Root.Visibility)"
    Assert-WtView '고르기: 다시 누르면 비우고(진행 상태는 그대로), 기타면 내용 칸으로 가며, 글이 남은 칸은 숨기지 않는다' $pick '|기타|kindText|Visible|완료|Collapsed'

    # ---- 단계: 추가, 옮기기, 삭제, 구간 -----------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    [void](Open-WtTestCell 'steps/a1b2/time')
    Invoke-WtTestClick $form.AddStep
    $newId = (Get-WtTestPlan).steps[1].id
    $add = "$(Get-WtTestSteps2)".Replace($newId, 'new') + "|$((Get-WtTestPlan).steps[1].who)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key -ceq "steps/$newId/title")|$(Get-WtTestNotice)|$((Get-WtTestText 'steps/c3d4/lines').Split("`n")[1])"
    Add-WtTestTyping '끼운 단계'; [void](Send-WtTestKey 'Return'); $add += "|$($form.Edit.Cell.Key -ceq "steps/$newId/lines")"
    Add-WtTestTyping 'uptime'; Close-WtTestCell
    & $mod { Undo-WtPlanNotice }; Sync-WtTestView; $add += "|$(Get-WtTestSteps2)"
    Assert-WtView '단계 추가: 고른 단계 아래에 구간과 담당을 이어받아 넣고, 뒤 번호와 참조가 바뀌며, 알림의 실행 취소는 끼운 것만 뺀다' $add (
        '사전:a1b2,사전:new,작업:b2c3,작업:c3d4|담당 A|True|2단계를 넣었습니다. 뒤 단계 2개와 참조 1곳의 번호가 바뀌었습니다.|3단계 다시 확인 [      ]|True|사전:a1b2,작업:b2c3,작업:c3d4')
    [void](Open-WtTestCell 'steps/b2c3/lines'); (Get-WtTestBox).CaretIndex = 3
    $alt = "$(Send-WtTestAltKey 'Up')|$(Get-WtTestSteps2)|$($form.Edit.Cell.Key)|$((Get-WtTestBox).CaretIndex)|$((Get-WtTestSaved).steps[0].lines[1].text)|$($form.Edit.Box.Text.Split("`n")[1])"
    Close-WtTestCell
    $row = $form.Rows['b2c3']
    $alt += "|$($row.Up.IsEnabled) $($row.Down.IsEnabled)"; Invoke-WtTestClick $row.Down; $alt += "|$(Get-WtTestSteps2)|$(Get-WtTestNotice)"
    Assert-WtView '단계 옮기기: Alt+위로 치던 칸 그대로 옮기고 {n단계}는 단계 id로 저장하며, 단추로도 옮긴다' $alt (
        'True|작업:b2c3,사전:a1b2,작업:c3d4|steps/b2c3/lines|3|비정상 시 {단계:a1b2} 복구 [   ]|비정상 시 {2단계} 복구 [   ]|False True|사전:a1b2,작업:b2c3,작업:c3d4|1단계를 2단계로 옮겼습니다. 단계 2개와 참조 2곳의 번호가 바뀌었습니다.')
    & $formMod { Open-WtPlanPhaseMenu $script:form.Cells['steps/b2c3/phase'] }
    $phaseMenu = $form.Rows['b2c3'].Phase.ContextMenu; $phase = Get-WtTestMenuText $phaseMenu
    Invoke-WtTestMenu (Get-WtTestMenuItem $phaseMenu '사후')
    $phase += "|$((Get-WtTestSaved).steps[1].phase)|$($form.Rows['b2c3'].Phase.Content)|$($form.Rows['b2c3'].Turn.Visibility) $($form.Rows['c3d4'].Turn.Visibility) $($form.Rows['a1b2'].Turn.Visibility)"
    Invoke-WtTestClick @($form.Rows['a1b2'].Ops.Child.Children)[2] 2>$null
    Assert-WtView '구간: 번호 옆 단추에서 고르고, 구간이 바뀌는 자리의 선이 진해진다' $phase '사전,✓ 작업,사후|사후|사후|Visible Visible Collapsed'
    $cut = "$(Get-WtTestSteps2)|$(Get-WtTestNotice)|$(@(Get-WtTestRuns 'steps/b2c3/lines' | Where-Object Kind -CEQ 'missing')[0].Text)"
    [void](Send-WtTestPageKey 'Z'); $cut += "|$(Get-WtTestSteps2)|$((Get-WtTestText 'steps/b2c3/lines').Split("`n")[1])"
    Assert-WtView '단계 삭제: 끊긴 참조를 알리고 [없는 단계]로 보이며, 실행 취소하면 다시 이어진다' $cut (
        '사후:b2c3,작업:c3d4|1단계를 삭제했습니다. 뒤 단계 2개와 참조 1곳의 번호가 바뀌었습니다. 이 단계를 가리키던 참조 1곳이 끊겼습니다.|[없는 단계]|사전:a1b2,사후:b2c3,작업:c3d4|비정상 시 1단계 복구 [   ]')

    # ---- 상세 내용: 명령 줄, 자리표, @ 메뉴 --------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    [void](Open-WtTestCell 'steps/a1b2/title'); Close-WtTestCell
    $fonts = @(Get-WtTestRuns 'steps/a1b2/lines' | Group-Object Line | ForEach-Object { "$($_.Group[0].Command)" }) -join ','
    $chip = @(Get-WtTestRuns 'steps/a1b2/lines' | Where-Object Kind -CEQ 'date')[0]
    $kinds = @(@(Get-WtTestRuns 'steps/b2c3/lines') + @(Get-WtTestRuns 'steps/c3d4/lines') | Where-Object Kind -CNE 'text' | ForEach-Object { "$($_.Kind)$($_.Back -ceq (& $brush @{ step = 'B.Fill.Selected.Nav'; blank = 'B.Status.Warning.Bg'; site = 'B.Status.Neutral.Bg' }[$_.Kind]))" }) -join ','
    Assert-WtView '상세 내용: 명령 줄은 옅은 바탕의 코드 글꼴이고, 날짜, 단계, 빈칸, 현장 빈칸은 저마다의 바탕이다' "$fonts|$(@(Get-WtTestRuns 'steps/a1b2/lines' | Where-Object Command)[0].Font)|$($chip.Text) $($chip.Back -ceq (& $brush 'B.Fill.Selected.Nav'))|$kinds" 'False,True,True|Consolas|20261204 True|stepTrue,blankTrue,stepTrue,siteTrue'
    # 명령어 줄 단추: 커서가 있는 줄만 뒤집고, 줄을 넣고 고쳐도 그 줄에 남는다
    [void](Open-WtTestCell 'steps/a1b2/lines' @{ Line = 0; Offset = 0 })
    $command = $form.Rows['a1b2'].Command
    Invoke-WtTestClick $command; $on = "$($form.Edit.Box.CaretIndex)|$($command.ToolTip)|$($form.Edit.Box.IsKeyboardFocused)"
    (Get-WtTestBox).Select(0, 0); (Get-WtTestBox).SelectedText = "새 줄`r`n"
    $marks = @($form.Edit.Cell.Marks.Children | Where-Object { [string]$_.Background -ceq (& $brush 'B.Bg.Subtle') }).Count
    Close-WtTestCell
    $lines = @((Get-WtTestSaved).steps[0].lines | ForEach-Object { "$($_.text)=$($_.command)" }) -join '/'
    [void](Open-WtTestCell 'steps/a1b2/lines' @{ Line = 1; Offset = 1 }); Invoke-WtTestClick $form.Rows['a1b2'].Command; Close-WtTestCell
    $lines += "|$(@((Get-WtTestSaved).steps[0].lines)[1].PSObject.Properties.Name -join ',')"
    Assert-WtView '명령어 줄 단추: 커서 줄만 바꾸고 위에 줄을 넣어도 그 줄에 남으며, 자동과 같아지면 표시를 지운다' "$on|$($marks -ge 1)|$lines" '0|글로 바꾸기|True|True|새 줄=/여유 확인=True/df -h /tmp=/tar czpf /tmp/cfg_{작업일8}.tar.gz /etc=|text'
    # @ 메뉴
    $suggest = { $sg = $form.Suggest; if ($sg -and $sg.Open) { @($sg.List.ItemsSource | ForEach-Object { "$($_.Label)=$($_.Note)" }) -join ',' } else { '' } }
    [void](Open-WtTestCell 'steps/b2c3/lines'); (Get-WtTestBox).Text = '이상 시 '; (Get-WtTestBox).CaretIndex = 5
    Add-WtTestTyping '@'; $all = & $suggest
    Add-WtTestTyping '패치'; $few = & $suggest; [void](Send-WtTestKey 'Return')
    Add-WtTestTyping ' @사전'; $pre = & $suggest; [void](Send-WtTestKey 'Down'); [void](Send-WtTestKey 'Tab'); $text = (Get-WtTestBox).Text
    Close-WtTestCell
    Assert-WtView '@ 메뉴: 자기를 뺀 단계, 날짜, 현장 빈칸을 보이고 치면 거르며, 단계는 id로 저장한다' "$all|$few|$text|$((Get-WtTestSaved).steps[1].lines[0].text)" (
        '{1단계}=설정 백업,{3단계}=패치 적용,{작업일}=2026-12-04,{작업일8}=20261204,{작업월일} ({요일})=12월 4일 (금),{종료일}=2026-12-04,{사전작업일}=사전 작업일 없음,{현장}=현장에서 적을 빈칸|{3단계}=패치 적용|이상 시 {3단계} {사전작업일}|이상 시 {단계:c3d4} {사전작업일}')
    $quiet = @(foreach ($typed in 'user@', '10.0.0.10@', 'cfg_@', '(@없는말') { [void](Open-WtTestCell 'purpose'); (Get-WtTestBox).Text = ''; Add-WtTestTyping $typed; [bool](& $suggest); Close-WtTestCell -Cancel }) -join ','
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = ''; Add-WtTestTyping '@'; $quiet += ",$([bool](& $suggest))"; Close-WtTestCell -Cancel
    [void](Open-WtTestCell 'purpose'); Add-WtTestTyping '@'; [void](Send-WtTestKey 'Escape'); $quiet += "|$($null -ne $form.Edit) $([bool](& $suggest))"; Add-WtTestTyping '작'; $quiet += " $([bool](& $suggest))"; Close-WtTestCell -Cancel
    Assert-WtView '@ 메뉴: 메일과 명령의 @, 맞는 것 없음, 자리표를 안 쓰는 제목에서는 뜨지 않고, Esc하면 메뉴만 닫는다' $quiet 'False,False,True,False,False|True False False'
    # 자리표 단추와 우클릭 넣기
    [void](Open-WtTestCell 'steps/a1b2/lines' @{ Line = 0; Offset = 2 })
    Invoke-WtTestClick @($form.Rows['a1b2'].Ops.Child.Children)[4]
    $insert = @($form.Rows['a1b2'].Ops.Child.Children)[4].ContextMenu
    Invoke-WtTestMenu (Get-WtTestMenuItem $insert '{작업일}'); $put = "$((Get-WtTestBox).Text.Split("`r")[0])|$($form.Edit.Box.IsKeyboardFocused)"; Close-WtTestCell -Cancel
    Set-WtTestCell 'risk' '앞 [   ] 뒤'; [void](Open-WtTestCell 'risk' @{ Line = 0; Offset = 4 }); $box = Get-WtTestBox
    & $formMod { param($b) Update-WtPlanBoxMenu $b } $box
    $put += "|$(Get-WtTestMenuText $box.ContextMenu)"
    Invoke-WtTestMenu (Get-WtTestMenuItem $box.ContextMenu '현장 빈칸으로 바꾸기'); Close-WtTestCell
    Assert-WtView '자리표 넣기: 단추는 커서 자리에 넣고, 글 상자 우클릭에서 빈칸을 현장 빈칸으로 바꾼다' "$put|$((Get-WtTestSaved).fields.risk)" '새 {작업일}줄|True|자리표 넣기,현장 빈칸으로 바꾸기,-,잘라내기,복사,붙여넣기,-,모두 선택|앞 {현장} 뒤'
    # 글 뒤의 바탕이 글자 자리에 맞는다
    Set-WtTestCell 'target' 'SRV-01 {단계:zzzz} {작업일}'; Sync-WtTestView
    $box = $form.Cells['target'].Box; $marks = @($form.Cells['target'].Marks.Children)
    $spot = $box.GetRectFromCharacterIndex($box.Text.IndexOf('{작업일}'))
    Assert-WtView '글 상자의 자리표 바탕: 없는 단계는 오류, 날짜는 T이고 글자 자리에 맞는다' "$($box.Text)|$($marks.Count)|$([string]$marks[0].Background -ceq (& $brush 'B.Status.Error.Bg'))|$([string]$marks[1].Background -ceq (& $brush 'B.Fill.Selected.Nav'))|$([Math]::Abs([System.Windows.Controls.Canvas]::GetLeft($marks[1]) + 1 - $spot.X) -lt 0.6)" 'SRV-01 {없는 단계:zzzz} {작업일}|2|True|True|True'
    # 단계 우클릭
    & $formMod { Update-WtPlanStepMenu 'b2c3' @{ Line = 0 } }
    Assert-WtView '단계 우클릭: 누른 줄, 위와 아래에 추가, 옮기기, 삭제' (Get-WtTestMenuText $form.StepMenu) '명령어 줄로 바꾸기,-,위에 단계 추가,아래에 단계 추가,-,위로,아래로,-,삭제'

    # ---- 일시: 읽기, 원문 보존, 달력 -------------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    $forms = @(foreach ($typed in '2026-12-11', '20261212', '12/13', '1214') { Set-WtTestCell 'schedule/startDate' $typed; (Get-WtTestSaved).schedule.startDate }) -join ','
    foreach ($pair in @('schedule/startTime', '900'), @('schedule/endDate', '12/16'), @('schedule/endTime', '2:30'), @('schedule/preDate', '12-13')) { Set-WtTestCell $pair[0] $pair[1] }
    $s = (Get-WtTestSaved).schedule
    Assert-WtView '작업 일시: 여러 꼴을 읽어 같은 모양으로 저장하고, 요일과 목록이 따라 바뀐다' "$forms|$($s.startTime) $($s.endDate) $($s.endTime) $($s.preDate)|$($form.Cells['schedule/endDate'].Weekday.Text)|$((& $mod { $script:rows })[1].Sub)" (
        '2026-12-11,2026-12-12,2026-12-13,2026-12-14|09:00 2026-12-16 02:30 2026-12-13|(수)|12-14 ~ 12-16, 15일 뒤')
    Set-WtTestCell 'schedule/endDate' '12/45'; Set-WtTestCell 'schedule/startTime' '아홉시'
    Invoke-WtTestCheck
    $cell = $form.Cells['schedule/endDate']
    $raw = "$((Get-WtTestSaved).schedule.endDate) $((Get-WtTestSaved).schedule.startTime)|$($cell.Box.Text) $($form.Cells['schedule/startTime'].Box.Text)|$($cell.Box.ToolTip)|$($form.Cells['schedule/startTime'].Box.ToolTip)|$(Get-WtTestStatus)|$([string]$cell.Box.BorderBrush -ceq (& $brush 'B.Status.Error.Icon'))"
    $form.Tabs['steps'].Button.IsChecked = $true; Sync-WtTestView; $raw += "|$($form.Tabs['info'].Dot.Visibility)"
    Assert-WtView '못 읽은 일시: 앞 값은 저장된 채 원문이 칸마다 남고, 오류 선과 이유, 저장 안 됨, 다른 탭에서는 오류 점이 보인다' $raw '2026-12-16 09:00|12/45 아홉시|없는 날짜입니다.|시각은 09:00처럼 입력하세요.|저장 안 됨|True|Visible'
    & $mod { Invoke-WtPlanExport 'detail' }; Sync-WtTestView
    $block = "$(Get-WtTestNotice)|$($form.Tab)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)|$($cell.Box.SelectedText)|$([bool](& $mod { $script:making }))"
    & $mod { Update-WtPlanDocxMenu $script:ui.Docx.ContextMenu }
    $first = (& $mod { $script:ui.Docx.ContextMenu }).Items[0]
    Assert-WtView '못 읽은 일시: 이전 값으로 조용히 내보내지 않고 막으며, 그 칸으로 가서 원문을 고른다' "$block|$($first.IsEnabled)|$($first.ToolTip)" 'docx를 만들지 않았습니다. 종료 날짜의 「12/45」를 읽지 못했습니다.|info|schedule/endDate|12/45|False|False|종료 날짜의 「12/45」를 읽지 못했습니다.'
    $ask = "$(& $addon.ConfirmExit.Pending)"; & $mod { $script:testChoice = 'fix' }
    $ask += "|$(& $addon.ConfirmExit.Confirm)|$(& $mod { $script:testAsks[-1] })"; & $mod { $script:testChoice = 'drop' }
    $ask += "|$(& $addon.ConfirmExit.Confirm)|$(& $addon.ConfirmExit.Pending)|$($form.Cells['schedule/endDate'].Box.Text)|$(Get-WtTestStatus)"
    Assert-WtView '끝내기: 못 읽은 원문이 있으면 묻고, 고치기면 끝내지 않으며, 버리면 저장된 값으로 돌아간다' $ask 'True|False|SRV-01 패치|종료 날짜: 12/45|시작 시각: 아홉시|True|False|2026-12-16|저장됨'
    Set-WtTestCell 'schedule/endDate' '내일'; [void](Send-WtTestPageKey 'Z')
    $stale = "$($form.Cells['schedule/endDate'].Box.Text)|"; Set-WtTestCell 'schedule/endDate' '12/18'; $stale += "$($form.Raw.Count)|$((Get-WtTestSaved).schedule.endDate)"
    [void](Open-WtTestCell 'schedule/startDate'); (Get-WtTestBox).Text = '99'; [void](Send-WtTestKey 'Return'); $stale += "|$($null -ne $form.Edit)|$((Get-WtTestBox).SelectedText)"; [void](Send-WtTestKey 'Escape'); $stale += "|$($form.Cells['schedule/startDate'].Box.Text)"
    Assert-WtView '일시 칸: 다시 바르게 쓰면 원문이 없어지고, 못 읽는 글의 Enter는 칸에 남으며, Esc면 열 때로 돌아간다' $stale '내일|0|2026-12-18|True|99|2026-12-14'
    [void](Open-WtTestCell 'schedule/endDate'); [void](Send-WtTestKey 'F4')
    $day = @($form.Picker.Days.Days | Where-Object { $_.Date -eq [datetime]'2026-12-20' })[0]; Invoke-WtTestClick $day.Button
    [void](Open-WtTestCell 'title'); & $formMod { Restore-WtPlanPickerFocus }; $steal = "$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)"
    [System.Windows.Input.Keyboard]::ClearFocus(); & $formMod { Restore-WtPlanPickerFocus }; $steal += ",$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)"
    Assert-WtView '달력이 닫힐 때: 다른 칸을 눌렀으면 포커스를 뺏지 않고, 갈 곳이 없으면 날짜 칸으로 돌아온다' $steal 'title,schedule/endDate'
    Set-WtTestCell 'schedule/endDate' ''; $empty = "$($null -eq (Get-WtTestSaved).schedule.endDate)"
    [void](Send-WtTestPageKey 'Z')
    Set-WtTestCell 'schedule/endDate' '2026-12-01'; Invoke-WtTestCheck
    Assert-WtView '달력에서 고르고, 종료 날짜는 비울 수 있으며, 시작보다 빠르면 칸에 이유가 보인다' "$empty|$((Get-WtTestPlan).schedule.endDate)|$($form.Cells['schedule/endDate'].Box.ToolTip)" 'True|2026-12-01|종료일이 시작일보다 빠릅니다.'

    # ---- 확인: 다른 탭과 접힌 확장 항목으로 가기 ----------------------------------------------------------
    $main = Reset-WtTestPlan { param($p)
        $p.copiedFrom = [pscustomobject]@{ id = 'aaaaaaaaaaaa'; dates = @('2026-11-20') }; $p.fields.criteria = "첫 줄`n1단계 실패 시"
        $p.steps[0].lines[0].text = '백업 이름 before_20261120 확인'; $p.extra.backup = '2026-11-20 백업'; $p.tests = @([pscustomobject]@{ id = 'aaaaaa'; item = '접속'; expected = '' }) }
    $form = Get-WtTestForm
    $side = & $sideMod { $script:side }
    $rowsText = { @(foreach ($child in $side.Checks.Children) {
                if ($child -is [System.Windows.Controls.Button] -and $child.Content -is [System.Windows.Controls.DockPanel]) { "<$(@($child.Content.Children)[2].Text) $(@($child.Content.Children)[1].Text)>" }
                elseif ($child -is [System.Windows.Controls.DockPanel]) { "[$(@($child.Children)[2].Text) $(@($child.Children)[1].Text)]" }
                elseif ($child -is [System.Windows.Controls.Grid]) { "$($child.FindName('Place').Text):$($child.FindName('Text').Text)" }
                elseif ($child -is [System.Windows.Controls.Button]) { "{$($child.Content)}" }
            }) -join ',' }
    Assert-WtView '확인: 일시, 지난 날짜, 글로 적은 단계, 빈칸을 자리 이름과 함께 묶어 보이고, 한꺼번에 바꾸는 단추를 둔다' (& $rowsText) (
        '<12월 4일 금요일 5일 뒤>,[지난 계획서 날짜 2],1단계:before_20261120 확인,확장:2026-11-20 백업,[글로 적은 단계 번호 1],원복:1단계 실패 시,{모두 잇기},[빈칸 2],2단계:비정상 시 1단계 복구 [   ],테스트:예상 결과,[단계 참조 2]')
    $jump = @(foreach ($pair in @('지난 계획서 날짜', 'steps/a1b2/lines'), @('지난 계획서 날짜', 'extra/backup'), @('글로 적은 단계 번호', 'criteria'), @('빈칸', 'tests/aaaaaa/expected')) {
            $form.Tabs['info'].Button.IsChecked = $true; & $formMod { Set-WtPlanFold $false }; Sync-WtTestView
            $issue = Get-WtTestIssue $pair[0] $pair[1]
            Invoke-WtTestClick @($side.Rows | Where-Object { $_.Issue.Key -ceq $pair[1] })[0].Button
            $focus = [System.Windows.Input.Keyboard]::FocusedElement
            "$($form.Tab) $($form.FoldOpen) $((& $formMod { param($e) Find-WtPlanCell $e } $focus).Key -ceq $pair[1]) $($focus.SelectedText -ceq $issue.Match)"
        }) -join ' / '
    Assert-WtView '확인 줄 누르기: 탭을 바꾸고, 접힌 확장 항목을 펼치고, 그 칸의 걸린 글을 고른다' $jump 'steps False True True / impact True True True / impact False True True / impact False True True'
    Close-WtTestCell; & $formMod { Set-WtPlanFold $false }; Sync-WtTestView
    $dots = "$($form.Fold.Bad.Visibility)"; $form.Tabs['info'].Button.IsChecked = $true; Sync-WtTestView
    $dots += "|$($form.Tabs['info'].Dot.Visibility) $($form.Tabs['steps'].Dot.Visibility) $($form.Tabs['impact'].Dot.Visibility)|$($form.Tabs['impact'].Button.ToolTip)"
    Invoke-WtTestClick $side.Checks.Children[0]; $dots += "|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)"
    Assert-WtView '오류 표시: 접힌 확장 항목과 보지 않는 탭에 오류를 보이고, 일시 줄을 누르면 시작 날짜로 간다' $dots 'Visible|Collapsed Visible Visible|오류 1건|schedule/startDate'
    [void](Open-WtTestCell 'criteria'); (Get-WtTestBox).AppendText(' 2단계도'); & $mod { Convert-WtPlanCheck '글로 적은 단계 번호' }; Sync-WtTestView
    $fix = "$((Get-WtTestSaved).fields.criteria.Replace("`n", '/'))|$(Get-WtTestNotice)"
    & $mod { Set-WtPlanAllow @(@($script:issues | Where-Object { $_.Key -ceq 'extra/backup' })[0]) }
    $fix += "|$((Get-WtTestSaved).allowed.Count)|$($null -eq (Get-WtTestIssue '지난 계획서 날짜' 'extra/backup'))"; [void](Send-WtTestPageKey 'Z'); Invoke-WtTestCheck; $fix += "|$($null -ne (Get-WtTestIssue '지난 계획서 날짜' 'extra/backup'))"
    Assert-WtView '모두 잇기와 괜찮음: 열린 칸의 글부터 넣고 바꾸며, 한 번에 되돌린다' $fix '첫 줄/{단계:a1b2} 실패 시 {단계:b2c3}도|2곳을 단계에 이었습니다.|1|True|True'
    $before = @(& $mod { $script:issues } | ForEach-Object { "$($_.Check)/$($_.Key)/$($_.Start)" }) -join ';'
    [void](Open-WtTestCell 'steps/b2c3/lines'); Add-WtTestTyping ' '; & $mod { Invoke-WtPlanCheck }
    $part = @(& $mod { $script:issues } | ForEach-Object { "$($_.Check)/$($_.Key)/$($_.Start)" }) -join ';'; Close-WtTestCell -Cancel
    # 단계 밖의 칸을 고치면 그 확인이 사라진다 (옛 결과가 남지 않는다)
    Set-WtTestCell 'criteria' '고친 기준'; & $mod { Invoke-WtPlanCheck }
    Assert-WtView '확인: 치는 동안 그 단계만 다시 본 결과가 전체를 본 것과 같고, 고친 칸의 옛 확인은 없어진다' "$($before -ceq $part)|$($null -eq (Get-WtTestIssue '글로 적은 단계 번호'))" 'True|True'

    # ---- 단계 목차 -----------------------------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm; $side = & $sideMod { $script:side }
    $side.Tabs['steps'].IsChecked = $true; Sync-WtTestView
    $outline = @($side.Items | ForEach-Object { if ($_.IsHead) { "[$($_.Title)]" } else { "$($_.Number) $($_.Title)" } }) -join ','
    & $sideMod { Invoke-WtPlanSideOn 'Go' 'c3d4' }; Sync-WtTestView
    $go = "$($form.Tab)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)|$($form.Current)|$($side.List.SelectedItem.Id)"
    & $sideMod { Set-WtPlanOutlineCurrent 'c3d4'; [void](Invoke-WtPlanOutlineKey ([System.Windows.Input.Key]::System) ([System.Windows.Input.Key]::Up) ([System.Windows.Input.ModifierKeys]::Alt)) }; Sync-WtTestView
    $go += "|$(Get-WtTestSteps2)"
    & $sideMod { $script:side.Drag = @{ Id = 'c3d4'; Edge = 0; Before = 'a1b2' }; Stop-WtPlanOutlineDrag }; Sync-WtTestView
    Assert-WtView '단계 목차: 구간으로 묶고, 누르면 작업 절차의 그 단계로 가며, Alt+위와 끌기로 순서를 바꾼다' "$outline|$go|$(Get-WtTestSteps2)" (
        '[사전],1 설정 백업,[작업],2 서비스 정지,3 패치 적용|steps|steps/c3d4/title|c3d4|c3d4|사전:a1b2,작업:c3d4,작업:b2c3|작업:c3d4,사전:a1b2,작업:b2c3')

    # ---- 찾아 바꾸기 ----------------------------------------------------------------------------------
    $main = Reset-WtTestPlan { param($p) $p.fields.target = 'DB 서버'; $p.extra.backup = 'DB 전체'; $p.steps[1].lines[0].text = 'DB 정지 {작업일}'; $p.impacts = @([pscustomobject]@{ id = 'aaaaaa'; system = 'DB'; detail = '중단' }) }; $form = Get-WtTestForm
    $find = & $findMod { $script:find }
    [void](Open-WtTestCell 'title'); $keyOk = Send-WtTestPageKey 'F'; $find.Query.Text = 'DB'; & $findMod { Complete-WtPlanFindTyping }; Sync-WtTestView
    $walk = @(foreach ($i in 1..5) { $hit = $find.Hits[$find.At]; "$($form.Tab)$(if ($hit.Key -like 'extra/*') { " $($form.FoldOpen)" }):$($hit.Key)"; & $findMod { Move-WtPlanFind }; Sync-WtTestView }) -join ','
    $form.Tabs['info'].Button.IsChecked = $true; Sync-WtTestView   # 보지 않는 탭의 바탕은 그 탭을 볼 때 그린다
    $painted = "$($find.Count.Text)|$(@($form.Cells['target'].Marks.Children).Count)|$([string]$form.Cells['target'].Marks.Children[0].Background)|$($find.Query.IsKeyboardFocused)"
    Assert-WtView '찾기: 3개 탭, 표, 접힌 확장 항목까지 차례로 가며 펼치고, 찾은 자리를 칠하며, 포커스는 찾기 칸에 있다' "$keyOk|$walk|$painted" 'True|info:target,steps:steps/b2c3/lines,impact:impacts/aaaaaa/system,impact True:extra/backup,info:target|2 / 4|1|#FFFFE27A|True'
    [void](Send-WtTestPageKey 'H'); $find.Replace.Text = '저장소'
    # 막대를 연 채 본문을 고치면 찾은 자리는 옛것이다: 바꾸기 직전에 다시 찾는다
    Set-WtTestCell 'target' 'x DB 서버 DB'
    & $findMod { Invoke-WtPlanReplace -All }; Sync-WtTestView
    $plan = Get-WtTestSaved
    $swap = "$($plan.fields.target)|$($plan.steps[1].lines[0].text)|$($plan.impacts[0].system)|$($plan.extra.backup)|$(Get-WtTestNotice)"
    [void](Send-WtTestPageKey 'Z'); $swap += "|$((Get-WtTestPlan).fields.target)|$((Get-WtTestPlan).extra.backup)"
    Assert-WtView '모두 바꾸기: 고친 뒤의 글로 다시 찾아 모든 탭을 바꾸고, 한 번에 되돌린다' $swap 'x 저장소 서버 저장소|저장소 정지 {작업일}|저장소|저장소 전체|5곳을 바꿨습니다.|x DB 서버 DB|DB 전체'
    $find.Query.Text = '작업일'; & $findMod { Complete-WtPlanFindTyping }; $guard = "$($find.Count.Text)"
    $find.Query.Text = '정지 '; $find.Replace.Text = '{현장}'; & $findMod { Complete-WtPlanFindTyping; Invoke-WtPlanReplace -All }; Sync-WtTestView
    $guard += "|$((Get-WtTestPlan).steps[1].lines[0].text)|$(Get-WtTestNotice)"
    [void](Send-WtTestPageKey 'Escape' 'None'); $form.Tabs['info'].Button.IsChecked = $true; Sync-WtTestView; $guard += "|$(& $findMod { Test-WtPlanFindOpen })|$($form.Cells['target'].Marks.Children.Count)"
    Assert-WtView '자리표 보호: 자리표 안은 찾지 않고 자리표가 되는 바꾸기는 하지 않으며, Esc로 닫으면 칠한 것이 없어진다' $guard '0개|DB 정지 {작업일}|0곳을 바꿨습니다. 자리표가 되거나 깨지는 1곳은 그대로 두었습니다.|False|0'

    # ---- 내보내기 ------------------------------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    $out = Join-Path $tests[-1].Root 'docx 결과'; Set-WtSetting 'workplan.outFolder' $out
    $folder = Get-WtWorkplanFormatFolder -Create
    $addon1 = @'
$ErrorActionPreference = 'Stop'
function Get-WtWorkplanFormat {
    @{ Id = 'brief'; Name = '요약 보고용'; FileSuffix = '요약'; Terms = @{ document = '요약' }
        Validate = { param($Plan, $Helper, $Terms) if (-not $Plan.fields.summary) { [pscustomobject]@{ Level = 'warning'; Check = '빈칸'; Text = '작업 개요가 비었습니다.'; Tab = 'info'; Section = 'basic'; Field = 'summary' } } }
        Render = { param($Plan, $Helper, $Terms) if ($Plan.title -ceq '터짐') { throw '양식 안의 오류' }; , $Helper.BuildDocx([string]$Plan.title) } }
}
Export-ModuleMember -Function Get-WtWorkplanFormat
'@
    [System.IO.File]::WriteAllText((Join-Path $folder 'brief-plan.psm1'), $addon1)
    [System.IO.File]::WriteAllText((Join-Path $folder 'broken-plan.psm1'), "throw '일부러 깨뜨린 양식'")
    function Wait-WtTestDocx { $limit = [datetime]::UtcNow.AddSeconds(15); do { Sync-WtTestView; Update-WtWork; Start-Sleep -Milliseconds 5 } while ((& $mod { $script:making }) -and [datetime]::UtcNow -lt $limit); Sync-WtTestView }
    function Get-WtTestBuilds { @((Get-WtTestSaved).builds | ForEach-Object { "$($_.formatId) $($_.formatName) $($_.n) $([System.IO.Path]::GetFileName($_.path)) $(Test-Path -LiteralPath $_.path)" }) -join ',' }
    $docx = & $mod { $script:ui.Docx }
    $fill = { & $mod { Update-WtPlanDocxMenu $script:ui.Docx.ContextMenu }; $docx.ContextMenu }
    $menu = & $fill
    $bad = Get-WtTestMenuItem $menu 'broken-plan.psm1'
    $menuLook = "$(Get-WtTestMenuText $menu)|$($menu.Items[0].InputGestureText)|$((Get-WtTestMenuItem $menu '요약 보고용').InputGestureText)|$($bad.IsEnabled) $([System.Windows.Controls.ToolTipService]::GetShowOnDisabled($bad)) $($bad.ToolTip)|$($docx.ToolTip)|$($docx.Content.GetType().Name)|$($docx.IsEnabled)"
    Assert-WtView 'docx 메뉴: 내장 양식, 추가 양식, 폴더 열기 순이고, 깨진 양식은 그 줄만 비활성이며 이유가 툴팁이다' $menuLook '상세 작업계획서,-,workplan-formats,요약 보고용,broken-plan.psm1,-,양식 폴더 열기|기본 내장|brief-plan.psm1|False True 일부러 깨뜨린 양식|docx 내보내기|Path|True'
    [void](Open-WtTestCell 'purpose'); (Get-WtTestBox).Text = '친 목적 {작업일8}'
    & $mod { Invoke-WtPlanExport 'detail'; Invoke-WtPlanExport 'detail' }; Wait-WtTestDocx
    $builds = Get-WtTestBuilds
    $zip = [System.IO.Compression.ZipFile]::OpenRead((Get-WtTestSaved).builds[0].path)
    try { $reader = [System.IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open()); $inside = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
    $notice = & $mod { "$($script:ui.NoticeText.Text) $($script:ui.NoticeOpen.Visibility) $($script:ui.NoticeReveal.Visibility) $($script:ui.NoticeUndo.Visibility)" }
    Assert-WtView '상세 작업계획서: 열린 칸을 닫고 저장한 글로 만들고, 두 번 눌러도 하나이며, 이력에 적고 알린다' "$builds|$($inside.Contains('20261204'))|$notice|$([System.IO.Path]::IsPathFullyQualified((Get-WtTestSaved).builds[0].path))" 'detail 상세 작업계획서 1 작업계획서_SRV-01_패치_20261204_v1.docx True|True|상세 작업계획서 v1을 저장했습니다. Visible Visible Collapsed|True'
    # 추가 양식: 안내가 있으면 묻고, 고치기는 그 칸, 이대로 만들기는 만든다
    & $mod { $script:testChoice = 'fix'; Invoke-WtPlanExport 'brief' }; Sync-WtTestView
    $ask = "$(& $mod { $script:testAsks[-1] })|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)"
    & $mod { $script:testChoice = 'make'; Invoke-WtPlanExport 'brief' }; Wait-WtTestDocx
    Assert-WtView '추가 양식: 양식의 안내를 묻고, 고치기는 그 칸으로 가며, 이대로 만들기는 만들어 이력에 적는다' "$ask|$(Get-WtTestBuilds)|$(Get-WtTestNotice)" (
        '확인할 것이 1건 있습니다. 이대로 만들까요?|작업 개요가 비었습니다.|summary|detail 상세 작업계획서 1 작업계획서_SRV-01_패치_20261204_v1.docx True,brief 요약 보고용 1 작업계획서_SRV-01_패치_20261204_요약_v1.docx True|요약 보고용 v1을 저장했습니다.')
    Set-WtTestCell 'title' '터짐'; & $mod { Invoke-WtPlanExport 'brief' }; Wait-WtTestDocx
    $boom = "$(Get-WtTestNotice)|$((Get-WtTestSaved).builds.Count)"; [void](Send-WtTestPageKey 'Z')
    Set-WtTestCell 'summary' '개요'; $boom += "|$((Get-WtTestSaved).builds.Count)|$(Get-WtTestStatus)"
    Assert-WtView '추가 양식의 오류: 알림 줄에 원인만 보이고 화면과 저장은 그대로이며, 실행 취소로 이력이 빠지지 않는다' $boom 'docx를 만들지 못했습니다. 요약 보고용: 양식 안의 오류|2|2|저장됨'
    # 양식을 지워도 이력은 남는다
    Remove-Item -LiteralPath (Join-Path $folder 'brief-plan.psm1')
    $gone = Get-WtTestMenuText (& $fill)
    Invoke-WtTestCheck; $limit = [datetime]::UtcNow.AddSeconds(10); while (-not (& $sideMod { $script:side.BuildFound.Count }) -and [datetime]::UtcNow -lt $limit) { Update-WtWork; Start-Sleep -Milliseconds 5 }; Sync-WtTestView
    $files = & $sideMod { , $script:side.Builds.ToArray() }
    $gone += "|$(@($files | ForEach-Object { "$($_.Texts[0][0].Text) $($_.Texts[1][0].Text) $($_.Row.IsEnabled)" }) -join ',')"
    & $mod { $script:testOpens.Clear() }; Invoke-WtTestClick $files[0].Row
    foreach ($item in $files[0].Row.ContextMenu.Items) { Invoke-WtTestMenu $item }
    $path = (Get-WtTestSaved).builds[1].path
    $gone += "|$((& $mod { $script:testOpens -join ',' }).Replace($path, '<경로>'))|$((& $mod { $script:testClip }) -ceq $path)"
    Assert-WtView '만든 파일: 양식을 지운 뒤에도 최근 것부터 이름과 판으로 보이고, 열기, 폴더에서 보기, 경로 복사가 된다' $gone '상세 작업계획서,-,workplan-formats,broken-plan.psm1,-,양식 폴더 열기|요약 보고용 v1 True,상세 작업계획서 v1 True|열기 <경로>,열기 <경로>,보기 <경로>|True'
    # 막는 것과 묻는 것
    & $mod { $script:testAsks.Clear(); $script:testChoice = 'cancel' }
    & $mod { Invoke-WtPlanAct 'remove' 'a1b2' }; & $mod { Invoke-WtPlanExport 'detail' }; Sync-WtTestView
    $stop = "$(Get-WtTestNotice)|$($form.Edit.Cell.Key)|$($form.Edit.Box.SelectedText)"; Close-WtTestCell; [void](Send-WtTestPageKey 'Z')
    Set-WtTestCell 'schedule/startDate' ''; & $mod { Invoke-WtPlanExport 'detail' }; Sync-WtTestView; $stop += "|$(Get-WtTestNotice)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)"
    $stop += "|$((& $fill).Items[0].IsEnabled) $((& $fill).Items[0].ToolTip)"
    [void](Send-WtTestPageKey 'Z'); Set-WtTestCell 'summary' '점검 2026-12-04 (목)'; & $mod { Invoke-WtPlanExport 'detail' }; $stop += "|$(& $mod { $script:testAsks -join ';' })|$((Get-WtTestSaved).builds.Count)"
    Assert-WtView '내보내기 확인: 끊긴 참조와 시작일 없음은 막고 그 칸으로 가며, 다른 오류는 묻고 취소하면 만들지 않는다' $stop (
        'docx를 만들지 않았습니다. 없는 단계를 가리키는 곳이 1곳 있습니다.|steps/b2c3/lines|{없는 단계:a1b2}|docx를 만들지 않았습니다. 작업 일시를 먼저 입력하세요.|schedule/startDate|False 작업 일시를 먼저 입력하세요.|오류가 1건 있습니다. 이대로 만들까요?|요일 1건|2')
    Set-WtTestCell 'summary' '개요'
    $wall = Join-Path $tests[-1].Root '막힌 폴더'; [System.IO.File]::WriteAllText($wall, '파일'); Set-WtSetting 'workplan.outFolder' $wall
    & $mod { Invoke-WtPlanExport 'detail' }; Wait-WtTestDocx; $fail = "$((Get-WtTestNotice).StartsWith('docx를 만들지 못했습니다. '))"
    & $mod { $script:testFail = $true }; Set-WtTestCell 'env' '못 저장'; & $mod { Invoke-WtPlanExport 'detail' }; $fail += "|$(Get-WtTestNotice)|$([bool](& $mod { $script:making }))"; & $mod { $script:testFail = $false }
    [void](Send-WtTestPageKey 'S'); $fail += "|$((Get-WtTestSaved).fields.env)"
    Assert-WtView '내보내기 실패: 폴더에 쓰지 못하면 이유를 알리고, 계획서를 저장하지 못했으면 만들지 않는다' $fail 'True|계획서를 저장하지 못해 docx를 만들지 않았습니다.|False|못 저장'
    $dialog = & $mod { New-WtPlanDocxDialog '제목' @('첫 줄') }
    Assert-WtView '묻는 창: 고치기(기본), 이대로 만들기, 취소(Esc)' (@($dialog.Buttons.Children | ForEach-Object { "$($_.Content)$([int]$_.IsDefault)$([int]$_.IsCancel)" }) -join ' ') '고치기10 이대로 만들기00 취소01'

    # ---- 복사, 삭제, 되살리기, 설정 ---------------------------------------------------------------------
    $main = Reset-WtTestPlan { param($p) $p.extra.requestNo = 'REQ-1'; $p.fields.status = '완료' }; $form = Get-WtTestForm
    $form.Tabs['impact'].Button.IsChecked = $true; Sync-WtTestView
    [void](Open-WtTestCell 'risk'); (Get-WtTestBox).Text = '복사 전에 친 글'
    & $mod { param($id) Copy-WtPlanItem $id } $main.id; Sync-WtTestView
    $copy = Get-WtTestPlan
    Assert-WtView '복사해서 만들기: 열린 칸의 글까지 복사하고 일정, 번호, 상태, 요청을 비우며, 작업 일시 칸으로 간다' "$($copy.id -cne $main.id)|$($copy.fields.risk)|$($copy.schedule.startDate)|$($copy.fields.number)|$($copy.fields.status)|$($copy.extra.requestNo)|$($copy.copiedFrom.dates -join ',')|$($form.Tab)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)|$(Get-WtTestNotice)" 'True|복사 전에 친 글||[   ]|계획||2026-12-04|info|schedule/startDate|복사했습니다. 작업 일시를 입력하세요.'
    Set-WtTestCell 'title' '사본'
    & $mod { Remove-WtPlanItem $script:planId }; Sync-WtTestView
    $del = "$((Get-WtTestPlan).id -ceq $main.id)|$(Get-WtTestNotice)|$(Send-WtTestPageKey 'Z')|$((Get-WtTestPlan).title)"
    & $mod { Remove-WtPlanItem $script:planId; Hide-WtPlanNotice; Update-WtPlanAddMenu $script:listUi.Add.ContextMenu }
    $trash = @((& $mod { $script:listUi.Add.ContextMenu }).Items)[-1]
    $del += "|$($trash.Header) $($trash.Items[0].Header)"; Invoke-WtTestMenu $trash.Items[0]; $del += "|$((Get-WtTestPlan).title)|$((Get-WtTestSaved $copy.id).deleted)"
    Assert-WtView '삭제: 묻지 않고 지우고 Ctrl+Z로 되살리며, 나중에는 지운 계획서 메뉴에서 되살린다' $del 'True|「사본」 계획서를 삭제했습니다.|True|사본|지운 계획서 사본|사본|'
    & $mod { New-WtPlanItem }; Sync-WtTestView; $fresh = Get-WtTestPlan
    Assert-WtView '새 계획서: 작성자와 내부 담당은 최근 계획서의 것이고, 대외 영향과 특이 사항은 빈칸(예시 글자 없음)이다' "$($fresh.fields.author)|$($fresh.people[0].name)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag.Key)|$($fresh.fields.externalImpact)$($fresh.fields.notes)|$([System.Windows.Automation.AutomationProperties]::GetHelpText((Get-WtTestCell 'externalImpact').Box))" '홍길동|김철수|title||없음'
    & $mod { Update-WtPlanMoreMenu $script:ui.More.ContextMenu }
    Assert-WtView '더 보기 메뉴' (Get-WtTestMenuText (& $mod { $script:ui.More.ContextMenu })) '실행 취소,다시 실행,찾아 바꾸기,-,복사해서 만들기,-,홈에 고정,-,삭제'
    $rows = @(& $mod { New-WtPlanSettingRows })
    $set = "$(@($rows | ForEach-Object Label) -join ',')|$($rows[1].Control.Text)"
    $rows[1].Control.Text = '→ ★ ★'; & $mod { param($b) Save-WtPlanBadChars $b } $rows[1].Control; $set += "|$(Get-WtSetting 'workplan.badChars')"
    Set-WtTestCell 'env' '화살표 → 별 ★'; Invoke-WtTestCheck; $set += "|$(@(& $mod { $script:issues } | Where-Object Check -CEQ '쓰지 않는 기호').Count)"
    Assert-WtView '설정: 저장 폴더와 쓰지 않을 기호이고, 바꾼 기호로 다시 확인한다' $set "저장 폴더,쓰지 않을 기호|$([char]0xB7) → … – —|→★|2"

    # ---- 저장: 떠나기, 실패, 바깥에서 바뀐 파일 -----------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    [void](Open-WtTestCell 'summary'); Add-WtTestTyping '쉬었다'
    & $mod { Save-WtPlanDraft }; $rest = "$((Get-WtTestSaved).fields.summary)|$($null -ne $form.Edit)|$((Get-WtTestBox).CaretIndex)|$(Get-WtTestStatus)"
    $form.Tabs['impact'].Button.IsChecked = $true; Sync-WtTestView; $rest += "|$($null -eq $form.Edit)"
    [void](Open-WtTestCell 'risk'); (Get-WtTestBox).Text = '끝내기 직전'; $rest += "|$(& $addon.SavePending)|$((Get-WtTestSaved).fields.risk)"
    Assert-WtView '저장: 1초 쉬면 칸을 연 채 저장하고, 탭을 바꾸거나 끝낼 때 열린 칸을 닫아 저장한다' $rest '쉬었다|True|3|저장됨|True|True|끝내기 직전'
    & $mod { $script:testFail = $true }; Set-WtTestCell 'env' '저장 못 한 글'
    $failed = "$(Get-WtTestStatus)|$((& $addon.SavePending).Title)"; & $mod { New-WtPlanItem } 2>$null; & $mod { $script:testErrors.Clear() }
    $failed += "|$((Get-WtTestPlan).fields.env)"; & $mod { $script:testFail = $false }; [void](Send-WtTestPageKey 'S'); $failed += "|$((Get-WtTestSaved).fields.env)|$(Get-WtTestStatus)"
    Assert-WtView '저장 실패: 글은 남고 끝낼 때 제목을 알리며, Ctrl+S로 다시 저장한다' $failed '저장하지 못했습니다|작업계획서 「SRV-01 패치」|저장 못 한 글|저장 못 한 글|저장됨'
    Edit-WtTestFile { param($item) $item.fields.notes = '바깥 글'; $item.steps[2].title = '바깥 이름'; $item.people[0].name = '바깥 담당' }
    Set-WtTestCell 'summary' '내 글'
    $s = Get-WtTestSaved
    Assert-WtView '바깥에서 바뀐 파일: 다른 칸이면 합쳐 저장하고 화면에도 보인다' "$($s.fields.notes)|$($s.steps[2].title)|$($s.people[0].name)|$($s.fields.summary)|$(Get-WtTestText 'notes')|$(Get-WtTestText 'steps/c3d4/title')|$(Get-WtTestNotice)" '바깥 글|바깥 이름|바깥 담당|내 글|바깥 글|바깥 이름|'
    [void](Open-WtTestCell 'summary'); (Get-WtTestBox).Text = '내가 친 글'
    Edit-WtTestFile { param($item) $item.fields.summary = '바깥이 친 글' }
    & $mod { Update-WtPlanView }; $same = "$((Get-WtTestBox).Text)|$(Get-WtTestNotice)"; Close-WtTestCell; $same += "|$((Get-WtTestSaved).fields.summary)"; [void](Send-WtTestPageKey 'Z'); $same += "|$((Get-WtTestSaved).fields.summary)"
    Assert-WtView '바깥에서 바뀐 파일: 같은 칸이면 내 글을 지키고 알리며, 실행 취소하면 바깥 글이다' $same '내가 친 글|다른 곳에서도 고친 칸이라 여기 글로 저장했습니다: 작업 개요|내가 친 글|바깥이 친 글'
    # 열린 상세 내용: 앞에 단계가 들어오면 {n단계}를 새 번호로 다시 쓴다
    [void](Open-WtTestCell 'steps/b2c3/lines'); Add-WtTestTyping '글'; $box = Get-WtTestBox
    Edit-WtTestFile { param($item) $item.steps = @((New-WtTestStep 'z9z9' '사전' '앞 단계')) + @($item.steps) }
    & $mod { Update-WtPlanView }; Sync-WtTestView
    $renumber = "$($box.Text.Split("`n")[1])|$($box.IsKeyboardFocused)"; Close-WtTestCell; $renumber += "|$((Get-WtTestSaved).steps[2].lines[1].text)"
    Assert-WtView '합치기: 열린 글의 {n단계}를 새 번호로 다시 쓰고 같은 단계로 저장한다' $renumber '비정상 시 {2단계} 복구 [   ]글|True|비정상 시 {단계:a1b2} 복구 [   ]글'
    # 열린 행과 단계를 바깥에서 지움
    $rowKey = "people/$((Get-WtTestPlan).people[1].id)/name"
    [void](Open-WtTestCell $rowKey); Add-WtTestTyping '!'
    Edit-WtTestFile { param($item) $item.people = @($item.people[0]) }
    & $mod { Update-WtPlanView }; Close-WtTestCell; $lost = "$((Get-WtTestSaved).people.Count)|$((Get-WtTestSaved).people[1].name)"
    [void](Open-WtTestCell 'steps/c3d4/lines')
    Edit-WtTestFile { param($item) $item.steps = @($item.steps | Where-Object id -CNE 'c3d4') }
    & $mod { Update-WtPlanView }; Sync-WtTestView; $lost += "|$($null -eq $form.Edit)|$($form.Rows.ContainsKey('c3d4'))|$((Get-WtTestSaved).steps.Count)"
    Assert-WtView '합치기: 친 글이 있는 행은 바깥에서 지워도 남기고, 열어만 둔 단계면 닫는다' $lost '2|협력사 A!|True|False|3'
    Edit-WtTestFile { param($item, $doc) $doc.items = @() }
    Set-WtTestCell 'summary' '없앤 뒤에 친 글'
    Assert-WtView '바깥에서 없앤 계획서: 친 글이 있으면 다시 저장한다' "$((Get-WtTestFile).Count)|$((Get-WtTestFile)[0].fields.summary)|$(Get-WtTestNotice)" '1|없앤 뒤에 친 글|다른 곳에서 없앤 계획서라 새로 저장했습니다.'

    # ---- 한글 조합 -----------------------------------------------------------------------------------
    $main = Reset-WtTestPlan; $form = Get-WtTestForm
    function Send-WtTestCompose([string]$Name, [string]$Text = '') {
        $b = [System.Windows.Input.Keyboard]::FocusedElement
        $c = [System.Windows.Input.TextComposition]::new([System.Windows.Input.InputManager]::Current, $b, $Text)
        if ($Name -cne 'PreviewTextInput') { [void][System.Windows.Input.TextComposition].GetProperty('CompositionText').GetSetMethod($true).Invoke($c, @($Text)) }
        $e = [System.Windows.Input.TextCompositionEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $c)
        $e.RoutedEvent = [System.Windows.Input.TextCompositionManager]::"${Name}Event"
        $b.RaiseEvent($e)
    }
    $ime = { param($key) $fake = [pscustomobject]@{ Handled = $false; Key = [System.Windows.Input.Key]::ImeProcessed; ImeProcessedKey = [System.Windows.Input.Key]$key; OriginalSource = (Get-WtTestBox) }; & $formMod { param($e) Invoke-WtPlanKeyDown $e } $fake }
    [void](Open-WtTestCell 'title'); (Get-WtTestBox).Text = '조합 중'
    Send-WtTestCompose 'PreviewTextInputStart' '가'; Send-WtTestCompose 'PreviewTextInputUpdate' '가'; $on = $form.Edit.Composing
    & $ime 'Return'; $kept = $null -ne $form.Edit
    (Get-WtTestBox).Text = '조합 끝난 제목'; Send-WtTestCompose 'PreviewTextInput' '가'; Sync-WtTestView
    $ime1 = "$on|$kept|$($null -eq $form.Edit)|$((Get-WtTestSaved).title)"
    [void](Open-WtTestCell 'purpose'); Add-WtTestTyping '가'; & $ime 'Return'; Sync-WtTestView; $ime1 += "|$($null -ne $form.Edit)"
    & $ime 'Tab'; Sync-WtTestView; $ime1 += "|$((Get-WtTestSaved).fields.purpose)|$([System.Windows.Input.Keyboard]::FocusedElement.Tag -is [hashtable])"
    Assert-WtView '한글 조합 중 키: 한 줄 칸의 Enter와 Tab은 확정된 뒤에 하고, 여러 줄 칸의 Enter는 건드리지 않는다' $ime1 'True|True|True|조합 끝난 제목|True|가|True'
    [void](Open-WtTestCell 'risk'); $old = Get-WtTestBox; $old.Text = '서비'; Close-WtTestCell; $old.Text = '서비스'; $lateText = (Get-WtTestSaved).fields.risk
    [void](Open-WtTestCell 'risk'); $old = Get-WtTestBox; $old.Text = '버림'; Close-WtTestCell -Cancel; $old.Text = '버림글'; $lateText += "|$((Get-WtTestSaved).fields.risk)"
    [void](Open-WtTestCell 'env'); [void](Open-WtTestCell 'target'); $form.Cells['env'].Box.Text = '늦게 온 글'; Sync-WtTestView; $lateText += "|$((Get-WtTestSaved).fields.env)"
    Assert-WtView '늦은 글: 칸을 떠난 뒤 확정된 글도 저장하고, Esc로 버린 칸에는 넣지 않는다' $lateText '서비스|서비스|늦게 온 글'
    & $formMod { $script:testTabbed = $true }
    [void]$form.Cells['purpose'].View.Focus(); Sync-WtTestView; $tab = "$($form.Edit.Cell.Key)"; Close-WtTestCell; Sync-WtTestView; $tab += "|$($null -eq $form.Edit)"
    & $formMod { $script:testTabbed = $false }; $spares = $form.Spares.Count
    Assert-WtView 'Tab: 여러 줄 칸에 들어오면 바로 열리고, 다음에 열 글 상자를 미리 둔다(첫 한글이 빠지지 않게)' "$tab|$spares" 'purpose|True|2'

    # ---- 큰 계획서, 좁은 창, 글자 크기 ------------------------------------------------------------------
    $big = @(for ($i = 0; $i -lt 60; $i++) { New-WtTestStep ('s{0:000}' -f $i) $(if ($i -lt 20) { '사전' } elseif ($i -lt 45) { '작업' } else { '사후' }) "단계 $i" @(1..8 | ForEach-Object { "rpm -q package-$i-$_" }) })
    $main = Reset-WtTestPlan { param($p) $p.steps = $big }; $form = Get-WtTestForm
    & $formMod { Show-WtPlanTab 'steps' }; $firstRows = $form.Steps.Children.Count
    [void](& $formMod { Show-WtPlanTarget 'steps/s050/lines' -At @{ Line = 7; Offset = 4; Select = 2 } }); Sync-WtTestView
    $bigLook = "$firstRows|$($form.Steps.Children.Count)|$($form.Edit.Box.SelectedText)"
    $scroll = $form.Tabs['steps'].Scroll; $caret = $form.Edit.Box.TranslatePoint($form.Edit.Box.GetRectFromCharacterIndex($form.Edit.Box.CaretIndex).TopLeft, $scroll).Y
    $draws = $form.Draws; Add-WtTestTyping 'xyz'; & $mod { Save-WtPlanDraft }; $typed = $form.Draws - $draws; Close-WtTestCell; $closed = $form.Draws - $draws
    & $mod { Invoke-WtPlanAct 'insert' @{ After = 's010' } }; Sync-WtTestView; $added = $form.Draws - $draws - $closed
    Assert-WtView '큰 계획서: 첫 화면만 바로 그리고, 먼 단계로 가면 그 줄이 보이며, 치는 동안은 아무 칸도 다시 그리지 않는다' "$bigLook|$($caret -ge 0 -and $caret -lt $scroll.ViewportHeight)|$typed|$closed|$($added -le 6)|$((Get-WtTestSaved).steps.Count)" '8|60|-q|True|0|1|True|61'
    $kept = @(foreach ($scale in 's', 'm', 'xl') {
            foreach ($width in 1224, 968) {
                & $shellMod { param($w) $script:window = [pscustomobject]@{ ActualWidth = $w + 56; Width = $w + 56 } } $width
                Set-WtSetting 'ui.fontScale' $scale; $null = Open-WtTestView $width 576; $form = Get-WtTestForm; Sync-WtTestView 2
                foreach ($id in 'info', 'steps', 'impact') {
                    $form.Tabs[$id].Button.IsChecked = $true; & $formMod { Set-WtPlanFold $true }; Sync-WtTestView
                    $area = $form.Tabs[$id].Scroll
                    foreach ($cell in $form.Cells.Values) {
                        if (-not $cell.Root.IsVisible -or (& $formMod { param($k) Get-WtPlanPlaceOf $k } $cell.Key).Tab -cne $id) { continue }
                        $x = $cell.Root.TranslatePoint([System.Windows.Point]::new($cell.Root.ActualWidth, 0), $area).X
                        if ($x -gt $area.ViewportWidth + 0.5 -or $cell.Root.ActualWidth -lt 48 -and $cell.Kind -ne 'phase') { "$scale $width $($cell.Key) $x" }
                    }
                }
                if ((& $sideMod { $script:side.Root }).ActualWidth -notin 288, 28) { "$scale $width 오른쪽 카드" }
            }
        }) -join '; '
    & $shellMod { $script:window = $null }; Set-WtSetting 'ui.fontScale' 'm'
    Assert-WtView '창 크기와 글자 크기: 어느 탭에서도 칸이 옆으로 넘치거나 눌리지 않는다' $kept ''

    # ---- 코드 규칙 -----------------------------------------------------------------------------------
    $rules = @(foreach ($name in 'Workplan', 'WorkplanForm', 'WorkplanSide', 'WorkplanFind') {
            $text = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot "$name.psm1"))
            if ($text -match '#[0-9A-Fa-f]{6}|Consolas|Malgun|Segoe') { "$name 색이나 글꼴" }
            if ($text.Contains([string][char]0xB7)) { "$name 가운뎃점" }
        }) -join ', '
    Assert-WtView '모듈에 색 값, 글꼴 이름, 가운뎃점이 없다' $rules ''
} finally {
    foreach ($k in $hosts) { if ($k.Source) { $k.Source.RootVisual = $null; $k.Source.Dispose() } }
    if ($uiMod) { & $uiMod { if ($script:realMods) { Set-Item function:script:Get-WtKeyModifiers $script:realMods } } }
    & $shellMod { $script:window = $null }
    foreach ($test in $tests) { Remove-WtTestData $test }
}
