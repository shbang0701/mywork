# 작업계획서의 입력 화면: 상단 나눔 단추 3탭(기본 정보, 작업 절차, 영향 및 원복).
# 저장, 실행 취소, 확인, 목록은 Workplan.psm1이 한다. 여기는 화면 하나만 맡고 계획서를 고치지 않는다(바뀐 값을 On으로 알린다).
#
# 쓰는 법 (Workplan.psm1)
#   $root = New-WtPlanForm -On @{ ... }            화면 요소(3탭 줄 + 본문)
#   Set-WtPlanForm $plan [-ReadOnly] [-Raw $글]    다른 계획서를 보인다. Raw는 읽지 못한 날짜와 시각의 원문(칸 이름 → 글)이고 여기서 고친다
#   Update-WtPlanForm $plan [-Only $keys]          같은 계획서가 바뀌었다. 달라진 칸만 다시 그린다
#   Set-WtPlanFormIssues $issues                   오류 바탕, 틀린 칸의 선, 탭의 오류 점
#   Show-WtPlanTarget $key [-At …] [-Look]         그 칸으로 간다: 탭 전환 → 접힌 확장 항목 펼침 → 스크롤 → 칸을 열고 그 글을 고름(-Look이면 보이기만).
#                                                  확인 줄, 단계 목차, 찾기, 실행 취소가 모두 이것을 쓴다
#   Open-WtPlanCell, Close-WtPlanCell              칸 하나를 열고 닫는다
#   Get-WtPlanDraft                                열린 칸에서 앞서 넣은 뒤로 바뀐 것 @{ Key; Value; Last }. 칸, 커서, 조합을 건드리지 않는다.
#                                                  날짜와 시각은 닫을 때 넣는다(치다 만 값이 저장되지 않게). 창이 뒤로 갔을 때만 Use-WtPlanDateBehind가 다 친 것을 준다
#   Sync-WtPlanSession $old $new                   바깥에서 바뀐 것을 합쳤다: Esc와 실행 취소가 되돌릴 값을 바깥 값으로
#
# On (모두 선택): Commit { param($Key, $Value, $Opened, $Last) } 칸을 닫았고 값이 바뀌었다, Cancel { param($Key, $Opened, $Value, $Last, $Base) } Esc
#   Draft { param($Key, $Text) } 열린 칸의 글이 바뀌었다, Closed { } 칸을 닫았다, Save { param($ByUser) } 저장, Raw { } 못 읽은 원문이 바뀌었다
#   Act { param($What, $Arg) } 단계와 표 다루기, Step { param($Id) } 지금 단계가 바뀌었다
#
# 칸의 이름(키)은 WorkplanData와 같다: title, 기본 칸 이름, schedule/칸, extra/칸, 표/행 id/칸, steps/단계 id/칸.
#
# 칸
#   - 한 줄 칸(one, date, time)은 늘 있는 글 상자다. 치기 시작하면 세션(form.Edit)이 생기고, 떠나거나 Enter면 닫혀 값을 넣는다.
#   - 여러 줄 칸(many)과 단계 상세(lines)는 볼 때 자리표가 값으로, 명령 줄이 코드 글꼴로 보이고 누르면 그 자리에서 글 상자로 바뀐다.
#   - 자리표는 고치는 동안 {작업일8}, {1단계}, {현장} 글자로 보이고, 글 뒤에 옅은 바탕을 그린다. {1단계}는 단계 id로 저장한다.
#   - 한글 조합 중에는 글과 커서를 건드리지 않는다. 조합 중에 온 키의 일은 확정된 뒤(Background)에 한다.
#   - 단계 상세의 명령 표시는 줄마다 들고(Objects) 글을 고치는 대로 따라 옮긴다.
# 처리기는 칸마다 달지 않고 화면 맨 위 한 곳에서 받는다(60단계면 글 상자가 180개다).

$ErrorActionPreference = 'Stop'

$script:form = $null
$script:firstRows = 8          # 첫 화면에 바로 그리는 단계 수. 나머지는 한가할 때 나눠 그린다
$script:imePending = $null     # 조합 중에 온 키의 뒤처리 @{ Session; Kind }
$script:styles = $null         # 공통 스타일 사전. 칸 안의 글 조각은 많아서 이름(자원)으로 찾지 않고 바로 건다
$script:commands = [Collections.Generic.Dictionary[string, bool]]::new([StringComparer]::Ordinal)   # 줄의 글 → 명령인지 (자동 판정)
$script:phases = @('사전', '작업', '사후')
$script:roles = @('내부 담당', '협력업체', 'DB', '네트워크')   # 골라 넣는 보기이고 다른 말도 칠 수 있다
$script:onlyBlank = [regex]::new('\A\[ +\]\z')
$script:stepRef = [regex]::new('\{단계:([a-z0-9]{4,12})\}')
$script:draftRef = [regex]::new('\{(?:[0-9]+단계|없는 단계:[a-z0-9]{4,12})\}')
$script:suggestQuery = [regex]::new('(?<![\p{L}\p{Nd}])@([^@{}\r\n]{0,30})\z')   # 바로 앞이 글자나 숫자면 메일 주소와 명령의 @(user@host)다
$script:modifierKeys = @('LeftShift', 'RightShift', 'LeftCtrl', 'RightCtrl', 'LeftAlt', 'RightAlt', 'LWin', 'RWin', 'CapsLock', 'HangulMode', 'HanjaMode', 'ImeConvert', 'ImeNonConvert', 'ImeModeChange')

# 칸. Kind: one, many, date, time, choice. Plain: 자리표를 쓰지 않는 칸. Hint: 비었을 때의 예시 글자. Keep: 고른 것을 다시 눌러도 비우지 않는다
$script:specs = [ordered]@{
    'title' = @{ Label = '작업 제목'; Kind = 'one'; Plain = $true }
    'schedule/startDate' = @{ Label = '시작 날짜'; Kind = 'date'; Plain = $true; Hint = '시작 날짜' }
    'schedule/startTime' = @{ Label = '시작 시각'; Kind = 'time'; Plain = $true; Hint = '시각' }
    'schedule/endDate' = @{ Label = '종료 날짜'; Kind = 'date'; Plain = $true; Hint = '종료 날짜' }
    'schedule/endTime' = @{ Label = '종료 시각'; Kind = 'time'; Plain = $true; Hint = '시각' }
    'schedule/preDate' = @{ Label = '사전 작업일'; Kind = 'date'; Plain = $true }
    'target' = @{ Label = '대상 시스템'; Kind = 'one'; Hint = '예: SRV-01 (10.0.0.10)' }
    'summary' = @{ Label = '작업 개요'; Kind = 'one' }
    'purpose' = @{ Label = '작업 목적'; Kind = 'many' }
    'kind' = @{ Label = '작업 구분'; Kind = 'choice'; Options = @('정기', '긴급', '기타') }
    'kindText' = @{ Label = '기타 내용'; Kind = 'one'; Hint = '기타 내용' }
    'status' = @{ Label = '진행 상태'; Kind = 'choice'; Options = @('계획', '완료'); Keep = $true }
    'env' = @{ Label = '작업 환경'; Kind = 'one' }
    'number' = @{ Label = '문서 번호'; Kind = 'one' }
    'version' = @{ Label = '문서 버전'; Kind = 'one' }
    'author' = @{ Label = '작성자'; Kind = 'one' }
    'reviewer' = @{ Label = '확인자'; Kind = 'one' }
    'dept' = @{ Label = '요청 부서'; Kind = 'one' }
    'prepare' = @{ Label = '사전 준비'; Kind = 'many' }
    'risk' = @{ Label = '위험 및 복구 방안'; Kind = 'many' }
    'externalImpact' = @{ Label = '대외 영향'; Kind = 'one'; Hint = '없음' }
    'notes' = @{ Label = '특이 사항'; Kind = 'one'; Hint = '없음' }
    'criteria' = @{ Label = '중단 판단 기준'; Kind = 'many' }
    'deadline' = @{ Label = '결정 시한'; Kind = 'one' }
    'notify' = @{ Label = '협조 및 통보'; Kind = 'many' }
    'extra/downtime' = @{ Label = '서비스 중단'; Kind = 'choice'; Options = @('무중단', '부분 중단', '전체 중단') }
    'extra/downtimeText' = @{ Label = '예상 중단 시간'; Kind = 'one'; Hint = '예상 중단 시간' }
    'extra/location' = @{ Label = '작업 위치'; Kind = 'choice'; Options = @('원격', '현장', '병행') }
    'extra/locationText' = @{ Label = '상세 위치, 접속 방법'; Kind = 'one'; Hint = '상세 위치, 접속 방법' }
    'extra/backup' = @{ Label = '백업 대상'; Kind = 'one' }
    'extra/requestNo' = @{ Label = '관련 요청'; Kind = 'one' }
    'extra/contacts' = @{ Label = '긴급 연락처'; Kind = 'one' }
}
$script:tables = [ordered]@{
    people = @{ Tab = 'info'; Label = '참여 인원'; Fields = @('role', 'name'); Heads = @('구분', '소속 및 이름'); Add = '인원 추가' }
    impacts = @{ Tab = 'impact'; Label = '변경 영향범위'; Fields = @('system', 'detail'); Heads = @('영향 받는 시스템', '영향 내용'); Add = '행 추가' }
    tests = @{ Tab = 'impact'; Label = '테스트 시나리오'; Fields = @('item', 'expected'); Heads = @('테스트 항목', '예상 결과'); Add = '행 추가' }
    custom = @{ Tab = 'impact'; Label = '사용자 항목'; Fields = @('key', 'value'); Heads = @('항목 이름', '값'); Add = '항목 추가' }
}
$script:stepSpecs = @{
    title = @{ Label = '제목'; Kind = 'one'; Hint = '단계 제목' }
    time = @{ Label = '예정 구간과 소요'; Kind = 'one'; Hint = '17:00, 30분' }
    who = @{ Label = '담당'; Kind = 'one'; Plain = $true; Hint = '담당' }
    lines = @{ Label = '상세 내용과 명령어'; Kind = 'lines'; Hint = '내용, 명령어' }
}
$script:tabNames = [ordered]@{ info = '기본 정보'; steps = '작업 절차'; impact = '영향 및 원복' }
$script:infoFields = @('title', 'target', 'summary', 'purpose', 'kind', 'kindText', 'status', 'env', 'number', 'version', 'author', 'reviewer', 'dept', 'prepare')

# 칸 이름의 마지막 조각이나 표 이름 → 화면 이름
function Get-WtPlanFieldLabel([string]$Field) {
    foreach ($key in $Field, "schedule/$Field", "extra/$Field") { if ($script:specs.Contains($key)) { return $script:specs[$key].Label } }
    if ($script:tables.Contains($Field)) { return $script:tables[$Field].Label }
    if ($Field -ceq 'steps') { return '단계 순서' }
    foreach ($table in $script:tables.Values) { $at = [array]::IndexOf($table.Fields, $Field); if ($at -ge 0) { return $table.Heads[$at] } }
}
function Get-WtPlanForm { $script:form }

# 오늘. 검사가 바꿔 끼운다
function Get-WtPlanFormToday { [datetime]::Today }

# Popup은 따로 뜨는 창이라 한 곳에서만 연다(검사는 창을 띄우지 않게 이 함수를 바꿔 끼운다)
function Set-WtPlanPopup($Popup, [bool]$Open) { if ($Popup.IsOpen -ne $Open) { $Popup.IsOpen = $Open } }

function Invoke-WtPlanOn([string]$Name, [object[]]$Arguments = @()) {
    $handler = $script:form.On[$Name]
    if ($handler) { & $handler @Arguments }
}

# 그 칸이 있는 탭과, 접힌 확장 항목 안인지
function Get-WtPlanPlaceOf([string]$Key) {
    $root = $Key.Split('/')[0]
    $tab = if ($root -ceq 'steps') { 'steps' } elseif ($root -cin 'schedule', 'people' -or $root -cin $script:infoFields) { 'info' } else { 'impact' }
    @{ Tab = $tab; Extra = $root -cin 'extra', 'custom' }
}

# ---- 저장한 값
function Get-WtPlanRowsOf($Plan, [string]$Table) { if ($Table -ceq 'custom') { , $Plan.extra.custom } else { , $Plan.$Table } }
# 계획서에 저장된 칸의 값: 글, lines는 줄 목록. 없는 행이나 단계면 $null
function Get-WtPlanValueAt($Plan, [string]$Key) {
    $part = $Key.Split('/')
    if ($part.Length -eq 1) { if ($Key -ceq 'title') { return [string]$Plan.title }; return [string]$Plan.fields.$Key }
    if ($part.Length -eq 2) { if ($part[0] -ceq 'schedule') { return [string]$Plan.schedule.($part[1]) }; return [string]$Plan.extra.($part[1]) }
    foreach ($row in (Get-WtPlanRowsOf $Plan $part[0])) {
        if ($row.id -cne $part[1]) { continue }
        if ($part[2] -ceq 'lines') { return , @($row.lines) }
        return [string]$row.($part[2])
    }
}
function Get-WtPlanValueKey($Value) { if ($null -eq $Value -or $Value -is [string]) { return [string]$Value }; ConvertTo-Json -InputObject @($Value) -Depth 8 -Compress }
# $From에서 $To로 바뀌었으면 @{ Value }, 같으면 $null
function Get-WtPlanChange($From, $To) { if ((Get-WtPlanValueKey $From) -cne (Get-WtPlanValueKey $To)) { @{ Value = $To } } }

# 명령 줄인지. 같은 글은 앞서 본 것을 쓴다
function Test-WtPlanCommandLine($Line, [string]$Text) {
    if ($null -ne $Line -and $Line.command -is [bool]) { return $Line.command }
    $known = $false
    if ($script:commands.TryGetValue($Text, [ref]$known)) { return $known }
    if ($script:commands.Count -gt 5000) { $script:commands.Clear() }
    $known = [bool](Test-WtWorkplanCommand $Text)
    $script:commands[$Text] = $known
    $known
}
# 명령 표시: 자동과 같아지면 칸을 지운다(저장 형식의 규칙). 줄 객체를 고친다
function Set-WtPlanLineCommand($Line, [bool]$Command) {
    if ((Test-WtWorkplanCommand ([string]$Line.text)) -eq $Command) { $Line.PSObject.Properties.Remove('command') } else { Set-WtField $Line 'command' $Command }
}

# ---- 만들기
function New-WtPlanForm([hashtable]$On) {
    $script:styles = Get-WtStyleDictionary Document
    $root = [Windows.Controls.Grid]::new(); $root.Background = [Windows.Media.Brushes]::Transparent   # 칸 사이 빈 자리를 눌러도 여기까지 온다(열린 칸을 닫는다)
    foreach ($height in 'Auto', '1*') { $line = [Windows.Controls.RowDefinition]::new(); $line.Height = $height; $root.RowDefinitions.Add($line) }
    $strip = [Windows.Controls.Border]::new(); Set-WtStyle $strip 'Plan.Tabs'
    $bar = [Windows.Controls.DockPanel]::new(); $bar.LastChildFill = $false; $strip.Child = $bar
    $box = [Windows.Controls.Border]::new(); Set-WtStyle $box 'Seg.Box'
    $row = New-WtStack Horizontal; $box.Child = $row
    [Windows.Automation.AutomationProperties]::SetName($box, '작업계획서 구역')
    $addStep = New-WtButton '단계 추가' -Icon 0xE710; Set-WtStyle $addStep 'Plan.AddStep'; $addStep.VerticalAlignment = 'Center'; $addStep.Visibility = 'Collapsed'
    $addStep.ToolTip = '고른 단계 아래에 단계 추가'
    $addStep.Add_Click({ Add-WtPlanStepHere })
    [Windows.Controls.DockPanel]::SetDock($addStep, 'Right')
    foreach ($x in $addStep, $box) { [void]$bar.Children.Add($x) }
    $spareHost = [Windows.Controls.Canvas]::new(); Set-WtStyle $spareHost 'Plan.Spare'
    $sheet = [Windows.Controls.Grid]::new(); [Windows.Controls.Grid]::SetRow($sheet, 1)
    foreach ($x in $spareHost, $strip, $sheet) { [void]$root.Children.Add($x) }

    $ordinal = [StringComparer]::Ordinal
    $script:form = @{
        Root = $root; Strip = $strip; Sheet = $sheet; AddStep = $addStep; On = $(if ($On) { $On } else { @{} }); Plan = $null; Numbers = $null; Ids = @(); ReadOnly = $false; Raw = @{}
        Tab = 'info'; Tabs = @{}; Cells = [Collections.Generic.Dictionary[string, object]]::new($ordinal); Tables = @{}; Rows = [Collections.Generic.Dictionary[string, object]]::new($ordinal)
        Steps = $null; NoSteps = $null; Built = 0; Building = $false; ShownNumbers = $null; ShownDates = ''; Current = ''
        Fold = $null; FoldBody = $null; FoldOpen = $false; Edit = $null; Quiet = $false; Filling = $false; Draws = 0; Room = 8
        Bad = @{}; Wrong = @{}; Found = @{}; Errors = @{}; MarkWait = [Collections.Generic.HashSet[string]]::new($ordinal); MarksAsked = $false
        Suggest = $null; Picker = $null; BoxMenu = $null; StepMenu = $null; SpareHost = $spareHost; Spares = @{}; SpareAsked = $false; At = $null; Left = $null
    }
    foreach ($id in $script:tabNames.Keys) {
        $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.Focusable = $false; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
        $scroll.Visibility = if ($id -ceq 'info') { 'Visible' } else { 'Collapsed' }
        $panel = [Windows.Controls.StackPanel]::new(); Set-WtStyle $panel 'Plan.Sheet'
        $scroll.Content = $panel
        [void]$sheet.Children.Add($scroll)
        $button = New-WtPlanTabButton $id
        $script:form.Tabs[$id] = @{ Id = $id; Scroll = $scroll; Panel = $panel; Ready = $false; Button = $button.Root; Count = $button.Count; Dot = $button.Dot }
        [void]$row.Children.Add($button.Root)
        $scroll.Add_PreviewMouseWheel({ param($s, $e) Invoke-WtPlanWheel $s $e })
        $scroll.Add_ScrollChanged({ param($s, $e) if ($e.VerticalChange -and [object]::ReferenceEquals($e.OriginalSource, $s)) { Move-WtPlanSuggest } })
    }
    $script:form.Tabs['info'].Button.IsChecked = $true
    Set-WtPlanColumns $root
    if (-not $script:scaleHandler) {
        $script:scaleHandler = $true
        Register-WtSettingHandler { param($key, $value) if ($key -eq 'ui.fontScale' -and $script:form) { Set-WtPlanColumns $script:form.Root } }
    }
    Add-WtPlanHandlers $root
    Initialize-WtPlanMenus
    Initialize-WtPlanTab 'info'
    $root
}

# 탭 단추: 이름 + 개수 + 오류 점. 굵은 글자 폭을 늘 잡아 두어 옆 칸이 밀리지 않는다
function New-WtPlanTabButton([string]$Id) {
    $tab = [Windows.Controls.RadioButton]::new(); Set-WtStyle $tab 'Plan.Tab'
    $tab.GroupName = 'PlanTabs'; $tab.Tag = $Id
    $content = [Windows.Controls.Grid]::new()
    $line = New-WtStack Horizontal
    $name = [Windows.Controls.Grid]::new()
    foreach ($bold in $false, $true) {
        $label = [Windows.Controls.TextBlock]::new(); $label.Text = $script:tabNames[$Id]; $label.HorizontalAlignment = 'Center'
        if ($bold) { Set-WtResource $label FontWeight 'F.BodyStrong.Weight'; $label.Visibility = 'Hidden' }
        [void]$name.Children.Add($label)
    }
    $count = New-WtText '' 'Plan.SideTabCount'; if ($Id -cne 'steps') { $count.Visibility = 'Collapsed' }
    foreach ($x in $name, $count) { [void]$line.Children.Add($x) }
    $dot = [Windows.Shapes.Ellipse]::new(); Set-WtStyle $dot 'Plan.TabDot'
    foreach ($x in $line, $dot) { [void]$content.Children.Add($x) }
    $tab.Content = $content
    [Windows.Automation.AutomationProperties]::SetName($tab, $script:tabNames[$Id])
    $tab.Add_Checked({ param($s, $e) Show-WtPlanTab ([string]$s.Tag) })
    @{ Root = $tab; Count = $count; Dot = $dot }
}

# 탭을 보인다. 열린 칸이 다른 탭이면 먼저 닫는다
function Show-WtPlanTab([string]$Id) {
    $form = $script:form
    if ($form.Tab -ceq $Id) { return }
    if ($form.Edit -and (Get-WtPlanPlaceOf $form.Edit.Cell.Key).Tab -cne $Id) { Close-WtPlanCell }
    $form.Tab = $Id
    Initialize-WtPlanTab $Id
    foreach ($tab in $form.Tabs.Values) { $tab.Scroll.Visibility = if ($tab.Id -ceq $Id) { 'Visible' } else { 'Collapsed' } }
    if ($form.Tabs[$Id].Button.IsChecked -ne $true) { $form.Tabs[$Id].Button.IsChecked = $true }
    $form.AddStep.Visibility = if ($Id -ceq 'steps') { 'Visible' } else { 'Collapsed' }
    Update-WtPlanTabDots
    Request-WtPlanMarks
}

# 탭의 칸을 만든다. 처음 볼 때(또는 그 칸으로 갈 때) 한 번이고, 다른 계획서로 바꿔도 그대로 쓴다
function Initialize-WtPlanTab([string]$Id) {
    $form = $script:form
    $tab = $form.Tabs[$Id]
    if ($tab.Ready) { return }
    $tab.Ready = $true
    switch ($Id) {
        'info' {
            $basic = New-WtPlanFields
            Add-WtPlanFieldRow $basic '작업 제목' (New-WtPlanField 'title')
            $when = [Windows.Controls.WrapPanel]::new()
            foreach ($key in 'schedule/startDate', 'schedule/startTime', '~', 'schedule/endDate', 'schedule/endTime') {
                $element = if ($key -ceq '~') { New-WtText '~' 'Plan.Tilde' } else { New-WtPlanField $key }
                if ($key -cne '~') { $element.Margin = [Windows.Thickness]::new($(if ($key.EndsWith('Time')) { 4 } else { 0 }), 0, 0, 4) }   # 좁아서 두 줄이 되어도 붙지 않는다
                [void]$when.Children.Add($element)
            }
            Add-WtPlanFieldRow $basic '작업 일시' $when
            $when.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
            $pre = New-WtPlanField 'schedule/preDate'; $pre.HorizontalAlignment = 'Left'
            Add-WtPlanFieldRow $basic '사전 작업일' $pre
            Add-WtPlanFieldRow $basic '대상 시스템' (New-WtPlanField 'target')
            Add-WtPlanFieldRow $basic '참여 인원' (New-WtPlanTable 'people')
            Add-WtPlanFieldRow $basic '작업 개요' (New-WtPlanField 'summary')
            Add-WtPlanFieldRow $basic '작업 목적' (New-WtPlanField 'purpose')
            $detail = New-WtPlanFields
            $kind = [Windows.Controls.DockPanel]::new()
            $choice = New-WtPlanField 'kind'; [Windows.Controls.DockPanel]::SetDock($choice, 'Left')
            $other = New-WtPlanField 'kindText'; $other.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
            foreach ($x in $choice, $other) { [void]$kind.Children.Add($x) }
            Add-WtPlanFieldRow $detail '작업 구분' $kind
            Add-WtPlanFieldRow $detail '진행 상태' (New-WtPlanTwo 'status' '작업 환경' 'env')
            Add-WtPlanFieldRow $detail '문서 번호' (New-WtPlanTwo 'number' '문서 버전' 'version')
            Add-WtPlanFieldRow $detail '작성자' (New-WtPlanTwo 'author' '확인자' 'reviewer')
            Add-WtPlanFieldRow $detail '요청 부서' (New-WtPlanTwo 'dept' '' '')
            Add-WtPlanFieldRow $detail '사전 준비' (New-WtPlanField 'prepare')
            Add-WtPlanSection $tab.Panel '' @($basic) -First
            Add-WtPlanSection $tab.Panel '문서 세부 항목' @($detail)
        }
        'steps' {
            $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Plan.TableHead'
            $grid = New-WtPlanGrid @('Plan.Col.Label', '1*', 'Plan.Col.Time', 'Plan.Col.Who')
            $at = 0
            foreach ($name in '단계', '제목', '예정 구간, 소요', '담당') {
                $label = New-WtText $name 'Plan.TableHeadText'
                if (-not $at) { $label.Margin = [Windows.Thickness]::new(0) } elseif ($at -gt 1) { $label.Margin = [Windows.Thickness]::new(14, 0, 0, 0) }
                [Windows.Controls.Grid]::SetColumn($label, $at++); [void]$grid.Children.Add($label)
            }
            $head.Child = $grid
            $form.Steps = [Windows.Controls.StackPanel]::new()
            $form.NoSteps = New-WtText '단계가 없습니다.' 'T.Sub'; $form.NoSteps.Margin = [Windows.Thickness]::new(0, 12, 0, 12)
            $form.StepEnd = New-WtPlanAddButton '단계 추가' { Invoke-WtPlanOn 'Act' 'insert', $script:form.Plan.steps.Count }
            [Windows.Controls.Grid]::SetColumn($form.StepEnd, 1)
            $foot = New-WtPlanGrid @('Plan.Col.Label', '1*'); $foot.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
            [void]$foot.Children.Add($form.StepEnd)
            Add-WtPlanSection $tab.Panel '' @($head, $form.Steps, $form.NoSteps, $foot) -First
            $form.Steps.ContextMenu = $form.StepMenu
        }
        'impact' {
            $main = New-WtPlanFields
            Add-WtPlanFieldRow $main '변경 영향범위' (New-WtPlanTable 'impacts')
            Add-WtPlanFieldRow $main '테스트 시나리오' (New-WtPlanTable 'tests')
            Add-WtPlanFieldRow $main "위험 및`n복구 방안" (New-WtPlanField 'risk')
            Add-WtPlanFieldRow $main '대외 영향' (New-WtPlanField 'externalImpact')
            Add-WtPlanFieldRow $main '특이 사항' (New-WtPlanField 'notes')
            $stop = New-WtPlanFields
            foreach ($key in 'criteria', 'deadline', 'notify') { Add-WtPlanFieldRow $stop $script:specs[$key].Label (New-WtPlanField $key) }
            $extra = New-WtPlanFields
            Add-WtPlanFieldRow $extra '서비스 중단' (New-WtPlanPair 'extra/downtime' 'extra/downtimeText')
            Add-WtPlanFieldRow $extra '작업 위치' (New-WtPlanPair 'extra/location' 'extra/locationText')
            foreach ($key in 'extra/backup', 'extra/requestNo', 'extra/contacts') { Add-WtPlanFieldRow $extra $script:specs[$key].Label (New-WtPlanField $key) }
            Add-WtPlanFieldRow $extra '사용자 항목' (New-WtPlanTable 'custom')
            $form.FoldBody = $extra
            $form.Fold = New-WtPlanFold '확장 항목'
            Add-WtPlanSection $tab.Panel '' @($main) -First
            Add-WtPlanSection $tab.Panel '중단 기준 및 통보' @($stop)
            Add-WtPlanSection $tab.Panel '' @($form.Fold.Root, $extra)
        }
    }
    if ($form.Plan) { Update-WtPlanTab $Id }
}

# 이름 열 + 칸 열. 칸은 852까지만 넓어진다
function New-WtPlanGrid([object[]]$Columns) {
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in $Columns) {
        $column = [Windows.Controls.ColumnDefinition]::new()
        if ($width -is [string] -and $width.StartsWith('Plan.')) { $column.SetResourceReference([Windows.Controls.ColumnDefinition]::WidthProperty, $width) } else { $column.Width = $width }
        $grid.ColumnDefinitions.Add($column)
    }
    $grid
}
function New-WtPlanFields { $grid = New-WtPlanGrid @('Plan.Col.Label', '1*'); $grid.ColumnDefinitions[1].MaxWidth = 852; $grid }
function Add-WtPlanFieldRow($Grid, [string]$Label, $Element) {
    $at = $Grid.RowDefinitions.Count
    $line = [Windows.Controls.RowDefinition]::new(); $line.Height = 'Auto'; $Grid.RowDefinitions.Add($line)
    $text = New-WtText $Label 'Plan.FieldLabel'
    $m = $Element.Margin
    $Element.Margin = [Windows.Thickness]::new($m.Left, $m.Top, $m.Right, 8)
    [Windows.Controls.Grid]::SetRow($text, $at); [Windows.Controls.Grid]::SetRow($Element, $at); [Windows.Controls.Grid]::SetColumn($Element, 1)
    foreach ($x in $text, $Element) { [void]$Grid.Children.Add($x) }
}
function Add-WtPlanSection($Panel, [string]$Title, [object[]]$Content, [switch]$First) {
    $border = [Windows.Controls.Border]::new(); Set-WtStyle $border $(if ($First) { 'Plan.SectionFirst' } else { 'Plan.Section' })
    $stack = [Windows.Controls.StackPanel]::new()
    if ($Title) { [void]$stack.Children.Add((New-WtText $Title 'Plan.SectionTitle')) }
    foreach ($x in $Content) { [void]$stack.Children.Add($x) }
    $border.Child = $stack
    [void]$Panel.Children.Add($border)
}
# 한 줄에 두 칸: 앞 칸, 이름, 뒤 칸
function New-WtPlanTwo([string]$Left, [string]$Label, [string]$Right) {
    $grid = New-WtPlanGrid @('1*', 'Plan.Col.Side', '1*')
    [void]$grid.Children.Add((New-WtPlanField $Left))
    if ($Right) {
        $text = New-WtText $Label 'Plan.SideLabel'; [Windows.Controls.Grid]::SetColumn($text, 1)
        $element = New-WtPlanField $Right; [Windows.Controls.Grid]::SetColumn($element, 2)
        foreach ($x in $text, $element) { [void]$grid.Children.Add($x) }
    }
    $grid
}
# 나눔 버튼 + 칸. 버튼 폭이 달라도 칸은 같은 자리에서 시작한다
function New-WtPlanPair([string]$Choice, [string]$Text) {
    $grid = New-WtPlanGrid @('Plan.Col.Pair', '1*')
    $element = New-WtPlanField $Text; [Windows.Controls.Grid]::SetColumn($element, 1)
    foreach ($x in (New-WtPlanField $Choice), $element) { [void]$grid.Children.Add($x) }
    $grid
}
function New-WtPlanAddButton([string]$Text, [scriptblock]$OnClick) {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Plan.AddRow'
    $line = New-WtStack Horizontal 8
    $icon = New-WtIcon 0xE710; Set-WtStyle $icon 'Plan.SmallGlyph'
    $label = [Windows.Controls.TextBlock]::new(); $label.Text = $Text; $label.VerticalAlignment = 'Center'
    foreach ($x in $icon, $label) { [void](Add-WtChild $line $x) }
    $button.Content = $line
    [Windows.Automation.AutomationProperties]::SetName($button, $Text)
    if ($OnClick) { $button.Add_Click($OnClick) }
    $button
}

# 칸 하나. 화면에 놓을 요소를 돌려주고 form.Cells에 적는다
function New-WtPlanField([string]$Key) {
    $spec = $script:specs[$Key]
    $cell = New-WtPlanCell $Key $spec
    switch ($spec.Kind) {
        { $_ -in 'one', 'time' } { $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box $(if ($spec.Kind -eq 'time') { 'Plan.Input.Clock' } else { 'Plan.Input' }); Set-WtPlanCellBox $cell $box; $cell.Root = $box }
        'date' {
            $cell.Root = $script:styles['Plan.DateBox'].LoadContent()
            Set-WtPlanCellBox $cell $cell.Root.FindName('Box')
            $cell.Weekday = $cell.Root.FindName('Weekday')
            $pick = $cell.Root.FindName('Pick'); $pick.Tag = $cell
            [Windows.Automation.AutomationProperties]::SetName($pick, "$($spec.Label) 달력")
            $pick.Add_Click({ param($s, $e) if (-not $script:form.ReadOnly) { Open-WtPlanPicker $s.Tag } })
        }
        'many' { Set-WtPlanCellView $cell ([Windows.Controls.Border]::new()) 'Plan.View' }
        'choice' {
            $border = [Windows.Controls.Border]::new(); Set-WtStyle $border 'Seg.Box'; $border.HorizontalAlignment = 'Left'
            [Windows.Automation.AutomationProperties]::SetName($border, $spec.Label)
            $line = New-WtStack Horizontal; $border.Child = $line
            $cell.Choice = @(foreach ($option in $spec.Options) {
                    $button = [Windows.Controls.RadioButton]::new(); Set-WtStyle $button 'Seg'
                    $button.GroupName = "Plan-$Key"; $button.Content = $option; $button.Tag = @{ Cell = $cell; Value = $option }
                    [Windows.Automation.AutomationProperties]::SetName($button, "$($spec.Label) $option")
                    $button.Add_Click({ param($s, $e) Select-WtPlanChoice $s.Tag.Cell $s.Tag.Value })
                    [void]$line.Children.Add($button)
                    $button
                })
            $cell.Root = $border
        }
    }
    $cell.Root
}
function New-WtPlanCell([string]$Key, $Spec) {
    $part = $Key.Split('/')
    $cell = @{ Key = $Key; Kind = $Spec.Kind; Tokens = -not $Spec.Plain; Keep = [bool]$Spec.Keep; Label = $Spec.Label; Hint = [string]$Spec.Hint; Step = ''; Row = ''; Field = $part[-1]
        Root = $null; Box = $null; Marks = $null; Weekday = $null; Slot = $null; View = $null; Choice = @(); Button = $null; Sign = $null; HasRef = $false; HasDate = $false; Marked = $false; Range = $null }
    if ($part.Length -eq 3) { if ($part[0] -ceq 'steps') { $cell.Step = $part[1] } else { $cell.Row = $part[1] } }
    $script:form.Cells[$Key] = $cell
    $cell
}
function Set-WtPlanCellBox($Cell, $Box) {
    $Cell.Box = $Box; $Cell.Marks = $null
    $Box.Tag = $Cell
    if ($Cell.Hint) { [Windows.Automation.AutomationProperties]::SetHelpText($Box, $Cell.Hint) }
    [Windows.Automation.AutomationProperties]::SetName($Box, $Cell.Label)
    if ($Cell.Tokens) { $Box.ContextMenu = $script:form.BoxMenu }
}
# 여러 줄 칸: 자리(Slot) 안에 보는 단추(View) 또는 고치는 글 상자가 들어간다
function Set-WtPlanCellView($Cell, $Slot, [string]$Style) {
    $view = [Windows.Controls.Button]::new(); $view.Style = $script:styles[$Style]
    $view.Tag = $Cell
    [Windows.Automation.AutomationProperties]::SetName($view, $Cell.Label)
    $Slot.Child = $view
    $Cell.Slot = $Slot; $Cell.View = $view; $Cell.Root = $Slot
}

# ---- 두 칸짜리 표
function New-WtPlanTable([string]$Name) {
    $spec = $script:tables[$Name]
    $columns = if ($Name -ceq 'people') { @('Plan.Col.Role', '1*', '28') } else { @('2*', '3*', '28') }
    $root = [Windows.Controls.StackPanel]::new()
    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Plan.TableHead'
    $grid = New-WtPlanGrid $columns
    for ($i = 0; $i -lt 2; $i++) { $label = New-WtText $spec.Heads[$i] 'Plan.TableHeadText'; [Windows.Controls.Grid]::SetColumn($label, $i); [void]$grid.Children.Add($label) }
    $action = $null
    if ($Name -ceq 'tests') {
        $action = New-WtButton '기본 프리셋 넣기' -Kind Link; Set-WtStyle $action 'Plan.TableAction'
        [Windows.Controls.Grid]::SetColumn($action, 1); [Windows.Controls.Grid]::SetColumnSpan($action, 2)
        $action.Add_Click({ Invoke-WtPlanOn 'Act' 'preset', $null })
        [void]$grid.Children.Add($action)
    }
    $head.Child = $grid
    $rows = [Windows.Controls.StackPanel]::new()
    $add = New-WtPlanAddButton $spec.Add
    $add.Tag = $Name
    $add.Add_Click({ param($s, $e) Add-WtPlanTableRow ([string]$s.Tag) })
    foreach ($x in $head, $rows, $add) { [void]$root.Children.Add($x) }
    $script:form.Tables[$Name] = @{ Name = $Name; Spec = $spec; Columns = $columns; Root = $root; Rows = $rows; Add = $add; Action = $action; ById = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal) }
    $root
}
function New-WtPlanTableRow($Table, $Row) {
    $border = [Windows.Controls.Border]::new(); $border.Style = $script:styles['Plan.TableRow']
    $grid = New-WtPlanGrid $Table.Columns
    $keys = @()
    for ($i = 0; $i -lt 2; $i++) {
        $key = "$($Table.Name)/$($Row.id)/$($Table.Spec.Fields[$i])"; $keys += $key
        $cell = New-WtPlanCell $key @{ Label = $Table.Spec.Heads[$i]; Kind = 'one' }
        $box = [Windows.Controls.TextBox]::new()
        $role = $Table.Name -ceq 'people' -and -not $i
        $box.Style = $script:styles[$(if ($role) { 'Plan.Quiet.Role' } else { 'Plan.Quiet' })]
        Set-WtPlanCellBox $cell $box
        $element = $box
        if ($role) {
            $element = [Windows.Controls.Grid]::new()
            $pick = [Windows.Controls.Button]::new(); $pick.Style = $script:styles['Plan.RoleButton']; $pick.Tag = $cell; $pick.ToolTip = '구분 고르기 (F4)'
            $glyph = New-WtIcon 0xE70D; $glyph.Style = $script:styles['Plan.Chevron']; $pick.Content = $glyph
            $pick.Add_Click({ param($s, $e) Open-WtPlanRoleMenu $s.Tag })
            $cell.Button = $pick
            foreach ($x in $box, $pick) { [void]$element.Children.Add($x) }
        }
        $cell.Root = $element
        [Windows.Controls.Grid]::SetColumn($element, $i); [void]$grid.Children.Add($element)
    }
    $remove = [Windows.Controls.Button]::new(); $remove.Style = $script:styles['Plan.RowButton']; $remove.ToolTip = '행 삭제'; $remove.Tag = @{ Table = $Table.Name; Id = [string]$Row.id }
    $mark = New-WtIcon 0xE711; $mark.Style = $script:styles['Plan.SmallGlyph']; $remove.Content = $mark
    $remove.Add_Click({ param($s, $e) Remove-WtPlanTableRow $s.Tag.Table $s.Tag.Id })
    [Windows.Controls.Grid]::SetColumn($remove, 2); [void]$grid.Children.Add($remove)
    $border.Child = $grid
    $made = @{ Id = [string]$Row.id; Root = $border; Keys = $keys; Remove = $remove }
    $Table.ById[$made.Id] = $made
    $made
}
# 표의 줄을 계획서의 행에 맞춘다: 없어진 줄은 빼고 새 행과 옮긴 행만 제자리에 넣는다
function Update-WtPlanTable([string]$Name) {
    $form = $script:form
    $table = $form.Tables[$Name]
    if (-not $table) { return }
    $source = Get-WtPlanRowsOf $form.Plan $Name
    $ids = [Collections.Generic.HashSet[string]]::new([string[]]@($source | ForEach-Object { [string]$_.id }), [StringComparer]::Ordinal)
    foreach ($id in @($table.ById.Keys)) {
        if ($ids.Contains($id)) { continue }
        $table.Rows.Children.Remove($table.ById[$id].Root)
        foreach ($key in $table.ById[$id].Keys) { [void]$form.Cells.Remove($key) }
        [void]$table.ById.Remove($id)
    }
    for ($i = 0; $i -lt $source.Count; $i++) {
        $row = $null
        if (-not $table.ById.TryGetValue($source[$i].id, [ref]$row)) { $row = New-WtPlanTableRow $table $source[$i] }
        $now = $table.Rows.Children.IndexOf($row.Root)
        if ($now -ne $i) { if ($now -ge 0) { $table.Rows.Children.RemoveAt($now) }; $table.Rows.Children.Insert($i, $row.Root) }
        for ($k = 0; $k -lt 2; $k++) { [Windows.Automation.AutomationProperties]::SetName($form.Cells[$row.Keys[$k]].Box, "$($table.Spec.Heads[$k]) $($i + 1)") }
        [Windows.Automation.AutomationProperties]::SetName($row.Remove, "$($i + 1)행 삭제")
        $row.Remove.Visibility = if ($form.ReadOnly) { 'Hidden' } else { 'Visible' }
    }
    $table.Add.Visibility = if ($form.ReadOnly) { 'Collapsed' } else { 'Visible' }
    if ($Name -ceq 'tests') { Update-WtPlanPreset }
}
# 기본 프리셋이 모두 들어 있으면 누를 수 없다(같은 이름은 빈칸을 빼고 견준다)
function Update-WtPlanPreset {
    $form = $script:form
    $table = $form.Tables['tests']
    if (-not $table -or -not $form.Plan) { return }
    $missing = $false
    foreach ($preset in (Get-WtWorkplanTestPresets)) {
        $name = $preset.item -replace '\s', ''
        $same = @($form.Plan.tests | Where-Object { ([string]$_.item -replace '\s', '') -ceq $name })
        if (-not $same.Count -or @($same | Where-Object { [string]::IsNullOrWhiteSpace($_.expected) }).Count) { $missing = $true; break }
    }
    $table.Action.IsEnabled = $missing -and -not $form.ReadOnly
    $table.Action.ToolTip = if ($form.ReadOnly) { '읽기 전용 계획서입니다.' } elseif (-not $missing) { '기본 프리셋이 모두 들어 있습니다.' } else { $null }
}
function Add-WtPlanTableRow([string]$Name) {
    $form = $script:form
    if ($form.ReadOnly -or -not $form.Plan) { return }
    Invoke-WtPlanOn 'Act' 'rowAdd', $Name
    $rows = Get-WtPlanRowsOf $form.Plan $Name
    if ($rows.Count) { [void](Open-WtPlanCell "$Name/$($rows[$rows.Count - 1].id)/$($script:tables[$Name].Fields[0])") }
}
# 지운 뒤에는 그 자리에 온 행, 없으면 추가 단추에 포커스를 둔다
function Remove-WtPlanTableRow([string]$Name, [string]$Id) {
    $form = $script:form
    if ($form.ReadOnly) { return }
    $at = [array]::IndexOf(@((Get-WtPlanRowsOf $form.Plan $Name) | ForEach-Object { [string]$_.id }), $Id)
    Invoke-WtPlanOn 'Act' 'rowRemove', @{ Table = $Name; Id = $Id }
    $rows = Get-WtPlanRowsOf $form.Plan $Name
    if ($rows.Count) { [void](Open-WtPlanCell "$Name/$($rows[[Math]::Min([Math]::Max(0, $at), $rows.Count - 1)].id)/$($script:tables[$Name].Fields[0])") } else { [void]$form.Tables[$Name].Add.Focus() }
}
function Open-WtPlanRoleMenu($Cell) {
    if ($script:form.ReadOnly) { return }
    $now = if ($Cell.Box) { $Cell.Box.Text } else { '' }
    $menu = New-WtHomePinContextMenu
    foreach ($name in $script:roles) {
        [void]$menu.Items.Add((New-WtMenuItem $name {
                    param($v)
                    Invoke-WtPlanOn 'Act' 'set', @{ Key = $v.Key; Value = $v.Name }
                    [void](Open-WtPlanCell ($v.Key -replace '/role$', '/name'))
                } @{ Key = $Cell.Key; Name = $name } -Checked:($now -ceq $name)))
    }
    $Cell.Button.ContextMenu = $menu
    Open-WtButtonMenu $Cell.Button -Right
}

# ---- 고르기
# 고른 것을 다시 누르면 비운다(진행 상태는 빼고). 무중단이면 예상 시간도 비운다(Workplan이 한 번의 실행 취소로)
function Select-WtPlanChoice($Cell, [string]$Value) {
    $form = $script:form
    $now = Get-WtPlanValueAt $form.Plan $Cell.Key
    $want = if ($now -ceq $Value -and -not $Cell.Keep) { '' } else { $Value }
    if ($form.ReadOnly -or $want -ceq $now) { Update-WtPlanCell $Cell; return }
    Invoke-WtPlanOn 'Act' 'set', @{ Key = $Cell.Key; Value = $want }
    if ($Cell.Key -ceq 'kind' -and $want -ceq '기타') { [void](Open-WtPlanCell 'kindText') }
    elseif ($Cell.Key -ceq 'extra/downtime' -and $want -and $want -cne '무중단' -and -not $form.Plan.extra.downtimeText) { [void](Open-WtPlanCell 'extra/downtimeText') }
}

# ---- 접힘 구역
function New-WtPlanFold([string]$Title) {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Plan.Fold'
    $grid = New-WtPlanGrid @('12', 'Plan.Col.Label', '1*', 'Auto'); $grid.MinHeight = 32
    $glyph = New-WtIcon 0xE76C; Set-WtStyle $glyph 'Plan.SmallGlyph'
    $name = New-WtText $Title 'Plan.FoldTitle'; [Windows.Controls.Grid]::SetColumn($name, 1)
    $sum = New-WtText '' 'Plan.FoldSum'; [Windows.Controls.Grid]::SetColumn($sum, 2)
    $bad = New-WtIcon 0xEB90; Set-WtStyle $bad 'Plan.StateIcon'; $bad.Margin = [Windows.Thickness]::new(0, 0, 12, 0); $bad.Visibility = 'Collapsed'; [Windows.Controls.Grid]::SetColumn($bad, 3)
    [Windows.Automation.AutomationProperties]::SetName($bad, '오류')
    foreach ($x in $glyph, $name, $sum, $bad) { [void]$grid.Children.Add($x) }
    $button.Content = $grid
    $button.Add_Click({ Set-WtPlanFold (-not $script:form.FoldOpen) -Scroll })
    @{ Root = $button; Title = $Title; Glyph = $glyph; Sum = $sum; Bad = $bad }
}
# 펼친 칸이 아래로 잘리면 접힘 줄이 위로 넘어가지 않는 만큼 올린다(-Scroll)
function Set-WtPlanFold([bool]$Open, [switch]$Scroll) {
    $form = $script:form
    if (-not $Open -and $form.Edit -and (Get-WtPlanPlaceOf $form.Edit.Cell.Key).Extra) { Close-WtPlanCell }
    $form.FoldOpen = $Open
    Update-WtPlanFold
    if (-not $Open) { return }
    Request-WtPlanMarks
    if (-not $Scroll) { return }
    $view = $form.Tabs['impact'].Scroll
    $view.UpdateLayout()
    $under = $form.FoldBody.TranslatePoint([Windows.Point]::new(0, $form.FoldBody.ActualHeight), $view).Y + 8 - $view.ViewportHeight
    if ($under -gt 0) { $view.ScrollToVerticalOffset($view.VerticalOffset + [Math]::Min($under, $form.Fold.Root.TranslatePoint([Windows.Point]::new(0, 0), $view).Y - 8)) }
}
function Update-WtPlanFold {
    $form = $script:form
    if (-not $form.Fold) { return }
    $open = $form.FoldOpen
    $form.FoldBody.Visibility = if ($open) { 'Visible' } else { 'Collapsed' }
    $form.Fold.Glyph.Text = [string][char]$(if ($open) { 0xE70D } else { 0xE76C })
    $form.Fold.Sum.Text = if ($open -or -not $form.Plan) { '' } else { Get-WtPlanExtraSummary $form.Plan }
    $errors = [int]$form.Errors['extra']
    $form.Fold.Bad.Visibility = if (-not $open -and $errors) { 'Visible' } else { 'Collapsed' }
    [Windows.Automation.AutomationProperties]::SetName($form.Fold.Root, "$($form.Fold.Title), $(if ($open) { '펼침' } else { '접힘' })$(if ($errors) { ", 오류 $errors" })")
}
# 채운 것 가운데 앞의 셋과 나머지 개수
function Get-WtPlanExtraSummary($Plan) {
    $extra = $Plan.extra
    $down = if ($extra.downtime -ceq '무중단') { '무중단' } else { "$(if ($extra.downtime) { $extra.downtime } elseif ($extra.downtimeText) { '중단' }) $($extra.downtimeText)".Trim() }
    $all = @(@($down, $(if ($extra.location) { $extra.location } else { $extra.locationText }), $(if ($extra.backup) { '백업 대상' }), $extra.requestNo, $(if ($extra.contacts) { '긴급 연락처' })) +
        @($extra.custom | ForEach-Object { if ($_.key) { $_.key } else { $_.value } }) | Where-Object { $_ -and ([string]$_).Trim() })
    ($all | Select-Object -First 3) -join ', ' | ForEach-Object { if ($all.Count -gt 3) { "$_ 외 $($all.Count - 3)건" } else { $_ } }
}

# ---- 계획서를 보인다
# 다른 계획서를 보인다. 열린 칸은 부르는 쪽이 먼저 닫는다(닫지 않은 글은 버린다). $Plan이 없으면 비운다
function Set-WtPlanForm($Plan, [switch]$ReadOnly, [hashtable]$Raw) {
    $form = $script:form
    if ($form.Edit) {
        $old = $form.Edit
        $old.Closed = $true; $old.Canceled = $true; $form.Edit = $null
        Hide-WtPlanSuggest
        if ($old.Cell.View) { $old.Cell.Box = $null; $old.Cell.Slot.Child = $old.Cell.View }
    }
    $form.ReadOnly = [bool]$ReadOnly
    $form.Raw = if ($Raw) { $Raw } else { @{} }
    $form.Bad = @{}; $form.Wrong = @{}; $form.Found = @{}; $form.Errors = @{}; $form.MarkWait.Clear(); $form.Current = ''; $form.Building = $false; $form.Built = 0; $form.ShownNumbers = $null; $form.ShownDates = ''
    if ($form.Steps) { $form.Steps.Children.Clear() }
    foreach ($id in @($form.Rows.Keys)) { foreach ($part in 'phase', 'title', 'time', 'who', 'lines') { [void]$form.Cells.Remove("steps/$id/$part") } }
    $form.Rows.Clear()
    foreach ($tab in $form.Tabs.Values) { $tab.Scroll.ScrollToTop(); $tab.Dot.Visibility = 'Collapsed' }
    $form.Plan = $Plan
    $form.AddStep.IsEnabled = $Plan -and -not $ReadOnly
    if ($null -eq $Plan) { $form.Tabs['steps'].Count.Text = ''; return }
    if (-not $ReadOnly) { Request-WtPlanEditor }
    Set-WtPlanFormPlan $Plan
    foreach ($id in 'info', 'steps', 'impact') { if ($form.Tabs[$id].Ready) { Update-WtPlanTab $id } }
}
# 열린 칸의 초안을 저장했다(아무것도 다시 그리지 않는다)
function Set-WtPlanFormPlan($Plan) {
    $form = $script:form
    $form.Plan = $Plan
    $form.Numbers = Get-WtWorkplanNumbers $Plan
    $form.Ids = @(foreach ($step in $Plan.steps) { $step.id })
    $form.Tabs['steps'].Count.Text = [string]$Plan.steps.Count
}
# 탭 하나의 칸을 모두 지금 계획서에 맞춘다
function Update-WtPlanTab([string]$Id) {
    $form = $script:form
    if ($Id -ceq 'steps') { Update-WtPlanSteps; return }
    foreach ($name in $script:tables.Keys) { if ($script:tables[$name].Tab -ceq $Id) { Update-WtPlanTable $name } }
    foreach ($key in @($form.Cells.Keys)) { if ((Get-WtPlanPlaceOf $key).Tab -ceq $Id) { Update-WtPlanCell $form.Cells[$key] } }
    if ($Id -ceq 'impact') { Update-WtPlanFold }
}

# 같은 계획서가 바뀌었다. -Only: 그 칸들만 본다(칸 하나를 고쳤을 때). 열린 칸은 손대지 않는다(닫을 때 맞춘다)
function Update-WtPlanForm($Plan, [string[]]$Only) {
    $form = $script:form
    if ($Only) {
        Set-WtPlanFormPlan $Plan
        foreach ($key in $Only) {
            $cell = $null
            if ($form.Cells.TryGetValue($key, [ref]$cell)) {
                Update-WtPlanCell $cell
                if ($cell.Step) { $form.Rows[$cell.Step].Step = $Plan.steps[$form.Numbers[$cell.Step] - 1] }
            }
            if ($key.StartsWith('tests/')) { Update-WtPlanPreset } elseif ((Get-WtPlanPlaceOf $key).Extra) { Update-WtPlanFold }
        }
        if ($Only -ccontains 'kind' -or $Only -ccontains 'kindText') { Update-WtPlanHidden }
        return
    }
    # 바깥에서 없앤 행이나 단계의 칸이 열려 있다. 친 글이 있으면 부르는 쪽이 남기므로 여기 온 것은 열어만 둔 칸이다
    if ($form.Edit -and $null -eq (Get-WtPlanValueAt $Plan $form.Edit.Cell.Key)) { Close-WtPlanCell -Silent }
    Set-WtPlanFormPlan $Plan
    foreach ($id in 'info', 'impact', 'steps') { if ($form.Tabs[$id].Ready) { Update-WtPlanTab $id } }
    if ($form.Current -and -not $form.Numbers.ContainsKey($form.Current)) { Set-WtPlanCurrent '' }
    if ($form.Edit) { Update-WtPlanSessionNumbers $form.Edit }
}

# 기타가 아닌데 글도 없으면 기타 내용 칸을, 무중단이면 예상 시간 칸을 숨긴다. 글이 남아 있으면 보여서 찾기와 확인이 닿게 한다
function Update-WtPlanHidden {
    $form = $script:form
    $plan = $form.Plan
    foreach ($pair in @('kindText', ($plan.fields.kind -ceq '기타' -or [string]$plan.fields.kindText)), @('extra/downtimeText', ($plan.extra.downtime -cne '무중단'))) {
        if ($form.Cells.ContainsKey($pair[0])) { $form.Cells[$pair[0]].Root.Visibility = if ($pair[1]) { 'Visible' } else { 'Collapsed' } }
    }
}

# ---- 단계 줄
function New-WtPlanStepRow($Step) {
    $form = $script:form
    $root = $script:styles['Plan.StepRow'].LoadContent()
    $row = @{ Id = [string]$Step.id; Root = $root; Step = $null; Text = ''; Ops = $root.FindName('Ops'); Command = $null; OpsReady = $false; Up = $null; Down = $null
        Mark = $root.FindName('Mark'); Turn = $root.FindName('Turn'); Number = $root.FindName('Number'); Phase = $root.FindName('Phase') }
    $root.Tag = $row
    $form.Rows[$row.Id] = $row
    $phase = New-WtPlanCell "steps/$($row.Id)/phase" @{ Label = '구간'; Kind = 'phase'; Plain = $true }
    $phase.Button = $row.Phase; $phase.Root = $row.Phase; $row.Phase.Tag = $phase
    $row.Phase.Add_Click({ param($s, $e) Open-WtPlanPhaseMenu $s.Tag })
    foreach ($part in 'title', 'time', 'who') {
        $cell = New-WtPlanCell "steps/$($row.Id)/$part" $script:stepSpecs[$part]
        $box = $root.FindName([string][char]::ToUpperInvariant($part[0]) + $part.Substring(1))
        Set-WtPlanCellBox $cell $box; $cell.Root = $box
    }
    $body = New-WtPlanCell "steps/$($row.Id)/lines" $script:stepSpecs['lines']
    Set-WtPlanCellView $body $root.FindName('Body') 'Plan.View.Quiet'
    $root.Add_MouseEnter({ param($s, $e) Initialize-WtPlanOps $s.Tag })
    $row
}
# 단계 다루기 단추(위로, 아래로, 삭제, 명령어 줄, 자리표, 아래에 추가)는 그 줄에 처음 올리거나 고를 때 만든다
function Initialize-WtPlanOps($Row) {
    if ($Row.OpsReady -or $script:form.ReadOnly) { return }
    $Row.OpsReady = $true
    $panel = [Windows.Controls.Primitives.UniformGrid]::new(); $panel.Columns = 3
    foreach ($spec in @('up', 0xE74A, '위로 (Alt+↑)'), @('down', 0xE74B, '아래로 (Alt+↓)'), @('remove', 0xE74D, '단계 삭제'), @('command', 0xE756, '명령어 줄로 바꾸기'), @('insert', 0xE910, '자리표 (@)'), @('add', 0xE710, '아래에 단계 추가')) {
        $button = [Windows.Controls.Button]::new(); $button.Style = $script:styles['Plan.StepButton']
        $glyph = New-WtIcon $spec[1]; $glyph.Style = $script:styles['Plan.CellGlyph']; $button.Content = $glyph
        $button.ToolTip = $spec[2]; [Windows.Automation.AutomationProperties]::SetName($button, $spec[2]); $button.Tag = @{ Id = $Row.Id; What = $spec[0] }
        $button.Add_Click({ param($s, $e) Invoke-WtPlanStepButton $s $s.Tag.Id $s.Tag.What })
        [void]$panel.Children.Add($button)
        switch ($spec[0]) { 'up' { $Row.Up = $button } 'down' { $Row.Down = $button } 'command' { $Row.Command = $button } }
    }
    $Row.Ops.Child = $panel
    Update-WtPlanOps $Row
}
function Update-WtPlanOps($Row) {
    if (-not $Row.OpsReady) { return }
    $number = $script:form.Numbers[$Row.Id]
    $Row.Up.IsEnabled = $number -gt 1
    $Row.Down.IsEnabled = $number -lt $script:form.Plan.steps.Count
}
function Invoke-WtPlanStepButton($Button, [string]$Id, [string]$What) {
    switch ($What) {
        'up' { Invoke-WtPlanOn 'Act' 'shift', @($Id, -1) }
        'down' { Invoke-WtPlanOn 'Act' 'shift', @($Id, 1) }
        'remove' { Invoke-WtPlanOn 'Act' 'remove', $Id }
        'add' { Invoke-WtPlanOn 'Act' 'insert', @{ After = $Id } }
        { $_ -in 'command', 'insert' } {
            $edit = $script:form.Edit
            $key = "steps/$Id/lines"
            # 치던 칸이 이 단계의 제목 같은 자리표를 쓰는 칸이면 그 칸에 넣는다
            if (-not $edit -or ($edit.Cell.Key -cne $key -and -not ($What -eq 'insert' -and $edit.Cell.Step -ceq $Id -and $edit.Cell.Tokens))) { if (-not (Open-WtPlanCell $key)) { return } }
            if ($What -eq 'command') { Switch-WtPlanLineCommand } else { Open-WtPlanInsertMenu $Button }
        }
    }
}

# 단계 줄을 계획서에 맞춘다: 없어진 줄은 빼고, 새 단계와 옮긴 단계의 줄만 제자리에 넣고, 달라진 칸만 다시 그린다
function Update-WtPlanSteps {
    $form = $script:form
    $plan = $form.Plan
    foreach ($id in @($form.Rows.Keys)) {
        if ($form.Numbers.ContainsKey($id)) { continue }
        $form.Steps.Children.Remove($form.Rows[$id].Root)
        [void]$form.Rows.Remove($id)
        foreach ($part in 'phase', 'title', 'time', 'who', 'lines') { [void]$form.Cells.Remove("steps/$id/$part") }
    }
    $form.NoSteps.Visibility = if ($plan.steps.Count) { 'Collapsed' } else { 'Visible' }
    $form.StepEnd.Visibility = if ($form.ReadOnly) { 'Collapsed' } else { 'Visible' }
    # 처음이면 첫 화면만 바로 그리고 나머지는 한가할 때 나눠 그린다. 이미 그린 뒤면 모두 맞춘다
    $first = -not $form.Rows.Count
    $limit = if ($first) { [Math]::Min($script:firstRows, $plan.steps.Count) } else { $plan.steps.Count }
    $dates = "$($plan.schedule.startDate)|$($plan.schedule.endDate)|$($plan.schedule.preDate)"
    $datesMoved = $form.ShownDates -cne $dates
    $was = $form.ShownNumbers
    $numbersMoved = -not $was -or $was.Count -ne $form.Numbers.Count
    if (-not $numbersMoved) { foreach ($id in $form.Numbers.Keys) { if (-not $was.ContainsKey($id) -or $was[$id] -ne $form.Numbers[$id]) { $numbersMoved = $true; break } } }
    for ($i = 0; $i -lt $limit; $i++) {
        $step = $plan.steps[$i]
        $row = $null
        if (-not $form.Rows.TryGetValue($step.id, [ref]$row)) { $row = New-WtPlanStepRow $step }
        $now = $form.Steps.Children.IndexOf($row.Root)
        if ($now -gt $i -and $form.Edit -and $form.Edit.Cell.Step -ceq $step.id) {
            # 열린 칸의 줄은 떼지 않는다(떼면 포커스와 조합을 잃는다). 앞의 줄을 빼 두면 제 차례에 다시 들어간다
            while (-not [object]::ReferenceEquals($form.Steps.Children[$i], $row.Root)) { $form.Steps.Children.RemoveAt($i) }
        } elseif ($now -ne $i) {
            if ($now -ge 0) { $form.Steps.Children.RemoveAt($now) }
            $form.Steps.Children.Insert($i, $row.Root)
        }
        Update-WtPlanStepHead $row $step $i
        # 계획서 객체는 바뀐 단계만 새것이다. 같은 단계 객체면 번호와 일정을 쓰는 칸만 다시 본다
        $same = [object]::ReferenceEquals($row.Step, $step)
        foreach ($part in 'title', 'time', 'who', 'lines') {
            $cell = $form.Cells["steps/$($step.id)/$part"]
            if (-not $same -or ($numbersMoved -and $cell.HasRef) -or ($datesMoved -and $cell.HasDate)) { Update-WtPlanCell $cell }
        }
        $row.Step = $step
    }
    $form.Built = $limit
    $form.ShownNumbers = $form.Numbers; $form.ShownDates = $dates
    $form.Building = $limit -lt $plan.steps.Count
    if ($form.Building) { Request-WtPlanBuild }
}
# 번호, 구간, 구간이 바뀌는 자리의 진한 선. 바뀐 줄만 손댄다
function Update-WtPlanStepHead($Row, $Step, [int]$Index) {
    $turn = $Index -gt 0 -and $script:form.Plan.steps[$Index - 1].phase -cne $Step.phase
    $text = "$($Index + 1) $($Step.phase) $turn"
    if ($Row.Text -cne $text) {
        $Row.Text = $text
        $Row.Number.Text = [string]($Index + 1)
        $Row.Phase.Content = $Step.phase
        $Row.Turn.Visibility = if ($turn) { 'Visible' } else { 'Collapsed' }
        [Windows.Automation.AutomationProperties]::SetName($Row.Phase, "$($Index + 1)단계 구간 $($Step.phase)")
        foreach ($part in 'title', 'time', 'who', 'lines') {
            $cell = $script:form.Cells["steps/$($Step.id)/$part"]
            foreach ($element in $cell.Box, $cell.View) { if ($element) { [Windows.Automation.AutomationProperties]::SetName($element, "$($Index + 1)단계 $($cell.Label)") } }
        }
    }
    $Row.Phase.IsEnabled = -not $script:form.ReadOnly
    Update-WtPlanOps $Row
}
# 남은 단계는 늘 맨 아래에 붙이므로 보던 자리(스크롤 위치)는 그대로다
function Request-WtPlanBuild { [void]$script:form.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanBuild }) }
function Add-WtPlanNextStep {
    $form = $script:form
    $step = $form.Plan.steps[$form.Built]
    $row = New-WtPlanStepRow $step
    Update-WtPlanStepHead $row $step $form.Built
    foreach ($part in 'title', 'time', 'who', 'lines') { Update-WtPlanCell $form.Cells["steps/$($step.id)/$part"] }
    $row.Step = $step
    [void]$form.Steps.Children.Add($row.Root)
    $form.Built++
}
function Step-WtPlanBuild {
    $form = $script:form
    if (-not $form.Building -or $null -eq $form.Plan) { return }
    $budget = Get-WtUiWorkBudget
    $watch = [Diagnostics.Stopwatch]::StartNew()
    do {
        if ($form.Built -ge $form.Plan.steps.Count) { $form.Building = $false; return }
        Add-WtPlanNextStep
    } while ($watch.ElapsedMilliseconds -lt $budget.Milliseconds)
    Request-WtPlanBuild
}
# 남은 단계를 모두 그린다 (아직 안 그린 단계로 가야 할 때)
function Complete-WtPlanBuild {
    $form = $script:form
    if ($null -eq $form.Plan) { return }
    Initialize-WtPlanTab 'steps'
    while ($form.Building -and $form.Built -lt $form.Plan.steps.Count) { Add-WtPlanNextStep }
    $form.Building = $false
}
# 그 이름의 칸. 아직 만들지 않은 탭이나 단계면 만든다. 없으면 $null
function Get-WtPlanCell([string]$Key) {
    $form = $script:form
    if (-not $Key -or $null -eq $form.Plan) { return }
    $cell = $null
    if ($form.Cells.TryGetValue($Key, [ref]$cell)) { return $cell }
    $tab = (Get-WtPlanPlaceOf $Key).Tab
    Initialize-WtPlanTab $tab
    if ($tab -ceq 'steps') { Complete-WtPlanBuild }
    if ($form.Cells.TryGetValue($Key, [ref]$cell)) { $cell }
}

# ---- 칸 그리기
# 글 상자에 보일 글: 저장한 글의 {단계:id}를 {n단계}로 바꾼 것. 날짜와 시각은 못 읽은 원문이 있으면 그 글
function Get-WtPlanBoxText($Cell) {
    $form = $script:form
    if ($Cell.Kind -in 'date', 'time' -and $form.Raw.ContainsKey($Cell.Key)) { return [string]$form.Raw[$Cell.Key] }
    $value = Get-WtPlanValueAt $form.Plan $Cell.Key
    if ($Cell.Kind -eq 'lines') { $value = @($value | ForEach-Object { [string]$_.text }) -join "`n" }
    if ($Cell.Tokens -and $value.Contains('{단계:')) { return (ConvertTo-WtWorkplanEdit -Plan $form.Plan -Text $value).Text }
    [string]$value
}
# 칸을 지금 계획서에 맞춘다. 열린 칸은 건드리지 않는다
function Update-WtPlanCell($Cell) {
    $form = $script:form
    if ($form.Edit -and [object]::ReferenceEquals($form.Edit.Cell, $Cell)) { return }
    switch ($Cell.Kind) {
        'phase' { return }
        'choice' {
            $value = Get-WtPlanValueAt $form.Plan $Cell.Key
            foreach ($button in $Cell.Choice) { $button.IsChecked = $button.Tag.Value -ceq $value; $button.IsEnabled = -not $form.ReadOnly }
            Update-WtPlanHidden
            return
        }
        { $_ -in 'many', 'lines' } { Update-WtPlanView $Cell; return }
    }
    $text = Get-WtPlanBoxText $Cell
    $Cell.HasRef = $Cell.Tokens -and $text.Contains('단계}')
    $Cell.HasDate = $false
    if ($Cell.Box.IsReadOnly -ne $form.ReadOnly) { $Cell.Box.IsReadOnly = $form.ReadOnly }
    if ($Cell.Box.Text.Replace("`r`n", "`n") -cne $text) { Set-WtPlanBoxText $Cell.Box $text }
    if ($Cell.Weekday) { Update-WtPlanWeekday $Cell }
    if ($Cell.Kind -in 'date', 'time') { Update-WtPlanBoxError $Cell } else { $Cell.Box.ToolTip = if ($text.Length -gt 8) { $text } else { $null } }   # 칸보다 길 때만 열린다
    if ($Cell.Key -ceq 'kindText') { Update-WtPlanHidden }
    Request-WtPlanMarks $Cell
}
# 코드가 글을 넣는다: 사용자가 친 것이 아니고, 칸 안의 실행 취소도 비운다(앞 글로 돌아가지 않게)
function Set-WtPlanBoxText($Box, [string]$Text) {
    $form = $script:form
    $form.Filling = $true
    try { $Box.IsUndoEnabled = $false; $Box.Text = $Text.Replace("`n", "`r`n"); $Box.IsUndoEnabled = $true } finally { $form.Filling = $false }
    $form.Draws++
}

# 여러 줄 칸의 보는 모양. 명령 줄은 옅은 바탕에 코드 글꼴이고 자리표는 값으로 보인다
function Get-WtPlanStoredLines($Cell) {
    $value = Get-WtPlanValueAt $script:form.Plan $Cell.Key
    if ($Cell.Kind -eq 'lines') { return , @($value | ForEach-Object { [string]$_.text }) }
    , ([string]$value).Split("`n")
}
function Update-WtPlanView($Cell) {
    $form = $script:form
    $Cell.View.Focusable = -not $form.ReadOnly
    $lines = Get-WtPlanStoredLines $Cell
    $text = $lines -join "`n"
    $source = if ($Cell.Kind -eq 'lines') { Get-WtPlanValueAt $form.Plan $Cell.Key }
    $Cell.HasRef = $text.Contains('{단계:')
    $Cell.HasDate = $text.Contains('일}') -or $text.Contains('일8}') -or $text.Contains('년}') -or $text.Contains('{요일}')
    # 보이는 글이 바뀌었는지 가려내는 표식: 저장한 글, 자리표의 값, 명령 표시, 오류와 찾은 자리
    $sign = $text
    if ($Cell.HasDate) { $sign += "|$($form.Plan.schedule.startDate),$($form.Plan.schedule.endDate),$($form.Plan.schedule.preDate)" }
    if ($Cell.HasRef) { foreach ($match in $script:stepRef.Matches($text)) { $id = $match.Groups[1].Value; $sign += "|$(if ($form.Numbers.ContainsKey($id)) { $form.Numbers[$id] } else { '-' })" } }
    foreach ($line in $source) { if ($line.command -is [bool]) { $sign += "|$($line.text.Length)$($line.command)" } }
    foreach ($range in @($form.Bad[$Cell.Key]) + @($form.Found[$Cell.Key])) { if ($range) { $sign += "|$($range -join ':')" } }
    if ($Cell.Sign -ceq $sign) { return }
    $Cell.Sign = $sign
    $form.Draws++
    if (-not $text.Length) {
        $hint = [Windows.Controls.TextBlock]::new(); $hint.Style = $script:styles['Plan.Empty']; $hint.Text = $Cell.Hint
        $Cell.View.Content = $hint
        return
    }
    $panel = [Windows.Controls.StackPanel]::new()
    $block = $null; $mode = ''
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $want = if ($Cell.Kind -eq 'lines' -and (Test-WtPlanCommandLine $source[$i] $lines[$i])) { 'Plan.Code' } else { 'Plan.Text' }
        if ($want -cne $mode) {
            $mode = $want
            $block = [Windows.Controls.TextBlock]::new(); $block.Style = $script:styles[$want]
            if ($want -ceq 'Plan.Code') { $box = [Windows.Controls.Border]::new(); $box.Style = $script:styles['Plan.Command']; $box.Child = $block; [void]$panel.Children.Add($box) } else { [void]$panel.Children.Add($block) }
        } else { [void]$block.Inlines.Add([Windows.Documents.LineBreak]::new()) }
        Add-WtPlanRuns $block $lines[$i] $Cell $i
    }
    $Cell.View.Content = $panel
}
# 한 줄의 글 조각을 넣는다. 조각(Run)의 Tag = 줄, 저장한 글에서의 시작, 길이, 종류 (누른 자리를 커서로 잇는 데 쓴다)
function Add-WtPlanRuns($Block, [string]$Text, $Cell, [int]$Line) {
    $form = $script:form
    $marks = @(foreach ($range in $form.Bad[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), 'Plan.Run.Bad') } })
    $marks += @(foreach ($range in $form.Found[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), $(if ($range[3]) { 'Plan.Run.FoundNow' } else { 'Plan.Run.Found' })) } })
    $pieces = if ($Text.Contains('{') -or $Text.Contains('[')) { Split-WtWorkplanText $Text $form.Plan $form.Numbers } else { [pscustomobject]@{ Kind = 'text'; Text = $Text; Raw = $Text } }
    $at = 0
    foreach ($piece in $pieces) {
        $end = $at + $piece.Raw.Length
        if ($piece.Kind -cnotin 'text', 'blank') {
            $run = [Windows.Documents.Run]::new($piece.Text)
            $run.Style = $script:styles[$(switch ($piece.Kind) { 'site' { 'Plan.Run.Site' } 'missing' { 'Plan.Run.Bad' } default { 'Plan.Run.Chip' } })]
            $run.Tag = @($Line, $at, $piece.Raw.Length, $piece.Kind)
            [void]$Block.Inlines.Add($run)
        } else {
            $from = $at
            if ($from -eq $end) { $run = [Windows.Documents.Run]::new(''); $run.Tag = @($Line, 0, 0, 'text'); [void]$Block.Inlines.Add($run) }
            while ($from -lt $end) {
                # 다음 경계까지가 한 조각이다. 뒤의 것이 앞의 것을 덮는다(오류 → 찾은 자리)
                $to = $end; $style = if ($piece.Kind -ceq 'blank') { 'Plan.Run.Blank' } else { '' }
                foreach ($mark in $marks) {
                    if ($mark[1] -le $from -or $mark[0] -ge $end) { continue }
                    if ($mark[0] -gt $from) { $to = [Math]::Min($to, $mark[0]); continue }
                    $style = $mark[2]; $to = [Math]::Min($to, $mark[1])
                }
                $run = [Windows.Documents.Run]::new($Text.Substring($from, $to - $from))
                if ($style) { $run.Style = $script:styles[$style] }
                $run.Tag = if ($piece.Kind -ceq 'blank') { @($Line, $at, $piece.Raw.Length, 'blank') } else { @($Line, $from, ($to - $from), 'text') }
                [void]$Block.Inlines.Add($run)
                $from = $to
            }
        }
        $at = $end
    }
}

# ---- 날짜와 시각
function Get-WtPlanAnchor([string]$Key) { if ($Key -cne 'schedule/startDate') { $script:form.Plan.schedule.startDate } }
function Read-WtPlanWhen($Cell, [string]$Text, [datetime]$Today = (Get-WtPlanFormToday)) {
    if ($Cell.Kind -eq 'date') {
        $read = ConvertFrom-WtWorkplanDateInput $Text $Today (Get-WtPlanAnchor $Cell.Key)
        return @{ Empty = $read.Empty; Value = $(if ($null -ne $read.Date) { ConvertTo-WtDateText $read.Date }); Shaped = $read.Shaped; Date = $read.Date }
    }
    $clean = $Text.Trim()
    @{ Empty = -not $clean.Length; Value = $(if ($clean.Length) { ConvertFrom-WtWorkplanTimeInput $clean }); Shaped = $false; Date = $null }
}
# 못 읽은 이유
function Get-WtPlanWhenProblem($Cell, [string]$Text) {
    if ($Cell.Kind -eq 'time') { return '시각은 09:00처럼 입력하세요.' }
    if ((ConvertFrom-WtWorkplanDateInput $Text (Get-WtPlanFormToday)).Shaped) { '없는 날짜입니다.' } else { '날짜가 아닙니다. 예: 2026-12-29' }
}
function Update-WtPlanWeekday($Cell) {
    $day = (Read-WtPlanWhen $Cell $Cell.Box.Text).Date
    $Cell.Weekday.Text = if ($null -ne $day) { "($(Format-WtDate $day 'ddd'))" } else { '' }
}
# 못 읽은 글이나 앞뒤가 맞지 않는 값이면 칸의 선을 오류 색으로 하고 이유를 툴팁에 둔다
function Update-WtPlanBoxError($Cell, [string]$Problem = '') {
    $form = $script:form
    if (-not $Problem) { $Problem = if ($form.Raw.ContainsKey($Cell.Key)) { Get-WtPlanWhenProblem $Cell $form.Raw[$Cell.Key] } else { [string]$form.Wrong[$Cell.Key] } }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Cell.Box, $(if ($Problem) { '오류' } else { '' }))
    $Cell.Box.ToolTip = if ($Problem) { $Problem } else { $null }
}

# ---- 확인과 찾기의 표시
# 오류인 자리(지난 계획서 날짜, 없는 단계, 틀린 요일)를 오류 바탕으로, 틀린 일시 칸은 오류 선으로, 다른 탭의 오류는 탭의 점으로 보인다
function Set-WtPlanFormIssues([object[]]$Issues) {
    $form = $script:form
    if (-not $form.Plan) { return }
    $bad = @{}; $wrong = @{}; $errors = @{ info = $form.Raw.Count; steps = 0; impact = 0; extra = 0 }
    foreach ($issue in $Issues) {
        if ($issue.Level -cne 'error') { continue }
        $errors[[string]$issue.Tab]++
        if ($issue.Section -ceq 'extra') { $errors['extra']++ }
        if ($null -eq $issue.Start) { if (Get-WtPlanValueAt $form.Plan $issue.Key) { $wrong[[string]$issue.Key] = [string]$issue.Text }; continue }
        if ($issue.Length -le 0) { continue }
        if (-not $bad.ContainsKey($issue.Key)) { $bad[$issue.Key] = [Collections.Generic.List[object]]::new() }
        $bad[$issue.Key].Add(@([int]$issue.Line, [int]$issue.Start, [int]$issue.Length))
    }
    foreach ($key in @($bad.Keys)) { $bad[$key] = @($bad[$key] | Sort-Object { $_[0] }, { $_[1] }) }
    $old = @($form.Bad.Keys) + @($form.Wrong.Keys)
    $form.Bad = $bad; $form.Wrong = $wrong; $form.Errors = $errors
    foreach ($key in @($old + @($bad.Keys) + @($wrong.Keys) | Sort-Object -Unique)) { $cell = $null; if ($form.Cells.TryGetValue($key, [ref]$cell)) { Update-WtPlanCell $cell } }
    Update-WtPlanTabDots
    Update-WtPlanFold
}
# 보고 있지 않은 탭에 오류가 있으면 점을 둔다
function Update-WtPlanTabDots {
    $form = $script:form
    foreach ($id in $script:tabNames.Keys) {
        $count = [int]$form.Errors[$id]
        $shown = $form.Plan -and $count -and $form.Tab -cne $id
        $form.Tabs[$id].Dot.Visibility = if ($shown) { 'Visible' } else { 'Collapsed' }
        $form.Tabs[$id].Button.ToolTip = if ($shown) { "오류 ${count}건" } else { $null }
        [Windows.Automation.AutomationProperties]::SetName($form.Tabs[$id].Button, "$($script:tabNames[$id])$(if ($shown) { ", 오류 ${count}건" })")
    }
}

# 찾은 자리(WorkplanData의 Find-WtWorkplanText, 화면 순서)를 칠한다. $At: 지금 자리(-1이면 없음)
function Set-WtPlanFormFound([object[]]$Hits, [int]$At) {
    $form = $script:form
    $found = @{}
    for ($i = 0; $i -lt $Hits.Count; $i++) {
        $hit = $Hits[$i]
        if (-not $found.ContainsKey($hit.Key)) { $found[$hit.Key] = [Collections.Generic.List[object]]::new() }
        $list = $found[$hit.Key]
        $last = $null
        if ($list.Count) { $last = $list[$list.Count - 1] }
        # 맞붙은 자리는 하나로 칠한다(글자 하나씩 찾으면 조각이 너무 많다)
        if ($i -ne $At -and $last -and -not $last[3] -and $last[0] -eq $hit.Line -and $last[1] + $last[2] -eq $hit.Start) { $last[2] += $hit.Length; continue }
        $list.Add(@([int]$hit.Line, [int]$hit.Start, [int]$hit.Length, ($i -eq $At)))
    }
    $keys = @(@($form.Found.Keys) + @($found.Keys) | Sort-Object -Unique)
    $form.Found = $found
    foreach ($key in $keys) {
        $cell = $null
        if (-not $form.Cells.TryGetValue($key, [ref]$cell)) { continue }
        switch ($cell.Kind) {
            { $_ -in 'choice', 'phase' } {
                $style = if (-not $found.ContainsKey($key)) { '' } elseif (@($found[$key] | Where-Object { $_[3] }).Count) { 'Doc.FoundNow' } else { 'Doc.Found' }
                $part = if ($cell.Kind -eq 'phase') { [Windows.Controls.Control]::BackgroundProperty } else { [Windows.Controls.Border]::BackgroundProperty }
                if ($style) { $cell.Root.SetResourceReference($part, $style) } else { $cell.Root.ClearValue($part) }
            }
            { $_ -in 'many', 'lines' } { Update-WtPlanCell $cell }
            default { Request-WtPlanMarks $cell }
        }
    }
}

# ---- 글 뒤의 바탕(Marks): 자리표, 빈칸, 오류, 찾은 자리, 고치는 상세 내용의 명령 줄
# 글이 바뀐 뒤 같은 그리기에서 맞춘다. 보이지 않는 탭의 칸은 그 탭을 볼 때 그린다
function Request-WtPlanMarks($Cell) {
    $form = $script:form
    if ($Cell) {
        if (-not $Cell.Box) { return }
        $text = $Cell.Box.Text
        if (-not $Cell.Marked -and -not $form.Bad.ContainsKey($Cell.Key) -and -not $form.Found.ContainsKey($Cell.Key) -and $Cell.Kind -ne 'lines' -and -not ($Cell.Tokens -and ($text.Contains('{') -or $text.Contains('[')))) { return }
        [void]$form.MarkWait.Add($Cell.Key)
    }
    if ($form.MarksAsked -or -not $form.MarkWait.Count) { return }
    $form.MarksAsked = $true
    # 조합 중에는 배치를 재촉하지 않고 배치가 끝난 뒤에 잰다
    $priority = if ($form.Edit -and $form.Edit.Composing) { [Windows.Threading.DispatcherPriority]::Loaded } else { [Windows.Threading.DispatcherPriority]::DataBind }
    [void]$form.Root.Dispatcher.BeginInvoke($priority, [Action]{ Complete-WtPlanMarks })
}
function Complete-WtPlanMarks {
    $form = $script:form
    $form.MarksAsked = $false
    if (-not $form.Root.IsVisible -or -not $form.Plan) { return }
    if (-not ($form.Edit -and $form.Edit.Composing)) { $form.Root.UpdateLayout() }
    foreach ($key in @($form.MarkWait)) {
        $cell = $null
        if (-not $form.Cells.TryGetValue($key, [ref]$cell) -or -not $cell.Box) { [void]$form.MarkWait.Remove($key); continue }
        if (-not $cell.Box.IsVisible) { continue }
        [void]$form.MarkWait.Remove($key)
        Update-WtPlanMarks $cell
    }
}
function Update-WtPlanMarks($Cell) {
    $form = $script:form
    $box = $Cell.Box
    if (-not $Cell.Marks) { $Cell.Marks = $box.Template.FindName('Marks', $box) }
    $canvas = $Cell.Marks
    if (-not $canvas) { return }
    $session = if ($form.Edit -and [object]::ReferenceEquals($form.Edit.Cell, $Cell)) { $form.Edit }
    $text = $box.Text
    $ranges = [Collections.Generic.List[object]]::new()
    $used = 0
    try {
        if ($Cell.Kind -eq 'lines' -and $session) { $used = Update-WtPlanCommandMarks $session $canvas }
        if ($Cell.Tokens -and ($text.Contains('{') -or $text.Contains('['))) {
            $edit = if ($session -and $session.Edit) { $session.Edit } else { [pscustomobject]@{ Ids = $form.Ids } }
            foreach ($token in (Find-WtWorkplanEditTokens $edit $text)) {
                $ranges.Add(@($token.Start, $token.Length, $(switch ($token.Kind) { 'blank' { 'Plan.Mark.Blank' } 'site' { 'Plan.Mark.Site' } 'missing' { 'Plan.Mark.Bad' } default { 'Plan.Mark.Chip' } })))
            }
        }
        # 오류와 찾은 자리는 저장한 글의 자리다. 치는 동안에는 자리가 어긋나므로 그리지 않는다
        if (-not $session -or -not $session.Touched) {
            foreach ($range in $form.Bad[$Cell.Key]) { $from = Get-WtPlanBoxIndex $Cell $range[0] $range[1]; $ranges.Add(@($from, ((Get-WtPlanBoxIndex $Cell $range[0] ($range[1] + $range[2]) -After) - $from), 'Plan.Mark.Bad')) }
            foreach ($range in $form.Found[$Cell.Key]) { $from = Get-WtPlanBoxIndex $Cell $range[0] $range[1]; $ranges.Add(@($from, ((Get-WtPlanBoxIndex $Cell $range[0] ($range[1] + $range[2]) -After) - $from), $(if ($range[3]) { 'Plan.Mark.FoundNow' } else { 'Plan.Mark.Found' }))) }
        }
        foreach ($range in $ranges) {
            # 줄 끝에서 나뉘면 나뉜 줄마다 하나씩 그린다
            $from = $range[0]; $end = $range[0] + $range[1]
            while ($from -lt $end) {
                $line = $box.GetLineIndexFromCharacterIndex($from)
                $stop = [Math]::Min($end, $box.GetCharacterIndexFromLineIndex($line) + $box.GetLineLength($line))
                if ($stop -le $from) { break }
                $left = $box.GetRectFromCharacterIndex($from)
                $right = $box.GetRectFromCharacterIndex($stop - 1, $true)
                if ($left.IsEmpty -or $right.IsEmpty) { $used = 0; $ranges.Clear(); break }
                # 옆으로 밀린 한 줄 칸에서는 칸 밖으로 나간 만큼 그리지 않는다
                $x = [Math]::Max(2, $left.X - 1)
                $wide = [Math]::Min($box.ActualWidth - 2, $right.X + 1) - $x
                if ($wide -gt 0) { Set-WtPlanMark $canvas $used $range[2] $x $left.Y $wide $left.Height; $used++ }
                $from = $stop
            }
            if (-not $ranges.Count) { break }
        }
    } catch { $used = 0 }
    if ($used -lt $canvas.Children.Count) { $canvas.Children.RemoveRange($used, $canvas.Children.Count - $used) }
    $Cell.Marked = $used -gt 0
}
function Set-WtPlanMark($Canvas, [int]$Index, [string]$Style, [double]$X, [double]$Y, [double]$Width, [double]$Height) {
    $mark = if ($Index -lt $Canvas.Children.Count) { $Canvas.Children[$Index] } else { $fresh = [Windows.Controls.Border]::new(); [void]$Canvas.Children.Add($fresh); $fresh }
    $mark.Style = $script:styles[$Style]
    $mark.Width = $Width; $mark.Height = $Height
    [Windows.Controls.Canvas]::SetLeft($mark, $X); [Windows.Controls.Canvas]::SetTop($mark, $Y)
}
# 고치는 상세 내용: 이어진 명령 줄마다 옅은 바탕 하나. 그린 수를 돌려준다
function Update-WtPlanCommandMarks($Session, $Canvas) {
    $box = $Session.Box
    $used = 0; $at = 0; $top = -1.0; $bottom = 0.0; $index = 0
    foreach ($line in $box.Text.Split("`n")) {
        $clean = $line.TrimEnd("`r")
        $isCommand = Test-WtPlanSessionCommand $Session $index $clean
        if ($isCommand) {
            $head = $box.GetRectFromCharacterIndex($at); $tail = $box.GetRectFromCharacterIndex($at + $clean.Length)
            if (-not $head.IsEmpty -and -not $tail.IsEmpty) { if ($top -lt 0) { $top = $head.Y }; $bottom = $tail.Bottom }
        } elseif ($top -ge 0) { Set-WtPlanMark $Canvas $used 'Plan.Mark.Command' 4 $top ([Math]::Max(0, $box.ActualWidth - 8)) ($bottom - $top); $used++; $top = -1.0 }
        $at += $line.Length + 1; $index++
    }
    if ($top -ge 0) { Set-WtPlanMark $Canvas $used 'Plan.Mark.Command' 4 $top ([Math]::Max(0, $box.ActualWidth - 8)) ($bottom - $top); $used++ }
    $used
}
# 고치는 글의 한 줄이 명령인지: 그 줄에 든 표시, 없으면 자리표를 뺀 글로 가린다
function Test-WtPlanSessionCommand($Session, [int]$Index, [string]$Text) {
    $source = if ($Index -lt $Session.Objects.Count) { $Session.Objects[$Index] }
    Test-WtPlanCommandLine $source $(if ($Text.Contains('{')) { $script:draftRef.Replace($Text, ' ') } else { $Text })
}

# ---- 글의 자리
# 저장한 글에서의 자리(줄, 글자) → 글 상자에서의 자리
function Get-WtPlanBoxIndex($Cell, [int]$Line, [int]$Offset, [switch]$After) {
    $stored = if ($Cell.Kind -in 'date', 'time') { , $Cell.Box.Text } else { Get-WtPlanStoredLines $Cell }
    $shown = $Cell.Box.Text -split "`r`n"
    $row = [Math]::Max(0, [Math]::Min($Line, $shown.Count - 1))
    $index = 0
    for ($i = 0; $i -lt $row; $i++) { $index += $shown[$i].Length + 2 }
    $inLine = if ($row -lt $stored.Count -and $Cell.Tokens) { ConvertTo-WtWorkplanEditOffset $stored[$row] $Offset $script:form.Numbers -After:$After } else { $Offset }
    $index + [Math]::Max(0, [Math]::Min($inLine, $shown[$row].Length))
}
# 보는 칸에서 누른 자리 → @{ Line; Offset(저장한 글에서의 자리); Kind, Start, Length(누른 조각); Over }. 글이 없으면 $null
function Get-WtPlanHit($Cell, [Windows.Point]$Point) {
    if ($Cell.View.Content -isnot [Windows.Controls.Panel]) { return }
    $best = $null; $bestGap = [double]::PositiveInfinity
    foreach ($child in $Cell.View.Content.Children) {
        $block = if ($child -is [Windows.Controls.Border]) { $child.Child } else { $child }
        try { $at = $Cell.View.TranslatePoint($Point, $block) } catch { return }
        $gap = if ($at.Y -lt 0) { - $at.Y } elseif ($at.Y -gt $block.ActualHeight) { $at.Y - $block.ActualHeight } else { 0 }
        if ($gap -lt $bestGap) { $best = @{ Block = $block; Point = $at }; $bestGap = $gap }
    }
    if (-not $best) { return }
    try { $pointer = $best.Block.GetPositionFromPoint($best.Point, $true) } catch { return }
    if ($null -eq $pointer) { return }
    $run = $pointer.Parent -as [Windows.Documents.Run]
    $inRun = 0
    if ($run) { $inRun = $run.ContentStart.GetOffsetToPosition($pointer) }
    else {
        $run = $pointer.GetAdjacentElement('Backward') -as [Windows.Documents.Run]
        if ($run) { $inRun = $run.Text.Length } else { $run = $pointer.GetAdjacentElement('Forward') -as [Windows.Documents.Run] }
    }
    if (-not $run -or -not $run.Tag) { return }
    $line, $start, $length, $kind = $run.Tag
    $offset = if ($kind -eq 'text') { $start + [Math]::Min($inRun, $length) } elseif ($inRun * 2 -gt $run.Text.Length) { $start + $length } else { $start }
    @{ Line = $line; Offset = $offset; Kind = $kind; Start = $start; Length = $length; Over = $null -ne $best.Block.GetPositionFromPoint($best.Point, $false) }
}

# ---- 요소 찾기
function Get-WtPlanParent($Node) {
    $parent = if ($Node -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($Node) }
    if (-not $parent -and $Node -is [Windows.DependencyObject]) { $parent = [Windows.LogicalTreeHelper]::GetParent($Node) }
    $parent
}
# 요소가 든 단계의 id. 단계 밖이면 ''
function Find-WtPlanStepId($Element) {
    $node = $Element
    while ($node) {
        if ($node -is [Windows.Controls.Border] -and $node.Tag -is [hashtable] -and $node.Tag.ContainsKey('Phase')) { return [string]$node.Tag.Id }
        $node = Get-WtPlanParent $node
    }
    ''
}
# 요소가 든 칸(글 상자, 보는 단추). 없으면 $null
function Find-WtPlanCell($Element) {
    $node = $Element
    while ($node) {
        if (($node -is [Windows.Controls.TextBox] -or $node -is [Windows.Controls.Button]) -and $node.Tag -is [hashtable]) {
            if ($node.Tag.ContainsKey('Kind')) { return $node.Tag }
            if ($node.Tag.ContainsKey('Cell') -and $node.Tag.ContainsKey('Box')) { return $node.Tag.Cell }
        }
        $node = Get-WtPlanParent $node
    }
}
# 글 상자 → 그 칸의 열린 세션. 아직 치지 않은 한 줄 칸이면 $null. 여러 줄 칸의 글 상자는 세션을 직접 든다(닫힌 뒤에 온 글도 가려낸다)
function Get-WtPlanBoxSession($Box) {
    if ($Box -isnot [Windows.Controls.TextBox] -or $Box.Tag -isnot [hashtable]) { return }
    if ($Box.Tag.ContainsKey('Box') -and $Box.Tag.ContainsKey('Cell')) { return $Box.Tag }
    $edit = $script:form.Edit
    if ($edit -and [object]::ReferenceEquals($edit.Box, $Box)) { $edit }
}
function Test-WtPlanOwnBox($Element) { $Element -is [Windows.Controls.TextBox] -and $Element.Tag -is [hashtable] -and ($Element.Tag.ContainsKey('Kind') -or $Element.Tag.ContainsKey('Cell')) }

function Set-WtPlanCurrent([string]$Id) {
    $form = $script:form
    if ($form.Current -ceq $Id) { return }
    foreach ($pair in @($form.Current, 'Collapsed'), @($Id, 'Visible')) { if ($pair[0] -and $form.Rows.ContainsKey($pair[0])) { $form.Rows[$pair[0]].Mark.Visibility = $pair[1] } }
    $form.Current = $Id
    if ($Id -and $form.Rows.ContainsKey($Id)) { Initialize-WtPlanOps $form.Rows[$Id] }
    Invoke-WtPlanOn 'Step' $Id
}
# 단계 추가 단추: 고른 단계 바로 아래, 없으면 맨 뒤
function Add-WtPlanStepHere {
    $form = $script:form
    if ($form.ReadOnly -or -not $form.Plan) { return }
    Invoke-WtPlanOn 'Act' 'insert', $(if ($form.Current -and $form.Numbers.ContainsKey($form.Current)) { @{ After = $form.Current } } else { $form.Plan.steps.Count })
}

# ---- 가기
<#
그 칸으로 간다. 확인 줄, 단계 목차, 찾기, 실행 취소, 끝내기 묻기가 모두 이 함수를 쓴다.
탭 전환 → 접힌 확장 항목 펼침 → 스크롤 → 칸을 열고 그 자리의 글을 고른다. 갔으면 $true
  -At: @{ Line; Offset; Select } 저장한 글의 자리(Select만큼 고름), 'all' 모두 고름, 없으면 글 끝에 커서
  -Look: 보이게만 하고 포커스는 그대로 둔다 (찾기)
#>
function Show-WtPlanTarget([string]$Key, $At, [switch]$Look) {
    $form = $script:form
    if ($null -eq $form.Plan) { return $false }
    # 행이 없는 표를 가리키면 그 표의 추가 단추로 간다
    if ($script:tables.Contains($Key)) {
        Show-WtPlanTab $script:tables[$Key].Tab
        if ($Key -ceq 'custom' -and -not $form.FoldOpen) { Set-WtPlanFold $true }
        Show-WtPlanElement $form.Tables[$Key].Add
        if (-not $Look) { [void]$form.Tables[$Key].Add.Focus() }
        return $true
    }
    $cell = Get-WtPlanCell $Key
    if (-not $cell) { return $false }
    if (-not $Look -and -not $form.ReadOnly) { return Open-WtPlanCell $Key -At $At }
    Show-WtPlanPlace $cell $At
    if (-not $Look) { $element = if ($cell.Box) { $cell.Box } elseif ($cell.View) { $cell.View }; if ($element) { [void]$element.Focus() } }
    $true
}
# 그 칸이 보이게: 탭을 바꾸고, 접힌 확장 항목을 펼치고, 스크롤한다
function Show-WtPlanPlace($Cell, $At) {
    $form = $script:form
    $place = Get-WtPlanPlaceOf $Cell.Key
    Show-WtPlanTab $place.Tab
    if ($place.Extra -and -not $form.FoldOpen) { Set-WtPlanFold $true }
    if ($Cell.Step) { Set-WtPlanCurrent $Cell.Step }
    $element = $Cell.Root
    $range = $null
    if ($Cell.View -and -not $Cell.Box -and $At -is [hashtable]) {
        # 긴 상세 내용은 그 줄이 보이게 한다
        $form.Root.UpdateLayout()
        $range = Get-WtPlanRunRect $Cell ([int]$At.Line) ([int]$At.Offset)
    }
    Show-WtPlanElement $element $range
}
# 보는 칸에서 저장한 글의 그 자리가 놓인 네모(칸 기준)
function Get-WtPlanRunRect($Cell, [int]$Line, [int]$Offset) {
    if ($Cell.View.Content -isnot [Windows.Controls.Panel]) { return }
    foreach ($child in $Cell.View.Content.Children) {
        $block = if ($child -is [Windows.Controls.Border]) { $child.Child } else { $child }
        foreach ($run in $block.Inlines) {
            if ($run -isnot [Windows.Documents.Run] -or $run.Tag[0] -ne $Line -or $Offset -ge $run.Tag[1] + [Math]::Max(1, $run.Tag[2])) { continue }
            $rect = $run.ContentStart.GetCharacterRect('Forward')
            if ($rect.IsEmpty) { return }
            return [Windows.Rect]::new($block.TranslatePoint($rect.TopLeft, $Cell.Root), $rect.Size)
        }
    }
}
# 스크롤: 이미 다 보이면 그대로 두고, 아니면 위에서 3분의 1쯤에 둔다. 아래는 알림 줄(Room)에 가리지 않게 한다
function Show-WtPlanElement($Element, $Rect) {
    $form = $script:form
    $scroll = $form.Tabs[$form.Tab].Scroll
    $scroll.UpdateLayout()
    try { $top = $Element.TranslatePoint([Windows.Point]::new(0, 0), $scroll).Y } catch { return }
    $height = $Element.ActualHeight
    if ($Rect) { $top += $Rect.Y; $height = $Rect.Height }
    $view = $scroll.ViewportHeight
    if ($view -le 0 -or ($top -ge 8 -and $top + $height -le $view - $form.Room - 8)) { return }
    $scroll.ScrollToVerticalOffset($scroll.VerticalOffset + $top - $(if ($height -gt $view - 60) { 12 } else { ($view - $height) / 3 }))
    $scroll.UpdateLayout()
}
# 단계로 간다: 제목 칸에 포커스를 둔다(-NoFocus면 보이기만)
function Show-WtPlanStep([string]$Id, [switch]$NoFocus) {
    if (-not (Get-WtPlanCell "steps/$Id/title")) { return }
    if ($NoFocus) { Show-WtPlanPlace $script:form.Cells["steps/$Id/title"] } else { [void](Show-WtPlanTarget "steps/$Id/title") }
}

# ---- 칸 열기, 닫기
<#
칸을 연다. 열려 있던 칸은 먼저 닫는다. 열었으면 $true
  -At: @{ Line; Offset } 저장한 글에서의 자리에 커서, @{ Line; Offset; Select } 그만큼 고름, 'all' 모두 고름, 없으면 글 끝
#>
function Open-WtPlanCell([string]$Key, $At, [switch]$NoFocus) {
    $form = $script:form
    if ($null -eq $form.Plan -or $form.ReadOnly) { return $false }
    if ($form.Edit) {
        # 이미 열려 있으면 그대로 두고, 커서를 둘 자리를 주었을 때만 닫고 다시 연다
        if ($form.Edit.Cell.Key -ceq $Key -and $null -eq $At) { Show-WtPlanPlace $form.Edit.Cell; if (-not $NoFocus) { [void]$form.Edit.Box.Focus() }; return $true }
        Close-WtPlanCell
    }
    $cell = Get-WtPlanCell $Key
    if (-not $cell) { return $false }
    if ($Key -ceq 'kindText' -or $Key -ceq 'extra/downtimeText') { if ($cell.Root.Visibility -ne 'Visible') { return $false } }
    Show-WtPlanPlace $cell $At
    switch ($cell.Kind) {
        'phase' { return $cell.Button.Focus() }
        'choice' { $target = @($cell.Choice | Where-Object IsChecked)[0]; if (-not $target) { $target = $cell.Choice[0] }; return $target.Focus() }
        { $_ -in 'many', 'lines' } {
            $box = Get-WtPlanEditor $cell.Kind
            Set-WtPlanCellBox $cell $box
            [Windows.Automation.AutomationProperties]::SetName($box, [Windows.Automation.AutomationProperties]::GetName($cell.View))
            Set-WtPlanBoxText $box (Get-WtPlanBoxText $cell)
            $session = Start-WtPlanSession $cell $box
            $box.Tag = $session
            $cell.Slot.Child = $box
            Set-WtPlanBoxCaret $cell $At
            if (-not $NoFocus) {
                if (-not $box.IsVisible) { $form.Root.UpdateLayout() }   # 화면이 막 보이게 된 때는 배치해야 포커스를 받는다
                [void]$box.Focus()
            }
            Request-WtPlanMarks $cell
            Request-WtPlanCaret $session
            Request-WtPlanEditor
            Update-WtPlanCommandState
            return $true
        }
    }
    if (-not $NoFocus) { if (-not $cell.Box.IsVisible) { $form.Root.UpdateLayout() }; [void]$cell.Box.Focus() }
    Set-WtPlanBoxCaret $cell $At
    $true
}
# 다음에 열 글 상자를 미리 만들어 둔다. 입력기는 글 상자가 배치된 뒤에야 붙어서, 연 때 만들면 Tab 뒤 바로 친 한글의 첫 글자가 빠진다
function Request-WtPlanEditor {
    $form = $script:form
    if ($form.SpareAsked -or $form.Spares.Count -eq 2) { return }
    $form.SpareAsked = $true
    [void]$form.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ContextIdle, [Action]{
            $form = $script:form
            $form.SpareAsked = $false
            foreach ($kind in 'many', 'lines') { if (-not $form.Spares.ContainsKey($kind)) { $form.Spares[$kind] = New-WtPlanEditor $kind; [void]$form.SpareHost.Children.Add($form.Spares[$kind]) } }
        })
}
function New-WtPlanEditor([string]$Kind) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box $(if ($Kind -eq 'lines') { 'Plan.Area.Step' } else { 'Plan.Area' })
    # 닫으면 화면에서 떨어져 맨 위 처리기에 닿지 않는다. 그 뒤에 확정된 조합 글은 여기서 받는다
    $box.Add_TextChanged({ param($s, $e) if ($s.Tag -is [hashtable] -and $s.Tag.Closed) { Invoke-WtPlanBoxChanged $s $e } })
    $box
}
function Get-WtPlanEditor([string]$Kind) {
    $form = $script:form
    $spare = $form.Spares[$Kind]
    if (-not $spare) { return New-WtPlanEditor $Kind }
    [void]$form.Spares.Remove($Kind)
    $form.SpareHost.Children.Remove($spare)
    $spare
}

# 세션: 칸을 고치는 동안 드는 것. Base 처음 글의 값, Opened 되돌릴 값(합치기 전에는 Base와 같다), Last 계획서에 마지막으로 넣은 값
function Start-WtPlanSession($Cell, $Box) {
    $form = $script:form
    $value = Get-WtPlanValueAt $form.Plan $Cell.Key
    $session = @{ Cell = $Cell; Box = $Box; Edit = $null; Objects = @(); Before = $Box.Text; Base = $value; Opened = $value; Last = $value; OpenedText = (Get-WtPlanBoxText $Cell).Replace("`n", "`r`n")
        Composing = $false; Refilter = $false; Renumber = $false; Renumbering = $false; Canceled = $false; Picking = $false; Touched = $false; Closing = $false; Closed = $false; Final = $null
        Today = (Get-WtPlanFormToday).Date; TypedAt = 0L; Dismissed = -1; CaretQueued = $false; CaretCall = $false }
    if ($Cell.Kind -eq 'lines') { $session.Edit = ConvertTo-WtWorkplanEdit -Plan $form.Plan -Lines @($value); $session.Objects = [object[]]@($session.Edit.Lines) }
    elseif ($Cell.Tokens) { $session.Edit = ConvertTo-WtWorkplanEdit -Plan $form.Plan -Text $value }
    $form.Edit = $session
    $session
}
# 고치는 글 → 저장할 값. 날짜와 시각은 읽지 못하면 $null, 비었으면 빈 글
function ConvertFrom-WtPlanBox($Session, [string]$BoxText) {
    $text = $BoxText.Replace("`r`n", "`n").Replace("`r", "`n")
    switch ($Session.Cell.Kind) {
        { $_ -in 'date', 'time' } { $read = Read-WtPlanWhen $Session.Cell $text $Session.Today; if ($read.Empty) { return '' }; return $read.Value }
        'lines' { $lines = ConvertFrom-WtWorkplanEdit $Session.Edit $text $Session.Objects; return , @($lines) }
        'one' { if (-not $Session.OpenedText.Contains("`n")) { $text = $text.Replace("`n", ' ') } }   # 저장된 글이 여러 줄이면 그대로 둔다
    }
    if ($Session.Edit) { return ConvertFrom-WtWorkplanEdit $Session.Edit $text }
    $text
}

# 열린 칸에서 앞서 넣은 뒤로 바뀐 것. 칸, 커서, 조합을 건드리지 않는다. 없으면 $null. 날짜와 시각은 주지 않는다
function Get-WtPlanDraft {
    $session = $script:form.Edit
    if (-not $session -or $session.Closing -or -not $session.Touched -or $session.Cell.Kind -in 'date', 'time') { return }
    $value = ConvertFrom-WtPlanBox $session $session.Box.Text
    if (-not (Get-WtPlanChange $session.Last $value)) { return }
    $last = $session.Last
    $session.Last = $value
    @{ Key = $session.Cell.Key; Value = $value; Last = $last }
}
function Test-WtPlanDateOpen { [bool]($script:form.Edit -and $script:form.Edit.Cell.Kind -in 'date', 'time') }
# 날짜나 시각 칸에 아직 넣지 않은 글이 있다(못 읽는 글 포함)
function Test-WtPlanDateTyping {
    $session = $script:form.Edit
    if (-not (Test-WtPlanDateOpen) -or $session.Box.Text -ceq $session.OpenedText) { return $false }
    $value = ConvertFrom-WtPlanBox $session $session.Box.Text
    $null -eq $value -or $value -cne $session.Last
}
# 열린 날짜나 시각을 읽지 못했다
function Test-WtPlanDateBroken { (Test-WtPlanDateTyping) -and $null -eq (ConvertFrom-WtPlanBox $script:form.Edit $script:form.Edit.Box.Text) }

<#
창이 뒤로 갔다(포커스가 아무 데도 없음): 날짜와 시각 칸은 열어 둔 채, 다 친 것이면 닫은 것처럼 넣을 것 @{ Key; Value; Opened; Last }을 준다.
  다 친 것: 더 이어 칠 수 없고(2026-12-3, 12/1은 치는 중일 수 있다) 마지막으로 친 지 1초가 지난 것. 아직 1초 전이면 @{ Wait = $true }
#>
function Use-WtPlanDateBehind {
    $session = $script:form.Edit
    if ($null -ne [Windows.Input.Keyboard]::FocusedElement -or -not (Test-WtPlanDateTyping)) { return }
    $text = $session.Box.Text
    $whole = if ($session.Cell.Kind -eq 'date') { Test-WtWorkplanDateWhole $text $session.Today (Get-WtPlanAnchor $session.Cell.Key) } else { $text.Trim() -cmatch '\A[0-9]{2}:?[0-9]{2}\z' -and $null -ne (ConvertFrom-WtPlanBox $session $text) }
    if (-not $whole) { return }
    if ([Environment]::TickCount64 - $session.TypedAt -lt 1000) { return @{ Wait = $true } }
    $done = @{ Wait = $false; Key = $session.Cell.Key; Value = (ConvertFrom-WtPlanBox $session $text); Opened = $session.Opened; Last = $session.Last }
    $session.Base = $done.Value; $session.Opened = $done.Value; $session.Last = $done.Value
    $session.OpenedText = $text
    Set-WtPlanRaw $session.Cell.Key ''
    $done
}
# 못 읽은 원문을 칸마다 남긴다(빈 글이면 지운다). 이전 값으로 조용히 내보내지 않게 하고 끝내기 전에 묻는다
function Set-WtPlanRaw([string]$Key, [string]$Text) {
    $form = $script:form
    if ([string]$form.Raw[$Key] -ceq $Text) { return }
    if ($Text) { $form.Raw[$Key] = $Text } else { [void]$form.Raw.Remove($Key) }
    Invoke-WtPlanOn 'Raw'
}

# 열린 칸 @{ Key; Step; Row; Kind; Base(처음 글의 값); Touched(친 글이 있다) }. 없으면 $null
function Get-WtPlanOpenCell {
    $session = $script:form.Edit
    if (-not $session) { return }
    $touched = if ($session.Composing) { $true } elseif (Test-WtPlanDateOpen) { Test-WtPlanDateTyping } else { [bool](Get-WtPlanChange $session.Base (ConvertFrom-WtPlanBox $session $session.Box.Text)) }
    @{ Key = $session.Cell.Key; Step = $session.Cell.Step; Row = $session.Cell.Row; Kind = $session.Cell.Kind; Base = $session.Base; Touched = $touched }
}
# 바깥에서 바뀐 것을 합쳤다($Old → $New: 파일에 있던 것 → 지금 파일의 것). 열린 글은 그대로 두고, Esc와 실행 취소가 되돌릴 값만 바깥 값으로 맞춘다
function Sync-WtPlanSession($Old, $New) {
    $session = $script:form.Edit
    if (-not $session) { return }
    $was = Get-WtPlanValueAt $Old $session.Cell.Key; $now = Get-WtPlanValueAt $New $session.Cell.Key
    if ($null -ne $was -and $null -ne $now -and (Get-WtPlanChange $was $now)) { $session.Opened = $now }
}

# 단계 순서가 바뀌었다(합치기): 열린 글의 {n단계}를 같은 단계의 새 번호로 다시 쓴다. 조합 중이면 끝난 뒤에 한다.
# 번호를 쓰지 않는 글이어도 되돌리기(Ctrl+Z)로 옛 번호가 돌아오면 다른 단계를 가리키므로 칸 안의 되돌리기를 비운다
function Update-WtPlanSessionNumbers($Session) {
    $form = $script:form
    if ($Session.Closed -or -not $Session.Edit) { return }
    if (($Session.Edit.Ids -join ' ') -ceq ($form.Ids -join ' ')) { $Session.Renumber = $false; return }
    if ($Session.Composing) { $Session.Renumber = $true; return }
    $Session.Renumber = $false
    $box = $Session.Box
    $moves = @(Get-WtWorkplanEditMoves $Session.Edit $box.Text $form.Plan)
    $Session.Edit.Ids = $form.Ids
    if ($moves.Count) {
        # 커서와 고른 글은 같은 글자에 둔다
        $spots = @(foreach ($at in $box.SelectionStart, ($box.SelectionStart + $box.SelectionLength)) {
                $shift = 0
                foreach ($move in $moves) {
                    if ($at -ge $move.Start + $move.Length) { $shift += $move.Text.Length - $move.Length }
                    elseif ($at -gt $move.Start) { $shift += $move.Start + $move.Text.Length - $at }
                }
                $at + $shift
            })
        $Session.Renumbering = $true
        $box.BeginChange()
        try {
            for ($i = $moves.Count - 1; $i -ge 0; $i--) { $box.Select($moves[$i].Start, $moves[$i].Length); $box.SelectedText = $moves[$i].Text }
            $box.Select($spots[0], $spots[1] - $spots[0])
        } finally { $box.EndChange(); $Session.Renumbering = $false }
    }
    $box.IsUndoEnabled = $false; $box.IsUndoEnabled = $true
    if ($form.Suggest -and $form.Suggest.Open) { Update-WtPlanSuggest $Session }
    Request-WtPlanMarks $Session.Cell
}

<#
열린 칸을 닫는다. 값이 바뀌었으면 On.Commit, Esc(-Cancel)면 On.Cancel로 열 때의 값과 버린 값을 알린다.
  한 줄 칸은 포커스를 그대로 둔다(다시 치면 새 세션). 여러 줄 칸은 보는 모양으로 돌아가고, 포커스가 있었으면 그 단추에 둔다
  -Silent: 값을 알리지 않는다(바깥에서 없앤 행의 열어만 둔 칸)
#>
function Close-WtPlanCell([switch]$Cancel, [switch]$Silent) {
    $form = $script:form
    $session = $form.Edit
    if (-not $session -or $session.Closing) { return }
    $session.Closing = $true
    $cell = $session.Cell; $box = $session.Box
    $swap = [bool]$cell.View
    Hide-WtPlanSuggest
    $hadFocus = $box.IsKeyboardFocused
    if ($hadFocus -and ($swap -or $session.Composing)) { [Windows.Input.Keyboard]::ClearFocus() }   # 한글 조합을 먼저 끝낸다
    $text = $box.Text
    $session.Final = $text
    $session.Canceled = [bool]($Cancel -or $Silent)
    $form.Edit = $null
    $session.Closed = $true
    $value = ConvertFrom-WtPlanBox $session $text
    if ($cell.Kind -in 'date', 'time' -and -not $Silent) { Set-WtPlanRaw $cell.Key $(if ($null -eq $value -and -not $Cancel) { $text.Trim() } else { '' }) }
    if ($swap) { $cell.Box = $null; $cell.Marks = $null; $cell.Marked = $false; if ([object]::ReferenceEquals($cell.Slot.Child, $box)) { $cell.Slot.Child = $cell.View } }
    try {
        if (-not $Silent -and ($Cancel -or $null -ne $value)) {
            $last = $session.Last
            # 글을 쳤거나(처음과 다름) 앞서 넣은 초안과 다르면 알린다(쳤다가 도로 지운 글이 초안으로 남지 않게)
            $typed = $null -ne $value -and (Get-WtPlanChange $session.Base $value)
            if ($Cancel) { if ($typed -or (Get-WtPlanChange $last $session.Opened)) { Invoke-WtPlanOn 'Cancel' @($cell.Key, $session.Opened, $value, $last, $session.Base) } }
            elseif ($typed -or (Get-WtPlanChange $last $value)) { $session.Last = $value; Invoke-WtPlanOn 'Commit' @($cell.Key, $value, $session.Opened, $last) }
        }
        $here = $null
        if ($form.Cells.TryGetValue($cell.Key, [ref]$here) -and [object]::ReferenceEquals($here, $cell)) {
            Update-WtPlanCell $cell
            if ($cell.Step -and $form.Rows.ContainsKey($cell.Step) -and $form.Rows[$cell.Step].Command) { $form.Rows[$cell.Step].Command.Style = $script:styles['Plan.StepButton'] }
            # 포커스가 아무 데도 없으면 단축키가 화면에 오지 않는다. 갈 곳을 정하지 않은 닫기는 그 칸에 둔다
            if ($hadFocus -and $null -eq [Windows.Input.Keyboard]::FocusedElement) {
                $form.Quiet = $true   # Tab으로 닫는 중이어도 다시 열지 않는다
                try { $target = if ($swap) { $cell.View } else { $box }; if ($target.IsVisible) { [void]$target.Focus() } } finally { $form.Quiet = $false }
            }
        }
    } finally { Invoke-WtPlanOn 'Closed' }
}
# 닫은 뒤에 글이 더 들어왔다(조합이 늦게 확정됨). 버리지 않고 그 칸에 다시 넣는다. Esc로 버린 칸에는 넣지 않는다
function Complete-WtPlanLateText($Session) {
    $form = $script:form
    $cell = $Session.Cell
    $here = $null
    if (-not $Session.Closed -or $Session.Canceled -or $Session.Box.Text -ceq $Session.Final -or -not $form.Cells.TryGetValue($cell.Key, [ref]$here) -or -not [object]::ReferenceEquals($here, $cell)) { return }
    if ($form.Edit -and $form.Edit.Cell.Key -ceq $cell.Key) { return }
    $before = ConvertFrom-WtPlanBox $Session $Session.Final
    $Session.Final = $Session.Box.Text
    $value = ConvertFrom-WtPlanBox $Session $Session.Final
    if ($null -eq $value -or (Get-WtPlanChange $before (Get-WtPlanValueAt $form.Plan $cell.Key))) { return }
    $last = $Session.Last
    $Session.Last = $value
    Invoke-WtPlanOn 'Commit' @($cell.Key, $value, $Session.Opened, $last)
    Update-WtPlanCell $cell
}

# 커서를 둔다. 저장한 글에서의 자리를 고치는 글의 자리로 바꾼다. 빈칸([   ])뿐인 칸은 어느 길로 열어도 모두 고른다(바로 치면 바뀐다)
function Set-WtPlanBoxCaret($Cell, $At) {
    $box = $Cell.Box
    if ($script:onlyBlank.IsMatch($box.Text)) { $box.SelectAll(); return }
    if ($At -is [hashtable] -and $At.Kind -ceq 'blank' -and $At.Over) { $At = @{ Line = $At.Line; Offset = $At.Start; Select = $At.Length } }
    if ($At -is [string] -and $At -ceq 'all') { if ($Cell.Kind -in 'many', 'lines') { $box.CaretIndex = $box.Text.Length } else { $box.SelectAll() }; return }
    if ($At -isnot [hashtable] -or $Cell.Kind -in 'date', 'time') { $box.CaretIndex = $box.Text.Length; return }
    $start = Get-WtPlanBoxIndex $Cell $At.Line $At.Offset
    if ($At.ContainsKey('Select')) { $end = Get-WtPlanBoxIndex $Cell $At.Line ($At.Offset + $At.Select) -After; $box.Select($start, [Math]::Max(0, $end - $start)) } else { $box.Select($start, 0) }
}
# 커서가 있는 줄을 보이게 한다 (배치가 끝난 뒤에). 칸 전체를 보이려고 스크롤하면 긴 칸에서 보던 자리가 튄다
function Request-WtPlanCaret($Session) {
    if ($Session.CaretQueued -or $Session.Closed -or -not $Session.Cell.View) { return }
    $Session.CaretQueued = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{ $edit = $script:form.Edit; if ($edit -and $edit.CaretQueued) { Show-WtPlanCaret $edit } })
}
function Show-WtPlanCaret($Session) {
    $Session.CaretQueued = $false
    $Session.CaretCall = $true
    try {
        $rect = $Session.Box.GetRectFromCharacterIndex($Session.Box.CaretIndex)
        # 아래는 알림 줄(36)에 가리지 않을 만큼 더 보인다
        if (-not $rect.IsEmpty) { $Session.Box.BringIntoView([Windows.Rect]::new($rect.X, $rect.Y - 8, [Math]::Max(1, $rect.Width), $rect.Height + 8 + $script:form.Room)) }
    } catch { } finally { $Session.CaretCall = $false }
}

# ---- 입력. 처리기는 화면 맨 위 한 곳에 달고, 글 상자의 Tag로 칸을 안다
function Add-WtPlanHandlers($Root) {
    $compose = [Windows.Input.TextCompositionManager]
    $Root.Add_PreviewKeyDown({ param($s, $e) Invoke-WtPlanKeyDown $e })
    $Root.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) if (Test-WtPlanOwnBox $e.OriginalSource) { Invoke-WtPlanBoxChanged $e.OriginalSource $e } })
    $Root.AddHandler([Windows.Controls.Primitives.TextBoxBase]::SelectionChangedEvent, [Windows.RoutedEventHandler]{
            param($s, $e)
            $edit = $script:form.Edit
            if (-not $edit -or $edit.Composing -or -not [object]::ReferenceEquals($edit.Box, $e.OriginalSource)) { return }
            if ($script:form.Suggest -and $script:form.Suggest.Open) { Update-WtPlanSuggest $edit }
            Update-WtPlanCommandState
        })
    # 보통 글자에도 시작 이벤트가 온다(시작 → 입력). 조합 중에는 입력(확정)이 오거나 조합 글자가 비워질(취소) 때까지 참이다
    $compose::AddPreviewTextInputStartHandler($Root, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $session = Open-WtPlanTyping $e.OriginalSource; if ($session) { $session.Composing = $true } })
    $compose::AddPreviewTextInputUpdateHandler($Root, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $session = Open-WtPlanTyping $e.OriginalSource; if (-not $session) { return }; if ($e.TextComposition.CompositionText.Length) { $session.Composing = $true } else { Stop-WtPlanComposing $session } })
    $Root.AddHandler($compose::PreviewTextInputEvent, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $session = Get-WtPlanBoxSession $e.OriginalSource; if ($session) { Stop-WtPlanComposing $session } }, $true)
    $Root.Add_GotKeyboardFocus({ param($s, $e) Invoke-WtPlanEnterFocus $e.NewFocus })
    $Root.Add_LostKeyboardFocus({ param($s, $e) $session = Get-WtPlanBoxSession $e.OldFocus; if ($session) { $session.Composing = $false; Invoke-WtPlanBoxLeave $session $e.NewFocus } })
    $Root.Add_PreviewMouseLeftButtonDown({ param($s, $e) Invoke-WtPlanPress $e })
    # 칸 밖의 빈 자리를 눌러도 열린 칸을 닫는다 (포커스를 받지 않는 자리라 포커스 이동이 오지 않는다)
    $Root.Add_MouseDown({ param($s, $e) if ($script:form.Edit -and -not (Test-WtPlanInside $e.OriginalSource $script:form.Edit)) { Close-WtPlanCell } })
    $Root.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) $source = $e.OriginalSource; if ($source -is [Windows.Controls.Button] -and $source.Tag -is [hashtable] -and $source.Tag.ContainsKey('View') -and [object]::ReferenceEquals($source.Tag.View, $source)) { [void](Open-WtPlanCell $source.Tag.Key) } })
    # 여러 줄 칸은 커서가 있는 줄만 보이게 한다. 칸 전체를 보이려는 스크롤은 막는다
    $Root.AddHandler([Windows.FrameworkElement]::RequestBringIntoViewEvent, [Windows.RequestBringIntoViewEventHandler]{
            param($s, $e)
            $edit = $script:form.Edit
            if (-not $edit -or -not $edit.Cell.View -or $edit.CaretCall -or $e.OriginalSource -isnot [Windows.Media.Visual]) { return }
            if ([object]::ReferenceEquals($e.OriginalSource, $edit.Box) -or $edit.Box.IsAncestorOf($e.OriginalSource)) { $e.Handled = $true; Request-WtPlanCaret $edit }
        })
    # 옆으로 밀리거나 폭이 바뀌면 글 뒤의 바탕도 다시 놓는다
    $Root.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{
            param($s, $e)
            $box = $e.OriginalSource.TemplatedParent
            if (-not (Test-WtPlanOwnBox $box) -or -not ($e.HorizontalChange -or $e.ViewportWidthChange -or $e.ExtentHeightChange)) { return }
            $cell = if ($box.Tag.ContainsKey('Box') -and $box.Tag.ContainsKey('Cell')) { $box.Tag.Cell } else { $box.Tag }
            if ($cell.Marked -or $cell.Kind -eq 'lines') { Request-WtPlanMarks $cell }
        })
    # 한 줄 칸의 글 전체 툴팁은 글이 칸보다 길 때만 연다
    $Root.AddHandler([Windows.FrameworkElement]::ToolTipOpeningEvent, [Windows.Controls.ToolTipEventHandler]{
            param($s, $e)
            $box = $e.OriginalSource
            if ((Test-WtPlanOwnBox $box) -and $box.Tag.ContainsKey('Kind') -and $box.Tag.Kind -eq 'one' -and $box.ExtentWidth -le $box.ViewportWidth) { $e.Handled = $true }
        })
    # 한 줄 칸에 여러 줄을 붙여 넣으면 첫 줄 뒤를 버리지 않고 한 줄로 잇는다
    [Windows.DataObject]::AddPastingHandler($Root, [Windows.DataObjectPastingEventHandler]{
            param($s, $e)
            $box = $e.OriginalSource
            if (-not (Test-WtPlanOwnBox $box) -or $box.AcceptsReturn) { return }
            $clip = $e.DataObject.GetData([Windows.DataFormats]::UnicodeText) -as [string]
            if (-not $clip -or $clip -notmatch '[\r\n]') { return }
            $e.CancelCommand()
            $box.SelectedText = ($clip.Trim("`r", "`n") -replace '\r\n|\r|\n', ' ')
            $box.Select($box.SelectionStart + $box.SelectionLength, 0)
        })
}
# 본문의 휠. 글 상자 안쪽의 스크롤이 먼저 가져가지 않게 여기서 한다. 따로 뜬 창(@ 메뉴)의 휠은 그쪽에 둔다
function Invoke-WtPlanWheel($Scroll, $WheelArgs) {
    $source = $WheelArgs.OriginalSource
    if ($source -is [Windows.Media.Visual] -and -not [object]::ReferenceEquals([Windows.PresentationSource]::FromVisual($source), [Windows.PresentationSource]::FromVisual($Scroll))) { return }
    $WheelArgs.Handled = $true
    $Scroll.ScrollToVerticalOffset($Scroll.VerticalOffset - $WheelArgs.Delta / 120 * 48)
}

# 이 글 상자의 세션. 아직 없으면(처음 치기 시작) 연다. 고칠 수 없으면 $null
function Open-WtPlanTyping($Box) {
    if (-not (Test-WtPlanOwnBox $Box)) { return }
    $session = Get-WtPlanBoxSession $Box
    if ($session) { return $session }
    $form = $script:form
    if ($form.ReadOnly -or -not $Box.Tag.ContainsKey('Kind')) { return }
    $here = $null
    if (-not $form.Cells.TryGetValue($Box.Tag.Key, [ref]$here) -or -not [object]::ReferenceEquals($here, $Box.Tag)) { return }   # 이미 없어진 행
    if ($form.Edit) { Close-WtPlanCell }
    Start-WtPlanSession $Box.Tag $Box
}

# 마우스로 누름: 보는 칸은 누른 글자 자리에 커서를 두고 바로 연다. 빈칸뿐인 한 줄 칸은 모두 고른다
function Invoke-WtPlanPress($MouseArgs) {
    $form = $script:form
    if ($form.ReadOnly) { return }
    $cell = Find-WtPlanCell $MouseArgs.OriginalSource
    if (-not $cell) { return }
    if ($cell.View -and -not $cell.Box) {
        $MouseArgs.Handled = $true
        [void](Open-WtPlanCell $cell.Key -At (Get-WtPlanHit $cell ($MouseArgs.GetPosition($cell.View))))
    } elseif ($cell.Box -and -not $cell.View -and -not $cell.Box.IsKeyboardFocused -and $script:onlyBlank.IsMatch($cell.Box.Text) -and $cell.Box.IsAncestorOf($MouseArgs.OriginalSource)) {
        $MouseArgs.Handled = $true
        [void]$cell.Box.Focus(); $cell.Box.SelectAll()
    }
}

# 지금 포커스 이동이 Tab(Shift+Tab)으로 온 것인지. 검사가 바꿔 끼운다
function Test-WtPlanTabbed { [Windows.Input.Keyboard]::IsKeyDown([Windows.Input.Key]::Tab) -and -not ([int](Get-WtKeyModifiers) -band -bnot [int][Windows.Input.ModifierKeys]::Shift) }

# 포커스가 들어왔다: 그 단계를 고르고, Tab으로 보는 칸에 들어오면 바로 고치는 칸이 된다(보는 칸에 머물면 친 글이 버려진다)
function Invoke-WtPlanEnterFocus($Element) {
    $form = $script:form
    if ($null -eq $form.Plan) { return }
    $id = Find-WtPlanStepId $Element
    if ($id) { Set-WtPlanCurrent $id }
    if ($Element -is [Windows.Controls.Button] -and $Element.Tag -is [hashtable] -and $Element.Tag.ContainsKey('View') -and [object]::ReferenceEquals($Element.Tag.View, $Element)) {
        if (-not $form.ReadOnly -and -not $form.Quiet -and -not $form.Edit -and (Test-WtPlanTabbed)) { [void](Open-WtPlanCell $Element.Tag.Key -At 'all') }
        return
    }
    if ((Test-WtPlanOwnBox $Element) -and (Test-WtPlanTabbed) -and $script:onlyBlank.IsMatch($Element.Text)) { $Element.SelectAll() }
    # 알림 줄에 가린 칸으로 옮겼으면 그만큼 올린다
    if ($form.Room -gt 8 -and $Element -is [Windows.FrameworkElement] -and [Windows.Input.InputManager]::Current.MostRecentInputDevice -is [Windows.Input.KeyboardDevice]) {
        $scroll = $form.Tabs[$form.Tab].Scroll
        try { $bottom = $Element.TranslatePoint([Windows.Point]::new(0, [Math]::Min($Element.ActualHeight, 60)), $scroll).Y } catch { return }
        if ($bottom -gt $scroll.ViewportHeight - $form.Room) { $scroll.ScrollToVerticalOffset($scroll.VerticalOffset + $bottom - $scroll.ViewportHeight + $form.Room) }
    }
}

# 요소가 고치는 칸(과 그 칸의 메뉴, 달력, @ 메뉴) 안인지
function Test-WtPlanInside($Element, $Session) {
    $form = $script:form
    if ($Element -is [Windows.Controls.Primitives.MenuBase] -or $Element -is [Windows.Controls.MenuItem]) { return $true }
    $node = $Element
    while ($node) {
        if ([object]::ReferenceEquals($node, $Session.Box) -or [object]::ReferenceEquals($node, $Session.Cell.Root)) { return $true }
        if ($form.Suggest -and [object]::ReferenceEquals($node, $form.Suggest.Popup.Child)) { return $true }
        if ($form.Picker -and [object]::ReferenceEquals($node, $form.Picker.Popup.Child)) { return $true }
        if ($node -is [Windows.Controls.ContextMenu]) { return $true }
        $node = Get-WtPlanParent $node
    }
    $false
}
# 칸 밖으로 포커스가 나갔다. 창이 뒤로 갔을 뿐이면(새 포커스 없음) 열어 둔 채 저장만 한다
function Invoke-WtPlanBoxLeave($Session, $NewFocus) {
    $form = $script:form
    if ($Session.Closing -or $Session.Closed -or $Session.Picking -or -not [object]::ReferenceEquals($form.Edit, $Session)) { return }
    if ($null -eq $NewFocus -or (Test-WtPlanInside $NewFocus $Session)) { if ($Session.Renumber) { Update-WtPlanSessionNumbers $Session }; Invoke-WtPlanOn 'Save' $false; return }
    # 왼쪽 메뉴를 눌러 다른 화면으로 가면 포커스가 먼저 떠나 칸이 닫힌다. 돌아올 자리를 남긴다(Save-WtPlanPlace)
    $form.Left = @{ Plan = [string]$form.Plan.id; Key = $Session.Cell.Key; Caret = $Session.Box.CaretIndex; Tick = [Environment]::TickCount64 }
    Close-WtPlanCell
}

function Invoke-WtPlanBoxChanged($Box, $Change) {
    $form = $script:form
    if ($form.Filling) { return }
    $session = Open-WtPlanTyping $Box
    if (-not $session) { return }
    Update-WtPlanBoxObjects $session $Change
    if ($session.Closed) { Complete-WtPlanLateText $session; return }
    # 넘긴 @ 앞의 글이 늘거나 줄면 그 자리도 같이 옮긴다
    if ($session.Dismissed -ge 0) { foreach ($c in $Change.Changes) { if ($c.Offset -le $session.Dismissed) { $session.Dismissed += $c.AddedLength - $c.RemovedLength } } }
    if ($session.Renumbering) { return }   # 번호만 다시 쓴 것은 고친 것이 아니다
    $session.Touched = $true
    $cell = $session.Cell
    if ($cell.Kind -in 'date', 'time') {
        $session.Today = (Get-WtPlanFormToday).Date; $session.TypedAt = [Environment]::TickCount64
        if ($cell.Weekday) { Update-WtPlanWeekday $cell }
        [Windows.Automation.AutomationProperties]::SetItemStatus($Box, ''); $Box.ToolTip = $null   # 치는 동안은 틀렸다고 하지 않는다
    } else {
        Request-WtPlanMarks $cell
        Request-WtPlanCaret $session
        $added = @($Change.Changes | ForEach-Object AddedLength | Measure-Object -Maximum).Maximum
        if (-not $session.Composing -and $cell.Tokens) { Update-WtPlanSuggest $session -Typed:($added -le 2) }
    }
    Invoke-WtPlanOn 'Draft' @($cell.Key, $Box.Text)
    # 포커스가 떠난 뒤에 들어온 글(늦게 확정된 조합, 달력에서 고른 날짜)은 바로 닫아 넣는다
    if (-not $Box.IsKeyboardFocused -and -not $cell.View -and $null -ne [Windows.Input.Keyboard]::FocusedElement -and -not (Test-WtPlanInside ([Windows.Input.Keyboard]::FocusedElement) $session)) { Close-WtPlanCell }
}
# 단계 상세: 줄마다 든 저장한 줄을 바뀐 글을 따라 옮긴다
function Update-WtPlanBoxObjects($Session, $Change) {
    $before = $Session.Before; $after = $Session.Box.Text
    $Session.Before = $after
    if ($Session.Cell.Kind -ne 'lines' -or $Session.Renumbering) { return }   # 번호만 다시 쓰면 줄은 그대로다
    $one = if ($Change.Changes.Count -eq 1) { @($Change.Changes)[0] }
    if ($one -and $before.Length - $one.RemovedLength + $one.AddedLength -eq $after.Length -and $one.Offset + $one.RemovedLength -le $before.Length) { $offset = $one.Offset; $removed = $one.RemovedLength; $added = $one.AddedLength }
    else {
        # 여러 자리가 한꺼번에 바뀌면 처음부터 끝까지 다른 범위를 하나로 본다
        $offset = 0; $max = [Math]::Min($before.Length, $after.Length)
        while ($offset -lt $max -and $before[$offset] -eq $after[$offset]) { $offset++ }
        if ($offset -and $before[$offset - 1] -eq "`r") { $offset-- }
        $tail = 0
        while ($tail -lt $max - $offset -and $before[$before.Length - 1 - $tail] -eq $after[$after.Length - 1 - $tail]) { $tail++ }
        if ($tail -and $before[$before.Length - $tail] -eq "`n") { $tail-- }
        $removed = $before.Length - $offset - $tail; $added = $after.Length - $offset - $tail
    }
    $Session.Objects = Move-WtWorkplanEditObjects $Session.Objects $before $after $offset $removed $added
}

# 조합이 끝났다(확정 또는 취소). 글은 바로 뒤에 들어오므로 남은 일은 그 뒤에 한다
function Stop-WtPlanComposing($Session) {
    $Session.Composing = $false
    $Session.Refilter = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanComposition })
}
# 조합이 끝난 뒤: 미뤄 둔 번호 다시 쓰기, 자리표 바탕, @ 메뉴를 확정된 글로 맞춘다
function Complete-WtPlanComposition {
    $session = $script:form.Edit
    if (-not $session -or $session.Composing) { return }
    $session.Refilter = $false
    if ($session.Cell.Kind -in 'date', 'time') { return }
    if ($session.Renumber) { Update-WtPlanSessionNumbers $session }
    Request-WtPlanMarks $session.Cell
    if ($session.Cell.Tokens) { Update-WtPlanSuggest $session -Typed }
}
# 조합 중에 온 키: 입력기가 글자를 확정한 뒤에 할 일을 한다. 그사이 같은 키가 실제로 따로 오면 그쪽이 하고 여기서는 하지 않는다
function Add-WtPlanImePending($Session, [string]$Kind, $Key) {
    $script:imePending = @{ Session = $Session; Kind = $Kind; Key = $Key; Text = $Session.Box.Text }
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanImePending })
}
function Complete-WtPlanImePending {
    $p = $script:imePending
    $script:imePending = $null
    if (-not $p -or -not [object]::ReferenceEquals($script:form.Edit, $p.Session)) { return }
    $session = $p.Session
    switch ($p.Kind) {
        'close' { Invoke-WtPlanEnter $session.Cell }
        'next' { [void]$session.Box.MoveFocus([Windows.Input.TraversalRequest]::new('Next')) }
        'prev' { [void]$session.Box.MoveFocus([Windows.Input.TraversalRequest]::new('Previous')) }
        'save' { Invoke-WtPlanOn 'Save' $true }
        { $_ -in 'Up', 'Down' } { Complete-WtPlanComposition; if ($script:form.Suggest -and $script:form.Suggest.Open) { [void](Invoke-WtPlanSuggestKey $session $p.Key $false $false $false) } }
        'suggest' {
            # 확정된 글로 거른다. 고를 것이 있으면 입력기가 이어 넣은 줄바꿈과 탭을 빼고 넣고, 없으면 글을 그대로 둔다(줄바꿈도)
            $box = $session.Box
            $i = $box.CaretIndex
            $cut = if ($box.Text.Length -le $p.Text.Length) { 0 } elseif ($i -ge 2 -and $box.Text.Substring($i - 2, 2) -ceq "`r`n") { 2 } elseif ($i -ge 1 -and $box.Text[$i - 1] -eq "`t") { 1 } else { 0 }
            $context = Get-WtPlanSuggestContext $session ($i - $cut)
            $items = if ($cut -and $context -and $context.Start -ne $session.Dismissed) { Get-WtPlanInsertItems $session.Edit.Ids $session.Cell.Step $context.Query }
            if ($items) { $box.Select($i - $cut, $cut); $box.SelectedText = ''; $box.Select($i - $cut, 0) }
            Complete-WtPlanComposition
            if ($script:form.Suggest -and $script:form.Suggest.Open) { Complete-WtPlanSuggest $session $script:form.Suggest.List.SelectedItem }
        }
    }
}

# 화면 안의 키. 글 상자면 그 칸의 키, 아니면 단계의 Alt+위와 Alt+아래만 받는다
function Invoke-WtPlanKeyDown($KeyArgs) {
    $form = $script:form
    if ($KeyArgs.Handled -or $null -eq $form.Plan) { return }
    $source = $KeyArgs.OriginalSource
    if (Test-WtPlanOwnBox $source) { Invoke-WtPlanBoxKey $source $KeyArgs; return }
    if ($KeyArgs.Key -eq 'System' -and $KeyArgs.SystemKey -in 'Up', 'Down' -and (Get-WtKeyModifiers) -eq [Windows.Input.ModifierKeys]::Alt) { if (Move-WtPlanStepKey $source $KeyArgs.SystemKey) { $KeyArgs.Handled = $true } }
}
# Alt+위, Alt+아래: 그 단계를 옮기고 치던 칸에 그대로 있는다
function Move-WtPlanStepKey($Source, $Key) {
    $form = $script:form
    $id = Find-WtPlanStepId $Source
    if (-not $id -or $form.ReadOnly) { return $false }
    $cell = Find-WtPlanCell $Source
    $caret = if ($form.Edit) { $form.Edit.Box.CaretIndex } elseif ($Source -is [Windows.Controls.TextBox]) { $Source.CaretIndex } else { -1 }
    Invoke-WtPlanOn 'Act' 'shift', @($id, $(if ($Key -eq 'Up') { -1 } else { 1 }))
    if ($cell -and $cell.Kind -ne 'phase' -and (Open-WtPlanCell $cell.Key) -and $caret -ge 0) { $box = $form.Cells[$cell.Key].Box; if ($box) { $box.Select([Math]::Min($caret, $box.Text.Length), 0) } }
    elseif ($cell -and $cell.Kind -eq 'phase') { [void]$cell.Button.Focus() }
    $true
}
function Invoke-WtPlanBoxKey($Box, $KeyArgs) {
    $form = $script:form
    if ($form.ReadOnly) { return }
    $session = Get-WtPlanBoxSession $Box
    if ($session -and $session.Closed) { return }
    $cell = if ($session) { $session.Cell } else { $Box.Tag }
    $mods = Get-WtKeyModifiers
    $ctrl = [bool]($mods -band [Windows.Input.ModifierKeys]::Control)
    $shift = [bool]($mods -band [Windows.Input.ModifierKeys]::Shift)
    $alt = [bool]($mods -band [Windows.Input.ModifierKeys]::Alt)
    $many = $cell.Kind -in 'many', 'lines'
    $open = $session -and $form.Suggest -and $form.Suggest.Open
    if ($KeyArgs.Key -eq 'ImeProcessed') {
        if (-not $session) { return }
        $imeKey = $KeyArgs.ImeProcessedKey
        switch ($imeKey) {
            'Return' {
                if ($alt) { }
                elseif ($open -and -not $ctrl -and -not $shift) { Add-WtPlanImePending $session 'suggest' $imeKey }
                elseif ($ctrl -or (-not $many -and -not $shift)) { Add-WtPlanImePending $session 'close' $imeKey }
            }
            'Tab' { if (-not $ctrl -and -not $alt) { Add-WtPlanImePending $session $(if ($open -and -not $shift) { 'suggest' } elseif ($shift) { 'prev' } else { 'next' }) $imeKey } }
            { $_ -in 'Up', 'Down' } { if ($open -and -not $ctrl -and -not $alt -and -not $shift) { Add-WtPlanImePending $session ([string]$imeKey) $imeKey } }
            'S' { if ($ctrl -and -not $alt) { Add-WtPlanImePending $session 'save' $imeKey } }
        }
        return
    }
    $key = if ($KeyArgs.Key -eq 'System') { $KeyArgs.SystemKey } else { $KeyArgs.Key }
    if ($session -and [string]$key -cnotin $script:modifierKeys) {
        # 입력기가 가져가지 않은 키가 왔으면 조합은 끝났다(취소를 알리지 않는 입력기). 거르기를 미뤄 뒀으면 키보다 먼저 한다
        if ($session.Composing -and -not $ctrl -and -not $alt) { $session.Composing = $false; $session.Refilter = $true }
        if ($session.Refilter) { Complete-WtPlanComposition }
        if ($script:imePending -and [object]::ReferenceEquals($script:imePending.Session, $session) -and $script:imePending.Key -eq $key) { $script:imePending = $null }
        $open = $form.Suggest -and $form.Suggest.Open
        if ($open -and (Invoke-WtPlanSuggestKey $session $KeyArgs.Key $ctrl $shift $alt)) { $KeyArgs.Handled = $true; return }
    }
    if (-not $ctrl -and -not $shift -and (($key -eq 'Down' -and $alt) -or ($key -eq 'F4' -and -not $alt))) {
        if ($cell.Kind -eq 'date') { $KeyArgs.Handled = $true; Open-WtPlanPicker $cell; return }
        if ($cell.Button) { $KeyArgs.Handled = $true; Open-WtPlanRoleMenu $cell; return }
    }
    if ($alt -and -not $ctrl -and -not $shift -and $key -in 'Up', 'Down' -and (Move-WtPlanStepKey $Box $key)) { $KeyArgs.Handled = $true; return }
    switch ($KeyArgs.Key) {
        'Escape' { if (-not $ctrl -and -not $alt -and $session) { $KeyArgs.Handled = $true; Close-WtPlanCell -Cancel } }
        'Return' {
            if ($alt -or ($many -and -not $ctrl) -or (-not $many -and $shift)) { return }
            $KeyArgs.Handled = $true
            Invoke-WtPlanEnter $cell
        }
        'S' { if ($ctrl -and -not $shift -and -not $alt) { $KeyArgs.Handled = $true; Invoke-WtPlanOn 'Save' $true } }
    }
}
<#
한 줄 칸의 Enter(여러 줄 칸은 Ctrl+Enter): 넣고 다음으로 간다.
  단계 제목 → 상세 내용, 표의 첫 칸 → 둘째 칸 → 다음 행의 첫 칸(마지막 행이면 새 행, 빈 행이면 표 밖으로), 나머지는 넣고 그 칸에 있는다
#>
function Invoke-WtPlanEnter($Cell) {
    $form = $script:form
    if (-not (Test-WtPlanDateReady)) { return }
    Close-WtPlanCell
    if ($Cell.Step) { if ($Cell.Field -ceq 'title') { [void](Open-WtPlanCell "steps/$($Cell.Step)/lines") }; return }
    if (-not $Cell.Row) { if ($Cell.Box -and -not $Cell.View) { $Cell.Box.SelectAll() }; return }
    $name = $Cell.Key.Split('/')[0]
    $fields = $script:tables[$name].Fields
    if ($Cell.Field -ceq $fields[0]) { [void](Open-WtPlanCell "$name/$($Cell.Row)/$($fields[1])" -At 'all'); return }
    $rows = Get-WtPlanRowsOf $form.Plan $name
    $ids = @($rows | ForEach-Object { [string]$_.id })
    $at = [array]::IndexOf($ids, $Cell.Row)
    if ($at -lt 0) { return }
    if ($at -lt $ids.Count - 1) { [void](Open-WtPlanCell "$name/$($ids[$at + 1])/$($fields[0])" -At 'all'); return }
    if ([string]::IsNullOrWhiteSpace("$($rows[$at].($fields[0]))$($rows[$at].($fields[1]))")) { [void]$form.Tables[$name].Add.Focus(); return }
    Add-WtPlanTableRow $name
}
# 열린 날짜나 시각이 읽히면(또는 다른 칸이면) $true. 못 읽으면 오류를 보이고 글을 골라 다시 치게 한다
function Test-WtPlanDateReady {
    if (-not (Test-WtPlanDateBroken)) { return $true }
    $session = $script:form.Edit
    Update-WtPlanBoxError $session.Cell (Get-WtPlanWhenProblem $session.Cell $session.Box.Text)
    $session.Box.SelectAll()
    $false
}
# 달력이 닫혔다: 포커스가 달력 안에 있었으면(지금은 아무 데도 없음) 그 칸으로 돌려준다. 다른 칸을 눌러 닫혔으면 그 칸에 둔다
function Restore-WtPlanPickerFocus {
    $cell = $script:form.Picker.Cell
    if ($cell -and $cell.Box.IsVisible -and (Test-WtPlanFocusLost)) { [void]$cell.Box.Focus() }
}
function Open-WtPlanPicker($Cell) {
    $form = $script:form
    if (-not $form.Picker) {
        $popup = [Windows.Controls.Primitives.Popup]::new(); $popup.StaysOpen = $false; $popup.AllowsTransparency = $true; $popup.Placement = 'Bottom'; $popup.VerticalOffset = 4; $popup.PopupAnimation = 'None'
        [void]$form.Root.Children.Add($popup)   # 화면 안에 두어야 테마 자원을 찾는다
        $form.Picker = @{ Popup = $popup; Cell = $null; Days = $null }
        $form.Picker.Days = New-WtDayPicker $popup {
            param($day)
            $cell = $script:form.Picker.Cell
            $cell.Box.Text = ConvertTo-WtDateText $day
            Close-WtPlanCell
            [void]$cell.Box.Focus()
        }
        $popup.Add_Closed({ Restore-WtPlanPickerFocus })
    }
    $form.Picker.Cell = $Cell
    $form.Picker.Popup.PlacementTarget = $Cell.Root
    $now = (Read-WtPlanWhen $Cell $Cell.Box.Text).Date
    if ($null -eq $now) { $now = ConvertFrom-WtDateText (Get-WtPlanAnchor $Cell.Key) }
    Open-WtDayPicker $form.Picker.Days $now (Get-WtPlanFormToday)
}

# ---- 명령 줄
# 커서가 있는 줄(고치는 상세 내용)의 @{ Index; Command }
function Get-WtPlanCaretLine($Session) {
    if (-not $Session -or $Session.Cell.Kind -ne 'lines') { return }
    $text = $Session.Box.Text
    $before = $text.Substring(0, [Math]::Min($Session.Box.CaretIndex, $text.Length)).Split("`n")
    $index = $before.Length - 1
    $line = $text.Split("`n")[$index].TrimEnd("`r")
    @{ Index = $index; Text = $line; Command = (Test-WtPlanSessionCommand $Session $index $line) }
}
# 단계 다루기의 명령어 줄 단추: 커서가 있는 줄이 명령이면 켜져 보인다
function Update-WtPlanCommandState {
    $form = $script:form
    $session = $form.Edit
    if (-not $session -or $session.Cell.Kind -ne 'lines' -or -not $form.Rows.ContainsKey($session.Cell.Step)) { return }
    $button = $form.Rows[$session.Cell.Step].Command
    if (-not $button) { return }
    $line = Get-WtPlanCaretLine $session
    $button.Style = $script:styles[$(if ($line.Command) { 'Plan.StepButton.On' } else { 'Plan.StepButton' })]
    $button.ToolTip = if ($line.Command) { '글로 바꾸기' } else { '명령어 줄로 바꾸기' }
}
# 커서가 있는 줄을 명령과 글 사이에서 뒤집는다. 열린 글은 그대로 두고 그 줄이 든 것에만 표시를 남긴다. 자동과 같은지는 닫을 때의 글로 가린다
function Switch-WtPlanLineCommand {
    $session = $script:form.Edit
    $line = Get-WtPlanCaretLine $session
    if (-not $line -or -not $line.Text.Trim()) { return }
    $lines = ConvertFrom-WtPlanBox $session $session.Box.Text
    $marked = Copy-WtItem $lines[$line.Index]
    Set-WtField $marked 'command' (-not $line.Command)
    $objects = [object[]]::new([Math]::Max($session.Objects.Count, $lines.Count))
    [Array]::Copy([object[]]$session.Objects, $objects, $session.Objects.Count)
    # 이 줄이 이어받던 원본은 이제 없는 것이다(같은 글을 새로 친 줄에 옛 표시가 붙지 않게)
    $source = $objects[$line.Index]
    if ($null -ne $source) { $session.Edit.Lines = @($session.Edit.Lines | Where-Object { -not [object]::ReferenceEquals($_, $source) }) }
    $objects[$line.Index] = $marked
    $session.Objects = $objects
    $session.Touched = $true
    Request-WtPlanMarks $session.Cell
    Update-WtPlanCommandState
    Invoke-WtPlanOn 'Draft' @($session.Cell.Key, $session.Box.Text)
}

# ---- @ 메뉴와 자리표 넣기
# 커서 앞이 같은 줄의 @로 시작하는 글이면 @{ Start(@ 자리); Query }
function Get-WtPlanSuggestContext($Session, [int]$Caret = $Session.Box.CaretIndex) {
    $box = $Session.Box
    if ($box.SelectionLength -or -not $Session.Edit) { return }
    $from = if ($Caret -gt 0) { $box.Text.LastIndexOf("`n", $Caret - 1) + 1 } else { 0 }
    $match = $script:suggestQuery.Match($box.Text.Substring($from, $Caret - $from))
    if ($match.Success) { @{ Start = $from + $match.Index; Query = $match.Groups[1].Value } }
}
# 고를 것: 자기를 뺀 단계 → 날짜 → 현장 빈칸. 글을 더 치면 낱말이 모두 든 것만 남긴다. 번호는 열린 글이 쓰는 순서(Ids)로 보인다
function Get-WtPlanInsertItems([object[]]$Ids, [string]$Own, [string]$Query = '') {
    $form = $script:form
    $show = { param($raw) @(Split-WtWorkplanText $raw $form.Plan $form.Numbers | ForEach-Object Text) -join '' }
    $byId = @{}
    foreach ($step in $form.Plan.steps) { $byId[$step.id] = $step }
    $schedule = $form.Plan.schedule
    $items = @(
        for ($i = 0; $i -lt $Ids.Count; $i++) {
            $step = $byId[$Ids[$i]]
            if (-not $step -or $step.id -ceq $Own) { continue }
            $name = if ([string]$step.title) { & $show ([string]$step.title) } else { '제목 없음' }
            [pscustomobject]@{ Label = "{$($i + 1)단계}"; Note = $name; Id = $step.id; Insert = ''; Line = $false; Fixed = $false }
        }
        foreach ($spec in @('{작업일}', $schedule.startDate, '작업 일시 없음'), @('{작업일8}', $schedule.startDate, '작업 일시 없음'), @('{작업월일} ({요일})', $schedule.startDate, '작업 일시 없음'), @('{종료일}', $schedule.startDate, '작업 일시 없음'), @('{사전작업일}', $schedule.preDate, '사전 작업일 없음')) {
            [pscustomobject]@{ Label = $spec[0]; Note = $(if ($spec[1]) { & $show $spec[0] } else { $spec[2] }); Id = ''; Insert = $spec[0]; Line = $false; Fixed = $true }
        }
        [pscustomobject]@{ Label = '{현장}'; Note = '현장에서 적을 빈칸'; Id = ''; Insert = '{현장}'; Line = $false; Fixed = $true }
    )
    $words = @($Query.Split(' ', [StringSplitOptions]::RemoveEmptyEntries))
    $items = @(foreach ($item in $items) {
            $hay = "$($item.Label) $($item.Note)"
            if (-not @($words | Where-Object { $hay.IndexOf($_, [StringComparison]::OrdinalIgnoreCase) -lt 0 }).Count) { $item }
        })
    for ($i = 1; $i -lt $items.Count; $i++) { if ($items[$i].Fixed -and -not $items[$i - 1].Fixed) { $items[$i].Line = $true } }
    , $items
}
# -Typed: 쳐서 바뀐 글(붙여 넣은 긴 글에서는 열지 않는다). 이미 열려 있으면 늘 다시 거른다
function Update-WtPlanSuggest($Session, [switch]$Typed) {
    $form = $script:form
    $isOpen = $form.Suggest -and $form.Suggest.Open
    if (-not $isOpen -and (-not $Typed -or -not $Session.Box.Text.Contains('@'))) { return }
    $context = Get-WtPlanSuggestContext $Session
    if (-not $context -or $context.Start -eq $Session.Dismissed) { Hide-WtPlanSuggest; return }
    $items = Get-WtPlanInsertItems $Session.Edit.Ids $Session.Cell.Step $context.Query
    if (-not $items.Count) { Hide-WtPlanSuggest; return }
    $ui = Get-WtPlanSuggestUi
    # 걸러진 것이 그대로면 고른 줄을 지킨다
    $sign = @($items | ForEach-Object { "$($_.Id)$($_.Label)=$($_.Note)" }) -join "`n"
    if (-not $isOpen -or $ui.Sign -cne $sign) {
        $ui.Sign = $sign
        $ui.List.ItemsSource = $items
        $ui.List.SelectedIndex = 0
        $ui.List.ScrollIntoView($items[0])
    }
    # @ 글자 아래 4에 연다. 화면 아래가 모자라면 위로 뒤집혀 고치는 줄을 가리지 않는다
    $rect = $Session.Box.GetRectFromCharacterIndex($context.Start)
    $ui.Popup.PlacementTarget = $Session.Box
    $ui.Popup.PlacementRectangle = if ($rect.IsEmpty) { [Windows.Rect]::Empty } else { [Windows.Rect]::new($rect.X, $rect.Y - 4, 1, $rect.Height + 8) }
    $ui.Open = $true
    Set-WtPlanPopup $ui.Popup $true
}
function Hide-WtPlanSuggest {
    $ui = $script:form.Suggest
    if (-not $ui -or -not $ui.Open) { return }
    $ui.Open = $false
    Set-WtPlanPopup $ui.Popup $false
}
# 본문이 스크롤됐다. @ 줄이 보이면 메뉴를 따라 옮기고, 화면 밖으로 나가면 닫는다
function Move-WtPlanSuggest {
    $form = $script:form
    if (-not $form.Edit -or -not $form.Suggest -or -not $form.Suggest.Open) { return }
    $scroll = $form.Tabs[$form.Tab].Scroll
    $context = Get-WtPlanSuggestContext $form.Edit
    if ($context) {
        $rect = $form.Edit.Box.GetRectFromCharacterIndex($context.Start)
        try { $top = $form.Edit.Box.TranslatePoint([Windows.Point]::new(0, $rect.Y), $scroll).Y } catch { $top = -1000 }
        if (-not $rect.IsEmpty -and $top + $rect.Height -gt 0 -and $top -lt $scroll.ViewportHeight) {
            # 팝업은 기준 요소가 움직여도 제자리라, 어긋남 값을 건드려 자리를 다시 잡게 한다
            $popup = $form.Suggest.Popup
            $popup.HorizontalOffset += 0.5; $popup.HorizontalOffset -= 0.5
            return
        }
    }
    Hide-WtPlanSuggest
}
# 포커스는 고치는 칸에 두고(목록은 포커스를 받지 않음) 위아래, Enter, Tab, Esc는 칸이 받아 넘긴다
function Get-WtPlanSuggestUi {
    $form = $script:form
    if ($form.Suggest) { return $form.Suggest }
    $popup = [Windows.Controls.Primitives.Popup]::new()
    $popup.StaysOpen = $true; $popup.AllowsTransparency = $true; $popup.Placement = 'Bottom'; $popup.HorizontalOffset = -12
    $border = [Windows.Controls.Border]::new(); Set-WtStyle $border 'Plan.Suggest'
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.SuggestList'
    $list.Focusable = $false
    [Windows.Automation.AutomationProperties]::SetName($list, '넣을 자리표 고르기')
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $item = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if ($item -and $script:form.Edit) { $e.Handled = $true; Select-WtPlanSuggest $script:form.Edit $item.DataContext }
        })
    $border.Child = $list
    $popup.Child = $border
    [void]$form.Root.Children.Add($popup)
    $form.Suggest = @{ Popup = $popup; List = $list; Open = $false; Sign = '' }
    $form.Suggest
}
# 마우스로 골랐다. 목록은 포커스를 받지 않아 조합이 이어지므로, 포커스를 잠깐 떼어 조합을 끝낸 뒤 @ 글 전체를 바꾼다
function Select-WtPlanSuggest($Session, $Item) {
    if ($Session.Composing) {
        $Session.Picking = $true   # 포커스를 떼는 동안 중간 글(@패)을 저장하지 않는다
        try { [Windows.Input.Keyboard]::ClearFocus(); [void]$Session.Box.Focus() } finally { $Session.Picking = $false }
        $Session.Composing = $false
        if ($Session.Renumber) { Update-WtPlanSessionNumbers $Session }
    }
    Complete-WtPlanSuggest $Session $Item
}
function Complete-WtPlanSuggest($Session, $Item) {
    Hide-WtPlanSuggest
    if (-not $Item -or $Session.Closed) { return }
    $context = Get-WtPlanSuggestContext $Session
    if ($context) { Set-WtPlanInserted $Session $Item $context.Start ($Session.Box.CaretIndex - $context.Start) }
}
# 고른 것을 그 자리(길이만큼은 갈아 끼움)에 넣는다
function Set-WtPlanInserted($Session, $Item, [int]$Start, [int]$Length) {
    $insert = $Item.Insert
    if ($Item.Id) { $number = [array]::IndexOf([object[]]$Session.Edit.Ids, $Item.Id) + 1; if (-not $number) { return }; $insert = "{${number}단계}" }
    $box = $Session.Box
    $box.BeginChange()
    try {
        $box.Select($Start, $Length)
        $box.SelectedText = $insert
        $box.Select($Start + $insert.Length, 0)
    } finally { $box.EndChange() }
    [void]$box.Focus()
}
# 메뉴에서 고른 자리표를 커서 자리에 넣는다(고른 글이 있으면 그 글 대신, 커서가 빈칸이나 자리표 안이면 그것 대신)
function Add-WtPlanInsert($Box, $Item) {
    $session = Open-WtPlanTyping $Box
    if (-not $session -or $session.Closed -or -not $session.Edit) { return }
    Hide-WtPlanSuggest
    $start = $Box.SelectionStart; $end = $start + $Box.SelectionLength
    $token = Get-WtPlanBoxToken $Box
    if ($token -and ($end -gt $start -or ($start -gt $token.Start -and $end -lt $token.Start + $token.Length))) { $start = $token.Start; $end = $start + $token.Length }
    Set-WtPlanInserted $session $Item $start ($end - $start)
}
function New-WtPlanInsertEntries($Box) {
    $cell = if ($Box.Tag.ContainsKey('Kind')) { $Box.Tag } else { $Box.Tag.Cell }
    $session = Get-WtPlanBoxSession $Box
    $ids = if ($session -and $session.Edit) { $session.Edit.Ids } else { $script:form.Ids }
    foreach ($one in (Get-WtPlanInsertItems $ids $cell.Step)) {
        if ($one.Line) { [Windows.Controls.Separator]::new() }
        $entry = New-WtMenuItem $one.Label { param($v) Add-WtPlanInsert $v.Box $v.Item } @{ Box = $Box; Item = $one }
        $entry.InputGestureText = if ($one.Note.Length -gt 24) { $one.Note.Substring(0, 23) + [char]0x2026 } else { $one.Note }
        $entry
    }
}
# 단계 다루기의 자리표 단추
function Open-WtPlanInsertMenu($Button) {
    $edit = $script:form.Edit
    if (-not $edit) { return }
    $menu = New-WtHomePinContextMenu
    foreach ($entry in (New-WtPlanInsertEntries $edit.Box)) { [void]$menu.Items.Add($entry) }
    $Button.ContextMenu = $menu
    Open-WtButtonMenu $Button
}
function Invoke-WtPlanSuggestKey($Session, $Key, [bool]$Ctrl, [bool]$Shift, [bool]$Alt) {
    if ($Ctrl -or $Alt) { return $false }
    $list = $script:form.Suggest.List
    $count = $list.Items.Count
    switch ($Key) {
        'Down' { $list.SelectedIndex = ($list.SelectedIndex + 1) % $count; $list.ScrollIntoView($list.SelectedItem); return $true }
        'Up' { $list.SelectedIndex = ($list.SelectedIndex - 1 + $count) % $count; $list.ScrollIntoView($list.SelectedItem); return $true }
        'Escape' {
            $context = Get-WtPlanSuggestContext $Session
            $Session.Dismissed = if ($context) { $context.Start } else { -1 }
            Hide-WtPlanSuggest
            return $true
        }
    }
    if ($Key -in 'Return', 'Tab' -and -not $Shift) { Complete-WtPlanSuggest $Session $list.SelectedItem; return $true }
    $false
}

# ---- 우클릭 메뉴
# 글 상자의 메뉴와 단계의 메뉴는 하나씩 만들어 같이 쓰고, 열 때마다 누른 자리의 것으로 채운다
function Initialize-WtPlanMenus {
    $form = $script:form
    $form.BoxMenu = New-WtHomePinContextMenu
    $form.StepMenu = New-WtHomePinContextMenu
    $form.Root.Add_ContextMenuOpening({
            param($s, $e)
            $box = $e.OriginalSource
            while ($box -and $box -isnot [Windows.Controls.TextBox]) { $box = Get-WtPlanParent $box; if ([object]::ReferenceEquals($box, $s)) { $box = $null } }
            if ($box) { if ([object]::ReferenceEquals($box.ContextMenu, $script:form.BoxMenu)) { Hide-WtPlanSuggest; Update-WtPlanBoxMenu $box } ; return }
            $id = Find-WtPlanStepId $e.OriginalSource
            if ($id -and $script:form.Steps) {
                $hit = $null
                $cell = Find-WtPlanCell $e.OriginalSource
                if ($cell -and $cell.View -and $e.CursorLeft -ge 0) { $hit = Get-WtPlanHit $cell ([Windows.Input.Mouse]::GetPosition($cell.View)) }
                Update-WtPlanStepMenu $id $hit
                if (-not $script:form.StepMenu.Items.Count) { $e.Handled = $true }
            }
        })
}
function Get-WtPlanBoxToken($Box) {
    $session = Get-WtPlanBoxSession $Box
    $edit = if ($session -and $session.Edit) { $session.Edit } else { [pscustomobject]@{ Ids = $script:form.Ids } }
    $from = $Box.SelectionStart; $to = $from + $Box.SelectionLength
    foreach ($token in (Find-WtWorkplanEditTokens $edit $Box.Text)) { if ($from -ge $token.Start -and $to -le $token.Start + $token.Length) { return $token } }
}
function Update-WtPlanBoxMenu($Box) {
    $form = $script:form
    $menu = $form.BoxMenu
    $menu.Items.Clear()
    $session = Get-WtPlanBoxSession $Box
    $line = Get-WtPlanCaretLine $session
    $token = Get-WtPlanBoxToken $Box
    $clip = $false
    try { $clip = [Windows.Clipboard]::ContainsText() } catch { }
    if (-not $form.ReadOnly) {
        if ($line) { [void]$menu.Items.Add((New-WtMenuItem $(if ($line.Command) { '글로 바꾸기' } else { '명령어 줄로 바꾸기' }) { Switch-WtPlanLineCommand })) }
        [void]$menu.Items.Add((New-WtSubmenuItem '자리표 넣기' -Fill { param($v) New-WtPlanInsertEntries $v } -Value $Box))
        if ($token -and $token.Kind -in 'blank', 'site') { [void]$menu.Items.Add((New-WtMenuItem $(if ($token.Kind -eq 'blank') { '현장 빈칸으로 바꾸기' } else { '빈칸으로 바꾸기' }) { param($v) Switch-WtPlanBlank $v } $Box)) }
        [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    }
    foreach ($spec in @('Cut', '잘라내기', 'Ctrl+X'), @('Copy', '복사', 'Ctrl+C'), @('Paste', '붙여넣기', 'Ctrl+V'), $null, @('SelectAll', '모두 선택', 'Ctrl+A')) {
        if (-not $spec) { [void]$menu.Items.Add([Windows.Controls.Separator]::new()); continue }
        $why = switch ($spec[0]) {
            { $_ -in 'Cut', 'Paste' } { if ($form.ReadOnly) { '읽기만 할 수 있습니다' } }
            { $_ -in 'Cut', 'Copy' } { if (-not $Box.SelectionLength) { '글을 먼저 선택하세요' } }
            'Paste' { if (-not $clip) { '붙여넣을 글이 없습니다' } }
        }
        $item = New-WtMenuItem $spec[1] { param($v) $target = $v.Box; [void]$target.Focus(); switch ($v.What) { 'Cut' { $target.Cut() } 'Copy' { $target.Copy() } 'Paste' { $target.Paste() } 'SelectAll' { $target.SelectAll() } } } @{ Box = $Box; What = $spec[0] }
        $item.InputGestureText = $spec[2]
        $item.IsEnabled = -not $why
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        if ($why) { $item.ToolTip = @($why)[0] }
        [void]$menu.Items.Add($item)
    }
}
# 커서가 있는 빈칸([   ])과 현장 빈칸({현장})을 서로 바꾼다
function Switch-WtPlanBlank($Box) {
    $token = Get-WtPlanBoxToken $Box
    if (-not $token -or $token.Kind -notin 'blank', 'site') { return }
    $Box.BeginChange()
    try { $Box.Select($token.Start, $token.Length); $Box.SelectedText = if ($token.Kind -eq 'blank') { '{현장}' } else { '[   ]' }; $Box.Select($Box.SelectionStart + $Box.SelectionLength, 0) } finally { $Box.EndChange() }
}
# 단계의 우클릭: 누른 줄(명령, 글), 위와 아래에 추가, 위로와 아래로, 삭제. 구간은 번호 옆의 단추로 바꾼다
function Update-WtPlanStepMenu([string]$Id, $Hit) {
    $form = $script:form
    $menu = $form.StepMenu
    $menu.Items.Clear()
    if ($form.ReadOnly -or -not $form.Numbers.ContainsKey($Id)) { return }
    $index = $form.Numbers[$Id] - 1
    $step = $form.Plan.steps[$index]
    $act = { param($v) Invoke-WtPlanOn 'Act' $v.What, $v.Arg }
    if ($Hit -and $Hit.Line -lt $step.lines.Count) {
        $line = $step.lines[$Hit.Line]
        if (([string]$line.text).Trim()) {
            $isCommand = [bool](Test-WtWorkplanCommand $line)
            [void]$menu.Items.Add((New-WtMenuItem $(if ($isCommand) { '글로 바꾸기' } else { '명령어 줄로 바꾸기' }) $act @{ What = 'command'; Arg = @{ Key = "steps/$Id/lines"; Line = $Hit.Line; Command = -not $isCommand; Text = [string]$line.text } } -Icon 0xE756))
            [void]$menu.Items.Add([Windows.Controls.Separator]::new())
        }
    }
    [void]$menu.Items.Add((New-WtMenuItem '위에 단계 추가' $act @{ What = 'insert'; Arg = @{ Before = $Id } } -Icon 0xE710))
    [void]$menu.Items.Add((New-WtMenuItem '아래에 단계 추가' $act @{ What = 'insert'; Arg = @{ After = $Id } } -Icon 0xE710))
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    $up = New-WtMenuItem '위로' $act @{ What = 'shift'; Arg = @($Id, -1) } -Icon 0xE74A; $up.InputGestureText = 'Alt+↑'
    $down = New-WtMenuItem '아래로' $act @{ What = 'shift'; Arg = @($Id, 1) } -Icon 0xE74B; $down.InputGestureText = 'Alt+↓'
    foreach ($pair in @($up, ($index -gt 0), '맨 위 단계입니다.'), @($down, ($index -lt $form.Plan.steps.Count - 1), '맨 아래 단계입니다.')) {
        $pair[0].IsEnabled = $pair[1]
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
        if (-not $pair[1]) { $pair[0].ToolTip = $pair[2] }
        [void]$menu.Items.Add($pair[0])
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMenuItem '삭제' $act @{ What = 'remove'; Arg = $Id } -Icon 0xE74D -Danger))
}
function Open-WtPlanPhaseMenu($Cell) {
    $form = $script:form
    if ($form.ReadOnly -or -not $form.Numbers.ContainsKey($Cell.Step)) { return }
    $now = $form.Plan.steps[$form.Numbers[$Cell.Step] - 1].phase
    $menu = New-WtHomePinContextMenu
    foreach ($name in $script:phases) { [void]$menu.Items.Add((New-WtMenuItem $name { param($v) Invoke-WtPlanOn 'Act' 'set', $v } @{ Key = $Cell.Key; Value = $name } -Checked:($now -ceq $name))) }
    $menu.Tag = $Cell.Button
    $menu.Add_Closed({ param($s, $e) $s.Tag.ContextMenu = $null })   # 남겨 두면 다음 우클릭이 옛 메뉴를 연다
    $Cell.Button.ContextMenu = $menu
    Open-WtButtonMenu $Cell.Button
}

# ---- 포커스와 보던 자리
# 포커스가 있는 칸의 키. 없으면 빈 글
function Get-WtPlanFocusKey { $cell = Find-WtPlanCell ([Windows.Input.Keyboard]::FocusedElement); if ($cell) { $cell.Key } else { '' } }
# 포커스가 있던 요소가 없어졌는지(빠졌거나 숨음). 그러면 단축키와 화살표가 화면에 오지 않는다
function Test-WtPlanFocusLost {
    $element = [Windows.Input.Keyboard]::FocusedElement
    if ($null -eq $element -or $element -is [Windows.Window]) { return $true }
    if ($element -isnot [Windows.UIElement]) { return $false }
    $source = [Windows.PresentationSource]::FromVisual($element)
    -not $element.IsVisible -or -not $source -or [object]::ReferenceEquals($source.RootVisual, $element)
}
# 그 칸(없으면 지금 탭의 첫 칸)에 포커스를 둔다. 여러 줄 칸은 열지 않고 보는 단추에 둔다
function Set-WtPlanCellFocus([string]$Key) {
    $form = $script:form
    if (-not $form.Plan) { return }
    $cell = Get-WtPlanCell $Key
    if (-not $cell) { $cell = switch ($form.Tab) { 'info' { $form.Cells['title'] } 'impact' { $form.Cells['risk'] } }; if (-not $cell) { if ($form.StepEnd) { [void]$form.StepEnd.Focus() }; return } }
    Show-WtPlanPlace $cell
    $form.Quiet = $true
    try { $target = if ($cell.Box) { $cell.Box } elseif ($cell.View) { $cell.View } elseif ($cell.Button) { $cell.Button } else { $cell.Choice[0] }; [void]$target.Focus() } finally { $form.Quiet = $false }
}
function Restore-WtPlanFocus([string]$Key) {
    $form = $script:form
    if (-not (Test-WtPlanFocusLost) -or $form.Edit -or -not $form.Root.IsVisible) { return }
    Set-WtPlanCellFocus $Key
}
# 화면이 숨기 전에: 고치던 칸(포커스가 떠나며 막 닫힌 칸 포함)과 커서를 기억한다
function Save-WtPlanPlace {
    $form = $script:form
    if ($form.Edit) { $form.At = @{ Plan = [string]$form.Plan.id; Key = $form.Edit.Cell.Key; Caret = $form.Edit.Box.CaretIndex }; return }
    $form.At = if ($form.Left -and $form.Plan -and $form.Left.Plan -ceq $form.Plan.id -and [Environment]::TickCount64 - $form.Left.Tick -lt 1500) { $form.Left } else { $null }
}
# 다시 보이면: 고치던 칸을 다시 열어 그 커서에 둔다. 그사이 다른 계획서를 열었거나 다른 글 칸에 포커스가 있으면 두지 않는다
function Restore-WtPlanPlace {
    $form = $script:form
    $at = $form.At; $form.At = $null
    if (-not $at -or -not $form.Plan -or $form.Plan.id -cne $at.Plan -or $form.ReadOnly -or -not $form.Root.IsVisible) { return }
    $focus = [Windows.Input.Keyboard]::FocusedElement
    if ($focus -is [Windows.Controls.Primitives.TextBoxBase] -and $focus.IsVisible) { return }
    if (Open-WtPlanCell $at.Key) { $box = $form.Cells[$at.Key].Box; if ($box) { $box.Select([Math]::Min($at.Caret, $box.Text.Length), 0) } }
}

Export-ModuleMember -Function New-WtPlanForm, Get-WtPlanForm, Set-WtPlanForm, Set-WtPlanFormPlan, Update-WtPlanForm, Set-WtPlanFormIssues, Set-WtPlanFormFound, Show-WtPlanTarget, Show-WtPlanStep, Set-WtPlanCellFocus, Get-WtPlanFocusKey,
    Open-WtPlanCell, Close-WtPlanCell, Get-WtPlanDraft, Get-WtPlanOpenCell, Test-WtPlanDateOpen, Test-WtPlanDateTyping, Test-WtPlanDateBroken, Test-WtPlanDateReady, Use-WtPlanDateBehind, Set-WtPlanRaw, Sync-WtPlanSession,
    Get-WtPlanValueAt, Get-WtPlanRowsOf, Get-WtPlanChange, Test-WtPlanFocusLost, Get-WtPlanFieldLabel, Set-WtPlanLineCommand, Restore-WtPlanFocus, Save-WtPlanPlace, Restore-WtPlanPlace, Complete-WtPlanBuild
