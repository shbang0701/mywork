# 작업계획서의 오른쪽 카드: 확인(내기 전에 찾은 잘못과 빠진 것, 만든 파일)과 단계(목차)를 오간다.
# 그리기만 한다. 누른 것은 On으로 알리고, 그 자리로 가는 것과 계획서를 고치는 일은 Workplan.psm1이 한다.
#   New-WtPlanSide -On @{ Issue { param($Issue) }, Date { }, Allow { param($Issues) }, Convert { param($Check) }, Go { param($Id) }, Act { param($What, $Arg) }, File { param($What, $Path) } }
#   Update-WtPlanChecks, Update-WtPlanOutline, Set-WtPlanOutlineCurrent

$ErrorActionPreference = 'Stop'

$script:side = $null
$script:checkLimit = 30   # 확인 하나에 처음 보이는 줄 수. 더 있으면 「n건 더」

function New-WtPlanSide([hashtable]$On) {
    $checks = [Windows.Controls.StackPanel]::new(); Set-WtStyle $checks 'Plan.Checks'
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.Focusable = $false; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $scroll.Content = $checks
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.Outline'
    [Windows.Automation.AutomationProperties]::SetName($list, '단계 목차')
    $line = [Windows.Controls.Border]::new(); Set-WtStyle $line 'Plan.InsertLine'; $line.VerticalAlignment = 'Top'; $line.Visibility = 'Collapsed'
    $outline = [Windows.Controls.Grid]::new()
    foreach ($x in $list, $line) { [void]$outline.Children.Add($x) }
    $outline.Visibility = 'Collapsed'
    $body = [Windows.Controls.Grid]::new()
    foreach ($x in $scroll, $outline) { [void]$body.Children.Add($x) }
    $root = New-WtSidePanel -Content $body -Side Right -Key 'workplan.sideCollapsed' -Title '확인' -Width 288

    # 머리의 제목 자리에 확인 n과 단계 n을 오가는 단추를 둔다
    $head = $root.FindName('Header')
    $root.FindName('Title').Visibility = 'Collapsed'
    $tabs = [Windows.Controls.Border]::new(); Set-WtStyle $tabs 'Plan.SideTabs'
    $row = New-WtStack Horizontal
    $tabs.Child = $row
    $script:side = @{ Root = $root; Checks = $checks; Scroll = $scroll; List = $list; Outline = $outline; Line = $line; Tabs = @{}; Counts = @{}; On = $(if ($On) { $On } else { @{} })
        Sign = ''; More = [Collections.Generic.HashSet[string]]::new(); Rows = [Collections.Generic.List[object]]::new(); Builds = [Collections.Generic.List[object]]::new(); BuildKey = ''; BuildFound = @{}; Plan = $null; Numbers = $null; ReadOnly = $false; Items = @(); Press = $null; Drag = $null; Timer = $null; Filling = $false }
    foreach ($pair in @('checks', '확인'), @('steps', '단계')) {
        $tab = [Windows.Controls.RadioButton]::new(); Set-WtStyle $tab 'Plan.SideTab'
        $tab.GroupName = 'PlanSide'; $tab.Tag = $pair[0]
        $text = New-WtStack Horizontal
        $label = [Windows.Controls.TextBlock]::new(); $label.Text = $pair[1]; $label.VerticalAlignment = 'Center'
        $count = New-WtText '' 'Plan.SideTabCount'
        foreach ($x in $label, $count) { [void]$text.Children.Add($x) }
        $tab.Content = $text
        [Windows.Automation.AutomationProperties]::SetName($tab, $pair[1])
        $script:side.Tabs[$pair[0]] = $tab; $script:side.Counts[$pair[0]] = $count
        $tab.IsChecked = $pair[0] -eq 'checks'
        $tab.Add_Checked({ param($s, $e) Set-WtPlanSideTab ([string]$s.Tag) })
        [void]$row.Children.Add($tab)
    }
    [Windows.Controls.DockPanel]::SetDock($tabs, 'Left')
    $head.Children.Insert(1, $tabs)

    $list.Add_PreviewMouseLeftButtonDown({ param($s, $e) $script:side.Press = @{ Item = (Get-WtPlanOutlineItem $e.OriginalSource); At = $e.GetPosition($s) } })
    $list.Add_PreviewMouseMove({
            param($s, $e)
            $press = $script:side.Press
            if (-not $press -or $e.LeftButton -ne 'Pressed' -or -not $press.Item -or $script:side.ReadOnly) { return }
            $y = $e.GetPosition($s).Y
            if (-not $script:side.Drag) {
                if ([Math]::Abs($y - $press.At.Y) -lt 5) { return }
                Start-WtPlanOutlineDrag $press.Item.Id
                if (-not $script:side.Drag) { return }
            }
            Move-WtPlanOutlineDrag $y
            $e.Handled = $true
        })
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $press = $script:side.Press
            $script:side.Press = $null
            if ($script:side.Drag) { Stop-WtPlanOutlineDrag; $s.ReleaseMouseCapture(); $e.Handled = $true; return }
            if ($press -and $press.Item) { Invoke-WtPlanSideOn 'Go' $press.Item.Id }
        })
    $list.Add_LostMouseCapture({ $script:side.Drag = $null; $script:side.Line.Visibility = 'Collapsed'; if ($script:side.Timer) { $script:side.Timer.Stop() } })
    $list.Add_PreviewKeyDown({ param($s, $e) if (Invoke-WtPlanOutlineKey $e.Key $e.SystemKey (Get-WtKeyModifiers)) { $e.Handled = $true } })
    $root
}

function Invoke-WtPlanSideOn([string]$Name, [object[]]$Arguments = @()) { $handler = $script:side.On[$Name]; if ($handler) { & $handler @Arguments } }
function Set-WtPlanSideTab([string]$Name) {
    $script:side.Scroll.Visibility = if ($Name -eq 'checks') { 'Visible' } else { 'Collapsed' }
    $script:side.Outline.Visibility = if ($Name -eq 'checks') { 'Collapsed' } else { 'Visible' }
}

# 창이 좁아 본문 위에 겹쳐 열려 있으면 접는다(누른 자리를 가리지 않게). 접힘 설정은 그대로 둔다
function Hide-WtPlanSideOverlay {
    $root = $script:side.Root
    $expanded = $root.FindName('Expanded')
    if ($expanded.Visibility -ne 'Visible' -or $root.ActualWidth -ge $expanded.ActualWidth -or -not $expanded.ActualWidth) { return }
    $was = Get-WtSetting 'workplan.sideCollapsed'
    $root.FindName('Collapse').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    Set-WtSetting 'workplan.sideCollapsed' $was -UiState -Deferred
}

# ---- 확인
# 오늘과의 간격: 오늘, 5일 뒤, 86일 지남
function Format-WtPlanGap([datetime]$Date, [datetime]$Today) {
    $days = ($Date.Date - $Today.Date).Days
    if ($days -eq 0) { '오늘' } elseif ($days -gt 0) { "${days}일 뒤" } else { "$(-$days)일 지남" }
}

# 확인 줄 앞에 둘 자리 이름
function Get-WtPlanIssuePlace($Issue) {
    if ($Issue.Step) { return "$($script:side.Numbers[$Issue.Step])단계" }
    switch ([string]$Issue.Scope) { 'impacts' { return '영향' } 'tests' { return '테스트' } { $_ -in 'extra', 'custom' } { return '확장' } }
    if ($Issue.Tab -ceq 'impact') { '원복' } else { '기본' }
}
# 확인 줄에 보일 글: 빈칸은 칸 이름, 나머지는 걸린 글이 든 줄(길면 걸린 글의 앞부터)
function Get-WtPlanIssueText($Issue) {
    $side = $script:side
    if ($Issue.Check -ceq '빈칸' -and (-not $Issue.Length -or (-not $Issue.Step -and ([string]$Issue.Text).Trim() -ceq $Issue.Match))) { return Get-WtPlanFieldLabel $Issue.Field }
    $raw = [string]$Issue.Text
    $plain = $Issue.Scope -ceq 'plan' -or $Issue.Field -ceq 'who'
    $show = { param($text) if ($plain) { $text } else { @(Split-WtWorkplanText $text $side.Plan $side.Numbers | ForEach-Object Text) -join '' } }
    $whole = & $show $raw
    if ($whole.Length -le 18 -or $null -eq $Issue.Start -or $Issue.Check -ceq '요일') { return $whole }
    $from = [int]$Issue.Start
    while ($from -gt 0 -and $raw[$from - 1] -notin ' ', '/', "`t") { $from-- }
    $tail = $raw.Substring($from)
    $end = $tail.IndexOf(' ')
    # 걸린 글이 다른 글자와 붙은 낱말이면(cfg_20261120.tar.gz) 그 낱말만
    if ($end -gt 0 -and $Issue.Match.IndexOf(' ') -lt 0 -and $end -gt ($Issue.Start - $from) + $Issue.Length) { $tail = $tail.Substring(0, $end) }
    & $show $tail
}

# -OnClick: 누르면 그 자리로 가는 머리(작업 일시)
function Add-WtPlanCheckHead([string]$Level, [string]$Title, [string]$Count, [string]$Tip, [scriptblock]$OnClick) {
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Plan.CheckHead'
    $icon = New-WtIcon $(switch ($Level) { 'error' { 0xEB90 } 'warning' { 0xE814 } default { 0xEC61 } })
    Set-WtStyle $icon $(if ($Level -in 'error', 'warning') { "Plan.CheckIcon.$Level" } else { 'Plan.CheckIcon' })
    [Windows.Automation.AutomationProperties]::SetName($icon, $(switch ($Level) { 'error' { '오류' } 'warning' { '경고' } default { '정상' } }))
    $number = New-WtText $Count 'Plan.CheckCount'
    [Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [Windows.Controls.DockPanel]::SetDock($number, 'Right')
    foreach ($x in $icon, $number, (New-WtText $Title 'Plan.CheckTitle')) { [void]$head.Children.Add($x) }
    if ($Tip) { $head.ToolTip = $Tip }
    if (-not $OnClick) { [void]$script:side.Checks.Children.Add($head); return }
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Plan.CheckHeadButton'
    $button.Content = $head
    [Windows.Automation.AutomationProperties]::SetName($button, "$Title $Count")
    $button.Add_Click($OnClick)
    [void]$script:side.Checks.Children.Add($button)
}
function Add-WtPlanCheckLine { $line = [Windows.Controls.Border]::new(); Set-WtStyle $line 'Plan.CheckLine'; [void]$script:side.Checks.Children.Add($line) }

function Add-WtPlanCheckRow($Issue, [string]$Place, [string]$Text, [bool]$Allow) {
    $row = (Get-WtStyleDictionary Document)['Plan.CheckRowBody'].LoadContent()
    $button = $row.FindName('Row'); $allowButton = $row.FindName('Allow')
    $row.FindName('Place').Text = $Place
    $row.FindName('Text').Text = $Text
    $button.ToolTip = $Text
    [Windows.Automation.AutomationProperties]::SetName($button, "$Place $Text")
    # 단추와 메뉴는 확인 결과가 아니라 줄을 든다. 결과는 다시 볼 때마다 새것이라(든 글이 바뀜) 누를 때 줄의 지금 것을 쓴다
    $entry = @{ Issue = $Issue; Index = -1; Button = $button; Allow = $(if ($Allow) { $allowButton }) }
    $button.Tag = $entry
    $button.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'Issue' @(, $s.Tag.Issue) })
    if ($Allow) {
        $allowButton.Tag = $entry
        [Windows.Automation.AutomationProperties]::SetName($allowButton, "괜찮음 $Place $Text")
        $allowButton.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'Allow' @(, $s.Tag.Issue) })
        $button.ContextMenu = New-WtHomePinContextMenu
        [void]$button.ContextMenu.Items.Add((New-WtMenuItem '괜찮음' { param($v) Invoke-WtPlanSideOn 'Allow' @(, $v.Issue) } $entry))
    } else { $allowButton.Visibility = 'Collapsed' }
    [void]$script:side.Checks.Children.Add($row)
    $script:side.Rows.Add($entry)
}

<#
확인을 다시 그린다. 보일 것이 그대로면 손대지 않는다.
맨 위는 늘 작업 일시 줄, 그다음 걸린 확인(차례대로), 끝에 깨끗한 단계 참조와 날짜, 만든 파일
#>
function Update-WtPlanChecks($Plan, [object[]]$Issues, $Counts, [datetime]$Today, [bool]$ReadOnly) {
    $side = $script:side
    $side.Plan = $Plan; $side.ReadOnly = $ReadOnly
    $side.Numbers = if ($Plan) { Get-WtWorkplanNumbers $Plan }
    $side.Counts['checks'].Text = if ($Plan) { [string]$Issues.Count } else { '' }
    $list = @(foreach ($issue in $Issues) { @{ Issue = $issue; Place = (Get-WtPlanIssuePlace $issue); Text = $(if ($null -eq $issue.Start) { [string]$issue.Text } else { Get-WtPlanIssueText $issue }) } })
    # 바꿀 수 있는 것이 하나라도 있는 확인만 한꺼번에 바꾸는 단추를 둔다(그 번호의 단계가 없음, 자리표를 쓰지 않는 칸이면 없음)
    $convert = @{}
    if ($Plan -and -not $ReadOnly) { foreach ($check in (Get-WtWorkplanChecks)) { if ($check.Convert) { $convert[$check.Name] = Test-WtWorkplanConvert $Plan @($Issues | Where-Object Check -CEQ $check.Name) } } }
    $sign = if ($Plan) {
        "$(@($convert.Keys | Sort-Object | ForEach-Object { "$_$($convert[$_])" }) -join ',')|$($Plan.schedule.startDate)|$($Plan.schedule.endDate)|$($Today.Ticks)|$ReadOnly|$($Counts.Dates),$($Counts.Refs),$($Counts.Sites)|$(@($Plan.builds | ForEach-Object { "$($_.formatId)$($_.n)@$($_.at)" }) -join ';')|$(@($side.More) -join ',')|" +
        (@($list | ForEach-Object { "$($_.Issue.Check)/$($_.Issue.Level)/$($_.Issue.Key)/$($_.Issue.Line)/$($_.Issue.Start)/$($_.Issue.Length)/$($_.Place)/$($_.Text)" }) -join "`n")
    } else { '' }
    if ($side.Sign -ceq $sign) {
        # 같은 줄이어도 결과 객체는 새것이다(저장한 글 전체가 든다): 누를 때 쓸 것만 바꾼다
        foreach ($row in $side.Rows) { $match = $list[$row.Index]; if ($match) { $row.Issue = $match.Issue } }
        return
    }
    $side.Sign = $sign
    $focusAt = -1
    for ($i = 0; $i -lt $side.Rows.Count; $i++) { if ($side.Rows[$i].Button.IsKeyboardFocused -or ($side.Rows[$i].Allow -and $side.Rows[$i].Allow.IsKeyboardFocused)) { $focusAt = $i } }
    $inside = $side.Checks.IsKeyboardFocusWithin
    $side.Checks.Children.Clear(); $side.Rows.Clear(); $side.Builds.Clear()
    if (-not $Plan) { return }

    $info = Get-WtWorkplanScheduleInfo $Plan $Today
    $dateIssues = @($list | Where-Object { $_.Issue.Check -ceq '작업 일시' })
    $level = if (@($dateIssues | Where-Object { $_.Issue.Level -ceq 'error' }).Count) { 'error' } elseif ($dateIssues.Count) { 'warning' } else { '' }
    if ($null -eq $info.StartDate) { Add-WtPlanCheckHead $level '작업 일시 없음' '' '' { Invoke-WtPlanSideOn 'Date' } }
    else {
        $gap = switch ($info.State) { 'active' { '진행 중' } 'past' { Format-WtPlanGap $info.EffectiveEndDate $Today } default { Format-WtPlanGap $info.StartDate $Today } }
        Add-WtPlanCheckHead $level (Format-WtDate $info.StartDate -Kind text -End $info.EffectiveEndDate) $gap (Format-WtDate $info.StartDate 'yyyy-MM-dd (ddd)') { Invoke-WtPlanSideOn 'Date' }
    }
    # 머리가 이미 말한 「작업 일시 없음」은 줄로 되풀이하지 않는다
    foreach ($one in $dateIssues) { if ($null -ne $info.StartDate -or $one.Issue.Field -cne 'startDate') { Add-WtPlanIndexedRow $list $one $false } }

    foreach ($check in (Get-WtWorkplanChecks)) {
        if ($check.Name -ceq '작업 일시') { continue }
        $found = @($list | Where-Object { $_.Issue.Check -ceq $check.Name })
        $sites = $check.Name -ceq '빈칸' -and $Counts.Sites
        if (-not $found.Count -and -not $sites) { continue }
        Add-WtPlanCheckLine
        if ($found.Count) {
            Add-WtPlanCheckHead $found[0].Issue.Level $check.Name ([string]$found.Count) ''
            $shown = if ($side.More.Contains($check.Name)) { $found.Count } else { [Math]::Min($script:checkLimit, $found.Count) }
            for ($i = 0; $i -lt $shown; $i++) { Add-WtPlanIndexedRow $list $found[$i] ($check.Allow -and -not $ReadOnly) }
            if ($shown -lt $found.Count) {
                $more = New-WtButton "$($found.Count - $shown)건 더" -Kind Link; Set-WtStyle $more 'Plan.CheckMore'; $more.Tag = $check.Name
                $more.Add_Click({ param($s, $e) [void]$script:side.More.Add([string]$s.Tag); Invoke-WtPlanSideOn 'Again' })
                [void]$side.Checks.Children.Add($more)
            }
            if ($convert[$check.Name]) {
                $all = New-WtButton $(if ($check.Convert -ceq 'date') { '모두 작업일로' } else { '모두 잇기' }); Set-WtStyle $all 'Plan.CheckAll'; $all.Tag = $check.Name
                $all.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'Convert' ([string]$s.Tag) })
                [void]$side.Checks.Children.Add($all)
            }
        }
        if ($sites) { [void]$side.Checks.Children.Add((New-WtText "현장에서 적을 빈칸 $($Counts.Sites)" 'Plan.CheckNote')) }
    }
    $broken = @($list | ForEach-Object { $_.Issue.Check })
    $clean = @(if ('단계 참조' -cnotin $broken) { , @('단계 참조', [string]$Counts.Refs) }
        if (-not @($broken | Where-Object { $_ -cin '요일', '글로 적은 작업 일자', '지난 계획서 날짜', '다른 날짜' }).Count) { , @('날짜', [string]$Counts.Dates) })
    if ($clean.Count) { Add-WtPlanCheckLine; foreach ($pair in $clean) { Add-WtPlanCheckHead '' $pair[0] $pair[1] '' } }
    # 만든 파일: 최근에 만든 것부터. 양식을 나중에 지웠어도 이름과 경로가 이력에 있어 그대로 보인다
    Add-WtPlanCheckLine
    [void]$side.Checks.Children.Add((New-WtText "만든 파일$(if ($Plan.builds.Count) { " $($Plan.builds.Count)" })" 'Plan.BuildTitle'))
    if ($Plan.builds.Count) { foreach ($build in (Get-WtPlanBuildOrder $Plan)) { Add-WtPlanBuildRow $build $Today } }
    else { [void]$side.Checks.Children.Add((New-WtText '만든 파일이 없습니다.' 'T.CaptionMuted')) }
    Test-WtPlanBuilds
    # 누른 단추나 줄이 없어졌으면 남은 줄, 없으면 확인 탭에 포커스를 둔다
    if ($focusAt -ge 0 -and $side.Rows.Count) { [void]$side.Rows[[Math]::Min($focusAt, $side.Rows.Count - 1)].Button.Focus() }
    elseif ($inside) { [void]$side.Tabs['checks'].Focus() }
}
# 만든 파일을 최근 것부터. 같은 초에 만들었으면 나중에 적은 것이 먼저다
function Get-WtPlanBuildOrder($Plan) { $builds = @($Plan.builds); foreach ($i in (0..($builds.Count - 1) | Sort-Object -Descending { (ConvertFrom-WtStamp $builds[$_].at).UtcTicks }, { $_ })) { $builds[$i] } }
# 만든 파일 한 줄: 양식 이름과 판 번호, 만든 시각. 누르면 열고, 우클릭에 열기, 폴더에서 보기, 경로 복사
function Add-WtPlanBuildRow($Build, [datetime]$Today) {
    $path = [string]$Build.path
    $at = (ConvertFrom-WtStamp $Build.at).LocalDateTime
    $when = if ($at.Date -eq $Today.Date) { "오늘 $($at.ToString('HH:mm'))" } else { Format-WtDate $at -Kind table -Time -Today $Today }
    $name = New-WtText ([string]$Build.formatName) 'T.Body'; $name.TextWrapping = 'NoWrap'; $name.TextTrimming = 'CharacterEllipsis'
    $version = New-WtText "v$($Build.n)" 'Plan.CheckCount'; $time = New-WtText $when 'T.CaptionMuted'
    $top = [Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($version, 'Right')
    foreach ($x in $version, $name) { [void]$top.Children.Add($x) }
    $col = New-WtStack
    foreach ($x in $top, $time) { [void]$col.Children.Add($x) }
    $row = [Windows.Controls.Button]::new(); Set-WtStyle $row 'Plan.BuildRow'
    $row.Content = $col; $row.Tag = $path
    [Windows.Automation.AutomationProperties]::SetName($row, "$($name.Text) $($version.Text) $($time.Text) 열기")
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($row, $true)
    $row.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'File' @('open', [string]$s.Tag) })
    $row.ContextMenu = New-WtHomePinContextMenu
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '열기' { param($v) Invoke-WtPlanSideOn 'File' @('open', $v) } $path -Icon 0xE8A5))
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '폴더에서 보기' { param($v) Invoke-WtPlanSideOn 'File' @('reveal', $v) } $path -Icon 0xE838))
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '경로 복사' { param($v) Invoke-WtPlanSideOn 'File' @('copy', $v) } $path -Icon 0xE8C8))
    [void]$script:side.Checks.Children.Add($row)
    $script:side.Builds.Add(@{ Path = $path; Row = $row; Texts = @(@($name, 'B.Text.Primary'), @($version, 'B.Text.Tertiary'), @($time, 'B.Text.Tertiary')) })
}
# 파일이 있는지 화면 밖에서 본다. 만든 파일이 바뀌었을 때만, -Again이면 다시(탭에 들어올 때). 답이 없으면 누를 수 있게 둔다
function Test-WtPlanBuilds([switch]$Again) {
    $side = $script:side
    if (-not $side) { return }
    $paths = [string[]]@($side.Builds | ForEach-Object { $_.Path } | Select-Object -Unique)
    $key = $paths -join '|'
    Update-WtPlanBuildRows
    if (-not $paths.Count -or ($side.BuildKey -ceq $key -and -not $Again)) { return }
    $side.BuildKey = $key
    try {
        [void](Start-WtWork -Script { param($paths) $found = @{}; foreach ($path in $paths) { if ($WtCancel.Value) { break }; $found[$path] = [IO.File]::Exists($path) }; $found } -ArgumentList (, $paths) -TimeoutMs 5000 -Context $key -OnDone {
                param($w)
                if ($w.State -ne 'done' -or -not $w.Result -or $script:side.BuildKey -cne $w.Context) { return }
                foreach ($path in $w.Result.Keys) { $script:side.BuildFound[$path] = $w.Result[$path] }
                Update-WtPlanBuildRows
            })
    } catch { }   # 화면 밖 작업이 밀렸으면 누를 수 있게 둔다(열 때 알린다)
}
function Update-WtPlanBuildRows {
    foreach ($build in $script:side.Builds) {
        $gone = $script:side.BuildFound[$build.Path] -eq $false
        $build.Row.IsEnabled = -not $gone
        $build.Row.ToolTip = if ($gone) { "파일을 찾지 못했습니다. 옮기거나 지웠거나 연결되지 않은 폴더입니다.`n$($build.Path)" } else { $build.Path }
        foreach ($text in $build.Texts) { Set-WtResource $text[0] Foreground $(if ($gone) { 'B.Text.Disabled' } else { $text[1] }) }
    }
}
function Add-WtPlanIndexedRow($List, $One, [bool]$Allow) {
    Add-WtPlanCheckRow $One.Issue $One.Place $One.Text $Allow
    $script:side.Rows[$script:side.Rows.Count - 1].Index = [array]::IndexOf($List, $One)
}

# ---- 단계 목차
# 구간이 바뀔 때마다 구간 이름 줄을 둔다(섞인 순서면 같은 이름이 다시 나온다). 달라진 줄만 바꿔 고른 것과 스크롤이 그대로다
function Update-WtPlanOutline($Plan, [string]$Current) {
    $side = $script:side
    $side.Counts['steps'].Text = if ($Plan) { [string]$Plan.steps.Count } else { '' }
    $numbers = if ($Plan) { Get-WtWorkplanNumbers $Plan }
    $items = [Collections.Generic.List[object]]::new()
    $phase = $null
    $steps = if ($Plan) { $Plan.steps } else { @() }
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $step = $steps[$i]
        if ($step.phase -cne $phase) { $phase = $step.phase; $items.Add([pscustomobject]@{ Id = ''; Number = ''; Title = $phase; Name = $phase; IsHead = $true; Faint = $false }) }
        $name = [string]$step.title
        if ($name.Contains('{')) { $name = @(Split-WtWorkplanText $name $Plan $numbers | ForEach-Object Text) -join '' }
        $faint = -not $name.Trim().Length
        if ($faint) { $name = '제목 없음' }
        $items.Add([pscustomobject]@{ Id = $step.id; Number = [string]($i + 1); Title = $name; Name = "$($i + 1) $name"; IsHead = $false; Faint = $faint })
    }
    $side.Filling = $true
    try {
        $same = $side.List.ItemsSource -and $side.Items.Count -eq $items.Count
        if ($same) {
            for ($i = 0; $i -lt $items.Count; $i++) {
                $old = $side.Items[$i]; $new = $items[$i]
                if ($old.Id -cne $new.Id -or $old.Title -cne $new.Title -or $old.Number -cne $new.Number -or $old.Faint -ne $new.Faint) { $side.Items[$i] = $new }
            }
        } else {
            $side.Items = [Collections.ObjectModel.ObservableCollection[object]]::new([object[]]$items.ToArray())
            $side.List.ItemsSource = $side.Items
        }
    } finally { $side.Filling = $false }
    Set-WtPlanOutlineCurrent $Current
}
function Set-WtPlanOutlineCurrent([string]$Id) {
    $side = $script:side
    $found = $null
    foreach ($item in $side.Items) { if ($Id -and $item.Id -ceq $Id) { $found = $item; break } }
    if (-not [object]::ReferenceEquals($side.List.SelectedItem, $found)) { $side.List.SelectedItem = $found; if ($found) { $side.List.ScrollIntoView($found) } }
}
function Get-WtPlanOutlineItem($Source) {
    $container = $null
    try { $container = [Windows.Controls.ItemsControl]::ContainerFromElement($script:side.List, $Source) } catch { }
    if ($container -and -not $container.DataContext.IsHead) { $container.DataContext }
}
function Invoke-WtPlanOutlineKey($Key, $SystemKey, $Modifiers) {
    $side = $script:side
    if ($Key -eq 'System') { $Key = $SystemKey }
    if ($side.Drag -and $Key -eq 'Escape') { $side.Drag = $null; $side.Line.Visibility = 'Collapsed'; if ($side.Timer) { $side.Timer.Stop() }; $side.List.ReleaseMouseCapture(); return $true }
    $item = $side.List.SelectedItem
    if (-not $item -or $item.IsHead) { return $false }
    if ($Modifiers -eq [Windows.Input.ModifierKeys]::Alt -and $Key -in 'Up', 'Down') { if (-not $side.ReadOnly) { Invoke-WtPlanSideOn 'Act' 'shift', @($item.Id, $(if ($Key -eq 'Up') { -1 } else { 1 })); Set-WtPlanOutlineFocus $item.Id }; return $true }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::None) { return $false }
    if ($Key -eq 'Return') { Invoke-WtPlanSideOn 'Go' $item.Id; return $true }
    if ($Key -eq 'Delete') { if (-not $side.ReadOnly) { Invoke-WtPlanSideOn 'Act' 'remove', $item.Id }; return $true }
    $false
}
# 옮긴 뒤에도 목차의 그 줄에 포커스를 둔다
function Set-WtPlanOutlineFocus([string]$Id) {
    Set-WtPlanOutlineCurrent $Id
    $item = $script:side.List.SelectedItem
    if (-not $item) { return }
    $script:side.List.UpdateLayout()
    $container = $script:side.List.ItemContainerGenerator.ContainerFromItem($item)
    if ($container) { [void]$container.Focus() }
}

# 끌어 옮기기: 목차 줄의 가운데를 넘으면 그 아래. 놓을 자리(0 ~ n)를 선으로 보인다.
# 목차는 보이는 줄만 만들어 둔다(가상화): 위로 넘어간 줄은 세고, 만들어 둔 줄을 지나면 거기서 멈춘다
function Get-WtPlanOutlineEdge([double]$Y) {
    $side = $script:side
    $Y = [Math]::Max(0, [Math]::Min($Y, $side.List.ActualHeight - 1))   # 마우스를 잡은 채 목차 밖으로 나가도 보이는 끝까지
    $edge = 0; $top = 0.0; $seen = $false
    foreach ($item in $side.Items) {
        $box = $side.List.ItemContainerGenerator.ContainerFromItem($item)
        if ($seen -and -not $box) { break }
        if ($box) { $seen = $true }
        if ($item.IsHead) { continue }
        if ($box) {
            $at = $box.TranslatePoint([Windows.Point]::new(0, 0), $side.List).Y
            if ($Y -lt $at + $box.ActualHeight / 2) { return @{ Edge = $edge; Y = [Math]::Min($at, $side.List.ActualHeight - 1) } }
            $top = $at + $box.ActualHeight
        }
        $edge++
    }
    @{ Edge = $edge; Y = [Math]::Min($top, $side.List.ActualHeight - 1) }
}
function Get-WtPlanOutlineIds { @(foreach ($item in $script:side.Items) { if (-not $item.IsHead) { $item.Id } }) }
function Move-WtPlanOutlineDrag([double]$Y) {
    $side = $script:side
    if (-not $side.Drag) { return }
    $at = Get-WtPlanOutlineEdge $Y
    $side.Drag.Edge = $at.Edge
    $ids = @(Get-WtPlanOutlineIds)
    $side.Drag.Before = if ($at.Edge -lt $ids.Count) { $ids[$at.Edge] } else { '' }   # 놓기 전에 순서가 바뀌어도 그 단계 앞
    $side.Line.Margin = [Windows.Thickness]::new(8, [Math]::Max(0, $at.Y - 1), 8, 0)
    $side.Line.Visibility = 'Visible'
}
function Stop-WtPlanOutlineDrag {
    $side = $script:side
    $drag = $side.Drag
    $side.Drag = $null
    if ($side.Timer) { $side.Timer.Stop() }
    $side.Line.Visibility = 'Collapsed'
    if (-not $drag -or $drag.Edge -lt 0) { return }
    Invoke-WtPlanSideOn 'Act' 'moveBefore', @($drag.Id, $drag.Before)
}
# 마우스를 잡지 못하면 끌기를 시작하지 않는다(목록 밖에서 떼는 것을 모르게 된다)
function Start-WtPlanOutlineDrag([string]$Id) {
    if (-not (Set-WtPlanOutlineCapture)) { return }
    $script:side.Drag = @{ Id = $Id; Edge = -1; Before = '' }
    Start-WtPlanOutlineScroll
}
function Set-WtPlanOutlineCapture { $script:side.List.CaptureMouse() }
# 목차의 위아래 끝에 대고 있으면 천천히 스크롤한다
function Start-WtPlanOutlineScroll {
    $side = $script:side
    if (-not $side.Timer) {
        $side.Timer = [Windows.Threading.DispatcherTimer]::new()
        $side.Timer.Interval = [TimeSpan]::FromMilliseconds(80)
        $side.Timer.Add_Tick({ if ($script:side.Drag) { Step-WtPlanOutlineScroll ([Windows.Input.Mouse]::GetPosition($script:side.List).Y) } else { $script:side.Timer.Stop() } })
    }
    $side.Timer.Start()
}
function Step-WtPlanOutlineScroll([double]$Y) {
    $list = $script:side.List
    $down = if ($Y -lt 16) { $false } elseif ($Y -gt $list.ActualHeight - 16) { $true } else { return }
    $node = $list
    while ($node -and $node -isnot [Windows.Controls.ScrollViewer]) { $node = if ([Windows.Media.VisualTreeHelper]::GetChildrenCount($node)) { [Windows.Media.VisualTreeHelper]::GetChild($node, 0) } }
    if (-not $node) { return }
    if ($down) { $node.LineDown() } else { $node.LineUp() }
    $list.UpdateLayout()
    Move-WtPlanOutlineDrag $Y
}

Export-ModuleMember -Function New-WtPlanSide, Test-WtPlanBuilds, Update-WtPlanChecks, Update-WtPlanOutline, Set-WtPlanOutlineCurrent, Set-WtPlanOutlineFocus, Set-WtPlanSideTab, Hide-WtPlanSideOverlay, Format-WtPlanGap, Get-WtPlanBuildOrder
