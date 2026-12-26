# @wt-addon {"id":"attendance","title":"근태","icon":59427,"group":"일과","order":30,"calendarStores":["attendance"],"hooks":["CalendarItems","DateMenu","SettingRows","ImportLegacy"],"styles":["Calendar"]}
# 근태 화면. 원자료·계산·저장은 AttendanceData, 모양은 core/Ui의 Attendance.*가 맡는다.
$ErrorActionPreference = 'Stop'
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:month = [datetime]::new([datetime]::Today.Year, [datetime]::Today.Month, 1)
$script:view = $null
$script:form = $null
$script:attSettingUi = $null
$script:lastDefaultPlace = $null
$script:kindNames = @{ work = '근무'; leave = '휴가'; trip = '출장'; overtime = '업무외'; 'leave-grant' = '대휴 발생'; other = '기타' }
# 폼의 휴가 종류(이 순서). 오전 · 오후를 모르는 예전 반차(half)는 그 기록을 고칠 때만 더한다. 이름은 AttendanceData의 표(Get-WtLeaveTypeName)
$script:leaveChoices = @('annual', 'half-am', 'half-pm', 'comp', 'sick', 'family', 'other')
# 다른 탭(일정)의 날짜 메뉴가 부르는 동작(설계 15.6). 이 모듈 안에서 만든 스크립트 블록이라 이 모듈의 함수를 부를 수 있다
$script:quickLeaveAction = { param($Arg) Add-WtAttQuickLeave $Arg }
$script:openAction = { param($Arg) Open-WtPage -Id 'attendance' -Args $Arg }

function Format-WtHours([int]$Minutes) { [math]::Floor($Minutes / 60).ToString('0', $script:inv) + ':' + ($Minutes % 60).ToString('00', $script:inv) }
function Format-WtDays([double]$Days) { $Days.ToString('0.#', $script:inv) }
function Test-WtAttInMonth($Entry, [datetime]$Month) {
    $Entry.State -ne 'deleted' -and $Entry.StartDate -and $Entry.StartDate -lt $Month.AddMonths(1) -and $Entry.EndDate -ge $Month
}
function Get-WtAttKindName($Entry) {
    if ($Entry.Kind -ceq 'other') {
        $origin = Get-WtField $Entry.Item 'origin'; $row = Get-WtField $origin 'row'; $original = [string](Get-WtField $row 'Type')
        if ($original) { return $original }
    }
    if ($Entry.Kind -ceq 'leave' -and $Entry.LeaveType) { return Get-WtLeaveTypeName $Entry.LeaveType }
    if ($script:kindNames.ContainsKey($Entry.Kind)) { $script:kindNames[$Entry.Kind] } else { $Entry.Kind }
}
# 표 한 줄. 반차는 시작 · 끝에 휴가 구간(그날 규칙 또는 그날만 다른 시각), 휴가의 시간 칸은 그 달 몫 일수, 대휴 발생은 +일수
function New-WtAttTableRow($Entry, [datetime]$Month, $DayOff) {
    $range = Get-WtLeaveRange $Entry
    $last = $Month.AddMonths(1).AddDays(-1)
    [pscustomobject]@{
        # 여러 날은 날짜로만 적은 기록(휴가 · 출장)이다. 자정을 넘긴 근무 · 업무외는 시작 날만 쓴다. 해는 머리줄에 있다
        Date = Format-WtDate $Entry.StartDate -Kind table -Year none -End $(if ($Entry.HasTime) { $null } else { $Entry.EndDate }); Kind = Get-WtAttKindName $Entry
        Start = $(if ($range) { $range[0].ToString('HH:mm', $script:inv) } elseif ($Entry.HasTime) { $Entry.Start.ToString('HH:mm', $script:inv) } else { '' })
        End = $(if ($range) { $range[1].ToString('HH:mm', $script:inv) } elseif ($Entry.HasTime -and $Entry.HasEnd) { $Entry.End.ToString('HH:mm', $script:inv) } else { '' })
        Place = $(if ($Entry.Kind -ceq 'work') { if ($Entry.Place) { $Entry.Place } else { '작업장' } }
            elseif ($Entry.Kind -ceq 'trip') { if ($Entry.Place) { $Entry.Place } else { '—' } }
            elseif ($Entry.Kind -ceq 'overtime') { if ($Entry.How -ceq 'onsite') { if ($Entry.Place) { $Entry.Place } else { '작업장' } } elseif ($Entry.How -ceq 'remote') { '원격' } else { '—' } }
            else { '—' })
        # 이동은 옆 시간 칸 · 사이드바 합계와 같은 h:mm (폼의 가는 길 · 오는 길만 분)
        Travel = $(if ($Entry.Kind -ceq 'overtime' -and $Entry.Travel -gt 0) { Format-WtHours $Entry.Travel } else { '' })
        Duration = $(if ($Entry.Kind -ceq 'leave') { "$(Format-WtDays (Get-WtLeaveDays $Entry $Month $last $DayOff))일" } elseif ($Entry.Kind -ceq 'leave-grant') { "+$(Format-WtDays $Entry.LeaveDays)일" }
            elseif ($null -ne $Entry.Minutes) { Format-WtHours $Entry.Minutes } else { '' })
        Note = $Entry.Note; Problem = $(if ($Entry.Problem) { $Entry.Problem } elseif ($Entry.Kind -ceq 'work' -and -not $Entry.HasEnd) { '퇴근 기록 없음' } else { $null }); Entry = $Entry   # 문제가 없으면 $null(빈 글이면 빈 말풍선이 뜬다)
        # 종류 칸 배지: 휴가 · 대휴 발생 = leave, 업무외 = overtime, 나머지는 보통 글자
        KindGroup = $(if ($Entry.Kind -cin 'leave', 'leave-grant') { 'leave' } elseif ($Entry.Kind -ceq 'overtime') { 'overtime' } else { 'plain' })
    }
}
function New-WtAttendanceView {
    $xaml = @"
<Grid {NS} Style="{DynamicResource Attendance.Page}">
  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
  <Border Style="{DynamicResource Panel.Surface}">
    <DockPanel>
      <DockPanel x:Name="Header" DockPanel.Dock="Top" Style="{DynamicResource Attendance.Header}">
        <StackPanel x:Name="Actions" Orientation="Horizontal" DockPanel.Dock="Right" HorizontalAlignment="Right"/>
        <StackPanel x:Name="Nav" Orientation="Horizontal" HorizontalAlignment="Left"/>
      </DockPanel>
      <Grid Style="{DynamicResource Attendance.TableHost}"><ContentControl x:Name="TableHost"/><TextBlock x:Name="Empty" Text="기록이 없습니다." Style="{DynamicResource T.Sub}" HorizontalAlignment="Center" VerticalAlignment="Center"/></Grid>
    </DockPanel>
  </Border>
  <Grid x:Name="SideHost" Grid.Column="1"/>
</Grid>
"@
    $root = ConvertFrom-WtXaml $xaml
    $script:view = Get-WtNamedElements $root $xaml; $script:view.Root = $root; $script:form = $null; $script:viewKey = $null
    $script:view.Actions.Tag = [double]8
    $previous = New-WtButton '' Icon -Icon 0xE76B -ToolTip '이전 달'; $previous.Tag = -1
    $next = New-WtButton '' Icon -Icon 0xE76C -ToolTip '다음 달'; $next.Tag = 1
    $script:monthLabel = New-WtText '' 'Attendance.Month'
    foreach ($button in $previous, $next) {
        [Windows.Automation.AutomationProperties]::SetName($button, [string]$button.ToolTip)
        $button.Add_Click({ param($s, $e) if (-not (Confirm-WtAttFormLeave)) { return }; $script:month = $script:month.AddMonths([int]$s.Tag); $script:form = $null; Update-WtAttendanceView })
    }
    [void]$script:view.Nav.Children.Add($previous); [void]$script:view.Nav.Children.Add($script:monthLabel); [void]$script:view.Nav.Children.Add($next)
    $clockPlace = [Windows.Controls.ComboBox]::new(); Set-WtStyle $clockPlace 'Attendance.ClockPlace'
    [Windows.Automation.AutomationProperties]::SetName($clockPlace, '출근 근무지')
    [Windows.Automation.AutomationProperties]::SetAutomationId($clockPlace, 'Attendance-ClockPlace')
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($clockPlace, $true)
    $script:view.clockPlace = $clockPlace; [void](Add-WtChild $script:view.Actions $clockPlace)
    $script:lastDefaultPlace = Get-WtAttendanceDefaultPlace
    Update-WtAttClockPlace -UseDefault
    foreach ($spec in @(@('출근','work-start'), @('퇴근','work-end'), @('업무외 시작','over'), @('','new'))) {
        $button = if ($spec[1] -ceq 'new') { New-WtButton '' Icon -Icon 0xE710 -ToolTip '직접 입력' } else { New-WtButton $spec[0] }
        [Windows.Automation.AutomationProperties]::SetName($button, $(if ($spec[1] -ceq 'new') { '직접 입력' } else { $spec[0] }))
        if ($spec[1] -cne 'new') { Set-WtStyle $button 'Attendance.Action' }
        $button.Tag = $spec[1]; $button.Add_Click({ param($s, $e) if ($s.Tag -ceq 'new') { Show-WtAttForm } else { Invoke-WtAttClock $s.Tag } })
        $script:view[$spec[1]] = $button; [void](Add-WtChild $script:view.Actions $button)
    }
    $script:table = (Get-WtStyleDictionary Calendar)['Attendance.TableView'].LoadContent(); $script:view.TableHost.Content = $script:table
    Set-WtTableColumnScale $script:table
    $script:table.Add_SelectionChanged({ param($s, $e) if (-not $script:refreshing -and $s.SelectedItem) { Show-WtAttForm $s.SelectedItem.Entry } })
    # 취소 후 같은 선택 행을 다시 눌러도 폼을 연다. 선택 변경만으로는 이 클릭을 받지 못한다.
    # 마우스로 누른 칸은 그 열의 편집 칸으로 포커스를 옮긴다(Select-WtAttCellField). 키보드로 줄을 옮길 때는 선택 변경만 와서 표에 남는다
    $script:table.Add_PreviewMouseUp({
        param($s, $e)
        if ($e.ChangedButton -ne [Windows.Input.MouseButton]::Left) { return }
        $row = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
        if ($row -isnot [Windows.Controls.DataGridRow] -or -not $row.Item) { return }
        if (-not $script:form -or -not $script:form.Entry -or $script:form.Entry.Id -cne $row.Item.Entry.Id) { Show-WtAttForm $row.Item.Entry }
        Select-WtAttCellField $row.Item.Entry $e.OriginalSource
    })
    $script:detail = [Windows.Controls.ContentControl]::new()
    $sideRoot = New-WtSidePanel -Content $script:detail -Side Right -Key 'attendance.sidebar.collapsed' -Title '이번 달' -Width 288
    $script:side = @{ Root = $sideRoot }; foreach ($name in 'Title','Open','Rail') { $script:side[$name] = $sideRoot.FindName($name) }; [void]$script:view.SideHost.Children.Add($sideRoot)
    $root
}
function Show-WtAttSummary {
    $script:form = $null; $script:side.Title.Text = '이번 달'
    $body = [Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Attendance.Body'
    $col = New-WtStack
    $summary = Get-WtAttendanceSummary $script:month $script:data.Entries
    $total = $summary.OvertimeSite + $summary.OvertimeRemote + $summary.OvertimeUnknown
    $rows = @(@('출근', "$(Format-WtDays $summary.WorkDays)일", $false), @('휴가', "$(Format-WtDays $summary.LeaveDays)일", $false),
        @('출장', "$(Format-WtDays $summary.TripDays)일 · $($summary.TripCount)건", $false), @('초과근무', (Format-WtHours $total), $false),
        @('작업장', (Format-WtHours $summary.OvertimeSite), $true), @('원격', (Format-WtHours $summary.OvertimeRemote), $true))
    if ($summary.OvertimeUnknown -gt 0) { $rows += ,@('장소 없음', (Format-WtHours $summary.OvertimeUnknown), $true) }
    $rows += ,@('이동', (Format-WtHours $summary.Travel), $false)
    if ($summary.NoLeaveDays -gt 0) { $rows += ,@('퇴근 기록 없음', "$($summary.NoLeaveDays)일", $false) }
    # 대휴(전체 기간, 설계 15.3): 생긴 것이나 쓴 것이 있을 때만 구분선 아래에 남음 · 발생 · 사용(앞으로 쓸 것 포함)
    $comp = Get-WtCompBalance $script:data.Entries
    if ($comp.Granted -or $comp.Used) {
        $rows += ,'-'
        $rows += ,@('대휴 남음', "$(Format-WtDays $comp.Left)일", $false)
        $rows += ,@('발생', "$(Format-WtDays $comp.Granted)일", $true)
        $rows += ,@('사용', "$(Format-WtDays $comp.Used)일", $true)
    }
    foreach ($row in $rows) {
        if ($row -is [string]) { $divider = [Windows.Controls.Border]::new(); Set-WtStyle $divider 'Attendance.SummaryDivider'; [void]$col.Children.Add($divider); continue }
        $line = [Windows.Controls.DockPanel]::new(); Set-WtStyle $line $(if ($row[2]) { 'Attendance.SummaryChild' } else { 'Attendance.SummaryRow' })
        $value = New-WtText $row[1] 'Attendance.Number'; [Windows.Controls.DockPanel]::SetDock($value, 'Right'); [void]$line.Children.Add($value)
        [Windows.Automation.AutomationProperties]::SetName($value, "$($row[0]) $($row[1])")
        [void]$line.Children.Add((New-WtText $row[0] 'Attendance.CellText')); [void]$col.Children.Add($line)
    }
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.Content = $col
    [void]$body.Children.Add($scroll); $script:detail.Content = $body
}
function Update-WtAttClockPlace([switch]$UseDefault) {
    if (-not $script:view -or -not $script:view.clockPlace) { return }
    $combo = $script:view.clockPlace
    $places = @(Get-WtAttendancePlaces)
    $defaultPlace = Get-WtAttendanceDefaultPlace
    $current = [string]$combo.SelectedItem
    $target = if ($UseDefault -or -not $current -or $places -cnotcontains $current) { $defaultPlace } else { $current }
    $same = $combo.Items.Count -eq $places.Count
    if ($same) {
        for ($i = 0; $i -lt $places.Count; $i++) { if ([string]$combo.Items[$i] -cne $places[$i]) { $same = $false; break } }
    }
    if (-not $same) {
        $combo.Items.Clear()
        foreach ($p in $places) { [void]$combo.Items.Add($p) }
    }
    if ([string]$combo.SelectedItem -cne $target) { $combo.SelectedItem = $target }
}
function Update-WtAttendanceView {
    if (-not $script:view) { return }
    $script:data = Get-WtAttendanceData; $holidays = Get-WtHolidayData
    $defaultPlace = Get-WtAttendanceDefaultPlace
    $key = @($script:data.Stamp, $holidays.Stamp, $script:month.Ticks, [datetime]::Today.Ticks, (Get-WtSettingsVersion)) -join '|'
    if ($script:viewKey -ceq $key) { return }
    $script:refreshing = $true
    try {
        if ($defaultPlace -cne $script:lastDefaultPlace) {
            Update-WtAttClockPlace -UseDefault
            $script:lastDefaultPlace = $defaultPlace
        } else {
            Update-WtAttClockPlace
        }
        $script:monthLabel.Text = Format-WtDate $script:month 'yyyy년 M월'
        $nextMonth = $script:month.AddMonths(1)
        $dayOff = Get-WtHolidayDates $script:month $nextMonth.AddDays(-1)
        # 표는 선택한 달, 출퇴근은 오늘, 오류와 끝내지 않은 업무외 기록은 모든 달을 본다.
        $problems = [Collections.Generic.List[string]]::new()
        $today = [datetime]::Today
        $worked = $openWork = $openOver = 0
        $inMonth = @(foreach ($entry in $script:data.Entries) {
            if ($entry.State -cin 'broken','readonly') { $problems.Add($entry.Problem) }
            if ($entry.State -ceq 'ok') {
                if ($entry.Kind -ceq 'work' -and $entry.StartDate -eq $today) {
                    $worked++
                    if (-not $entry.HasEnd) { $openWork++ }
                }
                if ($entry.Kind -ceq 'overtime' -and -not $entry.HasEnd) { $openOver++ }
            }
            if ($entry.StartDate -lt $nextMonth -and $entry.EndDate -ge $script:month -and (Test-WtAttInMonth $entry $script:month)) { $entry }
        })
        $rows = @(foreach ($entry in @($inMonth | Sort-Object Start, Id)) { New-WtAttTableRow $entry $script:month $dayOff })
        Set-WtTableColumnScale $script:table
        $script:table.ItemsSource = $rows
        if ($script:form) { Select-WtAttRow }   # 다른 곳에서 자료가 바뀌어 표를 새로 그려도 고치는 기록의 줄을 계속 보인다
        $script:view.Empty.Visibility = if ($rows.Count) { 'Collapsed' } else { 'Visible' }
        $tableTip = @($script:data.Error, $holidays.Error, $problems.ToArray()) | Where-Object { $_ } | Join-String -Separator "`n"
        $script:table.ToolTip = if ($tableTip) { $tableTip } else { $null }   # 빈 글이면 표의 빈자리에 빈 말풍선이 뜬다
        $script:view['work-start'].IsEnabled = -not $script:data.Error -and $worked -eq 0
        $script:view['work-start'].ToolTip = if ($script:data.Error) { $script:data.Error } elseif ($worked) { '출근' } else { $null }
        $script:view.clockPlace.IsEnabled = $script:view['work-start'].IsEnabled
        $script:view.clockPlace.ToolTip = if ($script:data.Error) { $script:data.Error } elseif ($worked) { '오늘 출근 기록이 이미 있습니다. 기록을 눌러 장소를 바꿀 수 있습니다.' } else { $null }
        $script:view['work-end'].IsEnabled = -not $script:data.Error -and ($worked -eq 1 -or $openWork -eq 1)
        $script:view['work-end'].ToolTip = '퇴근'
        # 강조 버튼은 화면당 하나다. 지금 누를 수 있는 쪽에만 준다.
        $clock = if ($script:view['work-start'].IsEnabled) { 'work-start' } elseif ($script:view['work-end'].IsEnabled) { 'work-end' } else { '' }
        foreach ($id in 'work-start', 'work-end') { Set-WtStyle $script:view[$id] $(if ($id -ceq $clock) { 'Attendance.Action.Primary' } else { 'Attendance.Action' }) }
        $script:view.over.IsEnabled = -not $script:data.Error; $script:view.new.IsEnabled = -not $script:data.Error
        $overLabel = if ($openOver) { '업무외 끝' } else { '업무외 시작' }; $script:view.over.Content = $overLabel
        [Windows.Automation.AutomationProperties]::SetName($script:view.over, $overLabel)
        $script:view.over.IsEnabled = -not $script:data.Error -and $openOver -le 1
        if (-not $script:form) { Show-WtAttSummary }
        $script:viewKey = $key
    } finally { $script:refreshing = $false }
}
function Invoke-WtAttClock([string]$Action) {
    if (-not (Confirm-WtAttFormLeave)) { return }   # 찍으면 폼을 닫으므로 고친 내용이 있으면 먼저 묻는다(취소면 찍지 않음)
    try {
        [void](Get-WtAttendanceData)
        $store = $script:data.Store
        if ($Action -ceq 'work-start') {
            $chosenPlace = if ($script:view -and $script:view.clockPlace -and $script:view.clockPlace.SelectedItem) { [string]$script:view.clockPlace.SelectedItem } else { '' }
            if (-not $chosenPlace) { $chosenPlace = Get-WtAttendanceDefaultPlace }
            $result = Start-WtAttendanceRecord $store -Place $chosenPlace
        }
        elseif ($Action -ceq 'work-end') {
            $entry = @($script:data.Entries | Where-Object { $_.State -ceq 'ok' -and $_.Kind -ceq 'work' -and $_.StartDate -eq [datetime]::Today })
            $open = @($entry | Where-Object { -not $_.HasEnd }); $target = if ($open.Count -eq 1) { $open[0] } else { $entry[0] }
            $at = Get-WtStamp; $now = ConvertFrom-WtStamp $at
            $result = Save-WtAttendanceItem $store @{ end = @{ date = ConvertTo-WtDateText $now.DateTime; time = $now.ToString('HH:mm', $script:inv) } } -Id $target.Id -At $at -ClockPoint end
        } elseif ($script:view.over.Content -ceq '업무외 끝') { $result = Stop-WtAttendanceRecord $store -Kind overtime }
        else { $result = Start-WtAttendanceRecord $store -Kind overtime -How remote }
        if (-not $result.Success) { throw $result.Reason }
        $script:form = $null; $script:viewKey = $null; Update-WtAttendanceView
    } catch { $script:view.Actions.ToolTip = $_.Exception.Message; $script:viewKey = $null; Update-WtAttendanceView }
    Update-WtAttBadges
}
function Add-WtAttField([string]$Key, [string]$Label, $Control) {
    $field = New-WtStack; Set-WtStyle $field 'Attendance.Field'
    if ($Label) { [void]$field.Children.Add((New-WtText $Label 'Attendance.Label')) }
    [void]$field.Children.Add($Control); $errorText = New-WtText '' 'Attendance.Error'; $errorText.Visibility = 'Collapsed'; [void]$field.Children.Add($errorText)
    [Windows.Automation.AutomationProperties]::SetName($Control, $(if ($Label) { $Label } else { [string]$Control.Content }))
    [Windows.Automation.AutomationProperties]::SetAutomationId($Control, "Attendance-$Key")
    $script:form.Fields[$Key] = $Control; $script:form.Errors[$Key] = $errorText; $script:form.Rows[$Key] = $field; [void]$script:form.Panel.Children.Add($field)
    $script:form.Order.Add($Key)   # 폼 순서(틀린 칸이 여럿이면 첫 칸으로 포커스)
}
function New-WtAttInput([string]$Value) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box Input
    $binding = [Windows.Data.Binding]::new('Value'); $binding.Source = [pscustomobject]@{ Value = $Value }
    $binding.Mode = 'TwoWay'; $binding.UpdateSourceTrigger = 'PropertyChanged'
    [void]$box.SetBinding([Windows.Controls.TextBox]::TextProperty, $binding); $box
}
function New-WtAttCombo([string[]]$Values, [string]$Selected) {
    $combo = [Windows.Controls.ComboBox]::new(); Set-WtStyle $combo Combo
    foreach ($value in $Values) { [void]$combo.Items.Add($value) }; $combo.SelectedItem = $Selected; $combo
}
# 폼에서 고른 휴가 종류의 코드(annual · half-am …). 휴가가 아니거나 모르면 ''
function Get-WtAttLeaveCode {
    $name = [string]$script:form.Fields.leaveType.SelectedItem
    if ($script:form.LeaveCodes.ContainsKey($name)) { $script:form.LeaveCodes[$name] } else { '' }
}
# 그날 업무시간 규칙의 반차 시각 @('HH:mm', 'HH:mm'). 날짜를 못 읽으면 오늘 규칙
function Get-WtAttHalfTimes([string]$Code, [string]$DateText) {
    $day = ConvertFrom-WtDateText $DateText
    if (-not $day) { $day = [datetime]::Today }
    $hours = Get-WtWorkHours -Date $day
    $split = Get-WtHalfDaySplit $hours
    if ($Code -ceq 'half-am') { @([string]$hours['work.start'], $split) } else { @($split, [string]$hours['work.end']) }
}
# 종류에 맞춰 칸을 보이고 숨긴다(설계 15.7). 근무 · 업무외: 시작 · 끝 시각(+다음 날), 휴가: 휴가 종류 + 반차면 시작 · 끝 시각, 아니면 끝 날짜,
# 출장: 끝 날짜, 대휴 발생: 일수, 기타: 예전 기록 그대로. 종류 · 휴가 종류를 바꾸면(처음 열 때 말고) 시각 · 날짜 칸을 비우고, 반차면 그날 규칙의 시각으로 채운다
function Set-WtAttFormKind {
    $f = $script:form.Fields
    $kindText = [string]$f.kind.SelectedItem
    $code = if ($kindText -ceq '휴가') { Get-WtAttLeaveCode } else { '' }
    $half = $code -cin @('half-am', 'half-pm')
    $clock = $kindText -cin @('근무', '업무외')
    $old = $script:form.Entry
    $timed = $clock -or $half -or ($kindText -ceq '기타' -and $old -and $old.Kind -ceq 'other' -and $old.HasTime)
    $script:form.Timed = $timed
    $show = @{ place = $kindText -cin @('근무', '업무외'); tripPlace = $kindText -ceq '출장'; out = $kindText -ceq '업무외'; back = $kindText -ceq '업무외'; next = $clock
        leaveType = $kindText -ceq '휴가'; days = $kindText -ceq '대휴 발생'; start = $timed; end = $kindText -cne '대휴 발생' }
    foreach ($key in @($show.Keys)) { $script:form.Rows[$key].Visibility = if ($show[$key]) { 'Visible' } else { 'Collapsed' } }
    if ($kindText -ceq '근무') {
        $workPlaces = [Collections.Generic.List[string]]::new()
        foreach ($p in @(Get-WtAttendancePlaces)) { $workPlaces.Add($p) }
        if ($old -and $old.Kind -ceq 'work') {
            $legacyPlace = if ($old.Place) { $old.Place } else { '작업장' }
            if (-not $workPlaces.Contains($legacyPlace)) { $workPlaces.Add($legacyPlace) }
        }
        $targetPlace = if ($script:form.ChangingKind -and $old -and $old.Kind -ceq 'work') { if ($old.Place) { $old.Place } else { '작업장' } } else { Get-WtAttendanceDefaultPlace }
        $f.place.Items.Clear()
        foreach ($p in $workPlaces) { [void]$f.place.Items.Add($p) }
        $f.place.SelectedItem = $targetPlace
    } elseif ($kindText -ceq '업무외') {
        $targetHow = if ($script:form.ChangingKind -and $old -and $old.Kind -ceq 'overtime') {
            if ($old.How -ceq 'onsite') { '작업장' } elseif ($old.How -ceq 'remote') { '원격' } else { '—' }
        } else { '—' }
        $f.place.Items.Clear()
        foreach ($p in '—', '작업장', '원격') { [void]$f.place.Items.Add($p) }
        $f.place.SelectedItem = $targetHow
    }
    $endLabel = if ($timed) { '끝' } else { '끝 날짜' }
    $script:form.Rows.end.Children[0].Text = $endLabel
    [Windows.Automation.AutomationProperties]::SetName($f.end, $endLabel)
    if (-not $script:form.ChangingKind) {
        $script:form.ChangingKind = $true
        try {
            $f.start.Text = ''
            $f.end.Text = ''; $f.next.IsChecked = $false
            if ($half) { $times = @(Get-WtAttHalfTimes $code $f.date.Text); $f.start.Text = $times[0]; $f.end.Text = $times[1] }
        } finally { $script:form.ChangingKind = $false }
    }
}
# Entry = 고칠 기록. 새 기록이면 Date(yyyy-MM-dd) · Kind(work · leave …)로 처음 값을 정할 수 있다(일정 우클릭 「여러 날 · 다른 종류…」)
function Show-WtAttForm($Entry, [string]$Date = '', [string]$Kind = '') {
    # 고친 폼이 있으면 먼저 묻는다(다른 행 · 직접 입력 · 다른 탭에서 열기). 취소하면 폼을 두고 표 선택도 그 폼의 줄로 되돌린다
    if (-not (Confirm-WtAttFormLeave)) { Select-WtAttRow; return }
    $body = [Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Attendance.Body'
    $buttons = [Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($buttons, 'Bottom')
    $delete = New-WtButton '삭제' -Kind Danger; $delete.Visibility = if ($Entry -and $Entry.State -ceq 'ok') { 'Visible' } else { 'Collapsed' }; [void]$buttons.Children.Add($delete)
    $actions = New-WtStack Horizontal 8; $actions.HorizontalAlignment = 'Right'
    $save = New-WtButton '저장' Primary; $cancel = New-WtButton '취소'
    [void](Add-WtChild $actions $save); [void](Add-WtChild $actions $cancel); [void]$buttons.Children.Add($actions); [void]$body.Children.Add($buttons)
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $col = New-WtStack
    $script:form = @{ Entry = $Entry; Store = $script:data.Store; Fields = @{}; Errors = @{}; Rows = @{}; Panel = $col; ChangingKind = $true; LeaveCodes = @{}
        Order = [Collections.Generic.List[string]]::new(); Save = $save; Timed = $false }
    Select-WtAttRow   # 떠나기 전에 [저장]해 표를 새로 그렸어도 이 기록의 줄을 고른다(새 기록이면 선택 없음)
    $day = if ($Entry) { $Entry.StartDate } elseif ($Date) { ConvertFrom-WtDateText $Date } else { $null }
    if (-not $day) { $day = if ($script:month.Year -eq [datetime]::Today.Year -and $script:month.Month -eq [datetime]::Today.Month) { [datetime]::Today } else { $script:month } }
    Add-WtAttField date '날짜' (New-WtAttInput (ConvertTo-WtDateText $day))
    $kindCode = if ($Entry) { $Entry.Kind } elseif ($Kind) { $Kind } else { 'work' }
    $kindLabel = if ($script:kindNames.ContainsKey($kindCode)) { $script:kindNames[$kindCode] } else { $kindCode }
    Add-WtAttField kind '종류' (New-WtAttCombo @('근무','휴가','출장','업무외','대휴 발생','기타', $kindLabel | Select-Object -Unique) $kindLabel)
    $codes = @($script:leaveChoices)
    if ($Entry -and $Entry.LeaveType -ceq 'half') { $codes += 'half' }
    foreach ($c in $codes) { $script:form.LeaveCodes[(Get-WtLeaveTypeName $c)] = $c }
    $leaveName = Get-WtLeaveTypeName $(if ($Entry -and $Entry.Kind -ceq 'leave' -and $Entry.LeaveType) { $Entry.LeaveType } else { 'annual' })
    Add-WtAttField leaveType '휴가 종류' (New-WtAttCombo @($codes | ForEach-Object { Get-WtLeaveTypeName $_ }) $leaveName)
    Add-WtAttField days '일수' (New-WtAttInput $(if ($Entry -and $Entry.Kind -ceq 'leave-grant' -and $null -ne $Entry.LeaveDays) { Format-WtDays $Entry.LeaveDays } else { '1' }))
    # 반차는 시각 없는 기록도 그날 규칙의 휴가 구간을 보여 준다(같은 시각으로 저장하면 시각 없이 남는다)
    $range = if ($Entry) { Get-WtLeaveRange $Entry } else { $null }
    Add-WtAttField start '시작' (New-WtAttInput $(if ($range) { $range[0].ToString('HH:mm', $script:inv) } elseif ($Entry -and $Entry.HasTime) { $Entry.Start.ToString('HH:mm', $script:inv) } else { '' }))
    Add-WtAttField end '끝' (New-WtAttInput $(if ($range) { $range[1].ToString('HH:mm', $script:inv) } elseif ($Entry -and $Entry.HasEnd) { if ($Entry.HasTime) { $Entry.End.ToString('HH:mm', $script:inv) } else { ConvertTo-WtDateText $Entry.EndDate } } else { '' }))
    $next = [Windows.Controls.CheckBox]::new(); Set-WtStyle $next Check; $next.Content = '다음 날'; $next.IsChecked = $Entry -and $Entry.EndDate -gt $Entry.StartDate
    Add-WtAttField next '' $next
    Add-WtAttField place '장소' (New-WtAttCombo @() '')
    Add-WtAttField tripPlace '장소' (New-WtAttInput $(if ($Entry -and $Entry.Kind -ceq 'trip') { $Entry.Place } else { '' }))
    Add-WtAttField out '이동 가는 길 분' (New-WtAttInput $(if ($Entry -and $Entry.TravelOut) { [string]$Entry.TravelOut } else { '' }))
    Add-WtAttField back '이동 오는 길 분' (New-WtAttInput $(if ($Entry -and $Entry.TravelBack) { [string]$Entry.TravelBack } else { '' }))
    $note = New-WtAttInput $(if ($Entry) { $Entry.Note } else { '' }); Set-WtStyle $note 'Attendance.Note'; Add-WtAttField note '메모' $note
    Set-WtAttFormKind; $script:form.ChangingKind = $false
    $script:form.Initial = Get-WtFormState $script:form.Fields   # 떠날 때 이 값과 다르면 묻는다
    $script:form.Fields.kind.Add_SelectionChanged({ Set-WtAttFormKind })
    $script:form.Fields.leaveType.Add_SelectionChanged({ Set-WtAttFormKind })
    $cancel.Add_Click({ Show-WtAttSummary })
    $save.Add_Click({ Save-WtAttForm })
    $delete.Add_Click({
        try {
            [void](Get-WtAttendanceData)
            $result = Set-WtAttendanceDeleted $script:form.Store $script:form.Entry.Id
            if (-not $result.Success) { throw $result.Reason }
            $script:form = $null; $script:viewKey = $null; Update-WtAttendanceView; Update-WtAttBadges
        }
        catch { Set-WtAttFormError note $_.Exception.Message }
    })
    # 11-24 실사용: 한 줄 칸 Enter · 폼 어디서든 Ctrl+S도 [저장](메모 칸의 Enter는 줄 바꿈). [저장]을 못 누르는 기록(읽기 전용 · 고칠 항목)은 키도 저장하지 않는다
    Register-WtFormSaveKeys $body { if ($script:form -and $script:form.Save.IsEnabled) { Save-WtAttForm } }
    # 시각 칸은 0900 · 9:00 · 9도 받아 떠날 때 09:00으로 보인다. 끝 칸은 출장 · 휴가면 날짜라 시각일 때만(Set-WtAttFormKind의 Timed)
    foreach ($key in 'start', 'end') { $script:form.Fields[$key].Add_LostKeyboardFocus({ param($s, $e) if ($script:form -and $script:form.Timed) { Update-WtTimeInput $s } }) }
    $save.IsEnabled = -not $Entry -or $Entry.State -ceq 'ok'
    if ($Entry -and $Entry.Problem) { $save.ToolTip = $Entry.Problem }
    # 새로 적는 폼은 「새 기록」이고 표 선택을 푼다. 고치는 폼은 「기록 편집」이고 그 기록의 줄을 고른다(11-22 실사용 보고 23)
    $scroll.Content = $col; [void]$body.Children.Add($scroll); $script:detail.Content = $body; $script:side.Title.Text = if ($Entry) { '기록 편집' } else { '새 기록' }
    Select-WtAttRow
    if ($script:side.Rail.Visibility -eq 'Visible') { $script:side.Open.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
}

# 표 열(DisplayIndex) → 폼 칸. 시간은 시작 · 끝으로 계산한 값이라 끝(퇴근을 고치는 칸)으로 (디자인 8절 근태)
$script:cellFields = @('date', 'kind', 'start', 'end', 'place', 'out', 'end', 'note')
# 마우스로 누른 표 칸의 열에 맞는 편집 칸으로 포커스를 옮기고 글 전체를 고른다(11-24 실사용: 시작 16:34를 누르고 바로 친 0900이 표에서 사라졌다).
# 그 기록의 폼이 열려 있을 때만 옮기고(떠날 때 묻기를 [취소]해 앞 폼이 남았으면 그대로), 그 종류에 없어 숨은 칸이면 표에 남는다.
# 표가 누름을 마저 처리한 뒤(입력 차례) 옮긴다. 처리기는 지역 변수를 못 보므로 할 일을 $script:에 둔다
function Select-WtAttCellField($Entry, $Source) {
    if (-not $script:form -or -not (Test-WtAttSameEntry $script:form.Entry $Entry)) { return }
    $cell = $Source
    while ($cell -and $cell -isnot [Windows.Controls.DataGridCell]) {
        $cell = if ($cell -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($cell) } elseif ($cell -is [Windows.FrameworkContentElement]) { $cell.Parent } else { $null }
    }
    if (-not $cell -or -not $cell.Column -or $cell.Column.DisplayIndex -ge $script:cellFields.Count) { return }
    $cellKey = $script:cellFields[$cell.Column.DisplayIndex]
    if ($cell.Column.DisplayIndex -eq 4 -and $Entry.Kind -ceq 'trip') { $cellKey = 'tripPlace' }
    $script:cellFocus = @{ Entry = $Entry; Key = $cellKey }
    [void]$script:detail.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{ Invoke-WtAttCellFocus })
}
function Invoke-WtAttCellFocus {
    $want = $script:cellFocus; $script:cellFocus = $null
    if (-not $want -or -not $script:form -or -not (Test-WtAttSameEntry $script:form.Entry $want.Entry)) { return }
    if ($script:form.Rows[$want.Key].Visibility -ne 'Visible') { return }
    [void](Set-WtInputFocus $script:form.Fields[$want.Key])
}
# 메뉴 점(오늘 안 찍음) · 상태 줄을 바로 다시 그린다(11-24 실사용: 출근해도 점이 1분 타이머 · 마우스 올림 전까지 남았다)
function Update-WtAttBadges { if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges } }

# 같은 기록인지(표를 새로 그리면 기록 객체가 바뀌므로 id로 본다. id가 없는 기록은 같은 객체일 때만)
function Test-WtAttSameEntry($A, $B) {
    if ($null -eq $A -or $null -eq $B) { return $false }
    if ($A.Id -and $B.Id) { return $A.Id -ceq $B.Id }
    [object]::ReferenceEquals($A, $B)
}
# 표 선택을 지금 폼에 맞춘다: 고치는 기록의 줄, 새 기록이면 선택 없음. 코드로 바꾸는 동안의 선택 변경은 폼을 열지 않는다
function Select-WtAttRow {
    if (-not $script:table) { return }
    $target = $null
    if ($script:form -and $script:form.Entry) { $target = @($script:table.ItemsSource | Where-Object { Test-WtAttSameEntry $_.Entry $script:form.Entry }) | Select-Object -First 1 }
    if ([object]::ReferenceEquals($script:table.SelectedItem, $target)) { return }
    $was = $script:refreshing; $script:refreshing = $true
    try { $script:table.SelectedItem = $target } finally { $script:refreshing = $was }
}
function Set-WtAttFormError([string]$Key, [string]$Message) {
    $script:form.Errors[$Key].Text = $Message; $script:form.Errors[$Key].Visibility = 'Visible'
    [Windows.Automation.AutomationProperties]::SetHelpText($script:form.Fields[$Key], $Message)
    Set-WtInputError $script:form.Fields[$Key] $Message   # 빨간 선 · 오류 아이콘 · 툴팁(일정 · 메모와 같은 공통 표시, 글 칸만)
}
function Save-WtAttForm {
    $fields = $script:form.Fields; $old = $script:form.Entry
    foreach ($key in $script:form.Errors.Keys) {
        $script:form.Errors[$key].Text = ''; $script:form.Errors[$key].Visibility = 'Collapsed'; [Windows.Automation.AutomationProperties]::SetHelpText($fields[$key], '')
        Set-WtInputError $fields[$key] ''
    }
    $date = ConvertFrom-WtDateText $fields.date.Text
    if (-not $date) { Set-WtAttFormError date '날짜는 yyyy-MM-dd 형식으로 입력하세요.' }
    $kind = switch ([string]$fields.kind.SelectedItem) { '근무' { 'work' }; '휴가' { 'leave' }; '출장' { 'trip' }; '업무외' { 'overtime' }; '대휴 발생' { 'leave-grant' }; '기타' { 'other' }; default { if ($old) { $old.Kind } else { 'other' } } }
    $leaveCode = if ($kind -ceq 'leave') { Get-WtAttLeaveCode } else { '' }
    $half = $leaveCode -cin @('half-am', 'half-pm')
    $timed = $kind -cin @('work','overtime') -or $half -or ($kind -ceq 'other' -and $old -and $old.HasTime)
    # Enter · Ctrl+S는 칸을 떠나지 않고 저장하므로 시각 칸 모양(0900 → 09:00)을 여기서도 맞춘다(시각 칸일 때만, 끝 칸은 날짜일 수 있다)
    if ($timed) { Update-WtTimeInput $fields.start; Update-WtTimeInput $fields.end }
    $startTime = $null; $endTime = $null; $end = $null; $grantDays = $null
    if ($kind -ceq 'leave-grant') {
        # 대휴 발생: 날짜 하나 + 생긴 일수(0.5 단위). 설계 15.3
        $number = 0.0
        $ok = [double]::TryParse($fields.days.Text.Trim(), [Globalization.NumberStyles]::Float, $script:inv, [ref]$number)
        if (-not $ok -or $number -le 0 -or $number -gt 366 -or $number * 2 -ne [math]::Floor($number * 2)) { Set-WtAttFormError days '일수는 0.5일 단위로 적으세요.' } else { $grantDays = $number }
    } elseif ($half) {
        # 반차: 같은 날 시작 ~ 끝 시각. 그날 규칙과 같으면 시각 없이 저장해 규칙을 따른다(설계 15.2)
        $startTime = ConvertFrom-WtTimeText $fields.start.Text; $endTime = ConvertFrom-WtTimeText $fields.end.Text
        if ($null -eq $startTime) { Set-WtAttFormError start (Get-WtTimeInputHint) }
        if ($null -eq $endTime) { Set-WtAttFormError end (Get-WtTimeInputHint) }
        elseif ($null -ne $startTime -and $endTime -le $startTime) { Set-WtAttFormError end '끝이 시작보다 늦어야 합니다.' }
        elseif ($date) { $end = @{ date = ConvertTo-WtDateText $date; time = $fields.end.Text } }
    } elseif ($timed) {
        $startTime = ConvertFrom-WtTimeText $fields.start.Text
        if ($null -eq $startTime) { Set-WtAttFormError start (Get-WtTimeInputHint) }
        if ($fields.end.Text) {
            $endTime = ConvertFrom-WtTimeText $fields.end.Text
            if ($null -eq $endTime) { Set-WtAttFormError end (Get-WtTimeInputHint) }
            elseif ($date) {
                # 기존 여러 날 기록은 다음 날 체크가 그대로면 원래 날짜 차이를 보존한다.
                $offset = if ($fields.next.IsChecked) { if ($old -and $old.HasEnd -and $old.EndDate -gt $old.StartDate) { ($old.EndDate - $old.StartDate).Days } else { 1 } } else { 0 }
                $endDate = $date.AddDays($offset)
                if ($null -ne $startTime -and ($endDate + $endTime) -lt ($date + $startTime)) { Set-WtAttFormError end '끝이 시작보다 이릅니다.' }
                $end = @{ date = ConvertTo-WtDateText $endDate; time = $fields.end.Text }
            }
        }
    } else {
        if ($fields.start.Text) { Set-WtAttFormError start '출장 · 휴가는 날짜만 적으세요.' }
        if ($fields.end.Text) {
            $endDate = ConvertFrom-WtDateText $fields.end.Text
            if (-not $endDate) { Set-WtAttFormError end '날짜는 yyyy-MM-dd 형식으로 입력하세요.' }
            elseif ($date -and $endDate -lt $date) { Set-WtAttFormError end '끝이 시작보다 이릅니다.' }
            else { $end = @{ date = $fields.end.Text; time = $null } }
        }
    }
    $travel = @{}
    if ($kind -ceq 'overtime') {
        foreach ($key in 'out','back') {
            $number = 0
            if ($fields[$key].Text -and ($fields[$key].Text -cnotmatch '^[0-9]+$' -or -not [int]::TryParse($fields[$key].Text, [ref]$number) -or $number -gt 1440)) { Set-WtAttFormError $key '이동은 0~1440의 정수 분으로 입력하세요.' }
            $travel[$key] = $number
        }
    }
    # 틀린 칸이 있으면 폼 순서로 첫 칸에 포커스를 옮기고 글 전체를 고른다(11-24 실사용: 저장 단추에 남아 칸을 다시 눌러야 했다)
    $wrong = @($script:form.Order | Where-Object { $script:form.Errors[$_].Text })
    if ($wrong.Count) { [void](Set-WtInputFocus $fields[$wrong[0]]); return }
    $patch = @{ kind = $kind; start = @{ date = $fields.date.Text; time = $(if ($timed) { $fields.start.Text } else { $null }) }; end = $end; note = $fields.note.Text }
    if ($kind -ceq 'work') {
        $selectedPlace = [string]$fields.place.SelectedItem
        if ($old -and $old.Kind -ceq 'work' -and -not $old.Place -and $selectedPlace -ceq '작업장') { $patch.place = '' }
        else { $patch.place = $selectedPlace }
    } elseif ($kind -ceq 'trip') {
        $patch.place = $fields.tripPlace.Text.Trim()
    }
    if ($kind -ceq 'overtime') {
        $patch.overtime = @{ how = $(switch ([string]$fields.place.SelectedItem) { '작업장' { 'onsite' }; '원격' { 'remote' }; default { $null } }) }
        # 없는 선택 칸은 메모만 고쳐도 자동으로 채우지 않는다.
        if ($fields.out.Text -or $fields.back.Text -or ($old -and $null -ne (Get-WtField $old.Item 'travel'))) { $patch.travel = $travel }
    }
    if ($kind -ceq 'leave') {
        # 종류가 바뀌면 사람이 정한 일수는 지운다(같은 종류면 그대로 둔다)
        $patch.leave = @{ type = $leaveCode }
        if (-not $old -or $old.Kind -cne 'leave' -or $old.LeaveType -cne $leaveCode) { $patch.leave.days = $null }
        if ($half -and $date) {
            $rule = @(Get-WtAttHalfTimes $leaveCode $fields.date.Text)
            if ($fields.start.Text -ceq $rule[0] -and $fields.end.Text -ceq $rule[1]) { $patch.start.time = $null; $patch.end = $null }
        }
    }
    if ($kind -ceq 'leave-grant') { $patch.start.time = $null; $patch.end = $null; $patch.leave = @{ type = 'comp'; days = $grantDays } }
    try {
        # 편집을 시작할 때의 핸들을 그대로 써서, 그 사이 바뀐 원본 위에 쓰지 않는다.
        [void](Get-WtAttendanceData)
        $result = Save-WtAttendanceItem $script:form.Store $patch -Id $(if ($old) { $old.Id } else { '' })
        if (-not $result.Success) { Set-WtAttFormError end $result.Reason; return }
        $script:form = $null; $script:viewKey = $null; Update-WtAttendanceView
        Update-WtAttBadges
    } catch { Set-WtAttFormError note $_.Exception.Message }
}
# ---- 폼을 떠날 때 묻기 (11-22 실사용 보고, 일정 폼과 같음)
# 폼을 닫는 길(달 이동 · 다른 행 · 직접 입력 · 출근 · 퇴근 · 업무외 · 다른 탭에서 열기 · 앱 끝내기)은 먼저 Confirm-WtAttFormLeave를 부른다.
# 탭 이동 · 사이드바 접기는 폼이 그대로 남으므로 묻지 않는다. 폼의 [취소] 단추는 묻지 않고 닫는다
function Test-WtAttFormDirty {
    $f = $script:form
    [bool]($f -and $null -ne $f.Initial -and (Get-WtFormState $f.Fields) -cne $f.Initial)
}
# 폼을 닫아도 되면 $true. 고친 것이 없으면 묻지 않는다. [저장]은 저장이 끝났을 때만(틀린 칸이 있으면 폼에 남음),
# [저장 안 함]은 버리고 이번 달 요약으로, [취소] · Esc는 폼을 그대로 두고 부른 동작을 하지 않는다
function Confirm-WtAttFormLeave {
    if (-not (Test-WtAttFormDirty)) { return $true }
    $entry = $script:form.Entry
    $text = if ($entry) { "「$(Format-WtDate $entry.StartDate -Kind text) $(Get-WtAttKindName $entry)」 기록에서 고친 내용이 저장되지 않았습니다." } else { '새 기록에 쓴 내용이 저장되지 않았습니다.' }
    switch (Read-WtSaveChoice $text) {
        'save' { Save-WtAttForm; return $null -eq $script:form }
        'discard' { Show-WtAttSummary; return $true }
        default { return $false }
    }
}
# 다른 탭(일정)의 날짜 칸 우클릭 항목(설계 15.6). 그날 휴가가 있으면 「휴가 보기 · 종류」(근태 탭의 그 기록), 없으면 「휴가 넣기 ›」
function Get-WtAttDateMenu([datetime]$Date) {
    $data = Get-WtAttendanceData
    if ($data.Error) { return @{ Header = '휴가 넣기'; IsEnabled = $false; ToolTip = $data.Error } }
    $here = @($data.Entries | Where-Object { $_.State -ceq 'ok' -and $_.Kind -ceq 'leave' -and $_.StartDate -le $Date -and $_.EndDate -ge $Date } | Sort-Object Start, Id)
    if ($here.Count) { return @{ Header = "휴가 보기 · $(Get-WtLeaveTypeName $here[0].LeaveType)"; Action = $script:openAction; Arg = @{ Id = $here[0].Id } } }
    $dateText = ConvertTo-WtDateText $Date
    $items = @(foreach ($code in 'annual', 'half-am', 'half-pm', 'comp') { @{ Header = Get-WtLeaveTypeName $code; Action = $script:quickLeaveAction; Arg = @{ Date = $dateText; Type = $code } } })
    $items += '-'
    $items += @{ Header = '여러 날 · 다른 종류…'; Action = $script:openAction; Arg = @{ NewLeave = $dateText } }
    @{ Header = '휴가 넣기'; Items = $items }
}
# 우클릭 「휴가 넣기 › 연차」 등: 그날 하루 휴가를 바로 넣는다. 반차는 그날 규칙의 시각을 따르므로 시각 없이 저장한다
function Add-WtAttQuickLeave($Arg) {
    $data = Get-WtAttendanceData
    if ($data.Error) { throw $data.Error }
    $result = Save-WtAttendanceItem $data.Store @{ kind = 'leave'; start = @{ date = [string]$Arg.Date; time = $null }; end = $null; leave = @{ type = [string]$Arg.Type; days = $null }; note = '' }
    if (-not $result.Success) { throw $result.Reason }
    $script:viewKey = $null
}
# 다른 탭에서 연 근태: Id면 그 기록의 달로 가서 편집 폼, NewLeave(yyyy-MM-dd)면 그날 휴가 새 폼
function Open-WtAttArgs($OpenArgs) {
    if (-not $script:view -or $null -eq $OpenArgs) { return }
    $entry = $null; $newDate = $null
    $find = { @((Get-WtAttendanceData).Entries | Where-Object { $_.Id -ceq [string]$OpenArgs.Id -and $_.State -ne 'deleted' }) | Select-Object -First 1 }
    if ($OpenArgs.Id) {
        $entry = & $find
        if (-not $entry) { return }
        $target = $entry.StartDate
    } elseif ($OpenArgs.NewLeave) {
        $newDate = ConvertFrom-WtDateText ([string]$OpenArgs.NewLeave)
        if (-not $newDate) { return }
        $target = $newDate
    } else { return }
    if (-not (Confirm-WtAttFormLeave)) { return }   # 고친 폼이 있으면 먼저 묻는다(취소면 달 · 폼을 그대로 둔다)
    if ($entry) { $entry = & $find; if (-not $entry) { return } }   # [저장]했으면 같은 기록이라도 저장한 뒤 값으로 연다
    $script:month = [datetime]::new($target.Year, $target.Month, 1); $script:form = $null; $script:viewKey = $null
    Update-WtAttendanceView
    if ($entry) { Show-WtAttForm $entry } else { Show-WtAttForm $null -Date (ConvertTo-WtDateText $newDate) -Kind 'leave' }
}
# ---- 설정 → 기능 → 근태: 근무지 · 출장 일수 (Register-WtAddon -SettingRows)
function Update-WtAttSettingUi($Ui = $null) {
    if (-not $Ui) { $Ui = $script:attSettingUi }
    if (-not $Ui) { return }
    $places = @(Get-WtAttendancePlaces)
    $defaultPlace = Get-WtAttendanceDefaultPlace
    $Ui.Syncing = $true
    try {
        $Ui.Default.Items.Clear()
        foreach ($p in $places) { [void]$Ui.Default.Items.Add($p) }
        $Ui.Default.SelectedItem = $defaultPlace
    } finally { $Ui.Syncing = $false }
    # 입력칸은 다시 만들지 않는다(칩만 그 앞에 새로 놓는다). 치던 글과 포커스가 남는다
    while ($Ui.List.Children.Count -gt 1) { $Ui.List.Children.RemoveAt(0) }
    $canRemove = $places.Count -gt 1
    foreach ($p in $places) {
        $chip = [Windows.Controls.Border]::new(); Set-WtStyle $chip 'Attendance.PlaceChip'
        $row = New-WtStack Horizontal 0
        $label = New-WtText $p 'Attendance.PlaceChipText'
        $btn = [Windows.Controls.Button]::new(); Set-WtStyle $btn 'Attendance.PlaceChipRemove'
        [Windows.Automation.AutomationProperties]::SetName($btn, "$p 삭제")
        $btn.Tag = @{ Ui = $Ui; Place = $p }
        $btn.IsEnabled = $canRemove
        $btn.ToolTip = if ($canRemove) { "$p 삭제" } else { '근무지는 하나 이상 남겨 두세요.' }
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($btn, $true)
        $btn.Add_Click({ param($s, $e) Invoke-WtAttPlaceRemove $s.Tag.Ui $s.Tag.Place })
        [void]$row.Children.Add($label); [void]$row.Children.Add($btn)
        $chip.Child = $row
        $Ui.List.Children.Insert($Ui.List.Children.Count - 1, $chip)
    }
}
function Invoke-WtAttPlaceAdd($Ui) {
    if (-not $Ui) { $Ui = $script:attSettingUi }
    if (-not $Ui) { return }
    try {
        Add-WtAttendancePlace ([string]$Ui.Input.Text)
        $Ui.Input.Text = ''
        $Ui.Error.Text = ''; $Ui.Error.Visibility = 'Collapsed'
        Set-WtInputError $Ui.Input ''
        Update-WtAttSettingUi $Ui
        [void]$Ui.Input.Focus()
    } catch {
        $Ui.Error.Text = $_.Exception.Message; $Ui.Error.Visibility = 'Visible'
        Set-WtInputError $Ui.Input $_.Exception.Message
        [void](Set-WtInputFocus $Ui.Input)
    }
}
function Invoke-WtAttPlaceRemove($Ui, [string]$Place) {
    if (-not $Ui) { $Ui = $script:attSettingUi }
    if (-not $Ui) { return }
    try {
        Remove-WtAttendancePlace $Place
        $Ui.Error.Text = ''; $Ui.Error.Visibility = 'Collapsed'
        Set-WtInputError $Ui.Input ''
        Update-WtAttSettingUi $Ui
    } catch {
        $Ui.Error.Text = $_.Exception.Message; $Ui.Error.Visibility = 'Visible'
        Update-WtAttSettingUi $Ui
    }
}
function New-WtAttSettingRows {
    $defaultCombo = [Windows.Controls.ComboBox]::new(); Set-WtStyle $defaultCombo 'Setting.Combo'
    [Windows.Automation.AutomationProperties]::SetAutomationId($defaultCombo, 'Settings-AttendanceDefaultPlace')
    [Windows.Automation.AutomationProperties]::SetName($defaultCombo, '기본 근무지')

    $listCol = New-WtStack Vertical 4
    $inputSlot = [Windows.Controls.Grid]::new()
    $inputBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $inputBox 'Attendance.PlaceInput'
    [Windows.Automation.AutomationProperties]::SetAutomationId($inputBox, 'Settings-AttendancePlaceInput')
    [Windows.Automation.AutomationProperties]::SetName($inputBox, '새 근무지')
    $inputBox.ToolTip = 'Enter를 치면 추가합니다. 예: 본사, 데이터센터'
    $inputHint = New-WtText '근무지 추가' 'Input.Hint'
    $inputBox.Add_TextChanged({ param($s, $e) $s.Tag.Hint.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    [void]$inputSlot.Children.Add($inputBox); [void]$inputSlot.Children.Add($inputHint)
    $errorText = New-WtText '' 'T.Error'; $errorText.Visibility = 'Collapsed'; $errorText.HorizontalAlignment = 'Right'
    [Windows.Automation.AutomationProperties]::SetAutomationId($errorText, 'Settings-AttendancePlaceError')
    $chipList = [Windows.Controls.WrapPanel]::new(); $chipList.HorizontalAlignment = 'Right'
    [Windows.Automation.AutomationProperties]::SetAutomationId($chipList, 'Settings-AttendancePlaceList')
    [void]$chipList.Children.Add($inputSlot)
    [void](Add-WtChild $listCol $chipList); [void](Add-WtChild $listCol $errorText)

    $ui = @{ Default = $defaultCombo; Input = $inputBox; Hint = $inputHint; Error = $errorText; List = $chipList; Syncing = $false }
    $script:attSettingUi = $ui
    $defaultCombo.Tag = $ui; $inputBox.Tag = $ui; $chipList.Tag = $ui
    $defaultCombo.Add_SelectionChanged({
        param($s, $e)
        $target = $s.Tag
        if (-not $target -or $target.Syncing -or -not $s.SelectedItem) { return }
        try {
            Set-WtAttendanceDefaultPlace ([string]$s.SelectedItem)
            $target.Error.Text = ''; $target.Error.Visibility = 'Collapsed'
        } catch {
            $target.Error.Text = $_.Exception.Message; $target.Error.Visibility = 'Visible'
            Update-WtAttSettingUi $target
        }
    })
    $inputBox.Add_KeyDown({
        param($s, $e)
        if ($e.Key -eq [Windows.Input.Key]::Return) {
            $e.Handled = $true
            Invoke-WtAttPlaceAdd $s.Tag
        }
    })
    $chipList.Add_Loaded({ param($s, $e) if ($s.Tag) { $script:attSettingUi = $s.Tag; Update-WtAttSettingUi $s.Tag } })
    Update-WtAttSettingUi $ui
    $trip = New-WtSegmented @(@('all', '걸친 날 모두'), @('workdays', '쉬는 날 빼고')) ([string](Get-WtSetting 'attendance.tripDays')) 'WtAttTripDays' { param($value) Set-WtSetting 'attendance.tripDays' $value }
    [Windows.Automation.AutomationProperties]::SetName($trip, '출장 일수')
    @(
        @{ Group = '근무지'; Label = '기본 근무지'; Control = $defaultCombo }
        @{ Group = '근무지'; Label = '근무지 목록'; Control = $listCol }
        @{ Group = '계산'; Label = '출장 일수'; Control = $trip; Note = '사이드바의 출장 일수를 세는 방법입니다. 쉬는 날은 주말 · 휴무일입니다.' }
    )
}
# 글자 크기를 바꾸면 표의 고정 폭 열도 같은 비율로 바꾼다(화면이 떠 있는 동안에도). 열은 시각 트리 밖이라 자원으로 묶이지 않는다
Register-WtSettingHandler {
    param($key, $value)
    if ($key -ceq 'ui.fontScale' -and $script:table) { Set-WtTableColumnScale $script:table }
    elseif ($key -ceq 'attendance.places') {
        Update-WtAttSettingUi
        Update-WtAttClockPlace
        if ($script:view) { $script:viewKey = $null; Update-WtAttendanceView }
    } elseif ($key -ceq 'attendance.tripDays') {
        if ($script:view) { $script:viewKey = $null; Update-WtAttendanceView }
    } elseif ($key -ceq 'attendance.defaultPlace') {
        Update-WtAttSettingUi
        Update-WtAttClockPlace -UseDefault
        $script:lastDefaultPlace = Get-WtAttendanceDefaultPlace
        if ($script:view) { $script:viewKey = $null; Update-WtAttendanceView }
    }
}
Register-WtAddon -Id 'attendance' -Title '근태' -Icon 0xE823 -Group '일과' -Order 30 -WarmUp Full `
    -SettingRows { New-WtAttSettingRows } `
    -Badge {
        $data = Get-WtAttendanceData; if ($data.Error) { throw $data.Error }
        # 쉬는 날(근무 요일 아님 · 휴무일 · 하루 종일 휴가)에는 찍을 일이 없어 점을 띄우지 않는다
        if (Test-WtAttRestDay ([datetime]::Today) $data.Entries) { return $null }
        foreach ($entry in $data.Entries) {
            if ($entry.State -ceq 'ok' -and $entry.Kind -ceq 'work' -and $entry.HasTime -and $entry.StartDate -eq [datetime]::Today) { return $null }
        }
        'dot'
    } `
    -BadgeKind dot -BadgeToolTip '오늘 안 찍음' -NewView { New-WtAttendanceView } -Refresh {
        Invoke-WtCachedView $script:view $script:month.Ticks -Force:(!$script:viewKey) -Dirty { Test-WtAttFormDirty } -Refresh { Update-WtAttendanceView }
    } `
    -OnOpen { param($OpenArgs) Open-WtAttArgs $OpenArgs } `
    -ConfirmExit @{ Pending = { Test-WtAttFormDirty }; Confirm = { Confirm-WtAttFormLeave } } `
    -DateMenu { param([datetime]$Date) Get-WtAttDateMenu $Date } `
    -CalendarItems { param([datetime]$From, [datetime]$To) $data = Get-WtAttendanceData; if ($data.Error) { throw $data.Error }; Get-WtAttendanceCalendarItems $From $To $data.Entries } `
    -ImportLegacy { param($folder) Import-WtAttendanceLegacy $folder } `
    -Shortcuts @(, @('Enter / Ctrl+S', '편집 폼 저장 (Enter는 한 줄 칸에서)')) `
    -Help @('월별 출퇴근 기록과 초과근무를 확인합니다.', '출근 버튼 앞의 고르기 칸에서 근무지를 골라 출근합니다. 근무지 목록과 기본 근무지는 설정 → 기능 → 근태에서 바꿀 수 있고, 출장 기록은 편집 폼에서 장소를 적습니다.', '휴가는 종류(연차 · 오전 반차 · 오후 반차 · 대휴 등)를 고릅니다. 반차는 설정 → 업무시간의 반차 나누는 시각을 따르고, 그날만 다르면 폼에서 시각을 고칩니다.', '대휴는 「대휴 발생」 기록으로 생긴 일수를 넣으면 사이드바에 남은 일수가 보입니다. 일정 달력 날짜를 우클릭해 휴가를 바로 넣을 수도 있습니다.')
Register-WtCalendarStores -Id 'addon:attendance' -Names @('attendance')
Export-ModuleMember -Function Format-WtHours, Format-WtDays, Test-WtAttInMonth
