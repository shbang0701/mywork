# @wt-addon {"id":"attendance","title":"근태","icon":59427,"group":"일과","order":30,"calendarStores":["attendance"],"hooks":["CalendarItems","DateMenu","SettingRows","ImportLegacy"],"styles":["Calendar"]}
# WorkTool 새 버전(WPF) — attendance 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\attendance\Attendance.psm1 ----
New-Module -Name 'WorkTool.addon.attendance.Attendance' -ScriptBlock {
# 근태 화면. 원자료·계산·저장은 AttendanceData, 모양은 core/Ui의 Attendance.*가 맡는다.
$ErrorActionPreference = 'Stop'
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:month = [datetime]::new([datetime]::Today.Year, [datetime]::Today.Month, 1)
$script:view = $null
$script:form = $null
$script:attSettingUi = $null
$script:lastDefaultPlace = $null
$script:kindNames = @{ work = '근무'; leave = '휴가'; trip = '출장'; overtime = '업무외'; 'leave-grant' = '대휴 발생'; other = '기타' }
$script:leaveChoices = @('annual', 'half-am', 'half-pm', 'comp', 'sick', 'family', 'other')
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
function New-WtAttTableRow($Entry, [datetime]$Month, $DayOff) {
    $range = Get-WtLeaveRange $Entry
    $last = $Month.AddMonths(1).AddDays(-1)
    [pscustomobject]@{
        Date = Format-WtDate $Entry.StartDate -Kind table -Year none -End $(if ($Entry.HasTime) { $null } else { $Entry.EndDate }); Kind = Get-WtAttKindName $Entry
        Start = $(if ($range) { $range[0].ToString('HH:mm', $script:inv) } elseif ($Entry.HasTime) { $Entry.Start.ToString('HH:mm', $script:inv) } else { '' })
        End = $(if ($range) { $range[1].ToString('HH:mm', $script:inv) } elseif ($Entry.HasTime -and $Entry.HasEnd) { $Entry.End.ToString('HH:mm', $script:inv) } else { '' })
        Place = $(if ($Entry.Kind -ceq 'work') { if ($Entry.Place) { $Entry.Place } else { '작업장' } }
            elseif ($Entry.Kind -ceq 'trip') { if ($Entry.Place) { $Entry.Place } else { '—' } }
            elseif ($Entry.Kind -ceq 'overtime') { if ($Entry.How -ceq 'onsite') { if ($Entry.Place) { $Entry.Place } else { '작업장' } } elseif ($Entry.How -ceq 'remote') { '원격' } else { '—' } }
            else { '—' })
        Travel = $(if ($Entry.Kind -ceq 'overtime' -and $Entry.Travel -gt 0) { Format-WtHours $Entry.Travel } else { '' })
        Duration = $(if ($Entry.Kind -ceq 'leave') { "$(Format-WtDays (Get-WtLeaveDays $Entry $Month $last $DayOff))일" } elseif ($Entry.Kind -ceq 'leave-grant') { "+$(Format-WtDays $Entry.LeaveDays)일" }
            elseif ($null -ne $Entry.Minutes) { Format-WtHours $Entry.Minutes } else { '' })
        Note = $Entry.Note; Problem = $(if ($Entry.Problem) { $Entry.Problem } elseif ($Entry.Kind -ceq 'work' -and -not $Entry.HasEnd) { '퇴근 기록 없음' } else { $null }); Entry = $Entry   # 문제가 없으면 $null(빈 글이면 빈 말풍선이 뜬다)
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
function Get-WtAttLeaveCode {
    $name = [string]$script:form.Fields.leaveType.SelectedItem
    if ($script:form.LeaveCodes.ContainsKey($name)) { $script:form.LeaveCodes[$name] } else { '' }
}
function Get-WtAttHalfTimes([string]$Code, [string]$DateText) {
    $day = ConvertFrom-WtDateText $DateText
    if (-not $day) { $day = [datetime]::Today }
    $hours = Get-WtWorkHours -Date $day
    $split = Get-WtHalfDaySplit $hours
    if ($Code -ceq 'half-am') { @([string]$hours['work.start'], $split) } else { @($split, [string]$hours['work.end']) }
}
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
function Show-WtAttForm($Entry, [string]$Date = '', [string]$Kind = '') {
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
    Register-WtFormSaveKeys $body { if ($script:form -and $script:form.Save.IsEnabled) { Save-WtAttForm } }
    foreach ($key in 'start', 'end') { $script:form.Fields[$key].Add_LostKeyboardFocus({ param($s, $e) if ($script:form -and $script:form.Timed) { Update-WtTimeInput $s } }) }
    $save.IsEnabled = -not $Entry -or $Entry.State -ceq 'ok'
    if ($Entry -and $Entry.Problem) { $save.ToolTip = $Entry.Problem }
    $scroll.Content = $col; [void]$body.Children.Add($scroll); $script:detail.Content = $body; $script:side.Title.Text = if ($Entry) { '기록 편집' } else { '새 기록' }
    Select-WtAttRow
    if ($script:side.Rail.Visibility -eq 'Visible') { $script:side.Open.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
}

$script:cellFields = @('date', 'kind', 'start', 'end', 'place', 'out', 'end', 'note')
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
function Update-WtAttBadges { if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges } }

function Test-WtAttSameEntry($A, $B) {
    if ($null -eq $A -or $null -eq $B) { return $false }
    if ($A.Id -and $B.Id) { return $A.Id -ceq $B.Id }
    [object]::ReferenceEquals($A, $B)
}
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
    if ($timed) { Update-WtTimeInput $fields.start; Update-WtTimeInput $fields.end }
    $startTime = $null; $endTime = $null; $end = $null; $grantDays = $null
    if ($kind -ceq 'leave-grant') {
        $number = 0.0
        $ok = [double]::TryParse($fields.days.Text.Trim(), [Globalization.NumberStyles]::Float, $script:inv, [ref]$number)
        if (-not $ok -or $number -le 0 -or $number -gt 366 -or $number * 2 -ne [math]::Floor($number * 2)) { Set-WtAttFormError days '일수는 0.5일 단위로 적으세요.' } else { $grantDays = $number }
    } elseif ($half) {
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
        if ($fields.out.Text -or $fields.back.Text -or ($old -and $null -ne (Get-WtField $old.Item 'travel'))) { $patch.travel = $travel }
    }
    if ($kind -ceq 'leave') {
        $patch.leave = @{ type = $leaveCode }
        if (-not $old -or $old.Kind -cne 'leave' -or $old.LeaveType -cne $leaveCode) { $patch.leave.days = $null }
        if ($half -and $date) {
            $rule = @(Get-WtAttHalfTimes $leaveCode $fields.date.Text)
            if ($fields.start.Text -ceq $rule[0] -and $fields.end.Text -ceq $rule[1]) { $patch.start.time = $null; $patch.end = $null }
        }
    }
    if ($kind -ceq 'leave-grant') { $patch.start.time = $null; $patch.end = $null; $patch.leave = @{ type = 'comp'; days = $grantDays } }
    try {
        [void](Get-WtAttendanceData)
        $result = Save-WtAttendanceItem $script:form.Store $patch -Id $(if ($old) { $old.Id } else { '' })
        if (-not $result.Success) { Set-WtAttFormError end $result.Reason; return }
        $script:form = $null; $script:viewKey = $null; Update-WtAttendanceView
        Update-WtAttBadges
    } catch { Set-WtAttFormError note $_.Exception.Message }
}
# ---- 폼을 떠날 때 묻기 (11-22 실사용 보고, 일정 폼과 같음)
function Test-WtAttFormDirty {
    $f = $script:form
    [bool]($f -and $null -ne $f.Initial -and (Get-WtFormState $f.Fields) -cne $f.Initial)
}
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
function Add-WtAttQuickLeave($Arg) {
    $data = Get-WtAttendanceData
    if ($data.Error) { throw $data.Error }
    $result = Save-WtAttendanceItem $data.Store @{ kind = 'leave'; start = @{ date = [string]$Arg.Date; time = $null }; end = $null; leave = @{ type = [string]$Arg.Type; days = $null }; note = '' }
    if (-not $result.Success) { throw $result.Reason }
    $script:viewKey = $null
}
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
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\attendance\Attendance.psm1 끝 ----

# ---- addons\attendance\AttendanceData.psm1 ----
New-Module -Name 'WorkTool.addon.attendance.AttendanceData' -ScriptBlock {
# 근태 데이터 (화면 없음): 형식 검사 · schema 1 → 2 이전 · 예전 CSV 가져오기(합치기) · 월 요약 규칙. 화면은 Attendance.psm1.
# 형식과 규칙 전체: docs/plans/schedule-attendance-design.md 「근태 형식」. 공통 틀은 core\Records.psm1, 휴무일은 core\Calendar.psm1
# 저장소 attendance.json (schema 2). 항목:
#   id       한 번 정하면 바꾸지 않는다. 예전 CSV의 id는 그대로
#   kind     work 출근 · 퇴근 / overtime 업무외시간 · 출동 / trip 출장 / leave 휴가 / leave-grant 휴가 발생(대휴) / other 기타(보이기만, 계산에서 뺌)
#            모르는 값이면 읽기 전용 (2차 후보: oncall 대기 · month-close 월 마감)
#   start    { date, time }. time = null이면 날짜만 (출장 · 휴가 · 휴가 발생). 오전 · 오후 반차만 그날만 다른 시각을 적을 수 있다(설계 15.2)
#   end      { date, time } 또는 null. 끝 날짜는 그날 포함. 밤을 넘기거나 24시간이 넘어도 끝 날짜를 그대로 적는다
#            work의 end = null이면 「퇴근 기록 없음」(0시간이 아니라 모름). overtime의 end = null이면 「끝 시각 없음」
#            시작과 끝은 둘 다 시각이 있거나 둘 다 없다
#   place · note   글 (비면 ""). place: 출장지 · 현장
#   tags     [ 글 ]
#   overtime { how: "remote" 원격 · "onsite" 현장 · null, ref: 관련 번호(작업 · 변경 · 장애 번호, 글) }   kind = overtime일 때
#   travel   { out, back } 선택 이동 분. 각각 정수 0~1440, 업무외에만 쓰며 없으면 이동 없음.
#   leave    { type, days }   kind = leave일 때
#            type annual 연차 · half 반차 · half-am 오전 반차 · half-pm 오후 반차 · sick 병가 · family 경조사 · comp 대휴(대체 휴가) · other 기타
#            days null = 규칙대로 센다(아래), 숫자 = 사람이 정한 차감 일수(회사가 정한 사실이라 저장한다)
#            kind = leave-grant일 때는 { type: comp, days: 생긴 일수(0.5 단위) }. 다른 type은 읽기 전용(설계 15.3)
#   rev · created · updated · deleted · origin   일정과 같다 (core\Records.psm1, ScheduleData.psm1 맨 위)
#   범위: 출근 · 업무외 기록 하나는 31일까지, leave.days는 0~366 (밖이면 그 항목만 고칠 항목). 저장은 저장소 핸들로만 한다(Save-WtAttendanceItems)
# 하루 근무 시간 · 월 합계 같은 계산 값은 저장하지 않는다. 계산 규칙은 이 파일의 Get-WtAttendanceSummary 하나에 모으고 이름(att-3)을 붙인다.
# 읽기 규칙: 모르는 칸 · 맨 위 키는 그대로 둔다. 모르는 kind · leave.type · overtime.how가 든 항목은 읽기 전용(계산에서 뺌),
#   날짜 · 시각을 못 읽는 항목은 「고칠 항목」. 두 경우 모두 저장할 때 그대로 쓴다.

$ErrorActionPreference = 'Stop'

$script:schema = 2
$script:rule = 'att-3'
$script:kinds = @('work', 'overtime', 'trip', 'leave', 'leave-grant', 'other')
$script:leaveTypes = @('annual', 'half', 'half-am', 'half-pm', 'sick', 'family', 'comp', 'other')
$script:halfTypes = @('half', 'half-am', 'half-pm')
$script:halfDayTypes = @('half-am', 'half-pm')   # 오전 · 오후를 아는 반차. 휴가 구간을 정규 구간에서 뺀다
$script:grantTypes = @('comp')                     # 휴가 발생(leave-grant)이 아는 type
$script:leaveNames = @{ annual = '연차'; half = '반차'; 'half-am' = '오전 반차'; 'half-pm' = '오후 반차'; sick = '병가'; family = '경조사'; comp = '대휴'; other = '휴가' }
$script:hows = @('remote', 'onsite')
$script:typeMap = @{ '출근' = 'work'; '업무외시간 근무' = 'overtime'; '출장' = 'trip'; '휴가' = 'leave' }
$script:leaveMap = @{ '연차' = 'annual'; '오전 반차' = 'half-am'; '오후 반차' = 'half-pm'; '병가' = 'sick'; '경조사' = 'family'; '대체 휴무' = 'comp' }
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:cache = $null
$script:lastImport = $null
$script:maxSpanDays = 31            # 출근 · 업무외 기록 하나의 길이 (31일까지)
$script:maxLeaveDays = 366          # 사람이 정한 휴가 일수
<#
예전 attendance.csv의 칸 하나가 정하는 항목 칸 (다시 가져올 때 이 경로만 기존 항목에 옮긴다. 나머지 칸은 건드리지 않는다).
업무외 끝 날짜는 시작 날짜 · 시각에 따라 정해지므로 StartDate · StartTime도 end.date를 정한다. 종류(Type)가 바뀌면 종류별 칸을 통째로 다시 맞춘다.
목록 칸 tags는 CSV가 소유하지 않는다
#>
$script:csvOwned = @{
    Type = @('kind', 'start.time', 'end', 'overtime', 'leave', 'note', 'place')
    StartDate = @('start.date', 'end.date'); StartTime = @('start.time', 'end.date'); EndDate = @('end.date'); EndTime = @('end.time', 'end.date')
    Place = @('place'); Detail = @('note', 'leave.type')
}

Register-WtSettingDefault 'attendance.tripDays' 'all'   # 출장 일수: all = 걸친 날 모두 · workdays = 주말 · 휴무일 빼고
Register-WtSettingDefault 'attendance.places' @('작업장', '원격')
Register-WtSettingDefault 'attendance.defaultPlace' '작업장'

# ---- 근무지 설정
function Get-WtAttendancePlaces {
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $list = [Collections.Generic.List[string]]::new()
    foreach ($raw in @(Get-WtSetting 'attendance.places')) {
        if ($null -eq $raw) { continue }
        $placeName = ([string]$raw).Trim()
        if (-not $placeName -or $placeName -ceq '—') { continue }
        if ($seen.Add($placeName)) { $list.Add($placeName) }
    }
    if (-not $list.Count) { return @('작업장', '원격') }
    $list.ToArray()
}

function Get-WtAttendanceDefaultPlace {
    $places = @(Get-WtAttendancePlaces)
    $defaultPlace = [string](Get-WtSetting 'attendance.defaultPlace')
    if ($places -ccontains $defaultPlace) { return $defaultPlace }
    $places[0]
}

function Add-WtAttendancePlace([string]$Name) {
    $trimmed = if ($null -eq $Name) { '' } else { $Name.Trim() }
    if (-not $trimmed) { throw [ArgumentException]::new('근무지 이름을 입력하세요.') }
    if ($trimmed -ceq '—') { throw [ArgumentException]::new('사용할 수 없는 이름입니다.') }
    if ($trimmed.Length -gt 30) { throw [ArgumentException]::new('근무지 이름은 30자 이내로 입력하세요.') }
    $places = @(Get-WtAttendancePlaces)
    if ($places -ccontains $trimmed) { throw [ArgumentException]::new('이미 있는 근무지입니다.') }
    $next = @($places) + @($trimmed)
    Set-WtSetting 'attendance.places' $next
}

function Remove-WtAttendancePlace([string]$Name) {
    $places = @(Get-WtAttendancePlaces)
    if ($places.Count -le 1) { throw [ArgumentException]::new('근무지는 하나 이상 남겨 두세요.') }
    if ($places -cnotcontains $Name) { throw [ArgumentException]::new('없는 근무지입니다.') }
    $next = @($places | Where-Object { $_ -cne $Name })
    Set-WtSetting 'attendance.places' $next
    $currentDefault = [string](Get-WtSetting 'attendance.defaultPlace')
    if ($currentDefault -ceq $Name -or $next -cnotcontains $currentDefault) {
        Set-WtSetting 'attendance.defaultPlace' $next[0]
    }
}

function Set-WtAttendanceDefaultPlace([string]$Name) {
    $places = @(Get-WtAttendancePlaces)
    if ($places -cnotcontains $Name) { throw [ArgumentException]::new('등록된 근무지 중에서 고르세요.') }
    Set-WtSetting 'attendance.defaultPlace' $Name
}

# ---- 읽기 · 쓰기
function Open-WtAttendanceStore {
    Open-WtStore -Name 'attendance' -Schema $script:schema -Migrate { param($doc, $from) Update-WtAttendanceSchema $doc $from }
}

function Save-WtAttendanceItems($Store, [object[]]$Items) {
    [void](Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems @($Items)))
    $script:cache = $null
}

function Get-WtAttendanceData {
    Get-WtConvertedStore -Name 'attendance' -Schema $script:schema -Convert ${function:ConvertFrom-WtAttendanceItem} -Cache ([ref]$script:cache) -Migrate ${function:Update-WtAttendanceSchema}
}

# ---- 항목 하나 읽기
function Test-WtAttObject($Value) { $null -ne $Value -and $Value -isnot [string] -and $Value -isnot [ValueType] -and $Value -isnot [array] }

function Read-WtAttPoint($Point, [string]$What) {
    if (-not (Test-WtAttObject $Point)) { return @{ Problem = "${What} 모양이 틀렸습니다" } }
    $d = ConvertFrom-WtDateText ([string]$Point.date)
    if ($null -eq $d) { return @{ Problem = "${What} 날짜를 읽지 못했습니다: '$($Point.date)'" } }
    $t = $null
    if ($null -ne $Point.time) {
        $t = ConvertFrom-WtTimeText ([string]$Point.time)
        if ($null -eq $t) { return @{ Problem = "${What} 시각을 읽지 못했습니다: '$($Point.time)'" } }
    }
    @{ Date = $d; Time = $t; Problem = '' }
}

<#
저장된 항목 하나 → 화면 · 계산용 값. 저장 파일은 바꾸지 않는다(Item에 원래 객체가 그대로 있다).
State: ok · readonly(새 버전의 값) · broken(고칠 항목) · deleted
나머지: Id · Kind · StartDate · EndDate(그날 포함) · Start · End([datetime], 시각이 없으면 날짜 0시) · HasTime · HasEnd
        Minutes(시작~끝 분, 시각이 없거나 끝이 없으면 $null) · Place · Note · How · Ref · LeaveType · LeaveDays(사람이 정한 일수 | $null) · Problem
#>
function ConvertFrom-WtAttendanceItem($Item) {
    $e = [ordered]@{ Id = ''; Item = $Item; State = 'ok'; Problem = ''; Kind = ''; StartDate = $null; EndDate = $null; Start = $null; End = $null
        HasTime = $false; HasEnd = $false; Minutes = $null; Place = ''; Note = ''; How = $null; Ref = ''; LeaveType = $null; LeaveDays = $null
        TravelOut = 0; TravelBack = 0; Travel = 0 }
    if (Test-WtDeleted $Item) { $e.Id = [string]$Item.id; $e.State = 'deleted'; return [pscustomobject]$e }
    if (-not (Test-WtAttObject $Item)) { $e.State = 'broken'; $e.Problem = '항목 모양이 틀렸습니다'; return [pscustomobject]$e }
    $e.Id = [string]$Item.id; $e.Kind = [string]$Item.kind; $e.Place = [string]$Item.place; $e.Note = [string]$Item.note
    $problem = ''
    $s = Read-WtAttPoint $Item.start '시작'
    if ($s.Problem) { $problem = $s.Problem }
    else {
        $e.StartDate = $s.Date; $e.HasTime = $null -ne $s.Time
        $e.Start = if ($e.HasTime) { $s.Date + $s.Time } else { $s.Date }
        $e.EndDate = $s.Date; $e.End = $e.Start
        if ($null -ne $Item.end) {
            $f = Read-WtAttPoint $Item.end '끝'
            if ($f.Problem) { $problem = $f.Problem }
            elseif (($null -ne $f.Time) -ne $e.HasTime) { $problem = '시작과 끝 중 한쪽에만 시각이 있습니다' }
            else {
                $e.HasEnd = $true; $e.EndDate = $f.Date
                $e.End = if ($e.HasTime) { $f.Date + $f.Time } else { $f.Date }
                if ($e.End -lt $e.Start) { $problem = '끝이 시작보다 이릅니다' }
                elseif ($e.Kind -in 'work', 'overtime' -and ($e.End - $e.Start).TotalDays -gt $script:maxSpanDays) { $problem = "기록 하나가 $($script:maxSpanDays)일을 넘습니다" }
                elseif ($e.HasTime) { $e.Minutes = [int]($e.End - $e.Start).TotalMinutes }
            }
        }
    }
    if ($script:kinds -cnotcontains $e.Kind) { $e.State = 'readonly'; $e.Problem = "새 버전의 근태 종류입니다: '$($e.Kind)'"; return [pscustomobject]$e }
    if ($e.Kind -eq 'overtime') {
        $travel = Get-WtField $Item 'travel'
        $hasTravel = if ($Item -is [Collections.IDictionary]) { $Item.Contains('travel') } else { $null -ne $Item.PSObject.Properties['travel'] }
        if ($hasTravel) {
            if (-not (Test-WtRecordObject $travel)) { if (-not $problem) { $problem = '이동은 가는 길 · 오는 길 분을 적으세요.' } }
            else {
                foreach ($part in 'out', 'back') {
                    $minutes = ConvertFrom-WtWhole (Get-WtField $travel $part) 0 1440
                    if ($null -eq $minutes) { if (-not $problem) { $problem = '이동은 0~1440의 정수 분으로 입력하세요.' } }
                    elseif ($part -ceq 'out') { $e.TravelOut = [int]$minutes } else { $e.TravelBack = [int]$minutes }
                }
                $e.Travel = $e.TravelOut + $e.TravelBack
            }
        }
        $o = $Item.overtime
        if ($null -ne $o) {
            if (-not (Test-WtAttObject $o)) { if (-not $problem) { $problem = '업무외 정보(overtime) 모양이 틀렸습니다' } }
            else {
                $e.Ref = [string]$o.ref
                if ($null -ne $o.how) {
                    if ($script:hows -cnotcontains [string]$o.how) { $e.State = 'readonly'; $e.Problem = "새 버전의 업무외 방식입니다: '$($o.how)'"; return [pscustomobject]$e }
                    $e.How = [string]$o.how
                }
            }
        }
    }
    if ($e.Kind -in 'leave', 'leave-grant') {
        $l = $Item.leave
        if (-not (Test-WtAttObject $l) -or $null -eq $l.type) { if (-not $problem) { $problem = '휴가 종류가 없습니다' } }
        else {
            $known = if ($e.Kind -eq 'leave') { $script:leaveTypes } else { $script:grantTypes }
            if ($known -cnotcontains [string]$l.type) {
                $what = if ($e.Kind -eq 'leave') { '휴가 종류' } else { '휴가 발생 종류' }
                $e.State = 'readonly'; $e.Problem = "새 버전의 ${what}입니다: '$($l.type)'"; return [pscustomobject]$e
            }
            $e.LeaveType = [string]$l.type
            $days = Get-WtField $l 'days'
            if ($null -ne $days) {
                $v = ConvertFrom-WtNumber $days 0 $script:maxLeaveDays
                if ($null -eq $v) { if (-not $problem) { $problem = "휴가 일수를 읽지 못했습니다(0~$($script:maxLeaveDays)): '$days'" } }
                else { $e.LeaveDays = $v }
            }
        }
        if ($e.Kind -eq 'leave-grant' -and -not $problem) {
            if ($null -eq $e.LeaveDays -or $e.LeaveDays -le 0 -or $e.LeaveDays * 2 -ne [math]::Floor($e.LeaveDays * 2)) { $problem = '생긴 일수는 0.5일 단위로 적으세요' }
            elseif ($e.HasTime -or $null -ne $Item.end) { $problem = '휴가 발생은 날짜 하나만 적습니다' }
        }
        if ($e.Kind -eq 'leave' -and $e.HasTime -and -not $problem) {
            if ($script:halfDayTypes -cnotcontains $e.LeaveType) { $problem = '시각은 오전 · 오후 반차에만 적습니다' }
            elseif (-not $e.HasEnd -or $e.EndDate -ne $e.StartDate -or $e.End -le $e.Start) { $problem = '반차 시각은 같은 날 시작 ~ 끝으로 적습니다' }
        }
    }
    if (-not $e.Id -and -not $problem) { $problem = 'id가 없습니다' }
    $common = Get-WtRecordProblem $Item
    if ($common -and -not $problem) { $problem = $common }
    if ($problem) { $e.State = 'broken'; $e.Problem = $problem }
    [pscustomobject]$e
}

# ---- 월 요약 (규칙 att-2)
function Test-WtAttWorkday([datetime]$Day, $DayOff) {
    $Day.DayOfWeek -ne [DayOfWeek]::Saturday -and $Day.DayOfWeek -ne [DayOfWeek]::Sunday -and
        -not ($DayOff -and $DayOff.Contains((ConvertTo-WtDateText $Day)))
}

function Get-WtLeaveTypeName([string]$Type) { if ($script:leaveNames.ContainsKey($Type)) { $script:leaveNames[$Type] } else { $Type } }

<#
반차의 휴가 구간 @([datetime]시작, [datetime]끝). 설계 15.2
  시각이 적힌 기록은 그 시각(그날만 다른 반차). 없으면 그날 업무시간 규칙(core\Settings.psm1, 설계 15.1):
  오전 반차 = 시작 ~ 반차 나누는 시각, 오후 반차 = 반차 나누는 시각 ~ 끝. 반차가 아니거나 오전 · 오후를 모르는 반차(half)는 $null
#>
function Get-WtLeaveRange($Entry) {
    if ($Entry.Kind -cne 'leave' -or $script:halfDayTypes -cnotcontains $Entry.LeaveType) { return $null }
    if ($Entry.HasTime) { return , @($Entry.Start, $Entry.End) }
    $hours = Get-WtWorkHours -Date $Entry.StartDate
    $split = $Entry.StartDate + (ConvertFrom-WtTimeText (Get-WtHalfDaySplit $hours))
    if ($Entry.LeaveType -ceq 'half-am') { return , @(($Entry.StartDate + (ConvertFrom-WtTimeText $hours['work.start'])), $split) }
    , @($split, ($Entry.StartDate + (ConvertFrom-WtTimeText $hours['work.end'])))
}

<#
대휴 남은 일수(전체 기간, 설계 15.3). 상태가 ok인 기록만 센다.
  Granted = 휴가 발생(leave-grant, comp) 일수 합, Used = 대휴(comp) 휴가가 쓰는 일수 합(앞으로 쓸 것 포함, Get-WtLeaveDays 규칙), Left = Granted − Used
#>
function Get-WtCompBalance([object[]]$Entries) {
    $granted = 0.0; $used = 0.0
    $comp = [Collections.Generic.List[object]]::new()
    $first = $null; $last = $null
    foreach ($e in @($Entries)) {
        if (-not $e -or $e.State -cne 'ok' -or $e.LeaveType -cne 'comp') { continue }
        if ($e.Kind -ceq 'leave-grant') { $granted += $e.LeaveDays }
        elseif ($e.Kind -ceq 'leave') {
            $comp.Add($e)
            if ($null -eq $first -or $e.StartDate -lt $first) { $first = $e.StartDate }
            if ($null -eq $last -or $e.EndDate -gt $last) { $last = $e.EndDate }
        }
    }
    if ($comp.Count) {
        $dayOff = Get-WtHolidayDates $first $last
        foreach ($e in $comp) { $used += Get-WtLeaveDays $e $e.StartDate $e.EndDate $dayOff }
    }
    [pscustomobject]@{ Granted = $granted; Used = $used; Left = $granted - $used }
}

function Test-WtAttRestDay([datetime]$Date, [object[]]$Entries) {
    $day = $Date.Date
    $weekday = (([int]$day.DayOfWeek + 6) % 7) + 1
    if ($weekday -notin @((Get-WtWorkHours -Date $day)['work.days'])) { return $true }
    if ((Get-WtHolidayDates $day $day).Contains((ConvertTo-WtDateText $day))) { return $true }
    foreach ($entry in $Entries) {
        if ($entry -and $entry.State -ceq 'ok' -and $entry.Kind -ceq 'leave' -and $entry.LeaveType -cnotin $script:halfTypes -and
            $entry.StartDate -le $day -and $entry.EndDate -ge $day) { return $true }
    }
    $false
}

function Get-WtLeaveDays($Entry, [datetime]$First, [datetime]$Last, $DayOff) {
    if ($null -ne $Entry.LeaveDays) { if ($Entry.StartDate -ge $First -and $Entry.StartDate -le $Last) { return $Entry.LeaveDays } else { return 0.0 } }
    $a = if ($Entry.StartDate -lt $First) { $First } else { $Entry.StartDate }
    $b = if ($Entry.EndDate -gt $Last) { $Last } else { $Entry.EndDate }
    $n = 0
    for ($d = $a; $d -le $b; $d = $d.AddDays(1)) { if (Test-WtAttWorkday $d $DayOff) { $n++ } }
    if ($script:halfTypes -contains $Entry.LeaveType) { $n * 0.5 } else { [double]$n }
}

<#
그 달 요약 (규칙 att-2). 계산할 수 있는 항목(State ok)만 쓴다. 저장하지 않고 열 때마다 계산한다.
  출근   WorkDays 출근한 날 수(같은 날 여러 번은 하루) · WorkMinutes 퇴근까지 적힌 근무 분 · WorkOpen 퇴근 기록 없는 출근 수
  업무외 시작한 날이 그 달인 기록. OverMinutes 분 합계 · OverCount 건수 · OverOpen 끝 시각 없는 건수(분에 넣지 않음)
  출장   그 달에 걸친 기록. TripCount 건수 · TripDays 일수($TripDays: all = 걸친 날 모두, workdays = 근무일만)
  휴가   LeaveDays: Get-WtLeaveDays 합계 (근무일 = 토 · 일 · 휴무일이 아닌 날)
         = LeaveFixed(사람이 정한 days, 확정) + LeaveEstimated(days가 null이라 지금 규칙 · 휴무일로 센 잠정 값)
  초과 OvertimeSite · OvertimeRemote · OvertimeUnknown 분(작업장 → 원격 → 장소 없음 우선). Travel 이동 분은 별도.
       NoLeaveDays 퇴근 없는 날 수. 지난 날만 센다(오늘은 아직 근무 중일 수 있다, 11-24 실사용: 출근 직후 「퇴근 기록 없음 1일」)
  Skipped 계산에서 뺀 항목 수(읽기 전용 · 고칠 항목). other(기타)는 셈에 넣지 않는다
$DayOff: 휴무일 날짜 모음(yyyy-MM-dd). 주지 않으면 core\Calendar.psm1의 휴무일을 쓴다
$Today: 퇴근 없는 날을 이날 전까지만 센다. 주지 않으면 오늘
#>
function Get-WtAttendanceSummary([datetime]$Month, [object[]]$Entries, $DayOff, [string]$TripDays, [datetime]$Today = [datetime]::Today) {
    $first = [datetime]::new($Month.Year, $Month.Month, 1)
    $last = $first.AddMonths(1).AddDays(-1)
    if ($null -eq $DayOff) { $DayOff = Get-WtHolidayDates $first $last }
    if (-not $TripDays) { $TripDays = [string](Get-WtSetting 'attendance.tripDays') }
    $r = [ordered]@{ Rule = $script:rule; Month = $first; WorkDays = 0; WorkMinutes = 0; WorkOpen = 0; OverMinutes = 0; OverCount = 0; OverOpen = 0
        TripCount = 0; TripDays = 0; LeaveDays = 0.0; LeaveFixed = 0.0; LeaveEstimated = 0.0; Skipped = 0
        OvertimeSite = 0; OvertimeRemote = 0; OvertimeUnknown = 0; Travel = 0; NoLeaveDays = 0 }
    $workDates = [Collections.Generic.HashSet[datetime]]::new()
    foreach ($e in @($Entries)) {
        if ($null -eq $e -or $e.State -eq 'deleted') { continue }
        if ($e.State -ne 'ok') { $r.Skipped++; continue }
        switch ($e.Kind) {
            'work' {
                if ($e.StartDate -lt $first -or $e.StartDate -gt $last) { break }
                [void]$workDates.Add($e.StartDate)
                if ($null -ne $e.Minutes) { $r.WorkMinutes += $e.Minutes } else { $r.WorkOpen++ }
            }
            'overtime' {
                if ($e.StartDate -lt $first -or $e.StartDate -gt $last) { break }
                $r.OverCount++
                if ($null -ne $e.Minutes) { $r.OverMinutes += $e.Minutes } else { $r.OverOpen++ }
            }
            'trip' {
                if ($e.EndDate -lt $first -or $e.StartDate -gt $last) { break }
                $r.TripCount++
                $a = if ($e.StartDate -lt $first) { $first } else { $e.StartDate }
                $b = if ($e.EndDate -gt $last) { $last } else { $e.EndDate }
                for ($d = $a; $d -le $b; $d = $d.AddDays(1)) { if ($TripDays -ne 'workdays' -or (Test-WtAttWorkday $d $DayOff)) { $r.TripDays++ } }
            }
            'leave' {
                if ($e.EndDate -lt $first -or $e.StartDate -gt $last) { break }
                $n = Get-WtLeaveDays $e $first $last $DayOff
                $r.LeaveDays += $n
                if ($null -ne $e.LeaveDays) { $r.LeaveFixed += $n } else { $r.LeaveEstimated += $n }
            }
        }
    }
    $r.WorkDays = $workDates.Count
    $missing = [Collections.Generic.HashSet[datetime]]::new()
    $startedByDay = [Collections.Generic.Dictionary[long, Collections.Generic.List[object]]]::new()
    $leavesByStart = [Collections.Generic.Dictionary[long, Collections.Generic.List[object]]]::new()
    $monthFullLeaves = [Collections.Generic.List[object]]::new()
    foreach ($e in @($Entries)) {
        if (-not $e -or $e.State -cne 'ok') { continue }
        if (($e.Kind -ceq 'work' -or $e.Kind -ceq 'overtime') -and $e.StartDate -ge $first -and $e.StartDate -le $last) {
            $k = $e.StartDate.Ticks
            if (-not $startedByDay.ContainsKey($k)) { $startedByDay[$k] = [Collections.Generic.List[object]]::new() }
            $startedByDay[$k].Add($e)
        } elseif ($e.Kind -ceq 'leave') {
            if ($e.StartDate -ge $first -and $e.StartDate -le $last) {
                $k = $e.StartDate.Ticks
                if (-not $leavesByStart.ContainsKey($k)) { $leavesByStart[$k] = [Collections.Generic.List[object]]::new() }
                $leavesByStart[$k].Add($e)
            }
            if ($e.LeaveType -cnotin $script:halfTypes -and $e.StartDate -le $last -and $e.EndDate -ge $first) {
                $monthFullLeaves.Add($e)
            }
        }
    }
    foreach ($dayPair in $startedByDay.GetEnumerator()) {
        $dayEntries = $dayPair.Value
        $day = $dayEntries[0].StartDate
        $hours = Get-WtWorkHours -Date $day
        $workStart = ConvertFrom-WtTimeText $hours['work.start']; $workEnd = ConvertFrom-WtTimeText $hours['work.end']
        $lunchStart = ConvertFrom-WtTimeText $hours['work.lunchStart']; $lunchEnd = ConvertFrom-WtTimeText $hours['work.lunchEnd']
        $leaveRanges = [Collections.Generic.List[object]]::new()
        if ($leavesByStart.ContainsKey($dayPair.Key)) {
            foreach ($l in $leavesByStart[$dayPair.Key]) {
                $lr = Get-WtLeaveRange $l
                if ($lr) { $leaveRanges.Add(@($lr[0].Ticks, $lr[1].Ticks)) }
            }
        }
        $weekday = if ([int]$day.DayOfWeek -eq 0) { 7 } else { [int]$day.DayOfWeek }
        $fullLeave = $false
        foreach ($fl in $monthFullLeaves) { if ($fl.StartDate -le $day -and $fl.EndDate -ge $day) { $fullLeave = $true; break } }
        $working = $weekday -in $hours['work.days'] -and -not $DayOff.Contains((ConvertTo-WtDateText $day)) -and -not $fullLeave
        $ranges = [Collections.Generic.List[object]]::new()
        $cuts = [Collections.Generic.SortedSet[long]]::new()
        foreach ($entry in $dayEntries) {
            if ($entry.Kind -ceq 'overtime') { $r.Travel += $entry.Travel }
            if ($entry.Kind -ceq 'work' -and -not $entry.HasEnd -and $day -lt $Today.Date) { [void]$missing.Add($day) }
            if (-not $entry.HasTime -or -not $entry.HasEnd -or $entry.End -le $entry.Start) { continue }
            $rank = if ($entry.Kind -ceq 'work') { if ($entry.Place -ceq '원격') { 1 } else { 0 } } elseif ($entry.How -ceq 'onsite') { 0 } elseif ($entry.How -ceq 'remote') { 1 } else { 2 }
            $ranges.Add(@{ A = $entry.Start.Ticks; B = $entry.End.Ticks; Rank = $rank })
            [void]$cuts.Add($entry.Start.Ticks); [void]$cuts.Add($entry.End.Ticks)
        }
        if ($working) {
            $regularA = ($day + $workStart).Ticks; $regularB = ($day + $workEnd).Ticks
            $lunchA = ($day + $lunchStart).Ticks; $lunchB = ($day + $lunchEnd).Ticks
            foreach ($tick in $regularA, $regularB, $lunchA, $lunchB) { [void]$cuts.Add($tick) }
            foreach ($lr in $leaveRanges) { [void]$cuts.Add($lr[0]); [void]$cuts.Add($lr[1]) }
        }
        $points = @($cuts)
        for ($index = 0; $index -lt $points.Count - 1; $index++) {
            $a = $points[$index]; $b = $points[$index + 1]
            $onLeave = $false
            foreach ($lr in $leaveRanges) { if ($a -ge $lr[0] -and $a -lt $lr[1]) { $onLeave = $true; break } }
            if ($working -and ((-not $onLeave -and $a -ge $regularA -and $a -lt $regularB) -or ($a -ge $lunchA -and $a -lt $lunchB))) { continue }
            $winner = 3
            foreach ($range in $ranges) { if ($range.A -le $a -and $range.B -ge $b -and $range.Rank -lt $winner) { $winner = $range.Rank } }
            $length = [int](($b - $a) / [timespan]::TicksPerMinute)
            switch ($winner) { 0 { $r.OvertimeSite += $length }; 1 { $r.OvertimeRemote += $length }; 2 { $r.OvertimeUnknown += $length } }
        }
    }
    $r.NoLeaveDays = $missing.Count
    [pscustomobject]$r
}

# ---- 예전 데이터
function ConvertFrom-WtAttPoint([string]$Date, [string]$Time) {
    $d = ConvertFrom-WtLegacyDate $Date
    $rawTime = $Time.Trim()
    $t = $null
    if ($rawTime) { $t = ConvertFrom-WtLegacyTime $rawTime; if (-not $t) { $t = $rawTime } }
    [ordered]@{ date = $(if ($d) { $d } else { $Date.Trim() }); time = $t }
}

<#
예전 WinForms attendance.csv 줄 하나 → schema 2 항목. 못 읽는 날짜 · 시각은 원래 글을 그 칸에 두어 「고칠 항목」이 되게 하고, 줄 전체는 origin.row에 남긴다.
  Type: 출근 → work, 업무외시간 근무 → overtime, 출장 → trip, 휴가 → leave, 모르는 글 → other(원래 글은 note 앞과 origin.row에)
  업무외시간 근무의 끝: EndTime ≤ StartTime이면 다음 날로 본다(예전 앱의 규칙. 가져올 때 한 번만 추측한다). EndTime이 없으면 end = null
  휴가 Detail: 연차 · 오전 반차 · 오후 반차 · 병가 · 경조사 · 대체 휴무 → 코드, 그 밖에 「반차」가 든 글 → half, 나머지 → other(글은 note에)
  휴가 days는 null(규칙대로 센다). 예전 앱의 규칙(주말 빼기, 반차 × 0.5)과 같은 값이 나온다
#>
function ConvertFrom-WtAttendanceRow($Row, [string]$At) {
    $id = ([string]$Row.Id).Trim()
    if (-not $id) {
        $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((Get-WtRowKey $Row)))
        $id = 'csv-' + [Convert]::ToHexString($hash).Substring(0, 12).ToLowerInvariant()
    }
    $type = ([string]$Row.Type).Trim()
    $kind = $script:typeMap[$type]
    if (-not $kind) { $kind = 'other' }
    $detail = [string]$Row.Detail
    $start = ConvertFrom-WtAttPoint ([string]$Row.StartDate) ([string]$Row.StartTime)
    $endDateText = if (([string]$Row.EndDate).Trim()) { [string]$Row.EndDate } else { [string]$Row.StartDate }
    $item = [ordered]@{ id = $id; kind = $kind; start = $start; end = $null; place = [string]$Row.Place; note = $detail; tags = @(); rev = 0 }
    switch ($kind) {
        { $_ -in 'work', 'overtime' } {
            if (([string]$Row.EndTime).Trim()) {
                $end = ConvertFrom-WtAttPoint ([string]$Row.StartDate) ([string]$Row.EndTime)
                $a = ConvertFrom-WtTimeText ([string]$start.time)
                $b = ConvertFrom-WtTimeText ([string]$end.time)
                $sd = ConvertFrom-WtDateText ([string]$start.date)
                if ($null -ne $a -and $null -ne $b -and $sd -and $b -le $a) { $end.date = ConvertTo-WtDateText $sd.AddDays(1) }
                $item.end = $end
            }
            if ($kind -eq 'overtime') { $item.overtime = [ordered]@{ how = $null; ref = '' } }
        }
        'leave' {
            $lt = $script:leaveMap[$detail.Trim()]
            if (-not $lt) { $lt = if ($detail -like '*반차*') { 'half' } else { 'other' } }
            $end = ConvertFrom-WtAttPoint $endDateText ''
            if ($end.date -ne $start.date) { $item.end = $end }
            $item.leave = [ordered]@{ type = $lt; days = $null }
            if ($script:leaveMap[$detail.Trim()]) { $item.note = '' }
        }
        default {
            $end = ConvertFrom-WtAttPoint $endDateText ([string]$Row.EndTime)
            if ($null -ne $start.time -and $null -eq $end.time) { $end = $null }
            elseif ($null -eq $start.time) { $end.time = $null }
            if ($end -and ($end.date -ne $start.date -or $end.time -ne $start.time)) { $item.end = $end }
            if ($kind -eq 'other' -and $type) { $item.note = if ($detail) { "${type}: $detail" } else { $type } }
        }
    }
    $item.created = $null; $item.updated = $At; $item.deleted = $null
    $item.origin = [ordered]@{ from = 'winforms-csv'; at = $At; rev = 0; row = $Row }
    [pscustomobject]$item
}

<#
schema 1(1단계 WPF) → 2. 1단계 WPF는 예전 CSV를 칸 이름만 바꿔 옮긴 것이라, 예전 CSV 줄로 되돌린 뒤 같은 길(ConvertFrom-WtAttendanceRow)로 바꾼다.
못 읽는 날짜 · 시각은 원래 글 그대로 「고칠 항목」이 된다. 옮기기 전 항목 전체는 origin.prev에 남기고, 모르는 칸도 옮긴다. null · 모양이 틀린 항목도 같은 자리에 둔다
#>
function Update-WtAttendanceSchema($Doc, [int]$From) {
    if ($From -ne 1) { throw "근태 schema $From에서 올리는 방법이 없습니다." }
    $at = Get-WtStamp
    $known = @('id', 'type', 'startDate', 'endDate', 'startTime', 'endTime', 'place', 'detail', 'updated')
    $list = [Collections.Generic.List[object]]::new()
    foreach ($old in @($Doc.items)) {
        if (-not (Test-WtAttObject $old)) { $list.Add($old); continue }
        $row = [pscustomobject][ordered]@{
            Id = [string]$old.id; Type = [string]$old.type; StartDate = [string]$old.startDate; EndDate = [string]$old.endDate
            StartTime = [string]$old.startTime; EndTime = [string]$old.endTime; Place = [string]$old.place; Detail = [string]$old.detail; Updated = [string]$old.updated
        }
        $new = ConvertFrom-WtAttendanceRow $row $at
        $new.origin['via'] = 'schema1'
        $new.origin['prev'] = Copy-WtItem $old
        foreach ($p in @($old.PSObject.Properties)) {
            if ($known -notcontains $p.Name -and -not $new.PSObject.Properties[$p.Name]) { Set-WtField $new $p.Name $p.Value }
        }
        $list.Add($new)
    }
    Set-WtField $Doc 'items' $list.ToArray()
    $Doc
}

function Import-WtAttendanceLegacy([string]$Folder) {
    $csv = Read-WtLegacyCsv $Folder 'attendance'
    if ($null -eq $csv) { return $null }
    $store = Open-WtAttendanceStore
    if ($store.State -eq 'error') { throw $store.Error }
    $at = Get-WtStamp
    $incoming = @(Copy-WtItem @(foreach ($r in $csv.Rows) { ConvertFrom-WtAttendanceRow $r $at }))
    $m = Merge-WtLegacyItems -Items $store.Items -Incoming $incoming -Owned $script:csvOwned
    $legacy = [ordered]@{ file = $csv.File; sha256 = $csv.Sha256; encoding = $csv.Encoding; rows = $csv.Rows.Count; at = $at }
    [void](Save-WtStore -Store $store -Items @(Compress-WtDeletedItems @($m.Items)) -Extra @{ importedFrom = $Folder; legacy = $legacy })
    $script:cache = $null
    $script:lastImport = $m
    $m.Added + $m.Updated
}

function Get-WtAttendanceLastImport { $script:lastImport }

# ---- 편집 · 지금 기록
function Save-WtAttendanceItem($Store, $Patch, [string]$Id, [string]$At = (Get-WtStamp), [string]$ClockPoint = '') {
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = $Id; Store = $Store }
    $now = ConvertFrom-WtStamp $At
    if ($Store.Name -cne 'attendance') { $fail.Reason = '근태 저장소 핸들이 아닙니다'; return $fail }
    if (-not $now) { $fail.Reason = '앱 시각을 읽지 못했습니다'; return $fail }
    if (-not (Test-WtRecordObject $Patch)) { $fail.Reason = '바꿀 칸은 객체여야 합니다'; return $fail }
    $names = if ($Patch -is [Collections.IDictionary]) { @($Patch.Keys) } else { @($Patch.PSObject.Properties.Name) }
    if (@($names | Where-Object { $_ -cnotin @('kind', 'start', 'end', 'place', 'note', 'tags', 'overtime', 'leave', 'travel') }).Count) {
        $fail.Reason = '편집할 수 없는 칸입니다'; return $fail
    }
    if ($ClockPoint -cnotin @('', 'start', 'end')) { $fail.Reason = '찍을 점을 확인하세요'; return $fail }
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { $fail.Reason = $edit.Reason; return $fail }
    $old = Copy-WtItem $edit.Item
    if ($Id) {
        if ((ConvertFrom-WtAttendanceItem $old).State -in 'readonly', 'deleted') { $fail.Reason = '읽기 전용 · 지운 항목은 편집할 수 없습니다'; return $fail }
    } else {
        $edit.Item = [pscustomobject][ordered]@{ id = New-WtId; kind = ''; start = $null; end = $null; place = ''; note = ''; tags = @()
            rev = 0; created = $At; updated = $At; deleted = $null; origin = $null }
    }
    Merge-WtRecordPatch $edit.Item $Patch
    foreach ($pointName in 'start', 'end') {
        $point = Get-WtField $edit.Item $pointName
        if (-not (Test-WtRecordObject $point)) { continue }
        $oldPoint = Get-WtField $old $pointName
        if ($ClockPoint -ceq $pointName) {
            if ($point.date -cne (ConvertTo-WtDateText $now.DateTime) -or $point.time -cne $now.ToString('HH:mm', $script:inv)) {
                $fail.Reason = '찍은 시각과 벽시계가 다릅니다'; return $fail
            }
            Set-WtField $point 'at' $At
        } elseif ($oldPoint -and $point.date -ceq $oldPoint.date -and $point.time -ceq $oldPoint.time -and $null -ne $oldPoint.at) {
            Set-WtField $point 'at' $oldPoint.at
        } else { $point.PSObject.Properties.Remove('at') }
    }
    $entry = ConvertFrom-WtAttendanceItem $edit.Item
    if ($entry.State -ne 'ok') { $fail.Reason = $entry.Problem; return $fail }
    if (($entry.Kind -in 'work', 'overtime' -and -not $entry.HasTime) -or ($entry.Kind -in 'trip', 'leave-grant' -and $entry.HasTime)) {
        $fail.Reason = '출근 · 업무외는 시각, 출장 · 휴가는 날짜만 적으세요'; return $fail
    }
    foreach ($field in 'place', 'note') { Set-WtField $edit.Item $field ([string](Get-WtField $edit.Item $field)) }
    if ($Id) { Set-WtItemEdited $edit.Item $At } else { $edit.Items += , $edit.Item }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now $now)
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $edit.Item.id; Store = $next }
}

function Set-WtAttendanceDeleted($Store, [string]$Id, [bool]$Deleted = $true, [string]$At = (Get-WtStamp)) {
    $edit = Get-WtRecordEdit $Store $Id
    $reason = $edit.Reason
    if ($Store.Name -cne 'attendance') { $reason = '근태 저장소 핸들이 아닙니다' }
    if (-not $Id) { $reason = 'id를 고르세요' }
    if (-not $reason -and (ConvertFrom-WtAttendanceItem $edit.Item).State -eq 'readonly') { $reason = '읽기 전용 항목입니다' }
    if (-not $reason) { $reason = Set-WtRecordDeleted $edit.Item $Deleted $At }
    if (-not $reason -and -not $Deleted -and (ConvertFrom-WtAttendanceItem $edit.Item).State -ne 'ok') { $reason = '내용을 복구할 수 없는 항목입니다' }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $next }
}

function Start-WtAttendanceRecord($Store, [string]$Kind = 'work', [string]$How = '', [string]$Ref = '', [string]$Place = '', [string]$Note = '', [string]$At = (Get-WtStamp)) {
    $now = ConvertFrom-WtStamp $At
    $reason = ''
    if (-not $now -or $Kind -cnotin @('work', 'overtime')) { $reason = '시각 · 기록 종류를 확인하세요' }
    $entries = @(foreach ($i in @($Store.Items)) { ConvertFrom-WtAttendanceItem $i })
    $open = @($entries | Where-Object { $_.State -eq 'ok' -and $_.Kind -ceq $Kind -and -not $_.HasEnd -and ($Kind -ceq 'overtime' -or $_.StartDate -eq $now.Date) })
    if ($open.Count) { $reason = '끝 시각 없는 기록을 먼저 마치거나 고치세요' }
    if ($now -and $Kind -ceq 'work' -and @($entries | Where-Object { $_.State -eq 'ok' -and $_.Kind -ceq 'work' -and $_.StartDate -eq $now.Date }).Count) {
        $reason = '오늘 출근 기록이 이미 있습니다'
    }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = ''; Store = $Store } }
    $patch = @{ kind = $Kind; start = @{ date = ConvertTo-WtDateText $now.DateTime; time = $now.ToString('HH:mm', $script:inv) }; end = $null; place = $Place; note = $Note }
    if ($Kind -ceq 'overtime') { $patch.overtime = @{ how = $(if ($How) { $How } else { $null }); ref = $Ref } }
    Save-WtAttendanceItem $Store $patch -At $At -ClockPoint start
}

function Stop-WtAttendanceRecord($Store, [string]$Kind = 'work', [string]$Id, [string]$At = (Get-WtStamp)) {
    $now = ConvertFrom-WtStamp $At
    $reason = ''
    if (-not $now -or $Kind -cnotin @('work', 'overtime')) { $reason = '시각 · 기록 종류를 확인하세요' }
    $open = @(foreach ($i in @($Store.Items)) {
        $e = ConvertFrom-WtAttendanceItem $i
        if ($e.State -eq 'ok' -and $e.Kind -ceq $Kind -and -not $e.HasEnd -and (-not $Id -or $e.Id -ceq $Id)) { $e }
    })
    if ($open.Count -ne 1) { $reason = '끝낼 기록 하나를 고르세요' }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    Save-WtAttendanceItem $Store @{ end = @{ date = ConvertTo-WtDateText $now.DateTime; time = $now.ToString('HH:mm', $script:inv) } } -Id $open[0].Id -At $At -ClockPoint end
}

# ---- 달력 · 월 보고
function Get-WtAttendanceCalendarItems([datetime]$From, [datetime]$To, [object[]]$Entries) {
    foreach ($e in @($Entries)) {
        if ($e.State -ne 'ok' -or $e.Kind -cnotin @('work', 'leave', 'trip', 'overtime')) { continue }
        $last = $e.EndDate
        if ($e.Kind -eq 'work') { $last = $e.StartDate }
        elseif ($e.Kind -eq 'overtime' -and $e.HasEnd -and $e.End -gt $e.Start -and $e.End.TimeOfDay -eq [timespan]::Zero) { $last = $last.AddDays(-1) }
        $a = if ($e.StartDate -lt $From.Date) { $From.Date } else { $e.StartDate }
        $b = if ($last -gt $To.Date) { $To.Date } else { $last }
        $label = switch ($e.Kind) { work { '근무' }; leave { Get-WtLeaveTypeName $e.LeaveType }; trip { '출장' }; overtime { '업무외' } }
        $style = switch ($e.Kind) { work { 'Att.Work' }; leave { 'Att.Leave' }; trip { 'Att.Trip' }; overtime { 'Att.Over' } }
        $partTime = $null
        if ($e.Kind -ceq 'leave' -and $e.LeaveType -cin $script:halfTypes) {
            $range = Get-WtLeaveRange $e
            $partTime = if ($range) { $range[0].ToString('HH:mm', $script:inv) } else { [string](Get-WtWorkHours -Date $e.StartDate)['work.start'] }
        }
        for ($day = $a; $day -le $b; $day = $day.AddDays(1)) {
            if ($partTime) {
                [pscustomobject]@{ Date = $day; Kind = $e.Kind; Text = $label; Style = $style; AllDay = $false; Time = $partTime; Id = $e.Id; Page = 'attendance' }
                continue
            }
            $time = if ($e.HasTime -and $day -eq $e.StartDate) { $e.Start.ToString('HH:mm', $script:inv) } else { $null }
            $text = if ($time) { "$label $time" } else { $label }
            if ($e.Kind -ceq 'work' -and $time -and $e.HasEnd) { $text += '–' + $e.End.ToString('HH:mm', $script:inv) }
            [pscustomobject]@{ Date = $day; Kind = $e.Kind; Text = $text; Style = $style
                AllDay = $null -eq $time; Time = $time; Id = $e.Id; Page = 'attendance' }
        }
    }
}

function ConvertTo-WtAttReportCell($Value) {
    $text = ([string]$Value) -replace '[\t\r\n]+', ' '
    if ($text -match '^\s*[=+@-]') { $text = "'$text" }
    $text
}

function Get-WtAttendanceReport([datetime]$Month, [object[]]$Entries, $DayOff, [string]$TripDays) {
    $first = [datetime]::new($Month.Year, $Month.Month, 1)
    $last = $first.AddMonths(1).AddDays(-1)
    if ($null -eq $DayOff) { $DayOff = Get-WtHolidayDates $first $last }
    $summary = Get-WtAttendanceSummary $Month $Entries $DayOff $TripDays
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add("종류`t시작일`t시작시각`t종료일`t종료시각`t분`t휴가일수`t산정`t장소`t방식`t관련번호`t메모`t상태")
    $rows = @($Entries | Where-Object {
        $_.State -eq 'ok' -and $(if ($_.Kind -in 'work', 'overtime') { $_.StartDate -ge $first -and $_.StartDate -le $last }
            else { $_.StartDate -le $last -and $_.EndDate -ge $first })
    } | Sort-Object Start, Id -Culture 'ko-KR')
    foreach ($e in $rows) {
        $kindName = switch ($e.Kind) { work { '출근' }; overtime { '업무외' }; trip { '출장' }; leave { Get-WtLeaveTypeName $e.LeaveType }; 'leave-grant' { '대휴 발생' }; default { '기타' } }
        $days = ''; $basis = ''; $status = ''
        if ($e.Kind -eq 'leave') {
            $days = (Get-WtLeaveDays $e $first $last $DayOff).ToString('0.##', $script:inv)
            $basis = if ($null -ne $e.LeaveDays) { '확정' } else { '잠정' }
        } elseif ($e.Kind -eq 'leave-grant') { $days = $e.LeaveDays.ToString('0.##', $script:inv); $basis = '발생' }
        if ($e.Kind -in 'work', 'overtime' -and -not $e.HasEnd) { $status = if ($e.Kind -eq 'work') { '퇴근 기록 없음' } else { '끝 시각 없음' } }
        $howName = switch ($e.How) { remote { '원격' }; onsite { '현장' }; default { '' } }
        $cells = @($kindName, (ConvertTo-WtDateText $e.StartDate), $(if ($e.HasTime) { $e.Start.ToString('HH:mm', $script:inv) } else { '' }),
            $(if ($e.HasEnd) { ConvertTo-WtDateText $e.EndDate } else { '' }), $(if ($e.HasEnd -and $e.HasTime) { $e.End.ToString('HH:mm', $script:inv) } else { '' }),
            $(if ($null -ne $e.Minutes) { $e.Minutes.ToString($script:inv) } else { '' }), $days, $basis, $e.Place, $howName, $e.Ref, $e.Note, $status)
        $lines.Add((@($cells | ForEach-Object { ConvertTo-WtAttReportCell $_ }) -join "`t"))
    }
    [pscustomobject]@{ Success = $true; Reason = ''; Text = ($lines -join "`r`n"); Rows = $rows.Count; Skipped = $summary.Skipped; Summary = $summary }
}

Export-ModuleMember -Function Open-WtAttendanceStore, Save-WtAttendanceItems, Get-WtAttendanceData, ConvertFrom-WtAttendanceItem,
    Get-WtLeaveDays, Get-WtAttendanceSummary, ConvertFrom-WtAttendanceRow, Update-WtAttendanceSchema, Import-WtAttendanceLegacy, Get-WtAttendanceLastImport,
    Save-WtAttendanceItem, Set-WtAttendanceDeleted, Start-WtAttendanceRecord, Stop-WtAttendanceRecord, Get-WtAttendanceCalendarItems, Get-WtAttendanceReport,
    Get-WtLeaveTypeName, Get-WtLeaveRange, Get-WtCompBalance, Test-WtAttRestDay,
    Get-WtAttendancePlaces, Get-WtAttendanceDefaultPlace, Add-WtAttendancePlace, Remove-WtAttendancePlace, Set-WtAttendanceDefaultPlace
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\attendance\AttendanceData.psm1 끝 ----

Export-ModuleMember -Function @()
