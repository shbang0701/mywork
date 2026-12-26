# @wt-addon {"id":"schedule","title":"일정","icon":59271,"group":"일과","order":20,"eager":true,"styles":["Calendar"]}
# 일정 화면. 데이터 편집·반복·루틴 증적은 ScheduleData, 모양은 공통 UI가 맡는다.
$ErrorActionPreference = 'Stop'
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:view = $null
$script:month = [datetime]::new([datetime]::Today.Year, [datetime]::Today.Month, 1)
$script:selected = [datetime]::Today
$script:form = $null
$script:homeTimer = $null
$script:homeTimeline = $null
$script:focusKey = $null   # 체크한 뒤 다시 그린 목록에서 포커스를 돌려줄 회차 키
$script:picker = $null
# 3단계 보기(설계 14장): due(할 일) · calendar · table · routines. 마지막 보기는 설정 schedule.view에 남긴다
$script:viewModes = @('due', 'calendar', 'table', 'routines')
$script:viewMode = 'calendar'
$script:calendarCache = $null
$script:viewSync = $false        # 보기 단추를 코드에서 맞추는 중(Checked 처리 건너뜀)
$script:search = $null           # 찾기 칸 @{ Root; Box }
$script:searchTimer = $null
$script:collapsed = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # 할 일에서 접은 묶음
$script:tableItems = @()
$script:tableUpdating = $false
Register-WtSettingDefault 'schedule.view' 'calendar'
# 알람 전역 값(설정 → 기능 → 일정, 설계 16장). 다시 알림 · 소리는 코어 알림 부품의 설정(notice.*)이다
Register-WtSettingDefault 'schedule.alarmDefault' 10   # 새 일정 기본 알람(분 전), -1 = 없음
Register-WtSettingDefault 'schedule.alarmAllDay' ''    # 하루 종일 일정의 알람 기준 시각 HH:mm, 비면 그날 업무 시작
Register-WtSettingDefault 'schedule.alarmLate' 30      # 늦게 켰을 때 시작 뒤 몇 분까지 울릴지, 0 = 울리지 않음
# 폼의 알람 선택지 = 설정 「새 일정 기본 알람」 선택지(디자인 8절 일정)
$script:alarmChoices = [ordered]@{ '없음' = -1; '정시' = 0; '5분 전' = 5; '10분 전' = 10; '15분 전' = 15; '30분 전' = 30; '1시간 전' = 60 }
$script:snoozeChoices = @(5, 10, 15, 30)
$script:lateChoices = [ordered]@{ '울리지 않음' = 0; '10분' = 10; '30분' = 30; '1시간' = 60 }
# 편집 폼의 시각 칸(일정 시작 · 끝, 루틴 시각 · 시간마다 시작 · 끝, 알람 기준 시각). 0900 · 9:00 · 9도 09:00으로 받는다
$script:timeKeys = @('start', 'end', 'time', 'alarmDayAt')
# 알람 확인 틱(설계 16장): 앞 틱 시각 · 알람 상태 핸들 · 이번 실행에서 알린 "키|울릴 시각"(상태 파일을 못 써도 두 번 띄우지 않게)
$script:alarmPrevious = $null
$script:alarmState = $null
$script:alarmSeen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)

function Format-WtAlarm($Minutes) {
    if ($null -eq $Minutes -or "$Minutes" -eq '') { return $null }
    $m = [int]$Minutes
    if ($m -eq 0) { '정시' } elseif ($m -eq 1440) { '하루 전' } elseif ($m % 60 -eq 0) { "$($m / 60)시간 전" } else { "${m}분 전" }
}
function Get-WtScheduleDefaultAlarmText {
    $m = [int](Get-WtSetting 'schedule.alarmDefault')
    if ($m -lt 0) { '없음' } else { Format-WtAlarm $m }
}

# 반복 규칙(ConvertFrom-WtScheduleItem의 Repeat) → 짧은 이름
function Get-WtRepeatLabel($Rule) {
    if (-not $Rule) { return $null }
    $n = [int]$Rule.Interval
    switch ($Rule.Freq) {
        'daily' { if ($n -eq 1) { '매일' } else { "${n}일마다" } }
        'weekly' {
            $weekdays = $Rule.Days.Count -eq 5 -and -not @($Rule.Days | Where-Object { [int]$_ -eq 0 -or [int]$_ -eq 6 }).Count
            if ($n -eq 1 -and $weekdays) { '평일' } elseif ($n -eq 1) { '매주' } elseif ($n -eq 2) { '격주' } else { "${n}주마다" }
        }
        'monthly' { if ($n -eq 1) { '매월' } else { "${n}개월마다" } }
        'yearly' { if ($n -eq 1) { '매년' } else { "${n}년마다" } }
    }
}
function Get-WtScheduleToolTip($Occ) {
    $when = if ($Occ.LastDay -gt $Occ.Start.Date) { Get-WtEventSpan $Occ } elseif ($Occ.AllDay) { '하루 종일' } else {
        $Occ.Start.ToString('HH:mm', $script:inv) + $(if ($Occ.End -gt $Occ.Start) { '–' + $Occ.End.ToString('HH:mm', $script:inv) })
    }
    @(@($Occ.Title, $when, (Get-WtRepeatLabel $Occ.Entry.Repeat)) + @($Occ.Alarms | ForEach-Object { Format-WtAlarm $_ }) | Where-Object { $_ }) -join [Environment]::NewLine
}
function Get-WtScheduleLine($Occ) {
    if ($Occ.AllDay) { $Occ.Title } else { $Occ.Start.ToString('HH:mm', $script:inv) + ' ' + $Occ.Title }
}

function New-WtScheduleView {
    $xaml = @"
<Grid {NS} Style="{DynamicResource Schedule.Page}">
  <Grid.Resources>
    <DataTemplate x:Key="DayCell">
      <Button Style="{DynamicResource Schedule.Day}">
        <StackPanel>
          <Grid Style="{DynamicResource Schedule.DayHead}">
            <Border x:Name="Circle" Style="{DynamicResource Schedule.DateCircle}"><TextBlock Style="{DynamicResource Schedule.Date}"/></Border>
            <TextBlock x:Name="Holiday" Style="{DynamicResource Schedule.Holiday}"/>
          </Grid>
          <Border x:Name="Chip1" Style="{DynamicResource Schedule.Chip}"><TextBlock Style="{DynamicResource Schedule.ChipText}"/></Border>
          <Border x:Name="Chip2" Style="{DynamicResource Schedule.Chip}"><TextBlock Style="{DynamicResource Schedule.ChipText}"/></Border>
          <TextBlock x:Name="More" Style="{DynamicResource Schedule.More}"/>
        </StackPanel>
      </Button>
    </DataTemplate>
  </Grid.Resources>
  <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
  <Border Style="{DynamicResource Panel.Surface}">
    <DockPanel>
      <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Schedule.Header}">
        <StackPanel x:Name="Nav" Orientation="Horizontal" DockPanel.Dock="Right" VerticalAlignment="Center"/>
        <StackPanel x:Name="HeadLeft" Orientation="Horizontal" VerticalAlignment="Center">
          <Button x:Name="MonthButton" Style="{DynamicResource Schedule.MonthButton}" ToolTip="해 · 달 고르기">
            <StackPanel Orientation="Horizontal"><TextBlock x:Name="Month" Style="{DynamicResource Schedule.Month}"/><TextBlock Text="&#xE70D;" Style="{DynamicResource Schedule.MonthChevron}"/></StackPanel>
          </Button>
          <StackPanel x:Name="TableNav" Style="{DynamicResource Schedule.TableNav}" Visibility="Collapsed"/>
          <TextBlock x:Name="ViewTitle" Style="{DynamicResource Schedule.ViewTitle}" Visibility="Collapsed"/>
        </StackPanel>
        <Popup x:Name="MonthPopup" StaysOpen="False" Placement="Bottom" AllowsTransparency="True" VerticalOffset="4" PlacementTarget="{Binding ElementName=MonthButton}"/>
      </DockPanel>
      <DockPanel Style="{DynamicResource Schedule.Body}">
        <Grid>
          <DockPanel x:Name="CalendarHost">
            <UniformGrid x:Name="Week" Columns="7" DockPanel.Dock="Top"/>
            <Border BorderThickness="0,1,0,0" BorderBrush="{DynamicResource B.Border.Muted}">
              <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
                <Grid><UniformGrid x:Name="Days" Columns="7"/><Grid x:Name="Bars"/></Grid>
              </ScrollViewer>
            </Border>
          </DockPanel>
          <DockPanel x:Name="TableHost" Visibility="Collapsed">
            <Border x:Name="TableHead" DockPanel.Dock="Top" Style="{DynamicResource Schedule.TableHead}"/>
            <TextBlock x:Name="TableNote" DockPanel.Dock="Bottom" Style="{DynamicResource Table.Empty}" Visibility="Collapsed"/>
            <Grid><ListBox x:Name="TableList" Style="{DynamicResource Schedule.TableList}"/><TextBlock x:Name="TableEmpty" Style="{DynamicResource Table.Empty}" VerticalAlignment="Top" Visibility="Collapsed"/></Grid>
          </DockPanel>
          <DockPanel x:Name="RoutineHost" Visibility="Collapsed">
            <Border x:Name="RoutineHead" DockPanel.Dock="Top" Style="{DynamicResource Schedule.TableHead}"/>
            <TextBlock x:Name="RoutineNote" DockPanel.Dock="Bottom" Style="{DynamicResource Table.Empty}" Visibility="Collapsed"/>
            <Grid><ListBox x:Name="RoutineList" Style="{DynamicResource Schedule.RoutineList}"/><TextBlock x:Name="RoutineEmpty" Style="{DynamicResource Table.Empty}" VerticalAlignment="Top" Visibility="Collapsed"/></Grid>
          </DockPanel>
        </Grid>
      </DockPanel>
    </DockPanel>
  </Border>
  <Grid x:Name="Side" Grid.Column="1" Style="{DynamicResource Schedule.Side}"/>
</Grid>
"@
    $root = ConvertFrom-WtXaml $xaml
    $script:view = Get-WtNamedElements $root $xaml
    $script:view.Root = $root; $script:cells = @(); $script:form = $null
    # 머리줄: 「2026년 11월 ⌄」을 누르면 해 · 달 고르기(그 안에 「오늘」). 달력 칸에서는 PageUp · PageDown으로 달을 옮긴다.
    # ‹ 오늘 ›는 표 보기에만 둔다(2026-11-05 사용자). 오른쪽 Nav 자리는 찾기 · 깔때기 · 보기 전환(3단계, Initialize-WtScheduleHeader)
    $script:picker = New-WtMonthPicker $script:view.MonthPopup { param([datetime]$Month) $script:month = $Month; Update-WtScheduleView } -OnToday { Set-WtScheduleDate ([datetime]::Today) }
    $script:view.MonthButton.Add_Click({ Open-WtMonthPicker $script:picker $script:month })
    $script:view.Days.Add_PreviewKeyDown({
        param($s, $e)
        $step = Get-WtPageStep $e.Key
        if (-not $step) { return }
        $e.Handled = $true
        $script:month = $script:month.AddMonths($step); Update-WtScheduleView
        $first = @($script:cells | Where-Object { $_.Button.DataContext -eq $script:month })[0]
        if ($first) { [void]$first.Button.Focus() }
    })
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') {
        $text = New-WtText $name 'Schedule.Weekday'
        if ($name -eq '일') { Set-WtResource $text Foreground 'B.Cal.Holiday' }
        if ($name -eq '토') { Set-WtResource $text Foreground 'B.Cal.Saturday' }
        [void]$script:view.Week.Children.Add($text)
    }
    $dayCell = $root.Resources['DayCell']
    $menu = New-WtContextMenu
    for ($i = 0; $i -lt 42; $i++) {
        $button = $dayCell.LoadContent()
        $circle = $button.FindName('Circle')
        $cell = @{ Button = $button; Circle = $circle; Number = $circle.Child; Holiday = $button.FindName('Holiday')
            Chips = @($button.FindName('Chip1'), $button.FindName('Chip2')); More = $button.FindName('More') }
        $button.Add_Click({ param($s, $e) Set-WtScheduleDate $s.DataContext })
        $button.ContextMenu = $menu
        $cell.Button.Add_ContextMenuOpening({ param($s, $e) Update-WtScheduleDayMenu $s })
        [void]$script:view.Days.Children.Add($cell.Button); $script:cells += $cell
    }
    $script:detail = [Windows.Controls.ContentControl]::new()
    $side = New-WtSidePanel -Side Right -Key 'schedule.sidebarCollapsed' -Title '일정' -Width 288 -Content $script:detail
    $script:side = @{ Root = $side }
    foreach ($name in 'Expanded', 'Rail', 'Header', 'Title', 'Open', 'Collapse') { $script:side[$name] = $side.FindName($name) }
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새로 만들기'; Set-WtStyle $add 'Schedule.Add'
    [Windows.Automation.AutomationProperties]::SetName($add, '새로 만들기')
    [Windows.Controls.DockPanel]::SetDock($add, 'Right'); $script:side.Header.Children.Insert(1, $add); $script:side.Add = $add
    $add.ContextMenu = New-WtScheduleAddMenu
    # +는 사이드바 제목 줄 오른쪽 끝(창 오른쪽 끝)이라 메뉴를 오른쪽에 맞춰 창 안쪽으로 연다
    $add.Add_Click({ param($s, $e) Open-WtButtonMenu $s -Right })
    # 창이 좁아(1200 미만) 레일로 접혀도 새로 만들기에 닿게 레일 제목 줄 아래에도 +를 둔다. 같은 메뉴, 고르면 폼이 사이드바를 펼친다
    # (11-24 실사용: 최소 창 1024 × 640에서 [+]가 접힌 칸 안에 숨어 새 일정을 만들 길이 안 보였다)
    $railAdd = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새로 만들기'
    [Windows.Automation.AutomationProperties]::SetName($railAdd, '새로 만들기'); [Windows.Automation.AutomationProperties]::SetAutomationId($railAdd, 'Schedule-RailAdd')
    $railAdd.ContextMenu = New-WtScheduleAddMenu
    $railAdd.Add_Click({ param($s, $e) Open-WtButtonMenu $s -Right })
    [void]$side.FindName('RailItems').Children.Add($railAdd); $script:side.RailAdd = $railAdd
    [void]$script:view.Side.Children.Add($side)
    $mode = [string](Get-WtSetting 'schedule.view')
    $script:viewMode = if ($mode -cin $script:viewModes) { $mode } else { 'calendar' }
    Initialize-WtScheduleHeader
    $root
}

# 사이드바 + 메뉴(새 일정 · 새 루틴). 펼친 사이드바와 접힌 레일의 + 가 각자 하나씩 쓴다(메뉴 하나를 두 단추가 같이 쓰지 않는다)
function New-WtScheduleAddMenu {
    $menu = New-WtHomePinContextMenu
    foreach ($spec in @('새 일정', 'event'), @('새 루틴', 'routine')) { [void]$menu.Items.Add((New-WtMenuItem $spec[0] { param($kind) Show-WtScheduleForm -Kind $kind } $spec[1])) }
    $menu
}

# ---- 3단계 머리줄 · 표 · 할 일 · 루틴 보기 (설계 14장, 디자인 README 「일정」)
# 오른쪽: 찾기 칸 · 깔때기 · 보기 전환 [할 일 n | 달력 | 표 | 루틴]. 왼쪽 표 보기의 ‹ 오늘 ›
function Initialize-WtScheduleHeader {
    $v = $script:view
    $script:search = New-WtSearchBox '찾기' -Compact; Set-WtStyle $script:search.Root 'Schedule.Search'
    [Windows.Automation.AutomationProperties]::SetName($script:search.Box, '일정 찾기')
    [Windows.Automation.AutomationProperties]::SetAutomationId($script:search.Box, 'Schedule-Search')
    $script:searchTimer = [Windows.Threading.DispatcherTimer]::new(); $script:searchTimer.Interval = [timespan]::FromMilliseconds(120)
    $script:searchTimer.Add_Tick({ param($s, $e) $s.Stop(); Invoke-WtScheduleSearch })
    $script:search.Box.Add_TextChanged({ param($s, $e) if ($script:searchTimer) { $script:searchTimer.Stop(); $script:searchTimer.Start() } })
    $script:search.Box.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -eq [Windows.Input.Key]::Escape -and $s.Text) { $e.Handled = $true; $s.Text = '' }
            elseif ($e.Key -eq [Windows.Input.Key]::Enter) { $e.Handled = $true; $script:searchTimer.Stop(); Invoke-WtScheduleSearch }
        })
    [void]$v.Nav.Children.Add($script:search.Root)
    $filter = New-WtButton '' -Kind Icon -Icon 0xE71C -ToolTip '조건 더하기'; Set-WtStyle $filter 'Schedule.Filter'
    [Windows.Automation.AutomationProperties]::SetName($filter, '조건 더하기'); [Windows.Automation.AutomationProperties]::SetAutomationId($filter, 'Schedule-Filter')
    $filter.ContextMenu = New-WtHomePinContextMenu
    $filter.Add_Click({ param($s, $e) Update-WtScheduleFilterMenu $s.ContextMenu; $s.ContextMenu.PlacementTarget = $s; $s.ContextMenu.Placement = 'Bottom'; $s.ContextMenu.IsOpen = $true })
    [void]$v.Nav.Children.Add($filter); $v.Filter = $filter
    $v.ViewTabs = @{}
    foreach ($spec in @(@('due', 0, '할 일'), @('calendar', 0xE787, '달력 보기'), @('table', 0xE8FD, '표 보기'), @('routines', 0xE8EE, '루틴 보기'))) {
        $tab = [Windows.Controls.RadioButton]::new(); $tab.GroupName = 'ScheduleView'; $tab.Tag = $spec[0]
        if ($spec[1]) {
            Set-WtStyle $tab 'Schedule.ViewTab'; $tab.Content = New-WtText ([string][char]$spec[1]) 'Schedule.ViewTabIcon'; $tab.ToolTip = $spec[2]
        } else {
            Set-WtStyle $tab 'Schedule.ViewTabText'
            $label = [Windows.Controls.TextBlock]::new(); $label.VerticalAlignment = 'Center'; $label.Inlines.Add([Windows.Documents.Run]::new($spec[2]))
            $count = [Windows.Documents.Run]::new(''); $count.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Caption')
            $count.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $label.Inlines.Add($count)
            $tab.Content = $label; $v.DueCount = $count
        }
        [Windows.Automation.AutomationProperties]::SetName($tab, $spec[2]); [Windows.Automation.AutomationProperties]::SetAutomationId($tab, "Schedule-View-$($spec[0])")
        $tab.Add_Checked({ param($s, $e) if (-not $script:viewSync) { Set-WtScheduleViewMode ([string]$s.Tag) } })
        [void]$v.Nav.Children.Add($tab); $v.ViewTabs[$spec[0]] = $tab
    }
    foreach ($spec in @(@(-1, 0xE76B, '이전 달 (PageUp)'), @(0, 0, '오늘'), @(1, 0xE76C, '다음 달 (PageDown)'))) {
        $button = if ($spec[1]) { New-WtButton '' -Kind Icon -Icon $spec[1] -ToolTip $spec[2] } else { New-WtButton '오늘' -ToolTip '이번 달 · 오늘로 가기' }
        Set-WtStyle $button $(if ($spec[1]) { 'Schedule.MonthMove' } else { 'Schedule.TodayButton' })
        [Windows.Automation.AutomationProperties]::SetName($button, $spec[2]); $button.Tag = $spec[0]
        $button.Add_Click({ param($s, $e) Move-WtScheduleTableMonth ([int]$s.Tag) })
        [void]$v.TableNav.Children.Add($button)
    }
}

# 표 · 루틴 보기의 머리 줄과 목록 동작(누르기 · 체크 · Enter · Space · PageUp/PageDown · 우클릭)
function Initialize-WtScheduleLists {
    $v = $script:view
    $head = [Windows.Controls.Grid]::new()
    foreach ($width in 40, 120, 88, 0, 140, 96) {   # 시각 88은 「하루 종일」, 기한 96은 「7일 지남」 배지가 글자 크게에서도 잘리지 않는 폭
        $column = [Windows.Controls.ColumnDefinition]::new(); $column.Width = if ($width) { [Windows.GridLength]::new($width) } else { [Windows.GridLength]::new(1, 'Star') }
        $head.ColumnDefinitions.Add($column)
    }
    $head.ColumnDefinitions[1].SetResourceReference([Windows.Controls.ColumnDefinition]::WidthProperty, 'Schedule.Width.Date')   # 줄 모양과 같은 값을 쓴다
    Set-WtScheduleDateWidth
    $i = 0
    foreach ($name in '', '날짜', '시각', '제목', '태그', '기한') {
        if ($name) { $text = New-WtText $name 'Table.HeadText'; [Windows.Controls.Grid]::SetColumn($text, $i); [void]$head.Children.Add($text) }
        $i++
    }
    $v.TableHead.Child = $head
    $routineHead = [Windows.Controls.Grid]::new()
    foreach ($width in 0, 220, 72, 88, 60) {   # 줄 모양(core\Ui.psm1 Schedule.RoutineItem)과 같은 폭
        $column = [Windows.Controls.ColumnDefinition]::new(); $column.Width = if ($width) { [Windows.GridLength]::new($width) } else { [Windows.GridLength]::new(1, 'Star') }
        $routineHead.ColumnDefinitions.Add($column)
    }
    $i = 0
    foreach ($name in '이름', '규칙', '시각', '오늘', '메모') {
        $text = New-WtText $name 'Table.HeadText'; [Windows.Controls.Grid]::SetColumn($text, $i)
        if ($i -eq 0) { $text.Margin = [Windows.Thickness]::new(30, 0, 12, 0) }   # 이름 앞 루틴 아이콘(12 + 6)만큼 들여 이름 글자와 맞춘다
        [void]$routineHead.Children.Add($text); $i++
    }
    $v.RoutineHead.Child = $routineHead
    Register-WtTableHead $v.TableHead $v.TableList
    Register-WtTableHead $v.RoutineHead $v.RoutineList
    [Windows.Automation.AutomationProperties]::SetName($v.TableList, '일정 표'); [Windows.Automation.AutomationProperties]::SetName($v.RoutineList, '루틴 목록')
    $list = $v.TableList
    # 체크 상자: 누른 줄의 회차 · 차례만 바꾸고 다시 그린다. 마우스 · Space · 화면 읽기(UIA Toggle) 모두 Checked/Unchecked로 온다.
    # 줄을 다시 쓰거나 가상화로 상자를 재활용할 때도 묶은 값(Done)이 들어오며 같은 일이 생기므로, 상자 값이 줄의 Done과 다를 때만 저장한다
    $onToggle = [Windows.RoutedEventHandler]{
        param($s, $e)
        $box = $e.OriginalSource
        if ($box -isnot [Windows.Controls.CheckBox] -or -not (Test-WtScheduleTableItem $box.DataContext) -or $box.DataContext.IsHead -or $script:tableUpdating) { return }
        if ([bool]$box.IsChecked -eq [bool]$box.DataContext.Done) { return }
        $e.Handled = $true; Set-WtScheduleTableCheck $box.DataContext ([bool]$box.IsChecked)
    }
    $list.AddHandler([Windows.Controls.Primitives.ToggleButton]::CheckedEvent, $onToggle)
    $list.AddHandler([Windows.Controls.Primitives.ToggleButton]::UncheckedEvent, $onToggle)
    # 줄 안의 관련 메모 단추(core\Ui.psm1 Schedule.TableLink, Tag = links): 그 메모를 모달로 연다. 줄의 편집 폼은 열지 않는다
    $onLinks = [Windows.RoutedEventHandler]{
        param($s, $e)
        $button = $e.OriginalSource
        if ($button -isnot [Windows.Controls.Button] -or [string]$button.Tag -cne 'links' -or -not $button.DataContext -or $script:tableUpdating) { return }
        $e.Handled = $true
        $links = @($button.DataContext.Links)
        if ($links.Count) { Open-WtScheduleLinks $links }
    }
    $list.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $onLinks)
    $v.RoutineList.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $onLinks)
    # 줄을 누르면 편집 폼(묶음 머리는 접기 · 펴기). 체크 상자 · 관련 메모 단추를 누른 것은 빼고, 이미 처리된 누름까지 받는다
    $list.AddHandler([Windows.UIElement]::MouseLeftButtonUpEvent, [Windows.Input.MouseButtonEventHandler]{
            param($s, $e)
            $node = $e.OriginalSource
            while ($node -and $node -isnot [Windows.Controls.ListBoxItem]) {
                if ($node -is [Windows.Controls.CheckBox] -or $node -is [Windows.Controls.Button]) { return }
                $node = if ($node -is [Windows.Media.Visual] -or $node -is [Windows.Media.Media3D.Visual3D]) { [Windows.Media.VisualTreeHelper]::GetParent($node) } else { [Windows.LogicalTreeHelper]::GetParent($node) }
            }
            if ($node -and (Test-WtScheduleTableItem $node.DataContext)) { Open-WtScheduleTableItem $node.DataContext }
        }, $true)
    $list.Add_PreviewKeyDown({
            param($s, $e)
            $item = $s.SelectedItem
            $step = Get-WtPageStep $e.Key
            if ($step -and $script:viewMode -ceq 'table' -and -not (Get-WtScheduleQueryText)) { $e.Handled = $true; Move-WtScheduleTableMonth $step; return }
            if (-not $item) { return }
            if ($e.Key -eq [Windows.Input.Key]::Enter) { $e.Handled = $true; Open-WtScheduleTableItem $item }
            elseif ($e.Key -eq [Windows.Input.Key]::Space) {
                $e.Handled = $true
                if ($item.IsHead) { Open-WtScheduleTableItem $item } elseif ($item.CanCheck) { Set-WtScheduleTableCheck $item (-not $item.Done) }
            }
        })
    $routines = $v.RoutineList
    $routines.AddHandler([Windows.UIElement]::MouseLeftButtonUpEvent, [Windows.Input.MouseButtonEventHandler]{
            param($s, $e)
            $node = $e.OriginalSource
            while ($node -and $node -isnot [Windows.Controls.ListBoxItem]) {
                if ($node -is [Windows.Controls.Button]) { return }   # 관련 메모 단추: 모달만 연다
                $node = if ($node -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($node) } else { [Windows.LogicalTreeHelper]::GetParent($node) }
            }
            if ($node -and $node.DataContext) { Show-WtScheduleForm -Kind routine -Id ([string]$node.DataContext.Id) }
        }, $true)
    # 우클릭한 줄을 먼저 고른다(목록은 우클릭으로 고르지 않는다)
    $routines.Add_PreviewMouseRightButtonDown({
            param($s, $e)
            $node = $e.OriginalSource
            while ($node -and $node -isnot [Windows.Controls.ListBoxItem]) { $node = if ($node -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($node) } else { [Windows.LogicalTreeHelper]::GetParent($node) } }
            if ($node) { $node.IsSelected = $true; [void]$node.Focus() }
        })
    $menu = New-WtHomePinContextMenu
    foreach ($name in '편집', '삭제') { [void]$menu.Items.Add((New-WtMenuItem $name { param($action) Invoke-WtScheduleRoutineAction ([string]$action) } $name)) }
    $routines.ContextMenu = $menu
    $routines.Add_ContextMenuOpening({ param($s, $e) if (-not $s.SelectedItem) { $e.Handled = $true } })
    $routines.Add_PreviewKeyDown({
            param($s, $e)
            if (-not $s.SelectedItem) { return }
            if ($e.Key -eq [Windows.Input.Key]::Enter) { $e.Handled = $true; Invoke-WtScheduleRoutineAction '편집' }
            elseif ($e.Key -eq [Windows.Input.Key]::Delete) { $e.Handled = $true; Invoke-WtScheduleRoutineAction '삭제' }
        })
}

function Get-WtScheduleQueryText { if ($script:search) { ([string]$script:search.Box.Text).Trim() } else { '' } }

# 보기를 바꾸고 기억한다
function Set-WtScheduleViewMode([string]$Mode) {
    if ($Mode -cnotin $script:viewModes) { return }
    $script:viewMode = $Mode
    try { Set-WtSetting -UiState 'schedule.view' $Mode -Deferred } catch { }
    Update-WtScheduleView
}

# 찾기 칸 글이 멈추면(120ms) 찾는다. 달력 · 루틴 보기에서 쓰면 표 보기로 바꾼다(결과는 줄 목록이다)
function Invoke-WtScheduleSearch {
    if (-not $script:view) { return }
    if ((Get-WtScheduleQueryText) -and $script:viewMode -cin 'calendar', 'routines') { Set-WtScheduleViewMode 'table'; return }
    Update-WtScheduleView
}

# 표 보기 ‹ 오늘 ›: 앞 · 뒤 달, 0이면 이번 달 · 오늘(폼을 닫으므로 고친 내용이 있으면 먼저 묻는다)
function Move-WtScheduleTableMonth([int]$Step) {
    if ($Step -eq 0) {
        if (-not (Confirm-WtScheduleFormLeave)) { return }
        $script:selected = [datetime]::Today; $script:month = [datetime]::new([datetime]::Today.Year, [datetime]::Today.Month, 1); $script:form = $null
    }
    else { $script:month = $script:month.AddMonths($Step) }
    Update-WtScheduleView
}

# 머리줄: 보기마다 제목 · 단추를 맞춘다. 할 일 수는 보기 단추 숫자로 늘 보인다
function Update-WtScheduleHeader([string]$Title, [string]$Count) {
    $v = $script:view; $mode = $script:viewMode
    $script:viewSync = $true
    try { foreach ($key in @($v.ViewTabs.Keys)) { $v.ViewTabs[$key].IsChecked = $key -ceq $mode } } finally { $script:viewSync = $false }
    $monthShown = $mode -ceq 'calendar' -or ($mode -ceq 'table' -and -not $Title)
    $v.MonthButton.Visibility = if ($monthShown) { 'Visible' } else { 'Collapsed' }
    $v.TableNav.Visibility = if ($mode -ceq 'table' -and -not $Title) { 'Visible' } else { 'Collapsed' }
    $v.ViewTitle.Visibility = if ($monthShown) { 'Collapsed' } else { 'Visible' }
    if (-not $monthShown) {
        $v.ViewTitle.Inlines.Clear(); $v.ViewTitle.Inlines.Add([Windows.Documents.Run]::new($Title))
        if ($Count) { $run = [Windows.Documents.Run]::new("  $Count"); $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $v.ViewTitle.Inlines.Add($run) }
        [Windows.Automation.AutomationProperties]::SetName($v.ViewTitle, "$Title $Count".Trim())
    }
    Update-WtScheduleDueTab
}

# 보기 단추 「할 일 n」의 숫자(메뉴 개수와 같은 셈)
function Update-WtScheduleDueTab {
    $v = $script:view; if (-not $v -or -not $v.DueCount) { return }
    $dueCount = try { Get-WtScheduleDueCount } catch { $null }
    $v.DueCount.Text = if ($null -ne $dueCount) { "  $dueCount" } else { '' }
    $v.ViewTabs['due'].ToolTip = if ($null -ne $dueCount) { "할 일 $dueCount개 (기한 지남 · 오늘 · 마감 임박)" } else { '할 일' }
}

# 메뉴 개수와 창 아래 상태 줄(다음 일정 · 남은 일)을 지금 자료로 다시 쓴다. 일정 · 루틴 · 휴무일을 저장하거나 지운 바로 뒤에 부른다.
# 보기의 「할 일」 숫자는 화면을 다시 그릴 때 바뀌므로, 이것을 빼면 상태 줄만 1분 타이머까지 앞 숫자로 남는다(11-22 실사용 보고 10)
function Update-WtScheduleBadges { if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges } }

# 사이드바 · 홈에서 루틴을 체크한 뒤: 보고 있는 표 · 할 일 · 루틴 보기와 숫자를 맞춘다(사이드바 목록은 체크한 곳이 이미 다시 그림)
function Update-WtScheduleAfterRoutineCheck {
    if ($script:view) {
        if ($script:viewMode -ceq 'routines') { Update-WtScheduleRoutineView }
        elseif ($script:viewMode -cin 'due', 'table') { Update-WtScheduleTable }
        else { Update-WtScheduleDueTab }
    }
    if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges }
}

# 표의 날짜 열 폭. 보통 120, 해까지 쓴 기간(2025-12-30 ~ 2026-01-02)이 한 줄이라도 있으면 176(글자 크게에서도 다 보이는 폭)
function Set-WtScheduleDateWidth([object[]]$Items) {
    $long = @($Items | Where-Object { $_ -and $_.DateText.Length -gt 13 }).Count   # 13 = 「12-02 ~ 12-05」
    $script:view.TableHost.Resources['Schedule.Width.Date'] = [Windows.GridLength]::new($(if ($long) { 176 } else { 120 }))
}

# 남은 일 수: 안 끝낸 일정 줄 + 오늘 차례가 남은 루틴(시간마다는 루틴 하나). 할 일 제목 · 묶음 머리 배지 · 메뉴 · 상태 줄이 같은 셈이다
function Get-WtScheduleLeftCount([object[]]$Rows) {
    $Rows = @($Rows | Where-Object { $_ })   # $null을 넘기면 빈 줄 하나가 된다
    @($Rows | Where-Object { $_.Kind -ceq 'event' -and -not $_.Done }).Count + @($Rows | Where-Object { $_.Kind -ceq 'routine' -and -not $_.RoutineDone } | ForEach-Object RoutineId | Select-Object -Unique).Count
}

# 줄 → 표에 그릴 값. 할 일은 묶음 머리를 끼우고, 접은 묶음의 줄은 뺀다. 같은 날 둘째 줄부터 날짜를 비운다(여러 날은 늘 기간)
# 묶음 머리 배지는 그 묶음에서 남은 일 수다(끝낸 줄은 보이지만 세지 않는다. 배지 합 = 할 일 수)
# -YearShown: 머리줄에 연월이 보이는 표(보는 달). 다른 해여도 날짜에 해를 쓰지 않는다
function ConvertTo-WtScheduleTableItems([object[]]$Rows, [switch]$Due, [switch]$YearShown) {
    $today = [datetime]::Today; $prev = $null; $group = $null
    $year = if ($YearShown) { 'none' } else { 'auto' }
    $names = @{ overdue = '기한 지남'; today = '오늘'; soon = '마감 임박' }
    foreach ($row in @($Rows)) {
        if (-not $row) { continue }   # 줄이 없으면 @($Rows)가 $null 하나로 한 번 돈다
        if ($Due -and $row.Group -cne $group) {
            $group = $row.Group; $prev = $null
            $closed = $script:collapsed.Contains($group)
            [pscustomobject]@{ IsHead = $true; Group = $group; HeadName = $names[$group]; HeadCount = [string](Get-WtScheduleLeftCount @($Rows | Where-Object Group -CEQ $group))
                HeadGlyph = [string][char]$(if ($closed) { 0xE76C } else { 0xE70D }); Key = "head:$group"; Done = $false; CanCheck = $false; Row = $null
                DateText = ''; TimeText = ''; Title = $names[$group]; Tags = @(); DueText = ''; DueWarn = 'Collapsed'; DueStrong = $false; DueKind = ''
                RoutineShown = 'Collapsed'; MemoShown = 'Collapsed'; MemoCount = ''; MemoName = ''; MemoTip = ''; Links = @(); Progress = ''; ProgressShown = 'Collapsed'; CheckTip = ''; CheckName = ''
                ChecklistShown = 'Collapsed'; ChecklistText = ''; ChecklistDone = $false; ChecklistTip = '' }
        }
        if ($Due -and $script:collapsed.Contains($row.Group)) { continue }
        $dateText = if ($row.Multi) { Format-WtDate $row.Start -Kind table -End $row.LastDay -Year $year } elseif ($Due -and $row.Group -ceq 'today') { '' } elseif ($prev -and $prev.Date -eq $row.Date -and -not $prev.Multi) { '' } else { Format-WtDate $row.Date -Kind table -Year $year }
        $timeText = if ($row.Kind -ceq 'routine') { if ($null -ne $row.Time) { $row.Start.ToString('HH:mm', $script:inv) } else { '' } } elseif ($row.AllDay) { '하루 종일' } else { $row.Start.ToString('HH:mm', $script:inv) }
        # $due로 쓰면 파라미터 -Due와 같은 변수다(PowerShell 변수는 대소문자를 가리지 않음)
        $dueInfo = Get-WtScheduleDue $row $today
        $linked = if (@($row.Links).Count) { @(Get-WtScheduleLinkRows @($row.Links) | Where-Object State -EQ 'ok') } else { @() }
        $memo = $linked.Count; $memoText = if ($memo) { Get-WtScheduleLinkText $linked } else { @{ Name = ''; Tip = '' } }
        $checkTargetId = if ($row.Kind -ceq 'event') { [string]$row.Occurrence.Entry.Id } else { [string]$row.RoutineId }
        $checkDateText = if ($row.Kind -ceq 'event') { ConvertTo-WtDateText $row.Occurrence.Original } else { ConvertTo-WtDateText $row.Date }
        $checkSummary = Get-WtScheduleChecklistSummary $row.Kind $checkTargetId $checkDateText $linked
        $label = "$(if ($timeText -and $timeText -cne '하루 종일') { $timeText + ' ' })$($row.Title)"
        [pscustomobject]@{ IsHead = $false; Group = $row.Group; Key = $row.Key; Row = $row; Done = [bool]$row.Done; CanCheck = $true
            DateText = $dateText; TimeText = $timeText; Title = $row.Title; Tags = @($row.Tags | ForEach-Object { "#$_" }); DueText = $dueInfo.Text
            DueWarn = $(if ($dueInfo.Overdue) { 'Visible' } else { 'Collapsed' }); DueStrong = $dueInfo.Overdue -or $dueInfo.Text -ceq '오늘'
            DueKind = $(if ($dueInfo.Overdue) { 'over' } elseif ($dueInfo.Soon) { 'soon' } else { '' })
            RoutineShown = $(if ($row.Kind -ceq 'routine') { 'Visible' } else { 'Collapsed' }); MemoShown = $(if ($memo) { 'Visible' } else { 'Collapsed' }); MemoCount = [string]$memo
            MemoName = $memoText.Name; MemoTip = $memoText.Tip; Links = @($row.Links)
            ChecklistShown = $(if ($checkSummary.Total -gt 0) { 'Visible' } else { 'Collapsed' }); ChecklistText = $checkSummary.Text; ChecklistDone = $checkSummary.AllDone; ChecklistTip = $checkSummary.Tip
            Progress = [string]$row.Progress; ProgressShown = $(if ($row.Progress) { 'Visible' } else { 'Collapsed' })
            CheckTip = $(if ($row.Done) { '끝냄 풀기' } else { '끝냄으로 표시' }); CheckName = "$label 끝냄"; HeadName = ''; HeadCount = ''; HeadGlyph = '' }
        $prev = $row
    }
}

# 표 · 할 일 보기를 다시 그린다. 틀린 찾기 식은 앞 결과를 두고 찾기 칸에 이유를 보인다(메모 찾기와 같음)
function Update-WtScheduleTable {
    $v = $script:view; $query = Get-WtScheduleQueryText; $mode = $script:viewMode
    $result = $null; $problem = ''; $title = ''; $count = ''
    try {
        if ($mode -ceq 'due') {
            # 찾기 조건은 화면의 결과에만 적용한다. 같은 동작의 집계가 보는 원래 행은 남긴다.
            $result = (Get-WtScheduleDueRows).PSObject.Copy()
            if ($query) {
                $parsed = ConvertFrom-WtScheduleQuery $query
                if ($parsed.Success) { $result.Rows = @($result.Rows | Where-Object { Test-WtScheduleRowMatch $parsed.Root $_ }) } else { $result = [pscustomobject]@{ Success = $false; Error = $parsed.Error } }
            }
            $title = '할 일'
        } elseif ($query) {
            $result = Find-WtScheduleRows $query; $title = '찾기 결과'
        } else { $result = Get-WtScheduleMonthRows $script:month }
    } catch { $problem = $_.Exception.Message }
    $box = $script:search.Box
    if ($result -and -not $result.Success) {
        Set-WtResource $box BorderBrush 'B.Status.Error.Icon'; $box.ToolTip = "찾기 식을 확인하세요. $($result.Error.Reason)"
        Update-WtScheduleHeader $title $(if ($title) { [string]@($script:tableItems | Where-Object { -not $_.IsHead }).Count } else { '' })
        return
    }
    $box.ClearValue([Windows.Controls.Control]::BorderBrushProperty); $box.ToolTip = $null
    $rows = if ($result) { @($result.Rows | Where-Object { $_ }) } else { @() }
    # 할 일 제목의 숫자는 할 일 수와 같은 셈(안 끝낸 일정 + 오늘 차례가 남은 루틴, 시간마다는 루틴 하나)
    if ($title -ceq '찾기 결과') { $count = [string]$result.Count }
    elseif ($title) { $count = [string](Get-WtScheduleLeftCount $rows) }
    Update-WtScheduleHeader $title $count
    $items = @(ConvertTo-WtScheduleTableItems $rows -Due:($mode -ceq 'due') -YearShown:(-not $title))
    $script:tableItems = $items
    Set-WtScheduleDateWidth $items
    $script:tableUpdating = $true
    try {
        $v.TableList.ItemsSource = $items
        $focus = if ($script:focusKey) { @($items | Where-Object { $_.Key -ceq $script:focusKey } | Select-Object -First 1) } else { @() }
        $target = if ($focus.Count) { $focus[0] } elseif ($mode -ceq 'due') { $null } else { @($items | Where-Object { -not $_.IsHead -and $_.Row.Date -ge [datetime]::Today } | Select-Object -First 1)[0] }
        if ($target) {
            $v.TableList.ScrollIntoView($target)
            if ($focus.Count) {
                $v.TableList.SelectedItem = $target; $v.TableList.UpdateLayout()
                $container = $v.TableList.ItemContainerGenerator.ContainerFromItem($target); if ($container) { [void]$container.Focus() }
            }
        }
    } finally { $script:tableUpdating = $false; $script:focusKey = $null }
    $v.TableEmpty.Text = if ($problem) { $problem } elseif ($mode -ceq 'due') { '할 일이 없습니다.' } elseif ($query) { '찾은 일정이 없습니다.' } else { '일정이 없습니다.' }
    $v.TableEmpty.Visibility = if ($problem -or -not $items.Count) { 'Visible' } else { 'Collapsed' }
    $notes = @(); if ($result -and $result.Truncated) { $notes += "결과가 많아 $($rows.Count)줄까지 보입니다. 조건을 더하세요." }
    if ($result) { $notes += @($result.Problems) }
    $v.TableNote.Text = ($notes -join ' '); $v.TableNote.Visibility = if ($notes.Count) { 'Visible' } else { 'Collapsed' }
}

# 표가 만든 줄인지(묶음 머리 또는 Row가 있는 줄). 표를 다시 그리면 화면에서 떨어진 옛 줄 그릇의 DataContext가
# {DisconnectedItem}으로 바뀐다. 그 그릇으로 온 누름 · 체크를 받으면 고른 날이 비어 탭을 열 때마다 오류가 났다(2026-11-16)
function Test-WtScheduleTableItem($Item) {
    $null -ne $Item -and $null -ne $Item.PSObject.Properties['IsHead'] -and ($Item.IsHead -or $null -ne $Item.Row)
}

# 표 줄을 누르거나 Enter: 묶음 머리면 접기 · 펴기, 일정 · 루틴이면 오른쪽 편집 폼
function Open-WtScheduleTableItem($Item) {
    if (-not (Test-WtScheduleTableItem $Item) -or $script:tableUpdating) { return }
    if ($Item.IsHead) {
        if (-not $script:collapsed.Remove([string]$Item.Group)) { [void]$script:collapsed.Add([string]$Item.Group) }
        $script:focusKey = $Item.Key; Update-WtScheduleTable; return
    }
    $row = $Item.Row
    # 고른 날을 바꾸기 전에 묻는다(취소하면 고친 폼과 사이드바 제목을 그대로 둔다)
    if (-not (Confirm-WtScheduleFormLeave)) { return }
    $script:selected = $row.Date
    $script:side.Title.Text = Format-WtDate $script:selected -Kind text
    if ($row.Kind -ceq 'event') { Show-WtScheduleForm -Kind event -Occurrence $row.Occurrence } else { Show-WtScheduleForm -Kind routine -Id $row.RoutineId }
}

# 표 · 할 일의 체크: 일정 회차는 event-log, 루틴 차례는 routine-log에 남긴다
function Set-WtScheduleTableCheck($Item, [bool]$Done) {
    Invoke-WtReadAction {
        if (-not (Test-WtScheduleTableItem $Item) -or $Item.IsHead) { return }
        $row = $Item.Row
        try {
            $result = if ($row.Kind -ceq 'event') { Set-WtEventCheck -Event $row.Occurrence.Entry.Id -Date (ConvertTo-WtDateText $row.Occurrence.Original) -Done $Done }
            else { Set-WtRoutineCheck -Routine $row.RoutineId -Slot $row.Slot -Done $Done }
            if (-not $result.Success) { throw $result.Reason }
        } catch { $script:view.TableNote.Text = "체크를 저장하지 못했습니다. $($_.Exception.Message)"; $script:view.TableNote.Visibility = 'Visible' }
        $script:focusKey = $row.Key
        Update-WtScheduleView
        if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges }
    }
}

# 루틴 규칙 글: 매일 · 평일 · 월 · 수 · 금 · 2시간마다 · 09:00 ~ 17:00 (+ 근무 요일만)
function Get-WtRoutineRuleText($Entry) {
    if ($Entry.State -ceq 'broken') { return '고칠 항목' }
    if ($Entry.State -ceq 'readonly') { return '새 버전의 루틴' }
    $names = @('', '월', '화', '수', '목', '금', '토', '일')
    $text = switch -CaseSensitive ($Entry.Freq) {
        'daily' { '매일' }
        'weekly' {
            $days = @($Entry.Days | Sort-Object -Unique)
            if (($days -join ',') -ceq '1,2,3,4,5') { '평일' } elseif ($days.Count -eq 7) { '매일' } else { (@($days | ForEach-Object { $names[$_] }) -join ' · ') }
        }
        'hourly' { "$($Entry.Every)시간마다 · $($Entry.From.ToString('hh\:mm', $script:inv)) ~ $($Entry.To.ToString('hh\:mm', $script:inv))" }
        default { [string]$Entry.Freq }
    }
    if ($Entry.WorkdaysOnly) { $text += ' · 근무 요일만' }
    $text
}

# 루틴 보기: 모든 루틴(지운 것 빼고), 시각 없는 것 → 시각순 → 제목. 오늘 진행은 끝낸 차례 수/전체
function Update-WtScheduleRoutineView {
    $v = $script:view; $problem = ''; $items = @()
    try {
        $entries = @(Get-WtRoutineEntries (Get-WtScheduleData).Store | Where-Object { $_.State -cne 'deleted' })
        $today = @{}
        try { foreach ($group in @(Get-WtRoutineSlots -Date ([datetime]::Today) | Group-Object { $_.Routine.Id })) { $today[$group.Name] = @($group.Group) } } catch { $problem = $_.Exception.Message }
        $items = @(foreach ($entry in $entries) {
                # 없는 키를 @()로 감싸면 @($null) 한 개가 된다. 오늘 차례가 없으면 빈 목록
                $slots = if ($today.ContainsKey($entry.Id)) { @($today[$entry.Id]) } else { @() }
                $timeKey = if ($entry.Freq -ceq 'hourly' -and $null -ne $entry.From) { $entry.From } elseif ($null -ne $entry.Time) { $entry.Time } else { $null }
                $linked = if (@($entry.Links).Count) { @(Get-WtScheduleLinkRows @($entry.Links) | Where-Object State -EQ 'ok') } else { @() }
                $memo = $linked.Count; $memoText = if ($memo) { Get-WtScheduleLinkText $linked } else { @{ Name = ''; Tip = '' } }
                $checkSummary = Get-WtScheduleChecklistSummary 'routine' $entry.Id (ConvertTo-WtDateText ([datetime]::Today)) $linked
                [pscustomobject]@{ Id = $entry.Id; Title = $entry.Title; RuleText = Get-WtRoutineRuleText $entry
                    TimeText = $(if ($entry.Freq -cne 'hourly' -and $null -ne $entry.Time) { $entry.Time.ToString('hh\:mm', $script:inv) } else { '—' })
                    TodayText = $(if ($slots.Count) { "$(@($slots | Where-Object Done).Count)/$($slots.Count)" } else { '오늘 없음' }); TodayStrong = $slots.Count -gt 0
                    MemoShown = $(if ($memo) { 'Visible' } else { 'Collapsed' }); MemoCount = [string]$memo; Problem = $entry.State -cne 'ok'
                    MemoName = $memoText.Name; MemoTip = $memoText.Tip; Links = @($entry.Links)
                    ChecklistShown = $(if ($checkSummary.Total -gt 0) { 'Visible' } else { 'Collapsed' }); ChecklistText = $checkSummary.Text; ChecklistDone = $checkSummary.AllDone; ChecklistTip = $checkSummary.Tip
                    SortTimed = $null -ne $timeKey; SortTime = $(if ($null -ne $timeKey) { $timeKey } else { [timespan]::Zero }) }
            }) | Sort-Object -Culture 'ko-KR' -Property SortTimed, SortTime, Title
    } catch { $problem = $_.Exception.Message }
    Update-WtScheduleHeader '루틴' ([string]@($items).Count)
    $v.RoutineList.ItemsSource = @($items)
    $v.RoutineEmpty.Text = if ($problem -and -not @($items).Count) { $problem } else { '루틴이 없습니다.' }
    $v.RoutineEmpty.Visibility = if (-not @($items).Count) { 'Visible' } else { 'Collapsed' }
    $v.RoutineNote.Text = if ($problem -and @($items).Count) { $problem } else { '' }
    $v.RoutineNote.Visibility = if ($v.RoutineNote.Text) { 'Visible' } else { 'Collapsed' }
}

function Invoke-WtScheduleRoutineAction([string]$Action) {
    $item = $script:view.RoutineList.SelectedItem
    if (-not $item) { return }
    if ($Action -ceq '편집') { Show-WtScheduleForm -Kind routine -Id ([string]$item.Id); return }
    $result = Set-WtRoutineDeleted -Id ([string]$item.Id)
    if (-not $result.Success) { $script:view.RoutineNote.Text = "루틴을 지우지 못했습니다. $($result.Reason)"; $script:view.RoutineNote.Visibility = 'Visible'; return }
    # 지운 루틴의 폼만 닫는다. 다른 일정 · 루틴을 고치던 폼은 그대로 두고(고친 내용을 말없이 버리지 않음), 저장이 거부되지 않게 새 핸들로 바꾼다
    if ($script:form -and [string]$script:form.Id -ceq [string]$item.Id) { $script:form = $null }
    elseif ($script:form) { $data = Get-WtScheduleData; if (-not $data.Error) { $script:form.Store = $data.Store } }
    Update-WtScheduleView
    Update-WtScheduleBadges
}

# 깔때기: 상태 · 종류 · 태그(많이 쓴 순 8). 고르면 찾기 칸 글에 더하고, 이미 있으면 뺀다. 지금 식에 있는 조건은 앞에 ✓
function Update-WtScheduleFilterMenu($Menu) {
    $Menu.Items.Clear()
    $parsed = ConvertFrom-WtScheduleQuery (Get-WtScheduleQueryText)
    $present = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($parsed.Success) {
        $nodes = if ($parsed.Root.Kind -ceq 'and') { @($parsed.Root.Children) } else { @($parsed.Root) }
        foreach ($node in $nodes) {
            if ($node.Kind -ceq 'term') { [void]$present.Add("$($node.Field):$($node.Value)") }
            elseif ($node.Kind -ceq 'not' -and $node.Child.Kind -ceq 'term') { [void]$present.Add("-$($node.Child.Field):$($node.Child.Value)") }
        }
    }
    $add = { param([string]$Header, [string]$Key, [string]$Term)
        [void]$Menu.Items.Add((New-WtMenuItem $Header { param($v) Switch-WtScheduleQueryTerm ([string]$v) } $Term -Checked:($present.Contains($Key))))
    }
    [void]$Menu.Items.Add((New-WtMenuCaption '상태'))
    & $add '안 끝낸 것' 'is:open' 'is:open'; & $add '끝낸 것' 'is:done' 'is:done'
    [void]$Menu.Items.Add((New-WtMenuCaption '종류'))
    & $add '일정만' '-is:routine' '-is:routine'; & $add '루틴만' 'is:routine' 'is:routine'
    $data = Get-WtScheduleData
    $tags = @($data.Entries | Where-Object { $_.State -ceq 'ok' } | ForEach-Object { @($_.Tags) } | Where-Object { $_ } | Group-Object | Sort-Object -Property @{ Expression = 'Count'; Descending = $true }, Name | Select-Object -First 8)
    if ($tags.Count) {
        [void]$Menu.Items.Add((New-WtMenuCaption '태그'))
        foreach ($tag in $tags) { & $add "#$($tag.Name)" "tag:$($tag.Name)" "#$($tag.Name)" }
    }
}

# 찾기 칸 글에서 조건 하나를 넣거나 뺀다(낱말 단위). 태그는 #태그 · tag:태그 · tag:"태그"를 같은 조건으로 본다
function Switch-WtScheduleQueryTerm([string]$Term) {
    $box = $script:search.Box; $text = [string]$box.Text
    $spellings = @($Term)
    if ($Term.StartsWith('#')) { $name = $Term.Substring(1); $spellings += @("tag:$name", "tag:`"$name`"") }
    $found = $false
    foreach ($spelling in $spellings) {
        $pattern = '(?<=^|\s)' + [regex]::Escape($spelling) + '(?=\s|$)'
        if ([regex]::IsMatch($text, $pattern, 'IgnoreCase')) { $text = [regex]::Replace($text, $pattern, '', 'IgnoreCase'); $found = $true }
    }
    $text = ([regex]::Replace($text, '\s{2,}', ' ')).Trim()
    if (-not $found) { $text = ("$text $Term").Trim() }
    $box.Text = $text
    $script:searchTimer.Stop(); Invoke-WtScheduleSearch
}

# 날짜 칸 우클릭: 새 일정 · 새 루틴 · 구분선 · 다른 탭이 코어에 등록한 항목(근태의 「휴가 넣기 ›」 등, 설계 15.6) ·
# 회사 휴무로 지정 또는 휴무일 해제. 휴무일은 코어(core\Calendar.psm1)에 저장한다. 개인 휴무는 설정 → 휴무일에서만 넣는다
function Update-WtScheduleDayMenu($Button) {
    $menu = $Button.ContextMenu; $menu.Items.Clear(); $date = [datetime]$Button.DataContext
    foreach ($spec in @('새 일정', 'event'), @('새 루틴', 'routine')) {
        # 고친 폼이 있으면 한 번만 묻는다(저장 · 저장 안 함 뒤에는 폼이 비어 아래 두 단계가 다시 묻지 않는다)
        [void]$menu.Items.Add((New-WtMenuItem $spec[0] { param($v) if (Confirm-WtScheduleFormLeave) { Set-WtScheduleDate $v.Date; Show-WtScheduleForm -Kind $v.Kind } } @{ Date = $date; Kind = $spec[1] }))
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    foreach ($entry in @(Get-WtDateMenuItems $date -Exclude 'schedule')) {
        if ($entry.Error) {
            $item = [Windows.Controls.MenuItem]::new(); $item.Header = "$($entry.Title) 메뉴"; $item.IsEnabled = $false; $item.ToolTip = $entry.Error
            [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true); [void]$menu.Items.Add($item)
        } else { [void]$menu.Items.Add((New-WtScheduleDateMenuItem $entry.Item)) }
    }
    $holiday = Get-WtHolidayData
    $dateText = ConvertTo-WtDateText $date
    $here = @($holiday.Entries | Where-Object { $_.State -eq 'ok' -and $_.DateText -ceq $dateText })
    $item = if ($here.Count) {
        New-WtMenuItem '휴무일 해제' { param($v) Set-WtScheduleHoliday $v.Date $v.Kinds $false } @{ Date = $dateText; Kinds = @($here.Kind | Select-Object -Unique) }
    } else { New-WtMenuItem '회사 휴무로 지정' { param($v) Set-WtScheduleHoliday $v.Date $v.Kinds $true $v.Name } @{ Date = $dateText; Kinds = @('company'); Name = '회사 휴무' } }
    if ($holiday.Error) { $item.IsEnabled = $false; $item.ToolTip = $holiday.Error; [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true) }
    [void]$menu.Items.Add($item)
}
# 다른 탭이 준 날짜 메뉴 항목 하나 → 메뉴 항목. '-'는 구분선, Items가 있으면 하위 메뉴, 아니면 누를 때 Action(Arg)
function New-WtScheduleDateMenuItem($Spec) {
    if ($Spec -is [string]) { return [Windows.Controls.Separator]::new() }
    $item = [Windows.Controls.MenuItem]::new(); $item.Header = [string](Get-WtField $Spec 'Header')
    $tip = [string](Get-WtField $Spec 'ToolTip')
    if ($tip) { $item.ToolTip = $tip; [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true) }
    if ((Get-WtField $Spec 'IsEnabled') -eq $false) { $item.IsEnabled = $false }
    # Get-WtField는 목록을 한 덩어리로 돌려주므로 변수에 받은 뒤 펼친다
    $raw = Get-WtField $Spec 'Items'
    $children = @($raw | Where-Object { $null -ne $_ })
    if ($children.Count) { foreach ($child in $children) { [void]$item.Items.Add((New-WtScheduleDateMenuItem $child)) } }
    elseif ((Get-WtField $Spec 'Action') -is [scriptblock]) { $item.Tag = $Spec; $item.Add_Click({ param($s, $e) Invoke-WtScheduleDateAction $s.Tag }) }
    $item
}
# 다른 탭의 날짜 메뉴 동작을 부르고, 달력 · 메뉴 숫자를 다시 그린다(그 탭의 기록이 달력에 보이므로)
function Invoke-WtScheduleDateAction($Spec) {
    try { & (Get-WtField $Spec 'Action') (Get-WtField $Spec 'Arg') }
    catch { Show-WtMessage "$(Get-WtField $Spec 'Header')을(를) 하지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
    Update-WtScheduleView
    if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges }
}
function Set-WtScheduleHoliday([string]$Date, [string[]]$Kinds, [bool]$Enabled, [string]$Name = '') {
    try {
        foreach ($kind in $Kinds) {
            $result = Set-WtHolidayDate (Get-WtHolidayData).Store $Date $kind -Enabled $Enabled -Name $Name
            if (-not $result.Success) { throw $result.Reason }
        }
    } catch { Show-WtMessage "휴무일을 저장하지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
    Update-WtScheduleView
    Update-WtScheduleBadges
}

# 읽기 동작 안에서만 사용한다. 저장소를 선언하지 않은 달력 출처는 매번 다시 그린다.
function Get-WtScheduleCalendarStamp {
    $sources = Get-WtCalendarStores -Exclude @('schedule')
    if (-not $sources.Complete) { return $null }
    $names = @('schedule', 'event-log', 'holidays', 'routine-log', 'schedule-checklist-log') + $sources.Names
    $stamps = foreach ($name in ($names | Sort-Object -Unique)) { Get-WtStoreStamp $name }
    (@($sources.Key, (Get-WtSettingsVersion)) + $stamps) -join '#'
}

# 날짜를 고르면 오른쪽은 그날 목록이 된다(폼을 닫는다). 고친 폼이 있으면 먼저 묻고, 취소하면 아무것도 바꾸지 않는다
function Set-WtScheduleDate([datetime]$Date) {
    if (-not (Confirm-WtScheduleFormLeave)) { return }
    $script:selected = $Date.Date; $script:month = [datetime]::new($Date.Year, $Date.Month, 1); $script:form = $null
    $cache = $script:calendarCache
    if ($script:view -and $script:viewMode -ceq 'calendar' -and $cache.Stamp -and -not $cache.Error -and
        $script:month -eq $cache.Month -and $cache.Today -eq [datetime]::Today) {
        try {
            $updated = Invoke-WtReadAction {
                if ((Get-WtScheduleCalendarStamp) -cne $cache.Stamp) { return $false }
                $newIndex = ($script:selected - $cache.Start).Days
                if ($newIndex -lt 0 -or $newIndex -ge $cache.Count) { return $false }
                $oldIndex = ($cache.Selected - $cache.Start).Days
                if ($oldIndex -ge 0 -and $oldIndex -lt $cache.Count) { $script:cells[$oldIndex].Button.Tag = '' }
                $script:cells[$newIndex].Button.Tag = 'Selected'
                $cache.Selected = $script:selected
                $script:side.Title.Text = Format-WtDate $script:selected -Kind text
                Show-WtScheduleDay $cache
                return $true
            }
            if ($updated) { return }
        } catch { $script:calendarCache = $null }
    }
    Update-WtScheduleView
}
# 달력 칩 글자. 끝낸 일정은 앞에 체크 표시(CheckMark E73E)를 붙인다. 색만으로 끝냄을 알리지 않게 한다
function Set-WtChipText($TextBlock, [string]$Text, [bool]$Done) {
    if (-not $Done) { $TextBlock.Text = $Text; return }
    $TextBlock.Inlines.Clear()
    $mark = [Windows.Documents.Run]::new([string][char]0xE73E); Set-WtStyle $mark 'Schedule.ChipMark'
    $TextBlock.Inlines.Add($mark); $TextBlock.Inlines.Add([Windows.Documents.Run]::new(' ' + $Text))
}
# 보이는 보기만 다시 그린다(달력 · 표 · 할 일 · 루틴). 오른쪽 사이드바는 어느 보기든 고른 날 목록 또는 편집 폼
function Update-WtScheduleView([switch]$Reenter) {
    if (!$script:view) { return }
    $sources=Get-WtCalendarStores -Exclude @('schedule')
    $key=@($script:viewMode,$script:month.Ticks,$script:selected.Ticks,(Get-WtScheduleQueryText),$sources.Key) -join '|'
    $guard=if ($Reenter) { ${function:Test-WtScheduleFormDirty} }
    Invoke-WtCachedView $script:view $key -Force:(!$Reenter -or !$sources.Complete) -Dirty $guard -Refresh {
        $script:calendarCache = $null
        if (-not $script:view) { return }
        # 고른 날 · 보는 달은 화면 상태다. 어떤 길로든 비면 오늘로 되돌려, 오류가 탭을 열 때마다 남지 않게 한다
        if ($script:selected -isnot [datetime]) { $script:selected = [datetime]::Today; $script:form = $null }
        if ($script:month -isnot [datetime]) { $script:month = [datetime]::new($script:selected.Year, $script:selected.Month, 1) }
        $v = $script:view; $mode = $script:viewMode
        if ($mode -ne 'calendar' -and -not $v.TableHead.Child) { Initialize-WtScheduleLists }
        $v.CalendarHost.Visibility = if ($mode -ceq 'calendar') { 'Visible' } else { 'Collapsed' }
        $v.TableHost.Visibility = if ($mode -cin 'due', 'table') { 'Visible' } else { 'Collapsed' }
        $v.RoutineHost.Visibility = if ($mode -ceq 'routines') { 'Visible' } else { 'Collapsed' }
        $data = Get-WtScheduleData
        $v.Month.Text = $script:month.ToString('yyyy년 M월', $script:inv)
        [Windows.Automation.AutomationProperties]::SetName($v.MonthButton, "$($v.Month.Text), 해 · 달 고르기")
        $calendarDays = $null
        switch ($mode) {
            'calendar' { Update-WtScheduleHeader '' ''; $calendarDays = Update-WtScheduleCalendar $data }
            'routines' { Update-WtScheduleRoutineView }
            default { Update-WtScheduleTable }
        }
        $script:side.Title.Text = Format-WtDate $script:selected -Kind text
        # 접힌 레일의 +도 같은 상태(못 읽는 파일이면 비활성 + 이유 툴팁)
        foreach ($button in $script:side.Add, $script:side.RailAdd) { $button.IsEnabled = -not [bool]$data.Error; $button.ToolTip = if ($data.Error) { $data.Error } else { '새로 만들기' } }
        if (-not $script:form) { Show-WtScheduleDay $calendarDays }
    }
}
# 달력 보기: 42칸 · 칩 · 여러 날 막대
function Update-WtScheduleCalendar($data) {
    $today = [datetime]::Today
    $start = $script:month.AddDays(-[int]$script:month.DayOfWeek)
    $count = [int]([math]::Ceiling(([int]$script:month.DayOfWeek + [datetime]::DaysInMonth($script:month.Year, $script:month.Month)) / 7.0) * 7)
    if ($count -lt 35) { $count = 35 }
    $rows = $count / 7
    $script:view.Days.Rows = $rows
    $occurrences = @(Get-WtScheduleOccurrences $data.Entries $start $start.AddDays(41))
    $days = Get-WtScheduleDays $data.Entries $start 42 -Occurrences $occurrences
    $doneKeys = try { Get-WtEventDone } catch { $null }
    $segments = @(Get-WtScheduleLanes $occurrences $start $rows)
    # 날짜마다 모든 막대를 다시 찾지 않고, 걸친 칸에 순서대로 나눈다.
    $barsByDay = [Collections.Generic.List[object][]]::new(42)
    foreach ($segment in $segments) {
        for ($col = $segment.A; $col -le $segment.B; $col++) {
            $index = $segment.Row * 7 + $col
            if ($null -eq $barsByDay[$index]) { $barsByDay[$index] = [Collections.Generic.List[object]]::new() }
            $barsByDay[$index].Add($segment)
        }
    }
    $calendar = Get-WtCalendarItems $start $start.AddDays(41) -Exclude @('schedule')
    for ($i = 0; $i -lt 42; $i++) {
        $cell = $script:cells[$i]; $date = $start.AddDays($i); $items = @($calendar.Days[$i].Items)
        $cell.Button.Visibility = if ($i -lt $count) { 'Visible' } else { 'Collapsed' }; $cell.Button.DataContext = $date
        [Windows.Automation.AutomationProperties]::SetName($cell.Button, (ConvertTo-WtDateText $date))
        $mark = Get-WtCalendarMark $date $items
        Set-WtStyle $cell.Button $(if ($date -eq $today) { 'Schedule.Today' } elseif ($mark.DayOff) { 'Schedule.DayOff' } else { 'Schedule.Day' })
        $cell.Button.BorderThickness = [Windows.Thickness]::new($(if ($i % 7) { 1 } else { 0 }), $(if ($i -ge 7) { 1 } else { 0 }), 0, 0)  # 뒤 칸의 바탕이 앞 칸의 선을 덮지 않게 뒤 칸이 그린다.
        $cell.Button.Tag = if ($date -eq $script:selected) { 'Selected' } else { '' }; $cell.Number.Text = [string]$date.Day
        Set-WtResource $cell.Number Foreground $(if ($date -eq $today) { 'B.OnAccent' } elseif ($date.Month -ne $script:month.Month) { 'B.Text.Disabled' } elseif ($mark.Kind) { $mark.Fore } elseif ($date.DayOfWeek -eq [DayOfWeek]::Sunday) { 'B.Cal.Holiday' } elseif ($date.DayOfWeek -eq [DayOfWeek]::Saturday) { 'B.Cal.Saturday' } else { 'B.Text.Primary' })
        if ($date -eq $today) { Set-WtResource $cell.Circle Background 'B.Accent' }
        elseif ($mark.Kind -and $date.Month -eq $script:month.Month) { Set-WtResource $cell.Circle Background $mark.Back }
        else { $cell.Circle.ClearValue([Windows.Controls.Border]::BackgroundProperty) }
        Set-WtResource $cell.Number FontWeight $(if ($date -eq $today) { 'F.BodyStrong.Weight' } else { 'F.Body.Weight' })
        $work = @(foreach ($item in $items) { if ($item.Kind -cin 'work', 'overtime', 'trip') { $item.Text } })
        $reasons = @(foreach ($item in $items) { if ($item.Kind -cin 'public', 'company', 'personal', 'leave') { $item.Text } })
        $cell.Circle.ToolTip = if ($work.Count) { $work -join [Environment]::NewLine } elseif ($reasons.Count) { $reasons -join ' · ' } else { Format-WtDate $date -Kind text }
        $holidays = @(foreach ($item in $items) { if ($item.Kind -cin 'public', 'company', 'personal') { $item.Text } }) -join ' · '
        $cell.Holiday.Text = $holidays; $cell.Holiday.ToolTip = $holidays; $cell.Holiday.Visibility = if ($holidays) { 'Visible' } else { 'Collapsed' }
        # 칩 자리 0 · 1: 여러 날 막대가 쓴 자리는 비워 두고(막대는 위 겹침 층에 그린다), 남은 자리에 근태 기록 → 하루 일정 순
        $here = $barsByDay[$i]
        $taken = @(foreach ($bar in $here) { if ($bar.Lane -lt 2) { $bar.Lane } })
        $lines = @(
            foreach ($item in $items) { if ($item.Kind -cin 'leave', 'overtime') { $item } }
            foreach ($occ in $days[$i]) { if ($null -ne $occ -and $occ.LastDay -le $occ.Start.Date) { $occ } }
        )
        $plain = if ($mark.DayOff -or $date -eq $today) { 'B.Bg.Surface' } else { 'B.Bg.Subtle' }
        $used = 0; $last = -1
        for ($j = 0; $j -lt 2; $j++) {
            $chip = $cell.Chips[$j]
            if ($taken -contains $j) { $chip.Visibility = 'Hidden'; $last = $j; continue }
            if ($used -ge $lines.Count) { $chip.Visibility = 'Collapsed'; continue }
            $line = $lines[$used]; $used++; $last = $j; $chip.Visibility = 'Visible'
            if ($line.PSObject.Properties['Style']) {
                Set-WtChipText $chip.Child $line.Text $false; $chip.ToolTip = $line.Text
                Set-WtResource $chip Background "B.$($line.Style)Bg"; Set-WtResource $chip.Child Foreground "B.$($line.Style)"
            } else {
                $done = $null -ne $doneKeys -and $doneKeys.Contains($line.Key)
                Set-WtChipText $chip.Child (Get-WtScheduleLine $line) $done; $chip.ToolTip = Get-WtScheduleToolTip $line
                Set-WtResource $chip Background $plain; Set-WtResource $chip.Child Foreground $(if ($done) { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
            }
        }
        # 막대 앞의 빈 자리는 막대 줄을 맞추려고 남기고(Hidden), 뒤에 아무것도 없는 빈 자리만 접는다
        for ($j = 0; $j -lt $last; $j++) { if ($cell.Chips[$j].Visibility -eq 'Collapsed') { $cell.Chips[$j].Visibility = 'Hidden' } }
        $hidden = @(
            for ($h = $used; $h -lt $lines.Count; $h++) { $lines[$h] }
            foreach ($bar in $here) { if ($bar.Lane -ge 2) { $bar.Occ } }
        )
        $cell.More.Text = if ($hidden.Count) { '+' + $hidden.Count } else { '' }
        $cell.More.ToolTip = @(foreach ($line in $hidden) { if ($line.PSObject.Properties['Style']) { $line.Text } else { Get-WtScheduleLine $line } }) -join [Environment]::NewLine
        $cell.More.Visibility = if ($hidden.Count) { 'Visible' } else { 'Collapsed' }
    }
    [void](Update-WtScheduleBars $segments $rows $start $doneKeys)
    $cache = @{ Month = $script:month; Selected = $script:selected; Today = $today; Start = $start; Count = $count
        Days = $days; Entries = $data.Entries; Error = [bool]$data.Error; Stamp = $null }
    if (-not $cache.Error -and -not $calendar.Errors.Count -and $null -ne $doneKeys) {
        try { $cache.Stamp = Get-WtScheduleCalendarStamp } catch { }
        if ($cache.Stamp) { $script:calendarCache = $cache }
    }
    $cache
}
# 여러 날 막대 겹침 층. 주마다 줄(lane) 0 · 1을 7칸 격자로 놓고, 막대는 걸친 칸만큼 이어 그린다.
# 막대를 누르면 누른 자리의 날짜를 고른다(칸을 누른 것과 같다). 빈 곳은 아래 날짜 칸이 누름을 받는다
function Update-WtScheduleBars([object[]]$Segments, [int]$Rows, [datetime]$Start, $DoneKeys) {
    $bars = $script:view.Bars; $bars.Children.Clear(); $bars.RowDefinitions.Clear()
    for ($r = 0; $r -lt $Rows; $r++) { $bars.RowDefinitions.Add([Windows.Controls.RowDefinition]::new()) }
    foreach ($week in @($Segments | Where-Object { $_.Lane -lt 2 } | Group-Object Row)) {
        $row = [int]$week.Name
        $stack = New-WtStack; Set-WtStyle $stack 'Schedule.BarLanes'; [Windows.Controls.Grid]::SetRow($stack, $row)
        $maxLane = [int]($week.Group | Measure-Object Lane -Maximum).Maximum
        $lanes = @(for ($l = 0; $l -le $maxLane; $l++) {
                $grid = [Windows.Controls.Grid]::new(); Set-WtStyle $grid 'Schedule.BarLane'
                for ($c = 0; $c -lt 7; $c++) { $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new()) }
                [void]$stack.Children.Add($grid); $grid
            })
        foreach ($seg in $week.Group) {
            $occ = $seg.Occ
            $done = $null -ne $DoneKeys -and $DoneKeys.Contains($occ.Key)
            $bar = [Windows.Controls.Border]::new()
            Set-WtStyle $bar $(if ($seg.FromPrev -and $seg.ToNext) { 'Schedule.BarMiddle' } elseif ($seg.FromPrev) { 'Schedule.BarFromPrev' } elseif ($seg.ToNext) { 'Schedule.BarToNext' } else { 'Schedule.Bar' })
            [Windows.Controls.Grid]::SetColumn($bar, $seg.A); [Windows.Controls.Grid]::SetColumnSpan($bar, $seg.B - $seg.A + 1)
            $text = New-WtText '' 'Schedule.ChipText'
            $label = if (-not $occ.AllDay -and -not $seg.FromPrev) { $occ.Start.ToString('HH:mm', $script:inv) + ' ' + $occ.Title } else { $occ.Title }
            Set-WtChipText $text $label $done
            if ($done) { Set-WtResource $text Foreground 'B.Text.Tertiary' }
            $bar.Child = $text; $bar.ToolTip = Get-WtScheduleToolTip $occ
            $bar.Tag = @{ Start = $Start.AddDays($row * 7); Lane = $lanes[$seg.Lane] }
            $bar.Add_MouseLeftButtonUp({
                param($s, $e)
                $lane = $s.Tag.Lane
                $col = [math]::Max(0, [math]::Min(6, [math]::Floor($e.GetPosition($lane).X / [math]::Max(1, $lane.ActualWidth / 7))))
                Set-WtScheduleDate $s.Tag.Start.AddDays($col)
            })
            [void]$lanes[$seg.Lane].Children.Add($bar)
        }
        [void]$bars.Children.Add($stack)
    }
}

function New-WtRoutineList([datetime]$Date) {
    $list = New-WtStack; $slots = @(Get-WtRoutineSlots -Date $Date)
    $list.Tag = @{}
    # 시각 없는 루틴 → 시각순 → 제목(설계 14.2). 시간마다는 보이는 차례의 시각으로 줄을 세운다
    $groups = @(foreach ($group in @($slots | Group-Object { $_.Routine.Id })) {
            $all = @($group.Group); $hourly = $all[0].Slot.Length -gt 10
            $shown = if (-not $hourly -or $Date.Date -lt [datetime]::Today) { $all } else {
                $next = @($all | Where-Object Next | Select-Object -First 1)
                if ($next.Count) { $next } else { @($all[-1]) }
            }
            $time = if ($hourly) { $shown[0].Slot.Substring(11) } else { [string]$all[0].Routine.Time }
            [pscustomobject]@{ All = $all; Hourly = $hourly; Shown = $shown; Timed = [bool]$time; Time = $time; Title = [string]$all[0].Routine.Title }
        }) | Sort-Object -Culture 'ko-KR' -Property Timed, Time, Title
    foreach ($entry in @($groups)) {
        $all = $entry.All; $hourly = $entry.Hourly; $shown = $entry.Shown
        foreach ($slot in @($shown)) {
            $row = [Windows.Controls.DockPanel]::new()
            if ($hourly) {
                if ($slot.Next -and !$list.Tag.NextAt) { $list.Tag.NextAt = $Date.Date.Add((ConvertFrom-WtTimeText $slot.Slot.Substring(11))) }
                $counter = New-WtText ("$(@($all | Where-Object Done).Count)/$($all.Count)") 'Schedule.RoutineCount'
                [Windows.Controls.DockPanel]::SetDock($counter, 'Right'); [void]$row.Children.Add($counter)
            }
            Add-WtScheduleRowLinks $row @(Get-WtScheduleLinks $slot.Routine) routine $slot.Routine.Id $Date "$($slot.Routine.Id)@$($slot.Slot)"
            $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Checklist.Row'
            $label = $(if ($hourly) { $slot.Slot.Substring(11) + ' ' } elseif ($slot.Routine.Time) { [string]$slot.Routine.Time + ' ' }) + $slot.Routine.Title
            $check.Content = New-WtText $label 'Schedule.EventTitle'
            $binding = [Windows.Data.Binding]::new('Foreground'); $binding.Source = $check
            [void]$check.Content.SetBinding([Windows.Controls.TextBlock]::ForegroundProperty, $binding)
            $check.IsChecked = $slot.Done; [Windows.Automation.AutomationProperties]::SetName($check, $label)
            $check.ToolTip = $label
            $check.Tag = @{ Slot = $slot; Date = $Date; List = $list; Updating = $false }
            $onCheck = {
                param($s, $e)
                if ($s.Tag.Updating) { return }
                try {
                    $result = Set-WtRoutineCheck -Routine $s.Tag.Slot.Routine.Id -Slot $s.Tag.Slot.Slot -Done ([bool]$s.IsChecked)
                    if (-not $result.Success) { throw $result.Reason }
                    Invoke-WtReadAction {
                        Update-WtRoutineList $s.Tag.List $s.Tag.Date
                        Update-WtScheduleAfterRoutineCheck
                    }
                } catch {
                    $s.Tag.Updating = $true
                    try { $s.IsChecked = -not $s.IsChecked; $s.ToolTip = $_.Exception.Message } finally { $s.Tag.Updating = $false }
                }
            }
            $check.Add_Checked($onCheck); $check.Add_Unchecked($onCheck)
            $menu = New-WtHomePinContextMenu
            # Row는 체크 상자의 Tag 그대로다. 줄을 다시 그리면 Update-WtRoutineList가 그 List를 화면의 목록으로 바꾼다
            foreach ($name in '편집', '삭제') {
                [void]$menu.Items.Add((New-WtMenuItem $name {
                            param($v)
                            $id = $v.Row.Slot.Routine.Id
                            if ($v.Action -eq '편집') {
                                if ($script:view -and $script:view.Root.IsVisible) { Show-WtScheduleForm -Kind routine -Id $id }
                                else { Open-WtPage -Id schedule -Args @{ Date = $v.Row.Date; RoutineId = $id } }
                            } else {
                                $result = Set-WtRoutineDeleted -Id $id
                                if ($result.Success) { Update-WtRoutineList $v.Row.List $v.Row.Date; Update-WtScheduleAfterRoutineCheck }
                            }
                        } @{ Action = $name; Row = $check.Tag }))
            }
            $check.ContextMenu = $menu; [void]$row.Children.Add($check); [void]$list.Children.Add($row)
        }
    }
    if (-not $slots.Count) { [void]$list.Children.Add((New-WtText '루틴 없음' 'T.Sub')) }
    $list
}
function Update-WtRoutineList($List, [datetime]$Date) {
    $replacement = New-WtRoutineList $Date; $List.Children.Clear()
    foreach ($child in @($replacement.Children)) {
        [void]$replacement.Children.Remove($child); [void]$List.Children.Add($child)
        foreach ($check in @($child.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] })) { $check.Tag.List = $List }
    }
    $List.Tag.NextAt = $replacement.Tag.NextAt
    if ($List.Tag.Head) { $List.Tag.Head.Content = New-WtCardHeader $List.Tag.Title (Get-WtRoutineCount $Date) }
    if ($List.DataContext -is [Windows.Controls.Border] -and -not @(Get-WtRoutineSlots -Date $Date).Count) { $List.DataContext.Visibility = 'Collapsed' }
}
# 끝낸 루틴 수 / 전체. 시간마다 루틴은 그날 차례를 모두 끝내야 하나로 센다.
function Get-WtRoutineCount([datetime]$Date) {
    $groups = @(Get-WtRoutineSlots -Date $Date | Group-Object { $_.Routine.Id })
    if ($groups.Count) { "$(@($groups | Where-Object { -not @($_.Group | Where-Object { -not $_.Done }).Count }).Count)/$($groups.Count)" }
}
# 제목 · 개수 · 목록. 체크하면 Update-WtRoutineList가 개수까지 다시 쓴다.
function New-WtRoutineSection([string]$Title, [datetime]$Date) {
    $col = New-WtStack; $head = [Windows.Controls.ContentControl]::new(); $head.Focusable = $false
    $head.Content = New-WtCardHeader $Title (Get-WtRoutineCount $Date)
    $list = New-WtRoutineList $Date; $list.Tag.Head = $head; $list.Tag.Title = $Title
    [void]$col.Children.Add($head); [void]$col.Children.Add($list)
    @{ Root = $col; List = $list }
}
function Show-WtScheduleDay($CalendarDays = $null) {
    $script:form = $null
    $body = [Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Schedule.SideBody'
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $col = New-WtStack; $data = Get-WtScheduleData
    if ($data.Error) { [void]$col.Children.Add((New-WtText $data.Error 'Schedule.Error')) }
    else {
        $occurrences = $null
        if ($null -ne $CalendarDays -and [object]::ReferenceEquals($CalendarDays.Entries, $data.Entries)) {
            $dayOffset = ($script:selected.Date - $CalendarDays.Start.Date).Days
            if ($dayOffset -ge 0 -and $dayOffset -lt $CalendarDays.Days.Count) {
                $occurrences = @($CalendarDays.Days[$dayOffset])
            }
        }
        if ($null -eq $occurrences) { $occurrences = @((Get-WtScheduleDays $data.Entries $script:selected 1)[0]) }
        $doneKeys = $null; $doneError = ''
        try { $doneKeys = Get-WtEventDone } catch { $doneError = $_.Exception.Message }
        if ($doneError -and $occurrences.Count) { [void]$col.Children.Add((New-WtText $doneError 'Schedule.Error')) }
        foreach ($occurrence in $occurrences) { [void]$col.Children.Add((New-WtEventRow $occurrence $script:selected $doneKeys)) }
        if (-not $occurrences.Count) { [void]$col.Children.Add((New-WtText '일정 없음' 'T.Sub')) }
        $separator = [Windows.Controls.Border]::new(); Set-WtStyle $separator 'Schedule.Separator'; [void]$col.Children.Add($separator)
        try { [void]$col.Children.Add((New-WtRoutineSection '루틴' $script:selected).Root) } catch { [void]$col.Children.Add((New-WtText $_.Exception.Message 'Schedule.Error')) }
    }
    $scroll.Content = $col; [void]$body.Children.Add($scroll); $script:detail.Content = $body
}

# 시각 칸. 하루 종일 · 여러 날 일정의 사이 날은 「하루 종일」, 시각 있는 일정의 첫날은 시작 시각, 마지막 날은 「~끝 시각」
function Get-WtEventWhen($Occ, [datetime]$Day) {
    if ($Occ.AllDay) { return '하루 종일' }
    if ($Day.Date -le $Occ.Start.Date) { return $Occ.Start.ToString('HH:mm', $script:inv) }
    if ($Day.Date -ge $Occ.LastDay) { return '~' + $Occ.End.ToString('HH:mm', $script:inv) }
    '하루 종일'
}
# 여러 날 일정의 기간 줄. 하루짜리는 빈 글. 예: 「11월 3일 ~ 6일 · 3일째」, 「11월 5일 22:00 ~ 6일 02:00」
function Get-WtEventSpan($Occ, $Day) {
    if ($Occ.LastDay -le $Occ.Start.Date) { return '' }
    if (-not $Occ.AllDay) { return Format-WtDate $Occ.Start -Kind text -End ($Occ.LastDay.Date + $Occ.End.TimeOfDay) -Time }
    $range = Format-WtDate $Occ.Start -Kind text -End $Occ.LastDay
    if ($null -eq $Day) { return $range }
    "$range · $((([datetime]$Day).Date - $Occ.Start.Date).Days + 1)일째"
}

# 오른쪽 목록의 일정 줄: 체크 상자 + [시각 · 제목](누르면 편집 폼). 체크는 회차마다 event-log.json에 남는다(ScheduleData)
function New-WtEventRow($Occ, [datetime]$Day, $DoneKeys) {
    $done = $null -ne $DoneKeys -and $DoneKeys.Contains($Occ.Key)
    $label = Get-WtScheduleLine $Occ
    $row = [Windows.Controls.DockPanel]::new()
    $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Schedule.EventCheck'
    $check.IsChecked = $done; $check.IsEnabled = $null -ne $DoneKeys
    $check.ToolTip = if ($null -eq $DoneKeys) { '체크 기록을 읽지 못했습니다.' } elseif ($done) { '끝냄 풀기' } else { '끝냄으로 표시' }
    [Windows.Automation.AutomationProperties]::SetName($check, "$label 끝냄")
    [Windows.Automation.AutomationProperties]::SetAutomationId($check, "Schedule-Check-$($Occ.Key)")
    $check.Tag = @{ Occ = $Occ; Updating = $false }
    $check.Add_Checked({ param($s, $e) Set-WtScheduleCheck $s }); $check.Add_Unchecked({ param($s, $e) Set-WtScheduleCheck $s })
    if ($script:focusKey -and $script:focusKey -ceq $Occ.Key) { $script:focusKey = $null; $check.Add_Loaded({ param($s, $e) [void]$s.Focus() }) }
    [Windows.Controls.DockPanel]::SetDock($check, 'Left'); [void]$row.Children.Add($check)
    $button = New-WtButton ''; Set-WtStyle $button 'Schedule.EventRow'
    $content = [Windows.Controls.DockPanel]::new(); Set-WtStyle $content 'Schedule.EventBody'
    $when = New-WtText (Get-WtEventWhen $Occ $Day) 'Schedule.EventTime'; [Windows.Controls.DockPanel]::SetDock($when, 'Left'); [void]$content.Children.Add($when)
    # 관련 메모 단추는 줄 단추(폼 열기) 밖 오른쪽 끝에 둔다: 누르면 메모만 열리고 폼은 열리지 않는다
    Add-WtScheduleRowLinks $row @(Get-WtScheduleLinks $Occ.Entry $Occ.Original) event $Occ.Entry.Id $Occ.Original $Occ.Key
    $text = New-WtStack; $title = New-WtText $Occ.Title 'Schedule.EventTitle'; [void]$text.Children.Add($title)
    if ($done) { Set-WtResource $title Foreground 'B.Text.Tertiary' }
    $span = Get-WtEventSpan $Occ $Day
    if ($span) { [void]$text.Children.Add((New-WtText $span 'Schedule.EventSub')) }
    [void]$content.Children.Add($text)
    $button.Content = $content; $button.Tag = $Occ; $button.ToolTip = Get-WtScheduleToolTip $Occ
    [Windows.Automation.AutomationProperties]::SetName($button, $label)
    $button.Add_Click({ param($s, $e) Show-WtScheduleForm -Kind event -Occurrence $s.Tag })
    [void]$row.Children.Add($button)
    $row
}
function Set-WtScheduleCheck($Check) {
    Invoke-WtReadAction {
        if ($Check.Tag.Updating) { return }
        $occ = $Check.Tag.Occ
        try {
            $result = Set-WtEventCheck -Event $occ.Entry.Id -Date (ConvertTo-WtDateText $occ.Original) -Done ([bool]$Check.IsChecked)
            if (-not $result.Success) { throw $result.Reason }
            $script:focusKey = $occ.Key
            Update-WtScheduleView
            if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges }
        } catch {
            $Check.Tag.Updating = $true
            try { $Check.IsChecked = -not $Check.IsChecked; $Check.ToolTip = $_.Exception.Message } finally { $Check.Tag.Updating = $false }
        }
    }
}

function Add-WtScheduleField([string]$Key, [string]$Label, $Control, $Parent) {
    $field = New-WtStack; Set-WtStyle $field 'Schedule.Field'
    if ($Label) { [void]$field.Children.Add((New-WtText $Label 'Schedule.FieldLabel')) }
    [void]$field.Children.Add($Control); $errorText = New-WtText '' 'Schedule.Error'; $errorText.Visibility = 'Collapsed'; [void]$field.Children.Add($errorText)
    [Windows.Automation.AutomationProperties]::SetName($Control, $(if ($Label) { $Label } else { [string]$Control.Content }))
    [Windows.Automation.AutomationProperties]::SetAutomationId($Control, "Schedule-$Key")
    $script:form.Fields[$Key] = $Control; $script:form.Errors[$Key] = $errorText; $script:form.Rows[$Key] = $field
    $target = if ($Parent) { $Parent } else { $script:form.Panel }
    [void]$target.Children.Add($field)
}
# 「시작 ~ 끝」 두 칸을 한 줄에 둔다(날짜 · 시각). 칸마다 이름과 자동화 id를 따로 단다. 오류는 같은 줄 아래에 쓴다
function Add-WtScheduleRange([string]$Key, [string]$EndKey, [string]$Label, [string]$From, [string]$To, [string]$FromName, [string]$ToName) {
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in 'Star', 'Auto', 'Star') {
        $column = [Windows.Controls.ColumnDefinition]::new()
        $column.Width = if ($width -eq 'Auto') { [Windows.GridLength]::Auto } else { [Windows.GridLength]::new(1, 'Star') }
        $grid.ColumnDefinitions.Add($column)
    }
    $fromBox = New-WtScheduleInput $From; $toBox = New-WtScheduleInput $To; $dash = New-WtText '~' 'Schedule.RangeDash'
    [Windows.Controls.Grid]::SetColumn($dash, 1); [Windows.Controls.Grid]::SetColumn($toBox, 2)
    foreach ($child in $fromBox, $dash, $toBox) { [void]$grid.Children.Add($child) }
    Add-WtScheduleField $Key $Label $grid
    [Windows.Automation.AutomationProperties]::SetAutomationId($grid, "Schedule-$Key-range")
    [Windows.Automation.AutomationProperties]::SetName($fromBox, $FromName); [Windows.Automation.AutomationProperties]::SetAutomationId($fromBox, "Schedule-$Key")
    [Windows.Automation.AutomationProperties]::SetName($toBox, $ToName); [Windows.Automation.AutomationProperties]::SetAutomationId($toBox, "Schedule-$EndKey")
    $f = $script:form
    $f.Fields[$Key] = $fromBox; $f.Fields[$EndKey] = $toBox; $f.Errors[$EndKey] = $f.Errors[$Key]; $f.Rows[$EndKey] = $f.Rows[$Key]
}
function New-WtScheduleInput([string]$Value) { $inputBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $inputBox Input; $inputBox.Text = $Value; $inputBox }
function New-WtScheduleCombo([string[]]$Values, [string]$Selected) {
    $comboBox = [Windows.Controls.ComboBox]::new(); Set-WtStyle $comboBox Combo
    foreach ($value in $Values) { [void]$comboBox.Items.Add($value) }; $comboBox.SelectedItem = $Selected; $comboBox
}
function New-WtScheduleCheck([string]$Label, [bool]$Checked) {
    $checkBox = [Windows.Controls.CheckBox]::new(); Set-WtStyle $checkBox Check; $checkBox.Content = $Label; $checkBox.IsChecked = $Checked; $checkBox
}

# ---- 알람 자세히 (설계 16.4 · 디자인 8절 일정)
# 알람 칸 아래 접힌 줄. 펼치면 소리 · 다시 알림 · 늦게 켰을 때 · (하루 종일만) 기준 시각. 비워 둔 값(전역 따름)은 $null로 저장한다.
# 회차(이 회차만)의 알람 목록은 일정의 목록을 통째로 대신하므로, 이 회차만 저장할 때는 네 값을 모두 적는다(보이는 값 그대로)

function Get-WtScheduleLateLabel([int]$Minutes) {
    if ($Minutes -le 0) { '울리지 않음' } elseif ($Minutes % 60 -eq 0) { "$($Minutes / 60)시간" } else { "${Minutes}분" }
}

# 회차(또는 일정)의 첫 알람에 적힌 덮어쓰기 값. 새 일정 · 알람 없음이면 모두 $null(전역 따름)
function Get-WtScheduleAlarmOptionValues($Occurrence) {
    $opt = if ($Occurrence -and @($Occurrence.AlarmOptions).Count) { @($Occurrence.AlarmOptions)[0] } else { $null }
    if (-not $opt) { return @{ Sound = $null; Snooze = $null; Late = $null; AllDayAt = $null } }
    @{ Sound = $opt.Sound; Snooze = $opt.Snooze; Late = $opt.Late
        AllDayAt = $(if ($null -ne $opt.AllDayAt) { $opt.AllDayAt.ToString('hh\:mm', $script:inv) } else { $null }) }
}

function Add-WtScheduleAlarmMore($Occurrence) {
    $f = $script:form
    $values = Get-WtScheduleAlarmOptionValues $Occurrence
    $f.AlarmOptions = $values
    # 알람 칸 묶음(라벨 · 고르기 칸 · 오류 줄) 끝에 넣어 알람 칸 아래 4에 놓는다
    $row = $f.Rows.alarm
    $toggle = [Windows.Controls.Button]::new(); Set-WtStyle $toggle 'Schedule.AlarmMore'
    # 남는 폭을 요약이 쓰고, 넘치면 요약 끝을 말줄임한다(사이드바 폭 안)
    $line = [Windows.Controls.DockPanel]::new(); $line.LastChildFill = $true
    $chevron = New-WtIcon 0xE76C; Set-WtStyle $chevron 'Schedule.AlarmMoreIcon'
    $summary = New-WtText '' 'Schedule.AlarmMoreSummary'
    foreach ($child in $chevron, (New-WtText '알람 자세히' 'Schedule.AlarmMoreText')) { [Windows.Controls.DockPanel]::SetDock($child, 'Left'); [void]$line.Children.Add($child) }
    [void]$line.Children.Add($summary)
    $toggle.Content = $line
    [Windows.Automation.AutomationProperties]::SetName($toggle, '알람 자세히')
    [Windows.Automation.AutomationProperties]::SetAutomationId($toggle, 'Schedule-alarmMore')
    $toggle.Add_Click({ Switch-WtScheduleAlarmMore })
    $panel = New-WtStack; Set-WtStyle $panel 'Schedule.AlarmMorePanel'; $panel.Visibility = 'Collapsed'
    [void]$row.Children.Add($toggle); [void]$row.Children.Add($panel)
    $f.AlarmMore = @{ Toggle = $toggle; Chevron = $chevron; Summary = $summary; Panel = $panel; Open = $false }

    $globalSound = if ([bool](Get-WtSetting 'notice.sound')) { '켬' } else { '끔' }
    $soundItems = @("전역 따름 ($globalSound)", '켬', '끔')
    $soundPick = if ($values.Sound -eq $true) { '켬' } elseif ($values.Sound -eq $false) { '끔' } else { $soundItems[0] }
    Add-WtScheduleField alarmSound '소리' (New-WtScheduleCombo $soundItems $soundPick) $panel
    $snoozeItems = @("전역 따름 ($([int](Get-WtSetting 'notice.snooze'))분)") + @($script:snoozeChoices | ForEach-Object { "${_}분" })
    $snoozePick = if ($null -ne $values.Snooze) { "$($values.Snooze)분" } else { $snoozeItems[0] }
    if ($snoozePick -notin $snoozeItems) { $snoozeItems += $snoozePick }
    Add-WtScheduleField alarmSnooze '다시 알림' (New-WtScheduleCombo $snoozeItems $snoozePick) $panel
    $lateItems = @("전역 따름 ($(Get-WtScheduleLateLabel ([int](Get-WtSetting 'schedule.alarmLate'))))") + @($script:lateChoices.Keys)
    $latePick = if ($null -ne $values.Late) { Get-WtScheduleLateLabel $values.Late } else { $lateItems[0] }
    if ($latePick -notin $lateItems) { $lateItems += $latePick }
    Add-WtScheduleField alarmLate '늦게 켰을 때' (New-WtScheduleCombo $lateItems $latePick) $panel
    # 기준 시각: 비우면 전역 따름(예시 글자). 하루 종일 일정만 보인다
    $dayBox = New-WtScheduleInput $(if ($values.AllDayAt) { $values.AllDayAt } else { '' }); $dayBox.Width = 120
    $dayHost = [Windows.Controls.Grid]::new(); $dayHost.HorizontalAlignment = 'Left'
    $hint = New-WtText '전역 따름' 'Input.Hint'
    [void]$dayHost.Children.Add($dayBox); [void]$dayHost.Children.Add($hint)
    $dayBox.Tag = $hint; $hint.Visibility = if ($dayBox.Text) { 'Collapsed' } else { 'Visible' }
    $dayBox.ToolTip = '비우면 설정의 하루 종일 알람 기준(기본 업무 시작)을 따릅니다. 예: 08:30'
    $dayBox.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' }; Update-WtScheduleAlarmSummary })
    Add-WtScheduleField alarmDayAt '기준 시각' $dayHost $panel
    $f.Fields.alarmDayAt = $dayBox
    [Windows.Automation.AutomationProperties]::SetName($dayBox, '기준 시각'); [Windows.Automation.AutomationProperties]::SetAutomationId($dayBox, 'Schedule-alarmDayAt')
    foreach ($key in 'alarm', 'alarmSound', 'alarmSnooze', 'alarmLate') { $f.Fields[$key].Add_SelectionChanged({ Update-WtScheduleFormFields }) }
}

function Switch-WtScheduleAlarmMore {
    $more = $script:form.AlarmMore
    if (-not $more) { return }
    $more.Open = -not $more.Open
    $more.Panel.Visibility = if ($more.Open) { 'Visible' } else { 'Collapsed' }
    $more.Chevron.Text = [string][char]$(if ($more.Open) { 0xE70D } else { 0xE76C })
}

# 지금 고른 값(전역 따름 = $null). 기준 시각은 글 그대로(검사는 저장할 때)
function Get-WtScheduleFormAlarmOptions {
    $fields = $script:form.Fields
    $soundText = [string]$fields.alarmSound.SelectedItem
    $snoozeText = [string]$fields.alarmSnooze.SelectedItem
    $lateText = [string]$fields.alarmLate.SelectedItem
    $dayText = $fields.alarmDayAt.Text.Trim()
    @{
        Sound = $(if ($soundText -ceq '켬') { $true } elseif ($soundText -ceq '끔') { $false } else { $null })
        Snooze = $(if ($snoozeText -match '^(\d+)분$') { [int]$Matches[1] } else { $null })
        Late = $(if ($lateText -like '전역 따름*') { $null } elseif ($lateText -ceq '울리지 않음') { 0 } elseif ($lateText -match '^(\d+)시간$') { [int]$Matches[1] * 60 } elseif ($lateText -match '^(\d+)분$') { [int]$Matches[1] } else { $null })
        AllDayAt = $(if ($dayText) { $dayText } else { $null })
    }
}

# 접힌 줄 뒤 요약: 덮어쓴 값만 「 · 소리 끔 · 다시 알림 10분」처럼
function Update-WtScheduleAlarmSummary {
    $f = $script:form
    if (-not $f -or -not $f.AlarmMore) { return }
    if (-not $f.AlarmMore.Toggle.IsEnabled) { $f.AlarmMore.Summary.Text = ''; return }
    $now = Get-WtScheduleFormAlarmOptions
    $parts = @(
        $(if ($null -ne $now.Sound) { if ($now.Sound) { '소리 켬' } else { '소리 끔' } })
        $(if ($null -ne $now.Snooze) { "다시 알림 $($now.Snooze)분" })
        $(if ($null -ne $now.Late) { "늦게 켰을 때 $(Get-WtScheduleLateLabel $now.Late)" })
        $(if ($f.Fields.allDay.IsChecked -and $now.AllDayAt) { "기준 $($now.AllDayAt)" })
    ) | Where-Object { $_ }
    $f.AlarmMore.Summary.Text = if ($parts) { ' · ' + ($parts -join ' · ') } else { '' }
}

# 저장할 알람 칸: 일정 저장은 바뀐 칸만, 회차 저장(-All)은 네 칸 모두. 칸 이름은 저장 형식 그대로(sound · snooze · late · allDayAt)
function Get-WtScheduleAlarmOptionPatch([hashtable]$Loaded, [hashtable]$Chosen, [bool]$AllDay, [switch]$All) {
    $patch = @{}
    foreach ($pair in @(@('Sound', 'sound'), @('Snooze', 'snooze'), @('Late', 'late'), @('AllDayAt', 'allDayAt'))) {
        if ($pair[0] -ceq 'AllDayAt' -and -not $AllDay -and -not $All) { continue }   # 시각 일정은 기준 시각을 건드리지 않는다
        $value = $Chosen[$pair[0]]
        if ($All -or "$value" -cne "$($Loaded[$pair[0]])") { $patch[$pair[1]] = $value }
    }
    $patch
}
# ---- 관련 메모 (2단계, 설계 13장). 다른 탭은 코어 등록 목록(Get-WtRelatedSource)으로만 부른다
# 연결 → 화면 줄 정보. 출처마다 Find를 한 번 부른다. State: ok · missing(지운 항목) · off(꺼진 탭) · error(읽지 못함)
function Get-WtScheduleLinkRows([object[]]$Links) {
    $Links = @($Links | Where-Object { $_ -and $_.Page -and $_.Key })
    if (!$Links.Count) { return }
    $sources = @{}; foreach ($s in @(Get-WtRelatedSource)) { $sources[$s.Page] = $s }
    $found = @{}; $failed = @{}
    foreach ($page in @($Links | ForEach-Object Page | Select-Object -Unique)) {
        $found[$page] = @{}
        if (-not $sources.ContainsKey($page)) { continue }
        try {
            foreach ($hit in @(& $sources[$page].Find ([string[]]@($Links | Where-Object Page -CEQ $page | ForEach-Object Key)))) {
                if ($hit -and $hit.Key) { $found[$page][[string]$hit.Key] = $hit }
            }
        } catch { $failed[$page] = $_.Exception.Message }
    }
    foreach ($l in @($Links)) {
        $src = $sources[$l.Page]; $hit = if ($found.ContainsKey($l.Page)) { $found[$l.Page][$l.Key] } else { $null }
        $state = if (-not $src) { 'off' } elseif ($failed.ContainsKey($l.Page)) { 'error' } elseif (-not $hit -or $hit.Missing) { 'missing' } else { 'ok' }
        $title = if ($hit -and $hit.Title) { [string]$hit.Title } elseif ($state -eq 'off') { '꺼진 탭의 항목' } else { $l.Key }
        $checklist = if ($hit -and $hit.PSObject.Properties['Checklist']) { [string[]]@($hit.Checklist) } else { [string[]]@() }
        $folderPath = if ($hit -and $hit.PSObject.Properties['FolderPath']) { [string]$hit.FolderPath } else { '' }
        [pscustomobject]@{ Link = $l; Source = $src; State = $state; Title = $title; Sub = $(if ($hit) { [string]$hit.Sub } else { '' }); Detail = $(if ($hit) { [string]$hit.Detail } else { '' }); Reason = [string]$failed[$l.Page]
            Checklist = $checklist; FolderPath = $folderPath }
    }
}

# 연결된 체크리스트 항목들의 해당 회차(날짜) 진행 집계. 오류 시 빈 요약으로 돌려 목록 그리기를 막지 않는다.
function Get-WtScheduleChecklistSummary([string]$TargetKind, [string]$TargetId, [string]$Date, [object[]]$LinkRows) {
    $empty = [pscustomobject]@{ Done = 0; Total = 0; AllDone = $false; Text = ''; Tip = '' }
    if (-not $TargetId -or -not $Date) { return $empty }
    $checkRows = @($LinkRows | Where-Object { $_ -and $_.State -eq 'ok' -and @($_.Checklist).Count -gt 0 })
    if (-not $checkRows.Count) { return $empty }
    $doneSum = 0; $totalSum = 0
    $tips = [Collections.Generic.List[string]]::new()
    try {
        foreach ($r in $checkRows) {
            $keys = @(Get-WtChecklistItemKeys ([string[]]@($r.Checklist)))
            $set = Get-WtScheduleChecklistState -TargetKind $TargetKind -TargetId $TargetId -Date $Date -SourcePage $r.Link.Page -SourceKey $r.Link.Key
            $done = 0
            foreach ($k in $keys) { if ($set.Contains($k)) { $done++ } }
            $doneSum += $done; $totalSum += $keys.Count
            $tips.Add("$($r.Title) · $done / $($keys.Count) 완료")
        }
    } catch { return $empty }
    if ($totalSum -lt 1) { return $empty }
    [pscustomobject]@{ Done = $doneSum; Total = $totalSum; AllDone = ($doneSum -eq $totalSum)
        Text = "✓ $doneSum/$totalSum"; Tip = ($tips.ToArray() -join [Environment]::NewLine) }
}

function New-WtScheduleChecklistBadge([string]$TargetKind, [string]$TargetId, [string]$Date, [object[]]$LinkRows, [string]$RowKey = '') {
    $summary = Get-WtScheduleChecklistSummary $TargetKind $TargetId $Date $LinkRows
    if ($summary.Total -lt 1) { return $null }
    $badge = [Windows.Controls.Border]::new()
    Set-WtStyle $badge $(if ($summary.AllDone) { 'Checklist.RowBadgeDone' } else { 'Checklist.RowBadge' })
    $text = New-WtText $summary.Text $(if ($summary.AllDone) { 'Checklist.RowBadgeTextDone' } else { 'Checklist.RowBadgeText' })
    $badge.Child = $text
    $badge.ToolTip = $summary.Tip
    [Windows.Automation.AutomationProperties]::SetName($badge, "체크리스트 $($summary.Done) / $($summary.Total) 완료")
    if ($RowKey) { [Windows.Automation.AutomationProperties]::SetAutomationId($badge, "Schedule-RowChecklist-$RowKey") }
    $badge
}

# 관련 항목 단추에 쓸 글: 이름(화면 읽기) · 툴팁(제목을 줄마다). 출처가 하나면 그 이름(「관련 메모 3개 열기」)
function Get-WtScheduleLinkText([object[]]$Rows) {
    $kinds = @($Rows | ForEach-Object { if ($_.Source) { $_.Source.Name } } | Select-Object -Unique)
    $what = if ($kinds.Count -eq 1) { "관련 $($kinds[0])" } else { '관련 항목' }
    @{ What = $what; Name = "$what $(@($Rows).Count)개 열기"; Tip = (@($Rows | ForEach-Object Title) -join [Environment]::NewLine) }
}

# 일정 · 루틴 줄 끝의 관련 메모 단추(아이콘 12 + 숫자). 지운 항목 · 꺼진 탭은 세지 않는다. 없으면 $null.
# 누르면 그 항목을 모달로 연다(하나면 바로, 여럿이면 고르는 창). 줄의 원래 동작(폼 열기 · 루틴 체크)과 따로다
function Add-WtScheduleRowLinks($Row,[object[]]$Links,[string]$Kind,[string]$Id,[datetime]$Date,[string]$Key) {
    if (!$Links.Count) { return }
    $resolved=@(Get-WtScheduleLinkRows $Links | Where-Object State -EQ 'ok')
    if (!$resolved.Count) { return }
    $count=New-WtScheduleLinkCount $Links $resolved
    $badge=New-WtScheduleChecklistBadge $Kind $Id (ConvertTo-WtDateText $Date) $resolved $Key
    foreach ($part in $count,$badge) {
        if (!$part) { continue }
        [Windows.Controls.DockPanel]::SetDock($part,'Right')
        [void]$Row.Children.Add($part)
    }
}

function New-WtScheduleLinkCount([object[]]$Links, [object[]]$ResolvedRows = $null) {
    if (-not @($Links).Count) { return $null }
    $rows = if ($null -ne $ResolvedRows) { @($ResolvedRows) } else { @(Get-WtScheduleLinkRows $Links | Where-Object State -EQ 'ok') }
    if (-not $rows.Count) { return $null }
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Schedule.LinkCount'
    $content = New-WtStack Horizontal
    [void]$content.Children.Add((New-WtText ([string][char]$(if ($rows[0].Source.Icon) { $rows[0].Source.Icon } else { 0xE70B })) 'Schedule.LinkCountIcon'))
    $count = New-WtText ([string]$rows.Count) 'Schedule.LinkCountText'; [void]$content.Children.Add($count)
    $button.Content = $content
    $text = Get-WtScheduleLinkText $rows
    $button.ToolTip = $text.Tip
    [Windows.Automation.AutomationProperties]::SetName($button, $text.Name)
    $button.Tag = @{ Links = @($Links); Count = $count }
    $button.Add_Click({
            param($s, $e)
            $e.Handled = $true
            Open-WtScheduleLinks $s.Tag.Links
            # 모달에서 제목을 바꿨을 수 있다: 이 단추의 숫자 · 이름 · 툴팁을 지금 값으로
            $now = @(Get-WtScheduleLinkRows $s.Tag.Links | Where-Object State -EQ 'ok')
            $s.Tag.Count.Text = [string]$now.Count
            $label = Get-WtScheduleLinkText $now
            $s.ToolTip = $label.Tip; [Windows.Automation.AutomationProperties]::SetName($s, $label.Name)
        })
    $button
}

# 관련 항목을 모달로 연다. 하나면 바로, 여럿이면 고르는 창(코어 Read-WtListChoice)에서 고른 것. 닫으면 일정 화면으로 돌아온다
function Open-WtScheduleLinks([object[]]$Links) {
    try {
        $rows = @(Get-WtScheduleLinkRows $Links | Where-Object State -EQ 'ok')
        if (-not $rows.Count) { return }
        $row = $rows[0]
        if ($rows.Count -gt 1) {
            $text = Get-WtScheduleLinkText $rows
            $row = Read-WtListChoice "$($text.What) $($rows.Count)" @($rows | ForEach-Object { @{ Title = $_.Title; Sub = $(if ($_.Detail) { $_.Detail } else { $_.Sub }); Value = $_ } }) '열기' $text.What
            if (-not $row) { return }
        }
        [void](& $row.Source.Edit $row.Link.Key $false)
    } catch { Show-WtError $_ '관련 항목 열기' }
    Update-WtScheduleLinkViews
}

# 관련 항목이 바뀌었을 수 있을 때(모달을 닫은 뒤 · 붙이고 뺀 뒤): 표 · 루틴 보기의 메모 수와 툴팁을 다시 쓴다. 스크롤 자리와 고른 줄은 그대로 둔다
function Update-WtScheduleLinkViews {
    $v = $script:view
    if (-not $v) { return }
    $list = if ($script:viewMode -cin 'due', 'table') { $v.TableList } elseif ($script:viewMode -ceq 'routines') { $v.RoutineList } else { $null }
    if (-not $list -or -not $list.IsVisible) { return }
    try {
        $scroller = Get-WtVisualChild $list ([Windows.Controls.ScrollViewer])
        $offset = if ($scroller) { $scroller.VerticalOffset } else { 0 }
        $selected = if ($list.SelectedItem) { [string]$(if ($script:viewMode -ceq 'routines') { $list.SelectedItem.Id } else { $list.SelectedItem.Key }) } else { '' }
        if ($script:viewMode -ceq 'routines') { Update-WtScheduleRoutineView } else { Update-WtScheduleTable }
        if ($selected) {
            $again = @($list.ItemsSource | Where-Object { [string]$(if ($script:viewMode -ceq 'routines') { $_.Id } else { $_.Key }) -ceq $selected } | Select-Object -First 1)
            if ($again.Count) { $script:tableUpdating = $true; try { $list.SelectedItem = $again[0] } finally { $script:tableUpdating = $false } }
        }
        if ($scroller) { $list.UpdateLayout(); $scroller.ScrollToVerticalOffset($offset) }
    } catch { }
}
function Set-WtScheduleLinkError([string]$Message) {
    $f = $script:form; if (-not $f -or -not $f.LinkError) { return }
    $f.LinkError.Text = $Message; $f.LinkError.Visibility = if ($Message) { 'Visible' } else { 'Collapsed' }
}

# 폼 사이드바 반복 재활용 체크리스트 블록(연결된 관련 항목 중 Checklist가 있는 항목마다 표시).
# 원본 메모는 절대 수정하지 않고 schedule-checklist-log.json에 회차(날짜)별로 저장한다.
function Update-WtScheduleChecklistBlockUi($Block) {
    $done = 0
    foreach ($k in $Block.ItemKeys) { if ($Block.CheckedSet.Contains($k)) { $done++ } }
    $total = $Block.Total
    $allDone = $total -gt 0 -and $done -eq $total
    $Block.BadgeText.Text = "$done / $total 완료"
    Set-WtStyle $Block.Badge $(if ($allDone) { 'Checklist.ProgressBadgeDone' } else { 'Checklist.ProgressBadge' })
    Set-WtStyle $Block.BadgeText $(if ($allDone) { 'Checklist.ProgressTextDone' } else { 'Checklist.ProgressText' })
    $Block.ResetBtn.IsEnabled = (-not $Block.HasLogError) -and ($done -gt 0)
    $Block.ResetBtn.ToolTip = if ($Block.HasLogError) { '체크리스트 기록을 읽지 못했습니다.' } elseif ($done -gt 0) { '이 회차의 체크를 모두 해제합니다.' } else { '체크한 항목이 없습니다.' }
    $Block.FillBar.Visibility = if ($done -gt 0) { 'Visible' } else { 'Collapsed' }
    Set-WtStyle $Block.FillBar $(if ($allDone) { 'Checklist.BarFillDone' } else { 'Checklist.BarFill' })
    $Block.FillCol.Width = [Windows.GridLength]::new([double]$done, [Windows.GridUnitType]::Star)
    $Block.RestCol.Width = [Windows.GridLength]::new([double][Math]::Max(0, $total - $done), [Windows.GridUnitType]::Star)
}

function Invoke-WtScheduleChecklistToggle($CheckBox) {
    $ctx = $CheckBox.Tag
    if (-not $ctx -or $ctx.Block.Updating) { return }
    $block = $ctx.Block
    $checked = [bool]$CheckBox.IsChecked
    $block.ErrorText.Visibility = 'Collapsed'
    try {
        $result = Set-WtScheduleChecklistItem -TargetKind $block.TargetKind -TargetId $block.TargetId -Date $block.Date -SourcePage $block.SourcePage -SourceKey $block.SourceKey -ItemKey $ctx.ItemKey -Checked $checked
        if (-not $result.Success) { throw $result.Reason }
        if ($checked) { [void]$block.CheckedSet.Add($ctx.ItemKey) } else { [void]$block.CheckedSet.Remove($ctx.ItemKey) }
        Update-WtScheduleChecklistBlockUi $block
        Update-WtScheduleLinkViews
    } catch {
        $block.Updating = $true
        try { $CheckBox.IsChecked = -not $checked } finally { $block.Updating = $false }
        $block.ErrorText.Text = $_.Exception.Message
        $block.ErrorText.Visibility = 'Visible'
    }
}

function Invoke-WtScheduleChecklistReset($Block) {
    if (-not $Block -or $Block.Updating) { return }
    $Block.ErrorText.Visibility = 'Collapsed'
    try {
        $result = Reset-WtScheduleChecklist -TargetKind $Block.TargetKind -TargetId $Block.TargetId -Date $Block.Date -SourcePage $Block.SourcePage -SourceKey $Block.SourceKey
        if (-not $result.Success) { throw $result.Reason }
        $Block.CheckedSet.Clear()
        $Block.Updating = $true
        try {
            foreach ($cb in $Block.CheckBoxes) { $cb.IsChecked = $false }
        } finally { $Block.Updating = $false }
        Update-WtScheduleChecklistBlockUi $Block
        Update-WtScheduleLinkViews
    } catch {
        $Block.ErrorText.Text = $_.Exception.Message
        $Block.ErrorText.Visibility = 'Visible'
    }
}

function Update-WtScheduleChecklists([object[]]$Rows) {
    $f = $script:form; if (-not $f -or -not $f.ChecklistBox) { return }
    $hostBox = $f.ChecklistBox; $hostBox.Children.Clear()
    $checkRows = if ($f.Id) { @($Rows | Where-Object { $_ -and $_.State -eq 'ok' -and @($_.Checklist).Count -gt 0 }) } else { @() }
    if (-not $checkRows.Count) { $hostBox.Visibility = 'Collapsed'; return }
    $hostBox.Visibility = 'Visible'
    $checkDate = if ($f.Kind -eq 'event') {
        if ($f.LinkDate) { $f.LinkDate } elseif ($f.Occurrence) { ConvertTo-WtDateText $f.Occurrence.Original } else { ConvertTo-WtDateText $script:selected }
    } else {
        ConvertTo-WtDateText $script:selected
    }
    for ($bIdx = 0; $bIdx -lt $checkRows.Count; $bIdx++) {
        $row = $checkRows[$bIdx]
        $items = [string[]]@($row.Checklist)
        $itemKeys = @(Get-WtChecklistItemKeys $items)
        $logError = ''
        $checkedSet = $null
        try {
            $checkedSet = Get-WtScheduleChecklistState -TargetKind $f.Kind -TargetId $f.Id -Date $checkDate -SourcePage $row.Link.Page -SourceKey $row.Link.Key
        } catch {
            $logError = $_.Exception.Message
            $checkedSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        }
        $card = [Windows.Controls.Border]::new(); Set-WtStyle $card 'Checklist.Block'
        $stack = New-WtStack
        # 머리줄: 체크리스트 + 진행 배지 + (오른쪽) 초기화. 원본 열기는 출처 상자에 둔다(한 줄에 다 두면 288 사이드바에서 배지가 잘린다)
        $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Checklist.Head'
        $resetBtn = New-WtButton '초기화' Link; Set-WtStyle $resetBtn 'Checklist.ActionLinkMuted'
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($resetBtn, $true)
        [Windows.Automation.AutomationProperties]::SetName($resetBtn, '체크리스트 초기화')
        [Windows.Automation.AutomationProperties]::SetAutomationId($resetBtn, $(if ($bIdx -eq 0) { 'Schedule-ChecklistReset' } else { "Schedule-ChecklistReset-$bIdx" }))
        $openBtn = New-WtButton '원본 열기' Link; Set-WtStyle $openBtn 'Checklist.ActionLink'
        $openBtn.ToolTip = '원본 메모를 열어 항목을 확인하거나 고칩니다.'
        [Windows.Automation.AutomationProperties]::SetName($openBtn, '원본 열기')
        [Windows.Automation.AutomationProperties]::SetAutomationId($openBtn, $(if ($bIdx -eq 0) { 'Schedule-ChecklistOpen' } else { "Schedule-ChecklistOpen-$bIdx" }))
        $openBtn.Tag = $row
        $openBtn.Add_Click({ param($s, $e) Invoke-WtScheduleLinkAction 'edit' $s.Tag })
        $headingText = New-WtText '체크리스트' 'T.Strong'; $headingText.VerticalAlignment = 'Center'
        $badge = [Windows.Controls.Border]::new(); Set-WtStyle $badge 'Checklist.ProgressBadge'
        $badgeText = New-WtText '' 'Checklist.ProgressText'
        [Windows.Automation.AutomationProperties]::SetAutomationId($badgeText, $(if ($bIdx -eq 0) { 'Schedule-ChecklistProgress' } else { "Schedule-ChecklistProgress-$bIdx" }))
        $badge.Child = $badgeText
        $leftHead = New-WtStack Horizontal
        [void]$leftHead.Children.Add($headingText); [void]$leftHead.Children.Add($badge)
        [Windows.Controls.DockPanel]::SetDock($resetBtn, 'Right'); [void]$head.Children.Add($resetBtn); [void]$head.Children.Add($leftHead)
        [void]$stack.Children.Add($head)

        # 출처 상자: 윗줄 폴더 경로 › 제목, 아랫줄 원본 유지 캡션 + (오른쪽) 원본 열기
        $sourceBox = [Windows.Controls.Border]::new(); Set-WtStyle $sourceBox 'Checklist.SourceBox'
        $sourceRow = [Windows.Controls.DockPanel]::new()
        $sourceFoot = [Windows.Controls.DockPanel]::new()
        $keepCaption = New-WtText '원본 유지' 'Checklist.SourceCaption'
        [Windows.Controls.DockPanel]::SetDock($openBtn, 'Right'); [void]$sourceFoot.Children.Add($openBtn); [void]$sourceFoot.Children.Add($keepCaption)
        $sourceGlyph = if ($row.FolderPath) { 0xE8B7 } elseif ($row.Source -and $row.Source.Icon) { $row.Source.Icon } else { 0xE70B }
        $sourceIcon = New-WtText ([string][char]$sourceGlyph) 'Checklist.SourceIcon'
        [Windows.Controls.DockPanel]::SetDock($sourceIcon, 'Left'); [void]$sourceRow.Children.Add($sourceIcon)
        $sourceLabel = if ($row.FolderPath) { "$($row.FolderPath) › $($row.Title)" } else { $row.Title }
        $sourceText = New-WtText $sourceLabel 'Checklist.SourceText'; $sourceText.ToolTip = $sourceLabel
        [void]$sourceRow.Children.Add($sourceText)
        $sourceStack = New-WtStack; [void]$sourceStack.Children.Add($sourceRow); [void]$sourceStack.Children.Add($sourceFoot)
        $sourceBox.Child = $sourceStack
        [void]$stack.Children.Add($sourceBox)

        # 얇은 진행 막대
        $barTrack = [Windows.Controls.Border]::new(); Set-WtStyle $barTrack 'Checklist.BarTrack'
        $barGrid = [Windows.Controls.Grid]::new()
        $fillCol = [Windows.Controls.ColumnDefinition]::new(); $restCol = [Windows.Controls.ColumnDefinition]::new()
        $barGrid.ColumnDefinitions.Add($fillCol); $barGrid.ColumnDefinitions.Add($restCol)
        $fillBar = [Windows.Controls.Border]::new(); Set-WtStyle $fillBar 'Checklist.BarFill'
        [Windows.Controls.Grid]::SetColumn($fillBar, 0); [void]$barGrid.Children.Add($fillBar)
        $barTrack.Child = $barGrid
        [void]$stack.Children.Add($barTrack)

        # 체크박스 목록(체크 시 글자만 B.Text.Tertiary로 흐리게, 시간 표시 없음)
        $checkBoxes = [Collections.Generic.List[object]]::new()
        $errText = New-WtText $logError 'Schedule.Error'
        $errText.Visibility = if ($logError) { 'Visible' } else { 'Collapsed' }
        $blockState = @{
            TargetKind = $f.Kind; TargetId = $f.Id; Date = $checkDate; SourcePage = $row.Link.Page; SourceKey = $row.Link.Key
            Total = $items.Count; ItemKeys = $itemKeys; CheckedSet = $checkedSet; HasLogError = [bool]$logError
            Badge = $badge; BadgeText = $badgeText; ResetBtn = $resetBtn; FillCol = $fillCol; RestCol = $restCol; FillBar = $fillBar
            CheckBoxes = $checkBoxes; ErrorText = $errText; Updating = $false
        }
        $resetBtn.Tag = $blockState
        $resetBtn.Add_Click({ param($s, $e) Invoke-WtScheduleChecklistReset $s.Tag })
        for ($i = 0; $i -lt $items.Count; $i++) {
            $cb = [Windows.Controls.CheckBox]::new(); Set-WtStyle $cb 'Checklist.ItemRow'
            $txt = New-WtText $items[$i] 'Checklist.ItemText'
            $fgBinding = [Windows.Data.Binding]::new('Foreground'); $fgBinding.Source = $cb
            [void]$txt.SetBinding([Windows.Controls.TextBlock]::ForegroundProperty, $fgBinding)
            $cb.Content = $txt
            $cb.IsChecked = $checkedSet.Contains($itemKeys[$i])
            $cb.IsEnabled = -not $logError
            if ($logError) { $cb.ToolTip = '체크리스트 기록을 읽지 못했습니다.'; [Windows.Controls.ToolTipService]::SetShowOnDisabled($cb, $true) }
            [Windows.Automation.AutomationProperties]::SetName($cb, $items[$i])
            [Windows.Automation.AutomationProperties]::SetAutomationId($cb, $(if ($bIdx -eq 0) { "Schedule-ChecklistItem-$i" } else { "Schedule-ChecklistItem-$bIdx-$i" }))
            $cb.Tag = @{ Block = $blockState; ItemKey = $itemKeys[$i] }
            $cb.Add_Checked({ param($s, $e) Invoke-WtScheduleChecklistToggle $s })
            $cb.Add_Unchecked({ param($s, $e) Invoke-WtScheduleChecklistToggle $s })
            $checkBoxes.Add($cb)
            [void]$stack.Children.Add($cb)
        }
        [void]$stack.Children.Add($errText)
        Update-WtScheduleChecklistBlockUi $blockState
        $card.Child = $stack
        [void]$hostBox.Children.Add($card)
    }
}

# 폼 맨 아래 「관련 메모 n」: 줄(누르면 모달로 열기) · 우클릭 · [새 메모 ⌄] · [기존 메모]. 붙이기 · 빼기 · 모달을 닫은 뒤에 이 함수로 다시 그린다
function Update-WtScheduleLinks {
    $f = $script:form; if (-not $f -or -not $f.LinkBox) { return }
    $box = $f.LinkBox; $box.Children.Clear()
    $sources = @(Get-WtRelatedSource)
    if (-not $sources.Count) {
        if ($f.ChecklistBox) { $f.ChecklistBox.Children.Clear(); $f.ChecklistBox.Visibility = 'Collapsed' }
        $box.Visibility = 'Collapsed'; return
    }
    $box.Visibility = 'Visible'
    $links = @(); $readError = ''
    if ($f.Id) { try { $links = @(Get-WtScheduleItemLinks $f.Id $f.LinkDate) } catch { $readError = $_.Exception.Message } }
    $rows = @(Get-WtScheduleLinkRows $links)
    Update-WtScheduleChecklists $rows
    $label = if ($sources.Count -eq 1) { "관련 $($sources[0].Name)" } else { '관련 항목' }
    $head = New-WtText $label 'Schedule.LinkHead'
    $count = [Windows.Documents.Run]::new("  $(@($rows | Where-Object State -EQ 'ok').Count)")
    $count.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $head.Inlines.Add($count)
    [void]$box.Children.Add($head)
    foreach ($row in $rows) {
        $button = New-WtButton ''; Set-WtStyle $button 'Schedule.LinkRow'
        $body = [Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Schedule.LinkBody'
        $glyph = if ($row.Source -and $row.Source.Icon) { $row.Source.Icon } else { 0xE70B }
        $icon = New-WtText ([string][char]$glyph) 'Schedule.LinkIcon'; [Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [void]$body.Children.Add($icon)
        $name = if ($row.Source) { $row.Source.Name } else { '항목' }
        $scopeText = switch ($row.State) {
            'off' { '꺼진 탭' }; 'missing' { "지운 $name" }; 'error' { '읽지 못함' }
            default { if ($f.Repeat) { if ($row.Link.Date) { '이 회차' } else { '모든 회차' } } else { '' } }
        }
        $scope = New-WtText $scopeText 'Schedule.LinkScope'; [Windows.Controls.DockPanel]::SetDock($scope, 'Right'); [void]$body.Children.Add($scope)
        $title = New-WtText $row.Title 'Schedule.LinkTitle'; [void]$body.Children.Add($title)
        if ($row.State -ne 'ok') { Set-WtResource $title Foreground 'B.Text.Disabled'; Set-WtResource $icon Foreground 'B.Text.Disabled' }
        $button.Content = $body; $button.Tag = $row
        $button.ToolTip = if ($row.State -eq 'error') { $row.Reason } elseif ($row.Sub) { "$($row.Title)$([Environment]::NewLine)$($row.Sub)" } else { $row.Title }
        [Windows.Automation.AutomationProperties]::SetName($button, "$($row.Title) $scopeText".Trim())
        [Windows.Automation.AutomationProperties]::SetAutomationId($button, "Schedule-Link-$($row.Link.Page)-$($row.Link.Key)")
        $button.Add_Click({ param($s, $e) if ($s.Tag.State -eq 'ok') { Invoke-WtScheduleLinkAction 'edit' $s.Tag } })
        $menu = New-WtHomePinContextMenu
        # if 식으로 받으면 원소 하나짜리 목록이 풀리므로 분기 안에서 대입한다
        if ($row.State -eq 'ok') { $actions = @(@('edit', '열기'), @('open', "$name 탭에서 열기"), '-', @('remove', '연결 빼기')) } else { $actions = @(, @('remove', '연결 빼기')) }
        foreach ($a in $actions) {
            if ($a -is [string]) { [void]$menu.Items.Add([Windows.Controls.Separator]::new()); continue }
            [void]$menu.Items.Add((New-WtMenuItem $a[1] { param($v) Invoke-WtScheduleLinkAction $v.Action $v.Row } @{ Action = $a[0]; Row = $row }))
        }
        $button.ContextMenu = $menu
        [void]$box.Children.Add($button)
    }
    $bar = New-WtStack Horizontal 8; Set-WtStyle $bar 'Schedule.LinkButtons'
    $why = if ($f.Kind -eq 'routine') { '루틴을 먼저 저장하세요.' } else { '일정을 먼저 저장하세요.' }
    foreach ($src in $sources) {
        $templates = @($src.Templates)
        $new = New-WtButton "새 $($src.Name)"
        if ($templates.Count -gt 1) {
            $content = New-WtStack Horizontal; $label = [Windows.Controls.TextBlock]::new(); $label.Text = "새 $($src.Name)"; $label.VerticalAlignment = 'Center'
            [void]$content.Children.Add($label); [void]$content.Children.Add((New-WtText ([string][char]0xE70D) 'Schedule.LinkChevron')); $new.Content = $content
            $menu = New-WtHomePinContextMenu
            foreach ($t in $templates) { [void]$menu.Items.Add((New-WtMenuItem $t.Name { param($v) Invoke-WtScheduleLinkNew $v.Source $v.Template } @{ Source = $src; Template = $t.Id })) }
            $new.ContextMenu = $menu
            $new.Add_Click({ param($s, $e) $s.ContextMenu.PlacementTarget = $s; $s.ContextMenu.Placement = 'Bottom'; $s.ContextMenu.IsOpen = $true })
        } else {
            $new.Tag = @{ Source = $src; Template = $templates[0].Id }
            $new.Add_Click({ param($s, $e) Invoke-WtScheduleLinkNew $s.Tag.Source $s.Tag.Template })
        }
        $pick = New-WtButton "기존 $($src.Name)"; $pick.Tag = $src; $pick.ToolTip = "있는 $($src.Name) 가운데 골라 붙입니다."
        $pick.Add_Click({ param($s, $e) Invoke-WtScheduleLinkPick $s.Tag })
        foreach ($b in $new, $pick) {
            [Windows.Automation.AutomationProperties]::SetName($b, $(if ($b -eq $new) { "새 $($src.Name)" } else { "기존 $($src.Name)" }))
            [Windows.Automation.AutomationProperties]::SetAutomationId($b, "Schedule-Link$(if ($b -eq $new) { 'New' } else { 'Pick' })-$($src.Page)")
            if (-not $f.Id) { $b.IsEnabled = $false; $b.ToolTip = $why; [Windows.Controls.ToolTipService]::SetShowOnDisabled($b, $true) }
            [void](Add-WtChild $bar $b)
        }
    }
    [void]$box.Children.Add($bar)
    $f.LinkError = New-WtText '' 'Schedule.Error'; $f.LinkError.Visibility = 'Collapsed'; [void]$box.Children.Add($f.LinkError)
    if ($readError) { Set-WtScheduleLinkError $readError }
}

# 붙이기 · 빼기는 바로 저장하고 폼의 핸들을 새 핸들로 바꾼다(폼 [저장]이 낡은 핸들로 거부되지 않게, 설계 13.3).
# 다시 그리면서 파일을 다시 읽으면 그 전 핸들은 낡으므로(1.9) 다시 그린 뒤의 핸들을 받는다
function Set-WtScheduleLinkResult($Result) {
    if (-not $Result.Success) { throw $Result.Reason }
    $script:form.Store = $Result.Store
    Update-WtScheduleLinks
    $data = Get-WtScheduleData
    if (-not $data.Error) { $script:form.Store = $data.Store }
    Update-WtScheduleLinkViews
}

# 모달을 닫은 뒤: 폼의 관련 항목 줄(바뀐 제목 · 지운 표시)을 다시 그리고 누른 줄에 포커스를 돌려준다. 표 · 루틴 보기의 수 · 툴팁도 맞춘다
function Update-WtScheduleLinksAfterEdit([string]$Page, [string]$Key) {
    $f = $script:form
    if ($f -and $f.LinkBox) {
        Update-WtScheduleLinks
        $data = Get-WtScheduleData
        if (-not $data.Error) { $f.Store = $data.Store }
        $script:linkFocus = "Schedule-Link-$Page-$Key"
        # 다시 그린 줄은 아직 화면에 붙기 전이라 Focus()가 듣지 않는다. 배치가 끝난 뒤(입력 차례)에 둔다
        [void]$f.LinkBox.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{
                $ff = $script:form; $id = $script:linkFocus; $script:linkFocus = $null
                if (-not $ff -or -not $ff.LinkBox -or -not $id) { return }
                foreach ($child in @($ff.LinkBox.Children)) {
                    if ($child -is [Windows.Controls.Button] -and [Windows.Automation.AutomationProperties]::GetAutomationId($child) -ceq $id) { [void]$child.Focus(); break }
                }
            })
    }
    Update-WtScheduleLinkViews
}
function Invoke-WtScheduleLinkNew($Source, [string]$Template) {
    $f = $script:form; if (-not $f -or -not $f.Id) { return }
    try {
        $subject = $f.Fields.title.Text.Trim(); if (-not $subject) { $subject = $f.LinkSubject }
        $day = if ($f.LinkDate) { ConvertFrom-WtDateText $f.LinkDate } else { $script:selected }
        $seed = @{ Template = $Template; Title = "$($day.ToString('MM-dd', $script:inv)) $subject"; Subject = $subject }
        $key = [string](@(& $Source.New $seed) | Select-Object -Last 1)
        if (-not $key) { throw "새 $($Source.Name)을(를) 만들지 못했습니다." }
        Set-WtScheduleLinkResult (Add-WtScheduleLink -Store (Get-WtScheduleData).Store -Id $f.Id -Page $Source.Page -Key $key -Date $f.LinkDate)
        # 그 탭으로 넘어가지 않고 이 자리에서 모달로 열어 바로 쓴다. 닫으면 폼의 줄 제목을 다시 쓴다
        [void](& $Source.Edit $key $true)
        Update-WtScheduleLinksAfterEdit $Source.Page $key
    } catch { Set-WtScheduleLinkError $_.Exception.Message }
}
function Invoke-WtScheduleLinkPick($Source) {
    $f = $script:form; if (-not $f -or -not $f.Id) { return }
    try {
        $existing = [string[]]@(Get-WtScheduleItemLinks $f.Id $f.LinkDate | Where-Object Page -CEQ $Source.Page | ForEach-Object Key)
        $key = [string](@(& $Source.Pick $existing) | Select-Object -Last 1)
        if (-not $key) { return }
        Set-WtScheduleLinkResult (Add-WtScheduleLink -Store (Get-WtScheduleData).Store -Id $f.Id -Page $Source.Page -Key $key)
    } catch { Set-WtScheduleLinkError $_.Exception.Message }
}
function Invoke-WtScheduleLinkAction([string]$Action, $Row) {
    $f = $script:form
    try {
        switch ($Action) {
            'edit' { [void](& $Row.Source.Edit $Row.Link.Key $false); Update-WtScheduleLinksAfterEdit $Row.Link.Page $Row.Link.Key }
            'open' { Open-WtPage -Id $Row.Source.Page -Args @{ Key = $Row.Link.Key } }
            'remove' {
                if (-not $f -or -not $f.Id) { return }
                Set-WtScheduleLinkResult (Remove-WtScheduleLink -Store (Get-WtScheduleData).Store -Id $f.Id -Page $Row.Link.Page -Key $Row.Link.Key -Date $Row.Link.Date)
            }
        }
    } catch { Set-WtScheduleLinkError $_.Exception.Message }
}

function Show-WtScheduleForm([ValidateSet('event', 'routine')][string]$Kind, $Occurrence, [string]$Id) {
    # 다른 폼으로 바꾸기 전에 지금 폼의 고친 내용을 묻는다(새로 만들기 · 표 · 루틴 보기 · 다른 탭에서 열기)
    if (-not (Confirm-WtScheduleFormLeave)) { return }
    $store = (Get-WtScheduleData).Store; $entry = $null
    if ($Kind -eq 'routine' -and $Id) { $entry = @($store.Items | Where-Object id -CEQ $Id)[0] }
    if ($Occurrence) { $Id = $Occurrence.Entry.Id }
    $body = [Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Schedule.SideBody'
    $buttons = [Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($buttons, 'Bottom')
    $delete = New-WtButton '삭제' -Kind Danger; $delete.Visibility = if ($Id) { 'Visible' } else { 'Collapsed' }; [void]$buttons.Children.Add($delete)
    $actions = New-WtStack Horizontal 8; $actions.HorizontalAlignment = 'Right'
    $save = New-WtButton '저장' Primary; $cancel = New-WtButton '취소'
    [void](Add-WtChild $actions $save); [void](Add-WtChild $actions $cancel); [void]$buttons.Children.Add($actions); [void]$body.Children.Add($buttons)
    Set-WtStyle $buttons 'Schedule.FormButtons'   # 단추 줄은 칸 스크롤 영역과 12 띄운다(디자인 8절 일정)
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $col = New-WtStack; Set-WtStyle $col 'Schedule.Form'; $scroll.Content = $col; [void]$body.Children.Add($scroll)
    $script:form = @{ Kind = $Kind; Id = $Id; Occurrence = $Occurrence; Store = $store; Fields = @{}; Errors = @{}; Rows = @{}; Panel = $col; Save = $save }
    Add-WtScheduleField title '제목' (New-WtScheduleInput $(if ($Occurrence) { $Occurrence.Title } elseif ($entry) { $entry.title } else { '' }))
    if ($Kind -eq 'event') {
        $date = if ($Occurrence) { $Occurrence.Start.Date } else { $script:selected }
        # 끝 날짜: 하루 종일은 마지막 날, 시각 있는 일정은 끝 시각의 날짜(밤을 넘기면 다음 날)
        $endDate = if (-not $Occurrence) { $date } elseif ($Occurrence.AllDay) { $Occurrence.LastDay } else { $Occurrence.End.Date }
        Add-WtScheduleRange date endDate '날짜' (ConvertTo-WtDateText $date) (ConvertTo-WtDateText $endDate) '시작 날짜' '끝 날짜'
        Add-WtScheduleField allDay '' (New-WtScheduleCheck '하루 종일' ($Occurrence -and $Occurrence.AllDay))
        Add-WtScheduleRange start end '시각' $(if ($Occurrence -and -not $Occurrence.AllDay) { $Occurrence.Start.ToString('HH:mm', $script:inv) } else { (Get-WtWorkHours)['work.start'] }) $(if ($Occurrence -and -not $Occurrence.AllDay -and $Occurrence.End -gt $Occurrence.Start) { $Occurrence.End.ToString('HH:mm', $script:inv) } else { '' }) '시작 시각' '끝 시각'
        $repeat = if ($Occurrence) { Get-WtRepeatLabel $Occurrence.Entry.Repeat } else { '없음' }; if (-not $repeat) { $repeat = '없음' }
        $repeatOptions = @('없음', '매일', '매주', '격주', '매월'); if ($repeat -notin $repeatOptions) { $repeatOptions += $repeat }
        Add-WtScheduleField repeat '반복' (New-WtScheduleCombo $repeatOptions $repeat)
        Add-WtScheduleField until '끝나는 날' (New-WtScheduleInput $(if ($Occurrence -and $Occurrence.Entry.Repeat.Until) { ConvertTo-WtDateText $Occurrence.Entry.Repeat.Until } else { '' }))
        # 새 일정은 설정 「새 일정 기본 알람」, 기존 일정은 저장된 첫 알람(없으면 없음)
        $alarm = if (-not $Occurrence) { Get-WtScheduleDefaultAlarmText } elseif (@($Occurrence.Alarms).Count) { Format-WtAlarm $Occurrence.Alarms[0] } else { '없음' }
        $alarmOptions = @($script:alarmChoices.Keys); if ($alarm -notin $alarmOptions) { $alarmOptions += $alarm }
        Add-WtScheduleField alarm '알람' (New-WtScheduleCombo $alarmOptions $alarm)
        Add-WtScheduleAlarmMore $Occurrence
        # 태그(설계 14.1): 계열 전체의 칸. 쉼표 · 공백으로 나누고 #은 없어도 된다
        Add-WtScheduleField tags '태그' (New-WtScheduleInput $(if ($Occurrence) { @($Occurrence.Entry.Tags) -join ', ' } else { '' }))
        $script:form.Fields.tags.ToolTip = '쉼표로 나눠 씁니다. 예: 점검, 작업'
        $script:form.Fields.allDay.Add_Click({ Update-WtScheduleFormFields }); $script:form.Fields.repeat.Add_SelectionChanged({ Update-WtScheduleFormFields })
        foreach ($key in 'date', 'endDate') { $script:form.Fields[$key].Add_TextChanged({ Update-WtScheduleFormFields }) }
    } else {
        $freq = if ($entry) { switch ($entry.routine.freq) { daily { '매일' }; weekly { '요일' }; hourly { '시간마다' } } } else { '매일' }
        Add-WtScheduleField freq '주기' (New-WtScheduleCombo @('매일', '요일', '시간마다') $freq)
        # 요일: 누르는 네모 단추 7개를 한 줄에(체크 상자 + 글자는 옆 패널 폭에서 겹쳤다, 2026-12-06). 고른 날은 강조색으로 채운다
        $week = [Windows.Controls.Primitives.UniformGrid]::new(); Set-WtStyle $week 'Schedule.DayRow'; $dayNames = @('월', '화', '수', '목', '금', '토', '일')
        for ($i = 1; $i -le 7; $i++) {
            $dayButton = [Windows.Controls.Primitives.ToggleButton]::new(); Set-WtStyle $dayButton 'Schedule.DayToggle'
            $dayButton.Content = $dayNames[$i - 1]; $dayButton.IsChecked = [bool]($entry -and $i -in @($entry.routine.days)); $dayButton.Tag = $i
            $dayButton.ToolTip = "$($dayNames[$i - 1])요일"
            [Windows.Automation.AutomationProperties]::SetName($dayButton, $dayNames[$i - 1])
            [Windows.Automation.AutomationProperties]::SetAutomationId($dayButton, "Schedule-day-$i"); [void]$week.Children.Add($dayButton)
        }
        Add-WtScheduleField days '요일' $week
        # 시각(설계 14.2): 매일 · 요일 루틴의 선택 칸. 비우면 시각 없음
        Add-WtScheduleField time '시각' (New-WtScheduleInput $(if ($entry -and [string]$entry.routine.freq -cne 'hourly' -and $entry.routine.time) { [string]$entry.routine.time } else { '' }))
        $script:form.Fields.time.ToolTip = '비워 두면 시각 없이 그날의 루틴입니다. 예: 09:00'
        Add-WtScheduleField every '간격 시간' (New-WtScheduleInput $(if ($entry -and $entry.routine.freq -eq 'hourly') { [string]$entry.routine.every } else { '2' }))
        Add-WtScheduleField start '시작' (New-WtScheduleInput $(if ($entry -and $entry.routine.freq -eq 'hourly') { $entry.routine.from } else { (Get-WtWorkHours)['work.start'] }))
        Add-WtScheduleField end '끝 시각' (New-WtScheduleInput $(if ($entry -and $entry.routine.freq -eq 'hourly') { $entry.routine.to } else { (Get-WtWorkHours)['work.end'] }))
        Add-WtScheduleField workdays '' (New-WtScheduleCheck '근무 요일만' ($entry -and $entry.routine.workdaysOnly))
        $script:form.Fields.workdays.ToolTip = '체크하면 근무 요일(설정 → 업무시간)이 아닌 날을 뺍니다. 휴무일 · 휴가에는 늘 빠집니다.'
        $script:form.Fields.freq.Add_SelectionChanged({ Update-WtScheduleFormFields })
    }
    $f0 = $script:form
    $f0.LinkDate = if ($Kind -eq 'event' -and $Occurrence) { ConvertTo-WtDateText $Occurrence.Original } else { $null }
    $f0.Repeat = [bool]($Kind -eq 'event' -and $Occurrence -and $Occurrence.Entry.Repeat)
    $f0.LinkSubject = if ($Occurrence) { [string]$Occurrence.Title } elseif ($entry) { [string]$entry.title } else { '' }
    $f0.ChecklistBox = New-WtStack; Set-WtStyle $f0.ChecklistBox 'Checklist.Section'; $f0.ChecklistBox.Visibility = 'Collapsed'; [void]$col.Children.Add($f0.ChecklistBox)
    $f0.LinkBox = New-WtStack; Set-WtStyle $f0.LinkBox 'Schedule.LinkSection'; [void]$col.Children.Add($f0.LinkBox)
    Update-WtScheduleLinks
    # [취소]는 고친 내용을 버리는 단추라 묻지 않는다
    $save.Add_Click({ Save-WtScheduleForm }); $cancel.Add_Click({ Show-WtScheduleDay }); $delete.Add_Click({ Remove-WtScheduleForm })
    # 11-24 실사용: 한 줄 칸 Enter · 폼 어디서든 Ctrl+S도 [저장]. 시각 칸은 0900 · 9:00 · 9도 받아 떠날 때 09:00으로 보인다(core\Ui)
    Register-WtFormSaveKeys $body { Save-WtScheduleForm }
    foreach ($key in $script:timeKeys) { if ($script:form.Fields[$key]) { Register-WtTimeInput $script:form.Fields[$key] } }
    Update-WtScheduleFormFields; $script:detail.Content = $body
    $script:form.Initial = Get-WtScheduleFormState   # 떠날 때 이 값과 다르면 묻는다
    if ($script:side.Rail.Visibility -eq 'Visible') { $script:side.Open.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
    # 제목 칸에 커서를 둔다. 지금은 칸이 아직 화면에 붙기 전이라 Focus()가 듣지 않고, + 메뉴로 열면 메뉴가 닫히며 포커스를 + 단추로 돌려준다.
    # 그래서 배치가 끝난 뒤(입력 차례)에 둔다. 그사이 다른 폼으로 바뀌었으면 그 폼의 제목 칸이다
    [void]$script:detail.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{
            $f = $script:form
            if ($f -and $f.Fields.title.IsVisible -and -not $f.Fields.title.IsKeyboardFocusWithin) { [void]$f.Fields.title.Focus() }
        })
}

# ---- 폼을 떠날 때 묻기 (11-22 실사용 보고 2)
# 폼을 닫는 길(다른 날짜 · 여러 날 막대 · 달 고르기 「오늘」 · 표 ‹오늘› · 새로 만들기 · 표 · 루틴 줄 · 다른 탭에서 열기)은
# 떠나기 전에 Confirm-WtScheduleFormLeave를 부른다. 보기 전환 · 달 이동 · 사이드바 접기 · 탭 이동은 폼을 그대로 두므로 묻지 않는다.
# 앱을 끝낼 때는 셸이 등록(-ConfirmExit)을 통해 같은 함수를 부른다(취소 · 저장 실패면 끝내지 않음)

# 폼 칸의 지금 값(core Get-WtFormState, 근태 폼과 같음). 열 때 값과 비교해 고친 것이 있는지 본다. 관련 메모는 붙이고 빼는 즉시 저장되므로 넣지 않는다
function Get-WtScheduleFormState {
    $f = $script:form; if (-not $f) { return '' }
    Get-WtFormState $f.Fields
}
function Test-WtScheduleFormDirty {
    $f = $script:form
    [bool]($f -and $null -ne $f.Initial -and (Get-WtScheduleFormState) -cne $f.Initial)
}

# 폼을 닫아도 되면 $true. 고친 것이 없으면 묻지 않는다.
# [저장]: 저장이 끝났을 때만 떠난다(틀린 칸이 있거나 반복 일정의 「이 회차만 · 이후 모두」를 고르는 중이면 폼에 남는다).
# [저장 안 함]: 고친 내용을 버리고 떠난다. [취소] · Esc: 폼과 고친 내용을 그대로 두고, 부른 동작을 하지 않는다
function Confirm-WtScheduleFormLeave {
    if (-not (Test-WtScheduleFormDirty)) { return $true }
    $f = $script:form
    $kindName = if ($f.Kind -eq 'routine') { '루틴' } else { '일정' }
    $original = if ($f.Occurrence) { [string]$f.Occurrence.Title } elseif ($f.Id) { [string]$f.LinkSubject } else { '' }
    # 한글 앞의 변수는 ${}로 감싼다(PowerShell은 한글도 변수 이름에 넣는다)
    $text = if ($f.Id -and $original) { "「$original」 ${kindName}에서 고친 내용이 저장되지 않았습니다." } else { "새 ${kindName}에 쓴 내용이 저장되지 않았습니다." }
    switch (Read-WtSaveChoice $text) {
        'save' { Save-WtScheduleForm; return $null -eq $script:form }
        # 부른 동작이 오른쪽을 다시 그리지 않고 끝나도(열 일정을 못 찾음 등) 버린 폼이 남아 보이지 않게 그날 목록으로 돌린다
        'discard' { Show-WtScheduleDay; return $true }
        default { return $false }
    }
}
function Update-WtScheduleFormFields {
    if (-not $script:form) { return }; $f = $script:form
    if ($f.Kind -eq 'event') {
        # 끝 날짜가 시작보다 뒤면 하루 종일로 고정한다. 밤을 넘는 시각 일정은 새로 만들지 않는다(근태 업무외로 적음, 설계 9.x).
        # 예전에 저장된 밤 넘김 일정은 그대로 열고 고칠 수 있다(시각을 바꾸지 않으면 저장된다)
        $from = ConvertFrom-WtDateText $f.Fields.date.Text; $to = ConvertFrom-WtDateText $f.Fields.endDate.Text
        $legacy = $f.Occurrence -and -not $f.Occurrence.AllDay -and $f.Occurrence.End.Date -gt $f.Occurrence.Start.Date
        if ($from -and $to -and $to -gt $from -and -not $legacy) {
            $f.Fields.allDay.IsChecked = $true; $f.Fields.allDay.IsEnabled = $false
            $f.Fields.allDay.ToolTip = '여러 날 일정은 하루 종일로 저장합니다. 밤을 넘는 작업은 근태의 업무외로 적으세요.'
            [Windows.Controls.ToolTipService]::SetShowOnDisabled($f.Fields.allDay, $true)
        } else { $f.Fields.allDay.IsEnabled = $true; $f.Fields.allDay.ToolTip = $null }
        foreach ($key in 'start', 'end') { $f.Fields[$key].IsEnabled = -not $f.Fields.allDay.IsChecked }
        $f.Rows.until.Visibility = if ($f.Fields.repeat.SelectedItem -ne '없음') { 'Visible' } else { 'Collapsed' }
        if ($f.AlarmMore) {
            # 알람이 없음이면 알람 자세히를 접고 끈다(이유는 툴팁). 기준 시각은 하루 종일 일정만
            $none = [string]$f.Fields.alarm.SelectedItem -ceq '없음'
            if ($none -and $f.AlarmMore.Open) { Switch-WtScheduleAlarmMore }
            $f.AlarmMore.Toggle.IsEnabled = -not $none
            $f.AlarmMore.Toggle.ToolTip = if ($none) { '알람을 고르면 바꿀 수 있습니다.' } else { $null }
            $f.Rows.alarmDayAt.Visibility = if ($f.Fields.allDay.IsChecked) { 'Visible' } else { 'Collapsed' }
            Update-WtScheduleAlarmSummary
        }
    } else {
        $f.Rows.days.Visibility = if ($f.Fields.freq.SelectedItem -eq '요일') { 'Visible' } else { 'Collapsed' }
        $f.Rows.time.Visibility = if ($f.Fields.freq.SelectedItem -ne '시간마다') { 'Visible' } else { 'Collapsed' }
        foreach ($key in 'every', 'start', 'end') { $f.Rows[$key].Visibility = if ($f.Fields.freq.SelectedItem -eq '시간마다') { 'Visible' } else { 'Collapsed' } }
    }
}
# 칸 오류: 칸 아래 한 줄 + 글 칸이면 빨간 선 · 오류 아이콘 · 툴팁(근태 · 메모와 같은 공통 표시, core\Ui.psm1 Set-WtInputError).
# 틀린 칸으로 포커스를 옮기고 글 칸은 글 전체를 고른다(11-24 실사용: 저장 단추에 남아 다시 눌러야 했다. 폼은 틀린 칸 하나에서 멈추므로 그 칸이 첫 칸).
# -Notice: 칸 탓이 아닌 알림(저장 실패 등)은 제목 칸 아래 글만 쓰고 칸을 빨갛게 하지 않으며 포커스는 그대로 둔다
function Set-WtScheduleFormError([string]$Key, [string]$Message, [switch]$Notice) {
    $script:form.Errors[$Key].Text = $Message; $script:form.Errors[$Key].Visibility = 'Visible'
    [Windows.Automation.AutomationProperties]::SetHelpText($script:form.Fields[$Key], $Message)
    if (-not $Notice) { Set-WtInputError $script:form.Fields[$Key] $Message; [void](Set-WtInputFocus $script:form.Fields[$Key]) }
}
function Save-WtScheduleForm([string]$Scope) {
    $f = $script:form; if (-not $f) { return }
    foreach ($errorText in $f.Errors.Values) { $errorText.Text = ''; $errorText.Visibility = 'Collapsed' }
    foreach ($field in $f.Fields.Values) { Set-WtInputError $field '' }
    # Enter · Ctrl+S는 칸을 떠나지 않고 저장하므로 시각 칸 모양(0900 → 09:00)을 여기서도 맞춘다
    foreach ($key in $script:timeKeys) { if ($f.Fields[$key]) { Update-WtTimeInput $f.Fields[$key] } }
    $fields = $f.Fields
    if (-not $fields.title.Text.Trim()) { Set-WtScheduleFormError title '제목을 입력하세요.'; return }
    try {
        if ($f.Kind -eq 'event') {
            $date = ConvertFrom-WtDateText $fields.date.Text
            if (-not $date) { Set-WtScheduleFormError date '날짜를 확인하세요.'; return }
            # 끝 날짜를 비우면 시작 날짜와 같다. 끝 날짜가 뒤면 여러 날 일정이다
            $lastDay = if ($fields.endDate.Text.Trim()) { ConvertFrom-WtDateText $fields.endDate.Text } else { $date }
            if (-not $lastDay -or $lastDay -lt $date) { Set-WtScheduleFormError endDate '끝 날짜를 확인하세요. 시작 날짜와 같거나 뒤여야 합니다.'; return }
            $spanDays = ($lastDay - $date).Days
            $endDateText = ConvertTo-WtDateText $lastDay
            $start = $null; $end = $null
            if (-not $fields.allDay.IsChecked) {
                $start = ConvertFrom-WtTimeText $fields.start.Text
                if ($null -eq $start) { Set-WtScheduleFormError start (Get-WtTimeInputHint); return }
                if ($fields.end.Text) {
                    $end = ConvertFrom-WtTimeText $fields.end.Text
                    if ($null -eq $end) { Set-WtScheduleFormError end (Get-WtTimeInputHint); return }
                    if ($spanDays -eq 0 -and $end -lt $start) { Set-WtScheduleFormError end '끝 시각을 확인하세요.'; return }
                } elseif ($spanDays -gt 0) { Set-WtScheduleFormError end '여러 날 일정은 끝 시각을 넣으세요.'; return }
            }
            $repeat = $null
            if ($fields.repeat.SelectedItem -ne '없음') {
                $oldLabel = if ($f.Occurrence) { Get-WtRepeatLabel $f.Occurrence.Entry.Repeat }
                if ($f.Occurrence -and $fields.repeat.SelectedItem -eq $oldLabel) { $repeat = Copy-WtItem $f.Occurrence.Entry.Item.repeat }
                else {
                    $freq = switch ($fields.repeat.SelectedItem) { 매일 { 'daily' }; 매주 { 'weekly' }; 격주 { 'weekly' }; 매월 { 'monthly' } }
                    $repeat = @{ freq = $freq; interval = $(if ($fields.repeat.SelectedItem -eq '격주') { 2 } else { 1 }); days = $null; monthDay = $null; nth = $null; count = $null; until = $null; skip = @(); changes = @{} }
                }
                $until = if ($fields.until.Text) { ConvertFrom-WtDateText $fields.until.Text }
                if ($fields.until.Text -and (-not $until -or $until -lt $date)) { Set-WtScheduleFormError until '끝나는 날을 확인하세요.'; return }
                Set-WtField $repeat until $(if ($until) { ConvertTo-WtDateText $until } else { $null }); if ($until) { Set-WtField $repeat count $null }
            }
            $alarms = if ($fields.alarm.SelectedItem -eq '없음') { @() } elseif ($f.Occurrence -and $fields.alarm.SelectedItem -eq (Format-WtAlarm @($f.Occurrence.Alarms)[0])) {
                @($f.Occurrence.Alarms | ForEach-Object { @{ before = $_ } })
            } else { @(@{ before = [int]$script:alarmChoices[[string]$fields.alarm.SelectedItem] }) }
            # 알람 자세히(설계 16.4): 일정 저장은 바뀐 칸만, 이 회차만은 보이는 네 칸 모두(회차 목록이 일정 목록을 대신함)
            if ($f.AlarmMore -and $alarms.Count) {
                $chosen = Get-WtScheduleFormAlarmOptions
                if ($fields.allDay.IsChecked -and $chosen.AllDayAt -and $null -eq (ConvertFrom-WtTimeText $chosen.AllDayAt)) {
                    if (-not $f.AlarmMore.Open) { Switch-WtScheduleAlarmMore }
                    Set-WtScheduleFormError alarmDayAt (Get-WtTimeInputHint); return
                }
                $optionPatch = Get-WtScheduleAlarmOptionPatch $f.AlarmOptions $chosen ([bool]$fields.allDay.IsChecked) -All:($Scope -eq '이 회차만')
                foreach ($a in $alarms) { foreach ($k in $optionPatch.Keys) { $a[$k] = $optionPatch[$k] } }
            }
            $dayText = ConvertTo-WtDateText $date
            $tags = @(ConvertFrom-WtScheduleTagText $fields.tags.Text)
            $patch = @{ title = $fields.title.Text; start = @{ date = $dayText; time = $(if ($null -ne $start) { $fields.start.Text } else { $null }) }
                end = $(if ($fields.allDay.IsChecked) { @{ date = $endDateText; time = $null } } elseif ($null -ne $end) { @{ date = $endDateText; time = $fields.end.Text } } else { $null }); repeat = $repeat; alarms = $alarms; tags = $tags }
            if ($f.Occurrence -and $f.Occurrence.Entry.Repeat -and -not $Scope) {
                $menu = New-WtHomePinContextMenu
                foreach ($name in '이 회차만', '이후 모두') { [void]$menu.Items.Add((New-WtMenuItem $name { param($scope) Save-WtScheduleForm -Scope $scope } $name)) }
                $f.Save.ContextMenu = $menu; $menu.PlacementTarget = $f.Save; $menu.Placement = 'Top'; $menu.IsOpen = $true; return
            }
            [void](Get-WtScheduleData)
            if ($Scope -eq '이 회차만') {
                if ($fields.repeat.SelectedItem -cne (Get-WtRepeatLabel $f.Occurrence.Entry.Repeat)) { Set-WtScheduleFormError repeat '이후 모두를 고르세요.'; return }
                $oldUntil = if ($f.Occurrence.Entry.Repeat.Until) { ConvertTo-WtDateText $f.Occurrence.Entry.Repeat.Until } else { '' }
                if ($fields.until.Text -cne $oldUntil) { Set-WtScheduleFormError until '이후 모두를 고르세요.'; return }
                # 태그는 계열 전체의 칸이라 회차만 바꿀 수 없다(설계 14.1)
                if (($tags -join '|') -cne (@($f.Occurrence.Entry.Tags) -join '|')) { Set-WtScheduleFormError tags '태그는 이후 모두를 골라 바꾸세요.'; return }
                $patch.Remove('repeat'); $patch.Remove('tags'); $result = Set-WtScheduleOccurrence $f.Store -Id $f.Id -OriginalDate (ConvertTo-WtDateText $f.Occurrence.Original) -Patch $patch
            } elseif ($Scope -eq '이후 모두') {
                $result = Save-WtScheduleItem $f.Store $patch -Id $f.Id -FromDate (ConvertTo-WtDateText $f.Occurrence.Original)
            } else { $result = Save-WtScheduleItem $f.Store $patch -Id $f.Id }
        } else {
            $freq = switch ($fields.freq.SelectedItem) { 매일 { 'daily' }; 요일 { 'weekly' }; 시간마다 { 'hourly' } }
            $rule = @{ freq = $freq; workdaysOnly = [bool]$fields.workdays.IsChecked }
            if ($freq -ne 'hourly') {
                # 시각은 선택 칸. 비우면 null로 넘겨 저장 함수가 칸을 뺀다(설계 14.2)
                $timeText = $fields.time.Text.Trim()
                if ($timeText -and $null -eq (ConvertFrom-WtTimeText $timeText)) { Set-WtScheduleFormError time (Get-WtTimeInputHint); return }
                $rule.time = if ($timeText) { $timeText } else { $null }
            }
            if ($freq -eq 'weekly') {
                $rule.days = @($fields.days.Children | Where-Object IsChecked | ForEach-Object Tag)
                if (-not $rule.days.Count) { Set-WtScheduleFormError days '요일을 고르세요.'; return }
            }
            if ($freq -eq 'hourly') {
                $every = 0
                if (-not [int]::TryParse($fields.every.Text, [ref]$every) -or $every -lt 1 -or $every -gt 12) { Set-WtScheduleFormError every '간격 시간을 확인하세요.'; return }
                $start = ConvertFrom-WtTimeText $fields.start.Text; $end = ConvertFrom-WtTimeText $fields.end.Text
                if ($null -eq $start) { Set-WtScheduleFormError start (Get-WtTimeInputHint); return }
                if ($null -eq $end) { Set-WtScheduleFormError end (Get-WtTimeInputHint); return }
                if ($end -le $start) { Set-WtScheduleFormError end '끝 시각을 확인하세요.'; return }
                $rule.every = $every; $rule.from = $fields.start.Text; $rule.to = $fields.end.Text
            }
            $patch = @{ title = $fields.title.Text; routine = $rule }; if (-not $f.Id) { $patch.start = @{ date = ConvertTo-WtDateText $script:selected } }
            [void](Get-WtScheduleData)
            $result = Save-WtRoutine $f.Store $patch -Id $f.Id -From ([datetime]::Today)
        }
        if (-not $result.Success) { Set-WtScheduleFormError title $result.Reason -Notice; return }
        if ($f.Kind -eq 'event') { $script:selected = $date; $script:month = [datetime]::new($date.Year, $date.Month, 1) }
        $script:form = $null; Update-WtScheduleView
        Update-WtScheduleBadges
    } catch { Set-WtScheduleFormError title $_.Exception.Message -Notice }
}
function Remove-WtScheduleForm {
    $f = $script:form; if (-not $f -or -not $f.Id) { return }
    try {
        [void](Get-WtScheduleData)
        $result = if ($f.Kind -eq 'routine') { Set-WtRoutineDeleted $f.Store -Id $f.Id } else { Set-WtScheduleDeleted $f.Store -Id $f.Id }
        if (-not $result.Success) { Set-WtScheduleFormError title $result.Reason -Notice; return }
        $script:form = $null; Update-WtScheduleView
        Update-WtScheduleBadges
    } catch { Set-WtScheduleFormError title $_.Exception.Message -Notice }
}

# 홈 「오늘 일정」 · 다음 일정 줄. 끝낸 회차는 제목 앞에 ✓를 붙이고(Done), 다음 일정 줄 · 메뉴 개수에서는 뺀다
function Get-WtScheduleHomeItems {
    Get-WtReadValue ('schedule:home:' + [datetime]::Today.Ticks) {
        $data = Get-WtScheduleData
        $today = [datetime]::Today
        $doneKeys = try { Get-WtEventDone } catch { $null }
        @(foreach ($occurrence in @(Get-WtScheduleOccurrences $data.Entries $today $today)) {
            $done = $null -ne $doneKeys -and $doneKeys.Contains($occurrence.Key)
            $when = if ($occurrence.AllDay) { '하루 종일' } else { $occurrence.Start.ToString('HH:mm', $script:inv) + '–' + $(if ($occurrence.End) { $occurrence.End.ToString('HH:mm', $script:inv) } else { '' }) }
            $details = @($occurrence.Title, $when)
            $repeatText = Get-WtRepeatLabel $occurrence.Entry.Repeat
            if ($repeatText) { $details += $repeatText }
            foreach ($alarm in @($occurrence.Alarms)) { $details += Format-WtAlarm $alarm }
            if ($done) { $details += '끝냄' }
            [pscustomobject]@{ Id = $occurrence.Entry.Id; Title = $(if ($done) { '✓ ' + $occurrence.Title } else { $occurrence.Title }); Start = $occurrence.Start; End = $occurrence.End
                AllDay = $occurrence.AllDay; Alarm = @($occurrence.Alarms).Count -gt 0; ToolTip = (@($details | Where-Object { $_ }) -join "`n"); Done = $done }
        })
    }
}
function New-WtNextEventHomeLine {
    $script:homeNext = New-WtNextEventLine @(Get-WtScheduleHomeItems | Where-Object { -not $_.Done })
    $script:homeNext
}

function Get-WtScheduleStatusItems([datetime]$Now = (Get-Date)) {
    # 항목마다 따로 실패를 격리한다. 일정 읽기 실패가 남은 일 표시까지 없애지 않는다.
    try {
        $next = Get-WtNextEventItem @(Get-WtScheduleHomeItems) $Now
        if ($next) {
            $prefix = if ($next.Start -le $Now) { '진행 중' } else { '다음' }
            @{ Key = 'next'; Icon = 0xE787; Text = "$prefix $($next.Start.ToString('HH:mm', $script:inv)) $($next.Title)"; ToolTip = $next.ToolTip; HideOnHome = $true   # 홈에는 다음 일정 줄이 있다
                Side = 'left'; Open = @{ Id = 'schedule'; Args = @{ Date = $Now.Date; View = 'calendar' } } }
        }
    } catch { }
    try {
        $stamp = Get-WtStamp $Now
        $summary = Get-WtScheduleDueSummary -Now $stamp
        $count = $summary.Count; $counts = $summary.Counts
        @{ Key = 'due'; Icon = 0xE73E; Text = $(if ($count) { "남은 일 $count" } else { '남은 일 없음' })
            ToolTip = "기한 지남 $($counts.overdue) · 오늘 $($counts.today) · 마감 임박 $($counts.soon)"
            Side = 'right'; Open = @{ Id = 'schedule'; Args = @{ Date = $Now.Date; View = 'due' } } }
    } catch { }
}
function Update-WtScheduleHomeTime {
    $now = Get-Date
    Update-WtTimelineNow $script:homeTimeline $now
    if ($script:homeNext) { Update-WtNextEventLine $script:homeNext $now }
    $list = $script:homeRoutine
    if ($list.Tag.NextAt -and $now -ge $list.Tag.NextAt) {
        try { Invoke-WtReadAction { Update-WtRoutineList $list $now.Date } }
        catch { Write-Warning "오늘 루틴 갱신 실패 $($_.Exception.Message)" }
    }
}
function New-WtScheduleHomeCards {
    $data = Get-WtScheduleData
    $today = [datetime]::Today
    $items = Get-WtScheduleHomeItems
    if ($script:homeTimer) { $script:homeTimer.Stop() }
    $timeline = New-WtTimeline -Items $items -Date $today -Page 'schedule' -ErrorText $data.Error
    $script:homeTimeline = $timeline.Timeline
    $script:homeTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:homeTimer.Interval = [timespan]::FromMinutes(1)
    $script:homeTimer.Add_Tick({ Update-WtScheduleHomeTime })
    $timeline.Card.Add_Loaded({ if ($script:homeTimer) { Update-WtScheduleHomeTime; $script:homeTimer.Start() } })
    $timeline.Card.Add_Unloaded({ if ($script:homeTimer) { $script:homeTimer.Stop() } })
    $timeline.Card
}
function New-WtRoutineHomeCard {
    $script:homeRoutine = $null
    if (-not @(Get-WtRoutineSlots -Date ([datetime]::Today)).Count) { return }
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    [void](Get-WtStyleDictionary Calendar)
    $section = New-WtRoutineSection '오늘 루틴' ([datetime]::Today); $section.List.DataContext = $card
    $script:homeRoutine = $section.List
    $card.Child = $section.Root; $card
}
function Open-WtScheduleArgs($OpenArgs) {
    if (-not $script:view) { return }
    # 다른 탭(홈 시간 막대 · 작은 달력 · 상태 줄 · 알람 창)에서 날짜 · 일정을 열면 폼을 닫는다. 고친 내용이 있으면 먼저 묻고, 취소하면 보기도 그대로 둔다
    if (($OpenArgs.Id -or $OpenArgs.Date) -and -not (Confirm-WtScheduleFormLeave)) { return }
    if ($OpenArgs.View -cin $script:viewModes) {
        # 상태 줄에서 여는 오늘·할 일은 전에 남긴 찾기 조건 없이 연다.
        $script:search.Box.Text = ''
        $script:searchTimer.Stop()
        Set-WtScheduleViewMode ([string]$OpenArgs.View)
    }
    $date = if ($OpenArgs.Date -is [datetime]) { $OpenArgs.Date.Date } elseif ($OpenArgs.Date) { ConvertFrom-WtDateText ([string]$OpenArgs.Date) }
    if ($OpenArgs.Id) {
        $data = Get-WtScheduleData; $entry = @($data.Entries | Where-Object { $_.Id -ceq [string]$OpenArgs.Id -and $_.State -eq 'ok' } | Select-Object -First 1)
        if (-not $entry.Count) { return }; if (-not $date) { $date = $entry[0].Start.Date }
        $occurrence = @(Get-WtScheduleOccurrences $entry $date $date | Select-Object -First 1)
        if (-not $occurrence.Count) { return }; Set-WtScheduleDate $date; Show-WtScheduleForm -Kind event -Occurrence $occurrence[0]
    } elseif ($date) { Set-WtScheduleDate $date; if ($OpenArgs.RoutineId) { Show-WtScheduleForm -Kind routine -Id $OpenArgs.RoutineId } }
}

# ---- 알람 울리기 (설계 16장)
# 코어가 15초마다 부른다(Register-WtAddon -Tick). 화면에 묶지 않아서 트레이로 숨거나 다른 탭을 볼 때도 돈다.
# 판정은 ScheduleData의 Get-WtScheduleAlarms, 알림 창 · 소리는 코어 알림 부품(Show-WtNotice). 잠시 끈 동안 울릴 알람은 기록만 남겨 버린다.
# 돌려주는 값: 이번 틱에 받아들인 알람 목록(검사용)
function Invoke-WtScheduleAlarmTick([datetime]$Now = (Get-Date)) {
    $stamp = Get-WtStamp $Now
    $data = Get-WtScheduleData
    if ($data.Error) { throw $data.Error }
    if (-not $data.Entries.Count) { $script:alarmPrevious = $stamp; return @() }
    if (-not $script:alarmState) { $script:alarmState = Open-WtScheduleAlarmStore }
    # 상태 파일을 못 읽으면 기록 없이 판정한다(이번 실행 안에서는 alarmSeen이 두 번 울리지 않게 막는다)
    $state = if ($script:alarmState.State -eq 'error') { $null } else { $script:alarmState }
    $result = Get-WtScheduleAlarms -Now $stamp -Previous $script:alarmPrevious -Entries $data.Entries -StateStore $state `
        -Late ([int](Get-WtSetting 'schedule.alarmLate')) -AllDayAt ([string](Get-WtSetting 'schedule.alarmAllDay'))
    $script:alarmPrevious = $stamp
    if (-not $result.Success -or -not $result.Alarms.Count) { return @() }
    # 울릴 후보가 있을 때만 완료 기록을 읽는다. 못 읽어도 알람은 울린다.
    $done = try { Get-WtEventDone } catch { $null }
    $paused = (Get-WtNoticePause $Now).Paused
    $accepted = [Collections.Generic.List[object]]::new()
    foreach ($alarm in $result.Alarms) {
        if ($null -ne $done -and $done.Contains([string]$alarm.OccurrenceKey)) { continue }
        if (-not $script:alarmSeen.Add("$($alarm.Key)|$($alarm.Due.Ticks)")) { continue }
        $accepted.Add($alarm)
        if (-not $paused) { [void](Show-WtNotice (New-WtScheduleAlarmNotice $alarm) $Now) }
    }
    if ($accepted.Count -and $state) {
        try { $script:alarmState = (Save-WtScheduleAlarms $state $accepted.ToArray() -At $stamp).Store }
        catch { $script:alarmState = $null; throw }   # 다음 틱에 다시 연다
    }
    $accepted.ToArray()
}

# 알림 창의 시각 줄(디자인 7절 「알람 창」): 14:00 · 10분 뒤 / 지금 / 5분 지남, 하루 종일, 오늘이 아니면 날짜를 앞에
function Format-WtScheduleAlarmWhen([datetime]$Start, [bool]$AllDay, [datetime]$Now = (Get-Date)) {
    $day = if ($Start.Date -eq $Now.Date) { '' } else { (Format-WtDate $Start -Kind text) + ' ' }
    if ($AllDay) { return "${day}하루 종일" }
    $span = $Start - $Now
    $relative = if ($span.TotalSeconds -gt 0) {
        $minutes = [int][Math]::Ceiling($span.TotalMinutes)
        if ($minutes -lt 60) { "${minutes}분 뒤" }
        elseif ($minutes -lt 1440) { $h = [Math]::Floor($minutes / 60); $m = $minutes % 60; if ($m) { "${h}시간 ${m}분 뒤" } else { "${h}시간 뒤" } }
        else { "$([Math]::Floor($minutes / 1440))일 뒤" }
    } elseif (-$span.TotalMinutes -lt 1) { '지금' }
    else {
        $minutes = [int][Math]::Floor(-$span.TotalMinutes)
        if ($minutes -lt 60) { "${minutes}분 지남" } else { $h = [Math]::Floor($minutes / 60); $m = $minutes % 60; if ($m) { "${h}시간 ${m}분 지남" } else { "${h}시간 지남" } }
    }
    "$day$($Start.ToString('HH:mm', $script:inv)) · $relative"
}

# 알람 하나 → 알림 창 내용(core\Notice.psm1 Show-WtNotice의 Spec). 소리 · 다시 알림은 알람의 덮어쓰기 값, 없으면 전역
function New-WtScheduleAlarmNotice($Alarm) {
    $sound = if ($null -ne $Alarm.Sound) { [bool]$Alarm.Sound } else { [bool](Get-WtSetting 'notice.sound') }
    @{
        Key = [string]$Alarm.Key; Title = [string]$Alarm.Title
        Data = @{ Start = $Alarm.Start; AllDay = [bool]$Alarm.AllDay; Id = [string]$Alarm.Id; OriginalDate = [string]$Alarm.OriginalDate; Restore = $null }
        Refresh = { param($Data, $When) Format-WtScheduleAlarmWhen $Data.Start $Data.AllDay $When }
        Open = @{ Id = 'schedule'; Args = @{ Date = $Alarm.Start.Date; Id = [string]$Alarm.Id } }
        Snooze = $Alarm.Snooze
        Sound = $sound
        Menu = @(@{ Header = '이 일정 알람 끄기'; Action = { param($Notice) Disable-WtScheduleNoticeAlarm $Notice } })
    }
}

# 알림 창 더 보기의 「이 일정 알람 끄기」: 그 일정의 알람을 없음으로(반복이면 계열 전체 = 이후 모두, 지난 회차는 어차피 울리지 않음).
# 알람 칸의 다른 값(소리 등)은 남기고 before만 끈다. 실행 취소는 끄기 전 before를 되돌린다
function Disable-WtScheduleNoticeAlarm($Notice) {
    $id = [string]$Notice.Spec.Data.Id
    $data = Get-WtScheduleData
    $item = @($data.Items | Where-Object { (Test-WtRecordObject $_) -and [string](Get-WtField $_ 'id') -ceq $id }) | Select-Object -First 1
    if (-not $item) { Set-WtNoticeMessage $Notice '일정을 찾지 못했습니다.'; return }
    $stored = Get-WtField $item 'alarms'   # 목록 값은 한 덩어리로 돌려받는다(@()로 감싸면 한 겹 더 싸임)
    $befores = @(foreach ($alarmItem in @($stored)) { if (Test-WtRecordObject $alarmItem) { Get-WtField $alarmItem 'before' } else { $null } })
    try { $r = Save-WtScheduleItem $data.Store @{ alarms = @() } -Id $id } catch { Set-WtNoticeMessage $Notice $_.Exception.Message; return }
    if (-not $r.Success) { Set-WtNoticeMessage $Notice $r.Reason; return }
    $Notice.Spec.Data.Restore = $befores
    Set-WtNoticeMessage $Notice '이 일정 알람을 껐습니다.' -Undo { param($Target) Restore-WtScheduleNoticeAlarm $Target }
    if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges }
}
function Restore-WtScheduleNoticeAlarm($Notice) {
    $id = [string]$Notice.Spec.Data.Id
    $patch = @(foreach ($before in @($Notice.Spec.Data.Restore)) { @{ before = $before } })
    $r = Save-WtScheduleItem (Get-WtScheduleData).Store @{ alarms = $patch } -Id $id
    if (-not $r.Success) { return $r.Reason }
    '알람을 다시 켰습니다.'
}

# 설정 → 기능 → 일정의 알람 묶음(Register-WtAddon -SettingRows): 새 일정 기본 알람 · 하루 종일 알람 기준 · 늦게 켰을 때
function New-WtScheduleAlarmSettingRows {
    $default = [Windows.Controls.ComboBox]::new(); Set-WtStyle $default 'Setting.Combo'
    foreach ($name in $script:alarmChoices.Keys) { [void]$default.Items.Add($name) }
    $current = Get-WtScheduleDefaultAlarmText
    if (-not $default.Items.Contains($current)) { [void]$default.Items.Add($current) }
    $default.SelectedItem = $current
    $default.Add_SelectionChanged({
            param($s, $e)
            $text = [string]$s.SelectedItem
            $minutes = if ($script:alarmChoices.Contains($text)) { [int]$script:alarmChoices[$text] } elseif ($text -match '^(\d+)분 전$') { [int]$Matches[1] } else { return }
            Set-WtSetting 'schedule.alarmDefault' $minutes
        })
    [Windows.Automation.AutomationProperties]::SetName($default, '새 일정 기본 알람')

    # 하루 종일 알람 기준: 업무 시작 시각(그날 규칙) · 직접(시각 입력, 직접일 때만 켬). 틀린 시각은 칸 아래 오류 줄
    $dayRow = New-WtStack Vertical 4
    $dayLine = New-WtStack Horizontal 8
    $direct = [string](Get-WtSetting 'schedule.alarmAllDay')
    $mode = [Windows.Controls.ComboBox]::new(); Set-WtStyle $mode 'Setting.Combo'
    foreach ($name in '업무 시작 시각', '직접') { [void]$mode.Items.Add($name) }
    $timeBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $timeBox 'Setting.Time'
    $timeBox.Text = if ($direct) { $direct } else { [string](Get-WtWorkHours)['work.start'] }
    [Windows.Automation.AutomationProperties]::SetName($timeBox, '하루 종일 알람 기준 시각')
    $dayError = New-WtText '' 'T.Error'; $dayError.Visibility = 'Collapsed'; $dayError.HorizontalAlignment = 'Right'
    $mode.Tag = @{ Time = $timeBox; Error = $dayError }
    $timeBox.Tag = @{ Mode = $mode; Error = $dayError }
    $mode.SelectedItem = if ($direct) { '직접' } else { '업무 시작 시각' }
    $timeBox.IsEnabled = [bool]$direct
    $timeBox.ToolTip = '「직접」을 고르면 바꿀 수 있습니다.'
    $mode.Add_SelectionChanged({
            param($s, $e)
            $t = $s.Tag
            if ([string]$s.SelectedItem -ceq '직접') { $t.Time.IsEnabled = $true; Save-WtScheduleAllDaySetting $t.Time; return }
            $t.Time.IsEnabled = $false; $t.Error.Visibility = 'Collapsed'
            $t.Time.Text = [string](Get-WtWorkHours)['work.start']
            Set-WtSetting 'schedule.alarmAllDay' ''
        })
    $timeBox.Add_LostFocus({ param($s, $e) if ($s.IsEnabled) { Save-WtScheduleAllDaySetting $s } })
    $timeBox.Add_KeyDown({ param($s, $e) if ($e.Key -eq [Windows.Input.Key]::Enter) { Save-WtScheduleAllDaySetting $s } })
    [void](Add-WtChild $dayLine $mode); [void](Add-WtChild $dayLine $timeBox)
    [void](Add-WtChild $dayRow $dayLine); [void](Add-WtChild $dayRow $dayError)

    $late = [Windows.Controls.ComboBox]::new(); Set-WtStyle $late 'Setting.ComboWide'
    $lateNames = [ordered]@{ '울리지 않음' = 0; '시작 뒤 10분까지 울림' = 10; '시작 뒤 30분까지 울림' = 30; '시작 뒤 1시간까지 울림' = 60 }
    foreach ($name in $lateNames.Keys) { [void]$late.Items.Add($name) }
    $lateNow = [int](Get-WtSetting 'schedule.alarmLate')
    $latePick = @($lateNames.Keys | Where-Object { $lateNames[$_] -eq $lateNow }) | Select-Object -First 1
    if (-not $latePick) { $latePick = "시작 뒤 $(Get-WtScheduleLateLabel $lateNow)까지 울림"; [void]$late.Items.Add($latePick) }
    $late.SelectedItem = $latePick
    $late.Add_SelectionChanged({
            param($s, $e)
            $text = [string]$s.SelectedItem
            $minutes = if ($text -ceq '울리지 않음') { 0 } elseif ($text -match '(\d+)시간') { [int]$Matches[1] * 60 } elseif ($text -match '(\d+)분') { [int]$Matches[1] } else { return }
            Set-WtSetting 'schedule.alarmLate' $minutes
        })
    [Windows.Automation.AutomationProperties]::SetName($late, '늦게 켰을 때')
    @(
        @{ Group = '알람'; Label = '새 일정 기본 알람'; Control = $default }
        @{ Group = '알람'; Label = '하루 종일 알람 기준'; Control = $dayRow; Note = '하루 종일 일정의 「10분 전」은 이 시각의 10분 전입니다.' }
        @{ Group = '알람'; Label = '늦게 켰을 때'; Control = $late; Note = '앱이 꺼져 있는 동안 지난 알람을 나중에 울릴지 정합니다.' }
    )
}
function Save-WtScheduleAllDaySetting($Box) {
    Update-WtTimeInput $Box   # 0900 · 9:00 · 9도 09:00으로(일정 · 근태 폼과 같은 칸 규칙)
    $text = $Box.Text.Trim()
    if ($null -eq (ConvertFrom-WtTimeText $text)) {
        $Box.Tag.Error.Text = Get-WtTimeInputHint; $Box.Tag.Error.Visibility = 'Visible'; return
    }
    $Box.Tag.Error.Visibility = 'Collapsed'
    if ([string](Get-WtSetting 'schedule.alarmAllDay') -cne $text) { Set-WtSetting 'schedule.alarmAllDay' $text }
}

# 메뉴 개수 = 할 일 수(기한 지남 + 오늘 남은 일정 · 루틴 + 마감 임박, 설계 14.5). 보기 단추의 숫자와 같다
Register-WtAddon -Id 'schedule' -Title '일정' -Icon 0xE787 -Group '일과' -Order 20 -WarmUp Full -BadgeKind count -BadgeToolTip '남은 일 {0}' -StatusItems { Get-WtScheduleStatusItems } -Badge { (Get-WtScheduleDueSummary -ForBadge).Count } -NewView { New-WtScheduleView } -Refresh { param($view) Update-WtScheduleView -Reenter } -HomeCards @(@{ Slot = 'head'; Order = 10; Card = { New-WtNextEventHomeLine } }, @{ Slot = 'main'; Order = 10; Card = { New-WtScheduleHomeCards } }, @{ Slot = 'side'; Order = 20; Card = { New-WtRoutineHomeCard } }) -CalendarHost -OnOpen { param($OpenArgs) Open-WtScheduleArgs $OpenArgs } -OnExit { if ($script:homeTimer) { $script:homeTimer.Stop() } } -ConfirmExit @{ Pending = { Test-WtScheduleFormDirty }; Confirm = { Confirm-WtScheduleFormLeave } } -Tick { param($Now) [void](Invoke-WtScheduleAlarmTick $Now) } -TickSeconds 15 -SettingRows { New-WtScheduleAlarmSettingRows } -ImportLegacy { param($folder) Import-WtScheduleLegacy $folder }-Shortcuts @(@('PageUp / PageDown', '달력 칸 · 표에서 이전 달 / 다음 달'), @('Enter / Space', '표에서 줄 열기 / 체크'), @('Enter / Ctrl+S', '편집 폼 저장 (Enter는 한 줄 칸에서)')) -Help @('보기는 할 일 · 달력 · 표 · 루틴 네 가지입니다. 할 일은 기한 지남 · 오늘 · 마감 임박만 모아 보여 줍니다.', '달력에서 일정과 반복 일정을 확인합니다. 여러 날 일정은 이어진 막대로 보입니다.', '일정 줄의 체크 상자로 끝낸 회차를 표시합니다.', '일정 · 루틴 편집 폼 아래에서 메모를 붙입니다. 붙인 줄 끝의 메모 아이콘을 누르면 그 메모가 창으로 떠서 그 자리에서 읽고 고칩니다(여럿이면 먼저 고릅니다).', '찾기: 낱말 · #태그 · title: · 2026-11-05 · 2026-10-01..2026-10-31 · is:done · is:open · is:routine, 빼기는 -, 또는은 OR, 묶음은 ( ).', '날짜를 우클릭해 회사 휴무를 지정하거나 휴가를 넣습니다(근태). 개인 휴무는 설정 → 휴무일에서 넣고, 공휴일은 앱이 해마다 채웁니다.')
Export-ModuleMember -Function Format-WtAlarm, Get-WtRepeatLabel, Invoke-WtScheduleAlarmTick, Format-WtScheduleAlarmWhen
