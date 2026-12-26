# @wt-addon {"id":"schedule","title":"일정","icon":59271,"group":"일과","order":20,"eager":true,"styles":["Calendar"]}
# WorkTool 새 버전(WPF) — schedule 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\schedule\Schedule.psm1 ----
New-Module -Name 'WorkTool.addon.schedule.Schedule' -ScriptBlock {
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
Register-WtSettingDefault 'schedule.alarmDefault' 10   # 새 일정 기본 알람(분 전), -1 = 없음
Register-WtSettingDefault 'schedule.alarmAllDay' ''    # 하루 종일 일정의 알람 기준 시각 HH:mm, 비면 그날 업무 시작
Register-WtSettingDefault 'schedule.alarmLate' 30      # 늦게 켰을 때 시작 뒤 몇 분까지 울릴지, 0 = 울리지 않음
$script:alarmChoices = [ordered]@{ '없음' = -1; '정시' = 0; '5분 전' = 5; '10분 전' = 10; '15분 전' = 15; '30분 전' = 30; '1시간 전' = 60 }
$script:snoozeChoices = @(5, 10, 15, 30)
$script:lateChoices = [ordered]@{ '울리지 않음' = 0; '10분' = 10; '30분' = 30; '1시간' = 60 }
$script:timeKeys = @('start', 'end', 'time', 'alarmDayAt')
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
    $add.Add_Click({ param($s, $e) Open-WtButtonMenu $s -Right })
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

function New-WtScheduleAddMenu {
    $menu = New-WtHomePinContextMenu
    foreach ($spec in @('새 일정', 'event'), @('새 루틴', 'routine')) { [void]$menu.Items.Add((New-WtMenuItem $spec[0] { param($kind) Show-WtScheduleForm -Kind $kind } $spec[1])) }
    $menu
}

# ---- 3단계 머리줄 · 표 · 할 일 · 루틴 보기 (설계 14장, 디자인 README 「일정」)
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
    $onToggle = [Windows.RoutedEventHandler]{
        param($s, $e)
        $box = $e.OriginalSource
        if ($box -isnot [Windows.Controls.CheckBox] -or -not (Test-WtScheduleTableItem $box.DataContext) -or $box.DataContext.IsHead -or $script:tableUpdating) { return }
        if ([bool]$box.IsChecked -eq [bool]$box.DataContext.Done) { return }
        $e.Handled = $true; Set-WtScheduleTableCheck $box.DataContext ([bool]$box.IsChecked)
    }
    $list.AddHandler([Windows.Controls.Primitives.ToggleButton]::CheckedEvent, $onToggle)
    $list.AddHandler([Windows.Controls.Primitives.ToggleButton]::UncheckedEvent, $onToggle)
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

function Set-WtScheduleViewMode([string]$Mode) {
    if ($Mode -cnotin $script:viewModes) { return }
    $script:viewMode = $Mode
    try { Set-WtSetting -UiState 'schedule.view' $Mode -Deferred } catch { }
    Update-WtScheduleView
}

function Invoke-WtScheduleSearch {
    if (-not $script:view) { return }
    if ((Get-WtScheduleQueryText) -and $script:viewMode -cin 'calendar', 'routines') { Set-WtScheduleViewMode 'table'; return }
    Update-WtScheduleView
}

function Move-WtScheduleTableMonth([int]$Step) {
    if ($Step -eq 0) {
        if (-not (Confirm-WtScheduleFormLeave)) { return }
        $script:selected = [datetime]::Today; $script:month = [datetime]::new([datetime]::Today.Year, [datetime]::Today.Month, 1); $script:form = $null
    }
    else { $script:month = $script:month.AddMonths($Step) }
    Update-WtScheduleView
}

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

function Update-WtScheduleDueTab {
    $v = $script:view; if (-not $v -or -not $v.DueCount) { return }
    $dueCount = try { Get-WtScheduleDueCount } catch { $null }
    $v.DueCount.Text = if ($null -ne $dueCount) { "  $dueCount" } else { '' }
    $v.ViewTabs['due'].ToolTip = if ($null -ne $dueCount) { "할 일 $dueCount개 (기한 지남 · 오늘 · 마감 임박)" } else { '할 일' }
}

function Update-WtScheduleBadges { if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges } }

function Update-WtScheduleAfterRoutineCheck {
    if ($script:view) {
        if ($script:viewMode -ceq 'routines') { Update-WtScheduleRoutineView }
        elseif ($script:viewMode -cin 'due', 'table') { Update-WtScheduleTable }
        else { Update-WtScheduleDueTab }
    }
    if (Get-Command Update-WtNavBadges -ErrorAction Ignore) { Update-WtNavBadges }
}

function Set-WtScheduleDateWidth([object[]]$Items) {
    $long = @($Items | Where-Object { $_ -and $_.DateText.Length -gt 13 }).Count   # 13 = 「12-02 ~ 12-05」
    $script:view.TableHost.Resources['Schedule.Width.Date'] = [Windows.GridLength]::new($(if ($long) { 176 } else { 120 }))
}

function Get-WtScheduleLeftCount([object[]]$Rows) {
    $Rows = @($Rows | Where-Object { $_ })   # $null을 넘기면 빈 줄 하나가 된다
    @($Rows | Where-Object { $_.Kind -ceq 'event' -and -not $_.Done }).Count + @($Rows | Where-Object { $_.Kind -ceq 'routine' -and -not $_.RoutineDone } | ForEach-Object RoutineId | Select-Object -Unique).Count
}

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

function Update-WtScheduleTable {
    $v = $script:view; $query = Get-WtScheduleQueryText; $mode = $script:viewMode
    $result = $null; $problem = ''; $title = ''; $count = ''
    try {
        if ($mode -ceq 'due') {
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

function Test-WtScheduleTableItem($Item) {
    $null -ne $Item -and $null -ne $Item.PSObject.Properties['IsHead'] -and ($Item.IsHead -or $null -ne $Item.Row)
}

function Open-WtScheduleTableItem($Item) {
    if (-not (Test-WtScheduleTableItem $Item) -or $script:tableUpdating) { return }
    if ($Item.IsHead) {
        if (-not $script:collapsed.Remove([string]$Item.Group)) { [void]$script:collapsed.Add([string]$Item.Group) }
        $script:focusKey = $Item.Key; Update-WtScheduleTable; return
    }
    $row = $Item.Row
    if (-not (Confirm-WtScheduleFormLeave)) { return }
    $script:selected = $row.Date
    $script:side.Title.Text = Format-WtDate $script:selected -Kind text
    if ($row.Kind -ceq 'event') { Show-WtScheduleForm -Kind event -Occurrence $row.Occurrence } else { Show-WtScheduleForm -Kind routine -Id $row.RoutineId }
}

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

function Update-WtScheduleRoutineView {
    $v = $script:view; $problem = ''; $items = @()
    try {
        $entries = @(Get-WtRoutineEntries (Get-WtScheduleData).Store | Where-Object { $_.State -cne 'deleted' })
        $today = @{}
        try { foreach ($group in @(Get-WtRoutineSlots -Date ([datetime]::Today) | Group-Object { $_.Routine.Id })) { $today[$group.Name] = @($group.Group) } } catch { $problem = $_.Exception.Message }
        $items = @(foreach ($entry in $entries) {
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
    if ($script:form -and [string]$script:form.Id -ceq [string]$item.Id) { $script:form = $null }
    elseif ($script:form) { $data = Get-WtScheduleData; if (-not $data.Error) { $script:form.Store = $data.Store } }
    Update-WtScheduleView
    Update-WtScheduleBadges
}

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

function Update-WtScheduleDayMenu($Button) {
    $menu = $Button.ContextMenu; $menu.Items.Clear(); $date = [datetime]$Button.DataContext
    foreach ($spec in @('새 일정', 'event'), @('새 루틴', 'routine')) {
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
function New-WtScheduleDateMenuItem($Spec) {
    if ($Spec -is [string]) { return [Windows.Controls.Separator]::new() }
    $item = [Windows.Controls.MenuItem]::new(); $item.Header = [string](Get-WtField $Spec 'Header')
    $tip = [string](Get-WtField $Spec 'ToolTip')
    if ($tip) { $item.ToolTip = $tip; [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true) }
    if ((Get-WtField $Spec 'IsEnabled') -eq $false) { $item.IsEnabled = $false }
    $raw = Get-WtField $Spec 'Items'
    $children = @($raw | Where-Object { $null -ne $_ })
    if ($children.Count) { foreach ($child in $children) { [void]$item.Items.Add((New-WtScheduleDateMenuItem $child)) } }
    elseif ((Get-WtField $Spec 'Action') -is [scriptblock]) { $item.Tag = $Spec; $item.Add_Click({ param($s, $e) Invoke-WtScheduleDateAction $s.Tag }) }
    $item
}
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

function Get-WtScheduleCalendarStamp {
    $sources = Get-WtCalendarStores -Exclude @('schedule')
    if (-not $sources.Complete) { return $null }
    $names = @('schedule', 'event-log', 'holidays', 'routine-log', 'schedule-checklist-log') + $sources.Names
    $stamps = foreach ($name in ($names | Sort-Object -Unique)) { Get-WtStoreStamp $name }
    (@($sources.Key, (Get-WtSettingsVersion)) + $stamps) -join '#'
}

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
function Set-WtChipText($TextBlock, [string]$Text, [bool]$Done) {
    if (-not $Done) { $TextBlock.Text = $Text; return }
    $TextBlock.Inlines.Clear()
    $mark = [Windows.Documents.Run]::new([string][char]0xE73E); Set-WtStyle $mark 'Schedule.ChipMark'
    $TextBlock.Inlines.Add($mark); $TextBlock.Inlines.Add([Windows.Documents.Run]::new(' ' + $Text))
}
function Update-WtScheduleView([switch]$Reenter) {
    if (!$script:view) { return }
    $sources=Get-WtCalendarStores -Exclude @('schedule')
    $key=@($script:viewMode,$script:month.Ticks,$script:selected.Ticks,(Get-WtScheduleQueryText),$sources.Key) -join '|'
    $guard=if ($Reenter) { ${function:Test-WtScheduleFormDirty} }
    Invoke-WtCachedView $script:view $key -Force:(!$Reenter -or !$sources.Complete) -Dirty $guard -Refresh {
        $script:calendarCache = $null
        if (-not $script:view) { return }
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
        foreach ($button in $script:side.Add, $script:side.RailAdd) { $button.IsEnabled = -not [bool]$data.Error; $button.ToolTip = if ($data.Error) { $data.Error } else { '새로 만들기' } }
        if (-not $script:form) { Show-WtScheduleDay $calendarDays }
    }
}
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
function Get-WtRoutineCount([datetime]$Date) {
    $groups = @(Get-WtRoutineSlots -Date $Date | Group-Object { $_.Routine.Id })
    if ($groups.Count) { "$(@($groups | Where-Object { -not @($_.Group | Where-Object { -not $_.Done }).Count }).Count)/$($groups.Count)" }
}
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

function Get-WtEventWhen($Occ, [datetime]$Day) {
    if ($Occ.AllDay) { return '하루 종일' }
    if ($Day.Date -le $Occ.Start.Date) { return $Occ.Start.ToString('HH:mm', $script:inv) }
    if ($Day.Date -ge $Occ.LastDay) { return '~' + $Occ.End.ToString('HH:mm', $script:inv) }
    '하루 종일'
}
function Get-WtEventSpan($Occ, $Day) {
    if ($Occ.LastDay -le $Occ.Start.Date) { return '' }
    if (-not $Occ.AllDay) { return Format-WtDate $Occ.Start -Kind text -End ($Occ.LastDay.Date + $Occ.End.TimeOfDay) -Time }
    $range = Format-WtDate $Occ.Start -Kind text -End $Occ.LastDay
    if ($null -eq $Day) { return $range }
    "$range · $((([datetime]$Day).Date - $Occ.Start.Date).Days + 1)일째"
}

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

function Get-WtScheduleLateLabel([int]$Minutes) {
    if ($Minutes -le 0) { '울리지 않음' } elseif ($Minutes % 60 -eq 0) { "$($Minutes / 60)시간" } else { "${Minutes}분" }
}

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
    $row = $f.Rows.alarm
    $toggle = [Windows.Controls.Button]::new(); Set-WtStyle $toggle 'Schedule.AlarmMore'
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

function Get-WtScheduleLinkText([object[]]$Rows) {
    $kinds = @($Rows | ForEach-Object { if ($_.Source) { $_.Source.Name } } | Select-Object -Unique)
    $what = if ($kinds.Count -eq 1) { "관련 $($kinds[0])" } else { '관련 항목' }
    @{ What = $what; Name = "$what $(@($Rows).Count)개 열기"; Tip = (@($Rows | ForEach-Object Title) -join [Environment]::NewLine) }
}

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
            $now = @(Get-WtScheduleLinkRows $s.Tag.Links | Where-Object State -EQ 'ok')
            $s.Tag.Count.Text = [string]$now.Count
            $label = Get-WtScheduleLinkText $now
            $s.ToolTip = $label.Tip; [Windows.Automation.AutomationProperties]::SetName($s, $label.Name)
        })
    $button
}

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

        $barTrack = [Windows.Controls.Border]::new(); Set-WtStyle $barTrack 'Checklist.BarTrack'
        $barGrid = [Windows.Controls.Grid]::new()
        $fillCol = [Windows.Controls.ColumnDefinition]::new(); $restCol = [Windows.Controls.ColumnDefinition]::new()
        $barGrid.ColumnDefinitions.Add($fillCol); $barGrid.ColumnDefinitions.Add($restCol)
        $fillBar = [Windows.Controls.Border]::new(); Set-WtStyle $fillBar 'Checklist.BarFill'
        [Windows.Controls.Grid]::SetColumn($fillBar, 0); [void]$barGrid.Children.Add($fillBar)
        $barTrack.Child = $barGrid
        [void]$stack.Children.Add($barTrack)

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

function Set-WtScheduleLinkResult($Result) {
    if (-not $Result.Success) { throw $Result.Reason }
    $script:form.Store = $Result.Store
    Update-WtScheduleLinks
    $data = Get-WtScheduleData
    if (-not $data.Error) { $script:form.Store = $data.Store }
    Update-WtScheduleLinkViews
}

function Update-WtScheduleLinksAfterEdit([string]$Page, [string]$Key) {
    $f = $script:form
    if ($f -and $f.LinkBox) {
        Update-WtScheduleLinks
        $data = Get-WtScheduleData
        if (-not $data.Error) { $f.Store = $data.Store }
        $script:linkFocus = "Schedule-Link-$Page-$Key"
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
        $endDate = if (-not $Occurrence) { $date } elseif ($Occurrence.AllDay) { $Occurrence.LastDay } else { $Occurrence.End.Date }
        Add-WtScheduleRange date endDate '날짜' (ConvertTo-WtDateText $date) (ConvertTo-WtDateText $endDate) '시작 날짜' '끝 날짜'
        Add-WtScheduleField allDay '' (New-WtScheduleCheck '하루 종일' ($Occurrence -and $Occurrence.AllDay))
        Add-WtScheduleRange start end '시각' $(if ($Occurrence -and -not $Occurrence.AllDay) { $Occurrence.Start.ToString('HH:mm', $script:inv) } else { (Get-WtWorkHours)['work.start'] }) $(if ($Occurrence -and -not $Occurrence.AllDay -and $Occurrence.End -gt $Occurrence.Start) { $Occurrence.End.ToString('HH:mm', $script:inv) } else { '' }) '시작 시각' '끝 시각'
        $repeat = if ($Occurrence) { Get-WtRepeatLabel $Occurrence.Entry.Repeat } else { '없음' }; if (-not $repeat) { $repeat = '없음' }
        $repeatOptions = @('없음', '매일', '매주', '격주', '매월'); if ($repeat -notin $repeatOptions) { $repeatOptions += $repeat }
        Add-WtScheduleField repeat '반복' (New-WtScheduleCombo $repeatOptions $repeat)
        Add-WtScheduleField until '끝나는 날' (New-WtScheduleInput $(if ($Occurrence -and $Occurrence.Entry.Repeat.Until) { ConvertTo-WtDateText $Occurrence.Entry.Repeat.Until } else { '' }))
        $alarm = if (-not $Occurrence) { Get-WtScheduleDefaultAlarmText } elseif (@($Occurrence.Alarms).Count) { Format-WtAlarm $Occurrence.Alarms[0] } else { '없음' }
        $alarmOptions = @($script:alarmChoices.Keys); if ($alarm -notin $alarmOptions) { $alarmOptions += $alarm }
        Add-WtScheduleField alarm '알람' (New-WtScheduleCombo $alarmOptions $alarm)
        Add-WtScheduleAlarmMore $Occurrence
        Add-WtScheduleField tags '태그' (New-WtScheduleInput $(if ($Occurrence) { @($Occurrence.Entry.Tags) -join ', ' } else { '' }))
        $script:form.Fields.tags.ToolTip = '쉼표로 나눠 씁니다. 예: 점검, 작업'
        $script:form.Fields.allDay.Add_Click({ Update-WtScheduleFormFields }); $script:form.Fields.repeat.Add_SelectionChanged({ Update-WtScheduleFormFields })
        foreach ($key in 'date', 'endDate') { $script:form.Fields[$key].Add_TextChanged({ Update-WtScheduleFormFields }) }
    } else {
        $freq = if ($entry) { switch ($entry.routine.freq) { daily { '매일' }; weekly { '요일' }; hourly { '시간마다' } } } else { '매일' }
        Add-WtScheduleField freq '주기' (New-WtScheduleCombo @('매일', '요일', '시간마다') $freq)
        $week = [Windows.Controls.Primitives.UniformGrid]::new(); Set-WtStyle $week 'Schedule.DayRow'; $dayNames = @('월', '화', '수', '목', '금', '토', '일')
        for ($i = 1; $i -le 7; $i++) {
            $dayButton = [Windows.Controls.Primitives.ToggleButton]::new(); Set-WtStyle $dayButton 'Schedule.DayToggle'
            $dayButton.Content = $dayNames[$i - 1]; $dayButton.IsChecked = [bool]($entry -and $i -in @($entry.routine.days)); $dayButton.Tag = $i
            $dayButton.ToolTip = "$($dayNames[$i - 1])요일"
            [Windows.Automation.AutomationProperties]::SetName($dayButton, $dayNames[$i - 1])
            [Windows.Automation.AutomationProperties]::SetAutomationId($dayButton, "Schedule-day-$i"); [void]$week.Children.Add($dayButton)
        }
        Add-WtScheduleField days '요일' $week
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
    $save.Add_Click({ Save-WtScheduleForm }); $cancel.Add_Click({ Show-WtScheduleDay }); $delete.Add_Click({ Remove-WtScheduleForm })
    Register-WtFormSaveKeys $body { Save-WtScheduleForm }
    foreach ($key in $script:timeKeys) { if ($script:form.Fields[$key]) { Register-WtTimeInput $script:form.Fields[$key] } }
    Update-WtScheduleFormFields; $script:detail.Content = $body
    $script:form.Initial = Get-WtScheduleFormState   # 떠날 때 이 값과 다르면 묻는다
    if ($script:side.Rail.Visibility -eq 'Visible') { $script:side.Open.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
    [void]$script:detail.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{
            $f = $script:form
            if ($f -and $f.Fields.title.IsVisible -and -not $f.Fields.title.IsKeyboardFocusWithin) { [void]$f.Fields.title.Focus() }
        })
}

# ---- 폼을 떠날 때 묻기 (11-22 실사용 보고 2)

function Get-WtScheduleFormState {
    $f = $script:form; if (-not $f) { return '' }
    Get-WtFormState $f.Fields
}
function Test-WtScheduleFormDirty {
    $f = $script:form
    [bool]($f -and $null -ne $f.Initial -and (Get-WtScheduleFormState) -cne $f.Initial)
}

function Confirm-WtScheduleFormLeave {
    if (-not (Test-WtScheduleFormDirty)) { return $true }
    $f = $script:form
    $kindName = if ($f.Kind -eq 'routine') { '루틴' } else { '일정' }
    $original = if ($f.Occurrence) { [string]$f.Occurrence.Title } elseif ($f.Id) { [string]$f.LinkSubject } else { '' }
    $text = if ($f.Id -and $original) { "「$original」 ${kindName}에서 고친 내용이 저장되지 않았습니다." } else { "새 ${kindName}에 쓴 내용이 저장되지 않았습니다." }
    switch (Read-WtSaveChoice $text) {
        'save' { Save-WtScheduleForm; return $null -eq $script:form }
        'discard' { Show-WtScheduleDay; return $true }
        default { return $false }
    }
}
function Update-WtScheduleFormFields {
    if (-not $script:form) { return }; $f = $script:form
    if ($f.Kind -eq 'event') {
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
function Set-WtScheduleFormError([string]$Key, [string]$Message, [switch]$Notice) {
    $script:form.Errors[$Key].Text = $Message; $script:form.Errors[$Key].Visibility = 'Visible'
    [Windows.Automation.AutomationProperties]::SetHelpText($script:form.Fields[$Key], $Message)
    if (-not $Notice) { Set-WtInputError $script:form.Fields[$Key] $Message; [void](Set-WtInputFocus $script:form.Fields[$Key]) }
}
function Save-WtScheduleForm([string]$Scope) {
    $f = $script:form; if (-not $f) { return }
    foreach ($errorText in $f.Errors.Values) { $errorText.Text = ''; $errorText.Visibility = 'Collapsed' }
    foreach ($field in $f.Fields.Values) { Set-WtInputError $field '' }
    foreach ($key in $script:timeKeys) { if ($f.Fields[$key]) { Update-WtTimeInput $f.Fields[$key] } }
    $fields = $f.Fields
    if (-not $fields.title.Text.Trim()) { Set-WtScheduleFormError title '제목을 입력하세요.'; return }
    try {
        if ($f.Kind -eq 'event') {
            $date = ConvertFrom-WtDateText $fields.date.Text
            if (-not $date) { Set-WtScheduleFormError date '날짜를 확인하세요.'; return }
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
                if (($tags -join '|') -cne (@($f.Occurrence.Entry.Tags) -join '|')) { Set-WtScheduleFormError tags '태그는 이후 모두를 골라 바꾸세요.'; return }
                $patch.Remove('repeat'); $patch.Remove('tags'); $result = Set-WtScheduleOccurrence $f.Store -Id $f.Id -OriginalDate (ConvertTo-WtDateText $f.Occurrence.Original) -Patch $patch
            } elseif ($Scope -eq '이후 모두') {
                $result = Save-WtScheduleItem $f.Store $patch -Id $f.Id -FromDate (ConvertTo-WtDateText $f.Occurrence.Original)
            } else { $result = Save-WtScheduleItem $f.Store $patch -Id $f.Id }
        } else {
            $freq = switch ($fields.freq.SelectedItem) { 매일 { 'daily' }; 요일 { 'weekly' }; 시간마다 { 'hourly' } }
            $rule = @{ freq = $freq; workdaysOnly = [bool]$fields.workdays.IsChecked }
            if ($freq -ne 'hourly') {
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
    if (($OpenArgs.Id -or $OpenArgs.Date) -and -not (Confirm-WtScheduleFormLeave)) { return }
    if ($OpenArgs.View -cin $script:viewModes) {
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
function Invoke-WtScheduleAlarmTick([datetime]$Now = (Get-Date)) {
    $stamp = Get-WtStamp $Now
    $data = Get-WtScheduleData
    if ($data.Error) { throw $data.Error }
    if (-not $data.Entries.Count) { $script:alarmPrevious = $stamp; return @() }
    if (-not $script:alarmState) { $script:alarmState = Open-WtScheduleAlarmStore }
    $state = if ($script:alarmState.State -eq 'error') { $null } else { $script:alarmState }
    $result = Get-WtScheduleAlarms -Now $stamp -Previous $script:alarmPrevious -Entries $data.Entries -StateStore $state `
        -Late ([int](Get-WtSetting 'schedule.alarmLate')) -AllDayAt ([string](Get-WtSetting 'schedule.alarmAllDay'))
    $script:alarmPrevious = $stamp
    if (-not $result.Success -or -not $result.Alarms.Count) { return @() }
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

Register-WtAddon -Id 'schedule' -Title '일정' -Icon 0xE787 -Group '일과' -Order 20 -WarmUp Full -BadgeKind count -BadgeToolTip '남은 일 {0}' -StatusItems { Get-WtScheduleStatusItems } -Badge { (Get-WtScheduleDueSummary -ForBadge).Count } -NewView { New-WtScheduleView } -Refresh { param($view) Update-WtScheduleView -Reenter } -HomeCards @(@{ Slot = 'head'; Order = 10; Card = { New-WtNextEventHomeLine } }, @{ Slot = 'main'; Order = 10; Card = { New-WtScheduleHomeCards } }, @{ Slot = 'side'; Order = 20; Card = { New-WtRoutineHomeCard } }) -CalendarHost -OnOpen { param($OpenArgs) Open-WtScheduleArgs $OpenArgs } -OnExit { if ($script:homeTimer) { $script:homeTimer.Stop() } } -ConfirmExit @{ Pending = { Test-WtScheduleFormDirty }; Confirm = { Confirm-WtScheduleFormLeave } } -Tick { param($Now) [void](Invoke-WtScheduleAlarmTick $Now) } -TickSeconds 15 -SettingRows { New-WtScheduleAlarmSettingRows } -ImportLegacy { param($folder) Import-WtScheduleLegacy $folder }-Shortcuts @(@('PageUp / PageDown', '달력 칸 · 표에서 이전 달 / 다음 달'), @('Enter / Space', '표에서 줄 열기 / 체크'), @('Enter / Ctrl+S', '편집 폼 저장 (Enter는 한 줄 칸에서)')) -Help @('보기는 할 일 · 달력 · 표 · 루틴 네 가지입니다. 할 일은 기한 지남 · 오늘 · 마감 임박만 모아 보여 줍니다.', '달력에서 일정과 반복 일정을 확인합니다. 여러 날 일정은 이어진 막대로 보입니다.', '일정 줄의 체크 상자로 끝낸 회차를 표시합니다.', '일정 · 루틴 편집 폼 아래에서 메모를 붙입니다. 붙인 줄 끝의 메모 아이콘을 누르면 그 메모가 창으로 떠서 그 자리에서 읽고 고칩니다(여럿이면 먼저 고릅니다).', '찾기: 낱말 · #태그 · title: · 2026-11-05 · 2026-10-01..2026-10-31 · is:done · is:open · is:routine, 빼기는 -, 또는은 OR, 묶음은 ( ).', '날짜를 우클릭해 회사 휴무를 지정하거나 휴가를 넣습니다(근태). 개인 휴무는 설정 → 휴무일에서 넣고, 공휴일은 앱이 해마다 채웁니다.')
Export-ModuleMember -Function Format-WtAlarm, Get-WtRepeatLabel, Invoke-WtScheduleAlarmTick, Format-WtScheduleAlarmWhen
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\schedule\Schedule.psm1 끝 ----

# ---- addons\schedule\ScheduleData.psm1 ----
New-Module -Name 'WorkTool.addon.schedule.ScheduleData' -ScriptBlock {
# 일정 데이터 (화면 없음): 형식 검사 · schema 1 → 2 이전 · 예전 CSV 가져오기(합치기) · 반복 펼치기. 화면은 Schedule.psm1.
# 형식과 규칙 전체: docs/plans/schedule-attendance-design.md 「일정 형식」. 공통 틀(날짜 모양 · 지운 표시 · 합치기)은 core\Records.psm1
# 저장소 schedule.json (schema 2). 항목:
#   id       한 번 정하면 바꾸지 않는다. 새로 = 12자리 16진수, 예전 CSV의 id(s1 등)는 그대로
#   kind     "event"(일정). 모르는 값이면 읽기 전용 (2차 후보: task 할 일 · oncall 당번)
#   title · note   글 (비면 "")
#   start    { date, time }. time = null이면 하루 종일
#   end      { date, time } 또는 null. null이면 시작과 같은 날(시각 있는 일정은 그 시각 하나). 끝 날짜는 그날 포함.
#            하루 종일이면 end.time도 null, 시각 있는 일정이면 end.time도 있어야 한다. 밤을 넘기면 끝 날짜가 다음 날이다
#   repeat   null 또는 { freq, interval, days, monthDay, nth, until, count, skip, changes } (RFC 5545 반복 규칙 일부를 칸으로)
#              freq daily · weekly · monthly · yearly / interval 1 이상(2 = 격주 · 두 달마다) / days ["mon" … "sun"] 또는 null
#              monthDay 1~31 · -1(말일), 그 날이 없는 달은 건너뛴다 / nth 1~5 · -1(마지막): 그 달 몇째 days 요일
#              until 그날 포함 · count 회차 수. 둘 다 null이면 끝없음
#              skip [원래 날짜] 빠지는 회차 / changes { "원래 날짜": { start · end · title · note · alarms 중 바뀐 칸 } } 그 회차만 바뀜
#              주는 월요일에 시작한다(격주를 셀 때). 회차 하나는 "<id>@<원래 날짜>"로 가리킨다
#   alarms   [ { before: 분 } ]. 시작 몇 분 전(하루 종일은 그날 0시 기준). before가 null이면 꺼진 알람, before가 없는 알람(더 새 앱의 모양)은 울리지 않는다
#   tags     [ 글 ]
#   links    [ { page, key, date } ] 선택 칸. 다른 탭 항목(메모 등)과의 연결. date = 회차의 원래 날짜 | null(모든 회차). 루틴도 같은 칸(늘 null). 설계 13장
#   rev      사람이 고친 횟수(0부터, 고칠 때마다 +1, core\Records.psm1 Set-WtItemEdited). 다시 가져오기가 「이 앱에서 고쳤는지」를 이것으로 본다
#   created · updated · deleted   앱이 찍는 시각. deleted가 있으면 지운 항목(목록에서 숨김, 90일 뒤 { id, deleted }만 남김)
#   origin   null 또는 { from: "winforms-csv", at, rev, row: 예전 CSV 줄 그대로, via: "schema1" · prev: 올리기 전 항목(1단계 WPF 파일에서 올렸을 때),
#            dupOf: 예전 데이터 안에서 id가 겹쳐 따로 남긴 줄의 원래 id }
#   숫자 범위: before 0~527040 · interval 1~999 · count 1~9999 (밖이면 그 항목만 고칠 항목). 날짜는 1900~2199년
# 저장은 저장소 핸들로만 한다(Get-WtScheduleData의 Store → Save-WtScheduleItems). 읽지 못한 파일 · 읽은 뒤 바뀐 파일에는 쓰지 않는다
# 읽기 규칙: 모르는 칸 · 맨 위 키는 그대로 둔다. 모르는 kind · freq · 요일 코드가 든 항목은 읽기 전용(계산 · 알람에서 뺌),
#   날짜를 못 읽는 항목은 「고칠 항목」. 두 경우 모두 저장할 때 그대로 쓰고, 나머지 항목은 평소대로 쓴다.
# 울린 알람 · 다시 알림 같은 앱 상태는 이 파일에 두지 않는다 (2단계: 따로 상태 파일. 잃어도 데이터는 멀쩡하다)

$ErrorActionPreference = 'Stop'

$script:schema = 2
$script:kinds = @('event')
$script:freqs = @('daily', 'weekly', 'monthly', 'yearly')
$script:dayCodes = @('sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat')   # [DayOfWeek] 순서
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:cache = $null
$script:lastImport = $null
$script:limits = @{ before = @(0, 527040); interval = @(1, 999); count = @(1, 9999) }   # before: 366일(분)까지
<#
예전 schedule.csv의 칸 하나가 정하는 항목 칸 (다시 가져올 때 이 경로만 기존 항목에 옮긴다. 나머지 칸은 건드리지 않는다).
Date는 매주 반복의 요일도 정한다. LastAlarm · Updated는 데이터로 옮기지 않으므로 경로가 없다(origin.row에만 남는다).
목록 칸의 소유: alarms는 첫 원소의 before만(예전 앱은 알람이 하나뿐이다. 다른 원소 · 첫 원소의 다른 칸은 이 앱 · 더 새 앱의 것),
  예전 앱에서 알람을 끄면 첫 원소의 before가 null(꺼진 알람)이 된다. repeat.days는 요일 글 목록이라 통째로 소유한다.
  tags · repeat.skip은 CSV가 소유하지 않는다
#>
$script:csvOwned = @{
    Date = @('start.date', 'repeat.days'); Time = @('start.time'); Title = @('title'); Note = @('note')
    Alarm = @('alarms[0].before'); Repeat = @('repeat.freq', 'repeat.interval', 'repeat.days')
}

# ---- 읽기 · 쓰기
function Open-WtScheduleStore {
    Open-WtStore -Name 'schedule' -Schema $script:schema -Migrate { param($doc, $from) Update-WtScheduleSchema $doc $from }
}

<#
항목을 저장한다. 읽은 핸들(Get-WtScheduleData의 Store)과, 그 핸들의 Items를 고친 목록을 넘긴다(모르는 칸 · null · 깨진 항목이 그대로 남게).
읽지 못한 파일 · 그 핸들로 읽은 뒤 바뀐 파일(같은 핸들로 누가 먼저 저장한 경우 포함)에는 쓰지 않고 예외를 올린다(Save-WtStore, 낙관적 잠금).
캐시의 항목 객체는 화면 · 홈 카드가 같이 보므로 고칠 항목은 Copy-WtItem으로 복사해서 고친다. 지운 지 오래된 항목은 { id, deleted }만 남긴다.
저장한 뒤에는 Get-WtScheduleData로 다시 받는다(이 핸들은 더 쓸 수 없다)
#>
function Save-WtScheduleItems($Store, [object[]]$Items) {
    [void](Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems @($Items)))
    $script:cache = $null
}

<#
화면 · 홈 카드가 같이 쓰는 읽은 결과. 파일이 바뀌지 않았으면 다시 읽지 않는다. 못 읽어도 예외를 올리지 않는다(화면이 오류를 보여 준다).
@{ Store = 저장소 핸들(저장할 때 넘긴다); Items = 저장된 그대로(null · 깨진 항목 포함, 저장할 때 이것을 고친다)
   Entries = 항목마다 ConvertFrom-WtScheduleItem (Items와 같은 순서); Error = 못 읽은 이유 | $null }
#>
function Get-WtScheduleData {
    Get-WtConvertedStore -Name 'schedule' -Schema $script:schema -Convert ${function:ConvertFrom-WtScheduleItem} -Cache ([ref]$script:cache) -Migrate ${function:Update-WtScheduleSchema}
}

# ---- 항목 하나 읽기
function Test-WtSchObject($Value) { $null -ne $Value -and $Value -isnot [string] -and $Value -isnot [ValueType] -and $Value -isnot [array] }

function Get-WtSchPairs($Object) {
    if ($null -eq $Object) { return }
    if ($Object -is [Collections.IDictionary]) { foreach ($k in @($Object.Keys)) { [pscustomobject]@{ Name = [string]$k; Value = $Object[$k] } } }
    else { foreach ($p in @($Object.PSObject.Properties)) { [pscustomobject]@{ Name = $p.Name; Value = $p.Value } } }
}

function Read-WtSchPoint($Point, [string]$What) {
    if (-not (Test-WtSchObject $Point)) { return @{ Problem = "${What} 모양이 틀렸습니다" } }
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
start · end → 계산용 시간 @{ Start; End; AllDay; LastDay; Problem }
  하루 종일: Start = 첫날 0시, End = 끝날 0시(그날 포함). 시각 있는 일정: 실제 시각(끝이 없으면 End = Start)
  LastDay: 걸친 마지막 날. 시각 있는 일정이 다음 날 0시에 끝나면 그 앞날이다
#>
function Get-WtSchTiming($StartPoint, $EndPoint) {
    $s = Read-WtSchPoint $StartPoint '시작'
    if ($s.Problem) { return @{ Problem = $s.Problem } }
    $allDay = $null -eq $s.Time
    $start = if ($allDay) { $s.Date } else { $s.Date + $s.Time }
    $end = $start
    if ($null -ne $EndPoint) {
        $e = Read-WtSchPoint $EndPoint '끝'
        if ($e.Problem) { return @{ Problem = $e.Problem } }
        if (($null -eq $e.Time) -ne $allDay) { return @{ Problem = '시작과 끝 중 한쪽에만 시각이 있습니다' } }
        $end = if ($allDay) { $e.Date } else { $e.Date + $e.Time }
        if ($end -lt $start) { return @{ Problem = '끝이 시작보다 이릅니다' } }
    }
    $last = if ($allDay) { $end } elseif ($end -gt $start -and $end.TimeOfDay -eq [timespan]::Zero) { $end.AddDays(-1) } else { $end.Date }
    @{ Start = $start; End = $end; AllDay = $allDay; LastDay = $last.Date; Problem = '' }
}

function Read-WtSchAlarms($Alarms) {
    $list = [Collections.Generic.List[int]]::new()
    $options = [Collections.Generic.List[object]]::new()
    foreach ($a in @($Alarms)) {
        if ($null -eq $a) { continue }
        if (-not (Test-WtSchObject $a)) { return @{ List = @(); Options = @(); Problem = "알람 모양이 틀렸습니다: '$a'" } }
        $b = Get-WtField $a 'before'
        if ($null -eq $b) { continue }
        $m = ConvertFrom-WtWhole $b $script:limits.before[0] $script:limits.before[1]
        if ($null -eq $m) { return @{ List = @(); Options = @(); Problem = "알람을 읽지 못했습니다(0~$($script:limits.before[1])분 정수): '$b'" } }
        $list.Add([int]$m)
        $options.Add((Read-WtSchAlarmOptions $a))
    }
    @{ List = $list.ToArray(); Options = $options.ToArray(); Problem = '' }
}

function Read-WtSchAlarmOptions($Alarm) {
    $sound = Get-WtField $Alarm 'sound'
    $snooze = ConvertFrom-WtWhole (Get-WtField $Alarm 'snooze') 1 1440
    $late = ConvertFrom-WtWhole (Get-WtField $Alarm 'late') 0 1440
    $dayAt = Get-WtField $Alarm 'allDayAt'
    [pscustomobject]@{
        Sound = $(if ($sound -is [bool]) { $sound } else { $null })
        Snooze = $(if ($null -ne $snooze) { [int]$snooze } else { $null })
        Late = $(if ($null -ne $late) { [int]$late } else { $null })
        AllDayAt = $(if ($dayAt -is [string]) { ConvertFrom-WtTimeText $dayAt } else { $null })
    }
}

function Read-WtSchRepeat($Repeat) {
    if (-not (Test-WtSchObject $Repeat)) { return @{ State = 'broken'; Problem = '반복 규칙 모양이 틀렸습니다' } }
    $freq = [string]$Repeat.freq
    if ($script:freqs -cnotcontains $freq) { return @{ State = 'readonly'; Problem = "새 버전의 반복입니다: '$freq'" } }
    $rule = @{ Freq = $freq; Interval = 1; Days = [Collections.Generic.List[DayOfWeek]]::new(); MonthDay = $null; Nth = $null
        Until = $null; Count = $null; Skip = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal); Changes = @{}; RawChanges = $null }
    $raw = Get-WtField $Repeat 'interval'
    if ($null -ne $raw) {
        $v = ConvertFrom-WtWhole $raw $script:limits.interval[0] $script:limits.interval[1]
        if ($null -eq $v) { return @{ State = 'broken'; Problem = "반복 간격을 읽지 못했습니다(1~$($script:limits.interval[1]) 정수): '$raw'" } }
        $rule.Interval = [int]$v
    }
    if ($null -ne $Repeat.days) {
        foreach ($c in @($Repeat.days)) {
            $i = [Array]::IndexOf($script:dayCodes, [string]$c)
            if ($i -lt 0) { return @{ State = 'readonly'; Problem = "새 버전의 요일 표시입니다: '$c'" } }
            if (-not $rule.Days.Contains([DayOfWeek]$i)) { $rule.Days.Add([DayOfWeek]$i) }
        }
    }
    $raw = Get-WtField $Repeat 'monthDay'
    if ($null -ne $raw) {
        $v = ConvertFrom-WtWhole $raw -1 31
        if ($freq -ne 'monthly' -or $null -eq $v -or $v -eq 0) { return @{ State = 'broken'; Problem = "날짜 반복(monthDay)을 읽지 못했습니다: '$raw'" } }
        $rule.MonthDay = [int]$v
    }
    $raw = Get-WtField $Repeat 'nth'
    if ($null -ne $raw) {
        $v = ConvertFrom-WtWhole $raw -1 5
        if ($freq -ne 'monthly' -or $null -eq $v -or $v -eq 0 -or -not $rule.Days.Count -or $null -ne $rule.MonthDay) {
            return @{ State = 'broken'; Problem = "몇째 요일 반복(nth)을 읽지 못했습니다: '$raw'" }
        }
        $rule.Nth = [int]$v
    }
    if ($null -ne $Repeat.until) {
        $rule.Until = ConvertFrom-WtDateText ([string]$Repeat.until)
        if ($null -eq $rule.Until) { return @{ State = 'broken'; Problem = "반복 끝나는 날을 읽지 못했습니다: '$($Repeat.until)'" } }
    }
    $count = Get-WtField $Repeat 'count'
    if ($null -ne $count) {
        $v = ConvertFrom-WtWhole $count $script:limits.count[0] $script:limits.count[1]
        if ($null -eq $v) { return @{ State = 'broken'; Problem = "반복 횟수를 읽지 못했습니다(1~$($script:limits.count[1]) 정수): '$count'" } }
        if ($null -ne $rule.Until) { return @{ State = 'broken'; Problem = '반복 끝나는 날과 횟수가 둘 다 있습니다' } }
        $rule.Count = [int]$v
    }
    foreach ($k in @($Repeat.skip)) {
        if ($null -eq $k) { continue }
        if ($null -eq (ConvertFrom-WtDateText ([string]$k))) { return @{ State = 'broken'; Problem = "건너뛸 회차 날짜를 읽지 못했습니다: '$k'" } }
        [void]$rule.Skip.Add([string]$k)
    }
    if ($null -ne $Repeat.changes) {
        if (-not (Test-WtSchObject $Repeat.changes)) { return @{ State = 'broken'; Problem = '회차 바꿈(changes) 모양이 틀렸습니다' } }
        $rule.RawChanges = $Repeat.changes
    }
    @{ Rule = $rule; State = 'ok'; Problem = '' }
}

function Read-WtSchChange($Entry, [string]$Key, $Change) {
    if (-not (Test-WtSchObject $Change)) { return @{ Problem = "회차 $Key 바꿈 모양이 틀렸습니다" } }
    $c = @{ Timing = $null; Title = $null; Note = $null; Alarms = $null; AlarmOptions = $null; Problem = '' }
    $ps = @{}
    foreach ($p in (Get-WtSchPairs $Change)) { $ps[$p.Name] = $p }
    if ($ps['start'] -or $ps['end']) {
        $sp = if ($ps['start']) { $ps['start'].Value } else { @{ date = $Key; time = $Entry.Item.start.time } }
        if ($ps['end']) { $ep = $ps['end'].Value }
        else {
            $st = Get-WtSchTiming $sp $null
            if ($st.Problem) { return @{ Problem = "회차 $Key 바꿈: $($st.Problem)" } }
            $ep = $null
            if ($st.AllDay -and $Entry.AllDay -and $Entry.LastDay -gt $Entry.Start.Date) {
                $ep = @{ date = ConvertTo-WtDateText ($st.Start.AddDays(($Entry.LastDay - $Entry.Start.Date).Days)); time = $null }
            } elseif (-not $st.AllDay -and -not $Entry.AllDay -and $Entry.End -gt $Entry.Start) {
                $ne = $st.Start + ($Entry.End - $Entry.Start)
                $ep = @{ date = ConvertTo-WtDateText $ne; time = $ne.ToString('HH:mm', $script:inv) }
            }
        }
        $t = Get-WtSchTiming $sp $ep
        if ($t.Problem) { return @{ Problem = "회차 $Key 바꿈: $($t.Problem)" } }
        $c.Timing = $t
    }
    if ($ps['title']) { $c.Title = [string]$ps['title'].Value }
    if ($ps['note']) { $c.Note = [string]$ps['note'].Value }
    if ($ps['alarms']) {
        $al = Read-WtSchAlarms $ps['alarms'].Value
        if ($al.Problem) { return @{ Problem = "회차 $Key 바꿈: $($al.Problem)" } }
        $c.Alarms = $al.List
        $c.AlarmOptions = $al.Options
    }
    $c
}

<#
저장된 항목 하나 → 화면 · 계산용 값. 저장 파일은 바꾸지 않는다(Item에 원래 객체가 그대로 있다).
State: ok(계산 · 알람에 씀) · readonly(새 버전의 값이 있어 읽기만) · broken(고칠 항목) · deleted(지운 항목)
나머지: Id · Kind · Title · Note · Start · End · AllDay · LastDay · Repeat(규칙 | $null) · Alarms(int[]) · AlarmOptions(Alarms와 같은 자리의
덮어쓰기 값 @{ Sound; Snooze; Late; AllDayAt }, Read-WtSchAlarmOptions) · Tags · Links([{ Page, Key, Date }]) · Problem(이유)
#>
function ConvertFrom-WtScheduleItem($Item) {
    $e = [ordered]@{ Id = ''; Item = $Item; State = 'ok'; Problem = ''; Kind = ''; Title = ''; Note = ''
        Start = $null; End = $null; AllDay = $true; LastDay = $null; Repeat = $null; Alarms = @(); AlarmOptions = @(); Tags = @(); Links = @() }
    if (Test-WtDeleted $Item) { $e.Id = [string]$Item.id; $e.State = 'deleted'; return [pscustomobject]$e }
    if (-not (Test-WtSchObject $Item)) { $e.State = 'broken'; $e.Problem = '항목 모양이 틀렸습니다'; return [pscustomobject]$e }
    $e.Id = [string]$Item.id; $e.Kind = [string]$Item.kind; $e.Title = [string]$Item.title; $e.Note = [string]$Item.note
    $e.Tags = @(foreach ($t in @($Item.tags)) { if ($null -ne $t -and "$t" -ne '') { [string]$t } })
    $e.Links = @(Read-WtSchLinks $Item)
    $problem = ''
    $timing = Get-WtSchTiming $Item.start $Item.end
    if ($timing.Problem) { $problem = $timing.Problem }
    else { $e.Start = $timing.Start; $e.End = $timing.End; $e.AllDay = $timing.AllDay; $e.LastDay = $timing.LastDay }
    if ($script:kinds -cnotcontains $e.Kind) { $e.State = 'readonly'; $e.Problem = "새 버전의 일정 종류입니다: '$($e.Kind)'"; return [pscustomobject]$e }
    if ($null -ne $Item.repeat) {
        $r = Read-WtSchRepeat $Item.repeat
        if ($r.State -eq 'readonly') { $e.State = 'readonly'; $e.Problem = $r.Problem; return [pscustomobject]$e }
        if ($r.State -eq 'broken' -and -not $problem) { $problem = $r.Problem }
        if ($r.State -eq 'ok') { $e.Repeat = $r.Rule }
    }
    if (-not $e.Id -and -not $problem) { $problem = 'id가 없습니다' }
    $common = Get-WtRecordProblem $Item
    if ($common -and -not $problem) { $problem = $common }
    $al = Read-WtSchAlarms $Item.alarms
    if ($al.Problem -and -not $problem) { $problem = $al.Problem }
    $e.Alarms = $al.List
    $e.AlarmOptions = $al.Options
    if (-not $problem -and $e.Repeat -and $e.Repeat.RawChanges) {
        $entryView = [pscustomobject]$e
        foreach ($p in @(Get-WtSchPairs $e.Repeat.RawChanges)) {
            if ($null -eq (ConvertFrom-WtDateText $p.Name)) { $problem = "바꾼 회차 날짜를 읽지 못했습니다: '$($p.Name)'"; break }
            $original = ConvertFrom-WtDateText $p.Name
            if ($e.Repeat.Skip.Contains($p.Name) -or -not (Get-WtRepeatDates $e.Repeat $e.Start $original $original).Count) { continue }
            $c = Read-WtSchChange $entryView $p.Name $p.Value
            if ($c.Problem) { $problem = $c.Problem; break }
            $e.Repeat.Changes[$p.Name] = $c
        }
    }
    if ($problem) { $e.State = 'broken'; $e.Problem = $problem }
    [pscustomobject]$e
}

# ---- 반복 펼치기
function Get-WtSchMonthDates($Rule, [datetime]$First, [datetime]$Start) {
    $dim = [datetime]::DaysInMonth($First.Year, $First.Month)
    $list = [Collections.Generic.List[datetime]]::new()
    if ($null -ne $Rule.MonthDay) {
        $day = if ($Rule.MonthDay -eq -1) { $dim } else { $Rule.MonthDay }
        if ($day -le $dim) { $list.Add($First.AddDays($day - 1)) }
    } elseif ($null -ne $Rule.Nth) {
        foreach ($dow in $Rule.Days) {
            if ($Rule.Nth -eq -1) {
                $last = $First.AddDays($dim - 1)
                $list.Add($last.AddDays(-(([int]$last.DayOfWeek - [int]$dow + 7) % 7)))
            } else {
                $d = $First.AddDays(([int]$dow - [int]$First.DayOfWeek + 7) % 7 + 7 * ($Rule.Nth - 1))
                if ($d.Month -eq $First.Month) { $list.Add($d) }
            }
        }
    } elseif ($Rule.Days.Count) {
        for ($i = 0; $i -lt $dim; $i++) { $d = $First.AddDays($i); if ($Rule.Days.Contains($d.DayOfWeek)) { $list.Add($d) } }
    } elseif ($Start.Day -le $dim) {
        $list.Add($First.AddDays($Start.Day - 1))
    }
    $list.Sort()
    , $list
}

<#
반복의 원래 날짜들: $Start(첫 회차 날짜)부터 규칙대로 센 날짜 중 $From ~ $To(그날 포함) 안의 것, 오름차순.
until은 그날 포함, count는 회차 수(건너뛴 회차도 센다. RFC 5545와 같다). 없는 날(31일 · 2월 29일)은 회차가 아니고 세지도 않는다.
skip(건너뛰기)은 여기서 빼지 않는다(Get-WtScheduleOccurrences가 뺀다)
#>
function Get-WtRepeatDates($Rule, [datetime]$Start, [datetime]$From, [datetime]$To) {
    $s = $Start.Date
    $lo = $From.Date
    $limit = $To.Date
    if ($null -ne $Rule.Until -and $Rule.Until -lt $limit) { $limit = $Rule.Until }
    $out = [Collections.Generic.List[datetime]]::new()
    if ($limit -lt $s -or $limit -lt $lo) { return , $out }
    $count = $Rule.Count
    $step = [int]$Rule.Interval
    $n = 0
    switch ($Rule.Freq) {
        'daily' {
            $k = 0
            if ($lo -gt $s) { $k = [int][Math]::Ceiling(($lo - $s).Days / $step) }
            while ($true) {
                $d = $s.AddDays($k * $step)
                if ($d -gt $limit -or ($null -ne $count -and $k -ge $count)) { break }
                if ($d -ge $lo) { $out.Add($d) }
                $k++
            }
        }
        'weekly' {
            $days = if ($Rule.Days.Count) { @($Rule.Days) } else { @($s.DayOfWeek) }
            $offsets = @($days | ForEach-Object { ([int]$_ + 6) % 7 } | Sort-Object -Unique)
            $week0 = $s.AddDays(-(([int]$s.DayOfWeek + 6) % 7))
            $w = 0
            if ($lo -gt $week0) {
                $cycles = [int][Math]::Floor(($lo - $week0).Days / (7 * $step))
                $w = $cycles * $step
                if ($cycles -gt 0 -and $null -ne $count) {
                    $n = $cycles * $offsets.Count
                    foreach ($o in $offsets) { if ($week0.AddDays($o) -lt $s) { $n-- } }
                }
            }
            $stop = $false
            while (-not $stop) {
                $ws = $week0.AddDays(7 * $w)
                if ($ws -gt $limit) { break }
                foreach ($o in $offsets) {
                    $d = $ws.AddDays($o)
                    if ($d -lt $s) { continue }
                    if ($d -gt $limit) { $stop = $true; break }
                    $n++
                    if ($null -ne $count -and $n -gt $count) { $stop = $true; break }
                    if ($d -ge $lo) { $out.Add($d) }
                }
                $w += $step
            }
        }
        'monthly' {
            $base = [datetime]::new($s.Year, $s.Month, 1)
            $m = 0
            if ($null -eq $count) {
                $gap = ($lo.Year - $s.Year) * 12 + $lo.Month - $s.Month
                if ($gap -gt 0) { $m = [int]([Math]::Floor($gap / $step) * $step) }
            }
            $stop = $false
            while (-not $stop) {
                $first = $base.AddMonths($m)
                if ($first -gt $limit) { break }
                foreach ($d in (Get-WtSchMonthDates $Rule $first $s)) {
                    if ($d -lt $s) { continue }
                    if ($d -gt $limit) { $stop = $true; break }
                    $n++
                    if ($null -ne $count -and $n -gt $count) { $stop = $true; break }
                    if ($d -ge $lo) { $out.Add($d) }
                }
                $m += $step
            }
        }
        'yearly' {
            $y = 0
            if ($null -eq $count -and $lo.Year -gt $s.Year) { $y = [int]([Math]::Floor(($lo.Year - $s.Year) / $step) * $step) }
            while ($s.Year + $y -le $limit.Year) {
                $year = $s.Year + $y
                $y += $step
                if ($s.Month -eq 2 -and $s.Day -eq 29 -and -not [datetime]::IsLeapYear($year)) { continue }
                $d = [datetime]::new($year, $s.Month, $s.Day)
                if ($d -gt $limit) { break }
                $n++
                if ($null -ne $count -and $n -gt $count) { break }
                if ($d -ge $lo) { $out.Add($d) }
            }
        }
    }
    , $out
}

function New-WtSchOccurrence($Entry, [datetime]$Original, $Change) {
    $shift = $Original.Date - $Entry.Start.Date
    $o = [ordered]@{ Key = "$($Entry.Id)@$(ConvertTo-WtDateText $Original)"; Entry = $Entry; Original = $Original.Date
        Start = $Entry.Start + $shift; End = $Entry.End + $shift; LastDay = $Entry.LastDay + $shift; AllDay = $Entry.AllDay
        Title = $Entry.Title; Note = $Entry.Note; Alarms = $Entry.Alarms; AlarmOptions = $Entry.AlarmOptions; Changed = $false }
    if ($Change) {
        $o.Changed = $true
        if ($Change.Timing) { $o.Start = $Change.Timing.Start; $o.End = $Change.Timing.End; $o.LastDay = $Change.Timing.LastDay; $o.AllDay = $Change.Timing.AllDay }
        if ($null -ne $Change.Title) { $o.Title = $Change.Title }
        if ($null -ne $Change.Note) { $o.Note = $Change.Note }
        if ($null -ne $Change.Alarms) { $o.Alarms = $Change.Alarms; $o.AlarmOptions = $Change.AlarmOptions }
    }
    [pscustomobject]$o
}

<#
$From ~ $To(날짜, 그날 포함)와 겹치는 회차들. 계산할 수 있는 항목(State ok)만 쓴다. 시작 순서(같으면 하루 종일 먼저, 그다음 제목)
회차: Key("<id>@<원래 날짜>") · Entry · Original(원래 날짜) · Start · End · LastDay · AllDay · Title · Note · Alarms · AlarmOptions · Changed
여러 날에 걸친 회차는 시작이 범위 앞이어도 범위에 걸치면 들어간다. 다른 날로 옮긴 회차(changes)는 옮긴 날로 들어간다
#>
function Get-WtScheduleOccurrences([object[]]$Entries, [datetime]$From, [datetime]$To) {
    Get-WtReadValue ([Tuple]::Create('occurrences', [object]$Entries, $From.Date, $To.Date)) {
        $lo = $From.Date
        $hi = $To.Date
        $list = [Collections.Generic.List[object]]::new()
        foreach ($e in @($Entries)) {
            if ($null -eq $e -or $e.State -ne 'ok') { continue }
            if (-not $e.Repeat) {
                if ($e.Start.Date -le $hi -and $e.LastDay -ge $lo) { $list.Add((New-WtSchOccurrence $e $e.Start.Date $null)) }
                continue
            }
            $rule = $e.Repeat
            $span = ($e.LastDay - $e.Start.Date).Days
            $done = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            foreach ($d in (Get-WtRepeatDates $rule $e.Start $lo.AddDays(-$span) $hi)) {
                $key = ConvertTo-WtDateText $d
                [void]$done.Add($key)
                if ($rule.Skip.Contains($key)) { continue }
                $o = New-WtSchOccurrence $e $d $rule.Changes[$key]
                if ($o.Start.Date -le $hi -and $o.LastDay -ge $lo) { $list.Add($o) }
            }
            foreach ($key in @($rule.Changes.Keys)) {
                if ($done.Contains($key) -or $rule.Skip.Contains($key)) { continue }
                $c = $rule.Changes[$key]
                if (-not $c.Timing -or $c.Timing.Start.Date -gt $hi -or $c.Timing.LastDay -lt $lo) { continue }
                $d = ConvertFrom-WtDateText $key
                if (-not (Get-WtRepeatDates $rule $e.Start $d $d).Count) { continue }
                $list.Add((New-WtSchOccurrence $e $d $c))
            }
        }
        @($list | Sort-Object -Culture 'ko-KR' -Property @{ Expression = { $_.Start } }, @{ Expression = { -not $_.AllDay } }, @{ Expression = { $_.Title } }, @{ Expression = { $_.Key } })
    }
}

<#
$From부터 $Count일 동안 날마다의 회차 목록(목록의 목록). 여러 날에 걸친 회차는 걸친 날마다 들어간다.
하루 안에서는 하루 종일 · 앞날부터 이어진 것 → 시각 → 제목 순서
#>
function Get-WtScheduleDays([object[]]$Entries, [datetime]$From, [int]$Count, [object[]]$Occurrences) {
    $lo = $From.Date
    $buckets = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $Count; $i++) { $buckets.Add([Collections.Generic.List[object]]::new()) }
    if (-not $PSBoundParameters.ContainsKey('Occurrences')) { $Occurrences = @(Get-WtScheduleOccurrences $Entries $lo $lo.AddDays($Count - 1)) }
    foreach ($o in $Occurrences) {
        $a = [Math]::Max(0, ($o.Start.Date - $lo).Days)
        $b = [Math]::Min($Count - 1, ($o.LastDay - $lo).Days)
        for ($i = $a; $i -le $b; $i++) { $buckets[$i].Add($o) }
    }
    $result = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $Count; $i++) {
        if ($buckets[$i].Count -lt 2) { $result.Add($buckets[$i].ToArray()); continue }
        $day = $lo.AddDays($i)
        $result.Add(@($buckets[$i] | Sort-Object -Culture 'ko-KR' -Property @{ Expression = { -not $_.AllDay -and $_.Start.Date -ge $day } },
                @{ Expression = { if ($_.Start.Date -lt $day) { [timespan]::Zero } else { $_.Start.TimeOfDay } } }, @{ Expression = { $_.Title } }, @{ Expression = { $_.Key } }))
    }
    , $result.ToArray()
}

<#
달력 주마다 여러 날 회차(마지막 날이 시작 날보다 뒤)의 줄(lane)을 정한다. Start는 첫 주의 첫날, Weeks는 주 수.
조각 하나: Occ · Row(주) · A · B(그 주 안 시작 · 끝 칸 0~6) · Lane · FromPrev(앞 주에서 이어짐) · ToNext(다음 주로 이어짐)
시작이 이른 것 → 긴 것 → 제목 순으로, 그 주에서 걸친 칸이 모두 비어 있는 가장 낮은 줄을 받는다. 같은 주 안에서는 한 줄로 이어진다
#>
function Get-WtScheduleLanes([object[]]$Occurrences, [datetime]$Start, [int]$Weeks) {
    $first = $Start.Date
    $multi = @(foreach ($o in $Occurrences) { if ($null -ne $o -and $o.LastDay -gt $o.Start.Date) { $o } })
    if (-not $multi.Count) { return }
    $multi = @($multi | Sort-Object -Culture 'ko-KR' -Property @{ Expression = { $_.Start } }, @{ Expression = { - ($_.LastDay - $_.Start.Date).Days } }, @{ Expression = { $_.Title } }, @{ Expression = { $_.Key } })
    $segments = [Collections.Generic.List[object]]::new()
    for ($row = 0; $row -lt $Weeks; $row++) {
        $weekStart = $first.AddDays($row * 7); $weekEnd = $weekStart.AddDays(6)
        $ends = [Collections.Generic.List[int][]]::new(7)
        $free = [Collections.Generic.SortedSet[int]]::new()
        $column = 0; $nextLane = 0
        foreach ($o in $multi) {
            if ($o.Start.Date -gt $weekEnd) { break }
            if ($o.LastDay -lt $weekStart) { continue }
            $a = [Math]::Max(0, ($o.Start.Date - $weekStart).Days); $b = [Math]::Min(6, ($o.LastDay - $weekStart).Days)
            while ($column -lt $a) {
                foreach ($finished in $ends[$column]) { [void]$free.Add($finished) }
                $column++
            }
            if ($free.Count) { $lane = $free.Min; [void]$free.Remove($lane) }
            else { $lane = $nextLane; $nextLane++ }
            if ($null -eq $ends[$b]) { $ends[$b] = [Collections.Generic.List[int]]::new() }
            $ends[$b].Add($lane)
            $segments.Add([pscustomobject]@{ Occ = $o; Row = $row; A = $a; B = $b; Lane = $lane; FromPrev = $o.Start.Date -lt $weekStart; ToNext = $o.LastDay -gt $weekEnd })
        }
    }
    $segments.ToArray()   # 조각마다 내보낸다. 부르는 쪽은 @()로 받는다
}

# ---- 예전 데이터
function New-WtSchRule([string]$Freq, [string[]]$Days) {
    $d = $null
    if ($Days -and $Days.Count) { $d = [string[]]$Days }
    [ordered]@{ freq = $Freq; interval = 1; days = $d; monthDay = $null; nth = $null; until = $null; count = $null; skip = @(); changes = [ordered]@{} }
}

<#
예전 WinForms schedule.csv 줄 하나 → schema 2 항목. 못 읽는 날짜 · 시각은 원래 글을 그 칸에 두어 「고칠 항목」이 되게 하고, 줄 전체는 origin.row에 남긴다.
  Repeat: daily → 매일, weekdays → 매주 월~금, weekly → 매주(시작일 요일). 모르는 글은 { freq: 그 글 } (읽기 전용)
  Alarm: '' → 없음, 숫자 → [{ before }]. LastAlarm(울린 알람)은 데이터로 옮기지 않는다(origin.row에만 남음)
  id가 빈 줄은 줄 내용으로 정한 id(csv-…)를 붙인다. 같은 줄은 다시 가져와도 같은 id다
#>
function ConvertFrom-WtScheduleRow($Row, [string]$At) {
    $id = ([string]$Row.Id).Trim()
    if (-not $id) {
        $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((Get-WtRowKey $Row)))
        $id = 'csv-' + [Convert]::ToHexString($hash).Substring(0, 12).ToLowerInvariant()
    }
    $rawDate = ([string]$Row.Date).Trim()
    $date = ConvertFrom-WtLegacyDate $rawDate
    $rawTime = ([string]$Row.Time).Trim()
    $time = $null
    if ($rawTime) { $time = ConvertFrom-WtLegacyTime $rawTime; if (-not $time) { $time = $rawTime } }
    $alarms = [Collections.Generic.List[object]]::new()
    $alarm = ([string]$Row.Alarm).Trim()
    if ($alarm -match '^\d{1,6}$') { $alarms.Add([ordered]@{ before = [int]$alarm }) }
    elseif ($alarm) { $alarms.Add([ordered]@{ before = $alarm }) }
    $repeatText = ([string]$Row.Repeat).Trim()
    $repeat = $null
    switch -CaseSensitive ($repeatText) {
        '' { break }
        'daily' { $repeat = New-WtSchRule 'daily' $null; break }
        'weekdays' { $repeat = New-WtSchRule 'weekly' @('mon', 'tue', 'wed', 'thu', 'fri'); break }
        'weekly' {
            $day = if ($date) { $script:dayCodes[[int](ConvertFrom-WtDateText $date).DayOfWeek] } else { '' }
            $repeat = New-WtSchRule 'weekly' ([string[]]@($day | Where-Object { $_ })); break
        }
        default { $repeat = [ordered]@{ freq = $repeatText } }
    }
    [pscustomobject][ordered]@{
        id = $id; kind = 'event'; title = [string]$Row.Title; note = [string]$Row.Note
        start = [ordered]@{ date = $(if ($date) { $date } else { $rawDate }); time = $time }
        end = $null; repeat = $repeat; alarms = $alarms.ToArray(); tags = @(); rev = 0
        created = $null; updated = $At; deleted = $null
        origin = [ordered]@{ from = 'winforms-csv'; at = $At; rev = 0; row = $Row }
    }
}

function ConvertFrom-WtSchLegacyValue([string]$Text, [ValidateSet('date', 'time')][string]$What) {
    $raw = $Text.Trim()
    if (-not $raw) { return $null }
    $v = if ($What -eq 'date') { ConvertFrom-WtLegacyDate $raw } else { ConvertFrom-WtLegacyTime $raw }
    if ($v) { $v } else { $raw }
}

<#
schema 1(1단계 WPF) → 2. 1단계 WPF는 예전 CSV를 칸 이름만 바꿔 옮긴 것이라, 예전 CSV 줄로 되돌린 뒤 같은 길(ConvertFrom-WtScheduleRow)로 바꾼다.
그래서 이전한 뒤 예전 CSV를 다시 가져와도 같은 줄은 「그대로」로 합쳐진다.
1단계에만 있던 칸(기간 · 끝 시각 · 태그)은 옮기고, 못 읽는 끝 날짜 · 시각은 원래 글 그대로 두어 「고칠 항목」으로 남긴다.
옮기기 전 항목 전체(1단계에만 있던 칸 포함)는 origin.prev에 그대로 남긴다. 모르는 칸도 항목에 옮긴다. null · 모양이 틀린 항목도 같은 자리에 둔다
#>
function Update-WtScheduleSchema($Doc, [int]$From) {
    if ($From -ne 1) { throw "일정 schema $From에서 올리는 방법이 없습니다." }
    $at = Get-WtStamp
    $known = @('id', 'title', 'startDate', 'endDate', 'time', 'endTime', 'note', 'alarm', 'repeat', 'tags', 'lastAlarm', 'updated')
    $list = [Collections.Generic.List[object]]::new()
    foreach ($old in @($Doc.items)) {
        if (-not (Test-WtSchObject $old)) { $list.Add($old); continue }
        $row = [pscustomobject][ordered]@{
            Id = [string]$old.id; Date = [string]$old.startDate; Time = [string]$old.time; Title = [string]$old.title; Note = [string]$old.note
            Alarm = $(if ($null -eq $old.alarm) { '' } else { [string]$old.alarm }); Repeat = [string]$old.repeat
            LastAlarm = [string]$old.lastAlarm; Updated = [string]$old.updated
        }
        $new = ConvertFrom-WtScheduleRow $row $at
        $new.origin['via'] = 'schema1'
        $new.origin['prev'] = Copy-WtItem $old
        $endDate = ConvertFrom-WtSchLegacyValue ([string]$old.endDate) 'date'
        $endTime = ConvertFrom-WtSchLegacyValue ([string]$old.endTime) 'time'
        if (($null -ne $endDate -and $endDate -ne $new.start.date) -or $null -ne $endTime) {
            $new.end = [ordered]@{ date = $(if ($null -ne $endDate) { $endDate } else { $new.start.date }); time = $endTime }
        }
        $tags = @(foreach ($t in @($old.tags)) { if ($null -ne $t -and "$t" -ne '') { [string]$t } })
        if ($tags.Count) { $new.tags = $tags }
        foreach ($p in @($old.PSObject.Properties)) {
            if ($known -notcontains $p.Name -and -not $new.PSObject.Properties[$p.Name]) { Set-WtField $new $p.Name $p.Value }
        }
        $list.Add($new)
    }
    Set-WtField $Doc 'items' $list.ToArray()
    $Doc
}

<#
예전 WinForms schedule.csv를 가져온다. 덮어쓰지 않고 합친다(core\Records.psm1 Merge-WtLegacyItems, 예전 칸 → 항목 칸 지도 $script:csvOwned):
새 줄은 더하고, 이 앱에서 고치거나(rev) 지운 항목은 그대로 두며, 예전 앱에서만 바뀐 줄은 바뀐 칸이 정하는 경로만 기존 항목에 옮긴다.
가져온 개수(더함 + 바꿈)를 돌려준다. 지금 파일을 읽지 못하면(더 새 버전 · 깨짐) 가져오지 않고 예외를 올린다 — 못 읽은 파일을 덮어쓰지 않게
#>
function Import-WtScheduleLegacy([string]$Folder) {
    $csv = Read-WtLegacyCsv $Folder 'schedule'
    if ($null -eq $csv) { return $null }
    $store = Open-WtScheduleStore
    if ($store.State -eq 'error') { throw $store.Error }
    $at = Get-WtStamp
    $incoming = @(Copy-WtItem @(foreach ($r in $csv.Rows) { ConvertFrom-WtScheduleRow $r $at }))
    $m = Merge-WtLegacyItems -Items $store.Items -Incoming $incoming -Owned $script:csvOwned
    $legacy = [ordered]@{ file = $csv.File; sha256 = $csv.Sha256; encoding = $csv.Encoding; rows = $csv.Rows.Count; at = $at }
    [void](Save-WtStore -Store $store -Items @(Compress-WtDeletedItems @($m.Items)) -Extra @{ importedFrom = $Folder; legacy = $legacy })
    $script:cache = $null
    $script:lastImport = $m
    $m.Added + $m.Updated
}

function Get-WtScheduleLastImport { $script:lastImport }

# ---- 편집 (화면 없음)
function Merge-WtSchPatch($Target, $Patch) {
    $regular = [ordered]@{}
    foreach ($pair in @(Get-WtSchPairs $Patch)) {
        if ($pair.Name -cne 'alarms') { $regular[$pair.Name] = $pair.Value; continue }
        $read = Read-WtSchAlarms $pair.Value
        if ($read.Problem) { return $read.Problem }
        $incoming = @($pair.Value | Where-Object { $null -ne $_ })
        $existing = @()
        if ($null -ne $Target.alarms) { $existing = @($Target.alarms) }
        $alarms = [Collections.Generic.List[object]]::new()
        for ($i = 0; $i -lt [Math]::Max($incoming.Count, $existing.Count); $i++) {
            $alarm = if ($i -lt $existing.Count -and (Test-WtRecordObject $existing[$i])) { Copy-WtItem $existing[$i] } else { [pscustomobject]@{} }
            if ($i -lt $incoming.Count) { Merge-WtRecordPatch $alarm $incoming[$i] }
            elseif ($null -ne (Get-WtField $alarm 'before')) { Set-WtField $alarm 'before' $null }
            $alarms.Add($alarm)
        }
        Set-WtField $Target 'alarms' $alarms.ToArray()
    }
    Merge-WtRecordPatch $Target $regular
    ''
}

function Get-WtSchRuleKey($Entry) {
    if (-not $Entry.Repeat) { return '' }
    $r = $Entry.Repeat
    @($r.Freq, $r.Interval, (@($r.Days | ForEach-Object { [int]$_ } | Sort-Object) -join ','), $r.MonthDay, $r.Nth,
        $Entry.Start.Ticks, $Entry.AllDay) -join '|'
}

function Save-WtScheduleItem($Store, $Patch, [string]$Id, [string]$FromDate, [string]$At = (Get-WtStamp)) {
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = $Id; Store = $Store }
    if ($Store.Name -cne 'schedule') { $fail.Reason = '일정 저장소 핸들이 아닙니다'; return $fail }
    if (-not (ConvertFrom-WtStamp $At)) { $fail.Reason = '앱 시각을 읽지 못했습니다'; return $fail }
    if (-not (Test-WtRecordObject $Patch)) { $fail.Reason = '바꿀 칸은 객체여야 합니다'; return $fail }
    $pairs = @(Get-WtSchPairs $Patch)
    if (@($pairs | Where-Object { $_.Name -cnotin @('title', 'note', 'start', 'end', 'repeat', 'alarms', 'tags') }).Count) {
        $fail.Reason = '편집할 수 없는 칸입니다'; return $fail
    }
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { $fail.Reason = $edit.Reason; return $fail }
    $old = $null
    if ($Id) {
        $old = ConvertFrom-WtScheduleItem (Copy-WtItem $edit.Item)
        if ($old.State -in 'readonly', 'deleted') { $fail.Reason = '읽기 전용 · 지운 항목은 편집할 수 없습니다'; return $fail }
    } else {
        $edit.Item = [pscustomobject][ordered]@{ id = New-WtId; kind = 'event'; title = ''; note = ''; start = $null; end = $null
            repeat = $null; alarms = @(); tags = @(); rev = 0; created = $At; updated = $At; deleted = $null; origin = $null }
    }
    $patchProblem = Merge-WtSchPatch $edit.Item $Patch
    if ($patchProblem) { $fail.Reason = $patchProblem; return $fail }
    foreach ($field in 'title', 'note') { Set-WtField $edit.Item $field ([string](Get-WtField $edit.Item $field)) }
    $entry = ConvertFrom-WtScheduleItem $edit.Item
    if ($entry.State -ne 'ok') { $fail.Reason = $entry.Problem; return $fail }
    if ($entry.Repeat) {
        foreach ($key in @($entry.Repeat.Changes.Keys)) {
            $timing = $entry.Repeat.Changes[$key].Timing
            if ($timing -and -not $timing.AllDay -and $timing.Start.Date -ne $timing.End.Date) {
                $oldTiming = if ($old -and $old.Repeat) { $old.Repeat.Changes[$key].Timing } else { $null }
                if (-not $oldTiming -or $oldTiming.Start -ne $timing.Start -or $oldTiming.End -ne $timing.End) {
                    $fail.Reason = '날짜를 넘는 시각 기록은 근태의 업무외시간으로 적으세요'; return $fail
                }
            }
        }
    }
    if (-not $entry.AllDay -and $entry.End.Date -ne $entry.Start.Date -and
        (-not $old -or $old.Start -ne $entry.Start -or $old.End -ne $entry.End)) {
        $fail.Reason = '날짜를 넘는 시각 기록은 근태의 업무외시간으로 적으세요'; return $fail
    }
    $split = $old -and ((Get-WtSchRuleKey $old) -cne (Get-WtSchRuleKey $entry)) -and ($old.Repeat -or $entry.Repeat)
    if ($FromDate) { $split = $true }
    if ($split) {
        if (-not $old -or $old.State -ne 'ok') { $fail.Reason = '정상인 계열만 나눌 수 있습니다'; return $fail }
        $cut = if ($FromDate) { ConvertFrom-WtDateText $FromDate } else { $old.Start.Date }
        if (-not $cut -or ($old.Repeat -and -not (Get-WtRepeatDates $old.Repeat $old.Start $cut $cut).Count) -or
            (-not $old.Repeat -and $cut -ne $old.Start.Date)) { $fail.Reason = '반복에 있는 원래 회차 날짜를 고르세요'; return $fail }
        if ($entry.Start -eq $old.Start) {
            $shift = $cut - $old.Start.Date
            Set-WtField $edit.Item.start 'date' (ConvertTo-WtDateText ($entry.Start + $shift))
            if ($null -ne $edit.Item.end) { Set-WtField $edit.Item.end 'date' (ConvertTo-WtDateText ($entry.End + $shift)) }
        }
        if ($edit.Item.repeat) {
            Set-WtField $edit.Item.repeat 'skip' @()
            Set-WtField $edit.Item.repeat 'changes' ([pscustomobject]@{})
            $rp = Get-WtField $Patch 'repeat'
            $hasCount = @(Get-WtSchPairs $rp | Where-Object Name -ceq 'count').Count -gt 0
            if ($old.Repeat -and $null -ne $old.Repeat.Count -and -not $hasCount -and $cut -gt $old.Start.Date) {
                $before = (Get-WtRepeatDates $old.Repeat $old.Start $old.Start $cut.AddDays(-1)).Count
                Set-WtField $edit.Item.repeat 'count' ([Math]::Max(1, $old.Repeat.Count - $before))
            }
        }
        $previous = Copy-WtItem $old.Item
        $hasPrevious = $old.Repeat -and $cut -gt $old.Start.Date -and (Get-WtRepeatDates $old.Repeat $old.Start $old.Start $cut.AddDays(-1)).Count -gt 0
        if ($hasPrevious) {
            Set-WtField $previous.repeat 'until' (ConvertTo-WtDateText $cut.AddDays(-1))
            Set-WtField $previous.repeat 'count' $null
            Set-WtItemEdited $previous $At
        } else { [void](Set-WtRecordDeleted $previous $true $At) }
        $edit.Items[$edit.Index] = $previous
        if ($null -ne (Get-WtField $previous 'links')) { Set-WtField $previous 'links' @(Split-WtSchLinks (Get-WtField $previous 'links') $cut -Before) }
        if ($null -ne (Get-WtField $edit.Item 'links')) { Set-WtField $edit.Item 'links' @(Split-WtSchLinks (Get-WtField $edit.Item 'links') $cut) }
        Set-WtField $edit.Item 'id' (New-WtId)
        Set-WtField $edit.Item 'origin' ([pscustomobject]@{ from = 'split'; id = $Id; at = $At })
        Set-WtField $edit.Item 'created' $At
        Set-WtField $edit.Item 'rev' 0
        $entry = ConvertFrom-WtScheduleItem $edit.Item
        if ($entry.State -ne 'ok') { $fail.Reason = $entry.Problem; return $fail }
        $edit.Items += , $edit.Item
    } elseif ($Id) { Set-WtItemEdited $edit.Item $At }
    else { $edit.Items += , $edit.Item }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $edit.Item.id; Store = $next }
}

function Set-WtScheduleDeleted($Store, [string]$Id, [bool]$Deleted = $true, [string]$At = (Get-WtStamp)) {
    $edit = Get-WtRecordEdit $Store $Id
    $reason = $edit.Reason
    if ($Store.Name -cne 'schedule') { $reason = '일정 저장소 핸들이 아닙니다' }
    if (-not $Id) { $reason = 'id를 고르세요' }
    if (-not $reason -and (ConvertFrom-WtScheduleItem $edit.Item).State -eq 'readonly') { $reason = '읽기 전용 항목입니다' }
    if (-not $reason) { $reason = Set-WtRecordDeleted $edit.Item $Deleted $At }
    if (-not $reason -and -not $Deleted -and (ConvertFrom-WtScheduleItem $edit.Item).State -ne 'ok') { $reason = '내용을 복구할 수 없는 항목입니다' }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $next }
}

function Set-WtScheduleOccurrence($Store, [string]$Id, [string]$OriginalDate, $Patch, [switch]$Skip, [switch]$Reset, [string]$At = (Get-WtStamp)) {
    $edit = Get-WtRecordEdit $Store $Id
    $reason = $edit.Reason
    if ($Store.Name -cne 'schedule' -or -not (ConvertFrom-WtStamp $At)) { $reason = '일정 핸들 · 앱 시각을 확인하세요' }
    $e = if ($edit.Success -and $Id) { ConvertFrom-WtScheduleItem $edit.Item } else { $null }
    $day = ConvertFrom-WtDateText $OriginalDate
    if (-not $e -or $e.State -ne 'ok' -or -not $e.Repeat -or -not $day) { $reason = '정상인 반복 회차를 고르세요' }
    elseif (-not (Get-WtRepeatDates $e.Repeat $e.Start $day $day).Count) { $reason = '반복에 없는 회차입니다' }
    if (-not $Skip -and -not $Reset) {
        if (-not (Test-WtRecordObject $Patch) -or @(Get-WtSchPairs $Patch | Where-Object { $_.Name -cnotin @('start', 'end', 'title', 'note', 'alarms') }).Count) {
            $reason = '회차에서 바꿀 수 없는 칸입니다'
        }
    }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    $r = $edit.Item.repeat
    $skipDates = @($r.skip | Where-Object { $null -ne $_ -and $_ -cne $OriginalDate })
    $changes = [ordered]@{}
    foreach ($p in @(Get-WtSchPairs $r.changes)) { $changes[$p.Name] = $p.Value }
    if ($Reset) { $changes.Remove($OriginalDate) }
    elseif ($Skip) { $skipDates += $OriginalDate }
    else {
        if (-not $changes.Contains($OriginalDate)) { $changes[$OriginalDate] = [pscustomobject]@{} }
        $patchProblem = Merge-WtSchPatch $changes[$OriginalDate] $Patch
        if ($patchProblem) { return [pscustomobject]@{ Success = $false; Reason = $patchProblem; Id = $Id; Store = $Store } }
        $c = Read-WtSchChange $e $OriginalDate $changes[$OriginalDate]
        if ($c.Problem) { return [pscustomobject]@{ Success = $false; Reason = $c.Problem; Id = $Id; Store = $Store } }
        if ($c.Timing -and -not $c.Timing.AllDay -and $c.Timing.Start.Date -ne $c.Timing.End.Date) {
            return [pscustomobject]@{ Success = $false; Reason = '날짜를 넘는 시각 기록은 근태의 업무외시간으로 적으세요'; Id = $Id; Store = $Store }
        }
    }
    Set-WtField $r 'skip' $skipDates
    Set-WtField $r 'changes' (Copy-WtItem $changes)
    Set-WtItemEdited $edit.Item $At
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $next }
}

# ---- 다른 탭 항목과의 연결 (links, 설계 13장)
function Read-WtSchLink($Link) {
    if (-not (Test-WtRecordObject $Link)) { return $null }
    $page = Get-WtField $Link 'page'; $key = Get-WtField $Link 'key'; $date = Get-WtField $Link 'date'
    if ($page -isnot [string] -or -not $page -or $key -isnot [string] -or -not $key) { return $null }
    if ($null -ne $date -and ($date -isnot [string] -or $null -eq (ConvertFrom-WtDateText $date))) { return $null }
    [pscustomobject]@{ Page = $page; Key = $key; Date = $date }
}
function Read-WtSchLinks($Item) {
    $links = Get-WtField $Item 'links'
    if ($links -isnot [array]) { return }
    foreach ($l in $links) { $r = Read-WtSchLink $l; if ($r) { $r } }
}
function Split-WtSchLinks($Links, [datetime]$Cut, [switch]$Before) {
    foreach ($l in @($Links)) {
        $r = Read-WtSchLink $l
        if (-not $r -or $null -eq $r.Date) { $l; continue }
        $day = ConvertFrom-WtDateText $r.Date
        if (($Before -and $day -lt $Cut) -or (-not $Before -and $day -ge $Cut)) { $l }
    }
}

function Get-WtScheduleLinks($Entry, $Date) {
    $text = if ($null -eq $Date) { $null } elseif ($Date -is [datetime]) { ConvertTo-WtDateText $Date } else { [string]$Date }
    foreach ($l in @($Entry.Links)) { if ($l -and $l.Page -and ($null -eq $l.Date -or ($text -and $l.Date -ceq $text))) { $l } }
}
function Get-WtScheduleItemLinks([string]$Id, $Date) {
    $data = Get-WtScheduleData
    if ($data.Error) { throw $data.Error }
    foreach ($item in @($data.Items)) {
        if (-not (Test-WtRecordObject $item) -or [string](Get-WtField $item 'id') -cne $Id -or (Test-WtDeleted $item)) { continue }
        Get-WtScheduleLinks ([pscustomobject]@{ Links = @(Read-WtSchLinks $item) }) $Date
        return
    }
}

function Set-WtScheduleLinkCore($Store, [string]$Id, [string]$Page, [string]$Key, [string]$Date, [bool]$Add, [string]$At) {
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = $Id; Store = $Store }
    if ($Store.Name -cne 'schedule' -or -not (ConvertFrom-WtStamp $At)) { $fail.Reason = '일정 핸들 · 앱 시각을 확인하세요'; return $fail }
    if (-not $Id -or -not $Page -or -not $Key) { $fail.Reason = '연결할 항목을 고르세요'; return $fail }
    $day = $null
    if ($Date) { $day = ConvertFrom-WtDateText $Date; if (-not $day) { $fail.Reason = '회차 날짜를 확인하세요'; return $fail } }
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { $fail.Reason = $edit.Reason; return $fail }
    $isRoutine = (Get-WtField $edit.Item 'kind') -ceq 'routine'
    $entry = if ($isRoutine) { ConvertFrom-WtRoutineItem $edit.Item } else { ConvertFrom-WtScheduleItem $edit.Item }
    if ($entry.State -ne 'ok') { $fail.Reason = $(if ($entry.Problem) { $entry.Problem } else { '지운 항목은 연결할 수 없습니다' }); return $fail }
    if ($Add -and $day) {
        if ($isRoutine) { $fail.Reason = '루틴은 모든 날에만 연결합니다'; return $fail }
        $real = if ($entry.Repeat) { (Get-WtRepeatDates $entry.Repeat $entry.Start $day $day).Count -gt 0 -and -not $entry.Repeat.Skip.Contains($Date) } else { $day -eq $entry.Start.Date }
        if (-not $real) { $fail.Reason = '일정에 없는 회차입니다'; return $fail }
    }
    $raw = Get-WtField $edit.Item 'links'
    $list = [Collections.Generic.List[object]]::new()
    if ($raw -is [array]) { foreach ($l in $raw) { $list.Add($l) } }
    $wantDate = if ($Date) { $Date } else { $null }
    $same = { param($r) $r -and $r.Page -ceq $Page -and $r.Key -ceq $Key -and $r.Date -ceq $wantDate }
    $changed = $false
    if ($Add) {
        $exists = @($list | Where-Object { $r = Read-WtSchLink $_; (& $same $r) -or ($r -and $r.Page -ceq $Page -and $r.Key -ceq $Key -and $null -eq $r.Date) }).Count -gt 0
        if (-not $exists) { $list.Add([pscustomobject][ordered]@{ page = $Page; key = $Key; date = $wantDate }); $changed = $true }
    } else {
        for ($i = $list.Count - 1; $i -ge 0; $i--) { if (& $same (Read-WtSchLink $list[$i])) { $list.RemoveAt($i); $changed = $true } }
    }
    if (-not $changed) { return [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $Store } }
    Set-WtField $edit.Item 'links' $list.ToArray()
    Set-WtItemEdited $edit.Item $At
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $next }
}
function Add-WtScheduleLink($Store, [string]$Id, [string]$Page, [string]$Key, [string]$Date, [string]$At = (Get-WtStamp)) {
    if ($null -eq $Store) { $Store = Open-WtScheduleStore }
    Set-WtScheduleLinkCore $Store $Id $Page $Key $Date $true $At
}
function Remove-WtScheduleLink($Store, [string]$Id, [string]$Page, [string]$Key, [string]$Date, [string]$At = (Get-WtStamp)) {
    if ($null -eq $Store) { $Store = Open-WtScheduleStore }
    Set-WtScheduleLinkCore $Store $Id $Page $Key $Date $false $At
}

# ---- 알람 (앱이 켜져 있는 동안. 확인 타이머 · 알림 창 · 소리는 Schedule.psm1과 core\Notice.psm1, 설계 16장)
function Open-WtScheduleAlarmStore { Open-WtStore -Name 'schedule-state' -Schema 1 }

<#
울릴 알람. 결과 { Success, Reason, Alarms }. Alarms 하나:
  Key("<회차 키>/<before>") · OccurrenceKey · Id · OriginalDate · Before · Due(울릴 시각) · Base(기준: 시각 일정은 시작, 하루 종일은 그날 기준 시각)
  Start · AllDay · Title · Note · Late(늦게 울리는 것인지) · Sound · Snooze(알람의 덮어쓰기 값, $null = 전역 따름)
두 가지로 부른다(설계 9.1 · 16장).
  -Late 없음: (Previous, Now] 현지 벽시계 구간만 본다. Previous가 없으면(첫 실행) 빈 목록이다.
  -Late <분>(설정 「늦게 켰을 때」): 앱의 확인 타이머다. Previous가 있고 Now - Previous가 2분 안이면 (Previous, Now]는 제때 울린다.
    그 밖에 Due ≤ Now인 알람(앱이 꺼져 있었거나 PC가 잠자기였음)은 늦은 알람 허용(알람의 late, 없으면 -Late)이 0보다 크고
    Now ≤ Base + 허용일 때만 울린다.
하루 종일 일정의 기준 시각: 알람의 allDayAt → -AllDayAt(HH:mm) → 그날 업무시간 규칙의 시작(Get-WtWorkHours -Date).
상태는 회차 키 + before로 구분한다(한 회차의 여러 알람이 서로 막지 않게). 기록의 at(울린 시각)이 이번 Due보다 이르면
울린 뒤 일정을 늦춘 것이라 다시 울린다. Done(끝낸 회차 키 모음, Get-WtEventDone)에 든 회차는 울리지 않는다.
#>
function Get-WtScheduleAlarms($Now, $Previous, [object[]]$Entries, $StateStore, $Done, $Late, [string]$AllDayAt) {
    $r = [pscustomobject]@{ Success = $true; Reason = ''; Alarms = @() }
    $nowAt = ConvertFrom-WtStamp ([string]$Now)
    $prevAt = ConvertFrom-WtStamp ([string]$Previous)
    if (-not $nowAt -or ($Previous -and -not $prevAt)) { $r.Success = $false; $r.Reason = '앱 시각을 읽지 못했습니다'; return $r }
    $timerMode = $null -ne $Late
    if (-not $timerMode -and -not $prevAt) { return $r }
    if ($prevAt -and ($nowAt -lt $prevAt -or $nowAt.DateTime -lt $prevAt.DateTime)) { $r.Success = $false; $r.Reason = '지금 시각이 앞서 본 시각보다 이릅니다'; return $r }
    if ($StateStore -and $StateStore.State -eq 'error') { $r.Success = $false; $r.Reason = $StateStore.Error; return $r }
    $clock = $nowAt.DateTime
    $prevClock = if ($prevAt) { $prevAt.DateTime } else { $null }
    $onTime = $null -ne $prevClock -and (-not $timerMode -or ($clock - $prevClock).TotalMinutes -le 2)
    $lateAll = if ($timerMode) { [Math]::Max(0, [int]$Late) } else { 0 }
    $dayAt = ConvertFrom-WtTimeText $AllDayAt
    $workStart = @{}
    $fired = [Collections.Generic.Dictionary[string, datetime]]::new([StringComparer]::Ordinal)
    foreach ($record in @($StateStore.Items)) {
        if (-not $record.key) { continue }
        $stamp = ConvertFrom-WtStamp ([string]$record.at)
        $seen = if ($stamp) { $stamp.DateTime } else { [datetime]::MaxValue }
        $old = [datetime]::MinValue
        if (-not $fired.TryGetValue([string]$record.key, [ref]$old) -or $old -lt $seen) { $fired[[string]$record.key] = $seen }
    }
    $doneKeys = if ($null -eq $Done) { $null } elseif ($Done -is [Collections.Generic.HashSet[string]]) { $Done } else {
        [Collections.Generic.HashSet[string]]::new([string[]]@($Done | ForEach-Object { [string]$_ }), [StringComparer]::Ordinal)
    }
    $first = [datetime]::new(1900, 1, 1); $last = [datetime]::new(2199, 12, 31)
    $index = Get-WtSchAlarmIndex $Entries
    $loAll = if ($timerMode) { $clock.AddMinutes(-[Math]::Max($lateAll, $index.LateMax)).AddDays(-1).Date } else { $prevClock.Date }
    if ($null -ne $prevClock -and $prevClock.Date -lt $loAll) { $loAll = $prevClock.Date }
    if ($loAll -lt $first) { $loAll = $first }
    $hiAll = $clock.AddMinutes([Math]::Max(0, $index.MostMax)).Date
    if ($hiAll -gt $last) { $hiAll = $last }
    $candidates = [Collections.Generic.List[object]]::new($index.Repeating)
    for ($day = $loAll; $day -le $hiAll; $day = $day.AddDays(1)) {
        $bucket = $null
        if ($index.ByStart.TryGetValue($day, [ref]$bucket)) { $candidates.AddRange($bucket) }
    }
    $groups = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($candidate in $candidates) {
        $e = $candidate.Entry
        $lateMost = if ($timerMode) { [Math]::Max($lateAll, $candidate.LateMax) } else { 0 }
        $lo = if (-not $timerMode) { $prevClock.Date } elseif ($candidate.AllDay) { $clock.AddMinutes(-$lateMost).AddDays(-1).Date } else { $clock.AddMinutes(-$lateMost).Date }
        if ($null -ne $prevClock -and $prevClock.Date -lt $lo) { $lo = $prevClock.Date }
        if ($lo -lt $first) { $lo = $first }
        $hi = $clock.AddMinutes($candidate.Most).Date
        if ($hi -gt $last) { $hi = $last }
        if (-not $e.Repeat -and ($e.Start.Date -gt $hi -or $e.LastDay -lt $lo)) { continue }
        $groupKey = "$($lo.Ticks)|$($hi.Ticks)"
        if (-not $groups.ContainsKey($groupKey)) { $groups[$groupKey] = @{ From = $lo; To = $hi; Items = [Collections.Generic.List[object]]::new() } }
        $groups[$groupKey].Items.Add($e)
    }
    $list = [Collections.Generic.List[object]]::new()
    foreach ($group in $groups.Values) {
        $signature = [Text.StringBuilder]::new("$($group.From.Ticks)|$($group.To.Ticks)")
        foreach ($member in $group.Items) { [void]$signature.Append('|').Append($member.Id) }
        $signatureText = $signature.ToString()
        $occurrences = $null
        if (-not $index.Occurrences.TryGetValue($signatureText, [ref]$occurrences)) {
            if ($index.Occurrences.Count -ge 16) { $index.Occurrences.Clear() }
            $occurrences = @(Get-WtScheduleOccurrences $group.Items.ToArray() $group.From $group.To)
            $index.Occurrences[$signatureText] = $occurrences
        }
        foreach ($o in $occurrences) {
            if ($null -ne $doneKeys -and $doneKeys.Contains([string]$o.Key)) { continue }
            $befores = @($o.Alarms); $options = @($o.AlarmOptions)
            for ($i = 0; $i -lt $befores.Count; $i++) {
                $before = $befores[$i]
                $opt = if ($i -lt $options.Count) { $options[$i] } else { $null }
                $base = $o.Start
                if ($o.AllDay) {
                    $time = if ($opt -and $null -ne $opt.AllDayAt) { $opt.AllDayAt } elseif ($null -ne $dayAt) { $dayAt } else { Get-WtSchWorkStart $o.Start.Date $workStart }
                    $base = $o.Start.Date + $time
                }
                $due = $base.AddMinutes(-$before)
                if ($due -gt $clock) { continue }
                $fresh = $onTime -and $due -gt $prevClock
                if (-not $fresh) {
                    if (-not $timerMode) { continue }
                    $allow = if ($opt -and $null -ne $opt.Late) { $opt.Late } else { $lateAll }
                    if ($allow -le 0 -or $clock -gt $base.AddMinutes($allow)) { continue }
                }
                $key = "$($o.Key)/$before"
                $seen = [datetime]::MinValue
                if ($fired.TryGetValue($key, [ref]$seen) -and $seen -ge $due) { continue }
                $fired[$key] = [datetime]::MaxValue   # 한 회차에 같은 before가 둘이어도 한 번만
                $list.Add([pscustomobject]@{ Key = $key; OccurrenceKey = $o.Key; Id = $o.Entry.Id; OriginalDate = ConvertTo-WtDateText $o.Original
                    Before = $before; Due = $due; Base = $base; Start = $o.Start; AllDay = [bool]$o.AllDay; Title = $o.Title; Note = $o.Note; Late = -not $fresh
                    Sound = $(if ($opt) { $opt.Sound } else { $null }); Snooze = $(if ($opt) { $opt.Snooze } else { $null }) })
            }
        }
    }
    $r.Alarms = @($list | Sort-Object Due, Key -Culture 'ko-KR')
    $r
}

$script:alarmIndex = $null
function Get-WtSchAlarmIndex([object[]]$Entries) {
    $cached = $script:alarmIndex
    if ($cached -and [object]::ReferenceEquals($cached.Entries, $Entries)) { return $cached }
    $repeating = [Collections.Generic.List[object]]::new()
    $byStart = [Collections.Generic.Dictionary[datetime, Collections.Generic.List[object]]]::new()
    $mostMax = -1; $lateMax = -1
    foreach ($e in $Entries) {
        if ($null -eq $e -or $e.State -ne 'ok') { continue }
        $most = -1; $lateTop = -1; $allDay = [bool]$e.AllDay
        foreach ($b in $e.Alarms) { if ($b -gt $most) { $most = $b } }
        foreach ($opt in $e.AlarmOptions) { if ($opt -and $null -ne $opt.Late -and $opt.Late -gt $lateTop) { $lateTop = $opt.Late } }
        if ($e.Repeat -and $e.Repeat.Changes.Count) {
            foreach ($c in $e.Repeat.Changes.Values) {
                if ($c.Timing -and $c.Timing.AllDay) { $allDay = $true }   # 하루 종일로 옮긴 회차
                if ($null -eq $c.Alarms) { continue }
                foreach ($b in $c.Alarms) { if ($b -gt $most) { $most = $b } }
                foreach ($opt in @($c.AlarmOptions)) { if ($opt -and $null -ne $opt.Late -and $opt.Late -gt $lateTop) { $lateTop = $opt.Late } }
            }
        }
        if ($most -lt 0) { continue }
        $item = [pscustomobject]@{ Entry = $e; Most = $most; LateMax = $lateTop; AllDay = $allDay }
        if ($most -gt $mostMax) { $mostMax = $most }
        if ($lateTop -gt $lateMax) { $lateMax = $lateTop }
        if ($e.Repeat) { $repeating.Add($item); continue }
        $day = $e.Start.Date
        if (-not $byStart.ContainsKey($day)) { $byStart[$day] = [Collections.Generic.List[object]]::new() }
        $byStart[$day].Add($item)
    }
    $script:alarmIndex = [pscustomobject]@{ Entries = $Entries; Repeating = $repeating; ByStart = $byStart; MostMax = $mostMax; LateMax = $lateMax
        Occurrences = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal) }
    $script:alarmIndex
}

function Get-WtSchWorkStart([datetime]$Date, [hashtable]$Cache) {
    $dayKey = $Date.Ticks
    if (-not $Cache.ContainsKey($dayKey)) {
        $time = ConvertFrom-WtTimeText ([string](Get-WtWorkHours -Date $Date)['work.start'])
        $Cache[$dayKey] = if ($null -ne $time) { $time } else { [timespan]::FromHours(9) }
    }
    $Cache[$dayKey]
}

function Save-WtScheduleAlarms($Store, [object[]]$Alarms, [string]$At = (Get-WtStamp)) {
    $now = ConvertFrom-WtStamp $At
    if ($Store.Name -cne 'schedule-state' -or -not $now) { return [pscustomobject]@{ Success = $false; Reason = '알람 상태 핸들 · 시각을 확인하세요'; Store = $Store } }
    $items = [Collections.Generic.List[object]]::new()
    $index = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    foreach ($i in @($Store.Items)) {
        $atValue = ConvertFrom-WtStamp ([string]$i.at)
        if ($atValue -and $atValue -lt $now.AddDays(-7)) { continue }
        if ($i.key -and -not $index.ContainsKey([string]$i.key)) { $index[[string]$i.key] = $items.Count }
        $items.Add((Copy-WtItem $i))
    }
    foreach ($a in @($Alarms)) {
        if (-not $a.Key -or -not $a.OccurrenceKey -or $null -eq (ConvertFrom-WtWhole $a.Before 0 527040)) {
            return [pscustomobject]@{ Success = $false; Reason = '알람 결과 목록을 넘기세요'; Store = $Store }
        }
        $key = [string]$a.Key
        if ($index.ContainsKey($key)) { Set-WtField $items[$index[$key]] 'at' $At; continue }
        $index[$key] = $items.Count
        $items.Add([pscustomobject]@{ key = $key; occurrence = [string]$a.OccurrenceKey; before = $a.Before; at = $At })
    }
    $next = Save-WtStore $Store $items.ToArray()
    [pscustomobject]@{ Success = $true; Reason = ''; Store = $next }
}

# ---- 루틴 (schedule schema 2 · routine-log schema 1, 화면 없음)
function ConvertFrom-WtRoutineItem($Item) {
    $e = [pscustomobject]@{ Id = ''; Title = ''; Item = $Item; State = 'ok'; Problem = ''; Start = $null
        Freq = ''; Days = @(); Every = $null; From = $null; To = $null; WorkdaysOnly = $false; Time = $null; Links = @() }
    if (-not (Test-WtRecordObject $Item)) { $e.State = 'broken'; $e.Problem = '항목 모양이 틀렸습니다'; return $e }
    $e.Id = [string](Get-WtField $Item 'id'); $e.Title = [string](Get-WtField $Item 'title')
    if (Test-WtDeleted $Item) { $e.State = 'deleted'; return $e }
    $e.Links = @(Read-WtSchLinks $Item)
    $rule = Get-WtField $Item 'routine'
    $e.Freq = [string](Get-WtField $rule 'freq')
    if ((Get-WtField $Item 'kind') -cne 'routine' -or ((Test-WtRecordObject $rule) -and $e.Freq -cnotin 'daily', 'weekly', 'hourly')) {
        $e.State = 'readonly'; $e.Problem = '새 버전의 루틴 종류 · 빈도입니다'; return $e
    }
    $e.Start = ConvertFrom-WtDateText ([string](Get-WtField (Get-WtField $Item 'start') 'date'))
    $problem = Get-WtRecordProblem $Item
    if (-not $problem -and (-not $e.Id -or -not $e.Start -or -not (Test-WtRecordObject $rule))) { $problem = '루틴 id · 시작 날짜 · 규칙을 확인하세요' }
    $only = Get-WtField $rule 'workdaysOnly'
    if ($null -ne $only) {
        if ($only -isnot [bool]) { $problem = 'workdaysOnly는 참거짓이어야 합니다' } else { $e.WorkdaysOnly = $only }
    }
    if ($e.Freq -ceq 'weekly') {
        $days = Get-WtField $rule 'days'
        if ($days -isnot [array] -or $days.Count -eq 0) { $problem = '고른 요일 목록이 필요합니다' }
        else {
            foreach ($day in $days) {
                $whole = ConvertFrom-WtWhole $day 1 7
                if ($null -eq $whole) { $problem = '요일은 월=1부터 일=7까지 정수입니다'; break }
                $e.Days += [int]$whole
            }
        }
    }
    if ($e.Freq -ceq 'hourly') {
        $e.Every = ConvertFrom-WtWhole (Get-WtField $rule 'every') 1 12
        $e.From = ConvertFrom-WtTimeText ([string](Get-WtField $rule 'from'))
        $e.To = ConvertFrom-WtTimeText ([string](Get-WtField $rule 'to'))
        if ($null -eq $e.Every -or $null -eq $e.From -or $null -eq $e.To -or $e.From -ge $e.To) { $problem = '시간 간격(1~12) · 같은 날의 시작/끝 시각을 확인하세요' }
    } elseif ($e.Freq -cin 'daily', 'weekly') {
        $time = Get-WtField $rule 'time'
        if ($null -ne $time) {
            $parsedTime = if ($time -is [string]) { ConvertFrom-WtTimeText $time } else { $null }
            if ($null -eq $parsedTime) { if (-not $problem) { $problem = '루틴 시각은 HH:mm 글자여야 합니다' } } else { $e.Time = $parsedTime }
        }
    }
    if ($problem) { $e.State = 'broken'; $e.Problem = $problem }
    $e
}

function ConvertFrom-WtRoutineDate($Value) {
    if ($Value -is [datetime]) { return ConvertFrom-WtDateText (ConvertTo-WtDateText $Value) }
    ConvertFrom-WtDateText ([string]$Value)
}

function Get-WtRoutineStamp([string]$At) {
    $stamp = ConvertFrom-WtStamp $At
    if ($null -ne $stamp) { Get-WtStamp ($stamp.ToOffset([timespan]::FromHours(9))) }
}

$script:routineEntriesCache = $null
function Get-WtRoutineEntries($Store) {
    if ($Store.State -notin 'ok', 'missing') { throw "schedule.json은 읽지 못했습니다. ($($Store.Error))" }
    if ($script:routineEntriesCache -and [object]::ReferenceEquals($script:routineEntriesCache.Store, $Store)) { return $script:routineEntriesCache.Entries }
    $entries = @(Read-WtRoutineEntries $Store)
    $script:routineEntriesCache = [pscustomobject]@{ Store = $Store; Entries = $entries }
    $entries
}
function Read-WtRoutineEntries($Store) {
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($item in $Store.Items) {
        $id = [string](Get-WtField $item 'id')
        $duplicate = $id -and -not $seen.Add($id)
        if ((Get-WtField $item 'kind') -cne 'routine') { continue }
        $entry = ConvertFrom-WtRoutineItem $item
        if ($duplicate -and $entry.State -ne 'deleted') { $entry.State = 'broken'; $entry.Problem = 'id가 앞 항목과 겹칩니다' }
        $entry
    }
}

function Test-WtRoutineOffWeekday([datetime]$Date) {
    $day = (([int]$Date.DayOfWeek + 6) % 7) + 1
    $day -notin @((Get-WtWorkHours -Date $Date)['work.days'])
}
function Test-WtRoutineDayOff([datetime]$Date) {
    $holiday = Get-WtHolidayData
    if ($holiday.Error) { throw $holiday.Error }
    if ((Get-WtHolidayDates $Date $Date).Contains((ConvertTo-WtDateText $Date))) { return $true }
    $calendar = Get-WtCalendarItems $Date $Date -Exclude @('schedule')
    if (-not $calendar.Success) { throw ($calendar.Errors.Reason -join '; ') }
    @($calendar.Items | Where-Object { $_.Kind -ceq 'leave' -and -not (Test-WtCalendarPartDay $_) }).Count -gt 0
}

function Get-WtRoutineSlotKeys($Entry, [datetime]$Date, $DayOff) {
    if ($Entry.State -ne 'ok' -or $Date -lt $Entry.Start) { return }
    $until = ConvertFrom-WtRoutineDate (Get-WtField (Get-WtField $Entry.Item 'routine') 'until')
    if ($until -and $Date.Date -gt $until) { return }
    if ($Entry.Freq -ceq 'weekly' -and ((([int]$Date.DayOfWeek + 6) % 7) + 1) -notin $Entry.Days) { return }
    if ($Entry.WorkdaysOnly -and (Test-WtRoutineOffWeekday $Date)) { return }
    if ($null -eq $DayOff) { $DayOff = Test-WtRoutineDayOff $Date }
    if ($DayOff) { return }
    $dateText = ConvertTo-WtDateText $Date
    if ($Entry.Freq -cne 'hourly') { $dateText; return }
    for ($minute = [int]$Entry.From.TotalMinutes; $minute -lt $Entry.To.TotalMinutes; $minute += [int]$Entry.Every * 60) {
        $dateText + 'T' + $Date.AddMinutes($minute).ToString('HH:mm', $script:inv)
    }
}

function Get-WtRoutineRuleKey($Entry) {
    @($Entry.Start.Ticks, $Entry.Freq, (@($Entry.Days | Sort-Object -Unique) -join ','), $Entry.Every,
        $Entry.From, $Entry.To, $Entry.WorkdaysOnly) -join '|'
}

function New-WtRoutine {
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Title, [Parameter(Mandatory)][string]$Freq,
        [object[]]$Days, $Every, [string]$From, [string]$To, [switch]$WorkdaysOnly, $Start, $Store,
        [string]$At = (Get-WtStamp))
    if ($null -eq $Store) { $Store = Open-WtScheduleStore }
    $stamp = Get-WtRoutineStamp $At
    $date = if ($null -eq $Start) { if ($stamp) { ConvertTo-WtDateText (ConvertFrom-WtStamp $stamp).Date } } else { $parsed = ConvertFrom-WtRoutineDate $Start; if ($parsed) { ConvertTo-WtDateText $parsed } }
    $rule = [ordered]@{ freq = $Freq }
    if ($Freq -ceq 'weekly') { $rule.days = @($Days) }
    if ($Freq -ceq 'hourly') {
        $rule.every = $Every
        $rule.from = if ($PSBoundParameters.ContainsKey('From')) { $From } else { [string](Get-WtWorkHours)['work.start'] }
        $rule.to = if ($PSBoundParameters.ContainsKey('To')) { $To } else { [string](Get-WtWorkHours)['work.end'] }
    }
    if ($WorkdaysOnly) { $rule.workdaysOnly = $true }
    if (($PSBoundParameters.ContainsKey('Days') -and $Freq -cne 'weekly') -or
        (($PSBoundParameters.ContainsKey('Every') -or $PSBoundParameters.ContainsKey('From') -or $PSBoundParameters.ContainsKey('To')) -and $Freq -cne 'hourly')) {
        return [pscustomobject]@{ Success = $false; Reason = '빈도에 맞는 요일 · 시간 칸만 적으세요'; Id = ''; Store = $Store }
    }
    Save-WtRoutine -Store $Store -Patch @{ title = $Title; start = @{ date = $date }; routine = $rule } -At $At
}

function Save-WtRoutine($Store, $Patch, [string]$Id, [string]$At = (Get-WtStamp), $From) {
    if ($null -eq $Store) { $Store = Open-WtScheduleStore }
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = $Id; Store = $Store }
    $stamp = Get-WtRoutineStamp $At
    if ($Store.Name -cne 'schedule' -or -not $stamp -or -not (Test-WtRecordObject $Patch)) { $fail.Reason = '일정 핸들 · 앱 시각 · 바꿀 칸을 확인하세요'; return $fail }
    if (@(Get-WtSchPairs $Patch | Where-Object { $_.Name -cnotin 'title', 'start', 'routine' }).Count) { $fail.Reason = '편집할 수 없는 칸입니다'; return $fail }
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { $fail.Reason = $edit.Reason; return $fail }
    $old = $null
    if ($Id) {
        $old = ConvertFrom-WtRoutineItem (Copy-WtItem $edit.Item)
        if ($old.State -in 'readonly', 'deleted') { $fail.Reason = '읽기 전용 · 지운 루틴은 편집할 수 없습니다'; return $fail }
    } else {
        $edit.Item = [pscustomobject][ordered]@{ id = New-WtId; kind = 'routine'; title = ''; start = $null; routine = $null
            created = $stamp; updated = $stamp; rev = 0; deleted = $null }
    }
    Merge-WtRecordPatch $edit.Item $Patch
    $newRule = Get-WtField $edit.Item 'routine'
    if ($old -and (Test-WtRecordObject $newRule) -and $old.Freq -cne [string](Get-WtField $newRule 'freq')) {
        $keep = switch -CaseSensitive ([string](Get-WtField $newRule 'freq')) { daily { @('time') }; weekly { @('days', 'time') }; hourly { @('every', 'from', 'to') }; default { @() } }
        foreach ($field in 'days', 'every', 'from', 'to', 'time') { if ($field -cnotin $keep) { $newRule.PSObject.Properties.Remove($field) } }
    }
    if ((Test-WtRecordObject $newRule) -and @($newRule.PSObject.Properties | Where-Object { $_.Name -ceq 'time' -and ($null -eq $_.Value -or [string]$_.Value -eq '') }).Count) { $newRule.PSObject.Properties.Remove('time') }
    Set-WtField $edit.Item 'title' ([string](Get-WtField $edit.Item 'title'))
    $entry = ConvertFrom-WtRoutineItem $edit.Item
    if ($entry.State -ne 'ok') { $fail.Reason = $entry.Problem; return $fail }
    if ($old -and (Get-WtRoutineRuleKey $old) -cne (Get-WtRoutineRuleKey $entry)) {
        if ($old.State -ne 'ok') { $fail.Reason = '정상인 루틴만 나눌 수 있습니다'; return $fail }
        $cut = if ($null -ne $From) { ConvertFrom-WtRoutineDate $From } else { $old.Start }
        $until = ConvertFrom-WtRoutineDate (Get-WtField (Get-WtField $old.Item 'routine') 'until')
        if (-not $cut -or $cut -lt $old.Start -or ($until -and $cut -gt $until)) {
            $fail.Reason = '루틴 계열 안의 날짜를 고르세요'; return $fail
        }
        $previous = Copy-WtItem $old.Item
        if ($cut -gt $old.Start) {
            Set-WtField $previous.routine 'until' (ConvertTo-WtDateText $cut.AddDays(-1))
            Set-WtItemEdited $previous $stamp
        } else {
            $reason = Set-WtRecordDeleted $previous $true $stamp
            if ($reason) { $fail.Reason = $reason; return $fail }
        }
        $edit.Items[$edit.Index] = $previous
        Set-WtField $edit.Item.start 'date' (ConvertTo-WtDateText $cut)
        Set-WtField $edit.Item 'id' (New-WtId)
        Set-WtField $edit.Item 'origin' ([pscustomobject]@{ from = 'split'; id = $Id; at = $stamp })
        Set-WtField $edit.Item 'created' $stamp; Set-WtField $edit.Item 'updated' $stamp; Set-WtField $edit.Item 'rev' 0
        $edit.Items += , $edit.Item
    } elseif ($Id) { Set-WtItemEdited $edit.Item $stamp }
    else { $edit.Items += , $edit.Item }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $stamp))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $edit.Item.id; Store = $next }
}

function Set-WtRoutineDeleted($Store, [string]$Id, [bool]$Deleted = $true, [string]$At = (Get-WtStamp)) {
    if ($null -eq $Store) { $Store = Open-WtScheduleStore }
    $edit = Get-WtRecordEdit $Store $Id
    $reason = $edit.Reason; $stamp = Get-WtRoutineStamp $At
    if ($Store.Name -cne 'schedule' -or -not $Id -or -not $stamp) { $reason = '일정 핸들 · id · 앱 시각을 확인하세요' }
    if (-not $reason -and (ConvertFrom-WtRoutineItem $edit.Item).State -eq 'readonly') { $reason = '읽기 전용 항목입니다' }
    if (-not $reason) { $reason = Set-WtRecordDeleted $edit.Item $Deleted $stamp }
    if (-not $reason -and -not $Deleted -and (ConvertFrom-WtRoutineItem $edit.Item).State -ne 'ok') { $reason = '내용을 복구할 수 없는 루틴입니다' }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $stamp))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $next }
}

function Read-WtRoutineSlot([string]$Slot) {
    if ($Slot -cmatch '^[0-9]{4}-[0-9]{2}-[0-9]{2}(T[0-9]{2}:[0-9]{2})?$') {
        $date = ConvertFrom-WtDateText $Slot.Substring(0, 10)
        if ($date -and ($Slot.Length -eq 10 -or $null -ne (ConvertFrom-WtTimeText $Slot.Substring(11)))) { return $date }
    }
    $null
}

function Test-WtRoutineLogItem($Item) {
    (Test-WtRecordObject $Item) -and (Get-WtField $Item 'id') -is [string] -and [bool]$Item.id -and
        (Get-WtField $Item 'routine') -is [string] -and [bool]$Item.routine -and
        $null -ne (Read-WtRoutineSlot ([string](Get-WtField $Item 'slot'))) -and
        $null -ne (ConvertFrom-WtStamp ([string](Get-WtField $Item 'at'))) -and -not (Get-WtRecordProblem $Item)
}

$script:routineDoneCache = $null

function Get-WtRoutineDoneMap {
    $stamp = Get-WtStoreStamp 'routine-log'
    if ($script:routineDoneCache -and $script:routineDoneCache.Stamp -ceq $stamp) { return , $script:routineDoneCache.Done }
    $log = Open-WtStore -Name 'routine-log' -Schema 1
    if ($log.State -notin 'ok', 'missing') { throw "routine-log.json은 읽지 못했습니다. ($($log.Error))" }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $done = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($item in $log.Items) {
        $id = [string](Get-WtField $item 'id')
        if (-not $id -or -not $seen.Add($id) -or (Test-WtDeleted $item) -or -not (Test-WtRoutineLogItem $item)) { continue }
        $key = $item.routine.Length.ToString($script:inv) + ':' + $item.routine + $item.slot
        if (-not $done.ContainsKey($key)) { $done.Add($key, $item) }
    }
    $script:routineDoneCache = [pscustomobject]@{ Stamp = $stamp; Done = $done }
    , $done
}

function Get-WtRoutineSlots($Date, [string]$Now = (Get-WtStamp)) {
    Get-WtReadValue ("schedule:slots:$Date/" + ($Now -replace ':\d{2}(?=[+-])', '')) {
        $day = ConvertFrom-WtRoutineDate $Date; $stamp = Get-WtRoutineStamp $Now
        if (-not $day -or -not $stamp) { throw '날짜 · 앱 시각을 확인하세요' }
        $entries = @(Get-WtRoutineEntries (Get-WtScheduleData).Store)
        $done = Get-WtRoutineDoneMap
        $nowDate = (ConvertFrom-WtStamp $stamp).DateTime
        $dayOff = if ($entries.Count) { Test-WtRoutineDayOff $day } else { $false }
        foreach ($entry in $entries) {
            $nextFound = $false
            foreach ($slot in @(Get-WtRoutineSlotKeys $entry $day $dayOff)) {
                $key = $entry.Id.Length.ToString($script:inv) + ':' + $entry.Id + $slot
                $record = if ($done.ContainsKey($key)) { $done[$key] } else { $null }
                $isNext = $false
                if ($entry.Freq -ceq 'hourly' -and -not $nextFound) {
                    $time = ConvertFrom-WtTimeText $slot.Substring(11)
                    if ($day.Add($time) -gt $nowDate) { $isNext = $true; $nextFound = $true }
                }
                $routineTime = if ($null -ne $entry.Time) { $entry.Time.ToString('hh\:mm', $script:inv) } else { $null }
                [pscustomobject]@{ Routine = [pscustomobject]@{ Id = $entry.Id; Title = $entry.Title; Freq = $entry.Freq; Time = $routineTime; Links = @($entry.Links) }; Slot = $slot
                    Done = $null -ne $record; DoneAt = $(if ($record) { $record.at } else { $null }); Next = $isNext }
            }
        }
    }
}

function Set-WtRoutineCheck([string]$Routine, [string]$Slot, [bool]$Done, $Store, [string]$At = (Get-WtStamp)) {
    if ($null -eq $Store) { $Store = Open-WtStore -Name 'routine-log' -Schema 1 }
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = ''; Store = $Store }
    $stamp = Get-WtRoutineStamp $At; $day = Read-WtRoutineSlot $Slot
    if ($Store.Name -cne 'routine-log' -or -not $stamp -or -not $day -or -not $Routine) { $fail.Reason = '기록 핸들 · 앱 시각 · 루틴 · 차례 키를 확인하세요'; return $fail }
    $edit = Get-WtRecordEdit $Store ''
    $entries = @(Get-WtRoutineEntries (Get-WtScheduleData).Store | Where-Object { $_.Id -ceq $Routine })
    if ($entries.Count -ne 1 -or $Slot -cnotin @(Get-WtRoutineSlotKeys $entries[0] $day)) { $fail.Reason = '루틴에 없는 차례입니다'; return $fail }
    $matches = @($edit.Items | Where-Object { (Get-WtField $_ 'routine') -ceq $Routine -and (Get-WtField $_ 'slot') -ceq $Slot })
    if ($matches.Count -gt 1) { $fail.Reason = '같은 루틴 · 차례 기록이 겹칩니다'; return $fail }
    $id = ''
    if ($matches.Count) {
        $item = $matches[0]; $id = [string]$item.id
        if (-not (Test-WtRoutineLogItem $item) -or @($edit.Items | Where-Object { (Get-WtField $_ 'id') -ceq $id }).Count -ne 1) { $fail.Reason = '체크 기록의 형식 · id를 확인하세요'; return $fail }
        if ($Done) {
            if (Test-WtDeleted $item) {
                $reason = Set-WtRecordDeleted $item $false $stamp
                if ($reason) { $fail.Reason = $reason; return $fail }
            } else { Set-WtItemEdited $item $stamp }
            Set-WtField $item 'at' $stamp
        } elseif (-not (Test-WtDeleted $item)) { [void](Set-WtRecordDeleted $item $true $stamp) }
        else { return [pscustomobject]@{ Success = $true; Reason = ''; Id = $id; Store = $Store } }
    } elseif ($Done) {
        $id = New-WtId
        $edit.Items += , [pscustomobject][ordered]@{ id = $id; routine = $Routine; slot = $Slot; at = $stamp; deleted = $null
            created = $stamp; updated = $stamp; rev = 0 }
    } else { return [pscustomobject]@{ Success = $true; Reason = ''; Id = ''; Store = $Store } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $stamp))
    $script:routineDoneCache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $id; Store = $next }
}

# ---- 일정 체크 (끝냄)
$script:eventDoneCache = $null

function Test-WtEventLogItem($Item) {
    (Test-WtRecordObject $Item) -and (Get-WtField $Item 'id') -is [string] -and [bool]$Item.id -and
        (Get-WtField $Item 'event') -is [string] -and [bool]$Item.event -and
        $null -ne (ConvertFrom-WtDateText ([string](Get-WtField $Item 'date'))) -and
        $null -ne (ConvertFrom-WtStamp ([string](Get-WtField $Item 'at'))) -and -not (Get-WtRecordProblem $Item)
}

function Get-WtEventDone {
    $stamp = Get-WtStoreStamp 'event-log'
    if ($script:eventDoneCache -and $script:eventDoneCache.Stamp -ceq $stamp) { return , $script:eventDoneCache.Keys }
    $log = Open-WtStore -Name 'event-log' -Schema 1
    if ($log.State -notin 'ok', 'missing') { throw "event-log.json은 읽지 못했습니다. ($($log.Error))" }
    $keys = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($item in $log.Items) {
        $id = [string](Get-WtField $item 'id')
        if (-not $id -or -not $seen.Add($id) -or (Test-WtDeleted $item) -or -not (Test-WtEventLogItem $item)) { continue }
        [void]$keys.Add("$($item.event)@$($item.date)")
    }
    $script:eventDoneCache = [pscustomobject]@{ Stamp = $stamp; Keys = $keys }
    , $keys
}

function Set-WtEventCheck([string]$Event, [string]$Date, [bool]$Done, $Store, [string]$At = (Get-WtStamp)) {
    if ($null -eq $Store) { $Store = Open-WtStore -Name 'event-log' -Schema 1 }
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = ''; Store = $Store }
    $day = ConvertFrom-WtDateText $Date
    if ($Store.Name -cne 'event-log' -or -not (ConvertFrom-WtStamp $At) -or -not $day -or -not $Event) { $fail.Reason = '기록 핸들 · 앱 시각 · 일정 · 날짜를 확인하세요'; return $fail }
    $entries = @((Get-WtScheduleData).Entries | Where-Object { $_.Id -ceq $Event -and $_.State -eq 'ok' })
    if ($entries.Count -ne 1) { $fail.Reason = '일정을 찾지 못했습니다'; return $fail }
    $entry = $entries[0]
    $real = if (-not $entry.Repeat) { $day -eq $entry.Start.Date } else {
        $dates = Get-WtRepeatDates $entry.Repeat $entry.Start $day $day   # 목록 하나로 돌려준다. 파이프로 펴서 센다
        @($dates | Where-Object { $_.Date -eq $day }).Count -gt 0 -and -not $entry.Repeat.Skip.Contains($Date)
    }
    if (-not $real) { $fail.Reason = '일정에 없는 회차입니다'; return $fail }
    $edit = Get-WtRecordEdit $Store ''
    $matches = @($edit.Items | Where-Object { (Get-WtField $_ 'event') -ceq $Event -and (Get-WtField $_ 'date') -ceq $Date })
    if ($matches.Count -gt 1) { $fail.Reason = '같은 회차의 체크 기록이 겹칩니다'; return $fail }
    $id = ''
    if ($matches.Count) {
        $item = $matches[0]; $id = [string]$item.id
        if (-not (Test-WtEventLogItem $item) -or @($edit.Items | Where-Object { (Get-WtField $_ 'id') -ceq $id }).Count -ne 1) { $fail.Reason = '체크 기록의 형식 · id를 확인하세요'; return $fail }
        if ($Done) {
            if (Test-WtDeleted $item) {
                $reason = Set-WtRecordDeleted $item $false $At
                if ($reason) { $fail.Reason = $reason; return $fail }
            } else { return [pscustomobject]@{ Success = $true; Reason = ''; Id = $id; Store = $Store } }
            Set-WtField $item 'at' $At
        } elseif (-not (Test-WtDeleted $item)) { [void](Set-WtRecordDeleted $item $true $At) }
        else { return [pscustomobject]@{ Success = $true; Reason = ''; Id = $id; Store = $Store } }
    } elseif ($Done) {
        $id = New-WtId
        $edit.Items += , [pscustomobject][ordered]@{ id = $id; event = $Event; date = $Date; at = $At; deleted = $null; created = $At; updated = $At; rev = 0 }
    } else { return [pscustomobject]@{ Success = $true; Reason = ''; Id = ''; Store = $Store } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:eventDoneCache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $id; Store = $next }
}

# ---- 회차(날짜)별 반복 재활용 체크리스트 기록 (schedule-checklist-log.json, schema 1)
$script:checklistLogCache = $null

function Get-WtChecklistItemKeys([string[]]$Items) {
    $counts = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    $used = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $keys = [Collections.Generic.List[string]]::new()
    foreach ($raw in @($Items)) {
        $base = (([string]$raw).Trim() -replace '\s+', ' ')
        $prev = 0
        if (-not $counts.TryGetValue($base, [ref]$prev) -and $used.Add($base)) {
            $counts[$base] = 1
            $keys.Add($base)
        } else {
            $num = if ($prev -gt 0) { $prev + 1 } else { 2 }
            while (-not $used.Add("$base#$num")) { $num++ }
            $counts[$base] = $num
            $keys.Add("$base#$num")
        }
    }
    [string[]]$keys.ToArray()
}

function Get-WtScheduleChecklistMapKey([string]$TargetKind, [string]$TargetId, [string]$Date, [string]$SourcePage, [string]$SourceKey) {
    "$($TargetKind.Length):$TargetKind|$($TargetId.Length):$TargetId|$Date|$($SourcePage.Length):$SourcePage|$($SourceKey.Length):$SourceKey"
}

function Test-WtScheduleChecklistLogItem($Item) {
    if (-not (Test-WtRecordObject $Item)) { return $false }
    $id = Get-WtField $Item 'id'
    $kind = Get-WtField $Item 'targetKind'
    $tid = Get-WtField $Item 'targetId'
    $date = Get-WtField $Item 'date'
    $spage = Get-WtField $Item 'sourcePage'
    $skey = Get-WtField $Item 'sourceKey'
    $checked = Get-WtField $Item 'checked'
    $at = Get-WtField $Item 'at'
    ($id -is [string] -and [bool]$id) -and
        ($kind -is [string] -and $kind -cin 'event', 'routine') -and
        ($tid -is [string] -and [bool]$tid) -and
        ($date -is [string] -and $null -ne (ConvertFrom-WtDateText $date)) -and
        ($spage -is [string] -and [bool]$spage) -and
        ($skey -is [string] -and [bool]$skey) -and
        ($checked -is [array]) -and
        ($at -is [string] -and $null -ne (ConvertFrom-WtStamp $at)) -and
        (-not (Get-WtRecordProblem $Item))
}

function Get-WtScheduleChecklistMap {
    $stamp = Get-WtStoreStamp 'schedule-checklist-log'
    if ($script:checklistLogCache -and $script:checklistLogCache.Stamp -ceq $stamp) { return , $script:checklistLogCache.Map }
    $log = Open-WtStore -Name 'schedule-checklist-log' -Schema 1
    if ($log.State -notin 'ok', 'missing') { throw "schedule-checklist-log.json은 읽지 못했습니다. ($($log.Error))" }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $map = [Collections.Generic.Dictionary[string, Collections.Generic.HashSet[string]]]::new([StringComparer]::Ordinal)
    foreach ($item in $log.Items) {
        $id = [string](Get-WtField $item 'id')
        if (-not $id -or -not $seen.Add($id) -or (Test-WtDeleted $item) -or -not (Test-WtScheduleChecklistLogItem $item)) { continue }
        $key = Get-WtScheduleChecklistMapKey ([string]$item.targetKind) ([string]$item.targetId) ([string]$item.date) ([string]$item.sourcePage) ([string]$item.sourceKey)
        if ($map.ContainsKey($key)) { continue }
        $set = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($entryKey in @($item.checked)) {
            if ($entryKey -is [string] -and $entryKey) { [void]$set.Add($entryKey) }
        }
        $map.Add($key, $set)
    }
    $script:checklistLogCache = [pscustomobject]@{ Stamp = $stamp; Map = $map }
    , $map
}

function Get-WtScheduleChecklistState {
    param(
        [Parameter(Mandatory)][ValidateSet('event', 'routine')][string]$TargetKind,
        [Parameter(Mandatory)][string]$TargetId,
        [Parameter(Mandatory)][string]$Date,
        [Parameter(Mandatory)][string]$SourcePage,
        [Parameter(Mandatory)][string]$SourceKey
    )
    $map = Get-WtScheduleChecklistMap
    $key = Get-WtScheduleChecklistMapKey $TargetKind $TargetId $Date $SourcePage $SourceKey
    $found = $null
    if ($map.TryGetValue($key, [ref]$found)) {
        return , [Collections.Generic.HashSet[string]]::new($found, [StringComparer]::Ordinal)
    }
    , [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
}

function Set-WtScheduleChecklistItem {
    param(
        [Parameter(Mandatory)][string]$TargetKind,
        [Parameter(Mandatory)][string]$TargetId,
        [Parameter(Mandatory)][string]$Date,
        [Parameter(Mandatory)][string]$SourcePage,
        [Parameter(Mandatory)][string]$SourceKey,
        [Parameter(Mandatory)][string]$ItemKey,
        [Parameter(Mandatory)][bool]$Checked,
        $Store,
        [string]$At = (Get-WtStamp)
    )
    Edit-WtScheduleChecklistLog $Store $At $TargetKind $TargetId $Date $SourcePage $SourceKey $ItemKey $Checked
}

function Edit-WtScheduleChecklistLog($Store,$At,$TargetKind,$TargetId,$Date,$SourcePage,$SourceKey,$ItemKey,$Checked,[switch]$Reset) {
    if ($null -eq $Store) { $Store = Open-WtStore -Name 'schedule-checklist-log' -Schema 1 }
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = ''; Store = $Store }
    $stamp = ConvertFrom-WtStamp $At
    if ($Store.Name -cne 'schedule-checklist-log' -or !$stamp -or !(ConvertFrom-WtDateText $Date) -or
        $TargetKind -cnotin 'event','routine' -or !$TargetId -or !$SourcePage -or !$SourceKey -or (!$Reset -and !$ItemKey)) {
        $fail.Reason = if ($Reset) { '체크리스트 기록 핸들 · 대상 · 날짜를 확인하세요' } else { '체크리스트 기록 핸들 · 대상 · 날짜 · 항목 키를 확인하세요' }
        return $fail
    }
    $edit = Get-WtRecordEdit $Store ''
    $matches = @($edit.Items | Where-Object {
            (Get-WtField $_ 'targetKind') -ceq $TargetKind -and
            (Get-WtField $_ 'targetId') -ceq $TargetId -and
            (Get-WtField $_ 'date') -ceq $Date -and
            (Get-WtField $_ 'sourcePage') -ceq $SourcePage -and
            (Get-WtField $_ 'sourceKey') -ceq $SourceKey
        })
    if ($matches.Count -gt 1) { $fail.Reason = '같은 회차의 체크리스트 기록이 겹칩니다'; return $fail }
    $id = ''
    if ($matches.Count) {
        $item = $matches[0]; $id = [string]$item.id
        if (-not (Test-WtScheduleChecklistLogItem $item) -or @($edit.Items | Where-Object { (Get-WtField $_ 'id') -ceq $id }).Count -ne 1) {
            $fail.Reason = '체크리스트 기록의 형식 · id를 확인하세요'; return $fail
        }
        $wasDeleted=Test-WtDeleted $item
        $current=[Collections.Generic.List[string]]::new()
        $seen= [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        if (!$wasDeleted -and !$Reset) {
            foreach ($k in $item.checked) { if ($k -is [string] -and $k -and $seen.Add($k)) { $current.Add($k) } }
        }
        if (($Reset -and $wasDeleted) -or (!$Reset -and $seen.Contains($ItemKey) -eq $Checked)) {
            return [pscustomobject]@{ Success=$true; Reason=''; Id=$id; Store=$Store }
        }
        if ($Checked) { $current.Add($ItemKey) }
        elseif (!$Reset) { [void]$current.Remove($ItemKey) }
        if ($wasDeleted) {
            $reason=Set-WtRecordDeleted $item $false $At
            if ($reason) { $fail.Reason=$reason; return $fail }
        } elseif (!$current.Count) { [void](Set-WtRecordDeleted $item $true $At) }
        else { Set-WtItemEdited $item $At }
        Set-WtField $item 'checked' @($current.ToArray())
        Set-WtField $item 'at' $At
    } elseif ($Checked) {
        $id = New-WtId
        $edit.Items += , [pscustomobject][ordered]@{
            id = $id; targetKind = $TargetKind; targetId = $TargetId; date = $Date
            sourcePage = $SourcePage; sourceKey = $SourceKey; checked = @($ItemKey)
            at = $At; deleted = $null; created = $At; updated = $At; rev = 0
        }
    } else {
        return [pscustomobject]@{ Success = $true; Reason = ''; Id = ''; Store = $Store }
    }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now $stamp)
    $script:checklistLogCache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $id; Store = $next }
}

function Reset-WtScheduleChecklist {
    param(
        [Parameter(Mandatory)][string]$TargetKind,
        [Parameter(Mandatory)][string]$TargetId,
        [Parameter(Mandatory)][string]$Date,
        [Parameter(Mandatory)][string]$SourcePage,
        [Parameter(Mandatory)][string]$SourceKey,
        $Store,
        [string]$At = (Get-WtStamp)
    )
    Edit-WtScheduleChecklistLog $Store $At $TargetKind $TargetId $Date $SourcePage $SourceKey -Reset
}

function Get-WtRoutineHistory($From, $To, [string]$Routine, $Store) {
    $first = ConvertFrom-WtRoutineDate $From; $last = ConvertFrom-WtRoutineDate $To
    if (-not $first -or -not $last -or $first -gt $last) { throw '날짜 범위를 확인하세요' }
    if ($null -eq $Store) { $Store = Open-WtStore -Name 'routine-log' -Schema 1 }
    if ($Store.Name -cne 'routine-log' -or $Store.State -notin 'ok', 'missing') { throw "체크 기록을 읽지 못했습니다. ($($Store.Error))" }
    foreach ($item in $Store.Items) {
        $date = Read-WtRoutineSlot ([string](Get-WtField $item 'slot'))
        if ($date -and $date -ge $first -and $date -le $last -and (-not $Routine -or (Get-WtField $item 'routine') -ceq $Routine)) { Copy-WtItem $item }
    }
}

# ---- 3단계: 찾기 · 표 · 할 일 (설계 14장, 화면 없음)
$script:dueOverdueDays = 7
$script:dueSoonDays = 3
$script:findDays = 365
$script:scheduleQuerySpec = @{
    Default = 'text'; Hash = 'tag'; Fields = @('text', 'title', 'tag', 'date', 'is'); Plain = @('date', 'is')
    Bare = { param([string]$Value) if ($Value -cmatch '^[<>]?[0-9]{4}-[0-9]{2}-[0-9]{2}(\.\.[0-9]{4}-[0-9]{2}-[0-9]{2})?$') { 'date' } }
    Check = {
        param([string]$Field, [string]$Value)
        if ($Field -ceq 'date') { return ConvertFrom-WtQueryDate $Value }
        if ($Field -ceq 'is') {
            $flag = $Value.ToLowerInvariant()
            if ($flag -cnotin 'done', 'open', 'routine') { throw 'is:에는 done · open · routine을 씁니다.' }
            return $flag
        }
        $Value
    }
}

function ConvertFrom-WtScheduleTagText([string]$Text) {
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($part in @($Text -split '[,\s]+')) {
        $tag = $part.Trim().TrimStart('#')
        if ($tag -and $seen.Add($tag)) { $tag }
    }
}

function ConvertFrom-WtScheduleQuery {
    param([Parameter(Position = 0)][AllowEmptyString()][string]$Text = '')
    ConvertFrom-WtQuery -Text $Text -Spec $script:scheduleQuerySpec
}

function Get-WtScheduleQueryTerms($Node) {
    if ($null -eq $Node) { return }
    switch ($Node.Kind) {
        'term' { $Node }
        'not' { Get-WtScheduleQueryTerms $Node.Child }
        { $_ -in 'and', 'or' } { foreach ($child in @($Node.Children)) { Get-WtScheduleQueryTerms $child } }
    }
}

function Test-WtScheduleRowMatch($Node, $Row) {
    switch ($Node.Kind) {
        'all' { return $true }
        'not' { return -not (Test-WtScheduleRowMatch $Node.Child $Row) }
        'and' { foreach ($child in $Node.Children) { if (-not (Test-WtScheduleRowMatch $child $Row)) { return $false } }; return $true }
        'or' { foreach ($child in $Node.Children) { if (Test-WtScheduleRowMatch $child $Row) { return $true } }; return $false }
    }
    $value = [string]$Node.Value; $ignore = [StringComparison]::OrdinalIgnoreCase
    switch ($Node.Field) {
        'text' { return ([string]$Row.Title).IndexOf($value, $ignore) -ge 0 -or ([string]$Row.Note).IndexOf($value, $ignore) -ge 0 }
        'title' { return ([string]$Row.Title).IndexOf($value, $ignore) -ge 0 }
        'tag' {
            foreach ($tag in @($Row.Tags)) { if ([string]::Equals([string]$tag, $value, $ignore)) { return $true } }
            return $false
        }
        'date' {
            $range = Get-WtQueryDateRange $value
            if ($range.Op -ceq '<') { return $Row.Start.Date -lt $range.From }
            if ($range.Op -ceq '>') { return $Row.LastDay -gt $range.From }
            return $Row.Start.Date -le $range.To -and $Row.LastDay -ge $range.From
        }
        'is' {
            if ($value -ceq 'done') { return [bool]$Row.Done }
            if ($value -ceq 'open') { return -not $Row.Done }
            return $Row.Kind -ceq 'routine'
        }
    }
    $false
}

function New-WtScheduleEventRow($Occ, $DoneKeys) {
    $multi = $Occ.LastDay -gt $Occ.Start.Date
    [pscustomobject]@{ Kind = 'event'; Key = $Occ.Key; Date = $Occ.Start.Date; Start = $Occ.Start; LastDay = $Occ.LastDay; AllDay = [bool]$Occ.AllDay; Multi = $multi
        Time = $(if ($Occ.AllDay) { $null } else { $Occ.Start.TimeOfDay }); Title = [string]$Occ.Title; Note = [string]$Occ.Note; Tags = @($Occ.Entry.Tags)
        Done = $null -ne $DoneKeys -and $DoneKeys.Contains($Occ.Key); DueDate = $(if ($Occ.AllDay -and $multi) { $Occ.LastDay } else { $Occ.Start.Date })
        Occurrence = $Occ; RoutineId = ''; Slot = ''; Progress = ''; RoutineDone = $false; Group = ''; Links = @(Get-WtScheduleLinks $Occ.Entry $Occ.Original) }
}

function New-WtScheduleRoutineRow($Slot, [datetime]$Date, [bool]$Hourly, [string]$Progress, [bool]$AllDone, [object[]]$Links) {
    $time = if ($Hourly) { ConvertFrom-WtTimeText $Slot.Slot.Substring(11) } elseif ($Slot.Routine.Time) { ConvertFrom-WtTimeText ([string]$Slot.Routine.Time) } else { $null }
    $start = if ($null -ne $time) { $Date.Date.Add($time) } else { $Date.Date }
    [pscustomobject]@{ Kind = 'routine'; Key = "$($Slot.Routine.Id)@$($Slot.Slot)"; Date = $Date.Date; Start = $start; LastDay = $Date.Date; AllDay = $null -eq $time; Multi = $false
        Time = $time; Title = [string]$Slot.Routine.Title; Note = ''; Tags = @(); Done = [bool]$Slot.Done; DueDate = $Date.Date
        Occurrence = $null; RoutineId = [string]$Slot.Routine.Id; Slot = [string]$Slot.Slot; Progress = $Progress; RoutineDone = $AllDone; Group = ''; Links = @($Links) }
}

function Get-WtScheduleRoutineRows([datetime]$Date, [string]$Now = (Get-WtStamp), [switch]$AllSlots) {
    $today = (ConvertFrom-WtStamp $Now).Date
    foreach ($group in @(Get-WtRoutineSlots -Date $Date -Now $Now | Group-Object { $_.Routine.Id })) {
        $all = @($group.Group); $hourly = $all[0].Routine.Freq -ceq 'hourly'
        $doneCount = @($all | Where-Object Done).Count
        $shown = if ($AllSlots -or -not $hourly -or $Date.Date -lt $today) { $all } else {
            $next = @($all | Where-Object Next | Select-Object -First 1)
            if ($next.Count) { $next } else { @($all[-1]) }
        }
        foreach ($slot in $shown) {
            New-WtScheduleRoutineRow $slot $Date $hourly $(if ($hourly) { "$doneCount/$($all.Count)" } else { '' }) ($doneCount -eq $all.Count) @($slot.Routine.Links)
        }
    }
}

function Get-WtScheduleRoutineRangeRows([datetime]$From, [datetime]$To, [string]$Now = (Get-WtStamp)) {
    $entries = @(Get-WtRoutineEntries (Get-WtScheduleData).Store | Where-Object { $_.State -eq 'ok' })
    if (-not $entries.Count) { return }
    $holiday = Get-WtHolidayData
    if ($holiday.Error) { throw $holiday.Error }
    $holidays = Get-WtHolidayDates $From $To
    $calendar = Get-WtCalendarItems $From $To -Exclude @('schedule')
    if (-not $calendar.Success) { throw ($calendar.Errors.Reason -join '; ') }
    $leave = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($item in @($calendar.Items | Where-Object { $_.Kind -ceq 'leave' -and -not (Test-WtCalendarPartDay $_) })) { [void]$leave.Add((ConvertTo-WtDateText $item.Date)) }
    $log = Open-WtStore -Name 'routine-log' -Schema 1
    if ($log.State -notin 'ok', 'missing') { throw "routine-log.json은 읽지 못했습니다. ($($log.Error))" }
    $done = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($item in $log.Items) { if (-not (Test-WtDeleted $item) -and (Test-WtRoutineLogItem $item)) { [void]$done.Add("$($item.routine)@$($item.slot)") } }
    for ($day = $From.Date; $day -le $To.Date; $day = $day.AddDays(1)) {
        $dayText = ConvertTo-WtDateText $day
        $dayOff = $holidays.Contains($dayText) -or $leave.Contains($dayText)
        foreach ($entry in $entries) {
            $hourly = $entry.Freq -ceq 'hourly'
            foreach ($key in @(Get-WtRoutineSlotKeys $entry $day $dayOff)) {
                $slot = [pscustomobject]@{ Routine = [pscustomobject]@{ Id = $entry.Id; Title = $entry.Title; Freq = $entry.Freq; Time = $(if ($null -ne $entry.Time) { $entry.Time.ToString('hh\:mm', $script:inv) }) }
                    Slot = $key; Done = $done.Contains("$($entry.Id)@$key"); Next = $false }
                New-WtScheduleRoutineRow $slot $day $hourly '' $slot.Done @($entry.Links)
            }
        }
    }
}

function Sort-WtScheduleRows([object[]]$Rows) {
    @($Rows | Sort-Object -Culture 'ko-KR' -Property @{ Expression = { $_.Date } }, @{ Expression = { -not $_.AllDay -and $_.Start.Date -ge $_.Date } },
        @{ Expression = { if ($_.AllDay -or $_.Start.Date -lt $_.Date) { [timespan]::Zero } else { $_.Start.TimeOfDay } } }, @{ Expression = { $_.Title } }, @{ Expression = { $_.Key } })
}

function Get-WtScheduleDue($Row, [datetime]$Today) {
    if ($Row.Done) { return [pscustomobject]@{ Text = ''; Overdue = $false; Soon = $false } }
    if ($Row.Kind -ceq 'routine') { return [pscustomobject]@{ Text = $(if ($Row.Date -eq $Today.Date) { '오늘' } else { '' }); Overdue = $false; Soon = $false } }
    $diff = ($Row.DueDate - $Today.Date).Days
    if ($diff -eq 0) { return [pscustomobject]@{ Text = '오늘'; Overdue = $false; Soon = $false } }
    if ($diff -gt 0) { return [pscustomobject]@{ Text = "D-$diff"; Overdue = $false; Soon = $diff -le $script:dueSoonDays -and $Row.AllDay -and $Row.Multi } }
    if (-$diff -le $script:dueOverdueDays) { return [pscustomobject]@{ Text = "$(-$diff)일 지남"; Overdue = $true; Soon = $false } }
    [pscustomobject]@{ Text = ''; Overdue = $false; Soon = $false }
}

function New-WtScheduleRowResult([object[]]$Rows, [string[]]$Problems, $From, $To, [int]$Limit = 0) {
    $all = @(Sort-WtScheduleRows $Rows)
    $cut = $Limit -gt 0 -and $all.Count -gt $Limit
    [pscustomobject]@{ Success = $true; Error = $null; Rows = $(if ($cut) { @($all[0..($Limit - 1)]) } else { $all }); Count = $all.Count; Truncated = $cut
        From = $From; To = $To; Problems = @($Problems | Where-Object { $_ }) }
}

function Get-WtScheduleMonthRows([datetime]$Month, [string]$Now = (Get-WtStamp)) {
    $first = [datetime]::new($Month.Year, $Month.Month, 1); $last = $first.AddMonths(1).AddDays(-1)
    $today = (ConvertFrom-WtStamp $Now).Date
    $data = Get-WtScheduleData
    if ($data.Error) { throw $data.Error }
    $problems = @(); $doneKeys = try { Get-WtEventDone } catch { $problems += $_.Exception.Message; $null }
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($occ in @(Get-WtScheduleOccurrences $data.Entries $first $last)) {
        $row = New-WtScheduleEventRow $occ $doneKeys
        if ($row.Date -lt $first) { $row.Date = $first }
        $rows.Add($row)
    }
    if ($today -ge $first -and $today -le $last) {
        try { foreach ($r in @(Get-WtScheduleRoutineRows $today -Now $Now)) { $rows.Add($r) } } catch { $problems += $_.Exception.Message }
    }
    New-WtScheduleRowResult $rows.ToArray() $problems $first $last
}

function Get-WtScheduleDueRows([string]$Now = (Get-WtStamp)) {
    Get-WtReadValue ("schedule:due:" + ($Now -replace ':\d{2}(?=[+-])', '')) {
        $today = (ConvertFrom-WtStamp $Now).Date
        $data = Get-WtScheduleData
        if ($data.Error) { throw $data.Error }
        $problems = @(); $doneKeys = try { Get-WtEventDone } catch { $problems += $_.Exception.Message; $null }
        $rows = [Collections.Generic.List[object]]::new()
        foreach ($occ in @(Get-WtScheduleOccurrences $data.Entries $today.AddDays(-$script:dueOverdueDays) $today.AddDays($script:dueSoonDays))) {
            $row = New-WtScheduleEventRow $occ $doneKeys
            if ($row.Start.Date -le $today -and $row.LastDay -ge $today) { $row.Group = 'today'; $row.Date = $today }
            elseif (-not $row.Done -and $row.DueDate -lt $today -and $row.DueDate -ge $today.AddDays(-$script:dueOverdueDays)) { $row.Group = 'overdue' }
            elseif (-not $row.Done -and $row.AllDay -and $row.Multi -and $row.Start.Date -gt $today -and $row.LastDay -le $today.AddDays($script:dueSoonDays)) { $row.Group = 'soon' }
            else { continue }
            $rows.Add($row)
        }
        try { foreach ($r in @(Get-WtScheduleRoutineRows $today -Now $Now)) { $r.Group = 'today'; $rows.Add($r) } } catch { $problems += $_.Exception.Message }
        $order = @{ overdue = 0; today = 1; soon = 2 }
        $result = New-WtScheduleRowResult $rows.ToArray() $problems $today.AddDays(-$script:dueOverdueDays) $today.AddDays($script:dueSoonDays)
        $result.Rows = @($result.Rows | Sort-Object -Stable -Property @{ Expression = { $order[$_.Group] } }, @{ Expression = { if ($_.Group -ceq 'soon') { $_.LastDay } else { [datetime]::MinValue } } })
        $result
    }
}

$script:dueCountCache = $null
function Get-WtScheduleDueCount([string]$Now = (Get-WtStamp)) { (Get-WtScheduleDueSummary -Now $Now).Count }

function Get-WtScheduleDueSummary([string]$Now = (Get-WtStamp), [switch]$ForBadge) {
    Get-WtReadValue ("schedule:summary:" + ($Now -replace ':\d{2}(?=[+-])', '')) {
        $stamp = ConvertFrom-WtStamp $Now
        $stores = Get-WtCalendarStores -Exclude @('schedule')
        $names = [Collections.Generic.HashSet[string]]::new([string[]]@('schedule','event-log','routine-log','holidays'), [StringComparer]::Ordinal)
        $calendarKey = if ($stores.Complete) { foreach ($name in $stores.Names) { [void]$names.Add($name) }; $stores.Key }
            else { ConvertTo-Json -Compress -Depth 5 -InputObject (Get-WtCalendarItems $stamp.Date $stamp.Date -Exclude @('schedule')) }
        $cache = $script:dueCountCache
        $version = @($stamp.Date.Ticks, $calendarKey, (Get-WtSettingsVersion), (Get-WtStoreVersion $names)) -join '#'
        $fresh = $cache -and $cache.Version -ceq $version -and [math]::Abs(($stamp - $cache.At).TotalSeconds) -lt 60
        if ($ForBadge -and $fresh -and $stores.Complete) { return $cache }
        $key = @(foreach ($name in $names) { Get-WtStoreStamp $name }) -join '#'
        if ($fresh -and $cache.Key -ceq $key) { return $cache }
        $counts = @{ overdue=0; today=0; soon=0 }
        $routines = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($row in (Get-WtScheduleDueRows -Now $Now).Rows) {
            if ($row.Kind -ceq 'event' -and !$row.Done) { $counts[$row.Group]++ }
            elseif ($row.Kind -ceq 'routine' -and !$row.RoutineDone -and $routines.Add($row.RoutineId)) { $counts.today++ }
        }
        $script:dueCountCache = [pscustomobject]@{ Key = $key; Version = $version; At = $stamp; Count = $counts.overdue + $counts.today + $counts.soon; Counts = $counts }
        $script:dueCountCache
    }
}

function Find-WtScheduleRows([AllowEmptyString()][string]$Query, [string]$Now = (Get-WtStamp), [int]$Limit = 500) {
    $parsed = ConvertFrom-WtScheduleQuery $Query
    if (-not $parsed.Success) { return [pscustomobject]@{ Success = $false; Error = $parsed.Error; Rows = @(); Count = 0; Truncated = $false; From = $null; To = $null; Problems = @() } }
    $today = (ConvertFrom-WtStamp $Now).Date
    $from = $today.AddDays(-$script:findDays); $to = $today.AddDays($script:findDays)
    $terms = @(Get-WtScheduleQueryTerms $parsed.Root)
    foreach ($term in @($terms | Where-Object Field -CEQ 'date')) {
        $range = Get-WtQueryDateRange ([string]$term.Value)
        $low = if ($range.Op -ceq '<') { $range.From.AddDays(-$script:findDays) } else { $range.From }
        $high = if ($range.Op -ceq '>') { $range.From.AddDays($script:findDays) } else { $range.To }
        if ($low -lt $from) { $from = $low }
        if ($high -gt $to) { $to = $high }
    }
    $data = Get-WtScheduleData
    if ($data.Error) { throw $data.Error }
    $problems = @(); $doneKeys = try { Get-WtEventDone } catch { $problems += $_.Exception.Message; $null }
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($occ in @(Get-WtScheduleOccurrences $data.Entries $from $to)) {
        $row = New-WtScheduleEventRow $occ $doneKeys
        if (Test-WtScheduleRowMatch $parsed.Root $row) { $rows.Add($row) }
    }
    $routineRows = @()
    try {
        $routineRows = if (@($terms | Where-Object { $_.Field -ceq 'is' -and $_.Value -ceq 'routine' }).Count) { @(Get-WtScheduleRoutineRangeRows $from $to -Now $Now) } else { @(Get-WtScheduleRoutineRows $today -Now $Now) }
    } catch { $problems += $_.Exception.Message }
    foreach ($r in $routineRows) { if (Test-WtScheduleRowMatch $parsed.Root $r) { $rows.Add($r) } }
    New-WtScheduleRowResult $rows.ToArray() $problems $from $to -Limit $Limit
}

Export-ModuleMember -Function Open-WtScheduleStore, Save-WtScheduleItems, Get-WtScheduleData, ConvertFrom-WtScheduleItem,
    Get-WtRepeatDates, Get-WtScheduleOccurrences, Get-WtScheduleDays, ConvertFrom-WtScheduleRow, Update-WtScheduleSchema,
    Import-WtScheduleLegacy, Get-WtScheduleLastImport, Save-WtScheduleItem, Set-WtScheduleDeleted, Set-WtScheduleOccurrence,
    Open-WtScheduleAlarmStore, Get-WtScheduleAlarms, Save-WtScheduleAlarms,
    New-WtRoutine, Save-WtRoutine, Set-WtRoutineDeleted, Get-WtRoutineSlots, Set-WtRoutineCheck, Get-WtRoutineHistory,
    Get-WtEventDone, Set-WtEventCheck, Get-WtScheduleLanes, Get-WtScheduleLinks, Get-WtScheduleItemLinks, Add-WtScheduleLink, Remove-WtScheduleLink,
    Get-WtChecklistItemKeys, Get-WtScheduleChecklistMap, Get-WtScheduleChecklistState, Set-WtScheduleChecklistItem, Reset-WtScheduleChecklist,
    ConvertFrom-WtScheduleTagText, ConvertFrom-WtScheduleQuery, Test-WtScheduleRowMatch, Get-WtScheduleDue, Get-WtScheduleRoutineRows,
    Get-WtScheduleMonthRows, Get-WtScheduleDueRows, Get-WtScheduleDueCount, Get-WtScheduleDueSummary, Find-WtScheduleRows, Get-WtRoutineEntries, ConvertFrom-WtRoutineItem
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\schedule\ScheduleData.psm1 끝 ----

Export-ModuleMember -Function @()
