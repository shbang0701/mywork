# @wt-addon {"id":"tickets","title":"티켓","icon":59861,"group":"일과","order":25,"hooks":["SettingRows"],"styles":["Table"]}
# 티켓 탭의 목록과 화면 이동. 자료는 첫 Refresh(또는 설정 → 기능 → 티켓)에서만 연다.
# 보는 것은 페이지(목록 · 티켓 · 템플릿 · 응답 폼 · 연락처), 고치는 것은 창(TicketEdit.psm1)이다.
# 표의 머리 · 열 폭 · 정렬 표시 · 찾기 칸 · 필터와 컬럼 펼침은 연락처 목록(TicketPeople.psm1)과 같이 쓴다.
$ErrorActionPreference = 'Stop'
$script:loaded = $false
$script:data = $null
$script:ui = @{}
$script:page = 'list'
$script:history=[Collections.Generic.Stack[object]]::new()
$script:drafts=@{}          # 티켓마다 적던 기록 글과 붙인 파일
$script:listChanged=$false  # 목록이 보이지 않는 동안 바뀌었다
$script:fixedColumns=[ordered]@{ status=@('상태',72); created=@('생성일',96); edited=@('수정일',96); due=@('마감일',96); done=@('완료일',96) }
$script:freeWidths=@{ class1=80; class2=96; class3=128 }

# 실제로 보이는 줄의 표시용 값. 목록 자료는 그대로 두고 화면에 들어온 줄만 만든다.
class WtTicketListRow {
    [string]$Id
    [string]$Title
    [string]$Class1
    [string]$Class2
    [string]$Class3
    [string]$Class4
    [string]$Class5
    [string]$Class6
    [string]$Class7
    [string]$Class8
    [string[]]$People      # 보이는 사람 컬럼마다 한 칸(Display.Roles 순서)
    [string[]]$PeopleTip
    [string]$Status
    [string]$Created
    [string]$Edited
    [string]$Due
    [string]$Done
    [bool]$Completed
    [object]$DueBrush
    [string]$DueTip
}

function Get-WtTicketBadge { if ($script:loaded -and $script:data.OpenCount) { $script:data.OpenCount } }

# 체크, 답글, 연락처 변경은 보통 진행 건수를 바꾸지 않는다.
function Update-WtTicketBadge {
    if ($script:shownCount -eq $script:data.OpenCount) { return }
    $script:shownCount=$script:data.OpenCount
    Update-WtNavBadges
}

# 화면과 설정이 같은 자료를 쓴다. 설정을 먼저 열었으면 여기서 읽는다
function Get-WtTicketAppData {
    if (!$script:loaded) {
        $script:data=Open-WtTicketData; $script:loaded=$true; $script:listChanged=$true
        Update-WtTicketBadge
    }
    $script:data
}

# 읽지 못한 자료를 다시 읽는다
function Reset-WtTicketAppData { $script:loaded=$false; $script:lastResult=$null; Get-WtTicketAppData }

function New-WtTicketsView {
    $xaml = @'
<Border {NS} Style="{DynamicResource Panel.Surface}">
  <Grid x:Name="Pages">
    <DockPanel x:Name="ListPage">
      <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="28,0,10,0">
        <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
        <TextBlock Text="티켓" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center"/>
        <TextBlock x:Name="CountText" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Margin="8,2,0,0" Typography.NumeralAlignment="Tabular" AutomationProperties.LiveSetting="Polite"/>
      </DockPanel>
      <Grid DockPanel.Dock="Top" Margin="16,0,16,12">
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
        <Grid x:Name="SearchSlot" Width="360" VerticalAlignment="Top"/>
        <StackPanel x:Name="Tools" Grid.Column="1" Orientation="Horizontal" Height="{DynamicResource F.Height.Control}" VerticalAlignment="Top" Margin="8,0,12,0"/>
        <WrapPanel x:Name="Conditions" Grid.Column="2" Margin="0,4,0,0"/>
      </Grid>
      <Grid Margin="16,0">
        <ScrollViewer x:Name="Across" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Disabled" HorizontalContentAlignment="Stretch" CanContentScroll="False" Focusable="False">
          <DockPanel x:Name="Table">
            <Border x:Name="Head" DockPanel.Dock="Top" Style="{DynamicResource Ticket.Head}"><Grid x:Name="Headers"/></Border>
            <ListBox x:Name="List" Style="{DynamicResource Ticket.List}" AutomationProperties.Name="티켓 목록"/>
          </DockPanel>
        </ScrollViewer>
        <Grid x:Name="Empty" Margin="0,32,0,0" Visibility="Collapsed"/>
      </Grid>
    </DockPanel>
    <Border x:Name="FormHost" Visibility="Collapsed"/>
    <Border x:Name="Notice" Style="{DynamicResource Ticket.Notice}" Visibility="Collapsed">
      <StackPanel Orientation="Horizontal">
        <TextBlock x:Name="NoticeText" Style="{DynamicResource Plan.NoticeText}" AutomationProperties.LiveSetting="Polite"/>
        <Button x:Name="NoticeUndo" Content="실행 취소" Style="{DynamicResource Plan.NoticeUndo}"/>
      </StackPanel>
    </Border>
  </Grid>
</Border>
'@
    $view = ConvertFrom-WtXaml $xaml
    $u = Get-WtNamedElements $view $xaml
    $script:ui = $u
    Add-WtViewStyles $u.Pages
    $script:page = 'list'
    $u.Templates = Add-WtTicketIcon $u.Actions 0xF0E3 '템플릿' '템플릿 (T)' { Open-WtTicketTemplates $script:data }
    $u.Replies = Add-WtTicketIcon $u.Actions 0xE715 '응답 폼' '응답 폼 (R)' { Open-WtTicketReplyPage $script:data }
    $u.Contacts = Add-WtTicketIcon $u.Actions 0xE716 '연락처' '연락처 (C)' { Open-WtTicketContacts $script:data }
    $u.Add = Add-WtTicketIcon $u.Actions 0xE710 '새 티켓' '새 티켓 (Ctrl+N)' { Show-WtTicketNew }

    Add-WtTicketSearch $u '번호 · 제목 · 사람 · 컬럼 값 · 템플릿 이름에서 찾습니다. (Ctrl+F)' { Update-WtTicketList }
    $u.Filter = Add-WtTicketIcon $u.Tools 0xE71C '필터' '필터' { Open-WtTicketFilter }
    $u.Columns = Add-WtTicketIcon $u.Tools 0xE80A '컬럼' '컬럼' { Open-WtTicketColumnFly }
    $u.Auto = Add-WtTicketIcon $u.Tools 0xE8CB '자동 정렬' '' { Switch-WtTicketAutoSort }

    # 개수 글이 같은 폭이어도 글꼴 크기 자원이 바뀌면 열 폭을 맞춘다. 이 구독은 탭을 종료할 때 해제한다.
    $fontProperty = [ComponentModel.DependencyPropertyDescriptor]::FromProperty([Windows.Controls.TextBlock]::FontSizeProperty,[Windows.Controls.TextBlock])
    $u.FontProperty=$fontProperty
    $u.FontChanged=[EventHandler]{ Update-WtTicketWidths $script:ui; Update-WtTicketWidths (Get-WtTicketContactPage) }
    $fontProperty.AddValueChanged($u.CountText,$u.FontChanged)
    $rowStyle=[Windows.Style]::new([Windows.Controls.ListBoxItem],(Get-WtStyleDictionary Table)['Ticket.Row'])
    $prepare=[Windows.RoutedEventHandler]{
        param($s,$e)
        if (!$s.HasContent) { return }
        if (!$s.Uid) {
            $s.Uid='ticket-row'
            $s.Add_DataContextChanged({ param($container,$change) Set-WtTicketContainer $container $change.NewValue })
        }
        Set-WtTicketContainer $s $s.Content
    }
    $rowStyle.Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::LoadedEvent,$prepare))
    $u.List.ItemContainerStyle=$rowStyle
    Register-WtTicketTable $u { param($item) Open-WtTicketPage $item.id }
    $view.Add_PreviewKeyDown({ param($s,$e)
        $key = switch ([string]$e.Key) { System { $e.SystemKey } ImeProcessed { $e.ImeProcessedKey } default { $e.Key } }
        if (Invoke-WtTicketsKey $key ([Windows.Input.Keyboard]::Modifiers) -Ime:($e.Key -eq 'ImeProcessed')) { $e.Handled = $true }
    })
    $u.NoticeTimer = New-WtPollTimer { Hide-WtTicketNotice }
    $u.NoticeTimer.Interval = [TimeSpan]::FromSeconds(10)
    $u.NoticeUndo.Add_Click({ $undo=$script:ui.NoticeUndo.Tag; Hide-WtTicketNotice; if ($undo) { & $undo.Do $undo.Value } })
    $view
}
# ---- 표 부품(티켓 목록과 연락처 목록). $View는 Pages(펼침을 붙이고 열 폭을 두는 Grid) · SearchSlot · Across · Table · Head · Headers · List를 가진 이름표다
function Add-WtTicketSearch($View,[string]$ToolTip,[scriptblock]$OnSearch) {
    $search=New-WtSearchBox '찾기'
    $View.Search=$search.Box
    $View.Search.ToolTip=$ToolTip
    [Windows.Automation.AutomationProperties]::SetName($View.Search,'찾기')
    [void]$View.SearchSlot.Children.Add($search.Root)
    $View.Debounce=New-WtPollTimer ({ $View.Debounce.Stop(); & $OnSearch }.GetNewClosure())
    $View.Debounce.Interval=[TimeSpan]::FromMilliseconds(120)
    $View.Search.Add_TextChanged({ $View.Debounce.Stop(); $View.Debounce.Start() }.GetNewClosure())
    $View.Search.Add_PreviewKeyDown({
        param($s,$e)
        if ($e.Key -eq 'Escape' -and $s.Text) { $s.Clear(); & $OnSearch; $e.Handled=$true; return }
        if ($e.Key -ne 'Down') { return }
        if ($View.Debounce.IsEnabled) { & $OnSearch }
        $list=$View.List
        if (!$list.Items.Count) { return }
        $list.SelectedIndex=0
        $list.ScrollIntoView($list.SelectedItem)
        $list.UpdateLayout()
        $row=$list.ItemContainerGenerator.ContainerFromIndex(0)
        if ($row) { [void]$row.Focus() }
        $e.Handled=$true
    }.GetNewClosure())
}
# 폭을 맞추고, 줄은 한 번 누르거나 Enter로 연다. 누른 줄에서 뗐을 때만 연다(끌거나 다른 화면에서 누른 채 온 것은 아니다)
function Register-WtTicketTable($View,[scriptblock]$OnOpen) {
    $View.List.Tag=$View.Across.Tag=@{View=$View; OnOpen=$OnOpen; Pressed=$null}
    Register-WtTableHead $View.Head $View.List { param($list) Set-WtTicketTableWidth $list.Tag.View }
    $View.Across.Add_SizeChanged({ param($s,$e) Set-WtTicketTableWidth $s.Tag.View })
    $View.List.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Return' -and $s.SelectedItem) { $e.Handled=$true; & $s.Tag.OnOpen $s.SelectedItem } })
    # 포커스가 있던 줄이 다시 만들어지면 목록 전체가 포커스를 받는다. 고른 줄로 넘긴다
    $View.List.Add_GotKeyboardFocus({ param($s,$e) if ([object]::ReferenceEquals($e.NewFocus,$s)) { Set-WtTicketRowFocus $s } })
    $View.List.Add_PreviewMouseLeftButtonDown({ param($s,$e) $s.Tag.Pressed=Get-WtTicketRowItem $s $e.OriginalSource })
    $View.List.Add_MouseLeftButtonUp({ param($s,$e)
        $pressed=$s.Tag.Pressed; $s.Tag.Pressed=$null
        if ($pressed -and [object]::ReferenceEquals($pressed,(Get-WtTicketRowItem $s $e.OriginalSource))) { $e.Handled=$true; & $s.Tag.OnOpen $pressed }
    })
}
# 고른 줄로 포커스를 옮긴다. 줄을 다시 만드는 중이거나 창이 닫히는 중일 수 있어 이번 일이 끝난 뒤에 한다.
# -Show면 그 줄까지 스크롤한다. 아니면 보던 자리를 지키고, 줄이 화면 밖이면 그대로 둔다
function Set-WtTicketRowFocus($List,[switch]$Show) {
    [void]$List.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action[object,object]]{
        param($list,$scroll)
        if (!$list.IsVisible -or $list.SelectedIndex -lt 0) { return }
        $list.UpdateLayout()
        if ($scroll) { $list.ScrollIntoView($list.SelectedItem); $list.UpdateLayout() }
        $row=$list.ItemContainerGenerator.ContainerFromIndex($list.SelectedIndex)
        if ($row) { [void]$row.Focus() }
    },$List,[bool]$Show)
}
function Get-WtTicketRowItem($List,$Source) {
    $row=[Windows.Controls.ItemsControl]::ContainerFromElement($List,$Source)
    if ($row -is [Windows.Controls.ListBoxItem]) { $row.Content }
}
# 머리와 찾기 줄의 아이콘 단추(28, 사이 4)
function Add-WtTicketIcon($Panel,[int]$Icon,[string]$Name,[string]$ToolTip,[scriptblock]$OnClick,$Value) {
    $button=New-WtButton '' Icon $Icon $ToolTip
    [Windows.Automation.AutomationProperties]::SetName($button,$Name)
    $button.VerticalAlignment='Center'
    if ($Panel.Children.Count) { $button.Margin='4,0,0,0' }
    $button.Tag=@{OnClick=$OnClick; Value=$Value}
    $button.Add_Click({ param($s,$e) & $s.Tag.OnClick $s.Tag.Value })
    [void]$Panel.Children.Add($button)
    $button
}

# ---- 컬럼: 번호 · 제목은 늘 보이고, 나머지는 설정의 순서와 목록에서 고른 표시를 따른다
function Get-WtTicketShown { $script:data.Preferences.View ?? $script:data.Preferences.Columns.shown }
# 사람 컬럼의 폭은 이름과 정렬 화살표가 다 보이는 만큼이다(88부터 120, 8 단위). 한글 한 자를 12, 그 밖을 4 · 7로 어림한다
function Get-WtTicketRoleWidth([string]$Name) {
    $text=0; foreach ($char in $Name.ToCharArray()) { $text+=$char -eq ' ' ? 4 : [int]$char -lt 0x1100 ? 7 : 12 }
    [Math]::Clamp([Math]::Ceiling(($text+38)/8)*8,88,120)   # 38 = 좌우 12씩 + 사이 4 + 화살표 10
}
function Get-WtTicketAllColumns {
    $free=@{}; $roles=@{}
    foreach ($group in (Get-WtTicketColumns $script:data)) { $free[$group.key]=$group.name }
    foreach ($role in (Get-WtTicketRoles $script:data)) { $roles[$role.key]=$role.name }
    foreach ($key in $script:data.Preferences.Columns.order) {
        if ($free.ContainsKey($key)) { @{Key=$key; Name=$free[$key]; Width=($script:freeWidths[$key] ?? 104); Kind='sub'} }
        elseif ($roles.ContainsKey($key)) { @{Key=$key; Name=$roles[$key]; Width=(Get-WtTicketRoleWidth $roles[$key]); Kind='names'} }
        elseif ($script:fixedColumns.Contains($key)) {
            $spec=$script:fixedColumns[$key]
            @{Key=$key; Name=$spec[0]; Width=$spec[1]; Kind=($key -eq 'status' ? 'sub' : 'number')}
        }
    }
}
function Update-WtTicketColumns {
    $u=$script:ui
    $shown=@(Get-WtTicketShown)
    $columns=@(@{Key='id'; Name='번호'; Width=80; Kind='number'}; @{Key='title'; Name='제목'; Width=0; Kind='main'}) +
        @(Get-WtTicketAllColumns | Where-Object { $_.Key -in $shown })
    # 마감일 색은 한 곳에만: 마감일 컬럼을 숨기면 번호, 보이면 마감일
    $tinted='due' -in $shown ? 'due' : 'id'
    $signature=(@($columns | ForEach-Object { "$($_.Key)=$($_.Name)" }) -join '|')
    if ($u.ColumnSignature -ceq $signature) { return }
    $u.ColumnSignature=$signature
    $people=0
    foreach ($c in $columns) {
        if ($c.Kind -eq 'names') { $c.Field="People[$people]"; $c.Tip="PeopleTip[$people]"; $people++ }
        else { $c.Field=$c.Key.Substring(0,1).ToUpperInvariant()+$c.Key.Substring(1) }
        if ($c.Key -ceq $tinted) { $c.Tint='DueBrush'; $c.Tip='DueTip' }
    }
    $u.List.ItemTemplate=New-WtRowTemplate (Set-WtTicketHeaders $u $columns { param($key) Set-WtTicketSort $key }) -MutedBy Completed
}
# 열 머리를 만들고 줄 틀(New-WtRowTemplate)에 줄 칸을 돌려준다. $Columns: @{ Key; Name; Width(0이면 나머지); Field; Kind; Tint; Tip }
function Set-WtTicketHeaders($View,[object[]]$Columns,[scriptblock]$OnSort) {
    $View.VisibleColumns=$Columns
    $View.Headers.Children.Clear(); $View.Headers.ColumnDefinitions.Clear(); $View.SortButtons=[ordered]@{}
    foreach ($c in $Columns) {
        $col=[Windows.Controls.ColumnDefinition]::new()
        $width=$c.Width ? "Ticket.Width.$($c.Key)" : ''
        if ($width) { $col.SetResourceReference([Windows.Controls.ColumnDefinition]::WidthProperty,$width) }
        $View.Headers.ColumnDefinitions.Add($col)
        $button=New-WtButton ''
        Set-WtStyle $button 'Ticket.Sort'
        [Windows.Automation.AutomationProperties]::SetName($button,$c.Name)
        # 이름이 길면 이름을 줄이고(그때만 말풍선) 화살표는 늘 보인다
        $caption=New-WtText $c.Name 'Table.CellSub'; $caption.Margin=0; $caption.ToolTip=$c.Name
        $arrow=New-WtIcon 0xE70D; $arrow.FontSize=10; $arrow.Visibility='Collapsed'; $arrow.Margin='4,0,0,0'
        $row=[Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($arrow,'Right')
        foreach ($part in $arrow,$caption) { [void]$row.Children.Add($part) }
        $button.Content=$row
        $button.Tag=@{Key=$c.Key; Caption=$caption; Arrow=$arrow; OnSort=$OnSort}
        $button.Add_Click({ param($s,$e) & $s.Tag.OnSort $s.Tag.Key })
        [Windows.Controls.Grid]::SetColumn($button,$View.Headers.Children.Count)
        [void]$View.Headers.Children.Add($button)
        $View.SortButtons[$c.Key]=$button
        @{Field=$c.Field; Width=$width; Kind=$c.Kind; Tint=$c.Tint; Tip=$c.Tip}
    }
    $View.Scale=0
    Update-WtTicketWidths $View
}
# 정렬 중인 열의 글자와 화살표. $Key가 비면 어느 열에도 표시하지 않는다
function Update-WtTicketSortMarks($View,[string]$Key,[string]$Direction) {
    foreach ($button in $View.SortButtons.Values) {
        $active=$button.Tag.Key -ceq $Key
        Set-WtResource $button.Tag.Caption Foreground ($active ? 'B.Text.Primary' : 'B.Text.Tertiary')
        $button.Tag.Arrow.Visibility=$active ? 'Visible' : 'Collapsed'
        $button.Tag.Arrow.Text=[string][char]($Direction -eq 'desc' ? 0xE70D : 0xE70E)
    }
}
function Update-WtTicketWidths($View) {
    $scale=Get-WtFontScale
    if (!$View.VisibleColumns -or $View.Scale -eq $scale) { return }
    $View.Scale=$scale
    $minWidth=[Math]::Round($scale*200)   # 남는 폭을 쓰는 열의 최소 폭
    foreach ($c in $View.VisibleColumns) {
        if (!$c.Width) { continue }
        $width=[Math]::Round($scale*$c.Width); $minWidth+=$width
        $View.Pages.Resources["Ticket.Width.$($c.Key)"]=[Windows.GridLength]::new($width)
    }
    $View.ColumnWidth=$minWidth
    Set-WtTicketTableWidth $View
}
# 표는 보이는 폭을 채우고, 컬럼이 다 들어가지 않을 때만 옆으로 늘어난다. 폭을 정해 두지 않으면 긴 제목이 표를 넓힌다
function Set-WtTicketTableWidth($View) {
    if (!$View.ColumnWidth) { return }
    $need=$View.ColumnWidth+$View.Head.Padding.Right; $most=[Math]::Max($need,$View.Across.ActualWidth)
    if ($View.Table.MinWidth -ne $need) { $View.Table.MinWidth=$need }
    if ($View.Table.MaxWidth -ne $most) { $View.Table.MaxWidth=$most }
}

# ---- 찾기 줄: 정렬 · 필터 · 컬럼
function Set-WtTicketListOptions($Options) {
    $result=Set-WtTicketPreferences $script:data @Options
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return $false }
    Update-WtTicketList -Reapply
    $true
}
# 열 머리를 누르면 자동 정렬이 꺼지고 그 열로 정렬한다. 같은 열을 다시 누르면 방향을 바꾼다
function Set-WtTicketSort([string]$Key) {
    $sort=$script:data.Preferences.Sort
    $direction=!$sort.auto -and $sort.column -ceq $Key -and $sort.direction -eq 'asc' ? 'desc' : 'asc'
    [void](Set-WtTicketListOptions @{Sort=@{auto=$false; column=$Key; direction=$direction}})
}
function Switch-WtTicketAutoSort { [void](Set-WtTicketListOptions @{Sort=@{auto=(!$script:data.Preferences.Sort.auto); column='id'; direction='desc'}}) }

# 필터에서 고를 칸과 항목. 자유 컬럼은 설정에서 더하면 저절로 늘어난다. 하위 컬럼은 고른 상위 아래 것만, 상위 항목별로 묶는다
function Get-WtTicketFilterFields {
    $filter=$script:data.Preferences.Filter
    @{Key='status'; Name='상태'; Groups=@(,@{Name=''; Items=@(foreach ($id in 'open','hold','done') { @{Id=$id; Name=(Get-WtTicketStatus $id)} })})}
    $columns=@(Get-WtTicketColumns $script:data)
    foreach ($column in $columns) {
        $items=@(Get-WtTicketClasses $script:data $column.key)
        $top=$column.parent ? ($columns | Where-Object key -CEQ $column.parent) : $null
        $groups=if ($top) {
            foreach ($parent in (Get-WtTicketClasses $script:data $top.key)) {
                if ($filter[$top.key] -and $parent.id -cnotin $filter[$top.key]) { continue }
                $own=@($items | Where-Object parent -CEQ $parent.id | ForEach-Object { @{Id=$_.id; Name=$_.name} })
                if ($own.Count) { @{Name=$parent.name; Items=$own} }
            }
        } else { ,@{Name=''; Items=@($items | ForEach-Object { @{Id=$_.id; Name=$_.name} })} }
        @{Key=$column.key; Name=$column.name; Groups=@($groups)}
    }
    $days=$script:data.Preferences.Due.days
    @{Key='due'; Name='마감일'; Groups=@(,@{Name=''; Items=@(@{Id='late';Name='지남'},@{Id='today';Name='오늘'},@{Id='soon';Name="${days}일 안"},@{Id='later';Name='그 뒤'},@{Id='none';Name='없음'})})}
}
function Open-WtTicketFilter([string]$Field) {
    $u=$script:ui
    if (!$u.FilterFly) {
        $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility='Auto'; $scroll.Focusable=$false; $scroll.Padding='4'
        $u.FilterRight=New-WtStack; $scroll.Content=$u.FilterRight
        New-WtTicketFilterFly $u $scroll { if (Set-WtTicketListOptions @{Filter=@{}}) { Update-WtTicketFilterFly } }
        $u.FilterField='status'
    }
    $same=$u.FilterFly.IsOpen -and (!$Field -or $Field -ceq $u.FilterField)
    if ($Field) { $u.FilterField=$Field }
    if ($u.FilterFly.IsOpen -and !$same) { Update-WtTicketFilterFly; return }
    Update-WtTicketFilterFly
    [void](Open-WtFly $u.FilterFly $u.Filter)
}
# 필터의 틀: 왼쪽은 칸, 오른쪽은 $Right(그 칸의 항목), 아래는 초기화
function New-WtTicketFilterFly($View,$Right,[scriptblock]$OnReset) {
    $grid=ConvertFrom-WtXaml @'
<Grid {NS}><Grid.RowDefinitions><RowDefinition Height="240"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
  <Border Style="{DynamicResource Fly.Left}"><ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False"><StackPanel/></ScrollViewer></Border>
  <Border Grid.Row="1" Grid.ColumnSpan="2" Style="{DynamicResource Fly.Foot}"/>
</Grid>
'@
    $View.FilterFly=New-WtFly $View.Pages $grid 392 -Plain
    $View.FilterLeft=$grid.Children[0].Child.Content
    $View.FilterReset=New-WtButton '초기화'; Set-WtStyle $View.FilterReset 'Checklist.ActionLink'; $View.FilterReset.HorizontalAlignment='Left'
    $View.FilterReset.Add_Click($OnReset)
    $grid.Children[1].Child=$View.FilterReset
    [Windows.Controls.Grid]::SetColumn($Right,1); [void]$grid.Children.Add($Right)
}
# 왼쪽 칸 이름과 고른 개수. 누르면 & $OnField 칸
function Set-WtTicketFilterLeft($View,[object[]]$Fields,[hashtable]$Filter,[string]$Now,[scriptblock]$OnField) {
    $View.FilterReset.IsEnabled=@($Filter.Values | Where-Object { $_.Count }).Count -gt 0
    $View.FilterLeft.Children.Clear(); $View.FilterFly.First=$null
    foreach ($field in $Fields) {
        $count=@($Filter[$field.Key]).Where({ $null -ne $_ }).Count
        $item=New-WtFlyItem $field.Name ($count ? "$count" : '') -On:($field.Key -ceq $Now)
        $item.Tag=@{View=$View; Key=$field.Key; OnField=$OnField}
        $item.Add_Click({ param($s,$e) & $s.Tag.OnField $s.Tag.Key; [void]$s.Tag.View.FilterFly.First.Focus() })
        [void]$View.FilterLeft.Children.Add($item)
        if ($field.Key -ceq $Now) { $View.FilterFly.First=$item }
    }
}
function Update-WtTicketFilterFly([switch]$CountsOnly) {
    $u=$script:ui; $filter=$script:data.Preferences.Filter
    $fields=@(Get-WtTicketFilterFields)
    $now=@($fields | Where-Object Key -CEQ $u.FilterField)[0] ?? $fields[0]
    $u.FilterField=$now.Key
    Set-WtTicketFilterLeft $u $fields $filter $now.Key { param($key) $script:ui.FilterField=$key; Update-WtTicketFilterFly }
    if ($CountsOnly) { return }
    $u.FilterRight.Children.Clear()
    foreach ($group in $now.Groups) {
        if ($group.Name) { [void]$u.FilterRight.Children.Add((New-WtText $group.Name 'Fly.Group')) }
        foreach ($item in $group.Items) {
            $check=New-WtFlyCheck $item.Name ($item.Id -cin $filter[$now.Key])
            $check.Tag=@{Field=$now.Key; Id=$item.Id}
            $check.Add_Click({ param($s,$e) Set-WtTicketFilterChoice $s.Tag.Field $s.Tag.Id ([bool]$s.IsChecked) })
            [void]$u.FilterRight.Children.Add($check)
        }
    }
    if (!$u.FilterRight.Children.Count) { [void]$u.FilterRight.Children.Add((New-WtText '항목이 없습니다.' 'Fly.Group')) }
}
# 고르는 즉시 목록이 바뀐다. 고른 상위에 없는 하위 조건은 자료가 걸러 낸다
function Set-WtTicketFilterChoice([string]$Field,[string]$Id,[bool]$On) {
    $next=$script:data.Preferences.Filter.Clone()
    $next[$Field]=@(@($next[$Field]) | Where-Object { $_ -and $_ -cne $Id }) + @($On ? $Id : $null | Where-Object { $_ })
    if (Set-WtTicketListOptions @{Filter=$next}) { Update-WtTicketFilterFly -CountsOnly }
}
function Clear-WtTicketFilterField([string]$Field) {
    $next=$script:data.Preferences.Filter.Clone(); $next.Remove($Field)
    [void](Set-WtTicketListOptions @{Filter=$next})
}
# 연락처 카드와 연락처 목록의 「티켓」: 적힌 수만큼 보이게 찾기 글과 다른 조건을 풀고 그 사람으로 거른다
function Show-WtTicketsOfContact([string]$Id) {
    $script:ui.Search.Clear()
    $script:listChanged=$false
    Show-WtTicketList
    [void](Set-WtTicketListOptions @{Filter=@{person=$Id}})
}
function Open-WtTicketColumnFly {
    Update-WtTicketColumnFly
    [void](Open-WtFly $script:ui.ColumnFly $script:ui.Columns)
}
function Update-WtTicketColumnFly {
    $shown=@(Get-WtTicketShown)
    Set-WtTicketColumnFly $script:ui @(Get-WtTicketAllColumns) $shown (Test-WtTicketDefaultView $shown) { param($key,$on) Set-WtTicketShown $key $on } {
        if (Set-WtTicketListOptions @{View=$null}) { Update-WtTicketColumnFly }
    }
}
# 컬럼 체크와 「기본값으로」. 체크하면 & $OnPick 키 켬, 기본값으로를 누르면 & $OnReset
function Set-WtTicketColumnFly($View,[object[]]$Columns,[string[]]$Shown,[bool]$IsDefault,[scriptblock]$OnPick,[scriptblock]$OnReset) {
    if (!$View.ColumnFly) { $View.ColumnBody=New-WtStack; $View.ColumnFly=New-WtFly $View.Pages $View.ColumnBody 184 }
    $View.ColumnBody.Children.Clear()
    $click={ param($s,$e) & $OnPick $s.Tag ([bool]$s.IsChecked) }.GetNewClosure()
    foreach ($c in $Columns) {
        $check=New-WtFlyCheck $c.Name ($c.Key -in $Shown)
        $check.Tag=$c.Key
        $check.Add_Click($click)
        [void]$View.ColumnBody.Children.Add($check)
    }
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'; [void]$View.ColumnBody.Children.Add($line)
    $View.ColumnReset=New-WtFlyItem '기본값으로'
    $View.ColumnReset.Add_Click($OnReset)
    $View.ColumnReset.IsEnabled=!$IsDefault
    [void]$View.ColumnBody.Children.Add($View.ColumnReset)
}
function Test-WtTicketDefaultView([string[]]$Shown) { !(Compare-Object @($Shown) @($script:data.Preferences.Columns.shown)) }
function Set-WtTicketShown([string]$Key,[bool]$On) {
    $shown=@(@(Get-WtTicketShown) | Where-Object { $_ -cne $Key }) + @($On ? $Key : $null | Where-Object { $_ })
    # 기본과 같아지면 기본을 따른다. 나중에 설정에서 기본을 바꾸면 목록도 따라간다
    if (!(Set-WtTicketListOptions @{View=(Test-WtTicketDefaultView $shown) ? $null : $shown})) { return }
    $script:ui.ColumnReset.IsEnabled=!(Test-WtTicketDefaultView $shown)
}

# ---- 목록
function Initialize-WtTicketDisplay {
    $due=$script:data.Preferences.Due
    $script:display=@{Dates=@{}; Today=[datetime]::Today; Days=$due.days; Status=@{}; Names=[ordered]@{}; Roles=@(); Fields=@(); Brush=@{}}
    $keys=@($script:ui.VisibleColumns.Key)
    foreach ($group in (Get-WtTicketColumns $script:data)) {
        if ($group.key -notin $keys) { continue }
        $names=@{}
        foreach ($choice in (Get-WtTicketClasses $script:data $group.key -All)) { $names[$choice.id]=$choice.name }
        $script:display.Names[$group.key]=$names
    }
    $script:display.Roles=[string[]]@($script:ui.VisibleColumns | Where-Object Kind -eq 'names' | ForEach-Object Key)
    $script:display.Fields=@('created','edited','due','done' | Where-Object { $_ -in $keys })
    foreach ($status in 'open','hold','done') { $script:display.Status[$status]=Get-WtTicketStatus $status }
    foreach ($stage in 'late','today','soon') { $script:display.Brush[$stage]=Get-WtColorBrush $due.$stage }
}
# 실제로 보이는 컨테이너에만 표시용 행을 만든다. 재활용되면 새 자료로 즉시 교체한다.
function Set-WtTicketContainer($Container,$Item) {
    if (!$Item.id) { $Container.Tag=$null; return }
    $cache=$script:display
    $row=$Container.Tag
    if ($row -isnot [WtTicketListRow]) { $row=[WtTicketListRow]::new() }
    else { $Container.Tag=$null }  # 같은 객체여도 모든 바인딩을 새로 읽게 한다.
    $row.Id=$Item.id
    $row.Title=$Item.title
    foreach ($key in $cache.Names.Keys) { $row.$key=$cache.Names[$key][[string]$Item.$key] }
    if ($cache.Roles.Count) { Set-WtTicketRowPeople $row $Item $cache.Roles }
    $row.Status=$cache.Status[$Item.status]
    $row.Completed=$Item.status -ceq 'done'
    foreach ($field in $cache.Fields) {
        $value=[string]$Item.$field
        if (!$value) { $row.$field=''; continue }
        $day=$value.Substring(0,10)
        if (!$cache.Dates.ContainsKey($day)) { $cache.Dates[$day]=Format-WtTicketDate $day $cache.Today }
        $row.$field=$cache.Dates[$day]
    }
    $row.DueBrush=$row.DueTip=$null
    if ($Item.due -and !$row.Completed) {
        $row.DueBrush=$cache.Brush[(Get-WtTicketDueStage $Item $cache.Today $cache.Days)]
        if ($row.DueBrush) { $row.DueTip=Get-WtTicketDueTip $Item $cache.Today }
    }
    $Container.Tag=$row
    [Windows.Automation.AutomationProperties]::SetName($Container,"$($row.Id) $($row.Title)")
}
# 칸에는 첫 이름만(박민수 외 1), 말풍선에는 그 역할의 이름을 모두
function Set-WtTicketRowPeople($Row,$Item,[string[]]$Roles) {
    $Row.People=[string[]]::new($Roles.Count); $Row.PeopleTip=[string[]]::new($Roles.Count)
    for ($i=0; $i -lt $Roles.Count; $i++) {
        $Row.People[$i]=$Row.PeopleTip[$i]=Get-WtTicketPeopleText $script:data $Item $Roles[$i]
        if ($Item.people.Count -lt 2) { continue }
        $Row.PeopleTip[$i]=@(foreach ($line in $Item.people) { if ($line.role -ceq $Roles[$i]) { Get-WtTicketPersonName $script:data $line } }) -join ', '
    }
}
function Get-WtTicketDueTip($Item,[datetime]$Today=[datetime]::Today) {
    $left=((ConvertFrom-WtDateText $Item.due)-$Today).Days
    "마감 $(Format-WtTicketDate $Item.due $Today) · $($left -lt 0 ? "$(-$left)일 지남" : ($left ? "${left}일 남음" : '오늘'))"
}

function Update-WtTicketsView {
    [void](Get-WtTicketAppData)
    if ($script:listChanged -or !$script:display -or $script:display.Today -ne [datetime]::Today) {
        if ($script:page -eq 'list') { Update-WtTicketList -Reapply; $script:listChanged=$false } else { $script:listChanged=$true }
    }
}
function Update-WtTicketList([switch]$Reapply) {
    $u = $script:ui
    $u.Debounce.Stop()
    $dataNow = $script:data
    $errorStore = @($dataNow.Store,$dataNow.Setup,$dataNow.Preferences | Where-Object State -eq 'error')[0]
    foreach ($button in $u.Add,$u.Templates,$u.Replies,$u.Contacts,$u.Filter,$u.Columns,$u.Auto) { $button.IsEnabled=!$errorStore }
    if ($errorStore) {
        $u.Empty.Children.Clear()
        $retry = New-WtButton '다시 시도'
        $retry.Add_Click({ [void](Reset-WtTicketAppData); Update-WtTicketsView })
        [void]$u.Empty.Children.Add((New-WtEmptyState $errorStore.Error @($retry)).Root)
        $u.Empty.Visibility='Visible'
        $u.Table.Visibility='Hidden'
        return
    }
    Update-WtTicketColumns
    $sort = $dataNow.Preferences.Sort
    $options=@{Filter=$dataNow.Preferences.Filter; Sort=$sort.column; Direction=$sort.direction; Auto=[bool]$sort.auto; Today=[datetime]::Today}
    $result = Find-WtTicket $dataNow $u.Search.Text -Previous $script:lastResult @options
    Set-WtInputError $u.Search $result.Reason
    if ($result.Reason) {
        if (!$Reapply) { return }
        # 잘못 입력한 글과 오류 표시는 그대로 두고 마지막 정상 식에 새 필터/정렬을 적용한다.
        $result = Find-WtTicket $dataNow $script:lastQuery @options
    } else { $script:lastQuery=$u.Search.Text }
    $script:lastResult=$result
    $u.Empty.Children.Clear()
    $u.Table.Visibility='Visible'
    $selected = $u.List.SelectedItem.Id
    Initialize-WtTicketDisplay
    $u.List.ItemsSource = $result.Items
    $panel=Get-WtVisualChild $u.List ([Windows.Controls.VirtualizingStackPanel])
    foreach ($container in $panel.Children) {
        if ($container -is [Windows.Controls.ListBoxItem]) { Set-WtTicketContainer $container $container.Content }
    }
    if ($selected) { $u.List.SelectedItem = $dataNow.Rows[$selected] }
    $u.CountText.Text=$result.CountText
    if ($result.Items.Count) { $u.Empty.Visibility='Collapsed' }
    else {
        $message = if ($result.Total) { '조건에 맞는 티켓이 없습니다.' } else { '티켓이 없습니다.' }
        [void]$u.Empty.Children.Add((New-WtEmptyState $message).Root)
        $u.Empty.Visibility='Visible'
    }
    $u.Conditions.Children.Clear()
    foreach ($condition in $result.ChipItems) {
        # 사람 조건은 필터에 칸이 없어서 글은 누를 수 없고 ×만 있다
        $isPerson=$condition.Key -ceq 'person'
        $chip = New-WtFilterChip $condition.Text -Open:(!$isPerson) -Trim
        $chip.Root.Margin='0,0,4,4'
        $chip.Remove.Tag=$condition.Key
        $chip.Remove.ToolTip='조건 해제'
        [Windows.Automation.AutomationProperties]::SetName($chip.Remove,"$($condition.Text) 해제")
        if (!$isPerson) { $chip.Open.Tag=$condition.Key; $chip.Open.Add_Click({ param($s,$e) Open-WtTicketFilter $s.Tag }) }
        $chip.Remove.Add_Click({ param($s,$e) Clear-WtTicketFilterField $s.Tag })
        [void]$u.Conditions.Children.Add($chip.Root)
    }
    Set-WtStyle $u.Filter ($result.ChipItems.Count ? 'Btn.Icon.On' : 'Btn.Icon')
    Set-WtStyle $u.Auto ($sort.auto ? 'Btn.Icon.On' : 'Btn.Icon')
    $u.Auto.ToolTip=$sort.auto ? "자동 정렬 켜짐`n마감 촉박한 순 → 최근 생성 순 → 완료" : '자동 정렬 꺼짐'
    [Windows.Automation.AutomationProperties]::SetItemStatus($u.Auto,($sort.auto ? '켜짐' : '꺼짐'))
    Update-WtTicketSortMarks $u ($sort.auto ? '' : $sort.column) $sort.direction
}
function Select-WtTicketListItem([string]$Id) {
    $list = $script:ui.List
    $row = $script:data.Rows[$Id]
    if (!$row -or !$list.Items.Contains($row)) { return $false }
    $list.SelectedItem=$row
    $list.ScrollIntoView($row)
    return $true
}

# ---- 알림 줄 (목록 · 템플릿 · 응답 폼). 티켓 화면은 기록 칸 위에 제 줄이 있다
function Hide-WtTicketNotice {
    $script:ui.NoticeTimer.Stop()
    $script:ui.NoticeUndo.Tag=$null
    $script:ui.Notice.Visibility = 'Collapsed'
}
# $OnUndo는 $Value를 받는다. GetNewClosure로 감싸면 모듈의 $script: 값과 안쪽 함수를 못 쓴다
function Show-WtTicketNotice([string]$Message,[scriptblock]$OnUndo,$Value) {
    $u = $script:ui
    if (!$u.NoticeTimer) { return }
    $u.NoticeTimer.Stop()
    $u.NoticeText.Text = $Message
    $u.NoticeUndo.Tag = $OnUndo ? @{Do=$OnUndo; Value=$Value} : $null
    $u.NoticeUndo.Visibility = $OnUndo ? 'Visible' : 'Collapsed'
    $u.Notice.Visibility = 'Visible'
    $u.NoticeTimer.Start()
}

# ---- 화면 이동
function Get-WtTicketFlies {
    $script:ui.FilterFly; $script:ui.ColumnFly
    if ($script:page -eq 'detail') { foreach ($key in 'TimeFly','FileFly','CardFly','RoleFly') { $script:detail.$key }; $script:detail.Finder.Fly }
    if ($script:page -eq 'contacts') { $contacts=Get-WtTicketContactPage; $contacts.FilterFly; $contacts.ColumnFly }
    if ($script:page -eq 'reply') { Get-WtTicketReplyFlies }
}
function Close-WtTicketFlies { foreach ($fly in (Get-WtTicketFlies)) { Close-WtFly $fly } }
function Test-WtTicketFlyOpen { @(Get-WtTicketFlies | Where-Object IsOpen).Count -gt 0 }
# 목록이 아닌 페이지 하나를 카드에 올린다
function Show-WtTicketPage([string]$Page,$Root,$Focus) {
    Close-WtTicketFlies
    Hide-WtTicketNotice
    $script:page=$Page
    $script:ui.ListPage.Visibility='Collapsed'
    $script:ui.FormHost.Child=$Root
    $script:ui.FormHost.Visibility='Visible'
    if (!$Focus) { return }
    [void]$Focus.Focus()
    [void]$Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]({
        if ($Root.IsVisible -and !$Root.IsKeyboardFocusWithin) { [void]$Focus.Focus() }
    }.GetNewClosure()))
}
function Push-WtTicketHistory { $script:history.Push(@{Page=$script:page; Id=($script:page -eq 'detail' ? $script:detail.Id : '')}) }
function Open-WtTicketPage([string]$Id,[switch]$Compose) {
    if (!$Id -or !$script:data.Rows[$Id] -or $script:data.Rows[$Id].deleted) { return }
    Push-WtTicketHistory
    [void](Select-WtTicketListItem $Id)
    Show-WtTicketDetail $Id -Compose:$Compose
}
# -Compose: 커서를 기록 칸에 둔다(새 티켓을 만든 뒤 받은 메일을 바로 붙이게). -Record: 그 기록 줄을 골라 보인다
function Show-WtTicketDetail([string]$Id,[switch]$Compose,[string]$Record) {
    Close-WtTicketFlies
    $script:detail=Open-WtTicketDetailView $script:data $Id $script:drafts
    $script:detail.Root.Focusable=$true
    $script:detail.Root.FocusVisualStyle=$null
    Show-WtTicketPage 'detail' $script:detail.Root ($Compose ? $script:detail.Input : $script:detail.Root)
    if ($Record) { Update-WtTicketRecordsView $script:detail $Record }
}
# 응답을 기록으로 남긴 뒤: 티켓으로 돌아가 그 기록을 보인다
function Open-WtTicketRecord([string]$Id,[string]$Record) {
    if ($script:history.Count) { [void]$script:history.Pop() }
    Show-WtTicketDetail $Id -Record $Record
}
function Move-WtTicketBack {
    $previous=if ($script:history.Count) { $script:history.Pop() }
    if ($previous.Page -eq 'detail') { Show-WtTicketDetail $previous.Id }
    elseif ($previous.Page -eq 'templates') { Open-WtTicketTemplates $script:data -Back }
    else { Show-WtTicketList }
}
function Show-WtTicketList {
    $u=$script:ui
    Close-WtTicketFlies
    $script:page='list'
    $u.FormHost.Child=$null
    $u.FormHost.Visibility='Collapsed'
    $u.ListPage.Visibility='Visible'
    $script:history.Clear()
    if ($script:listChanged) {
        $scroll=Get-WtVisualChild $u.List ([Windows.Controls.ScrollViewer])
        if ($scroll) { $offset=$scroll.VerticalOffset }
        Update-WtTicketList -Reapply
        if ($scroll) { $scroll.ScrollToVerticalOffset($offset) }
        Update-WtTicketBadge
        $script:listChanged=$false
    }
    $focusList=[Action]{
        if ($script:page -ne 'list' -or !$script:ui.List.IsVisible -or [Windows.Input.Keyboard]::FocusedElement.IsVisible) { return }
        $list=$script:ui.List
        $target=$list
        if ($list.SelectedIndex -ge 0) {
            $list.UpdateLayout()
            $target=$list.ItemContainerGenerator.ContainerFromIndex($list.SelectedIndex) ?? $list
        }
        [void]$target.Focus()
    }
    $focusList.Invoke()
    [void]$u.List.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,$focusList)
}
# 자료가 바뀌었다. 목록은 돌아올 때 다시 읽고, 메뉴 숫자는 바로 또는 한가할 때 맞춘다
function Set-WtTicketViewChanged([switch]$DeferBadge) {
    $script:listChanged=$true
    if (!$DeferBadge) { Update-WtTicketBadge; return }
    if ($script:shownCount -eq $script:data.OpenCount -or $script:badgeUpdate.Status -eq 'Pending') { return }
    $script:badgeUpdate=$script:ui.Pages.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background,[Action]{ Update-WtTicketBadge })
}
# 설정 → 기능 → 티켓에서 컬럼 · 색 · 임박 기준을 바꾸거나 연락처를 고치면 떠 있는 화면에도 바로 보인다. $Contact: 되살려서 고를 연락처
function Update-WtTicketAfterSetting([string]$Contact) {
    $script:listChanged=$true
    if (!$script:ui.Pages) { return }
    if ($script:page -eq 'list') { Update-WtTicketList -Reapply; $script:listChanged=$false }
    elseif ($script:page -eq 'detail') { Update-WtTicketInfo $script:detail; Update-WtTicketPeopleView $script:detail }
    elseif ($script:page -eq 'contacts') { Update-WtTicketContactList $Contact }
    elseif ($script:page -eq 'templates') { Open-WtTicketTemplates $script:data -Back }
    elseif ($script:page -eq 'reply') { Update-WtTicketReplyView }
}

# ---- 고치는 창으로 가는 길
function Show-WtTicketNew {
    if ($script:page -ne 'list' -or !$script:ui.Add.IsEnabled) { return }
    Close-WtTicketFlies
    Hide-WtTicketNotice
    Show-WtTicketEditor (New-WtTicketEditor $script:data new -OnSaved {
        param($row)
        Set-WtTicketViewChanged
        Update-WtTicketList -Reapply
        Open-WtTicketPage $row.id -Compose
    })
}
function Show-WtTicketEdit {
    $id=$script:detail.Id
    Show-WtTicketEditor (New-WtTicketEditor $script:data edit $script:data.Rows[$id] -OnSaved {
        param($row)
        Set-WtTicketViewChanged
        Update-WtTicketDetailView $script:detail
    } -OnRemove { Remove-WtTicketFromView })
}
function Remove-WtTicketFromView {
    $id=$script:detail.Id
    $result=Set-WtTicketDeleted $script:data $id $true
    if (!$result.Success) { Show-WtRecordNotice $script:detail $result.Reason; return }
    $script:listChanged=$true
    Show-WtTicketList
    Show-WtTicketNotice "$id 티켓을 삭제했습니다." {
        param($id)
        $result=Set-WtTicketDeleted $script:data $id $false
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Set-WtTicketViewChanged
        if ($script:page -eq 'list') { Update-WtTicketList -Reapply; $script:listChanged=$false; [void](Select-WtTicketListItem $id) }
    } $id
}

# ---- 키: 글자 하나짜리는 글 칸 · 고르기 칸 · 메뉴 · 펼침 · 창에 있지 않을 때만 듣는다
function Get-WtTicketFocusNow { [Windows.Input.Keyboard]::FocusedElement }
function Test-WtTicketTyping {
    $focus=Get-WtTicketFocusNow
    $focus -is [Windows.Controls.Primitives.TextBoxBase] -or $focus -is [Windows.Controls.ComboBox] -or $focus -is [Windows.Controls.ComboBoxItem] -or $focus -is [Windows.Controls.MenuItem]
}
function Invoke-WtTicketsKey($Pressed,$Modifiers,[switch]$Ime) {
    $mod = [string]$Modifiers; $key=[string]$Pressed
    if (Test-WtTicketFlyOpen) { return $false }
    $page=$script:page
    if ($mod -eq 'None' -and $key.Length -eq 1 -and !(Test-WtTicketTyping)) {
        switch ("$page/$key") {
            'list/T' { if ($script:ui.Templates.IsEnabled) { Open-WtTicketTemplates $script:data }; return $true }
            'list/R' { if ($script:ui.Replies.IsEnabled) { Open-WtTicketReplyPage $script:data }; return $true }
            'list/C' { if ($script:ui.Contacts.IsEnabled) { Open-WtTicketContacts $script:data }; return $true }
            'contacts/N' { Show-WtTicketContactNew; return $true }
            'detail/E' { if ($script:detail.Draft) { Show-WtTicketEdit }; return $true }
            'detail/L' { if ($script:detail.Draft) { Show-WtTicketRelationDialog $script:detail }; return $true }
            'detail/P' { if ($script:detail.Draft) { Open-WtTicketPersonAdd $script:detail }; return $true }
            'detail/R' { if ($script:detail.Draft) { Open-WtTicketReplyPage $script:data $script:detail.Id }; return $true }
        }
    }
    if ($Ime) { return $false }   # 한글을 치는 중의 다른 키는 글 칸의 것이다
    if ($mod -eq 'Control' -and $key -eq 'N') {
        if ($page -eq 'list') { Show-WtTicketNew; return $true }
        if ($page -eq 'templates') { Show-WtTicketTemplateEditor $script:data; return $true }
        if ($page -eq 'contacts') { Show-WtTicketContactNew; return $true }
    }
    if ($mod -eq 'Control' -and $key -eq 'F') {
        if ($page -eq 'list') { [void](Set-WtInputFocus $script:ui.Search); return $true }
        if ($page -eq 'contacts') { [void](Set-WtInputFocus (Get-WtTicketContactPage).Search); return $true }
    }
    # 찾는 글이 있으면 Esc는 찾기 칸이 먼저 쓴다(글 비우기)
    if ($page -eq 'contacts' -and $key -eq 'Escape') { $search=(Get-WtTicketContactPage).Search; if ($search.Text -and $search.IsKeyboardFocusWithin) { return $false } }
    if ($page -eq 'detail') {
        if ($mod -eq 'Control' -and $key -eq 'V') { return (Invoke-WtTicketPaste $script:detail) }
        if ($mod -eq 'Control, Shift' -and $key -eq 'O') { Open-WtTicketFolder $script:detail; return $true }
        if ($key -eq 'Escape' -and ($script:detail.Editor -or $script:detail.OpenMenu.IsOpen -or $script:detail.PersonSlot.Visibility -eq 'Visible')) { return $false }
    }
    if ($page -eq 'reply' -and $mod -eq 'Control' -and $key -eq 'Return') { Copy-WtTicketReplyBody; return $true }
    if ($page -eq 'reply' -and $mod -eq 'None' -and $key -eq 'Escape' -and (Close-WtTicketReplyEdit)) { return $true }   # 원문 편집만 끝낸다
    if ($page -ne 'list' -and (($mod -eq 'None' -and $key -eq 'Escape') -or ($mod -eq 'Alt' -and $key -eq 'Left'))) {
        if ($page -eq 'reply' -and !(Save-WtTicketReplyPending)) { return $true }
        Move-WtTicketBack
        return $true
    }
    return $false
}
function Stop-WtTickets {
    if (!$script:ui.Debounce) { return }
    $script:ui.Debounce.Stop()
    $script:ui.NoticeTimer.Stop()
    $script:ui.FontProperty.RemoveValueChanged($script:ui.CountText,$script:ui.FontChanged)
    Stop-WtTicketReply
}

Register-WtAddon -Id 'tickets' -Title '티켓' -Icon 0xE9D5 -Group '일과' -Order 25 `
    -Badge { Get-WtTicketBadge } -BadgeToolTip '진행중 {0}' -BadgeKind count `
    -NewView { New-WtTicketsView } -Refresh { param($view) Update-WtTicketsView } `
    -PageKey { param($Key,$Modifiers) Invoke-WtTicketsKey $Key $Modifiers } `
    -SettingRows { New-WtTicketSettingRows } `
    -SavePending { Save-WtTicketReplyPending } `
    -ConfirmExit @{Pending={ Test-WtTicketEditorDirty }; Confirm={ Close-WtTicketEditor }} -OnExit { Stop-WtTickets } `
    -Help @('끝낼 때까지 챙길 일을 번호로 관리합니다. 기록에 메일 · 그림 · 파일을 붙이고, 응답 폼으로 회신 메일을 만듭니다.',
        '기록의 시각을 누르면 고칠 수 있고 시각 순으로 다시 놓입니다. 처음 적은 시각은 남습니다.',
        '템플릿과 응답 폼은 목록 오른쪽 위에서 엽니다. 템플릿의 체크 줄에 참고(명령 · 주의할 점)를 마크다운으로 달아 두면, 티켓에서 밑줄이 있는 그 줄의 글을 눌러 봅니다.',
        '응답 폼은 다른 탭의 대장에서 값을 불러올 수 있습니다. 위에서부터 작업, 수신, 참조, 제목, 첨부, 본문 순서로 복사하고, 복사한 줄은 체크로 남습니다.',
        '티켓의 사람은 연락처에서 고릅니다. 이름을 누르면 전화 · 메일을 복사할 수 있고, 없는 이름을 쓰면 그 자리에서 연락처가 생깁니다.',
        '자동 정렬은 마감이 가까운 티켓을 위로 올립니다. 마감일 글자 뒤의 색은 지남 · 오늘 · 임박을 뜻합니다.',
        '컬럼 · 마감일 색 · 임박 기준은 설정 → 기능 → 티켓에서 고칩니다.') `
    -Shortcuts @(@('Ctrl + N','새 티켓 · 새 템플릿','목록'),@('Ctrl + F','찾기','목록'),@('Enter','고른 티켓 열기','목록'),@('T','템플릿','목록'),@('R','응답 폼','목록'),@('C','연락처','목록'),
        @('E','편집','티켓'),@('P','사람 추가','티켓'),@('L','관련 티켓 추가','티켓'),@('R','응답 폼','티켓'),@('Ctrl + Shift + O','첨부 폴더 열기','티켓'),
        @('Ctrl + V','메일 · 그림 · 파일 · 글 붙이기','티켓'),@('Enter','기록 추가','티켓'),@('Esc / Alt + ←','뒤로','티켓'),
        @('N / Ctrl + N','새 연락처','연락처'),@('Ctrl + F','찾기','연락처'),@('Enter','고른 연락처 편집','연락처'),
        @('Enter / Shift + Enter','다음 칸 / 칸 안에서 줄 바꾸기','응답 폼'),@('Ctrl + Enter','본문 복사','응답 폼'),@('Ctrl + B','원문에서 굵게','응답 폼'),@('Esc','본문 편집 끝내기 / 뒤로','응답 폼'),
        @('Ctrl + S','저장','편집 창'),@('Shift + Enter','체크 줄에 참고 쓰기','편집 창'),@('F4 / Alt + ↓','마감일 달력','편집 창'),@('Alt + ↑ / Alt + ↓','체크 줄 · 컬럼 항목 순서 바꾸기','편집 창'))

Export-ModuleMember -Function Add-WtTicketSearch, Register-WtTicketTable, Set-WtTicketRowFocus, Set-WtTicketHeaders, Update-WtTicketSortMarks, Update-WtTicketWidths,
    New-WtTicketFilterFly, Set-WtTicketFilterLeft, Set-WtTicketColumnFly, Show-WtTicketsOfContact, Reset-WtTicketAppData
Export-ModuleMember -Function Get-WtTicketAppData, Add-WtTicketIcon, Move-WtTicketBack, Show-WtTicketPage, Push-WtTicketHistory, Show-WtTicketDetail, Show-WtTicketEdit,
    Set-WtTicketViewChanged, Update-WtTicketAfterSetting, Show-WtTicketList, Open-WtTicketPage, Open-WtTicketRecord, Show-WtTicketNotice, Get-WtTicketDueTip
