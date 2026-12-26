# @wt-part {"id":"shares","title":"공유폴더","icon":59598,"order":40,"styles":["Ledger"]}
# @wt-value {"id":"shares","name":"공유폴더 대장","item":"공유폴더","names":["공유폴더","경로","관리자","읽기/쓰기 그룹","읽기 그룹","도메인","스토리지","할당량","사용량","남은 용량","이전 이름","이전 경로","이전 할당량"]}
# WorkTool 새 버전(WPF) — workflows/shares 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\workflows\shares\Shares.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.shares.Shares' -ScriptBlock {
# 업무 탭의 공유폴더 모듈: 어느 공유폴더에 누가 어떤 권한으로 들어 있는지 본다. 설계는 docs/plans/shares-design.md
# 왼쪽 카드와 모듈 줄은 업무 탭의 틀(Workflows.psm1)이 그리고, 이 모듈은 목록(New-WtShareList)과 화면(New-WtShareView)을 준다.
# - 여기: 목록(도메인 접기, 찾기, 필터), 공유폴더 페이지, 구성원, 용량 갱신, 알림 줄. 고치는 창 셋은 SharesDialog.psm1, 자료는 SharesData.psm1, AD 비교는 SharesSync.psm1.
# - 보는 것은 페이지, 고치는 것은 창이다. 묻지 않고 하고 실행 취소를 10초 보인다.
# - 목록과 구성원 표는 보이는 줄만 만든다. 줄 객체는 자료를 다시 읽거나 바꿀 때만 새로 만든다.
# 설정 shares.last(마지막으로 본 공유폴더), shares.collapsed(접은 도메인 id를 쉼표로 이은 글)
# 단축키(이 모듈이 골라져 있을 때): Ctrl+N 새 공유폴더, Ctrl+F 찾기, E 편집, Esc 구성원 닫기, 목록에서 ← 접기 → 펼치기

$ErrorActionPreference = 'Stop'

$script:data = $null          # Open-WtShareData. 처음 들어올 때 읽는다
$script:drawn = -1L           # 화면에 그린 자료의 번호(Revision)
$script:loading = $false
$script:listUi = @{}
$script:ui = @{}
$script:id = ''               # 보고 있는 공유폴더
$script:member = ''           # 고른 구성원(도메인 id/계정)
$script:group = ''            # 고른 권한 그룹. 그 그룹의 구성원만 보인다
$script:people = @{}          # 그려 둔 구성원 @{ Key; Rows }. Key는 자료의 번호, 공유폴더, 그룹
$script:folded = $null        # 접은 도메인 id 집합. 도메인이 없는 묶음은 none
$script:queryFolded = $null   # 찾는 동안에만 접은 도메인. 찾는 글이 바뀌면 비운다
$script:filter = @{ Domains = @(); States = @() }
$script:undo = $null          # 알림 줄의 실행 취소 @{ Undo; Id }
$script:filling = $false      # 목록을 채우는 중이라 고르기 이벤트를 듣지 않는다
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다
$script:busyText = '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'

Register-WtSettingDefault 'shares.last' ''
Register-WtSettingDefault 'shares.collapsed' ''

$script:states = [ordered]@{
    full  = @('용량 90% 이상', { param($f) (Get-WtSharePercent $f) -ge 90 })
    path  = @('경로 없음', { param($f) -not $f.path })
    group = @('권한 그룹 없음', { param($f) -not @($f.groups).Count })
}

# ---- 값
function Get-WtSharePercent($Folder) { if ($Folder.quota) { [int][Math]::Round(100 * [double]$Folder.used / $Folder.quota, [MidpointRounding]::AwayFromZero) } }
function Get-WtShareBucket($Folder) { if ($script:data.DomainById.ContainsKey([string]$Folder.domain)) { [string]$Folder.domain } else { 'none' } }
function Format-WtShareDay([string]$Text) { $day = ConvertFrom-WtDateText $Text.Substring(0, [Math]::Min(10, $Text.Length)); if (-not $day) { $Text } elseif ($day.Year -eq [datetime]::Today.Year) { $day.ToString('MM-dd') } else { $Text.Substring(0, 10) } }
function Split-WtShareOwner([string]$Text) {
    $mail = if ($Text -match '\S+@\S+') { $Matches[0].Trim('<', '>', '(', ')', ',', ';') } else { '' }
    @{ Name = ($Text -replace '\S+@\S+').Trim(' ', '<', '>', '(', ')', ',', ';'); Mail = $mail }
}

# ---- 읽기
function Update-WtShareView {
    if (-not $script:ui.Count) { return }
    if ($script:data) { Sync-WtShareView; return }
    if ($script:loading) { return }
    $script:loading = $true
    Show-WtShareState
    [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ if ($script:loading) { $script:loading = $false; Sync-WtShareView } })
}
function Sync-WtShareView([switch]$Force) {
    $script:loading = $false
    try { $script:data = Open-WtShareData -Force:$Force; $problem = [string]($script:data.LookupError ? $script:data.LookupError : $script:data.Error) } catch { $problem = $_.Exception.Message }
    if ($problem) { $script:drawn = -1L; $script:data = $null; Update-WtShareList; Show-WtShareState $problem; return }
    if ($null -eq $script:folded) { $script:folded = [Collections.Generic.HashSet[string]]::new([string[]]@(([string](Get-WtSetting 'shares.collapsed')).Split(',', [StringSplitOptions]::RemoveEmptyEntries))) }
    if ($script:data.Revision -eq $script:drawn -and $script:ui.Page.Visibility -eq 'Visible') { return }
    if (-not $script:id) { $script:id = [string](Get-WtSetting 'shares.last') }
    Update-WtShareScreen
}
function Update-WtShareScreen([switch]$Reveal) {
    $script:drawn = $script:data.Revision
    if (-not $script:data.FolderById[$script:id]) { $script:id = [string]$script:data.Folders[0].id; $script:group = '' }
    if ($script:member -and -not $script:data.Users.ContainsKey($script:member)) { $script:member = '' }
    Update-WtShareList -Reveal:$Reveal
    if ($script:id) { Show-WtSharePage } else { Show-WtShareState }
}
function Show-WtShareState([string]$Problem) {
    $ui = $script:ui
    $ui.Page.Visibility = 'Collapsed'
    $state = if ($script:loading) { New-WtEmptyState '불러오는 중…' }
    elseif ($Problem) {
        $retry = New-WtButton '다시 시도' -Icon 0xE72C; $retry.Add_Click({ $script:data = $null; Sync-WtShareView -Force })
        New-WtEmptyState $Problem $retry
    } else {
        $new = New-WtButton '새로 만들기' -Icon 0xE710; $new.Add_Click({ Show-WtShareEdit '' })
        $buttons = @($new)
        if (-not $script:data.Domains.Count) { $fetch = New-WtButton 'AD에서 가져오기' -Icon 0xE895; $fetch.Add_Click({ Show-WtShareFetch '' }); $buttons += $fetch }
        New-WtEmptyState '공유폴더가 없습니다.' $buttons
    }
    $state.Text.TextWrapping = 'Wrap'
    $ui.State.Content = $state.Root
    $ui.State.Visibility = 'Visible'
}

# ---- 왼쪽 목록
function New-WtShareList {
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새로 만들기 (Ctrl+N)'
    [Windows.Automation.AutomationProperties]::SetName($add, '새 공유폴더')
    $add.Add_Click({ Show-WtShareEdit '' })
    $head = New-WtPartListHead '공유폴더' @($add)
    [Windows.Automation.AutomationProperties]::SetLiveSetting($head.Title, 'Polite')
    $line = [Windows.Controls.DockPanel]::new(); Set-WtStyle $line 'Share.FindRow'
    $filter = New-WtButton '' -Kind Icon -Icon 0xE71C -ToolTip '필터'; $filter.Margin = [Windows.Thickness]::new(4, 0, 0, 0)
    [Windows.Automation.AutomationProperties]::SetName($filter, '필터')
    $filter.Add_Click({ param($s, $e) Open-WtShareFilter $s })
    [Windows.Controls.DockPanel]::SetDock($filter, 'Right'); [void]$line.Children.Add($filter)
    $find = New-WtSearchBox '찾기' -Compact
    [Windows.Automation.AutomationProperties]::SetName($find.Box, '공유폴더 찾기'); $find.Box.ToolTip = '이름, 경로, 관리자, 그룹 이름으로 찾습니다. (Ctrl+F)'
    [void]$line.Children.Add($find.Root)
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Share.List'
    [Windows.Automation.AutomationProperties]::SetName($list, '공유폴더 목록')
    $list.Add_SelectionChanged({ param($s, $e) if (-not $script:filling -and $s.SelectedItem -and -not $s.SelectedItem.IsHead) { Open-WtShareFolder $s.SelectedItem.Id } })
    $list.Add_PreviewKeyDown({ param($s, $e) if ((Get-WtKeyModifiers) -eq [Windows.Input.ModifierKeys]::None -and (Invoke-WtShareListKey $e.Key $e.OriginalSource)) { $e.Handled = $true } })
    $list.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
            param($s, $e)
            $row = $e.OriginalSource.DataContext
            if ($e.OriginalSource.Tag -ceq 'fold') { Switch-WtShareFold $row.Id } elseif ($e.OriginalSource.Tag -ceq 'fetch') { Show-WtShareFetch $row.Domain }
        })
    $none = New-WtText '' 'T.Sub'; $none.Margin = [Windows.Thickness]::new(20, 16, 12, 0); $none.VerticalAlignment = 'Top'; $none.Visibility = 'Collapsed'
    $body = [Windows.Controls.Grid]::new(); foreach ($x in $list, $none) { [void]$body.Children.Add($x) }
    $root = [Windows.Controls.DockPanel]::new()
    foreach ($x in $head.Root, $line) { [Windows.Controls.DockPanel]::SetDock($x, 'Top') }
    foreach ($x in $head.Root, $line, $body) { [void]$root.Children.Add($x) }

    $wait = New-WtPollTimer { $script:listUi.Wait.Stop(); Update-WtShareList }
    $wait.Interval = [TimeSpan]::FromMilliseconds(150)
    $find.Box.Add_TextChanged({ $script:queryFolded = [Collections.Generic.HashSet[string]]::new(); $script:listUi.Wait.Stop(); $script:listUi.Wait.Start() })
    $find.Box.Add_PreviewKeyDown({ param($s, $e) if ((Get-WtKeyModifiers) -eq [Windows.Input.ModifierKeys]::None -and (Invoke-WtShareFindKey $e.Key)) { $e.Handled = $true } })
    if ($script:listUi.Wait) { $script:listUi.Wait.Stop() }
    $script:queryFolded = [Collections.Generic.HashSet[string]]::new()
    $script:listUi = @{ Root = $root; Head = $head; Add = $add; Find = $find.Box; Filter = $filter; List = $list; None = $none; Wait = $wait; Body = $body; Fly = $null; FlyRows = $null }
    $root
}
function Test-WtShareFinding { [bool]$script:listUi.Find.Text.Trim() }
function Get-WtShareFolded { if (Test-WtShareFinding) { , $script:queryFolded } else { , $script:folded } }

function Select-WtShareFolders {
    $folders = $script:data.Folders
    if (Test-WtShareFinding) { $byId = $script:data.FolderById; $folders = @(foreach ($hit in (Find-WtShare $script:listUi.Find.Text)) { $byId[$hit.Key] }) }
    if ($script:filter.Domains.Count) { $folders = @($folders | Where-Object { (Get-WtShareBucket $_) -cin $script:filter.Domains }) }
    foreach ($state in $script:filter.States) { $test = $script:states[$state][1]; $folders = @($folders | Where-Object { & $test $_ }) }
    $folders
}
function Update-WtShareList([switch]$Reveal) {
    $ui = $script:listUi
    if (-not $ui.Count) { return }
    $ui.Wait.Stop()
    if (-not $script:data) { $script:filling = $true; try { $ui.List.ItemsSource = $null } finally { $script:filling = $false }; $ui.Head.Count.Text = ''; $ui.None.Visibility = 'Collapsed'; return }
    $folders = @(Select-WtShareFolders)
    $narrowed = (Test-WtShareFinding) -or $script:filter.Domains.Count -or $script:filter.States.Count
    $buckets = [ordered]@{}
    if (-not $narrowed) { foreach ($domain in $script:data.Domains) { $buckets[$domain.id] = [Collections.Generic.List[object]]::new() } }
    foreach ($folder in $folders) {
        $key = Get-WtShareBucket $folder
        if ($null -eq $buckets[$key]) { $buckets[$key] = [Collections.Generic.List[object]]::new() }
        $buckets[$key].Add($folder)
    }
    $folded = Get-WtShareFolded; $rows = [Collections.Generic.List[object]]::new(); $current = $null
    $synced = @{}
    foreach ($entry in $script:data.Groups.Values) { if ([string]::CompareOrdinal($entry.synced, [string]$synced[$entry.domain]) -gt 0) { $synced[$entry.domain] = $entry.synced } }
    foreach ($key in $buckets.Keys) {
        $domain = $script:data.DomainById[$key]; $own = $buckets[$key]; $shut = $folded.Contains($key) -and $own.Count
        $title = $domain ? $domain.name : '도메인 없음'; $here = $false
        if ($shut) { foreach ($folder in $own) { if ($folder.id -ceq $script:id) { $here = $true; break } } }
        $last = $synced[$key] ? "`n마지막 $(Format-WtShareTime $synced[$key])" : ''
        $rows.Add([pscustomobject]@{ IsHead = $true; Id = $key; Domain = $(if ($domain) { $key } else { '' }); Title = $title; Sub = [string]$domain.fqdn; Count = $own.Count; Shut = [bool]$shut; Here = $here
                Tip = $null; FetchTip = "AD에서 가져오기$last"; FetchName = "$title AD에서 가져오기"; Name = "$title, 공유폴더 $($own.Count)개, $($shut ? '접힘' : '펼침')" })
        if ($shut) { continue }
        foreach ($folder in $own) {
            $percent = Get-WtSharePercent $folder; $usage = $null -ne $percent ? "$percent%" : ''
            $row = [pscustomobject]@{ IsHead = $false; Id = $folder.id; Title = $folder.name; Usage = $usage; Warn = $percent -ge 90; Tip = $folder.name.Length -gt 18 ? $folder.name : $null; Name = "$($folder.name) $usage".Trim() }
            if ($folder.id -ceq $script:id) { $current = $row }
            $rows.Add($row)
        }
    }
    $scroll = Get-WtVisualChild $ui.List ([Windows.Controls.ScrollViewer]); $offset = $scroll.VerticalOffset
    $script:filling = $true
    try { $ui.List.ItemsSource = $rows.ToArray(); $ui.List.SelectedItem = $current } finally { $script:filling = $false }
    if ($scroll -and $offset) { $ui.List.UpdateLayout(); $scroll.ScrollToVerticalOffset($offset) }
    if ($Reveal -and $current) { $ui.List.ScrollIntoView($current) }
    $ui.Head.Count.Text = "  $($folders.Count)"
    $ui.None.Text = $narrowed ? '찾은 공유폴더가 없습니다.' : ''
    $ui.None.Visibility = $narrowed -and -not $folders.Count ? 'Visible' : 'Collapsed'
    $on = $script:filter.Domains.Count -or $script:filter.States.Count
    Set-WtStyle $ui.Filter $(if ($on) { 'Btn.Icon.On' } else { 'Btn.Icon' })
    [Windows.Automation.AutomationProperties]::SetItemStatus($ui.Filter, $(if ($on) { '켜짐' } else { '꺼짐' }))
}
function Switch-WtShareFold([string]$Key) {
    $folded = Get-WtShareFolded
    if (-not $folded.Remove($Key)) { [void]$folded.Add($Key) }
    if (-not (Test-WtShareFinding)) { Save-WtShareFolded }
    Update-WtShareList
    Set-WtShareListFocus $Key
}
function Save-WtShareFolded { Set-WtSetting -UiState 'shares.collapsed' (@($script:folded | Sort-Object) -join ',') -Deferred }
function Set-WtShareListFocus([string]$Id) {
    $list = $script:listUi.List
    foreach ($row in $list.Items) {
        if ($row.Id -cne $Id) { continue }
        $list.ScrollIntoView($row); $list.UpdateLayout()
        $box = $list.ItemContainerGenerator.ContainerFromItem($row)
        if (-not $box) { return $false }
        $target = $box
        if ($row.IsHead) { foreach ($button in (Get-WtShareButtons $box)) { if ($button.Tag -ceq 'fold') { $target = $button } } }
        return $target.Focus()
    }
    $false
}
function Get-WtShareButtons($Root) {
    for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Root); $i++) {
        $child = [Windows.Media.VisualTreeHelper]::GetChild($Root, $i)
        if ($child -is [Windows.Controls.Button]) { $child } else { Get-WtShareButtons $child }
    }
}
function Invoke-WtShareListKey($Key, $Source) {
    $list = $script:listUi.List; $row = $Source.DataContext; $at = $list.Items.IndexOf($row)
    if ($at -lt 0) { return $false }
    $go = {
        param([int]$to)
        if ($to -lt 0 -or $to -ge $list.Items.Count) { return }
        $next = $list.Items[$to]
        if (-not $next.IsHead) { $list.SelectedItem = $next }   # 고르면 페이지가 따라 바뀐다
        elseif (-not $next.Count) { & $go ($to + [Math]::Sign($to - $at)); return }
        [void](Set-WtShareListFocus $next.Id)
    }
    switch ([string]$Key) {
        'Up' { & $go ($at - 1); return $true }
        'Down' { & $go ($at + 1); return $true }
        'Left' {
            if ($row.IsHead) { if (-not $row.Shut) { Switch-WtShareFold $row.Id } }
            else { [void](Set-WtShareListFocus (Get-WtShareBucket $script:data.FolderById[$row.Id])) }
            return $true
        }
        'Right' { if ($row.IsHead) { if ($row.Shut) { Switch-WtShareFold $row.Id } else { & $go ($at + 1) } }; return $true }
    }
    $false
}
function Invoke-WtShareFindKey($Key) {
    $ui = $script:listUi
    if ($Key -eq 'Escape') { if (-not $ui.Find.Text) { return $false }; $ui.Find.Clear(); Update-WtShareList -Reveal; return $true }
    if ($Key -notin 'Down', 'Return') { return $false }
    if ($ui.Wait.IsEnabled) { Update-WtShareList }
    foreach ($row in $ui.List.Items) { if (-not $row.IsHead) { $ui.List.SelectedItem = $row; [void](Set-WtShareListFocus $row.Id); break } }
    $true
}

function Open-WtShareFilter($Button) {
    $ui = $script:listUi
    if (-not $ui.Fly) {
        $scroll = [Windows.Controls.ScrollViewer]::new(); Set-WtStyle $scroll 'Fly.Scroll'; $scroll.MaxHeight = 384
        $ui.FlyRows = New-WtStack; $scroll.Content = $ui.FlyRows
        $ui.Fly = New-WtFly $ui.Body $scroll 216
    }
    Update-WtShareFilter
    [void](Open-WtFly $ui.Fly $Button -Right)
}
function Update-WtShareFilter {
    $rows = $script:listUi.FlyRows; $rows.Children.Clear()
    $counts = @{}; if ($script:data) { foreach ($folder in $script:data.Folders) { $counts[(Get-WtShareBucket $folder)]++ } }
    $line = {
        param([string]$kind, [string]$value, [string]$text, [int]$count)
        $check = New-WtFlyCheck $text ($value -cin $script:filter[$kind])
        $dock = [Windows.Controls.DockPanel]::new(); $label = $check.Content; $check.Content = $dock; $check.HorizontalContentAlignment = 'Stretch'
        $sub = New-WtText "$count" 'T.CaptionMuted'; $sub.VerticalAlignment = 'Center'; $sub.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        [Windows.Controls.DockPanel]::SetDock($sub, 'Right'); [void]$dock.Children.Add($sub); [void]$dock.Children.Add($label)
        $check.Tag = @{ Kind = $kind; Value = $value }
        $check.Add_Click({ param($s, $e) Switch-WtShareFilter $s.Tag.Kind $s.Tag.Value })
        [void]$rows.Children.Add($check)
    }
    if ($counts.Count -gt 1 -or $script:filter.Domains.Count) {
        [void]$rows.Children.Add((New-WtText '도메인' 'Fly.Group'))
        foreach ($domain in $script:data.Domains) { & $line 'Domains' $domain.id $domain.name ([int]$counts[$domain.id]) }
        if ($counts['none']) { & $line 'Domains' 'none' '도메인 없음' $counts['none'] }
    }
    [void]$rows.Children.Add((New-WtText '상태' 'Fly.Group'))
    foreach ($key in $script:states.Keys) { $test = $script:states[$key][1]; & $line 'States' $key $script:states[$key][0] @($script:data.Folders | Where-Object { & $test $_ }).Count }
    $edge = [Windows.Controls.Border]::new(); Set-WtStyle $edge 'Fly.Divider'; [void]$rows.Children.Add($edge)
    $clear = New-WtFlyItem '초기화'; $clear.IsEnabled = $script:filter.Domains.Count + $script:filter.States.Count -gt 0
    $clear.Add_Click({ $script:filter = @{ Domains = @(); States = @() }; Update-WtShareList; Update-WtShareFilter; [void]$script:listUi.Fly.Panel.MoveFocus([Windows.Input.TraversalRequest]::new('First')) })
    $script:listUi.FlyClear = $clear
    [void]$rows.Children.Add($clear)
}
function Switch-WtShareFilter([string]$Kind, [string]$Value) {
    $now = $script:filter[$Kind]
    $script:filter[$Kind] = if ($Value -cin $now) { @($now | Where-Object { $_ -cne $Value }) } else { @($now) + $Value }
    $script:listUi.FlyClear.IsEnabled = $script:filter.Domains.Count + $script:filter.States.Count -gt 0
    Update-WtShareList
}

# ---- 공유폴더 페이지
function New-WtShareView {
    foreach ($timer in $script:ui.NoticeTimer, $script:ui.CopyTimer, $script:ui.WhoWait) { if ($timer) { $timer.Stop() } }
    $script:data = $null; $script:drawn = -1L; $script:loading = $false; $script:id = ''; $script:member = ''; $script:group = ''; $script:folded = $null; $script:undo = $null; $script:filter = @{ Domains = @(); States = @() }
    $xaml = @'
<Border {NS} Style="{DynamicResource Panel.Surface}">
  <Grid>
    <DockPanel x:Name="Page" Visibility="Collapsed">
      <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Share.Head.Row}">
        <TextBlock x:Name="Title" DockPanel.Dock="Left" Style="{DynamicResource Plan.HeadTitle}" MaxWidth="360"/>
        <Button x:Name="NoPath" Style="{DynamicResource Checklist.ActionLink}" Content="경로 입력" HorizontalAlignment="Left" Margin="8,0,0,0"/>
        <Button x:Name="Path" Style="{DynamicResource Share.Copy}" ToolTip="누르면 복사합니다." Margin="4,0,0,0"/>
      </DockPanel>
      <Border x:Name="Side" DockPanel.Dock="Right" Style="{DynamicResource Share.Side}">
        <ScrollViewer x:Name="SideScroll" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False"><StackPanel x:Name="Info" Margin="24,4,16,16"/></ScrollViewer>
      </Border>
      <DockPanel>
        <Grid x:Name="RightHead" DockPanel.Dock="Top" Margin="24,4,24,0"/>
        <StackPanel x:Name="Groups" DockPanel.Dock="Top" Margin="12,0,12,16" Grid.IsSharedSizeScope="True" KeyboardNavigation.DirectionalNavigation="Contained"/>
        <DockPanel DockPanel.Dock="Top" Margin="24,0,24,0" Style="{DynamicResource Section.Head}">
          <Grid x:Name="WhoSlot" DockPanel.Dock="Right" Width="200" VerticalAlignment="Center" Margin="12,0,0,0"/>
          <TextBlock Style="{DynamicResource T.Strong}" Text="구성원" TextWrapping="NoWrap" VerticalAlignment="Center"/>
          <TextBlock x:Name="WhoCount" Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" TextWrapping="NoWrap" VerticalAlignment="Center" Margin="8,0,0,0" AutomationProperties.LiveSetting="Polite"/>
          <Button x:Name="All" Style="{DynamicResource Checklist.ActionLinkMuted}" Content="전체 보기" HorizontalAlignment="Left" Margin="4,0,0,0"/>
        </DockPanel>
        <Border x:Name="Head" DockPanel.Dock="Top" Margin="12,0,12,0" Style="{DynamicResource Table.Head}">
          <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="13*"/><ColumnDefinition Width="13*"/><ColumnDefinition Width="17*"/><ColumnDefinition Width="88"/></Grid.ColumnDefinitions>
            <TextBlock Text="이름" Style="{DynamicResource Table.HeadText}"/><TextBlock Grid.Column="1" Text="계정" Style="{DynamicResource Table.HeadText}"/><TextBlock Grid.Column="2" Text="부서" Style="{DynamicResource Table.HeadText}"/><TextBlock Grid.Column="3" Text="권한" Style="{DynamicResource Table.HeadText}"/></Grid>
        </Border>
        <Grid>
          <ListBox x:Name="Members" Style="{DynamicResource Share.Members}" Margin="12,0,0,0" AutomationProperties.Name="구성원"/>
          <TextBlock x:Name="NoMember" Style="{DynamicResource Table.Empty}" Margin="24,16,24,0"/>
        </Grid>
      </DockPanel>
    </DockPanel>
    <ContentControl x:Name="State" Focusable="False" Margin="24"/>
    <Border x:Name="Notice" Style="{DynamicResource Plan.Notice}" Visibility="Collapsed">
      <DockPanel HorizontalAlignment="Left">
        <Button x:Name="NoticeUndo" DockPanel.Dock="Right" Style="{DynamicResource Plan.NoticeUndo}" Content="실행 취소"/>
        <TextBlock x:Name="NoticeText" Style="{DynamicResource Plan.NoticeText}" AutomationProperties.LiveSetting="Polite"/>
      </DockPanel>
    </Border>
  </Grid>
</Border>
'@
    $root = ConvertFrom-WtXaml $xaml
    $ui = Get-WtNamedElements $root $xaml
    $ui.Root = $root; $ui.CardGrid = $root.Child; $ui.Buttons = @{}; $ui.Copied = $null; $ui.UsageFly = $null
    [void]$ui.RightHead.Children.Add((New-WtSectionHead '권한').Root)
    $ui.NoPath.Add_Click({ Show-WtShareEdit $script:id 'path' })
    $ui.Path.Add_Click({ param($s, $e) Copy-WtShareText $s $s.Content })
    $ui.All.Add_Click({ Set-WtShareGroup '' })
    $find = New-WtSearchBox '찾기' -Compact; [Windows.Automation.AutomationProperties]::SetName($find.Box, '구성원 찾기'); [void]$ui.WhoSlot.Children.Add($find.Root); $ui.Who = $find.Box
    $ui.WhoWait = New-WtPollTimer { $script:ui.WhoWait.Stop(); Update-WtShareMembers }; $ui.WhoWait.Interval = [TimeSpan]::FromMilliseconds(150)
    $ui.Who.Add_TextChanged({ $script:ui.WhoWait.Stop(); $script:ui.WhoWait.Start() })
    $ui.Who.Add_PreviewKeyDown({ param($s, $e)
            if ((Get-WtKeyModifiers) -ne [Windows.Input.ModifierKeys]::None) { return }
            if ($e.Key -eq 'Escape' -and $s.Text) { $s.Clear(); Update-WtShareMembers; $e.Handled = $true }
            elseif ($e.Key -in 'Down', 'Return') { if ($script:ui.WhoWait.IsEnabled) { Update-WtShareMembers }; if ($script:ui.Members.Items.Count) { $e.Handled = $true; Set-WtShareMember $script:ui.Members.Items[0].Key -Focus } }
        })
    $ui.Members.Add_SelectionChanged({ param($s, $e) if (-not $script:filling -and $s.SelectedItem) { Set-WtShareMember $s.SelectedItem.Key } })
    $ui.Members.Add_PreviewMouseLeftButtonDown({ param($s, $e)
            $box = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if ($box -is [Windows.Controls.ListBoxItem] -and $box.IsSelected) { $e.Handled = $true; Set-WtShareMember ''; [void]$box.Focus() }
        })
    $ui.NoticeUndo.Add_Click({ Undo-WtShareNotice })
    $ui.NoticeTimer = New-WtPollTimer { Hide-WtShareNotice }; $ui.NoticeTimer.Interval = [TimeSpan]::FromSeconds(10)
    $ui.CopyTimer = New-WtPollTimer { Reset-WtShareCopied }; $ui.CopyTimer.Interval = [TimeSpan]::FromSeconds(2)
    $root.Add_SizeChanged({ param($s, $e) $wide = $s.ActualWidth -ge 896; $script:ui.Side.Width = $wide ? 321 : 281; $script:ui.WhoSlot.Width = $wide ? 200 : 160; $script:ui.Info.Margin = $wide ? '24,4,16,16' : '20,4,16,16' })
    $script:ui = $ui
    Update-WtShareList
    $root
}
function Open-WtShareFolder([string]$Id, [string]$Member, [switch]$Unfold) {
    $folder = $script:data.FolderById[$Id]
    if (-not $folder) { return }
    $moved = $script:id -cne $Id
    $script:id = $Id; $script:member = $Member; $script:group = ''
    if ($script:ui.Who.Text) { $script:ui.Who.Clear() }
    if ((Get-WtSetting 'shares.last') -cne $Id) { Set-WtSetting -UiState 'shares.last' $Id -Deferred }
    if ($Unfold) {
        if ($moved -and -not (Test-WtShareFinding) -and $script:folded.Remove((Get-WtShareBucket $folder))) { Save-WtShareFolded }
        Update-WtShareList -Reveal
    }
    Show-WtSharePage
}
function Show-WtSharePage {
    $ui = $script:ui; $folder = $script:data.FolderById[$script:id]
    $ui.State.Visibility = 'Collapsed'; $ui.State.Content = $null; $ui.Page.Visibility = 'Visible'
    Reset-WtShareCopied
    $ui.Title.Text = $folder.name; $ui.Title.ToolTip = $folder.name.Length -gt 32 ? $folder.name : $null
    $ui.Path.Content = [string]$folder.path; $ui.Path.Visibility = $folder.path ? 'Visible' : 'Collapsed'; $ui.NoPath.Visibility = $folder.path ? 'Collapsed' : 'Visible'
    [Windows.Automation.AutomationProperties]::SetName($ui.Path, "$($folder.path) 복사")
    $list = $ui.Members; $script:filling = $true; try { $list.ItemsSource = $null } finally { $script:filling = $false }   # 다른 폴더의 스크롤 자리를 물려받지 않는다
    Update-WtShareGroups
    Update-WtShareMembers
    Update-WtShareSide
}

# ---- 권한 그룹과 구성원
function Update-WtShareGroups {
    $ui = $script:ui; $rights = Get-WtShareRights
    $groups = @(Get-WtShareGroups $script:data $script:id)
    if ($script:group -and $script:group -cnotin $groups.Id) { $script:group = '' }
    $ui.Groups.Children.Clear(); $ui.Buttons = @{}
    foreach ($group in $groups) {
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button $(if ($group.Id -ceq $script:group) { 'Share.Group.On' } else { 'Share.Group' })
        $button.Content = [pscustomobject]@{ Id = $group.Id; Label = $rights[$group.Right]; Name = $group.Name; CountText = "$($group.Count)명" }
        $button.SetResourceReference([Windows.Controls.ContentControl]::ContentTemplateProperty, 'Share.Group.Item')
        [Windows.Automation.AutomationProperties]::SetName($button, "$($rights[$group.Right]) $($group.Name) $($group.Count)명")
        $button.Add_Click({ param($s, $e) $id = $s.Content.Id; Set-WtShareGroup ($script:group -ceq $id ? '' : $id); [void]$script:ui.Buttons[$id].Focus() })
        $ui.Buttons[$group.Id] = $button
        [void]$ui.Groups.Children.Add($button)
    }
    if (-not $groups.Count) {
        $line = New-WtStack Horizontal 2; $line.Margin = [Windows.Thickness]::new(12, 4, 0, 4)
        $text = New-WtText '연결된 AD 그룹이 없습니다.' 'T.Sub'; $text.VerticalAlignment = 'Center'; [void](Add-WtChild $line $text)
        $add = New-WtButton '그룹 추가'; Set-WtStyle $add 'Checklist.ActionLink'; $add.Add_Click({ Show-WtShareEdit $script:id 'groups' }); [void](Add-WtChild $line $add)
        [void]$ui.Groups.Children.Add($line)
    }
}
function Set-WtShareGroup([string]$GroupId) {
    $script:group = $GroupId
    foreach ($id in $script:ui.Buttons.Keys) { Set-WtStyle $script:ui.Buttons[$id] $(if ($id -ceq $GroupId) { 'Share.Group.On' } else { 'Share.Group' }) }
    Update-WtShareMembers
}
function Update-WtShareMembers {
    $ui = $script:ui
    $ui.WhoWait.Stop()
    $key = "$($script:data.Revision)/$($script:id)/$($script:group)"
    if ($script:people.Key -cne $key) { $script:people = @{ Key = $key; Rows = @(Get-WtShareMembers $script:data $script:id $script:group) } }   # 찾을 때마다 다시 만들지 않는다
    $all = $script:people.Rows; $rows = $all
    foreach ($word in $ui.Who.Text.Split([char[]]" `t", [StringSplitOptions]::RemoveEmptyEntries)) { $like = '*' + [WildcardPattern]::Escape($word) + '*'; $rows = @(foreach ($row in $rows) { if ("$($row.Name)`n$($row.Account)`n$($row.Dept)" -like $like) { $row } }) }
    $current = $null
    if ($script:member) { foreach ($row in $rows) { if ($row.Key -ceq $script:member) { $current = $row; break } } }
    $script:filling = $true
    try { $ui.Members.ItemsSource = $rows; $ui.Members.SelectedItem = $current } finally { $script:filling = $false }
    if ($current) { $ui.Members.ScrollIntoView($current) }
    $ui.WhoCount.Text = "$($rows.Count)명"
    $ui.All.Visibility = $script:group ? 'Visible' : 'Collapsed'
    $ui.NoMember.Text = if ($rows.Count) { '' } elseif ($all.Count) { '찾은 구성원이 없습니다.' } elseif ($ui.Buttons.Count) { '구성원을 아직 가져오지 않았습니다.' } else { '' }
    $ui.NoMember.Visibility = $ui.NoMember.Text ? 'Visible' : 'Collapsed'
}
function Set-WtShareMember([string]$Key, [switch]$Focus) {
    $list = $script:ui.Members
    $target = $Key ? $Key : $script:member
    $script:member = $Key
    $row = $list.SelectedItem
    if ($row.Key -cne $target) { $row = $list.Items.Where({ $_.Key -ceq $target }, 'First')[0] }
    if ($list.SelectedItem.Key -cne $Key) {
        $script:filling = $true
        try { $list.SelectedItem = $Key ? $row : $null } finally { $script:filling = $false }
    }
    Update-WtShareSide
    $script:ui.SideScroll.ScrollToTop()
    if ($Focus -and $row) { $list.ScrollIntoView($row); $list.UpdateLayout(); $box = $list.ItemContainerGenerator.ContainerFromItem($row); if ($box) { [void]$box.Focus() } }
}

# ---- 오른쪽: 공유폴더의 정보 또는 고른 구성원
function Update-WtShareSide { $script:ui.Info.Children.Clear(); if ($script:member) { Add-WtSharePersonInfo } else { Add-WtShareFolderInfo } }
function Add-WtShareSection([string]$Title, [string]$Note) {
    $head = New-WtSectionHead $Title $Note; $box = New-WtStack
    if ($script:ui.Info.Children.Count) { $box.Margin = [Windows.Thickness]::new(0, 20, 0, 0) }
    [void]$box.Children.Add($head.Root); [void]$script:ui.Info.Children.Add($box)
    @{ Head = $head; Box = $box }
}
function Add-WtShareInfoRow($Box, [string]$Label, $Value) {
    $row = [Windows.Controls.DockPanel]::new(); Set-WtStyle $row 'Share.InfoRow'
    $name = New-WtText $Label 'Share.InfoLabel'; [Windows.Controls.DockPanel]::SetDock($name, 'Left'); [void]$row.Children.Add($name)
    if ($Value -is [string]) { $text = New-WtText $Value 'Share.Line'; $text.ToolTip = $Value.Length -gt 22 ? $Value : $null; $Value = $text }
    [void]$row.Children.Add($Value); [void]$Box.Children.Add($row)
}
function New-WtShareCopyValue([string]$Text, [string]$Copy, [string]$ToolTip = '누르면 복사합니다.') {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Share.CopyValue'; $button.Content = $Text; $button.Tag = $Copy ? $Copy : $Text; $button.ToolTip = $ToolTip
    [Windows.Automation.AutomationProperties]::SetName($button, "$Text 복사")
    $button.Add_Click({ param($s, $e) Copy-WtShareText $s $s.Tag })
    $button
}
function Add-WtShareFolderInfo {
    $folder = $script:data.FolderById[$script:id]
    $info = Add-WtShareSection '정보'
    $script:ui.EditLink = Add-WtSectionAction $info.Head '편집' { Show-WtShareEdit $script:id } $null '편집 (E)'
    $domain = $script:data.DomainById[[string]$folder.domain]
    if ($domain) {
        $line = [Windows.Controls.TextBlock]::new(); Set-WtStyle $line 'Share.Line'; $line.Inlines.Add([Windows.Documents.Run]::new("$($domain.name) "))
        $sub = [Windows.Documents.Run]::new([string]$domain.fqdn); $sub.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Caption'); $sub.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $line.Inlines.Add($sub)
        Add-WtShareInfoRow $info.Box '도메인' $line
    }
    if ($folder.storage) { Add-WtShareInfoRow $info.Box '스토리지' ([string]$folder.storage) }
    if ($folder.owner) {
        $owner = Split-WtShareOwner $folder.owner; $name = $owner.Name ? $owner.Name : $owner.Mail
        Add-WtShareInfoRow $info.Box '관리자' (New-WtShareCopyValue $name $owner.Mail ($owner.Mail ? "$($owner.Mail)`n누르면 메일을 복사합니다." : '누르면 복사합니다.'))
    }

    $use = Add-WtShareSection '용량'
    $script:ui.UsageLink = Add-WtSectionAction $use.Head '갱신' { Open-WtShareUsage }
    $percent = Get-WtSharePercent $folder
    if ($null -ne $percent) {
        $level = $percent -ge 100 ? 'B.Status.Error.Icon' : $percent -ge 90 ? 'B.Status.Warning.Icon' : 'B.Accent'
        $line = [Windows.Controls.DockPanel]::new(); $line.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
        $side = New-WtStack Horizontal 6; [Windows.Controls.DockPanel]::SetDock($side, 'Right'); $side.VerticalAlignment = 'Bottom'; $side.Margin = [Windows.Thickness]::new(8, 0, 0, 2)
        if ($percent -ge 90) { $warn = New-WtIcon 0xE814; $warn.FontSize = 14; Set-WtResource $warn Foreground $level; [void](Add-WtChild $side $warn) }
        $rate = New-WtText "$percent%" 'Share.Line'; [Windows.Documents.Typography]::SetNumeralAlignment($rate, 'Tabular'); [void](Add-WtChild $side $rate); [void]$line.Children.Add($side)
        $size = [Windows.Controls.TextBlock]::new(); Set-WtStyle $size 'T.Dialog'; $size.TextWrapping = 'NoWrap'; $size.Inlines.Add([Windows.Documents.Run]::new((Format-WtShareSize ($folder.used ?? 0))))
        $limit = [Windows.Documents.Run]::new(" / $(Format-WtShareSize $folder.quota)"); $limit.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Body'); $limit.FontWeight = 'Normal'; $limit.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $size.Inlines.Add($limit)
        [void]$line.Children.Add($size); [void]$use.Box.Children.Add($line)
        $meter = [Windows.Controls.ProgressBar]::new(); Set-WtStyle $meter 'Share.Meter'; $meter.Value = [Math]::Min(100, $percent); Set-WtResource $meter Foreground $level
        [Windows.Automation.AutomationProperties]::SetName($meter, "사용률 $percent%"); [void]$use.Box.Children.Add($meter)
        $foot = [Windows.Controls.DockPanel]::new()
        if ($folder.checked) { $day = New-WtText "$(Format-WtShareDay $folder.checked) 확인" 'T.CaptionMuted'; [Windows.Controls.DockPanel]::SetDock($day, 'Right'); [void]$foot.Children.Add($day) }
        [void]$foot.Children.Add((New-WtText "남은 용량 $(Format-WtShareSize ([Math]::Max(0, $folder.quota - ($folder.used ?? 0))))" 'T.CaptionMuted')); [void]$use.Box.Children.Add($foot)
    } else { $none = New-WtText '할당량을 아직 적지 않았습니다.' 'T.CaptionMuted'; $none.Margin = [Windows.Thickness]::new(0, 4, 0, 4); [void]$use.Box.Children.Add($none) }

    if ($folder.memo) { $memo = Add-WtShareSection '비고'; $text = New-WtText $folder.memo; $text.Margin = [Windows.Thickness]::new(0, 4, 0, 0); [void]$memo.Box.Children.Add($text) }

    $log = Add-WtShareSection '변경 이력'
    [void](Add-WtSectionAction $log.Head '모두 보기' { Show-WtShareLog 0 })
    try { $past = @(Get-WtShareHistory $script:data $script:id) } catch { $why = New-WtText $_.Exception.Message 'T.Error'; $why.Margin = [Windows.Thickness]::new(0, 4, 0, 0); [void]$log.Box.Children.Add($why); return }
    for ($i = 0; $i -lt [Math]::Min(3, $past.Count + 1); $i++) {
        $born = $i -eq $past.Count
        $title = $born ? '최초 생성' : [string]$past[$i].title; $day = $born ? ($folder.created ? $folder.created : '날짜 없음') : (Format-WtShareDay $past[$i].at)
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Share.Log'; $button.Tag = $i; $button.ToolTip = $title.Length -gt 22 ? $title : $null
        [Windows.Automation.AutomationProperties]::SetName($button, "$day $title")
        $line = [Windows.Controls.DockPanel]::new(); $when = New-WtText $day 'T.CaptionMuted'; $when.VerticalAlignment = 'Center'; [Windows.Documents.Typography]::SetNumeralAlignment($when, 'Tabular')
        if ($born) { [Windows.Controls.DockPanel]::SetDock($when, 'Right') } else { $when.MinWidth = 36; $when.Margin = [Windows.Thickness]::new(0, 0, 12, 0) }
        [void]$line.Children.Add($when); [void]$line.Children.Add((New-WtText $title 'Share.Line'))
        $button.Content = $line; $button.Add_Click({ param($s, $e) Show-WtShareLog ([int]$s.Tag) }); [void]$log.Box.Children.Add($button)
    }
}
function Add-WtSharePersonInfo {
    $person = Get-WtSharePerson $script:data.Users $script:member; $rights = Get-WtShareRights; $both = @($rights.Values) -join ', '
    $info = Add-WtShareSection $person.Name
    $close = New-WtButton '' -Kind Icon -ToolTip '닫기 (Esc)'; $icon = New-WtIcon 0xE711; $icon.FontSize = 12; $close.Content = $icon
    [Windows.Automation.AutomationProperties]::SetName($close, '구성원 닫기'); $close.Add_Click({ Set-WtShareMember '' -Focus }); [void](Add-WtChild $info.Head.Actions $close)
    $script:ui.CloseMember = $close
    Add-WtShareInfoRow $info.Box '계정' (New-WtShareCopyValue $person.Account)
    if (-not $person.Enabled) { Add-WtShareInfoRow $info.Box '상태' (New-WtShareTint '비활성' -Off) }
    if ($person.Dept) { Add-WtShareInfoRow $info.Box '부서' $person.Dept }
    if ($person.Mail) { Add-WtShareInfoRow $info.Box '메일' (New-WtShareCopyValue $person.Mail) }
    $folders = @(Get-WtShareUserFolders $script:data $script:member)
    $own = Add-WtShareSection '소속 공유폴더' "$($folders.Count)개"
    foreach ($folder in $folders) {
        $here = $folder.Id -ceq $script:id
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button $(if ($here) { 'Share.Own.On' } else { 'Share.Own' }); $button.Tag = $folder.Id
        $line = [Windows.Controls.DockPanel]::new(); $right = $folder.Both ? $both : $rights[$folder.Right]
        $mark = if ($folder.Both) { New-WtShareTint $right } else { New-WtText $right 'T.CaptionMuted' }
        $mark.VerticalAlignment = 'Center'; $mark.Margin = $folder.Both ? '12,0,-6,0' : '12,0,0,0'; [Windows.Controls.DockPanel]::SetDock($mark, 'Right'); [void]$line.Children.Add($mark)
        [void]$line.Children.Add((New-WtText $folder.Name 'Share.Line')); $button.Content = $line
        $button.ToolTip = ($folder.Both ? "$both 두 그룹에 모두 속함`n" : '') + ($folder.Groups -join ', ')
        [Windows.Automation.AutomationProperties]::SetName($button, "$($folder.Name) $right"); if ($here) { [Windows.Automation.AutomationProperties]::SetItemStatus($button, '보고 있음') }
        $button.Add_Click({ param($s, $e) if ($s.Tag -cne $script:id) { Open-WtShareFolder $s.Tag $script:member -Unfold; foreach ($x in $script:ui.OwnRows) { if ($x.Tag -ceq $script:id) { [void]$x.Focus() } } } })
        [void]$own.Box.Children.Add($button)
    }
    $script:ui.OwnRows = @($own.Box.Children | Where-Object { $_ -is [Windows.Controls.Button] })
    if (-not $folders.Count) { $none = New-WtText '들어 있는 공유폴더가 없습니다.' 'T.CaptionMuted'; $none.Margin = [Windows.Thickness]::new(0, 4, 0, 4); [void]$own.Box.Children.Add($none) }
}
function New-WtShareTint([string]$Text, [switch]$Off) {
    $box = [Windows.Controls.Border]::new(); Set-WtStyle $box $(if ($Off) { 'Share.Tint.Off' } else { 'Share.Tint' }); $box.Child = New-WtText $Text 'Tint.Text'
    $box
}

# ---- 용량 갱신: 스토리지 화면을 보고 숫자 둘만 고치는 일이 잦아 창을 열지 않고 그 자리에서 고친다
function Open-WtShareUsage {
    $ui = $script:ui; $folder = $script:data.FolderById[$script:id]
    if (-not $ui.UsageFly) {
        $xaml = @'
<StackPanel {NS} Margin="8">
  <StackPanel Orientation="Horizontal">
    <StackPanel Margin="0,0,8,0"><TextBlock Style="{DynamicResource Form.Label}" Text="사용량"/><TextBox x:Name="Used" Style="{DynamicResource Form.Input}" Width="96" AutomationProperties.Name="사용량"/></StackPanel>
    <StackPanel Margin="0,0,8,0"><TextBlock Style="{DynamicResource Form.Label}" Text="할당량"/><TextBox x:Name="Quota" Style="{DynamicResource Form.Input}" Width="96" AutomationProperties.Name="할당량"/></StackPanel>
    <Button x:Name="Save" Style="{DynamicResource Btn}" Content="저장" VerticalAlignment="Bottom"/>
  </StackPanel>
  <TextBlock x:Name="Why" Style="{DynamicResource T.Error}" Margin="0,4,0,0" MaxWidth="264" HorizontalAlignment="Left" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
</StackPanel>
'@
        $body = ConvertFrom-WtXaml $xaml; $ui.Usage = Get-WtNamedElements $body $xaml
        $ui.UsageFly = New-WtFly $ui.CardGrid $body; $ui.UsageFly.First = $ui.Usage.Used
        $ui.Usage.Save.Add_Click({ Save-WtShareUsage })
        foreach ($box in $ui.Usage.Used, $ui.Usage.Quota) {
            [Windows.Controls.ToolTipService]::SetIsEnabled($box, $false)   # 이유는 칸 아래에 있다
            $box.Add_TextChanged({ param($s, $e) Set-WtInputError $s ''; $script:ui.Usage.Why.Visibility = 'Collapsed' })
        }
        Register-WtFormSaveKeys $body { Save-WtShareUsage }
    }
    $ui.Usage.Used.Text = Format-WtShareSize $folder.used; $ui.Usage.Quota.Text = Format-WtShareSize $folder.quota
    [void](Open-WtFly $ui.UsageFly $ui.UsageLink -Right)
}
function Save-WtShareUsage {
    $form = $script:ui.Usage; $folder = $script:data.FolderById[$script:id]
    $used = $form.Used.Text -ceq (Format-WtShareSize $folder.used) ? $folder.used : $form.Used.Text
    $quota = $form.Quota.Text -ceq (Format-WtShareSize $folder.quota) ? $folder.quota : $form.Quota.Text
    $result = Set-WtShareUsage $script:data $script:id $used $quota
    if (-not $result.Success) {
        $box = switch ($result.Field) { 'used' { $form.Used } 'quota' { $form.Quota } }
        if ($box) { Set-WtInputError $box $result.Reason; [void](Set-WtInputFocus $box) }
        $form.Why.Text = $result.Reason; $form.Why.Visibility = 'Visible'
        return
    }
    Close-WtFly $script:ui.UsageFly
    Update-WtShareScreen
    if ($result.Changes) { Show-WtShareNotice '용량을 갱신했습니다.' $result.Undo }
    [void]$script:ui.UsageLink.Focus()
}

# ---- 고치는 창으로 가는 길. 창은 값만 모으고, 저장한 뒤 할 일은 여기서 한다
function Show-WtShareEdit([string]$Id, [string]$Field) {
    if (-not $script:data) { return }
    $domain = [string]($script:data.FolderById[$script:id].domain ? $script:data.FolderById[$script:id].domain : $script:data.Domains[0].id)
    Show-WtShareEditor (New-WtShareEditor $script:data $Id $domain $Field -OnSaved {
            param($result, $isNew)
            if ($isNew) { $script:member = ''; $script:group = ''; $script:id = $result.Value.id; [void]$script:folded.Remove((Get-WtShareBucket $result.Value)); Save-WtShareFolded; Set-WtSetting -UiState 'shares.last' $script:id -Deferred }
            Update-WtShareScreen -Reveal
            if ($isNew) { Show-WtShareNotice "$($result.Value.name) 공유폴더를 만들었습니다." $result.Undo } elseif ($result.Undo) { Show-WtShareNotice '저장했습니다.' $result.Undo }
        } -OnRemoved {
            param($result)
            $folder = $result.Value; $rows = @($script:listUi.List.Items | Where-Object { -not $_.IsHead }); $at = [array]::IndexOf(@($rows.Id), $folder.id)
            $next = $rows[$at + 1] ?? $(if ($at -gt 0) { $rows[$at - 1] })
            $script:id = [string]$next.Id; $script:member = ''; $script:group = ''
            Update-WtShareScreen -Reveal
            Show-WtShareNotice "$($folder.name) 공유폴더를 삭제했습니다." $result.Undo $folder.id
        })
}
function Show-WtShareLog([int]$Index) {
    if (-not $script:id) { return }
    Show-WtShareHistory (New-WtShareHistoryWindow $script:data $script:id $Index)
    if ($script:data.Revision -ne $script:drawn) { $script:drawn = $script:data.Revision; Update-WtShareSide }
}
function Show-WtShareFetch([string]$DomainId) {
    if (-not $script:data) { return }
    Show-WtShareSync (New-WtShareSyncWindow $script:data $DomainId $script:id -OnApplied {
            param($result)
            Update-WtShareScreen -Reveal
            $made = $result.Value.Folders; $changes = $result.Value.Changes
            $text = if ($made) { "공유폴더 ${made}개를 대장에 넣$($changes ? "고 ${changes}건을 반영했습니다." : '었습니다.')" } elseif ($changes) { "${changes}건을 대장에 반영했습니다." } else { '바뀐 것이 없습니다. 확인한 시각만 남겼습니다.' }
            Show-WtShareNotice $text $result.Undo
        })
    Update-WtShareList
    if (-not $script:id) { Show-WtShareState }
}

# ---- 알림 줄: 카드 아래에 겹쳐 10초 보인다
function Show-WtShareNotice([string]$Text, $Undo, [string]$Id) {
    $script:undo = $Undo ? @{ Undo = $Undo; Id = $(if ($Id) { $Id } else { $script:id }) } : $null
    $ui = $script:ui
    $ui.NoticeText.Text = $Text; $ui.NoticeUndo.Visibility = $Undo ? 'Visible' : 'Collapsed'; $ui.Notice.Visibility = 'Visible'
    $ui.NoticeTimer.Stop(); $ui.NoticeTimer.Start()
}
function Hide-WtShareNotice { $script:ui.NoticeTimer.Stop(); $script:undo = $null; $script:ui.Notice.Visibility = 'Collapsed' }
function Undo-WtShareNotice {
    $last = $script:undo
    if (-not $last) { return }
    Hide-WtShareNotice
    $result = Undo-WtShareChange $script:data $last.Undo
    if (-not $result.Success) { Show-WtShareNotice $result.Reason; return }
    $script:id = $last.Id
    Update-WtShareScreen -Reveal
}

# ---- 복사: 누른 자리가 2초 동안 체크로 바뀐다
function Copy-WtShareText($Button, [string]$Text) {
    Reset-WtShareCopied
    try { & $script:setClipboard $Text } catch { Show-WtShareNotice $script:busyText; return }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Button, '복사함')
    $script:ui.Copied = $Button; $script:ui.CopyTimer.Start()
}
function Reset-WtShareCopied {
    if (-not $script:ui.Copied) { return }
    $script:ui.CopyTimer.Stop(); $script:ui.Copied.ClearValue([Windows.Automation.AutomationProperties]::ItemStatusProperty); $script:ui.Copied = $null
}

# ---- 키와 끝내기
function Invoke-WtShareKey($Key, $Modifiers) {
    $mods = [string]$Modifiers
    if ($script:listUi.Fly.IsOpen -or $script:ui.UsageFly.IsOpen -or -not $script:data) { return $false }
    if ($mods -eq 'Control' -and $Key -eq 'N') { Show-WtShareEdit ''; return $true }
    if ($mods -eq 'Control' -and $Key -eq 'F') { [void](Set-WtInputFocus $script:listUi.Find); return $true }
    if ($mods -ne 'None' -or $script:ui.Page.Visibility -ne 'Visible') { return $false }
    if ($Key -eq 'E') { Show-WtShareEdit $script:id; return $true }
    if ($Key -eq 'Escape' -and $script:member) { Set-WtShareMember '' -Focus; return $true }
    $false
}
function Stop-WtShares {
    if ($script:listUi.Wait) { $script:listUi.Wait.Stop() }
    foreach ($timer in $script:ui.NoticeTimer, $script:ui.CopyTimer, $script:ui.WhoWait) { if ($timer) { $timer.Stop() } }
    Stop-WtShareDialogs
}

Register-WtPart -Parent 'workflows' -Id 'shares' -Title '공유폴더' -Icon 0xE8CE -Order 40 `
    -NewList { New-WtShareList } `
    -NewView { New-WtShareView } `
    -Refresh { Update-WtShareView } `
    -PageKey { param($Key, $Modifiers) Invoke-WtShareKey $Key $Modifiers } `
    -SavePending { $true } `
    -ConfirmExit @{ Pending = { Test-WtShareEditorDirty }; Confirm = { Close-WtShareEditor } } `
    -OnExit { Stop-WtShares } `
    -Help @('공유폴더마다 권한 그룹과 구성원, 용량, 변경 이력을 봅니다. 구성원을 누르면 그 사람이 들어 있는 공유폴더가 모두 나옵니다.',
        '구성원의 원본은 AD입니다. 도메인 이름 옆의 아이콘으로 명령어를 복사해 AD 서버에서 돌리고, 결과 파일을 불러오면 바뀌는 사람만 보고 반영합니다. 앱은 AD를 바꾸지 않습니다.',
        '구성원 표의 연회색 줄은 비활성 계정, 연노랑 줄은 읽기/쓰기와 읽기 두 그룹에 모두 속한 사람입니다.') `
    -Shortcuts @(@('Ctrl + N', '새 공유폴더'), @('Ctrl + F', '공유폴더 찾기'), @('E', '편집'), @('← / →', '목록에서 도메인 접기 / 펼치기'), @('↑ / ↓', '목록과 구성원 표에서 옮기기'), @('Esc', '구성원 닫기 / 찾는 글 지우기'), @('Ctrl + S', '편집 창에서 저장'))

Export-ModuleMember -Function @()
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\shares\Shares.psm1 끝 ----

# ---- addons\workflows\shares\SharesData.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.shares.SharesData' -ScriptBlock {
# 공유폴더 대장의 자료: 저장소, 역인덱스, 편집과 변경 이력, 다른 탭에 주는 값. 화면은 없다. 설계는 docs/plans/shares-design.md
<#
저장소 (모두 core\Storage.psm1만 거친다)
  shares/folders       items(공유폴더), groups(AD 그룹), users(사람). 사람은 계정마다 한 번, 그룹은 계정 키만, 공유폴더는 그룹 id만 가진다
  shares/lookups       도메인 @{ id; name; fqdn; run }
  shares-history/<도메인 id>  그 도메인의 변경 이력. items는 @{ id(공유폴더); entries }이고 entries는 오래된 것부터 최근 200건. 처음 바뀔 때 만든다
                       도메인이 없는 공유폴더는 shares-history/none. AD 결과로 수백 개가 한꺼번에 바뀌어도 한 번 읽고 한 번 쓴다
대장에 등록한 때는 공유폴더의 added @{ at; kind }에 둔다. 수백 개를 한꺼번에 등록해도 파일 하나만 쓰고, 200건이 넘어도 남는다.
바로 앞의 이름, 경로, 할당량은 공유폴더의 prev @{ name; path; quota }에 바뀐 것만 둔다. 다른 탭에 값을 줄 때 이력을 읽지 않는다.

자료 하나(Open-WtShareData)를 모듈이 나눠 쓴다. 다른 곳에서 파일이 바뀌면 다음에 열 때 다시 읽고 역인덱스를 다시 만든다.
안의 공유폴더, 그룹, 사람 객체는 고치지 않는다. 바꿀 때는 그 객체만 새로 만들어 끼운다. 그래서 실행 취소는 앞 객체를 들고 있으면 되고,
화면 밖에서 비교하거나 저장하는 동안 바뀌지 않는다.

바꾸는 함수는 @{ Success; Reason; Field; Value; Changes; Undo }를 돌려준다. Field는 틀린 칸의 이름, Undo는 Undo-WtShareChange에 넘길 값이다.
#>
$ErrorActionPreference = 'Stop'

$script:rights = [ordered]@{ w = '읽기/쓰기'; r = '읽기' }
$script:historyMax = 200
$script:historyPeople = 200   # 이력 한 건에 이름을 적는 구성원 수
$script:shares = $null
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:valueNames = '공유폴더', '경로', '관리자', '읽기/쓰기 그룹', '읽기 그룹', '도메인', '스토리지', '할당량', '사용량', '남은 용량', '이전 이름', '이전 경로', '이전 할당량'

# ---- 입력 읽기와 글로 바꾸기

function Get-WtShareRights { $script:rights }

function Get-WtShareRight([string]$GroupName) {
    if ($GroupName -match '_([WR])\z') { $Matches[1].ToLowerInvariant() } else { '' }
}

function ConvertFrom-WtShareSize([string]$Text) {
    if ($Text.Trim() -notmatch '\A([0-9]{1,9}(?:\.[0-9]{1,6})?)\s*(TB?|GB?)?\z') { return $null }
    $unit = [string]$Matches[2]
    $size = [double]::Parse($Matches[1], $script:inv)
    if ($unit -like 'T*') { $size *= 1024 }
    if ($size -eq [Math]::Floor($size)) { [long]$size } else { $size }
}

function Format-WtShareSize($Size) {
    if ($null -eq $Size) { return '' }
    if ($Size -ge 1024) { ([double]$Size / 1024).ToString('0.##', $script:inv) + ' TB' } else { ([double]$Size).ToString('0.#', $script:inv) + ' GB' }
}

function Format-WtShareTime([string]$Stamp) {
    $time = ConvertFrom-WtStamp $Stamp
    if (-not $time) { return $Stamp }
    $local = $time.LocalDateTime
    if ($local.Date -eq [datetime]::Today) { "오늘 $($local.ToString('HH:mm'))" } else { Format-WtDate $local -Kind table -Time }
}

function ConvertFrom-WtShareDate([string]$Text) {
    if ($Text.Trim() -notmatch '\A([0-9]{4})(?:([-./])([0-9]{1,2})(?:\2([0-9]{1,2}))?|([0-9]{2})([0-9]{2})?)?\z') { return $null }
    $parts = @($Matches[1], ($Matches[3] ?? $Matches[5]), ($Matches[4] ?? $Matches[6])) -ne $null
    $full = (@($parts | ForEach-Object { $_.PadLeft(2, '0') }) + @('01', '01'))[0..2] -join '-'
    if (-not (ConvertFrom-WtDateText $full)) { return $null }
    $full.Substring(0, 1 + 3 * $parts.Count)
}

function Split-WtSharePath([string]$Path) {
    $parts = $Path.Trim().Trim('"').TrimStart('\').TrimEnd('\').Split('\')
    @{ Storage = $parts[0]; Name = $(if ($parts.Count -gt 1) { $parts[-1] } else { '' }) }
}

function Get-WtSharePerson($Users, [string]$Key) {
    $user = $Users[$Key]
    $account = $Key -replace '\A[^/]*/'
    [pscustomobject]@{ Key = $Key; Account = $account; Name = $(if ($user.name) { $user.name } else { $account })
        Dept = [string]$user.dept; Mail = [string]$user.mail; Enabled = -not $user.off }
}

# ---- 읽기와 역인덱스

function New-WtShareData {
    @{ Store = $null; Stamp = ''; Error = ''; Revision = 0L; Items = @(); Groups = @{}; Users = @{}
        LookupStore = $null; LookupStamp = ''; LookupError = ''; Domains = @(); DomainById = @{}
        Folders = @(); FolderById = @{}; FolderByPath = @{}; GroupByName = @{}; FoldersByGroup = @{}; FoldersByUser = @{}; SearchText = @{}; Logs = @{} }
}

function Open-WtShareData([switch]$Force) {
    if (-not $script:shares) { $script:shares = New-WtShareData }
    $data = $script:shares
    Invoke-WtReadAction {
        $lookupStamp = Get-WtStoreStamp 'shares/lookups'
        $changed = $Force -or $lookupStamp -cne $data.LookupStamp
        if ($changed) { Read-WtShareLookups $data $lookupStamp }
        $stamp = Get-WtStoreStamp 'shares/folders'
        if ($Force -or $stamp -cne $data.Stamp) { Read-WtShareFolders $data $stamp; $changed = $true }
        if ($changed) { Rebuild-WtShareIndex $data }
    }
    $data
}

function Read-WtShareLookups($Data, [string]$Stamp) {
    $store = Open-WtStore 'shares/lookups'
    $Data.LookupStore = $store
    $Data.LookupStamp = $Stamp
    $Data.LookupError = [string]$store.Error
    $Data.DomainById = [hashtable]::new([StringComparer]::Ordinal)
    $Data.Domains = @(foreach ($item in $store.Items) {
            $id = Get-WtField $item 'id'
            if ($id -isnot [string] -or -not $id -or $Data.DomainById.ContainsKey($id)) { continue }
            $Data.DomainById[$id] = $item
            $item
        })
}

function Read-WtShareFolders($Data, [string]$Stamp) {
    $store = Open-WtStore 'shares/folders'
    $Data.Store = $store
    $Data.Stamp = $Stamp
    $Data.Error = [string]$store.Error
    $Data.Items = [object[]]$store.Items
    $Data.Users = ConvertTo-WtShareTable (Get-WtField $store.Doc 'users')
    $Data.Groups = ConvertTo-WtShareTable (Get-WtField $store.Doc 'groups')
    foreach ($group in $Data.Groups.Values) {
        if ($group.members -is [string[]]) { continue }
        if ($null -eq $group.members) { Set-WtField $group 'members' ([string[]]@()) } else { $group.members = [string[]]$group.members }
    }
}

function ConvertTo-WtShareTable($Raw) {
    if ($Raw -is [hashtable]) { return $Raw }
    $table = [hashtable]::new([StringComparer]::Ordinal)
    if ($Raw -is [Management.Automation.PSCustomObject]) {
        foreach ($field in $Raw.PSObject.Properties) { $value = $field.Value; if ($value -is [Management.Automation.PSCustomObject]) { $table[$field.Name] = $value } }
    }
    $table
}

<#
자료를 읽거나 바꾼 뒤 한 번 훑어 사전을 만든다. 파일에는 쓰지 않는다.
  Folders         도메인 순서, 이름 순서의 공유폴더
  FolderById      공유폴더 id → 공유폴더
  FolderByPath    경로(대소문자 구분 없음) → 공유폴더
  GroupByName     도메인 id/그룹 이름(대소문자 구분 없음) → @{ Id; Group }
  FoldersByGroup  그룹 id → 공유폴더 목록
  FoldersByUser   도메인 id/계정 → @{ Id(공유폴더); Right; Both; Groups(그룹 이름) } 목록
  SearchText      공유폴더 id → 찾기에 쓰는 글(이름, 경로, 관리자, 그룹 이름)
같은 폴더의 같은 그룹들에 든 사람은 FoldersByUser의 항목 객체 하나를 나눠 쓴다. 소속이 수만 건이어도 객체는 폴더마다 몇 개뿐이다.
#>
function Rebuild-WtShareIndex($Data) {
    $ignore = [StringComparer]::OrdinalIgnoreCase; $ordinal = [StringComparer]::Ordinal
    $byId = [hashtable]::new($ordinal); $byPath = [hashtable]::new($ignore); $byName = [hashtable]::new($ignore); $byGroup = [hashtable]::new($ordinal); $search = [hashtable]::new($ordinal)
    $groups = $Data.Groups
    foreach ($id in $groups.Keys) { $group = $groups[$id]; $byName["$($group.domain)/$($group.name)"] = [pscustomobject]@{ Id = $id; Group = $group } }
    $order = [hashtable]::new($ordinal)
    foreach ($domain in $Data.Domains) { $order[$domain.id] = $order.Count }
    $folders = @(foreach ($folder in $Data.Items) {
            $id = $folder.id
            if ($id -isnot [string] -or -not $id -or $folder.name -isnot [string] -or $null -ne $byId[$id]) { continue }
            $byId[$id] = $folder
            if ($folder.path) { $byPath[$folder.path] = $folder }
            $names = foreach ($link in $folder.groups) {
                $key = [string]$link.id
                if ($null -eq $groups[$key]) { continue }
                $groups[$key].name
                $byGroup[$key] = [object[]]@(if ($null -ne $byGroup[$key]) { $byGroup[$key] }; $folder)
            }
            $search[$id] = @($folder.name, $folder.path, $folder.owner; $names) -join "`n"
            $folder
        })
    $sortKeys = [string[]]@(foreach ($folder in $folders) { '{0:D4} {1}' -f [int]($order[[string]$folder.domain] ?? 9999), $folder.name })
    $Data.Folders = @(Select-WtShareSorted $sortKeys $folders); $Data.FolderById = $byId; $Data.FolderByPath = $byPath; $Data.GroupByName = $byName; $Data.FoldersByGroup = $byGroup; $Data.SearchText = $search
    $Data.FoldersByUser = Get-WtShareUserIndex $folders $groups
    $Data.Revision++
}

function Get-WtShareParts($Folder, [hashtable]$Groups) {
    $own = @()
    foreach ($link in $Folder.groups) {
        $group = $Groups[[string]$link.id]
        if (-not $group.members.Length) { continue }
        $right = $link.right
        $rest = [Collections.Generic.HashSet[string]]::new([string[]]$group.members, [StringComparer]::Ordinal)
        $own += @(foreach ($part in $own) {
                if (-not $rest.Overlaps($part.Users)) { continue }
                $both = [Collections.Generic.HashSet[string]]::new($part.Users, [StringComparer]::Ordinal)
                $both.IntersectWith($rest); $part.Users.ExceptWith($both); $rest.ExceptWith($both)
                $was = $part.Entry
                $differs = $was.Both -or $was.Right -cne $right
                @{ Users = $both; Entry = [pscustomobject]@{ Id = $Folder.id; Right = $(if ($differs) { 'w' } else { $right }); Both = $differs; Groups = [string[]]@($was.Groups; $group.name) } }
            })
        $own += @{ Users = $rest; Entry = [pscustomobject]@{ Id = $Folder.id; Right = $right; Both = $false; Groups = [string[]]@($group.name) } }
    }
    $own
}

function Get-WtShareUserIndex([object[]]$Folders, [hashtable]$Groups) {
    $pair = [Collections.Generic.KeyValuePair[Collections.Generic.IEnumerable[string], object]]
    $parts = @(foreach ($folder in $Folders) { foreach ($part in (Get-WtShareParts $folder $Groups)) { $pair::new($part.Users, $part.Entry) } })
    if (-not $script:userIndex) {
        $e = [Linq.Expressions.Expression]
        $row = [Collections.Generic.KeyValuePair[string, object]]
        $from = $e::Parameter($pair, 'from'); $user = $e::Parameter([string], 'user'); $line = $e::Parameter($row, 'line')
        $new = $e.GetMethod('New', [type[]]@([Reflection.ConstructorInfo], [Linq.Expressions.Expression[]])).Invoke($null, @($row.GetConstructor([type[]]@([string], [object])), [Linq.Expressions.Expression[]]@($user, $e::Property($from, 'Value'))))
        $script:userIndex = @{
            Users = $e::Lambda([Func`2].MakeGenericType($pair, [Collections.Generic.IEnumerable[string]]), $e::Property($from, 'Key'), [Linq.Expressions.ParameterExpression[]]@($from)).Compile()
            Line = $e::Lambda([Func`3].MakeGenericType($pair, [string], $row), $new, [Linq.Expressions.ParameterExpression[]]@($from, $user)).Compile()
            Key = $e::Lambda([Func`2].MakeGenericType($row, [string]), $e::Property($line, 'Key'), [Linq.Expressions.ParameterExpression[]]@($line)).Compile()
            Value = $e::Lambda([Func`2].MakeGenericType($row, [object]), $e::Property($line, 'Value'), [Linq.Expressions.ParameterExpression[]]@($line)).Compile()
        }
    }
    $make = $script:userIndex
    $lines = [Linq.Enumerable]::SelectMany(($parts -as $pair.MakeArrayType()), $make.Users, $make.Line)
    , [Linq.Enumerable]::ToLookup($lines, $make.Key, $make.Value, [StringComparer]::Ordinal)
}

function Select-WtShareSorted([string[]]$Keys, [object[]]$Rows) {
    if (-not $Rows.Length) { return }
    $order = [int[]]@(0..($Rows.Length - 1))
    [array]::Sort($Keys, $order, [StringComparer]::CurrentCultureIgnoreCase)
    $Rows[$order]
}

# ---- 보기

function Get-WtShareGroups($Data, [string]$Id) {
    foreach ($right in $script:rights.Keys) {
        foreach ($link in $Data.FolderById[$Id].groups) {
            $group = $Data.Groups[[string]$link.id]
            if ($group -and $link.right -ceq $right) { [pscustomobject]@{ Id = $link.id; Right = $right; Name = $group.name; Count = $group.members.Length; Synced = $group.synced } }
        }
    }
}

function Get-WtShareMembers($Data, [string]$Id, [string]$GroupId) {
    $folder = $Data.FolderById[$Id]; $users = $Data.Users
    $only = if ($GroupId) { , [string[]]@(foreach ($link in $folder.groups) { if ($link.id -ceq $GroupId) { $Data.Groups[$GroupId].members } }) }
    $rows = @(foreach ($part in (Get-WtShareParts $folder $Data.Groups)) {
            if ($GroupId) { $part.Users.IntersectWith($only) }
            $right = $part.Entry.Right; $both = $part.Entry.Both; $names = $part.Entry.Groups
            $keys = [string[]]@($part.Users); $accounts = @($keys -replace '\A[^/]*/'); $i = 0
            foreach ($key in $keys) {
                $user = $users[$key]; $account = $accounts[$i++]
                [pscustomobject]@{ Key = $key; Account = $account; Name = ($user.name ? $user.name : $account); Dept = [string]$user.dept; Mail = [string]$user.mail
                    Enabled = -not $user.off; Right = $right; Both = $both; Groups = $names }
            }
        })
    if ($rows.Count) { Select-WtShareSorted ([string[]]@($rows.Name)) $rows }
}

function Get-WtShareUserFolders($Data, [string]$Key) {
    $rows = foreach ($entry in $Data.FoldersByUser[$Key]) {
        [pscustomobject]@{ Id = $entry.Id; Name = $Data.FolderById[$entry.Id].name; Right = $entry.Right; Both = $entry.Both; Groups = $entry.Groups }
    }
    $rows | Sort-Object Name, Id -Culture 'ko-KR'
}

# ---- 변경 이력

function Get-WtShareLogName($Folder) { 'shares-history/' + $(if ($Folder.domain) { $Folder.domain } else { 'none' }) }

function Open-WtShareLog($Data, [string]$Name) {
    $stamp = Get-WtStoreStamp $Name
    $log = $Data.Logs[$Name]
    if ($log -and $log.Stamp -ceq $stamp) { try { Assert-WtStoreCurrent $log.Store; return $log } catch { } }   # 그사이 다른 곳에서 다시 읽었으면 새로 연다
    $store = Open-WtStore $Name -Compact
    $slots = [hashtable]::new([StringComparer]::Ordinal)
    for ($i = 0; $i -lt $store.Items.Count; $i++) {
        $item = $store.Items[$i]
        $id = if ($item -isnot [Text.Json.JsonElement]) { Get-WtField $item 'id' } else { try { $item.GetProperty('id').GetString() } catch { } }   # 깨진 줄은 건너뛴다
        if ($id) { $slots[$id] = $i }
    }
    $Data.Logs[$Name] = @{ Stamp = $stamp; Store = $store; Slots = $slots }
    $Data.Logs[$Name]
}

function Get-WtShareLogEntries($Log, [string[]]$Ids) {
    $found = [hashtable]::new([StringComparer]::Ordinal)
    $raw = @(foreach ($id in $Ids) {
            $slot = $Log.Slots[$id]
            if ($null -eq $slot) { continue }
            $item = $Log.Store.Items[$slot]
            if ($item -is [Text.Json.JsonElement]) { $item.GetRawText() } else { $found[$id] = [object[]]@($item.entries) }
        })
    if ($raw.Count) { foreach ($item in (ConvertFrom-Json -InputObject ('[' + ($raw -join ',') + ']') -Depth 20 -DateKind String)) { $found[$item.id] = [object[]]@($item.entries) } }
    $found
}

function Get-WtShareHistory($Data, [string]$Id) {
    $folder = $Data.FolderById[$Id]
    if (-not $folder) { return }
    $log = Open-WtShareLog $Data (Get-WtShareLogName $folder)
    if ($log.Store.State -eq 'error') { throw $log.Store.Error }
    $entries = (Get-WtShareLogEntries $log $Id)[$Id]
    for ($i = $entries.Count - 1; $i -ge 0; $i--) { if (Test-WtRecordObject $entries[$i]) { $entries[$i] } }
    if ($folder.added) { [pscustomobject]@{ at = $folder.added.at; kind = $folder.added.kind; title = '대장에 등록'; rows = @() } }
}

function Get-WtShareDiff($Data, $Old, $New, [hashtable]$From = @{}) {
    $rows = [Collections.Generic.List[object]]::new()
    $line = {
        param([string]$sec, [string]$label, [string]$before, [string]$after)
        if ($before -ceq $after) { return }
        $row = [ordered]@{ sec = $sec; op = $(if (-not $before) { '+' } elseif (-not $after) { '-' } else { '~' }); label = $label }
        if ($before) { $row.before = $before }
        if ($after) { $row.after = $after }
        $rows.Add([pscustomobject]$row)
    }
    $facts = {
        param($item)
        $domain = $Data.DomainById[[string]$item.domain]
        @($item.name, $item.path, $(if ($domain) { $domain.name } else { $item.domain }), $item.storage, (Format-WtShareSize $item.quota), (Format-WtShareSize $item.used),
            $item.owner, ([string]$item.memo -replace '\r?\n', ' / '))
    }
    if (-not [object]::ReferenceEquals($Old.Item, $New.Item)) {
        $before = & $facts $Old.Item; $after = & $facts $New.Item
        $labels = '이름', '공유 경로', '도메인', '스토리지', '할당량', '사용량', '관리자', '비고'
        for ($i = 0; $i -lt $labels.Count; $i++) { & $line '정보' $labels[$i] $before[$i] $after[$i] }
    }
    $kept = @{}; $added = 0; $removed = 0; $room = $script:historyPeople
    foreach ($link in $New.Item.groups) {
        $group = $New.Groups[$link.id]; $was = $null
        $id = $From[$link.id] ?? $link.id
        foreach ($other in $Old.Item.groups) { if ($other.id -ceq $id) { $was = $other; $kept[$id] = $true; break } }
        $right = $script:rights[$link.right]
        if (-not $was) { & $line '권한 그룹' $right '' $group.name; continue }
        $wasGroup = $Old.Groups[$was.id]
        if ($wasGroup.name -cne $group.name) { & $line '권한 그룹' $right $wasGroup.name $group.name }
        if ($was.right -cne $link.right) { & $line '권한 그룹' $group.name $script:rights[$was.right] $right }
        if ([object]::ReferenceEquals($wasGroup.members, $group.members)) { continue }
        $sec = "$right  $($group.name)"
        $come = [Collections.Generic.HashSet[string]]::new([string[]]$group.members, [StringComparer]::Ordinal); $come.ExceptWith([string[]]$wasGroup.members)
        $gone = [Collections.Generic.HashSet[string]]::new([string[]]$wasGroup.members, [StringComparer]::Ordinal); $gone.ExceptWith([string[]]$group.members)
        $added += $come.Count; $removed += $gone.Count
        $moves = @(
            foreach ($key in $come) { if ($room -le 0) { break }; $room--; $user = $New.Users[$key]; $account = $key -replace '\A[^/]*/'
                @{ sec = $sec; op = '+'; label = ($user.name ? $user.name : $account); after = ($user.dept ? $user.dept + " ($account)" : $account); who = $true } }
            foreach ($key in $gone) { if ($room -le 0) { break }; $room--; $user = $Old.Users[$key]; $account = $key -replace '\A[^/]*/'
                @{ sec = $sec; op = '-'; label = ($user.name ? $user.name : $account); before = ($user.dept ? $user.dept + " ($account)" : $account); who = $true } }
        )
        $rows.AddRange([object[]]$moves)
    }
    foreach ($link in $Old.Item.groups) { if (-not $kept[$link.id] -and $Old.Groups[$link.id]) { & $line '권한 그룹' $script:rights[$link.right] $Old.Groups[$link.id].name '' } }
    $rest = [Math]::Max(0, $added + $removed - $script:historyPeople); $changes = $rows.Count + $rest
    if ($rest) { $rows.Add(@{ sec = '구성원'; op = ''; label = "외 ${rest}명"; who = $true }) }
    @{ Rows = $rows.ToArray(); Changes = $changes; Added = $added; Removed = $removed }
}

function Get-WtShareHeadline($Diff) {
    $first = $null
    foreach ($row in $Diff.Rows) { if (-not $row.who) { $first = $row; break } }
    if (-not $first) { return '구성원 ' + (@(if ($Diff.Added) { "추가 $($Diff.Added)" }; if ($Diff.Removed) { "제거 $($Diff.Removed)" }) -join ', ') }
    $before = [string]$first.before -replace ' \S+@\S+\z', ''; $after = [string]$first.after -replace ' \S+@\S+\z', ''
    $text = switch ($first.op) { '~' { "$before → $after" } '+' { "$after 추가" } '-' { "$before 제거" } }
    "$($first.label) $text$(if ($Diff.Changes -gt 1) { " 외 $($Diff.Changes - 1)건" })"
}

# ---- 저장과 실행 취소

function Stop-WtShareInput([string]$Field, [string]$Message) {
    $problem = [InvalidOperationException]::new($Message)
    $problem.Data['Field'] = $Field
    throw $problem
}

function Invoke-WtShareChange([scriptblock]$Operation) {
    $result = @{ Success = $true; Reason = ''; Field = ''; Value = $null; Changes = 0; Undo = $null }
    try { $given = & $Operation; foreach ($key in $given.Keys) { $result[$key] = $given[$key] } }
    catch { $result.Success = $false; $result.Reason = $_.Exception.Message; $result.Field = [string]$_.Exception.Data['Field'] }
    $result
}

function Assert-WtShareReady($Data) {
    [void](Open-WtShareData)
    if (-not [object]::ReferenceEquals($Data, $script:shares)) { throw '공유폴더 대장을 다시 여세요.' }
    if ($Data.LookupError) { throw "도메인 목록을 읽지 못해 저장하지 않았습니다. $($Data.LookupError)" }
    if ($Data.Error) { throw "공유폴더 대장을 읽지 못해 저장하지 않았습니다. $($Data.Error)" }
}

<#
바뀐 대장을 저장한다. 이력을 쓸 수 있는지까지 먼저 확인하고, 그 뒤에 대장과 이력을 함께 저장 통로에 넣는다.
  $Next    @{ Items; Groups; Users }. 어느 공유폴더에도 없는 그룹과 어느 그룹에도 없는 사람은 여기서 뺀다
  $Changed 이력을 볼 공유폴더 id 목록. 새로 만든 것과 지운 것은 넣지 않는다
돌려주는 것: @{ Changes(바뀐 줄 수); Undo }
#>
function Save-WtShareState($Data, $Next, [string]$Kind, [string[]]$Changed, [string]$At, [hashtable]$From = @{}) {
    Assert-WtStoreCurrent $Data.Store
    $old = @{ Items = $Data.Items; Groups = $Data.Groups; Users = $Data.Users }
    Remove-WtShareLeftovers $Next
    $fresh = [hashtable]::new([StringComparer]::Ordinal)
    if ($Changed.Count) { foreach ($item in $Next.Items) { $id = $item.id; if ($id -is [string] -and $null -eq $fresh[$id]) { $fresh[$id] = $item } } }
    $count = 0; $logs = [ordered]@{}; $fields = @{ '이름' = 'name'; '공유 경로' = 'path'; '할당량' = 'quota' }
    $open = {
        param([string]$name)
        if (-not $logs.Contains($name)) {
            $log = Open-WtShareLog $Data $name
            if ($log.Store.State -eq 'error') { throw "변경 이력을 읽지 못해 저장하지 않았습니다. $($log.Store.Error)" }
            $logs[$name] = @{ Store = $log.Store; Slots = $log.Slots.Clone(); Lines = [Collections.Generic.List[object]]::new([object[]]$log.Store.Items); Entries = (Get-WtShareLogEntries $log $Changed) }
        }
        $logs[$name]
    }
    foreach ($id in $Changed) {
        $was = $Data.FolderById[$id]; $now = $fresh[$id]
        $diff = Get-WtShareDiff $Data @{ Item = $was; Groups = $old.Groups; Users = $old.Users } @{ Item = $now; Groups = $Next.Groups; Users = $Next.Users } $From
        if (-not $diff.Changes) { continue }
        $count += $diff.Changes
        $title = $Kind; $prev = [ordered]@{}
        foreach ($name in 'name', 'path', 'quota') { if ($null -ne $was.prev.$name) { $prev[$name] = $was.prev.$name } }
        foreach ($row in $diff.Rows) {
            if ($row.sec -cne '정보') { break }
            if ($title -ceq $Kind -and $row.op -ceq '~' -and $row.label -cin '이름', '공유 경로') { $title = $row.label -ceq '이름' ? '이름 변경' : '경로 변경' }
            if ($fields[$row.label] -and $row.before) { $prev[$fields[$row.label]] = $was.($fields[$row.label]); Set-WtField $now 'prev' ([pscustomobject]$prev) }
        }
        $entry = [pscustomobject][ordered]@{ at = $At; kind = $title; title = (Get-WtShareHeadline $diff); rows = $diff.Rows }
        $past = (& $open (Get-WtShareLogName $was)).Entries[$id]
        $entries = [object[]]@(if ($past) { $past }; $entry)
        if ($entries.Length -gt $script:historyMax) { $entries = $entries[(-$script:historyMax)..-1] }
        $line = @{ id = $id; entries = $entries }
        $log = & $open (Get-WtShareLogName $now); $log.Changed = $true
        $slot = $log.Slots[$id]
        if ($null -ne $slot) { $log.Lines[$slot] = $line } else { $log.Slots[$id] = $log.Lines.Count; $log.Lines.Add($line) }
    }
    Set-WtShareState $Data $Next
    $undo = $old
    $undo.Revision = $Data.Revision
    $undo.Logs = @(foreach ($name in $logs.Keys) {
            $log = $logs[$name]
            if (-not $log.Changed) { continue }
            $store = Save-WtStore $log.Store $log.Lines.ToArray() -Background
            $Data.Logs[$name] = @{ Stamp = (Get-WtStoreStamp $name); Store = $store; Slots = $log.Slots }
            @{ Name = $name; Items = $log.Store.Items; Stamp = $Data.Logs[$name].Stamp }
        })
    @{ Changes = $count; Undo = $undo }
}

function Set-WtShareState($Data, $Next) {
    $Data.Store = Save-WtStore $Data.Store $Next.Items @{ users = $Next.Users; groups = $Next.Groups } -Background
    $Data.Items = $Data.Store.Items; $Data.Groups = $Next.Groups; $Data.Users = $Next.Users
    $Data.Stamp = Get-WtStoreStamp 'shares/folders'
    Rebuild-WtShareIndex $Data
}

function Remove-WtShareLeftovers($Next) {
    $linked = [hashtable]::new([StringComparer]::Ordinal)
    foreach ($item in $Next.Items) { foreach ($link in $item.groups) { if ($link.id) { $linked[$link.id] = $true } } }
    $extra = @(foreach ($id in $Next.Groups.Keys) { if (-not $linked[$id]) { $id } })
    if ($extra.Count) { $Next.Groups = $Next.Groups.Clone(); foreach ($id in $extra) { $Next.Groups.Remove($id) } }
    $used = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($group in $Next.Groups.Values) { $used.UnionWith([string[]]$group.members) }
    $extra = [Linq.Enumerable]::ToArray([Linq.Enumerable]::Except([string[]]@($Next.Users.Keys), $used))
    if ($extra.Length) { $Next.Users = $Next.Users.Clone(); foreach ($key in $extra) { $Next.Users.Remove($key) } }
}

<#
바로 앞의 변경을 되돌린다. 등록, 구성원, 사람 정보와 이력이 함께 돌아간다. 앞 모습은 넘겨받은 Undo가 들고 있을 뿐 파일에 쓰지 않는다.
그 뒤에 대장이 바뀌었으면 나중 변경을 지우게 되므로 되돌리지 않는다.
#>
function Undo-WtShareChange($Data, $Undo) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        if (-not $Undo -or $Undo.Revision -ne $Data.Revision) { throw '그 뒤에 바뀐 것이 있어 되돌리지 않았습니다.' }
        $logs = @(foreach ($log in $Undo.Logs) {
                $now = Open-WtShareLog $Data $log.Name
                if ($now.Store.State -ne 'ok' -or $now.Stamp -cne $log.Stamp) { throw '변경 이력이 그 뒤에 바뀌어 되돌리지 않았습니다.' }
                @{ Store = $now.Store; Items = $log.Items }
            })
        Set-WtShareState $Data @{ Items = $Undo.Items; Groups = $Undo.Groups; Users = $Undo.Users }
        foreach ($log in $logs) { [void](Save-WtStore $log.Store $log.Items -Background) }
        @{}
    }
}

# ---- 도메인

function Get-WtShareDomain($Data, [string]$Fqdn) { foreach ($domain in $Data.Domains) { if ($domain.fqdn -ieq $Fqdn) { return $domain } } }

function Get-WtShareNextDomainId($Data) {
    $max = 0
    foreach ($id in @($Data.Domains.id) + @($Data.Items | ForEach-Object { Get-WtField $_ 'domain' }) + @($Data.Groups.Values | ForEach-Object domain)) {
        if ($id -cmatch '\Ad([0-9]{1,6})\z') { $max = [Math]::Max($max, [int]$Matches[1]) }
    }
    "d$($max + 1)"
}

function Add-WtShareDomain($Data, [string]$Name, [string]$Fqdn, [string]$Run = 'AD 서버') {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $Name = Read-WtShareText 'name' '도메인 이름' $Name 100
        $Fqdn = Read-WtShareText 'fqdn' '도메인 주소' $Fqdn 255
        $Run = Read-WtShareText 'run' '서버 이름' $Run 100
        if (-not $Name) { Stop-WtShareInput 'name' '도메인 이름을 입력하세요.' }
        if ($Fqdn -notmatch '\A[a-z0-9_-]+(\.[a-z0-9_-]+)*\z') { Stop-WtShareInput 'fqdn' '도메인 주소는 corp.example처럼 입력하세요.' }
        if (Get-WtShareDomain $Data $Fqdn) { Stop-WtShareInput 'fqdn' '이미 있는 도메인입니다.' }
        if ($Data.Domains | Where-Object { $_.name -ieq $Name }) { Stop-WtShareInput 'name' '같은 이름의 도메인이 있습니다.' }
        $domain = [pscustomobject][ordered]@{ id = (Get-WtShareNextDomainId $Data); name = $Name; fqdn = $Fqdn; run = $Run }
        $Data.LookupStore = Save-WtStore $Data.LookupStore @($Data.LookupStore.Items + $domain) -Background
        $Data.LookupStamp = Get-WtStoreStamp 'shares/lookups'
        $Data.Domains = @($Data.Domains + $domain)
        $Data.DomainById[$domain.id] = $domain
        @{ Value = $domain }
    }
}

# ---- 공유폴더 편집

function Read-WtShareText([string]$Field, [string]$Label, [string]$Text, [int]$Max, [switch]$Lines) {
    $Text = $Text.Trim()
    if ($Text.Length -gt $Max) { Stop-WtShareInput $Field "$Label 칸에는 ${Max}자까지 쓸 수 있습니다." }
    if ($Text -match ($Lines ? '[\x00-\x08\x0b\x0c\x0e-\x1f]' : '[\x00-\x1f]')) { Stop-WtShareInput $Field "$Label 칸에 쓸 수 없는 글자가 있습니다." }
    $Text
}

function Read-WtSharePath($Data, [string]$Path, [string]$Id, $Taken) {
    $Path = (Read-WtShareText 'path' '공유 경로' $Path 400).Trim('"').TrimEnd('\')
    if (-not $Path) { return '' }
    if ($Path -notmatch '\A\\\\[^\\/:*?"<>|]+(?:\\[^\\/:*?"<>|]+)+\z') { Stop-WtShareInput 'path' '경로는 \\NAS-01\Sales_Share처럼 입력하세요.' }
    $other = $Data.FolderByPath[$Path]
    if ($other -and $other.id -cne $Id) { Stop-WtShareInput 'path' '같은 경로의 공유폴더가 있습니다.' }
    if ($Taken -and -not $Taken.Add($Path)) { Stop-WtShareInput 'path' '같은 경로를 두 번 적었습니다.' }
    $Path
}

function Read-WtShareSize([string]$Field, $Value) {
    if ([string]::IsNullOrWhiteSpace([string]$Value)) { return $null }
    $size = ConvertFrom-WtShareSize ([Convert]::ToString($Value, $script:inv))
    if ($null -eq $size) { Stop-WtShareInput $Field '용량은 500 GB나 1.5 TB처럼 입력하세요.' }
    if ($Field -ceq 'quota' -and $size -eq 0) { return $null }
    $size
}

function Read-WtShareCreated([string]$Text, $Folder, [string]$At) {
    if (-not $Text.Trim()) { return '' }
    $day = ConvertFrom-WtShareDate $Text
    if (-not $day) { Stop-WtShareInput 'created' '날짜는 2019-03-14나 2019-03, 2019처럼 입력하세요.' }
    $first = ([string]($Folder.added.at ?? $At)).Substring(0, 10)
    if ([string]::CompareOrdinal($day, $first.Substring(0, $day.Length)) -gt 0) {
        Stop-WtShareInput 'created' "$($Folder ? '가장 오래된 변경 이력' : '오늘')($first)보다 늦을 수 없습니다."
    }
    $day
}

function New-WtShareGroup([string]$Domain, [string]$Name, [string]$Synced, [string[]]$Members) {
    [pscustomobject][ordered]@{ domain = $Domain; name = $Name; synced = $Synced; members = $Members ?? [string[]]@() }
}

function New-WtShareItem([string]$Domain, [string]$At, [string]$Kind) {
    [pscustomobject][ordered]@{ id = (New-WtId); name = ''; path = ''; domain = $Domain; storage = ''; quota = $null; used = $null; checked = ''; created = ''
        owner = ''; memo = ''; groups = @(); added = [pscustomobject][ordered]@{ at = $At; kind = $Kind } }
}

<#
편집한 그룹 줄 @{ id; name; right }을 대장의 그룹에 잇는다. $Groups(새 사전)에 바로 넣고, 이은 목록을 돌려준다.
  - 이름만 고친 그룹은 같은 그룹이다. 구성원과 이력이 이어진다
  - 다른 공유폴더도 쓰는 그룹의 이름을 여기서만 고치면, 구성원을 복사한 새 그룹으로 나눈다($From에 새 id → 앞 id)
  - 이미 대장에 있는 이름을 적으면 그 그룹에 잇는다. 그 이름의 그룹도 이번에 다른 이름으로 바뀌면 잇지 않고 둘 다 이름만 바꾼다
#>
function Join-WtShareGroups($Data, [hashtable]$Groups, [string]$Id, [string]$Domain, [object[]]$Lines, [hashtable]$From) {
    $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $byName = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($key in $Groups.Keys) { if ($Groups[$key].domain -ceq $Domain) { $byName[$Groups[$key].name] = $key } }
    $used = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $rows = @(foreach ($line in $Lines) {
            $name = Read-WtShareText 'groups' '그룹 이름' $line.name 256
            if (-not $name) { continue }
            if ($line.right -cnotin $script:rights.Keys) { Stop-WtShareInput 'groups' '권한은 읽기/쓰기나 읽기여야 합니다.' }
            if (-not $names.Add($name)) { Stop-WtShareInput 'groups' "$name 그룹을 두 번 넣었습니다." }
            $own = [string]$line.id
            if (-not $own -or -not $Groups[$own] -or $Groups[$own].domain -cne $Domain -or -not $used.Add($own)) { $own = '' }
            @{ Name = $name; Right = $line.right; Own = $own; Shared = $own -and @($Data.FoldersByGroup[$own] | Where-Object { $_.id -cne $Id }).Count }
        })
    do {
        $renamed = $false
        foreach ($row in $rows) {
            if (-not $row.Own -or $row.Shared) { continue }
            $group = $Groups[$row.Own]; $same = $byName[$row.Name]
            if ($group.name -ceq $row.Name -or ($same -and $same -cne $row.Own)) { continue }
            $copy = $group.PSObject.Copy(); $copy.name = $row.Name
            $byName.Remove($group.name); $Groups[$row.Own] = $copy; $byName[$row.Name] = $row.Own
            $renamed = $true
        }
    } while ($renamed)
    @(foreach ($row in $rows) {
            $target = $byName[$row.Name]
            if (-not $target) {
                $group = if ($row.Own) { $Groups[$row.Own] }
                $target = New-WtId
                $Groups[$target] = New-WtShareGroup $Domain $row.Name ([string]$group.synced) $group.members
                $byName[$row.Name] = $target
                if ($group) { $From[$target] = $row.Own }
            }
            [pscustomobject][ordered]@{ id = $target; right = $row.Right }
        })
}

<#
공유폴더 하나를 새로 만들거나($Id가 빈 글) 고친다. $Fields에 준 칸만 바꾼다: name, path, domain, storage, quota, used, created, owner, memo, groups(@{ id; name; right } 목록)
고치기 시작할 때의 공유폴더를 $Before로 주면, 그사이 다른 곳에서 바뀌었을 때 덮어쓰지 않고 알린다.
#>
function Save-WtShareFolder($Data, [string]$Id, [hashtable]$Fields, $Before, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = if ($Id) { $Data.FolderById[$Id] }
        if ($Id -and -not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        if ($Before -and -not [object]::ReferenceEquals($Before, $current) -and
            (ConvertTo-Json $Before -Depth 6 -Compress) -cne (ConvertTo-Json $current -Depth 6 -Compress)) { throw '다른 곳에서 같은 공유폴더를 먼저 고쳤습니다. 다시 열어 확인하세요.' }
        $today = $At.Substring(0, 10)
        $item = if ($current) { $current.PSObject.Copy() } else { New-WtShareItem '' $At '새로 만듦' }
        if (-not $current -and -not $Fields.ContainsKey('created')) { $item.created = $today }
        $limits = @{ name = @('이름', 100); storage = @('스토리지', 100); owner = @('관리자', 200) }
        foreach ($key in $Fields.Keys) {
            $value = $Fields[$key]
            switch -CaseSensitive ($key) {
                { $limits.ContainsKey($_) } { Set-WtField $item $key (Read-WtShareText $key $limits[$key][0] $value $limits[$key][1]) }
                memo { Set-WtField $item 'memo' (Read-WtShareText 'memo' '비고' $value 4000 -Lines) }
                path { Set-WtField $item 'path' (Read-WtSharePath $Data $value $Id) }
                domain { if ($value -and -not $Data.DomainById[$value]) { Stop-WtShareInput 'domain' '도메인을 찾을 수 없습니다.' }; Set-WtField $item 'domain' ([string]$value) }
                { $_ -cin 'quota', 'used' } { Set-WtField $item $key (Read-WtShareSize $key $value) }
                created { Set-WtField $item 'created' (Read-WtShareCreated $value $current $At) }
                groups { }
                default { throw "바꿀 수 없는 칸입니다: $key" }
            }
        }
        if (-not $item.name) { Stop-WtShareInput 'name' '이름을 입력하세요.' }
        if ($item.quota -ne $current.quota -or $item.used -ne $current.used) { Set-WtField $item 'checked' $today }
        $next = @{ Items = $Data.Items; Groups = $Data.Groups; Users = $Data.Users }
        $from = @{}
        if ($Fields.ContainsKey('groups') -or $item.domain -cne [string]$current.domain) {
            $lines = if ($Fields.ContainsKey('groups')) { $Fields.groups } else { foreach ($link in $current.groups) { @{ id = $link.id; name = $Data.Groups[$link.id].name; right = $link.right } } }
            $next.Groups = $Data.Groups.Clone()
            Set-WtField $item 'groups' @(Join-WtShareGroups $Data $next.Groups $Id $item.domain $lines $from)
        }
        if ($current -and (ConvertTo-Json $item -Depth 6 -Compress) -ceq (ConvertTo-Json $current -Depth 6 -Compress) -and
            -not @($item.groups | Where-Object { -not [object]::ReferenceEquals($next.Groups[$_.id], $Data.Groups[$_.id]) }).Count) { return @{ Value = $current } }
        if ($current) {
            $next.Items = [object[]]$Data.Items.Clone()
            $next.Items[[array]::IndexOf($Data.Items, $current)] = $item
        } else { $next.Items = [object[]]@($Data.Items + $item) }
        $saved = Save-WtShareState $Data $next '편집' @($(if ($current) { $Id })) $At $from
        @{ Value = $item; Changes = $saved.Changes; Undo = $saved.Undo }
    }
}

function Set-WtShareUsage($Data, [string]$Id, $Used, $Quota, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = $Data.FolderById[$Id]
        if (-not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        $item = $current.PSObject.Copy()
        Set-WtField $item 'used' (Read-WtShareSize 'used' $Used); Set-WtField $item 'quota' (Read-WtShareSize 'quota' $Quota); Set-WtField $item 'checked' $At.Substring(0, 10)
        $items = [object[]]$Data.Items.Clone(); $items[[array]::IndexOf($Data.Items, $current)] = $item
        $saved = Save-WtShareState $Data @{ Items = $items; Groups = $Data.Groups; Users = $Data.Users } '용량 갱신' $Id $At
        @{ Value = $item; Changes = $saved.Changes; Undo = $saved.Undo }
    }
}

function Set-WtShareCreated($Data, [string]$Id, [string]$Text, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = $Data.FolderById[$Id]
        if (-not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        $item = $current.PSObject.Copy()
        Set-WtField $item 'created' (Read-WtShareCreated $Text $current $At)
        $items = [object[]]$Data.Items.Clone(); $items[[array]::IndexOf($Data.Items, $current)] = $item
        [void](Save-WtShareState $Data @{ Items = $items; Groups = $Data.Groups; Users = $Data.Users } '' @() $At)
        @{ Value = $item }
    }
}

function Remove-WtShareFolder($Data, [string]$Id, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = $Data.FolderById[$Id]
        if (-not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        $items = [object[]]@(foreach ($item in $Data.Items) { if (-not [object]::ReferenceEquals($item, $current)) { , $item } })
        $saved = Save-WtShareState $Data @{ Items = $items; Groups = $Data.Groups; Users = $Data.Users } '' @() $At
        @{ Value = $current; Undo = $saved.Undo }
    }
}

# ---- 다른 탭에 주는 값. 읽기만 한다

function Find-WtShare([string]$Text) {
    $data = Open-WtShareData
    $words = $Text.Split([char[]]" `t", [StringSplitOptions]::RemoveEmptyEntries)
    foreach ($folder in $data.Folders) {
        $hit = $true
        foreach ($word in $words) { if (-not $data.SearchText[$folder.id].Contains($word, [StringComparison]::OrdinalIgnoreCase)) { $hit = $false; break } }
        if ($hit) { @{ Key = $folder.id; Title = $folder.name; Sub = $folder.path; Group = [string]$data.DomainById[[string]$folder.domain].name } }
    }
}

function Get-WtShareValues([string]$Key) {
    $data = Open-WtShareData
    $folder = $data.FolderById[$Key]
    if (-not $folder) { return $null }
    $groups = @(Get-WtShareGroups $data $Key)
    $only = { param($right) $own = @($groups | Where-Object Right -CEQ $right); if ($own.Count -eq 1) { $own[0].Name } else { '' } }
    $free = if ($null -ne $folder.quota -and $null -ne $folder.used) { [Math]::Max(0, $folder.quota - $folder.used) }
    $texts = @($folder.name, $folder.path, $folder.owner, (& $only 'w'), (& $only 'r'), $data.DomainById[[string]$folder.domain].name, $folder.storage,
        (Format-WtShareSize $folder.quota), (Format-WtShareSize $folder.used), (Format-WtShareSize $free), $folder.prev.name, $folder.prev.path, (Format-WtShareSize $folder.prev.quota))
    $values = @{}
    for ($i = 0; $i -lt $texts.Count; $i++) { $values[$script:valueNames[$i]] = [string]$texts[$i] }
    $values
}

Register-WtValueSource -Parent 'workflows' -Id 'shares' -Name '공유폴더 대장' -Item '공유폴더' -Names $script:valueNames `
    -Find { param($Text) Find-WtShare $Text } -Values { param($Key) Get-WtShareValues $Key }

Export-ModuleMember -Function Get-WtShareRights, Get-WtShareRight, ConvertFrom-WtShareSize, Format-WtShareSize, Format-WtShareTime, ConvertFrom-WtShareDate, Split-WtSharePath, Get-WtSharePerson,
    Open-WtShareData, Rebuild-WtShareIndex, Get-WtShareGroups, Get-WtShareMembers, Get-WtShareUserFolders, Get-WtShareHistory,
    Invoke-WtShareChange, Assert-WtShareReady, Stop-WtShareInput, Save-WtShareState, Undo-WtShareChange, Get-WtShareDomain, Get-WtShareNextDomainId, Add-WtShareDomain,
    Read-WtSharePath, New-WtShareGroup, New-WtShareItem, Save-WtShareFolder, Set-WtShareUsage, Set-WtShareCreated, Remove-WtShareFolder, Find-WtShare, Get-WtShareValues
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\shares\SharesData.psm1 끝 ----

# ---- addons\workflows\shares\SharesDialog.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.shares.SharesDialog' -ScriptBlock {
# 공유폴더 모듈의 창 셋: 편집(새로 만들기와 같은 창), 변경 이력, AD에서 가져오기. 설계는 docs/plans/shares-design.md
# 창은 값만 모으고 자료 함수를 부른다. 저장하거나 반영한 뒤 화면에서 할 일(OnSaved, OnRemoved, OnApplied)은 부른 화면이 정한다.
# 만드는 함수(New-)와 띄우는 함수(Show-)를 나눴다. 검사는 만들기만 하고 내용을 숨김 호스트에 붙여 본다.

$ErrorActionPreference = 'Stop'

$script:editor = $null    # 떠 있는 편집 창
$script:history = $null   # 떠 있는 변경 이력 창
$script:sync = $null      # 떠 있는 가져오기 창
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다
$script:busyText = '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'

# ---- 창 틀: 공통 대화상자(New-WtModal)의 가운데를 늘고 줄게 바꾼다. 화면이 낮으면 가운데(Middle)만 줄어든다
function New-WtShareModal([string]$Title, [double]$Width) {
    $d = New-WtModal $Title
    $d.Window.Width = $Width; $d.Window.MaxHeight = [Math]::Max(480, [Windows.SystemParameters]::WorkArea.Height - 48)
    $bar = $d.Buttons.Parent; $d.Window.Content.Children.Clear()
    $grid = [Windows.Controls.Grid]::new(); $grid.Margin = [Windows.Thickness]::new(24)
    foreach ($height in 'Auto', '*', 'Auto') { $row = [Windows.Controls.RowDefinition]::new(); $row.Height = $height; $grid.RowDefinitions.Add($row) }
    $d.Top = [Windows.Controls.DockPanel]::new(); $d.Heading.TextWrapping = 'NoWrap'; $d.Heading.Margin = [Windows.Thickness]::new(0); [void]$d.Top.Children.Add($d.Heading)
    $d.Sub = [Windows.Controls.TextBlock]::new(); Set-WtStyle $d.Sub 'Share.Line'; $d.Sub.Margin = [Windows.Thickness]::new(12, 2, 0, 0); [void]$d.Top.Children.Add($d.Sub)
    $d.Middle = [Windows.Controls.Grid]::new(); $bar.Margin = [Windows.Thickness]::new(0, 24, 0, 0)
    [Windows.Controls.Grid]::SetRow($d.Middle, 1); [Windows.Controls.Grid]::SetRow($bar, 2)
    foreach ($part in $d.Top, $d.Middle, $bar) { [void]$grid.Children.Add($part) }
    $d.Window.Content = $grid
    $d
}
function Copy-WtShareDialogText($Button, [string]$Text) {
    try { & $script:setClipboard $Text } catch { return $script:busyText }
    if (-not $script:copyTimer) { $script:copyTimer = New-WtPollTimer { Reset-WtShareDialogCopied }; $script:copyTimer.Interval = [TimeSpan]::FromSeconds(2) }
    Reset-WtShareDialogCopied
    $script:copied = @{ Button = $Button; Text = $(if ($Button.Content -ceq $Text) { $null } else { $Button.Content }) }
    if ($script:copied.Text) { $Button.MinWidth = $Button.ActualWidth; $Button.Content = '복사함' }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Button, '복사함'); $script:copyTimer.Start()
    ''
}
function Reset-WtShareDialogCopied {
    if (-not $script:copied) { return }
    $script:copyTimer.Stop(); $button = $script:copied.Button
    if ($script:copied.Text) { $button.Content = $script:copied.Text; $button.ClearValue([Windows.FrameworkElement]::MinWidthProperty) }
    $button.ClearValue([Windows.Automation.AutomationProperties]::ItemStatusProperty); $script:copied = $null
}

# ---- 편집. 공유폴더는 id로 알아보므로 이름, 경로, 그룹 이름을 바꿔도 이력과 최초 생성일이 이어진다
<#
$Id가 비면 새로 만들기. $Field는 처음 커서를 둘 칸(path, groups). 결과: @{ Window; Fields(칸 이름 → 칸); Groups(그룹 줄); Save; Cancel; Remove; ErrorText; … }
고친 채 닫으면 저장할지 묻는다. 저장할 때는 글을 고친 칸만 넘긴다(보이는 용량은 반올림한 것일 수 있다)
#>
function New-WtShareEditor($Data, [string]$Id, [string]$DomainId, [string]$Field, [scriptblock]$OnSaved, [scriptblock]$OnRemoved) {
    $folder = if ($Id) { $Data.FolderById[$Id] }
    $ed = New-WtShareModal ($folder ? '공유폴더 편집' : '새 공유폴더') 720
    $ed.Sub.Visibility = 'Collapsed'
    $ed.Data = $Data; $ed.Folder = $folder; $ed.OnSaved = $OnSaved; $ed.OnRemoved = $OnRemoved; $ed.Done = $false; $ed.After = $null; $ed.Filling = $true
    $ed.Fields = [ordered]@{}; $ed.Cells = @{}; $ed.Groups = [Collections.Generic.List[object]]::new()
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.Focusable = $false; $scroll.Margin = [Windows.Thickness]::new(-8, 16, -12, 0)
    $body = New-WtStack; $body.Margin = [Windows.Thickness]::new(8, 0, 12, 2); $scroll.Content = $body; [void]$ed.Middle.Children.Add($scroll)
    $grid = [Windows.Controls.Grid]::new(); [void]$body.Children.Add($grid)
    foreach ($i in 0..6) { $c = [Windows.Controls.ColumnDefinition]::new(); if ($i % 2) { $c.Width = 16 }; $grid.ColumnDefinitions.Add($c) }
    foreach ($i in 0..2) { $r = [Windows.Controls.RowDefinition]::new(); $r.Height = 'Auto'; $grid.RowDefinitions.Add($r) }
    $ed.ErrorText = New-WtText '' 'T.Error'; $ed.ErrorText.Margin = [Windows.Thickness]::new(0, 4, 0, 0); $ed.ErrorText.Visibility = 'Collapsed'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ed.ErrorText, 'Assertive')

    $today = [datetime]::Today.ToString('yyyy-MM-dd')
    $value = $folder ? $folder : @{ domain = $DomainId; created = $today }
    foreach ($spec in @('path', '공유 경로', 0, 0, 2, '예: \\NAS-01\Sales_Share', 400), @('name', '이름 (필수)', 0, 2, 2, '', 100), @('owner', '관리자', 1, 0, 2, '예: 홍길동 gdhong@corp.example', 200), @('domain', '도메인', 1, 2, 1),
        @('storage', '스토리지', 1, 3, 1, '', 100), @('used', '사용량', 2, 0, 1, '예: 412 GB', 20), @('quota', '할당량', 2, 1, 1, '예: 500 GB', 20), @('created', '최초 생성일', 2, 2, 1, '예: 2019-03-14', 10)) {
        $key = $spec[0]
        if ($key -ceq 'domain') { $control = $box = New-WtShareDomainBox $Data ([string]$value.domain) }
        else {
            $text = if ($key -cin 'used', 'quota') { Format-WtShareSize $value.$key } else { [string]$value.$key }
            $control, $box = New-WtShareTextBox $spec[1] $text $spec[5] $spec[6]
        }
        Add-WtShareField $ed $grid $key $spec[1] $control $box $spec[2] $spec[3] $spec[4]
    }
    $ed.Fields.created.ToolTip = '날짜를 모르면 2019나 2019-03처럼 적어도 됩니다.'

    $head = New-WtSectionHead '권한 그룹'; $head.Root.Margin = [Windows.Thickness]::new(0, 16, 0, 0); [void]$body.Children.Add($head.Root)
    $ed.AddGroup = Add-WtSectionAction $head '그룹 추가' { param($x) Add-WtShareGroupRow $x @{ right = 'r'; name = '' } -Focus; Update-WtShareGroupRows $x } $ed
    $ed.GroupBox = New-WtStack; $ed.GroupBox.Margin = [Windows.Thickness]::new(0, 4, 0, 0); [void]$body.Children.Add($ed.GroupBox)
    $ed.NoGroup = New-WtText '연결된 그룹이 없습니다.' 'T.CaptionMuted'; $ed.NoGroup.Margin = [Windows.Thickness]::new(0, 4, 0, 4); [void]$body.Children.Add($ed.NoGroup)
    $ed.GroupHome = New-WtStack; [void]$body.Children.Add($ed.GroupHome); $ed.Cells.groups = $ed.GroupHome
    if ($folder) { foreach ($right in (Get-WtShareRights).Keys) { foreach ($link in $folder.groups) { if ($link.right -ceq $right) { Add-WtShareGroupRow $ed @{ id = $link.id; right = $link.right; name = [string]$Data.Groups[[string]$link.id].name } } } } }
    else { foreach ($right in 'w', 'r') { Add-WtShareGroupRow $ed @{ right = $right; name = '' } } }
    Update-WtShareGroupRows $ed

    $head = New-WtSectionHead '비고'; $head.Root.Margin = [Windows.Thickness]::new(0, 16, 0, 0); [void]$body.Children.Add($head.Root)
    $memo = [Windows.Controls.TextBox]::new(); Set-WtStyle $memo 'Form.Note'; $memo.MinHeight = 76; $memo.MaxLength = 4000; $memo.Text = [string]$value.memo; $memo.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    [Windows.Automation.AutomationProperties]::SetName($memo, '비고')
    $hold = New-WtStack; [void]$hold.Children.Add($memo); [void]$body.Children.Add($hold); $ed.Fields.memo = $memo; $ed.Cells.memo = $hold

    $parts = Split-WtSharePath ([string]$value.path)
    $ed.Own = @{ name = $ed.Fields.name.Text -cne $parts.Name; storage = $ed.Fields.storage.Text -cne $parts.Storage }
    $ed.Fields.path.Tag = $ed.Fields.name.Tag = $ed.Fields.storage.Tag = $ed
    $ed.Fields.path.Add_TextChanged({ param($s, $e)
            $x = $s.Tag; $parts = Split-WtSharePath $s.Text
            $x.Filling = $true
            try { foreach ($key in 'Name', 'Storage') { if (-not $x.Own[$key]) { $x.Fields[$key].Text = $parts[$key] } } } finally { $x.Filling = $false }
        })
    $ed.Fields.name.Add_TextChanged({ param($s, $e) if (-not $s.Tag.Filling) { $s.Tag.Own.name = $true } })
    $ed.Fields.storage.Add_TextChanged({ param($s, $e) if (-not $s.Tag.Filling) { $s.Tag.Own.storage = $true } })
    $body.Tag = $ed
    $body.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) if ($s.Tag.ErrorText.Text) { Show-WtShareEditorError $s.Tag '' } })
    foreach ($box in $ed.Fields.Values) { if ($box -is [Windows.Controls.TextBox] -and $box -ne $ed.Fields.created) { [Windows.Controls.ToolTipService]::SetIsEnabled($box, $false) } }

    if ($folder) {
        $ed.Remove = New-WtButton '공유폴더 삭제' Danger; $ed.Remove.Margin = [Windows.Thickness]::new(-13, 0, 0, 0); $ed.Remove.Tag = $ed
        $ed.Remove.Add_Click({ param($s, $e) Remove-WtShareEditorFolder $s.Tag }); [void](Add-WtChild $ed.LeftButtons $ed.Remove)
    }
    $ed.Save = New-WtButton '저장' Primary; $ed.Cancel = New-WtButton '취소'; $ed.Save.IsDefault = $ed.Cancel.IsCancel = $true; $ed.Save.Tag = $ed.Window.Tag = $ed
    $ed.Save.Add_Click({ param($s, $e) [void](Save-WtShareEditor $s.Tag) })
    [void](Add-WtChild $ed.Buttons $ed.Save); [void](Add-WtChild $ed.Buttons $ed.Cancel)
    $ed.Window.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'S' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled = $true; [void](Save-WtShareEditor $s.Tag) } })
    $ed.Window.Add_Closing({ param($s, $e)
            $x = $s.Tag
            if ($x.Done -or -not (Test-WtShareEditorChanged $x)) { return }
            switch (Read-WtSaveChoice '') {
                'save' { $e.Cancel = $true; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal, [Action[object]]{ param($editor) [void](Save-WtShareEditor $editor) }, $x) }
                'discard' { $x.Done = $true }
                default { $e.Cancel = $true }
            }
        })
    $ed.First = if ($Field -ceq 'groups') { if (-not $ed.Groups.Count) { Add-WtShareGroupRow $ed @{ right = 'w'; name = '' }; Update-WtShareGroupRows $ed }; $ed.Groups[0].Box } else { $ed.Fields.path }
    $ed.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.First.Focus() })
    $ed.Filling = $false
    $ed.Start = Get-WtShareEditorValues $ed
    $ed
}
function New-WtShareTextBox([string]$Name, [string]$Text, [string]$Hint, [int]$Max) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Form.Input'; $box.MaxLength = $Max; $box.Text = $Text
    [Windows.Automation.AutomationProperties]::SetName($box, $Name)
    if (-not $Hint) { return $box, $box }
    $slot = [Windows.Controls.Grid]::new(); [void]$slot.Children.Add($box)
    $note = New-WtText $Hint 'Input.Hint'; $note.TextWrapping = 'NoWrap'; $note.TextTrimming = 'CharacterEllipsis'; $note.Visibility = $Text ? 'Collapsed' : 'Visible'; [void]$slot.Children.Add($note)
    $box.Add_TextChanged({ param($s, $e) $s.Parent.Children[1].Visibility = $s.Text ? 'Collapsed' : 'Visible' })
    $slot, $box
}
function New-WtShareDomainBox($Data, [string]$Value) {
    $box = [Windows.Controls.ComboBox]::new(); Set-WtStyle $box 'Combo'; $box.SelectedValuePath = 'Tag'
    [Windows.Automation.AutomationProperties]::SetName($box, '도메인')
    $choices = @(if (-not $Data.DomainById.ContainsKey($Value)) { @{ id = ''; name = '없음' } }; $Data.Domains)
    foreach ($choice in $choices) { $item = [Windows.Controls.ComboBoxItem]::new(); $item.Content = $choice.name; $item.Tag = [string]$choice.id; [void]$box.Items.Add($item) }
    $box.SelectedValue = $Value
    if ($box.SelectedIndex -lt 0) { $box.SelectedIndex = 0 }
    $box
}
function Add-WtShareField($Editor, $Grid, [string]$Key, [string]$Label, $Control, $Box, [int]$Row, [int]$Column, [int]$Span) {
    $cell = New-WtStack; if ($Row) { $cell.Margin = [Windows.Thickness]::new(0, 16, 0, 0) }
    [void]$cell.Children.Add((New-WtText $Label 'Form.Label')); [void]$cell.Children.Add($Control)
    [Windows.Controls.Grid]::SetRow($cell, $Row); [Windows.Controls.Grid]::SetColumn($cell, $Column * 2); [Windows.Controls.Grid]::SetColumnSpan($cell, $Span * 2 - 1)
    [void]$Grid.Children.Add($cell)
    $Editor.Fields[$Key] = $Box; $Editor.Cells[$Key] = $cell
}
function Add-WtShareGroupRow($Editor, $Group, [switch]$Focus) {
    $rights = Get-WtShareRights
    $line = [Windows.Controls.Grid]::new(); foreach ($width in 156, 16, 0, 16, 28) { $c = [Windows.Controls.ColumnDefinition]::new(); if ($width) { $c.Width = $width }; $line.ColumnDefinitions.Add($c) }
    $combo = [Windows.Controls.ComboBox]::new(); Set-WtStyle $combo 'Combo'; $combo.SelectedValuePath = 'Tag'; [Windows.Automation.AutomationProperties]::SetName($combo, '권한')
    foreach ($key in $rights.Keys) { $item = [Windows.Controls.ComboBoxItem]::new(); $item.Content = $rights[$key]; $item.Tag = $key; [void]$combo.Items.Add($item) }
    $combo.SelectedValue = $Group.right
    $slot, $box = New-WtShareTextBox 'AD 그룹 이름' ([string]$Group.name) ($Group.right -ceq 'w' ? '예: SG_Sales_W' : '예: SG_Sales_R') 256
    $drop = New-WtButton '' -Kind Icon -ToolTip '그룹 빼기'; $icon = New-WtIcon 0xE711; $icon.FontSize = 10; $drop.Content = $icon; $drop.VerticalAlignment = 'Center'
    [Windows.Automation.AutomationProperties]::SetName($drop, '그룹 빼기')
    $row = @{ Id = [string]$Group.id; Root = $line; Right = $combo; Box = $box; Drop = $drop; Hint = $slot.Children[1]; Editor = $Editor }
    $combo.Tag = $box.Tag = $drop.Tag = $row
    $box.Add_TextChanged({ param($s, $e) $right = Get-WtShareRight $s.Text.Trim(); if ($right) { $s.Tag.Right.SelectedValue = $right } })
    $combo.Add_SelectionChanged({ param($s, $e) $s.Tag.Hint.Text = $s.SelectedValue -ceq 'w' ? '예: SG_Sales_W' : '예: SG_Sales_R'; Show-WtShareEditorError $s.Tag.Editor '' })
    $drop.Add_Click({ param($s, $e) $x = $s.Tag.Editor; [void]$x.Groups.Remove($s.Tag); Show-WtShareEditorError $x ''; Update-WtShareGroupRows $x; [void]$x.AddGroup.Focus() })
    $at = 0; foreach ($part in $combo, $slot, $drop) { [Windows.Controls.Grid]::SetColumn($part, $at); $at += 2; [void]$line.Children.Add($part) }
    $Editor.Groups.Add($row)
    if ($Focus) { [void]$Editor.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action[object]]{ param($x) $x.BringIntoView(); [void]$x.Focus() }, $box) }
}
function Update-WtShareGroupRows($Editor) {
    $Editor.GroupBox.Children.Clear()
    foreach ($row in $Editor.Groups) { $row.Root.Margin = [Windows.Thickness]::new(0, $(if ($Editor.GroupBox.Children.Count) { 8 } else { 0 }), 0, 0); [void]$Editor.GroupBox.Children.Add($row.Root) }
    $Editor.NoGroup.Visibility = $Editor.Groups.Count ? 'Collapsed' : 'Visible'
}
function Get-WtShareEditorValues($Editor) {
    $values = [ordered]@{}
    foreach ($key in $Editor.Fields.Keys) { $box = $Editor.Fields[$key]; $values[$key] = if ($box -is [Windows.Controls.ComboBox]) { [string]$box.SelectedValue } else { $box.Text.Trim() } }
    $values.groups = @(foreach ($row in $Editor.Groups) { if ($row.Box.Text.Trim()) { "$($row.Id)`t$($row.Right.SelectedValue)`t$($row.Box.Text.Trim())" } }) -join "`n"
    $values
}
function Test-WtShareEditorChanged($Editor) { $now = Get-WtShareEditorValues $Editor; foreach ($key in $now.Keys) { if ($now[$key] -cne $Editor.Start[$key]) { return $true } }; $false }
function Show-WtShareEditorError($Editor, [string]$Reason, [string]$Field) {
    foreach ($box in $Editor.Fields.Values) { Set-WtInputError $box '' }
    foreach ($row in $Editor.Groups) { Set-WtInputError $row.Box '' }
    $Editor.ErrorText.Text = $Reason; $Editor.ErrorText.Visibility = $Reason ? 'Visible' : 'Collapsed'
    if (-not $Reason) { return }
    $cell = $Editor.Cells[$Field] ?? $Editor.GroupHome
    if ($Editor.ErrorText.Parent) { $Editor.ErrorText.Parent.Children.Remove($Editor.ErrorText) }
    [void]$cell.Children.Add($Editor.ErrorText)
    $box = $Editor.Fields[$Field]
    if ($Field -ceq 'groups') { foreach ($row in $Editor.Groups) { $name = $row.Box.Text.Trim(); if ($name -and $Reason.StartsWith("$name ")) { $box = $row.Box } } }   # 두 번 넣은 그룹이면 뒤의 것
    if ($box) { Set-WtInputError $box $Reason; [void](Set-WtInputFocus $box) }
    $Editor.ErrorText.BringIntoView()
}
function Save-WtShareEditor($Editor) {
    $now = Get-WtShareEditorValues $Editor; $fields = @{}; $isNew = -not $Editor.Folder
    foreach ($key in $now.Keys) { if ($isNew -or $now[$key] -cne $Editor.Start[$key]) { $fields[$key] = $now[$key] } }
    if ($fields.ContainsKey('groups')) { $fields.groups = @(foreach ($row in $Editor.Groups) { @{ id = $row.Id; right = [string]$row.Right.SelectedValue; name = $row.Box.Text.Trim() } }) }
    if ($fields.Count) {
        $result = Save-WtShareFolder $Editor.Data ([string]$Editor.Folder.id) $fields $Editor.Folder
        if (-not $result.Success) { Show-WtShareEditorError $Editor $result.Reason $result.Field; return $false }
    } else { $result = @{ Value = $Editor.Folder; Undo = $null } }
    Complete-WtShareEditor $Editor { & $Editor.OnSaved $result $isNew }.GetNewClosure()
    $true
}
function Remove-WtShareEditorFolder($Editor) {
    $result = Remove-WtShareFolder $Editor.Data $Editor.Folder.id
    if (-not $result.Success) { Show-WtShareEditorError $Editor $result.Reason; return }
    Complete-WtShareEditor $Editor { & $Editor.OnRemoved $result }.GetNewClosure()
}
function Complete-WtShareEditor($Editor, [scriptblock]$After) {
    $Editor.Done = $true
    if ($Editor.Window.IsVisible) { $Editor.After = $After; $Editor.Window.Close() } else { & $After }
}
function Show-WtShareEditor($Editor) {
    $script:editor = $Editor
    try { Show-WtModal $Editor.Window } finally { $script:editor = $null }
    if ($Editor.After) { & $Editor.After }
}
function Test-WtShareEditorDirty { [bool]($script:editor -and -not $script:editor.Done -and (Test-WtShareEditorChanged $script:editor)) }
function Close-WtShareEditor {
    $ed = $script:editor
    if (-not $ed) { return $true }
    if (Test-WtShareEditorChanged $ed) {
        switch (Read-WtSaveChoice '공유폴더 편집 창에 저장하지 않은 내용이 있습니다.') { 'save' { return (Save-WtShareEditor $ed) } 'discard' { } default { return $false } }
    }
    $ed.Done = $true
    if ($ed.Window.IsVisible) { $ed.Window.Close() }
    $true
}

# ---- 변경 이력: 왼쪽에서 고르고 오른쪽에서 바뀐 것을 본다. 보기만 하는 기록이라 복원은 없다. 맨 아래는 늘 최초 생성이고 그 날짜만 고친다
function New-WtShareHistoryWindow($Data, [string]$Id, [int]$Index) {
    $h = New-WtShareModal '변경 이력' 800
    $h.Data = $Data; $h.Id = $Id; $h.Sub.Text = $Data.FolderById[$Id].name; Set-WtStyle $h.Sub 'Sync.Sub'; $h.Sub.Margin = [Windows.Thickness]::new(8, 4, 0, 0)
    $xaml = @'
<Border {NS} Style="{DynamicResource Diff.Frame}" Margin="0,12,0,0">
  <DockPanel>
    <Border DockPanel.Dock="Left" Style="{DynamicResource Diff.Left}"><ListBox x:Name="List" Style="{DynamicResource Diff.Log}" AutomationProperties.Name="변경 이력"/></Border>
    <Grid>
      <ItemsControl x:Name="Rows" Style="{DynamicResource Diff.List}"/>
      <TextBlock x:Name="Empty" Style="{DynamicResource T.CaptionMuted}" Margin="20,16" Visibility="Collapsed"/>
      <StackPanel x:Name="BornPane" Margin="20,8,16,12" Visibility="Collapsed">
        <Border Height="{DynamicResource F.Height.Control}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1"><TextBlock Style="{DynamicResource T.Strong}" Text="최초 생성일" VerticalAlignment="Center"/></Border>
        <StackPanel Orientation="Horizontal" Margin="0,12,0,0"><Grid Width="160"><TextBox x:Name="Born" Style="{DynamicResource Form.Input}" MaxLength="10" AutomationProperties.Name="최초 생성일" ToolTipService.IsEnabled="False"/><TextBlock x:Name="Hint" Style="{DynamicResource Input.Hint}" Text="예: 2019-03-14"/></Grid>
          <Button x:Name="BornSave" Style="{DynamicResource Btn}" Content="저장" Margin="8,0,0,0"/></StackPanel>
        <TextBlock x:Name="BornBad" Style="{DynamicResource T.Error}" Margin="0,4,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
        <TextBlock Style="{DynamicResource T.CaptionMuted}" Margin="0,8,0,0" Text="날짜를 모르면 2019나 2019-03처럼 적어도 됩니다."/>
      </StackPanel>
    </Grid>
  </DockPanel>
</Border>
'@
    $frame = ConvertFrom-WtXaml $xaml; $parts = Get-WtNamedElements $frame $xaml; foreach ($key in $parts.Keys) { $h[$key] = $parts[$key] }
    $strut = [Windows.Controls.Border]::new(); $strut.Height = 412; $strut.Visibility = 'Hidden'
    $h.Frame = $frame; [void]$h.Middle.Children.Add($strut); [void]$h.Middle.Children.Add($frame)
    $h.List.Tag = $h.Born.Tag = $h.BornSave.Tag = $h.Window.Tag = $h
    $h.List.Add_SelectionChanged({ param($s, $e) if ($s.SelectedItem) { Update-WtShareHistoryRows $s.Tag } })
    $h.List.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) $s.SelectedIndex = $s.Items.Count - 1; $x = $s.Tag; $x.Frame.UpdateLayout(); [void](Set-WtInputFocus $x.Born) })
    $h.Born.Add_TextChanged({ param($s, $e) $x = $s.Tag; $x.Hint.Visibility = $s.Text ? 'Collapsed' : 'Visible'; Set-WtInputError $s ''; $x.BornBad.Visibility = 'Collapsed'; $x.BornSave.Content = '저장' })
    $h.BornSave.Add_Click({ param($s, $e) Save-WtShareHistoryBorn $s.Tag })
    $h.Born.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Save-WtShareHistoryBorn $s.Tag } })
    $h.CloseButton = New-WtButton '닫기'; $h.CloseButton.IsCancel = $true; [void](Add-WtChild $h.Buttons $h.CloseButton)
    try { $h.Entries = @(Get-WtShareHistory $Data $Id); $h.Problem = '' } catch { $h.Entries = @(); $h.Problem = $_.Exception.Message }
    Update-WtShareHistoryList $h ([Math]::Min([Math]::Max(0, $Index), $h.Entries.Count))
    $h.Window.Add_ContentRendered({ param($s, $e) $x = $s.Tag; $box = $x.List.ItemContainerGenerator.ContainerFromIndex($x.List.SelectedIndex); if ($box) { [void]$box.Focus() } else { [void]$x.List.Focus() } })
    $h
}
function Update-WtShareHistoryList($Window, [int]$Index) {
    $created = [string]$Window.Data.FolderById[$Window.Id].created
    $Window.List.ItemsSource = @(
        foreach ($entry in $Window.Entries) { [pscustomobject]@{ Born = $false; Title = [string]$entry.title; Sub = "$(Format-WtShareTime $entry.at)  $($entry.kind)"; Entry = $entry } }
        [pscustomobject]@{ Born = $true; Title = '최초 생성'; Sub = $(if ($created) { $created } else { '날짜 없음' }); Entry = $null }
    )
    $Window.List.SelectedIndex = $Index
}
function Update-WtShareHistoryRows($Window) {
    $item = $Window.List.SelectedItem
    $Window.BornPane.Visibility = $item.Born ? 'Visible' : 'Collapsed'
    if ($item.Born) {
        $Window.Born.Text = [string]$Window.Data.FolderById[$Window.Id].created
        $Window.Rows.ItemsSource = $null; $Window.Empty.Text = $Window.Problem; $Window.Empty.Visibility = 'Collapsed'
        if ($Window.Problem) { $Window.BornBad.Text = $Window.Problem; $Window.BornBad.Visibility = 'Visible' }
        return
    }
    $rows = @($item.Entry.rows); $sec = $null; $list = [Collections.Generic.List[object]]::new()
    foreach ($row in $rows) {
        if ($row.sec -cne $sec) {
            $sec = $row.sec; $note = ''
            if ($row.who) { $own = @($rows | Where-Object { $_.sec -ceq $sec }); $note = @(foreach ($pair in @('추가', '+'), @('제거', '-')) { $n = @($own | Where-Object op -CEQ $pair[1]).Count; if ($n) { "$($pair[0]) $n" } }) -join ', ' }
            $list.Add([pscustomobject]@{ Head = $true; Label = $sec; Note = $note; Op = ''; Before = ''; Arrow = ''; After = '' })
        }
        $list.Add([pscustomobject]@{ Head = $false; Label = [string]$row.label; Note = ''; Op = $(if ($row.op -ceq '-') { '−' } else { [string]$row.op }); Before = [string]$row.before; Arrow = $(if ($row.before -and $row.after) { ' → ' } else { '' }); After = [string]$row.after })
    }
    $Window.Rows.ItemsSource = $list.ToArray()
    $Window.Empty.Text = '이때부터 바뀐 것을 기록합니다.'; $Window.Empty.Visibility = $list.Count ? 'Collapsed' : 'Visible'
}
function Save-WtShareHistoryBorn($Window) {
    $result = Set-WtShareCreated $Window.Data $Window.Id $Window.Born.Text
    if (-not $result.Success) {
        Set-WtInputError $Window.Born $result.Reason; $Window.BornBad.Text = $result.Reason; $Window.BornBad.Visibility = 'Visible'; [void](Set-WtInputFocus $Window.Born)
        return
    }
    Update-WtShareHistoryList $Window $Window.Entries.Count
    $Window.BornSave.Content = '저장함'
}
function Show-WtShareHistory($Window) { $script:history = $Window; try { Show-WtModal $Window.Window } finally { $script:history = $null } }

# ---- AD에서 가져오기: 도메인 하나를 통째로 읽는 명령어 → 결과 파일 → 바뀌는 것 → 반영
<#
결과: @{ Window; Command(글); File(저장되는 파일 단추); Pick; Drop; List; Sticky; Apply; Told; … }
상태는 Plan 하나다: 없으면 결과를 넣는 자리, 있으면 바뀌는 것. 읽는 중이면 Job이 있다. 읽기와 비교는 화면 밖에서 하고(Start-WtShareAdCompare), 창을 닫거나 다른 파일을 고르면 버린다
#>
function New-WtShareSyncWindow($Data, [string]$DomainId, [string]$First, [scriptblock]$OnApplied) {
    $y = New-WtShareModal 'AD에서 가져오기' 800
    $y.Data = $Data; $y.DomainId = $DomainId; $y.First = $First; $y.OnApplied = $OnApplied; $y.Plan = $null; $y.Job = $null; $y.Rows = @(); $y.After = $null
    foreach ($height in 'Auto', '*') { $row = [Windows.Controls.RowDefinition]::new(); $row.Height = $height; $y.Middle.RowDefinitions.Add($row) }
    $xaml = @'
<StackPanel {NS} Margin="0,12,0,0">
  <Grid x:Name="CommandHead"/>
  <RichTextBox x:Name="Command" Style="{DynamicResource Sync.Command}" AutomationProperties.Name="AD 서버에서 실행할 명령어"/>
  <DockPanel Margin="0,4,0,0" Height="24"><TextBlock DockPanel.Dock="Left" Style="{DynamicResource T.CaptionMuted}" Text="저장되는 파일" VerticalAlignment="Center" Margin="0,0,4,0"/><Button x:Name="File" Style="{DynamicResource Share.Copy}" ToolTip="누르면 복사합니다."/></DockPanel>
</StackPanel>
'@
    $top = ConvertFrom-WtXaml $xaml; $parts = Get-WtNamedElements $top $xaml; foreach ($key in $parts.Keys) { $y[$key] = $parts[$key] }
    $y.CommandTitle = New-WtSectionHead '' 'AD는 읽기만 하고 결과를 파일로 저장합니다.'; [void]$y.CommandHead.Children.Add($y.CommandTitle.Root)
    $y.CopyCommand = Add-WtSectionAction $y.CommandTitle '명령어 복사' { param($x) Show-WtShareSyncTold $x (Copy-WtShareDialogText $x.CopyCommand (Get-WtShareAdCommand $x.Data $x.DomainId)) } $y
    $y.File.Tag = $y; $y.File.Add_Click({ param($s, $e) Show-WtShareSyncTold $s.Tag (Copy-WtShareDialogText $s $s.Content) })
    [void]$y.Middle.Children.Add($top)

    $xaml = @'
<Grid {NS} Margin="0,12,0,0">
  <Border Height="480" Visibility="Hidden"/>
  <DockPanel x:Name="Before">
    <Grid x:Name="BeforeHead" DockPanel.Dock="Top"/>
    <Border x:Name="Drop" Style="{DynamicResource Sync.Drop}">
      <StackPanel HorizontalAlignment="Center" VerticalAlignment="Center">
        <StackPanel x:Name="PickBox"><ContentControl x:Name="PickSlot" Focusable="False" HorizontalAlignment="Center"/><TextBlock Style="{DynamicResource T.CaptionMuted}" Text="파일을 끌어다 놓아도 됩니다." HorizontalAlignment="Center" Margin="0,8,0,0"/></StackPanel>
        <TextBlock x:Name="Busy" Style="{DynamicResource T.Sub}" Text="읽는 중…" HorizontalAlignment="Center" Visibility="Collapsed" AutomationProperties.LiveSetting="Polite"/>
        <TextBlock x:Name="Bad" Style="{DynamicResource T.Error}" MaxWidth="560" TextAlignment="Center" HorizontalAlignment="Center" Margin="0,8,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
      </StackPanel>
    </Border>
  </DockPanel>
  <DockPanel x:Name="Result" Visibility="Collapsed">
    <Grid x:Name="ResultHead" DockPanel.Dock="Top"/>
    <Grid>
      <ListBox x:Name="List" Style="{DynamicResource Sync.List}" AutomationProperties.Name="바뀌는 것"/>
      <ContentControl x:Name="Sticky" Focusable="False" ContentTemplate="{DynamicResource Sync.NewHead}" Height="{DynamicResource F.Height.Control}" VerticalAlignment="Bottom" Visibility="Collapsed"/>
      <Border x:Name="Over" Style="{DynamicResource Sync.Over}"/>
    </Grid>
  </DockPanel>
</Grid>
'@
    $area = ConvertFrom-WtXaml $xaml; $parts = Get-WtNamedElements $area $xaml; foreach ($key in $parts.Keys) { $y[$key] = $parts[$key] }
    [Windows.Controls.Grid]::SetRow($area, 1); [void]$y.Middle.Children.Add($area); $y.Area = $area
    [void]$y.BeforeHead.Children.Add((New-WtSectionHead '결과 파일').Root)
    $y.Pick = New-WtButton '파일에서 불러오기' -Icon 0xE838; $y.Pick.Tag = $y; $y.Pick.Add_Click({ param($s, $e) Select-WtShareSyncFile $s.Tag }); $y.PickSlot.Content = $y.Pick
    $y.ResultTitle = New-WtSectionHead '바뀌는 것'; [void]$y.ResultHead.Children.Add($y.ResultTitle.Root)
    $y.Sums = New-WtStack Horizontal 8; $y.Sums.VerticalAlignment = 'Center'; [void]$y.ResultTitle.Title.Parent.Children.Add($y.Sums); $y.Sums.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $y.From = New-WtText '' 'Sync.Sub'; $y.From.Margin = [Windows.Thickness]::new(0, 0, 4, 0); [void](Add-WtChild $y.ResultTitle.Actions $y.From)
    $y.Again = Add-WtSectionAction $y.ResultTitle '파일에서 불러오기' { param($x) Select-WtShareSyncFile $x } $y
    $y.List.Tag = $y.Sticky.Tag = $y
    foreach ($part in $y.List, $y.Sticky) { $part.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) Invoke-WtShareSyncClick $s.Tag $e.OriginalSource }) }
    $y.List.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) Set-WtShareSyncPath $s.Tag $e.OriginalSource.DataContext $e.OriginalSource.Text })
    $y.List.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{ param($s, $e) Update-WtShareSyncSticky $s.Tag })

    $y.Told = New-WtText '' 'T.CaptionMuted'; $y.Told.VerticalAlignment = 'Center'; $y.Told.MaxWidth = 520; [Windows.Automation.AutomationProperties]::SetLiveSetting($y.Told, 'Polite'); [void](Add-WtChild $y.LeftButtons $y.Told)
    $y.Apply = New-WtButton '반영' Primary; $y.Cancel = New-WtButton '취소'; $y.Apply.IsDefault = $y.Cancel.IsCancel = $true; $y.Apply.Tag = $y.Window.Tag = $y
    $y.Apply.Add_Click({ param($s, $e) Complete-WtShareSync $s.Tag })
    [void](Add-WtChild $y.Buttons $y.Apply); [void](Add-WtChild $y.Buttons $y.Cancel)
    $w = $y.Window; $w.AllowDrop = $true
    $w.Add_PreviewDragOver({ param($s, $e) if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { $e.Effects = 'Copy'; $e.Handled = $true; Set-WtShareSyncOver $s.Tag $true } })
    $w.Add_PreviewDragLeave({ param($s, $e) Set-WtShareSyncOver $s.Tag $false })
    $w.Add_PreviewDrop({ param($s, $e) Set-WtShareSyncOver $s.Tag $false; if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { $e.Handled = $true; Read-WtShareSyncFile $s.Tag ([string]@($e.Data.GetData([Windows.DataFormats]::FileDrop))[0]) } })
    $w.Add_Closed({ param($s, $e) Stop-WtShareSyncRead $s.Tag })
    $w.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Pick.Focus() })
    Update-WtShareSyncHead $y
    Show-WtShareSyncBefore $y
    $y
}
function Update-WtShareSyncHead($Sync) {
    $domain = $Sync.Data.DomainById[$Sync.DomainId]
    $Sync.Sub.Inlines.Clear()
    if ($domain) {
        $Sync.Sub.Inlines.Add([Windows.Documents.Run]::new("$($domain.name) "))
        $run = [Windows.Documents.Run]::new([string]$domain.fqdn); $run.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Caption'); $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $Sync.Sub.Inlines.Add($run)
    }
    $Sync.CommandTitle.Title.Text = "$($domain.run ? $domain.run : 'AD 서버')에서 실행할 명령어"
    $doc = [Windows.Documents.FlowDocument]::new(); $doc.PagePadding = [Windows.Thickness]::new(0)
    foreach ($line in (Get-WtShareAdCommand $Sync.Data $Sync.DomainId).Split("`r`n")) {
        $p = [Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($line)); $p.SetResourceReference([Windows.FrameworkContentElement]::StyleProperty, 'Sync.CommandLine'); $doc.Blocks.Add($p)
    }
    $Sync.Command.Document = $doc
    $Sync.File.Content = $domain ? (Get-WtShareAdResultPath $domain.fqdn) : (Get-WtShareAdResultPath '도메인 주소')
    $Sync.File.IsEnabled = [bool]$domain
}
function Set-WtShareSyncOver($Sync, [bool]$On) { $Sync.Drop.Tag = $On ? 'over' : $null; $Sync.Over.Visibility = $On ? 'Visible' : 'Collapsed' }
function Show-WtShareSyncTold($Sync, [string]$Reason) { if ($Reason) { $Sync.Told.Text = $Reason; Set-WtStyle $Sync.Told 'T.Error' } }
function Show-WtShareSyncBefore($Sync, [string]$Problem, [switch]$Reading) {
    $Sync.Plan = $null; $Sync.Rows = @(); $Sync.List.ItemsSource = $null
    $Sync.Before.Visibility = 'Visible'; $Sync.Result.Visibility = 'Collapsed'
    $Sync.PickBox.Visibility = $Reading ? 'Collapsed' : 'Visible'; $Sync.Busy.Visibility = $Reading ? 'Visible' : 'Collapsed'
    $Sync.Bad.Text = $Problem; $Sync.Bad.Visibility = $Problem ? 'Visible' : 'Collapsed'
    Update-WtShareSyncGate $Sync
    if (-not $Reading) { [void]$Sync.Pick.Focus() }
}
function Open-WtShareFileDialog {
    $picker = [Microsoft.Win32.OpenFileDialog]::new(); $picker.Filter = '명령어 결과 (*.txt, *.csv)|*.txt;*.csv|모든 파일|*.*'
    if ($picker.ShowDialog()) { $picker.FileName }
}
function Select-WtShareSyncFile($Sync) { $path = Open-WtShareFileDialog; if ($path) { Read-WtShareSyncFile $Sync $path } }
function Stop-WtShareSyncRead($Sync) { if ($Sync.Job) { Stop-WtWork $Sync.Job; $Sync.Job = $null } }
function Read-WtShareSyncFile($Sync, [string]$Path) {
    Stop-WtShareSyncRead $Sync
    $Sync.Reading = $true
    $job = Start-WtShareAdCompare $Path (New-WtShareAdSnapshot $Sync.Data $Sync.DomainId $Sync.First) { param($w) Complete-WtShareSyncRead $w } $Sync 80
    if ($job.Finished) { return }
    $Sync.Job = $job
    Show-WtShareSyncBefore $Sync -Reading
}
function Complete-WtShareSyncRead($Work) {
    $y = $Work.Context; $y.Job = $null; $plan = $Work.Result
    if ($Work.State -cne 'done') { Show-WtShareSyncBefore $y "파일을 읽지 못했습니다. $($Work.Error)"; return }
    if ($plan.Error) { Show-WtShareSyncBefore $y $plan.Error; return }
    if (-not $plan.Domain.IsNew) { Show-WtShareSyncResult $y $plan; return }
    $y.Pending = $plan
    [void]$y.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal, [Action[object]]{ param($sync) Add-WtShareSyncDomain $sync }, $y)
}
function Add-WtShareSyncDomain($Sync) {
    $plan = $Sync.Pending; $Sync.Pending = $null
    if (-not $plan) { return }
    $note = "$($plan.Domain.Fqdn)은 대장에 없는 도메인입니다. 목록에 보일 이름을 적으세요."; $name = ''
    while ($true) {
        $name = Read-WtName '도메인 이름' '도메인 이름' $note $name
        if (-not $name) { Show-WtShareSyncBefore $Sync "$($plan.Domain.Fqdn)의 이름을 정하지 않아 넣지 않았습니다."; return }
        $made = Add-WtShareDomain $Sync.Data $name $plan.Domain.Fqdn
        if ($made.Success) { break }
        $note = $made.Reason
    }
    $plan.Domain.Id = $made.Value.id; $plan.Domain.Name = $made.Value.name; $plan.Domain.IsNew = $false
    $Sync.DomainId = $made.Value.id
    Update-WtShareSyncHead $Sync
    Show-WtShareSyncResult $Sync $plan
}

# ---- 바뀌는 것: 그룹, 사람, 새 공유폴더를 한 목록에 한 줄씩 펼친다. 묶음 안에 목록을 또 넣으면 보이는 줄만 만드는 것이 풀린다
function New-WtShareSyncState([object]$On) { $state = [Windows.FrameworkContentElement]::new(); $state.Tag = $On; $state }
function Show-WtShareSyncResult($Sync, $Plan) {
    $Sync.Plan = $Plan; $rights = Get-WtShareRights
    $rows = [Collections.Generic.List[object]]::new(); $gap = [pscustomobject]@{ Kind = 'gap' }
    foreach ($group in $Plan.Groups) {
        if ($rows.Count) { $rows.Add($gap) }
        $state = New-WtShareSyncState ([bool]$group.Selected); $title = $group.FolderNames -join ', '; $right = $rights[$group.Right]
        $rows.Add([pscustomobject]@{ Kind = 'group'; State = $state; Title = $title; Right = $right; Group = $group.Name; Count = $(if ($group.Joins) { "새 그룹 $($group.After)명" } else { "$($group.Before) → $($group.After)명" }); Name = "$title $right $($group.Name) 반영"; Item = $group })
        if ($group.Wiped) { $rows.Add([pscustomobject]@{ Kind = 'warn'; Title = '모두 빠지는 결과입니다. 맞으면 체크하세요.'; Tip = $null }) }
        foreach ($line in $group.Lines) { $line.State = $state }   # 줄은 비교 작업이 만들어 둔 것을 그대로 쓴다
        $rows.AddRange([object[]]$group.Lines)
    }
    if ($Plan.PeopleCount) {
        if ($rows.Count) { $rows.Add($gap) }
        $state = New-WtShareSyncState ([bool]$Plan.PeopleSelected)
        $rows.Add([pscustomobject]@{ Kind = 'group'; State = $state; Title = '사람 정보'; Right = ''; Group = ''; Count = "$($Plan.PeopleCount)명"; Name = '사람 정보 반영'; Item = $null })
        foreach ($line in $Plan.People) { $line.State = $state }
        $rows.AddRange([object[]]$Plan.People)
    }
    $lost = @($Plan.Missing); $few = $lost.Count -gt 4 ? "$($lost[0..2] -join ', ') 외 $($lost.Count - 3)개" : $lost -join ', '
    foreach ($note in @($(if ($Plan.Same.Count) { @{ Text = "그룹 $($Plan.Same.Count)개는 그대로입니다." } }), $(if ($lost.Count) { @{ Text = "${few}: 결과에 없어 그대로 둡니다."; Tip = $lost -join "`n" } }))) {
        if (-not $note) { continue }
        if ($rows.Count) { $rows.Add($gap) }
        $rows.Add([pscustomobject]@{ Kind = 'note'; Title = $note.Text; Tip = $note.Tip })
    }
    $Sync.NewRows = @(); $Sync.HeadRow = $null
    if ($Plan.NewFolders.Count) {
        if ($rows.Count) { $rows.Add($gap); $rows.Add($gap) }
        $Sync.HeadRow = [pscustomobject]@{ Kind = 'head'; State = (New-WtShareSyncState '모두 선택'); Title = '대장에 없는 공유폴더'; Count = "$($Plan.NewFolders.Count)개" }
        $Sync.HeadAt = $rows.Count; $rows.Add($Sync.HeadRow)
        $Sync.NewRows = @(foreach ($new in $Plan.NewFolders) {
                [pscustomobject]@{ Kind = 'new'; State = (New-WtShareSyncState ([bool]$new.Selected)); Title = $new.Key; Count = @(foreach ($line in $new.Groups) { "$($rights[$line.Right]) $($line.Members.Count)명" }) -join ', '; Path = [string]$new.Path; Name = "$($new.Key) 등록"; PathName = "$($new.Key) 공유 경로"; Item = $new }
            })
        $rows.AddRange([object[]]$Sync.NewRows)
    }
    $Sync.Rows = $rows; $Sync.Sticky.Content = $Sync.HeadRow
    $Sync.List.ItemsSource = $rows.ToArray()
    $Sync.Sums.Children.Clear(); $sums = @()
    foreach ($pair in @('+', $Plan.Totals.Added, 'Sync.Added', '추가'), @('−', $Plan.Totals.Removed, 'Sync.Removed', '제거'), @('~', $Plan.Totals.Changed, 'Sync.Changed', '변경')) { if ($pair[1]) { [void](Add-WtChild $Sync.Sums (New-WtText "$($pair[0])$($pair[1])" $pair[2])); $sums += "$($pair[3]) $($pair[1])" } }
    if (-not $sums.Count) { [void](Add-WtChild $Sync.Sums (New-WtText '없음' 'Sync.Sub')) }
    [Windows.Automation.AutomationProperties]::SetName($Sync.List, "바뀌는 것 $($sums -join ', ')".Trim())
    $Sync.From.Text = "$($Plan.File.Name), $(Format-WtShareTime (Get-WtStamp $Plan.File.Modified))"
    $Sync.Before.Visibility = 'Collapsed'; $Sync.Result.Visibility = 'Visible'
    Update-WtShareSyncGate $Sync
    $Sync.List.UpdateLayout(); Update-WtShareSyncSticky $Sync
    [void]($Sync.Apply.IsEnabled ? $Sync.Apply : $Sync.Again).Focus()
}
function Update-WtShareSyncSticky($Sync) {
    $show = $false; $scroll = Get-WtVisualChild $Sync.List ([Windows.Controls.ScrollViewer])
    if ($Sync.HeadRow -and $scroll) {
        $box = $Sync.List.ItemContainerGenerator.ContainerFromIndex($Sync.HeadAt)
        if ($box) { $show = $box.TranslatePoint([Windows.Point]::new(0, $box.ActualHeight), $scroll).Y -gt $scroll.ViewportHeight + 0.5 }
        else { $panel = Get-WtVisualChild $scroll ([Windows.Controls.VirtualizingStackPanel]); $show = $panel -and $panel.Children.Count -and $Sync.List.ItemContainerGenerator.IndexFromContainer($panel.Children[0]) -lt $Sync.HeadAt }
    }
    $Sync.Sticky.Visibility = $show ? 'Visible' : 'Collapsed'
}
function Invoke-WtShareSyncClick($Sync, $Source) {
    $row = $Source.DataContext
    switch -CaseSensitive ([string]$Source.Tag) {
        'group' { if ($row.Item) { $row.Item.Selected = [bool]$row.State.Tag } else { $Sync.Plan.PeopleSelected = [bool]$row.State.Tag } }
        'new' { $row.Item.Selected = [bool]$row.State.Tag }
        'all' { $on = @($Sync.NewRows | Where-Object { -not $_.Item.Selected }).Count -gt 0; foreach ($new in $Sync.NewRows) { $new.State.Tag = $new.Item.Selected = $on } }
        default { return }
    }
    Update-WtShareSyncGate $Sync
}
function Set-WtShareSyncPath($Sync, $Row, [string]$Text) {
    if ($Row.Kind -cne 'new' -or [string]$Row.Item.Path -ceq $Text) { return }
    $Row.Item.Path = $Text
    if (-not $Row.State.IsEnabled) { $Row.State.IsEnabled = $true; $Row.State.ToolTip = $null }
    if ($Text.Trim() -and -not $Row.Item.Selected) { $Row.State.Tag = $Row.Item.Selected = $true }
    Update-WtShareSyncGate $Sync
}
function Update-WtShareSyncGate($Sync) {
    $plan = $Sync.Plan; $new = 0; $some = $false
    if ($plan) {
        foreach ($row in $Sync.NewRows) { if ($row.Item.Selected) { $new++ } }
        $some = [bool]($plan.PeopleCount -and $plan.PeopleSelected); foreach ($group in $plan.Groups) { if ($group.Selected) { $some = $true; break } }
        if ($Sync.HeadRow) { $Sync.HeadRow.State.Tag = $new -eq $Sync.NewRows.Count ? '모두 해제' : '모두 선택' }
    }
    $nothing = $plan -and -not $plan.Groups.Count -and -not $plan.PeopleCount
    $why = if (-not $plan) { '결과 파일을 먼저 불러오세요.' } elseif ($new -or $some -or ($nothing -and $plan.Same.Count)) { '' } else { '반영할 것을 하나 이상 체크하세요.' }
    $Sync.Apply.IsEnabled = -not $why; $Sync.Apply.ToolTip = $why ? $why : $null
    $Sync.Apply.Content = $plan -and -not $why -and -not $new -and -not $some ? '확인한 시각만 기록' : '반영'
    Set-WtStyle $Sync.Told 'T.CaptionMuted'
    $Sync.Told.Text = $new -or $some ? "$($new ? "공유폴더 ${new}개를 새로 넣습니다. " : '')대장만 바뀌고 AD는 그대로입니다." : ''
}
function Complete-WtShareSync($Sync) {
    if (-not $Sync.Plan) { return }
    $before = [Windows.Input.Mouse]::OverrideCursor; [Windows.Input.Mouse]::OverrideCursor = [Windows.Input.Cursors]::Wait
    try { $result = Apply-WtShareAdSync $Sync.Data $Sync.Plan } finally { [Windows.Input.Mouse]::OverrideCursor = $before }
    if (-not $result.Success) {
        $row = $null; if ($result.Field -clike 'path/*') { foreach ($new in $Sync.NewRows) { if ("path/$($new.Title)" -ceq $result.Field) { $row = $new } } }
        if (-not $row) { Show-WtShareSyncTold $Sync $result.Reason; return }
        $row.State.ToolTip = $result.Reason; $row.State.IsEnabled = $false
        $Sync.List.ScrollIntoView($row); $Sync.List.UpdateLayout()
        $box = $Sync.List.ItemContainerGenerator.ContainerFromItem($row); $edit = if ($box) { Get-WtVisualChild $box ([Windows.Controls.TextBox]) }
        if ($edit) { [void](Set-WtInputFocus $edit) }
        return
    }
    $after = { & $Sync.OnApplied $result }.GetNewClosure()
    if ($Sync.Window.IsVisible) { $Sync.After = $after; $Sync.Window.Close() } else { & $after }
}
function Show-WtShareSync($Sync) {
    $script:sync = $Sync
    try { Show-WtModal $Sync.Window } finally { $script:sync = $null; Stop-WtShareSyncRead $Sync }
    if ($Sync.After) { & $Sync.After }
}
function Stop-WtShareDialogs {
    if ($script:sync) { Stop-WtShareSyncRead $script:sync }
    foreach ($open in $script:sync, $script:history) { if ($open -and $open.Window.IsVisible) { $open.Window.Close() } }
    if ($script:copyTimer) { $script:copyTimer.Stop() }
}

Export-ModuleMember -Function New-WtShareEditor, Save-WtShareEditor, Show-WtShareEditor, Test-WtShareEditorDirty, Close-WtShareEditor, New-WtShareHistoryWindow, Show-WtShareHistory,
    New-WtShareSyncWindow, Show-WtShareSync, Read-WtShareSyncFile, Stop-WtShareDialogs
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\shares\SharesDialog.psm1 끝 ----

# ---- addons\workflows\shares\SharesSync.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.shares.SharesSync' -ScriptBlock {
# 공유폴더 대장의 AD에서 가져오기: 명령어 만들기, 결과 파일 읽기와 비교, 고른 것 반영. 화면은 없다. 설계는 docs/plans/shares-design.md
<#
AD에는 접속하지 않는다. 명령어를 만들어 줄 뿐 실행하지 않고, 사용자가 고른 결과 파일을 읽기만 한다.

  Get-WtShareAdCommand (Data, DomainId)         AD 서버에서 돌릴 명령어
  New-WtShareAdSnapshot (Data, DomainId, First) 비교에 넘길 대장의 지금 모습. 자료를 복사하지 않고 참조만 담는다
  Start-WtShareAdCompare (Path, Snapshot, ...)  파일을 화면 밖에서 읽고 비교한다. 끝나면 -OnDone을 부른다
  Compare-WtShareAdFile, Compare-WtShareAdText  같은 일을 부른 자리에서 한다. 대장을 읽기만 한다
  Apply-WtShareAdSync (Data, Plan)              비교 결과에서 고른 것만 반영한다

비교 결과(Plan)
  Error       반영할 수 없는 이유. 있으면 나머지는 비어 있다
  Domain      @{ Id; Name; Fqdn; IsNew }. IsNew면 대장에 없는 도메인이다. 이름을 물어 Add-WtShareDomain으로 넣은 뒤 그대로 반영한다
  Revision    비교한 대장의 번호. 그사이 대장이 바뀌었으면 반영하지 않는다
  Groups      바뀐 그룹 @{ Id; Name; Right; Folders; FolderNames; Joins; Before; After; Members; Lines; Wiped; Selected }
              Joins는 짝 그룹이 있는 공유폴더에 새로 붙이는 그룹, Wiped는 구성원이 모두 빠지는 그룹(처음에 꺼 둔다)
              Lines는 @{ Op(+ 또는 -); Key; Name; Account; Dept }
  Same        그대로인 그룹 id. 반영하면 가져온 시각만 바뀐다
  People      사람 정보가 바뀐 줄 @{ Op(~); Key; Name; Account; Label; Before; After }, PeopleCount는 사람 수, PeopleSelected는 반영할지
              Lines와 People은 화면이 그대로 줄로 쓴다. Kind(line), Was(앞의 값), Dept(부서 또는 뒤의 값)를 여기서 만들고 State는 화면이 묶음마다 채운다. 수천 줄을 화면에서 만들면 0.2초쯤 멈춘다
  Users       대장에 없거나 정보가 바뀐 사람
  NewFolders  대장에 없는 공유폴더 @{ Key; Groups(@{ Name; Right; Members }); Selected; Path }. 처음에 모두 꺼 둔다
  Missing     대장에 있는데 결과에 없는 그룹 이름. 대장을 그대로 둔다
  Totals      @{ Added; Removed; Changed }
화면은 Selected, PeopleSelected, Path만 바꾼다.

읽기와 비교에 쓰는 함수($script:adWork)는 정의만 화면 밖으로 옮겨져 돈다. 그래서 모듈의 변수와 다른 함수를 쓰지 않는다.
#>
$ErrorActionPreference = 'Stop'

$script:adMaxBytes = 256MB
$script:adWork = 'Compare-WtShareAdFile', 'Compare-WtShareAdText', 'Read-WtShareAdResult', 'New-WtShareAdFailure'

# ---- 명령어

function Get-WtShareAdResultPath([string]$Fqdn) { "C:\temp\ad-shares-$Fqdn.txt" }

function Get-WtShareAdCommand($Data, [string]$DomainId) {
    $odd = [Collections.Generic.SortedSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $Data.FoldersByGroup.Keys) {
        $group = $Data.Groups[$id]
        if ($group.domain -ceq $DomainId -and -not (Get-WtShareRight $group.name)) { [void]$odd.Add($group.name) }
    }
    $pick = if ($odd.Count) {
        $names = foreach ($name in $odd) { "'" + [Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($name) + "'" }
        "{ `$_.SamAccountName -match '_[WR]`$' -or `$_.SamAccountName -in $($names -join ', ') }"
    } else { "SamAccountName -match '_[WR]`$'" }
    @(
        '& { $ErrorActionPreference = ''Stop''; $g = @{}; $u = @{}; $null = mkdir C:\temp -Force'
        '$d = (Get-ADDomain).DNSRoot; $f = "C:\temp\ad-shares-$d.txt"'
        'Get-ADGroup -Filter * -Properties Members | ForEach-Object { $g[$_.DistinguishedName] = $_ }'
        'Get-ADUser -Filter * -Properties Department, Mail | ForEach-Object { $u[$_.DistinguishedName] = $_ }'
        '$c = @{n=''Domain'';e={$d}}, @{n=''Group'';e={$n}}, ''SamAccountName'', ''Name'', ''Department'', ''Mail'', ''Enabled'''
        "`$r = @(foreach (`$x in `$g.Values | Where-Object $pick | Sort-Object SamAccountName) {"
        '  $n = $x.SamAccountName; '''' | Select-Object $c; $seen = @{}; $todo = [Collections.Queue]@($x.Members)'
        '  while ($todo.Count) { $m = $todo.Dequeue(); if (-not $m -or $seen[$m]) { continue }; $seen[$m] = 1'
        '    if ($u[$m]) { $u[$m] | Select-Object $c }'
        '    elseif ($g[$m]) { $g[$m].Members | ForEach-Object { $todo.Enqueue($_) } } } })'
        '$n = ''#end''; $r += [pscustomobject]@{ Name = $r.Count } | Select-Object $c'
        '$r | Export-Csv $f -NoTypeInformation -Encoding UTF8; Get-Item $f }'
    ) -join "`r`n"
}

# ---- 읽기와 비교 (화면 밖에서도 돈다)

function New-WtShareAdSnapshot($Data, [string]$DomainId, [string]$First) {
    @{ Revision = $Data.Revision; DomainId = $DomainId; NewDomainId = (Get-WtShareNextDomainId $Data); First = $First
        Domains = $Data.Domains; Groups = $Data.Groups; Users = $Data.Users; Folders = $Data.Folders; GroupByName = $Data.GroupByName; FoldersByGroup = $Data.FoldersByGroup }
}

function New-WtShareAdFailure([string]$Message) { @{ Error = $Message } }

<#
결과 글을 읽는다. → @{ Error; Fqdn; Tails; Heads; Fresh; Infos }
  Tails, Heads  구성원 줄마다 계정부터 끝까지의 글과, 그 앞의 도메인과 그룹
  Fresh, Infos  서로 다른 Tails와 그것을 칸으로 나눈 것
PowerShell은 .NET 메서드를 부를 때마다 인수를 보안 검사(AMSI)에 넘긴다. 한 번에 10 us 안팎이고, 큰 글을 넘기면 0.1초가 넘는다.
그래서 줄마다 메서드를 부르지 않고 배열 연산 하나로 자르며, 글 전체는 인수로 넘기지 않고 연산자로만 다룬다.
같은 사람의 줄은 뒤쪽 글이 글자까지 같으므로 서로 다른 줄만 칸으로 나눈다. 7만 줄이어도 나누는 것은 사람 수만큼이다.
#>
function Read-WtShareAdResult([string]$Text) {
    $cut = '결과가 중간에 잘렸습니다. 처음부터 끝까지 다시 가져오세요.'
    $head = if ($Text -match '(?m)^\uFEFF?"?Domain"?,"?Group"?,"?SamAccountName"?,[^\r\n]*') { $Matches[0].Trim() } else { '' }
    $names = [string[]](($head -replace '["\uFEFF]') -split ',')
    if ($names -notcontains 'Name' -or @($names | Select-Object -Unique).Count -ne $names.Count) { return New-WtShareAdFailure '명령어 결과가 아닙니다. 위 명령어를 실행해 만든 파일을 고르세요.' }
    $lines = $Text.Split([string[]]("`r`n", "`n", "`r"), [StringSplitOptions]'RemoveEmptyEntries, TrimEntries')
    $start = [array]::IndexOf($lines, $head) + 1
    $size = $lines.Length - $start - 1   # 머리줄과 끝줄 사이의 줄 수
    $end = if ($size -ge 0) { ConvertFrom-Csv -InputObject $lines[-1] -Header $names }
    $count = 0
    if (-not $end -or $end.Group -cne '#end' -or -not [int]::TryParse($end.Name, [ref]$count)) { return New-WtShareAdFailure $cut }
    if ($count -ne $size) {
        $rows = @(ConvertFrom-Csv -InputObject ($lines[$start..($lines.Length - 1)] -join "`n") -Header $names)
        if ($count -ne $rows.Count - 1) { return New-WtShareAdFailure $cut }
        $start = 0
        $lines = [string[]]@(foreach ($row in $rows) { (@(foreach ($name in $names) { '"' + ($row.$name -replace '\s*[\r\n]+\s*', ' ' -replace '"', '""') + '"' }) -join ',') })
    }
    $read = @{ Error = ''; Fqdn = [string]$end.Domain; Tails = [string[]]@(); Heads = [string[]]@(); Fresh = [string[]]@(); Infos = @() }
    if (-not $count) { return $read }
    $body = [string[]]::new($count); [array]::Copy($lines, $start, $body, 0, $count)
    $cell = '(?:"[^"]*(?:""[^"]*)*"|[^",]*),'
    $read.Tails = [string[]]($body -replace "\A$cell$cell")
    $read.Heads = [string[]]($body -replace "\A($cell$cell).*\z", '$1')
    $read.Fresh = [string[]][Linq.Enumerable]::ToArray([Linq.Enumerable]::Distinct($read.Tails))
    $read.Infos = @(ConvertFrom-Csv -InputObject ([string[]]($read.Fresh -replace '\z', ',#')) -Header ([string[]]@($names[2..($names.Length - 1)]) + '#'))
    if ($read.Infos.Count -ne $read.Fresh.Length) { return New-WtShareAdFailure $cut }
    foreach ($info in $read.Infos) { if ($info.'#' -cne '#') { return New-WtShareAdFailure $cut } }
    $read
}

function Compare-WtShareAdText([string]$Text, $Snapshot) {
    $read = Read-WtShareAdResult $Text
    if ($read.Error) { return $read }
    $ignore = [StringComparer]::OrdinalIgnoreCase; $ordinal = [StringComparer]::Ordinal
    $domain = $null; $asked = $null
    foreach ($item in $Snapshot.Domains) {
        if ($item.fqdn -ieq $read.Fqdn) { $domain = $item }
        if ($item.id -ceq $Snapshot.DomainId) { $asked = $item }
    }
    if ($domain -and $asked -and $domain.id -cne $asked.id) {
        return New-WtShareAdFailure "$($domain.name) $($domain.fqdn)의 결과입니다. $($asked.name)에서 만든 파일을 고르세요."
    }
    $target = if ($domain) { [pscustomobject]@{ Id = $domain.id; Name = $domain.name; Fqdn = $domain.fqdn; IsNew = $false } }
    else { [pscustomobject]@{ Id = $Snapshot.NewDomainId; Name = ''; Fqdn = $read.Fqdn; IsNew = $true } }
    $domainId = $target.Id

    $keys = ("$domainId/" + ([string]::Join("`n", [string[]]@($read.Infos.SamAccountName)).ToLowerInvariant() -replace '\n', "`n$domainId/")).Split("`n")
    $known = $Snapshot.Users; $users = [hashtable]::new($ordinal); $byTail = [hashtable]::new($ordinal); $met = [hashtable]::new($ordinal); $counted = [hashtable]::new($ordinal)
    $people = @(for ($i = 0; $i -lt $read.Infos.Count; $i++) {
            $info = $read.Infos[$i]
            if (-not $info.SamAccountName) { $byTail[$read.Fresh[$i]] = ''; continue }
            $key = $keys[$i]
            $byTail[$read.Fresh[$i]] = $key
            if ($met[$key]) { continue }   # 같은 계정이 글자만 다르게 또 나왔다
            $met[$key] = $true
            $off = $info.Enabled -in 'False', '0'
            $old = $known[$key]
            if ($null -ne $old -and [string]$old.name -ceq [string]$info.Name -and [string]$old.dept -ceq [string]$info.Department -and [string]$old.mail -ceq [string]$info.Mail -and [bool]$old.off -eq $off) { continue }
            $user = [ordered]@{ name = $info.Name; dept = [string]$info.Department; mail = [string]$info.Mail }
            if ($off) { $user.off = $true }
            $users[$key] = [pscustomobject]$user
            if ($null -eq $old) { continue }
            $counted[$key] = $true
            $label = if ($info.Name) { $info.Name } else { $info.SamAccountName }
            $facts = @(@('상태', $(if ($old.off) { '비활성' } else { '활성' }), $(if ($off) { '비활성' } else { '활성' })), @('이름', $old.name, $info.Name),
                @('부서', $old.dept, $info.Department), @('메일', $old.mail, $info.Mail))
            foreach ($fact in $facts) {
                if ([string]$fact[1] -cne [string]$fact[2]) {
                    [pscustomobject]@{ Kind = 'line'; State = $null; Op = '~'; Key = $key; Name = $label; Account = $key.Substring($domainId.Length + 1); Label = $fact[0]; Before = [string]$fact[1]; After = [string]$fact[2]
                        Was = "$($fact[1] ? $fact[1] : '없음') → "; Dept = [string]($fact[2] ? $fact[2] : '없음') }
                }
            }
        })

    $heads = $read.Heads; $tails = $read.Tails; $total = $tails.Length; $i = 0
    $blocks = @(while ($i -lt $total) {
            $head = $heads[$i]
            $members = @(for (; $i -lt $total -and $heads[$i] -ceq $head; $i++) { $key = $byTail[$tails[$i]]; if ($key) { $key } })
            @{ Head = $head; Members = [string[]]$members }
        })
    $titles = @(if ($blocks.Count) { ConvertFrom-Csv -InputObject ([string[]](@($blocks.Head) -replace '\z', '#')) -Header Domain, Group, Mark })
    $groups = [Collections.Specialized.OrderedDictionary]::new($ignore)
    for ($i = 0; $i -lt $blocks.Count; $i++) {
        $name = $titles[$i].Group
        if ($titles.Count -ne $blocks.Count -or -not $name -or $titles[$i].Mark -cne '#') { return New-WtShareAdFailure '결과가 중간에 잘렸습니다. 처음부터 끝까지 다시 가져오세요.' }
        if ($titles[$i].Domain -ine $read.Fqdn) { return New-WtShareAdFailure '여러 도메인의 결과가 섞여 있습니다. 도메인마다 따로 가져오세요.' }
        $groups[$name] = [string[]]@(if ($null -ne $groups[$name]) { $groups[$name] }; $blocks[$i].Members)
    }
    if ($WtCancel.Value) { return New-WtShareAdFailure '취소했습니다.' }

    $order = [hashtable]::new($ordinal); $pairs = [hashtable]::new($ignore); $held = [hashtable]::new($ordinal); $n = 0
    foreach ($folder in $Snapshot.Folders) {
        if ($folder.domain -cne $domainId) { continue }
        $n++
        $order[$folder.id] = if ($folder.id -ceq $Snapshot.First) { 0 } else { $n }
        foreach ($link in $folder.groups) {
            $held["$($folder.id)/$($link.right)"] = $true
            if ($Snapshot.Groups[[string]$link.id].name -match '\A(.+)_[WR]\z' -and $null -eq $pairs[$Matches[1]]) { $pairs[$Matches[1]] = $folder }
        }
    }

    $same = [Collections.Generic.List[string]]::new(); $fresh = [hashtable]::new($ignore); $added = 0; $removed = 0
    $changed = @(foreach ($name in $groups.Keys) {
            $found = $Snapshot.GroupByName["$domainId/$name"]
            $folders = @(if ($found) { $Snapshot.FoldersByGroup[$found.Id] })
            $joins = $false; $group = $null; $right = ''
            if ($folders.Count) { $group = $found.Group; foreach ($link in $folders[0].groups) { if ($link.id -ceq $found.Id) { $right = $link.right; break } } }
            else {
                if ($name -notmatch '\A(.+)_([WR])\z') { continue }   # 명령어를 만든 뒤 대장에서 뺀 그룹. 공유폴더의 그룹인지 알 수 없다
                $stem = $Matches[1]; $right = $Matches[2] -eq 'W' ? 'w' : 'r'
                $pair = $pairs[$stem]
                if ($pair) { $place = "$($pair.id)/$right"; if ($held[$place]) { $pair = $null } else { $held[$place] = $true } }
                if (-not $pair) {
                    $line = [pscustomobject]@{ Name = $name; Right = $right; Members = [string[]][Linq.Enumerable]::ToArray([Linq.Enumerable]::Distinct([string[]]$groups[$name])) }
                    $new = $fresh[$stem]
                    if ($null -eq $new) { $fresh[$stem] = [pscustomobject]@{ Key = $stem; Groups = @($line); Selected = $false; Path = '' } }
                    else { $new.Groups = @(if ($right -ceq 'w') { $line; $new.Groups } else { $new.Groups; $line }) }
                    continue
                }
                $folders = @($pair); $joins = $true
            }
            $next = [Collections.Generic.HashSet[string]]::new([string[]]$groups[$name], $ordinal)
            $old = [string[]]@(if ($group) { $group.members })
            if (-not $joins -and $next.SetEquals($old)) { $same.Add($found.Id); continue }
            $members = $groups[$name]
            if ($members.Length -ne $next.Count) { $members = [string[]][Linq.Enumerable]::ToArray($next) }   # 겹친 줄이 있었다
            $gone = [Collections.Generic.HashSet[string]]::new($old, $ordinal); $gone.ExceptWith($next)
            $next.ExceptWith($old)
            $added += $next.Count; $removed += $gone.Count
            $lines = @(
                foreach ($key in $next) { $user = $users[$key] ?? $known[$key]; $account = $key -replace '\A[^/]*/'; [pscustomobject]@{ Kind = 'line'; State = $null; Op = '+'; Key = $key; Name = ($user.name ? $user.name : $account); Account = $account; Was = ''; Dept = [string]$user.dept } }
                foreach ($key in $gone) { $user = $known[$key] ?? $users[$key]; $account = $key -replace '\A[^/]*/'; [pscustomobject]@{ Kind = 'line'; State = $null; Op = '-'; Key = $key; Name = ($user.name ? $user.name : $account); Account = $account; Was = ''; Dept = [string]$user.dept } }
            )
            $wiped = $old.Length -and -not $members.Length
            [pscustomobject]@{ Id = $(if ($group) { $found.Id } else { '' }); Name = $(if ($group) { $group.name } else { $name }); Right = $right
                Folders = [string[]]@($folders.id); FolderNames = [string[]]@($folders.name); Joins = $joins; Before = $old.Length; After = $members.Length
                Members = $members; Lines = $lines; Wiped = $wiped; Selected = -not $wiped }
        })
    $changed = @($changed | Sort-Object { $order[$_.Folders[0]] }, { $_.Right -cne 'w' }, Name)
    $missing = @(foreach ($id in $Snapshot.FoldersByGroup.Keys) {
            $group = $Snapshot.Groups[$id]
            if ($group.domain -ceq $domainId -and $null -eq $groups[[string]$group.name]) { $group.name }
        })
    @{ Error = ''; Domain = $target; Revision = $Snapshot.Revision; Groups = $changed; Same = $same.ToArray(); People = $people; PeopleCount = $counted.Count; PeopleSelected = $true
        Users = $users; NewFolders = @($fresh.Values | Sort-Object Key); Missing = [string[]]@($missing | Sort-Object); Totals = @{ Added = $added; Removed = $removed; Changed = $people.Count } }
}

function Compare-WtShareAdFile([string]$Path, $Snapshot, [long]$MaxBytes = 256MB) {
    $info = [IO.FileInfo]::new($Path)
    if ($info.Length -gt $MaxBytes) { return New-WtShareAdFailure '명령어 결과로 보기에는 파일이 너무 큽니다.' }
    foreach ($encoding in [Text.UTF8Encoding]::new($false, $true), [Text.Encoding]::GetEncoding(949)) {
        $stream = [IO.FileStream]::new($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
        $reader = [IO.StreamReader]::new($stream, $encoding, $true)
        try { $text = $reader.ReadToEnd(); break }
        catch { if ($_.Exception.GetBaseException() -isnot [Text.DecoderFallbackException]) { throw } }
        finally { $reader.Dispose() }
    }
    $plan = Compare-WtShareAdText $text $Snapshot
    $plan.File = @{ Name = $info.Name; Modified = $info.LastWriteTime }
    $plan
}

<#
파일을 화면 밖에서 읽고 비교한다. 돌려준 작업은 Wait-WtWork로 짧게 기다리거나 Stop-WtWork로 버릴 수 있다.
-OnDone이 받는 $w: $w.State가 done이면 $w.Result가 비교 결과, 아니면 $w.Error가 파일을 읽지 못한 이유다.
#>
function Start-WtShareAdCompare([string]$Path, $Snapshot, [scriptblock]$OnDone, $Context, [int]$WaitMs = 0) {
    Start-WtWork -Session Default -Script { param($path, $snapshot, $limit) Compare-WtShareAdFile $path $snapshot $limit } -ArgumentList $Path, $Snapshot, $script:adMaxBytes `
        -Functions (Get-Command $script:adWork) -OnDone $OnDone -Context $Context -WaitMs $WaitMs
}

# ---- 반영

<#
고른 그룹, 사람 정보, 새 공유폴더를 한 번에 반영한다. 하나라도 틀리면 아무것도 바꾸지 않는다.
새 공유폴더의 경로가 틀렸으면 Field가 path/<Key>다. 경로를 비워 두면 이름은 그룹 이름에서 _W, _R을 뗀 것이 되고, 최초 생성일은 늘 비워 둔다.
Value = @{ Folders(새 공유폴더 수); Changes(바뀐 수) }. 바뀐 것 없이 가져온 시각만 적었으면 Undo는 $null이다.
#>
function Apply-WtShareAdSync($Data, $Plan, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        if ($Plan.Error) { throw $Plan.Error }
        if ($Plan.Revision -ne $Data.Revision) { throw '대장이 그사이 바뀌었습니다. 결과 파일을 다시 불러오세요.' }
        $domain = $Data.DomainById[$Plan.Domain.Id]
        if (-not $domain -or $domain.fqdn -ine $Plan.Domain.Fqdn) { throw "$($Plan.Domain.Fqdn) 도메인을 대장에 먼저 넣으세요." }

        $picks = @(foreach ($pick in $Plan.NewFolders) { if ($pick.Selected) { $pick } })
        $taken = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $created = @(foreach ($pick in $picks) {
                try { $path = Read-WtSharePath $Data $pick.Path '' $taken }
                catch { Stop-WtShareInput "path/$($pick.Key)" $_.Exception.Message }
                $parts = Split-WtSharePath $path
                $item = New-WtShareItem $domain.id $At 'AD에서 가져옴'
                $item.path = $path; $item.storage = $parts.Storage; $item.name = $parts.Name ? $parts.Name : $pick.Key
                $item
            })

        $groups = $Data.Groups.Clone(); $users = $Data.Users.Clone(); $items = [object[]]$Data.Items.Clone()
        $changed = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($id in $Plan.Same) { $copy = $groups[$id].PSObject.Copy(); Set-WtField $copy 'synced' $At; $groups[$id] = $copy }
        foreach ($line in $Plan.Groups) {
            if (-not $line.Selected) { continue }
            if ($line.Joins) {
                $id = New-WtId
                $groups[$id] = New-WtShareGroup $domain.id $line.Name $At $line.Members
                for ($i = 0; $i -lt $items.Length; $i++) {
                    if ((Get-WtField $items[$i] 'id') -cne $line.Folders[0]) { continue }
                    $copy = $items[$i].PSObject.Copy()
                    Set-WtField $copy 'groups' @(@($copy.groups) + [pscustomobject][ordered]@{ id = $id; right = $line.Right })
                    $items[$i] = $copy
                    break
                }
            } else { $copy = $groups[$line.Id].PSObject.Copy(); Set-WtField $copy 'synced' $At; $copy.members = $line.Members; $groups[$line.Id] = $copy }
            foreach ($id in $line.Folders) { [void]$changed.Add($id) }
        }
        foreach ($key in $Plan.Users.Keys) { if ($Plan.PeopleSelected -or -not $users.ContainsKey($key)) { $users[$key] = $Plan.Users[$key] } }
        for ($i = 0; $i -lt $picks.Count; $i++) {
            $created[$i].groups = @(foreach ($line in $picks[$i].Groups) {
                    $id = New-WtId
                    $groups[$id] = New-WtShareGroup $domain.id $line.Name $At $line.Members
                    [pscustomobject][ordered]@{ id = $id; right = $line.Right }
                })
        }
        $saved = Save-WtShareState $Data @{ Items = [object[]]@($items + $created); Groups = $groups; Users = $users } 'AD에서 가져옴' ([string[]]@($changed)) $At
        $count = $saved.Changes + $(if ($Plan.PeopleSelected) { $Plan.People.Count } else { 0 })
        @{ Value = @{ Folders = $created.Count; Changes = $count }; Changes = $count; Undo = $(if ($count -or $created.Count) { $saved.Undo }) }
    }
}

Export-ModuleMember -Function Get-WtShareAdResultPath, Get-WtShareAdCommand, New-WtShareAdSnapshot, Compare-WtShareAdFile, Compare-WtShareAdText, Start-WtShareAdCompare, Apply-WtShareAdSync
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\shares\SharesSync.psm1 끝 ----

Export-ModuleMember -Function @()
