# @wt-part {"id":"shares","title":"공유폴더","icon":59598,"order":40,"styles":["Ledger"]}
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
# 할당량이 있으면 사용률(%), 없으면 $null
function Get-WtSharePercent($Folder) { if ($Folder.quota) { [int][Math]::Round(100 * [double]$Folder.used / $Folder.quota, [MidpointRounding]::AwayFromZero) } }
function Get-WtShareBucket($Folder) { if ($script:data.DomainById.ContainsKey([string]$Folder.domain)) { [string]$Folder.domain } else { 'none' } }
function Format-WtShareDay([string]$Text) { $day = ConvertFrom-WtDateText $Text.Substring(0, [Math]::Min(10, $Text.Length)); if (-not $day) { $Text } elseif ($day.Year -eq [datetime]::Today.Year) { $day.ToString('MM-dd') } else { $Text.Substring(0, 10) } }
# 관리자 칸의 글에서 이름과 메일
function Split-WtShareOwner([string]$Text) {
    $mail = if ($Text -match '\S+@\S+') { $Matches[0].Trim('<', '>', '(', ')', ',', ';') } else { '' }
    @{ Name = ($Text -replace '\S+@\S+').Trim(' ', '<', '>', '(', ')', ',', ';'); Mail = $mail }
}

# ---- 읽기
# 자료를 연다. 처음에는 「불러오는 중…」을 먼저 보이고 화면이 쉴 때 읽는다. 다른 곳에서 파일이 바뀌었으면 다시 그린다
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
# 자료가 바뀌었다: 목록과 페이지를 모두 다시 그린다. 보던 공유폴더가 없어졌으면 첫 공유폴더를 보인다
function Update-WtShareScreen([switch]$Reveal) {
    $script:drawn = $script:data.Revision
    if (-not $script:data.FolderById[$script:id]) { $script:id = [string]$script:data.Folders[0].id; $script:group = '' }
    if ($script:member -and -not $script:data.Users.ContainsKey($script:member)) { $script:member = '' }
    Update-WtShareList -Reveal:$Reveal
    if ($script:id) { Show-WtSharePage } else { Show-WtShareState }
}
# 페이지 대신 보이는 것: 불러오는 중, 비어 있음, 읽지 못함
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
        # 등록한 도메인도 없으면 왼쪽에 가져오기 아이콘도 없다. 이때만 여기서 시작한다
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

    # 치는 동안에는 기다렸다가 150ms 멈추면 찾는다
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
# 찾는 동안에는 모두 펼치고, 저장한 접힘은 그대로 둔다
function Get-WtShareFolded { if (Test-WtShareFinding) { , $script:queryFolded } else { , $script:folded } }

# 목록에 보일 공유폴더. 찾기와 필터에 맞는 것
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
    # 공유폴더가 없는 도메인도 이름 줄은 남긴다(가져오기의 하나뿐인 입구). 좁히는 중이면 맞는 것이 있는 도메인만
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
# 도메인을 접거나 편다. 찾는 동안의 접힘은 저장하지 않는다
function Switch-WtShareFold([string]$Key) {
    $folded = Get-WtShareFolded
    if (-not $folded.Remove($Key)) { [void]$folded.Add($Key) }
    if (-not (Test-WtShareFinding)) { Save-WtShareFolded }
    Update-WtShareList
    Set-WtShareListFocus $Key
}
function Save-WtShareFolded { Set-WtSetting -UiState 'shares.collapsed' (@($script:folded | Sort-Object) -join ',') -Deferred }
# 줄에 키보드 포커스를 준다. 도메인 이름 줄은 그 안의 접기 단추가 받는다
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
# 목록의 키. 메모의 폴더와 같다: ←는 접고 →는 편다. 공유폴더에서 ←는 도메인 줄로, 펼친 도메인에서 →는 첫 공유폴더로. ↑ ↓는 도메인 줄도 지난다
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

# 필터: 도메인과 상태. 고르는 즉시 좁힌다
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
    # 방향키로 옮기면 오른쪽도 그 사람으로 바뀐다. 고른 줄을 다시 누르면 풀린다
    $ui.Members.Add_SelectionChanged({ param($s, $e) if (-not $script:filling -and $s.SelectedItem) { Set-WtShareMember $s.SelectedItem.Key } })
    $ui.Members.Add_PreviewMouseLeftButtonDown({ param($s, $e)
            $box = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if ($box -is [Windows.Controls.ListBoxItem] -and $box.IsSelected) { $e.Handled = $true; Set-WtShareMember ''; [void]$box.Focus() }
        })
    $ui.NoticeUndo.Add_Click({ Undo-WtShareNotice })
    $ui.NoticeTimer = New-WtPollTimer { Hide-WtShareNotice }; $ui.NoticeTimer.Interval = [TimeSpan]::FromSeconds(10)
    $ui.CopyTimer = New-WtPollTimer { Reset-WtShareCopied }; $ui.CopyTimer.Interval = [TimeSpan]::FromSeconds(2)
    # 창 폭 1200 아래(왼쪽 카드를 편 채)에서는 오른쪽과 찾기 칸을 줄인다
    $root.Add_SizeChanged({ param($s, $e) $wide = $s.ActualWidth -ge 896; $script:ui.Side.Width = $wide ? 321 : 281; $script:ui.WhoSlot.Width = $wide ? 200 : 160; $script:ui.Info.Margin = $wide ? '24,4,16,16' : '20,4,16,16' })
    $script:ui = $ui
    Update-WtShareList
    $root
}
# 공유폴더로 옮긴다. 고른 사람은 -Member를 줄 때만 이어 간다. 찾기를 거치지 않고 접은 도메인으로 가면 그 도메인을 편다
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
    # 띄어 쓴 낱말이 모두 이름, 계정, 부서에 들어 있는 사람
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
# 구성원을 고르거나(빈 글이면) 고른 것을 푼다. 오른쪽만 바뀌고 표는 그대로다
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
# 누르면 복사하는 값. 보이는 글과 복사할 글이 다를 수 있다(관리자는 이름을 보이고 메일을 복사)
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
# 고른 구성원: 계정, 상태(비활성일 때만), 부서, 메일과 그 사람이 들어 있는 공유폴더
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
        # 옮겨 가도 고른 사람은 그대로다. 한 사람의 권한을 폴더마다 이어서 본다
        $button.Add_Click({ param($s, $e) if ($s.Tag -cne $script:id) { Open-WtShareFolder $s.Tag $script:member -Unfold; foreach ($x in $script:ui.OwnRows) { if ($x.Tag -ceq $script:id) { [void]$x.Focus() } } } })
        [void]$own.Box.Children.Add($button)
    }
    $script:ui.OwnRows = @($own.Box.Children | Where-Object { $_ -is [Windows.Controls.Button] })
    if (-not $folders.Count) { $none = New-WtText '들어 있는 공유폴더가 없습니다.' 'T.CaptionMuted'; $none.Margin = [Windows.Thickness]::new(0, 4, 0, 4); [void]$own.Box.Children.Add($none) }
}
# 글자 뒤만 칠하는 표시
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
    # 글을 고치지 않은 칸은 저장된 숫자를 그대로 쓴다. 보이는 글은 반올림한 것일 수 있다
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
    # 창에서 최초 생성일을 고쳤을 수 있다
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
    # 반영하지 않고 닫았어도 도메인을 새로 넣었을 수 있다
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
