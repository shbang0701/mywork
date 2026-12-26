# @wt-addon {"id":"workflows","title":"업무","icon":59425,"group":"작업","order":60,"hooks":["ShortcutExists","ShortcutTitle"],"styles":["Table"]}
# 업무 탭의 틀: 왼쪽 카드(탭 이름 · 모듈 줄 · 고른 모듈의 목록)와 오른쪽의 고른 모듈 화면. 설계는 docs/plans/workplan-design.md 「모듈 짜임」
# - 모듈은 이 폴더의 하위 폴더가 Register-WtPart(core\Addons.psm1)로 스스로 등록한다. 틀은 등록된 것만 그리고 모듈 이름을 모른다.
#   모듈이 틀보다 먼저 불릴 수도, 나중에 불릴 수도 있어서 목록은 쓸 때마다 Get-WtPart로 받는다.
# - 모듈 화면은 처음 고를 때 만들고 다시 쓴다. 마지막으로 고른 모듈은 설정 workflows.part에 남는다.
# - 한 모듈이 실패해도(만들기 · 갱신 · 저장 · 끝내기) 다른 모듈은 그대로 돈다.

$ErrorActionPreference = 'Stop'

$script:tab = 'workflows'
$script:ui = @{}
$script:built = @{}       # 모듈 Id → 만든 요소 @{ List; View }. 만들다 실패한 것은 두지 않는다 (다음에 고를 때 다시 만든다)
$script:part = $null      # 고른 모듈 (Get-WtPart)
$script:ready = $false    # 고른 모듈의 요소를 만들었는지 (실패하면 $false)
$script:failedNow = $false   # 화면을 처음 만들 때 실패했고 아직 첫 Refresh가 오지 않았다 (같은 들어오기에서 두 번 만들지 않게)

Register-WtSettingDefault 'workflows.part' ''   # 마지막으로 고른 모듈
Register-WtSettingDefault 'workflows.listCollapsed' $false   # 왼쪽 카드 접힘

# 모듈의 목록 · 화면 요소. 처음 부를 때 만든다
function Get-WtFrameElements($Part) {
    if ($script:built.ContainsKey($Part.Id)) { return $script:built[$Part.Id] }
    if ($Part.Lazy) { [void](Import-WtPart $script:tab $Part.Id -All) }
    foreach ($group in $Part.ViewStyles) { [void](Get-WtStyleDictionary $group) }
    $made = @{}
    foreach ($name in 'List', 'View') {
        $made[$name] = @(& $Part["New$name"] | Where-Object { $_ -is [Windows.UIElement] }) | Select-Object -Last 1
        if (-not $made[$name]) { throw "모듈 '$($Part.Id)'이(가) New$name에서 화면 요소를 돌려주지 않았습니다." }
        Add-WtViewStyles $made[$name]   # 다른 모듈에 다녀와도 보던 스크롤 그대로
    }
    $script:built[$Part.Id] = $made
    $made
}

# 모듈을 만들지 못했을 때 오른쪽에 두는 카드: 이유 한 줄 + [다시 시도]
function New-WtFrameError($Part, [string]$Why) {
    $retry = New-WtButton '다시 시도' -Icon 0xE72C
    $retry.Add_Click({ if ($script:part) { [void](Select-WtFramePart $script:part.Id) } })
    $state = New-WtEmptyState "$($Part.Title) 화면을 만들지 못했습니다: $Why" $retry
    $state.Text.TextWrapping = 'Wrap'
    $card = New-WtCard
    $card.Child = $state.Root
    $card
}

function Set-WtFrameRows {
    if (-not $script:ui.Count) { return }
    foreach ($id in @($script:ui.Rows.Keys)) { $script:ui.Rows[$id].IsChecked = ($script:part -and $script:part.Id -ceq $id) }
}

<#
모듈을 고른다. 화면을 처음이면 만들고, 이미 있으면 그대로 다시 보인다. 먼저 화면에 넣고 모듈의 Refresh를 부른다
(Refresh 안의 포커스 · 스크롤이 먹게). 고른 화면을 쓸 수 있으면 $true, 만들지 못했거나 사용자가 옮기기를 취소했으면 $false
  -Remember: 마지막으로 고른 모듈로 남긴다 (사용자가 고른 것. 만든 뒤에만)
  -NoRefresh: 화면을 만들기만 한다 (셸이 이어서 Refresh를 부를 때)
  -NoSave: 떠나는 모듈의 저장을 부르지 않는다 (끝내기 전에 물을 모듈 · 저장하지 못한 모듈을 보일 때. 저장은 셸이 차례대로 부른다)
  -All: 꺼진 탭이어도 고른다 (꺼진 채 화면에 남은 탭에서 끝낼 때)
#>
function Select-WtFramePart([string]$Id, [switch]$Remember, [switch]$NoRefresh, [switch]$NoSave, [switch]$All) {
    if (-not $Id -or -not $script:ui.Count) { return $false }
    $next = Get-WtPart -Parent $script:tab -Id $Id -All:$All
    if (-not $next) { Set-WtFrameRows; return $false }
    if (-not $NoSave -and $script:ready -and $script:part.Id -cne $Id -and -not (Confirm-WtFrameLeave $script:part)) { Set-WtFrameRows; return $false }
    $script:part = $next
    $script:failedNow = $false
    Set-WtFrameRows
    try { $made = Get-WtFrameElements $next; $script:ready = $true }
    catch { $made = @{ List = $null; View = (New-WtFrameError $next $_.Exception.Message) }; $script:ready = $false }
    foreach ($name in 'List', 'View') {
        $place = $script:ui["${name}Host"]
        if (-not [object]::ReferenceEquals($place.Content, $made[$name])) { $place.Content = $made[$name] }
    }
    if (-not $script:ready) { return $false }
    if ($Remember -and (Get-WtSetting 'workflows.part') -cne $Id) { Set-WtSetting -UiState 'workflows.part' $Id -Deferred }
    if (-not $NoRefresh) {
        if ($script:ui.Root.IsVisible) { $script:ui.Root.UpdateLayout() }   # 넣은 요소가 시각 트리에 붙어야 포커스를 받는다
        Update-WtFramePart
    }
    $true
}

# 모듈을 떠날 때의 저장. 저장하지 못하면 셸이 탭을 옮길 때와 같은 것을 묻는다: 다시 시도 · 이동 · 취소. 떠나도 되면 $true
function Confirm-WtFrameLeave($Part) {
    while ($where = Save-WtFramePart $Part) {
        $choice = Show-WtPendingChoice switch "업무 · $where"
        if ($choice -ne 'retry') { return $choice -eq 'proceed' }
    }
    $true
}

function Update-WtFramePart {
    if (-not $script:ready -or -not $script:part.Refresh) { return }
    try { [void](& $script:part.Refresh) } catch { Show-WtError $_ "업무 · $($script:part.Title)" }
}

# 처음 열 모듈: 마지막으로 고른 것, 없으면 맨 위
function Get-WtFrameFirst {
    $list = @(Get-WtPart -Parent $script:tab)
    $last = [string](Get-WtSetting 'workflows.part')
    @(@($list | Where-Object { $_.Id -ceq $last }) + $list)[0]
}

# ---- 화면
function New-WtFrameView($OpenArgs) {
    $script:ui = @{}; $script:built = @{}; $script:part = $null; $script:ready = $false; $script:failedNow = $false
    $grid = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::Auto   # 공용 보조 칸이 폭(240 · 레일 28)을 정한다
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new(1, 'Star')
    foreach ($c in @($c1, $c2)) { $grid.ColumnDefinitions.Add($c) }

    # 왼쪽 카드: 모듈 줄 → 구분선 → 고른 모듈의 목록. 모듈이 하나면 고를 것이 없으므로 줄과 구분선을 두지 않는다
    $body = [Windows.Controls.DockPanel]::new()
    $list = @(Get-WtPart -Parent $script:tab)
    $rows = [Windows.Controls.StackPanel]::new()
    Set-WtStyle $rows 'Part.Rows'
    $line = [Windows.Controls.Border]::new()
    Set-WtStyle $line 'Part.Divider'
    $byId = @{}
    foreach ($p in $list) {
        $row = New-WtPartRow $p.Title $p.Icon
        $row.Tag = $p.Id
        $row.Add_Click({ param($s, $e) if (-not $script:ready -or $script:part.Id -cne $s.Tag) { [void](Select-WtFramePart ([string]$s.Tag) -Remember) } })
        $byId[$p.Id] = $row
        [void]$rows.Children.Add($row)
    }
    foreach ($x in @($rows, $line)) {
        if ($list.Count -lt 2) { $x.Visibility = 'Collapsed' }
        [Windows.Controls.DockPanel]::SetDock($x, 'Top')
        [void]$body.Children.Add($x)
    }
    $listHost = [Windows.Controls.ContentControl]::new()
    $listHost.Focusable = $false
    [void]$body.Children.Add($listHost)
    # 창이 좁아도 접히지 않는다 (메모 목록과 같음). Ctrl+Shift+B는 지금처럼 모듈 화면의 오른쪽 보조 칸이 받는다 (-Independent)
    $left = New-WtSidePanel -Content $body -Side Left -Key 'workflows.listCollapsed' -Title '업무' -Width 240 -Independent
    [Windows.Controls.Grid]::SetColumn($left, 0)
    [void]$grid.Children.Add($left)

    $viewHost = [Windows.Controls.ContentControl]::new()
    $viewHost.Focusable = $false
    [Windows.Controls.Grid]::SetColumn($viewHost, 1)
    [void]$grid.Children.Add($viewHost)

    # 모듈의 화면 단축키(PageKey): 글 칸 · 트리 · 고르기 칸이 먼저 받고 처리하지 않은 키만 모듈로 간다(올라오는 KeyDown).
    # 포커스가 화면 밖(왼쪽 메뉴 등)이면 이 요소로 오지 않고 셸이 탭의 PageKey로 넘긴다
    $grid.Add_KeyDown({
            param($s, $e)
            $key = if ($e.Key -eq 'System') { $e.SystemKey } else { $e.Key }
            if (Invoke-WtFrameKey $key (Get-WtKeyModifiers) $e.OriginalSource) { $e.Handled = $true }
        })
    $script:ui = @{ Root = $grid; Left = $left; RowBox = $rows; Divider = $line; Rows = $byId; ListHost = $listHost; ViewHost = $viewHost }
    $target = if ($OpenArgs.Key) { Find-WtFramePart $OpenArgs.Key }
    $first = $target ?? (Get-WtFrameFirst)
    if ($first) {
        $script:failedNow = -not (Select-WtFramePart $first.Id -NoRefresh -Remember:([bool]$target))
        # 미리 만들기(WarmUp)로 실패했으면 들어오기가 이어지지 않는다. 화면이 쉴 때 풀어서 들어올 때 다시 만들게 한다
        if ($script:failedNow) { [void]$grid.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ $script:failedNow = $false }) }
    } else {
        $card = New-WtCard
        $card.Child = (New-WtEmptyState '업무 모듈이 없습니다.').Root
        $viewHost.Content = $card
    }
    $grid
}

# 탭에 들어올 때마다: 고른 모듈을 갱신한다. 만들지 못했던 모듈은 다음에 들어올 때 다시 만들어 본다
# (화면을 처음 만들다 실패하고 바로 이어서 온 첫 Refresh면 만들지 않는다)
function Update-WtFrameView {
    if ($script:ready) { Update-WtFramePart }
    elseif ($script:failedNow) { $script:failedNow = $false }
    elseif ($script:part) { [void](Select-WtFramePart $script:part.Id) }
}

# 글 칸에 치는 글자 키인지 (보조 키는 Shift뿐). 글 칸은 글자를 KeyDown이 아니라 그 뒤의 글 입력으로 받아서, 여기서 막지 않으면 모듈이 먼저 본다
function Test-WtFrameTyping($Key, $Modifiers, $Focus) {
    if ($Focus -isnot [Windows.Controls.Primitives.TextBoxBase] -and $Focus -isnot [Windows.Controls.PasswordBox]) { return $false }
    if ($Modifiers -band ([Windows.Input.ModifierKeys]::Control -bor [Windows.Input.ModifierKeys]::Alt -bor [Windows.Input.ModifierKeys]::Windows)) { return $false }
    "$Key" -match '^([A-Z]|D\d|NumPad\d|Space|Multiply|Add|Separator|Subtract|Decimal|Divide|Oem.*)$'
}

# 고른 모듈에 키를 넘긴다. 한글 조합 중인 키와 글 칸에 치는 글자는 넘기지 않는다. 처리했으면 $true
function Invoke-WtFrameKey($Key, $Modifiers, $Focus) {
    if (-not $script:ready -or -not $script:part.PageKey -or $Key -eq 'ImeProcessed' -or (Test-WtFrameTyping $Key $Modifiers $Focus)) { return $false }
    try { @(& $script:part.PageKey $Key $Modifiers)[-1] -eq $true }
    catch { Show-WtError $_ "업무 · $($script:part.Title)"; $false }
}

# ---- 항목 열기 (홈 바로 가기 등)
# 항목 키를 맡은 모듈. 바로 가기에는 탭 Id와 키만 남아 있어서 키의 앞 글로 찾는다
function Find-WtFramePart([string]$Key) {
    foreach ($p in @(Get-WtPart -Parent $script:tab)) {
        foreach ($prefix in $p.KeyPrefix) { if ($Key.StartsWith($prefix, [StringComparison]::Ordinal)) { return $p } }
    }
}

function Open-WtFrameItem($OpenArgs) {
    if (-not $script:ui.Count) { return }
    $owner = Find-WtFramePart ([string]$OpenArgs.Key)
    if (-not $owner) { return }
    # 이미 고른 모듈이면 셸이 방금 Refresh했다. 만들지 못했으면 그때 이미 만들어 봤으므로 여기서 또 만들지 않는다
    if ($script:part -and $script:part.Id -ceq $owner.Id) { if (-not $script:ready) { return } }
    elseif (-not (Select-WtFramePart $owner.Id -Remember)) { return }
    if ($owner.OnOpen) { try { [void](& $owner.OnOpen $OpenArgs) } catch { Show-WtError $_ "업무 · $($owner.Title)" } }
}

# 남아 있는지 보다 실패하면 그대로 올린다: 코어가 받아서 이번 표시에서만 빼고 기록은 지우지 않는다
function Test-WtFrameShortcut([string]$Key) {
    $owner = Find-WtFramePart $Key
    if (-not $owner) { return $false }
    if ($owner.Lazy) { [void](Import-WtPart $script:tab $owner.Id) }
    if (-not $owner.ShortcutExists) { return $true }
    @(& $owner.ShortcutExists $Key)[-1] -eq $true
}

# 항목의 지금 이름. 모듈이 주지 않으면 없음(연 때 남긴 이름을 쓴다)
function Get-WtFrameShortcutTitle([string]$Key) {
    $owner = Find-WtFramePart $Key
    if ($owner.Lazy) { [void](Import-WtPart $script:tab $owner.Id) }
    if ($owner -and $owner.ShortcutTitle) { @(& $owner.ShortcutTitle $Key)[-1] }
}

# ---- 저장 · 끝내기. 꺼진 탭이어도 부른다 (셸이 그렇게 부른다)
# 저장했으면 빈 글, 못 했으면 물음에 보일 이름. 모듈이 @{ Saved; Title }을 주면 그 제목(무엇을 저장하지 못했는지)
function Save-WtFramePart($Part) {
    if (-not $Part.SavePending) { return '' }
    $result = $false
    try { $result = @(& $Part.SavePending) | Select-Object -Last 1 } catch { Show-WtError $_ "저장 확인: $($Part.Title)" }
    if ($result -is [hashtable]) { if ($result.Saved) { return '' }; if ($result.Title) { return [string]$result.Title } }
    elseif ($result -ne $false) { return '' }
    [string]$Part.Title
}

# 이미 불러온 모듈만 저장한다. 처음 실패한 모듈을 골라 보이고 그 이름을 셸에 알린다.
function Save-WtFrameParts {
    $failed = @(foreach ($p in @(Get-WtPart -Parent $script:tab -All)) {
        if (!$p.SavePending) { continue }
        $where = Save-WtFramePart $p
        if ($where) { @{ Id = $p.Id; Title = $where } }
    })
    if (-not $failed.Count) { return $true }
    if ($null -eq $script:part -or $script:part.Id -cne $failed[0].Id) { [void](Select-WtFramePart $failed[0].Id -NoSave -All) }
    @{ Saved = $false; Title = $failed[0].Title }
}

# 끝내기 전에 물을 것이 있는 모듈들. 모듈의 함수가 실패하면 알리고 끝내기를 막지 않는다 (셸과 같음)
function Get-WtFrameAsking {
    foreach ($p in @(Get-WtPart -Parent $script:tab -All)) {
        if (-not $p.ConfirmExit) { continue }
        try { if ((@(& $p.ConfirmExit.Pending) | Select-Object -Last 1) -eq $true) { $p } } catch { Show-WtError $_ "끝내기 확인: $($p.Title)" }
    }
}

# 셸이 이 탭을 보인 뒤 부른다. 묻는 모듈을 골라 보인 다음 묻고, 하나라도 취소하면 뒤는 묻지 않는다.
# 셸처럼 저장은 부르지 않는다: 모든 탭에 다 물은 뒤 셸의 저장 단계가 부른다. 탭을 꺼도 화면에 남아 있을 수 있어서 꺼진 탭에서도 고른다
function Confirm-WtFrameExit {
    foreach ($p in @(Get-WtFrameAsking)) {
        if ($null -eq $script:part -or $script:part.Id -cne $p.Id) { [void](Select-WtFramePart $p.Id -NoSave -All) }
        $ok = $true
        try { $ok = (@(& $p.ConfirmExit.Confirm) | Select-Object -Last 1) -ne $false } catch { Show-WtError $_ "끝내기 확인: $($p.Title)" }
        if (-not $ok) { return $false }
    }
    $true
}

function Stop-WtFrameParts {
    foreach ($p in @(Get-WtPart -Parent $script:tab -All)) {
        if ($p.OnExit) { try { [void](& $p.OnExit) } catch { Show-WtError $_ "끝내기 전 정리: $($p.Title)" } }
    }
}

Register-WtAddon -Id $script:tab -Title '업무' -Icon 0xE821 -Group '작업' -Order 60 -WarmUp View `
    -NewView { param($OpenArgs) New-WtFrameView $OpenArgs } `
    -Refresh { param($view) Update-WtFrameView } `
    -OnOpen { param($OpenArgs) Open-WtFrameItem $OpenArgs } `
    -ShortcutExists { param($Key) Test-WtFrameShortcut $Key } `
    -ShortcutTitle { param($Key) Get-WtFrameShortcutTitle $Key } `
    -PageKey { param($Key, $Modifiers) Invoke-WtFrameKey $Key $Modifiers } `
    -SavePending { Save-WtFrameParts } `
    -ConfirmExit @{ Pending = { @(Get-WtFrameAsking).Count -gt 0 }; Confirm = { Confirm-WtFrameExit } } `
    -OnExit { Stop-WtFrameParts }

Export-ModuleMember -Function @()
