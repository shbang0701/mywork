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

Register-WtSettingDefault 'workflows.part' ''   # 마지막으로 고른 모듈
Register-WtSettingDefault 'workflows.listCollapsed' $false   # 왼쪽 카드 접힘

# 모듈의 목록 · 화면 요소. 처음 부를 때 만든다
function Get-WtFrameElements($Part) {
    if ($script:built.ContainsKey($Part.Id)) { return $script:built[$Part.Id] }
    $made = @{}
    foreach ($name in 'List', 'View') {
        $made[$name] = @(& $Part["New$name"] | Where-Object { $_ -is [System.Windows.UIElement] }) | Select-Object -Last 1
        if (-not $made[$name]) { throw "모듈 '$($Part.Id)'이(가) New$name에서 화면 요소를 돌려주지 않았습니다." }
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
    foreach ($id in @($script:ui.Rows.Keys)) { $script:ui.Rows[$id].IsChecked = ($script:part -and $script:part.Id -ceq $id) }
}

<#
모듈을 고른다. 화면을 처음이면 만들고, 이미 있으면 그대로 다시 보인다. 고르고 나서 모듈의 Refresh를 부른다.
  -Remember: 마지막으로 고른 모듈로 남긴다 (사용자가 고른 것)
  -NoRefresh: 화면을 만들기만 한다 (셸이 이어서 Refresh를 부를 때)
#>
function Select-WtFramePart([string]$Id, [switch]$Remember, [switch]$NoRefresh) {
    $next = Get-WtPart -Parent $script:tab -Id $Id
    if (-not $next) { Set-WtFrameRows; return $false }
    # 떠나는 모듈이 마저 저장한다. 실패해도 옮긴다: 화면과 고친 내용은 그대로 남고, 탭을 떠날 때 · 끝낼 때 셸이 묻는다
    if ($script:part -and $script:part.Id -cne $Id) { [void](Save-WtFramePart $script:part) }
    $script:part = $next
    if ($Remember -and (Get-WtSetting 'workflows.part') -cne $Id) { Set-WtSetting 'workflows.part' $Id }
    Set-WtFrameRows
    try { $made = Get-WtFrameElements $next; $script:ready = $true }
    catch { $made = @{ List = $null; View = (New-WtFrameError $next $_.Exception.Message) }; $script:ready = $false }
    if (-not $NoRefresh) { Update-WtFramePart }
    foreach ($name in 'List', 'View') {
        $place = $script:ui["${name}Host"]
        if (-not [object]::ReferenceEquals($place.Content, $made[$name])) { $place.Content = $made[$name] }
    }
    $script:ready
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

# ---- 화면 ---------------------------------------------------------------------------------------

function New-WtFrameView {
    $script:ui = @{}; $script:built = @{}; $script:part = $null; $script:ready = $false
    $grid = [System.Windows.Controls.Grid]::new()
    $c1 = [System.Windows.Controls.ColumnDefinition]::new(); $c1.Width = [System.Windows.GridLength]::Auto   # 공용 보조 칸이 폭(240 · 레일 28)을 정한다
    $c2 = [System.Windows.Controls.ColumnDefinition]::new(); $c2.Width = [System.Windows.GridLength]::new(1, 'Star')
    foreach ($c in @($c1, $c2)) { $grid.ColumnDefinitions.Add($c) }

    # 왼쪽 카드: 모듈 줄 → 구분선 → 고른 모듈의 목록. 모듈이 하나면 고를 것이 없으므로 줄과 구분선을 두지 않는다
    $body = [System.Windows.Controls.DockPanel]::new()
    $list = @(Get-WtPart -Parent $script:tab)
    $rows = [System.Windows.Controls.StackPanel]::new()
    Set-WtStyle $rows 'Part.Rows'
    $line = [System.Windows.Controls.Border]::new()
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
        [System.Windows.Controls.DockPanel]::SetDock($x, 'Top')
        [void]$body.Children.Add($x)
    }
    $listHost = [System.Windows.Controls.ContentControl]::new()
    $listHost.Focusable = $false
    [void]$body.Children.Add($listHost)
    # 창이 좁아도 접히지 않는다 (메모 목록과 같음). Ctrl+Shift+B는 지금처럼 모듈 화면의 오른쪽 보조 칸이 받는다 (-Independent)
    $left = New-WtSidePanel -Content $body -Side Left -Key 'workflows.listCollapsed' -Title '업무' -Width 240 -Independent
    [System.Windows.Controls.Grid]::SetColumn($left, 0)
    [void]$grid.Children.Add($left)

    $viewHost = [System.Windows.Controls.ContentControl]::new()
    $viewHost.Focusable = $false
    [System.Windows.Controls.Grid]::SetColumn($viewHost, 1)
    [void]$grid.Children.Add($viewHost)

    # 모듈의 화면 단축키(PageKey). 포커스가 화면 밖(왼쪽 메뉴 등)이면 셸이 같은 키를 이 요소에 다시 올려 준다
    $grid.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -eq 'ImeProcessed') { return }
            $key = if ($e.Key -eq 'System') { $e.SystemKey } else { $e.Key }
            if (Invoke-WtFrameKey $key (Get-WtKeyModifiers)) { $e.Handled = $true }
        })
    $script:ui = @{ Root = $grid; Left = $left; RowBox = $rows; Divider = $line; Rows = $byId; ListHost = $listHost; ViewHost = $viewHost }
    $first = Get-WtFrameFirst
    if ($first) { [void](Select-WtFramePart $first.Id -NoRefresh) }
    else {
        $card = New-WtCard
        $card.Child = (New-WtEmptyState '업무 모듈이 없습니다.').Root
        $viewHost.Content = $card
    }
    $grid
}

# 탭에 들어올 때마다: 고른 모듈을 갱신한다. 만들지 못했던 모듈은 다시 만들어 본다
function Update-WtFrameView {
    if ($script:ready) { Update-WtFramePart }
    elseif ($script:part) { [void](Select-WtFramePart $script:part.Id) }
}

function Invoke-WtFrameKey($Key, $Modifiers) {
    if (-not $script:ready -or -not $script:part.PageKey) { return $false }
    try { @(& $script:part.PageKey $Key $Modifiers)[-1] -eq $true }
    catch { Show-WtError $_ "업무 · $($script:part.Title)"; $false }
}

# ---- 항목 열기 (홈 바로 가기 등) ------------------------------------------------------------------

# 항목 키를 맡은 모듈. 바로 가기에는 탭 Id와 키만 남아 있어서 키의 앞 글로 찾는다
function Find-WtFramePart([string]$Key) {
    foreach ($p in @(Get-WtPart -Parent $script:tab)) {
        foreach ($prefix in $p.KeyPrefix) { if ($Key.StartsWith($prefix, [StringComparison]::Ordinal)) { return $p } }
    }
}

function Open-WtFrameItem($OpenArgs) {
    $owner = Find-WtFramePart ([string]$OpenArgs.Key)
    if (-not $owner) { return }
    # 이미 고른 모듈이면 셸이 방금 Refresh했다
    $same = $script:ready -and $script:part.Id -ceq $owner.Id
    if (-not $same -and -not (Select-WtFramePart $owner.Id -Remember)) { return }
    if ($owner.OnOpen) { & $owner.OnOpen $OpenArgs }
}

function Test-WtFrameShortcut([string]$Key) {
    $owner = Find-WtFramePart $Key
    if (-not $owner) { return $false }
    if (-not $owner.ShortcutExists) { return $true }
    @(& $owner.ShortcutExists $Key)[-1] -eq $true
}

# ---- 저장 · 끝내기. 꺼진 탭이어도 부른다 (셸이 그렇게 부른다) -----------------------------------------

function Save-WtFramePart($Part) {
    if (-not $Part.SavePending) { return $true }
    try { (@(& $Part.SavePending) | Select-Object -Last 1) -ne $false }
    catch { Show-WtError $_ "저장 확인: $($Part.Title)"; $false }
}

function Save-WtFrameParts {
    $saved = $true
    foreach ($p in @(Get-WtPart -Parent $script:tab -All)) { if (-not (Save-WtFramePart $p)) { $saved = $false } }
    $saved
}

# 끝내기 전에 물을 것이 있는 모듈들. 모듈의 함수가 실패하면 알리고 끝내기를 막지 않는다 (셸과 같음)
function Get-WtFrameAsking {
    foreach ($p in @(Get-WtPart -Parent $script:tab -All)) {
        if (-not $p.ConfirmExit) { continue }
        try { if ((@(& $p.ConfirmExit.Pending) | Select-Object -Last 1) -eq $true) { $p } } catch { Show-WtError $_ "끝내기 확인: $($p.Title)" }
    }
}

# 셸이 이 탭을 보인 뒤 부른다. 묻는 모듈을 골라 보인 다음 묻고, 하나라도 취소하면 뒤는 묻지 않는다
function Confirm-WtFrameExit {
    foreach ($p in @(Get-WtFrameAsking)) {
        if ($script:ui.Count -and ($null -eq $script:part -or $script:part.Id -cne $p.Id)) { [void](Select-WtFramePart $p.Id) }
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
    -NewView { New-WtFrameView } `
    -Refresh { param($view) Update-WtFrameView } `
    -OnOpen { param($OpenArgs) Open-WtFrameItem $OpenArgs } `
    -ShortcutExists { param($Key) Test-WtFrameShortcut $Key } `
    -SavePending { Save-WtFrameParts } `
    -ConfirmExit @{ Pending = { @(Get-WtFrameAsking).Count -gt 0 }; Confirm = { Confirm-WtFrameExit } } `
    -OnExit { Stop-WtFrameParts }

Export-ModuleMember -Function @()
