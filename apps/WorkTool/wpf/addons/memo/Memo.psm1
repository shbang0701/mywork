# 메모 탭: 목록 · 검색 · 열어 둔 메모 탭 · 창 나누기(칸 2개) · 빠른 이동 · 자동 저장 · 새 메모 · 삭제(실행 취소). 메모별 잠금은 다음에 옮긴다.
# 저장소 memo.json (schema 1). 항목:
#   id, title, body, tags[], lock($null=잠기지 않음. 나중에 'dpapi' | 'password'), created, updated
#   tags는 본문의 #태그를 저장할 때 모은 것이다.
# 화면: 왼쪽 목록 카드, 가운데 칸(pane) 1~2개, 오른쪽 목차 카드. 칸마다 탭 줄 · 제목 · 편집기(MemoEditor.psm1). 탭 하나 = 메모 하나.
#   목록은 검색창 + 조건 칩 + 보기 고르기 + 정렬이다. 칩과 검색창의 글을 합친 글 하나를 MemoData.psm1의 Find-WtMemo로 찾는다.
#   목록 클릭은 지금 탭에서, Ctrl+클릭 · 가운데 클릭은 새 탭에서 연다. [[메모 제목]]은 그 메모로(없으면 만든다), #태그는 그 태그 검색으로 간다.
# 설정: memo.mode (예전 보기 값 읽기 호환. edit → live, preview → read)
#       memo.tabs (열린 탭 · 탭마다 보기 · 마지막 보기 · 칸 · 지금 탭 · 나눔 비율)
#       memo.quick (빠른 메모 창: 열어 둔 탭 · 창 크기 · 글자 크기. 아래 「빠른 메모」)
# 단축키(메모 화면 안)는 맨 아래 Register-WtAddon -Shortcuts. 편집 단축키(Ctrl+B · I · K · F 등)는 편집기가 처리한다.

$ErrorActionPreference = 'Stop'

$script:memoStore = $null   # 읽은 원자료/버전. 저장 뒤에는 새 핸들로 바꾼다 (MemoData.psm1).
$script:items = @()
$script:panes = [System.Collections.Generic.List[hashtable]]::new()   # 칸. 칸 = @{ Tabs; Current; Dirty; Loading; Editor; 화면 요소 … }
$script:active = 0           # 포커스가 있는 칸 번호
$script:ratio = 0.5          # 두 칸일 때 왼쪽 칸 비율
$script:closed = [System.Collections.Generic.List[hashtable]]::new()  # 닫은 탭 (Ctrl+Shift+T)
$script:mode = 'live'        # 포커스가 있는 칸의 보기: live · source · read. 보기는 탭마다 기억한다
$script:lastMode = 'live'    # 새 탭에 쓸 마지막 보기. 기존 탭을 고르는 것으로는 바꾸지 않는다
$script:editMode = 'live'    # 읽기에서 새 메모로 돌아갈 편집 보기
$script:restored = $false    # 설정에 남은 탭을 불러왔는지
$script:lastDeleted = $null  # 실행 취소용
$script:ui = @{}
$script:saveTimer = $null
$script:undoTimer = $null
$script:listUpdating = $false
$script:listMenuId = ''
$script:rowCache = @{}
$script:rowGetters = [scriptblock[]]@(
    { if ($null -eq $this.StampValue) { $this.StampValue = Format-WtMemoListTime $this.Updated }; $this.StampValue },
    { if ($null -eq $this.SnippetValue) {
        $text = if ($this.IsSearch) { $this.SnippetSource } else { ($this.SnippetSource -split '\r\n|\r|\n', 2)[0] }
        $this.SnippetValue = Get-WtMarkdownSnippet $text
    }; $this.SnippetValue },
    { if ($this.Snippet) { "$($this.Stamp) · $($this.Snippet)" } else { $this.Stamp } }
)
$script:quickOpen = $false
$script:listRefreshQueued = $false   # 목록 다시 그리기를 예약했는지 (Request-WtMemoListUpdate)
$script:memoIndex = $null    # 검색 색인. 다 만들어지기 전에는 $script:indexBuild가 들고 있다
$script:indexBuild = $null
$script:indexTimer = $null
$script:linkTimer = $null    # 연결 해석을 뒤에서 조금씩 한다
$script:linkFailed = $false
$script:linkWaitMs = 50      # 연결 조건으로 찾을 때 그 자리에서 기다리는 시간. 메모가 적으면 이 안에 끝난다
$script:listWaitLinks = $false   # 연결 해석이 끝나면 목록을 다시 그린다
$script:searchTimer = $null
$script:listChips = [System.Collections.Generic.List[hashtable]]::new()   # 조건 칩 @{ Query; Label }
$script:listView = 'normal'  # normal · pinned · recent · archived · all
$script:listSaved = $null    # 지금 쓰는 저장한 보기
$script:listSavedText = ''   # 그 보기를 불러온 때의 조건 글
$script:listSort = ''        # 비면 기본 정렬
$script:listDir = ''
$script:listResult = $null   # 지금 목록의 결과: @{ Count; Items | Find }
$script:listRows = $null     # 화면에 만든 줄
$script:tocKey = ''
$script:openedStore = $null
$script:openedAt = @{}
$script:shortcutIds = $null   # 바로 가기 확인용 메모 id. memo.json 표식이 같으면 다시 읽지 않는다
$script:shortcutItems = $null # 그 id를 만든 메모들. 지금 제목(Get-WtMemoShortcutTitle)을 처음 물을 때 id → 제목 사전을 만든다
$script:shortcutTitles = $null
$script:shortcutStamp = ''
$script:listPage = 40        # 한 번에 만드는 목록 줄 수

Register-WtSettingDefault 'memo.mode' 'live'
Register-WtSettingDefault 'memo.tabs' $null

# ---- 데이터 (WPF 없이) -------------------------------------------------------------------------

# 존재 확인과 편집 목록이 같은 저장 핸들/준비 결과를 쓴다. 편집용 복사는 목록을 요청할 때만 한다.
function Read-WtMemoStore {
    $script:memoStore = Open-WtMemoStore
    if ($script:memoStore.State -notin 'ok', 'missing') { throw $script:memoStore.Error }
    $prepared = Get-WtStorePreparation 'memo'
    $script:preparedMemo = if ($prepared -and $prepared.Value -and [object]::ReferenceEquals($script:memoStore.Doc, $prepared.Value.Document)) { $prepared.Value } else { $null }
}

function Get-WtMemoItems {
    Read-WtMemoStore
    if ($script:preparedMemo) { $script:preparedMemo.Live; return }
    # 편집용 스칼라 칸을 저장 통로가 보유한 항목과 분리한다. 알려지지 않은 중첩 칸은 수정하지 않는다.
    (Get-WtMemoDetachedItems (Get-WtMemoLiveItems $script:memoStore.Items))
}

function Save-WtMemoItems([object[]]$Items) {
    if (-not $script:memoStore) { $script:memoStore = Open-WtMemoStore }
    $script:memoStore = Save-WtMemoDataItems -Store $script:memoStore -Items @($Items)
}

# 최근 고친 순서
function Get-WtMemoSorted([object[]]$Items) {
    (Get-WtMemoUpdatedOrder $Items)
}

function Format-WtMemoTime([string]$Stamp) {
    $t = [datetime]::MinValue
    if (-not [datetime]::TryParse($Stamp, [ref]$t)) { return $Stamp }
    if ($t.Date -eq [datetime]::Today) { return Format-WtDate $t "'오늘' HH:mm" }
    if ($t.Date -eq [datetime]::Today.AddDays(-1)) { return '어제' }
    Format-WtDate $t "M'/'d"
}

function Format-WtMemoListTime([string]$Stamp) {
    $t = [datetime]::MinValue
    if (-not [datetime]::TryParse($Stamp, [ref]$t)) { return $Stamp }
    if ($t.Date -eq [datetime]::Today) { return Format-WtDate $t 'HH:mm' }
    if ($t.Year -eq [datetime]::Today.Year) { return Format-WtDate $t "M'/'d" }
    Format-WtDate $t "yy'/'M'/'d"
}

function Open-WtMemoRowToolTip($Element) {
    $row = $Element.DataContext
    if (-not $row -or -not $row.PSObject.Properties['SnippetSource']) { return }
    $date = [datetime]::MinValue
    $stamp = if ([datetime]::TryParse([string]$row.Updated, [ref]$date)) { Format-WtDate $date 'yyyy-MM-dd HH:mm' } else { $row.Updated }
    $title = if ([string]$row.Title) { $row.Title } else { '제목 없음' }
    $Element.ToolTip = "$title`n수정일 $stamp`n$($row.Snippet)"
}

function Get-WtMemoStamp([datetime]$When) {
    Get-WtStamp ([DateTimeOffset]::new($When).ToOffset([timespan]::FromHours(9)))
}

function New-WtMemo([datetime]$When = (Get-Date)) {
    $now = Get-WtMemoStamp $When
    [pscustomobject]@{ id = New-WtId; title = ''; body = ''; tags = @(); lock = $null; created = $now; updated = $now }
}

# 본문의 #태그 (중복 없이, 처음 나온 순서)
function Get-WtMemoTags([string]$Body) {
    $seen = [System.Collections.Generic.List[string]]::new()
    $walk = {
        param($list)
        foreach ($x in @($list)) {
            if ($null -eq $x) { continue }
            if ($x.T -eq 'tag' -and -not $seen.Contains($x.Text)) { $seen.Add($x.Text) }
            foreach ($k in 'Inl', 'Title', 'Blocks', 'Items') { if ($x.$k) { & $walk $x.$k } }
            if ($x.Cells) { foreach ($c in $x.Cells) { & $walk $c } }
        }
    }
    & $walk (ConvertTo-WtMarkdownModel $Body).Blocks
    $seen.ToArray()
}

# 메모 하나의 제목 · 본문을 바꾼다. 제목이 비면 저장 시각을 제목으로 쓴다 (예전 WorkTool과 같음).
# 본문도 비었으면 시각을 채우지 않고 빈 메모로 둔다: 빈 메모는 닫힐 때 지운다(Remove-WtMemoIfEmpty)
function Set-WtMemoContent($Memo, [string]$Title, [string]$Body, [datetime]$When = (Get-Date)) {
    $t = $Title.Trim()
    if (-not $t -and $Body.Trim()) { $t = $When.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) }
    $Memo.title = $t
    $Memo.body = $Body
    $Memo | Add-Member -NotePropertyName tags -NotePropertyValue @(Get-WtMemoTags $Body) -Force   # 예전 데이터엔 tags가 없을 수 있다
    Set-WtItemEdited $Memo (Get-WtMemoStamp $When)
    $Memo
}

# 빠른 이동 결과. 띄어 쓴 낱말이 제목에 모두 들어 있으면 위에, 본문까지 합쳐야 들어 있으면 아래에 (각각 최근 고친 순)
function Find-WtMemoQuick([object[]]$Items, [string]$Query, [int]$Limit = 50) {
    (Find-WtMemoQuickData $Items $Query $Limit)
}

# 예전 memo.csv → memo.json. 가져온 개수를 돌려준다.
function Import-WtMemoLegacy([string]$Folder) {
    $rows = Import-WtLegacyCsv $Folder 'memo'
    if ($null -eq $rows) { return $null }
    $items = foreach ($r in $rows) {
        [ordered]@{
            id      = [string]$r.Id
            title   = [string]$r.Title
            body    = [string]$r.Body
            tags    = @()
            lock    = $null
            created = [string]$r.Created
            updated = [string]$r.Updated
        }
    }
    $script:memoStore = Save-WtMemoDataItems -Store (Open-WtMemoStore) -Items @($items) -Extra @{ importedFrom = $Folder }
    @($items).Count
}

# 설정의 모드 값. 예전 값(edit · preview)도 읽는다
function Get-WtMemoModeSetting {
    $lastMode = [string](Get-WtField (Get-WtSetting 'memo.tabs') 'mode')
    if ($lastMode -cin 'live', 'source', 'read') { return $lastMode }
    switch ([string](Get-WtSetting 'memo.mode')) {
        'source' { return 'source' }
        'read' { return 'read' }
        'preview' { return 'read' }
    }
    'live'
}

# ---- 화면: 칸 · 탭 상태 ------------------------------------------------------------------------

function Initialize-WtMemoLookup {
    if ([object]::ReferenceEquals($script:lookupItems, $script:items)) { return }
    $script:lookupItems = $script:items
    $lookup = Get-WtMemoLookupData $script:items
    $script:itemsById = $lookup[0]
    $script:itemsByTitle = $lookup[1]
    $script:memoTitles = $lookup[2]
}

function Get-WtMemoById([string]$Id) { Initialize-WtMemoLookup; $script:itemsById[$Id] }

function Get-WtMemoModifiers { [System.Windows.Input.Keyboard]::Modifiers }

function Get-WtMemoActivePane {
    if (-not $script:panes.Count) { return $null }
    $script:panes[[Math]::Max(0, [Math]::Min($script:active, $script:panes.Count - 1))]
}

function Get-WtMemoPaneOf($Ed) {
    foreach ($p in $script:panes) { if ([object]::ReferenceEquals($p.Editor, $Ed)) { return $p } }
    $null
}

function Get-WtMemoCurrentId {
    $p = Get-WtMemoActivePane
    if ($p -and $p.Current) { [string]$p.Current.Id } else { '' }
}

function Get-WtMemoTitle([string]$Id) {
    $m = Get-WtMemoById $Id
    if (-not $m) { return '(없는 메모)' }
    if ([string]$m.title) { [string]$m.title } else { '제목 없음' }
}

function New-WtMemoTab([string]$Id) {
    @{ Id = $Id; Mode = $script:lastMode; Back = [System.Collections.Generic.List[string]]::new(); Forward = [System.Collections.Generic.List[string]]::new(); State = $null; Button = $null; Text = $null; Style = $null }
}

# 칸의 지금 탭에 편집기 커서 · 스크롤을 기억해 둔다 (탭을 바꾸기 전)
function Save-WtMemoPaneState($Pane) {
    if ($Pane.Current -and (Get-WtMemoById $Pane.Current.Id)) { $Pane.Current.State = @(Get-WtMemoEditorState $Pane.Editor)[-1] }
}

# 열린 탭 · 칸 · 지금 탭 · 나눔 비율을 설정에 남긴다
function Save-WtMemoTabs {
    if (-not $script:restored) { return }
    $value = [ordered]@{
        mode   = $script:lastMode
        panes  = @(foreach ($p in $script:panes) {
                [ordered]@{ tabs = @(foreach ($t in $p.Tabs) { [string]$t.Id }); modes = @(foreach ($t in $p.Tabs) { [string]$t.Mode }); current = [int]$p.Tabs.IndexOf($p.Current) }
            })
        active = [int]$script:active
        ratio  = [Math]::Round([double]$script:ratio, 3)
    }
    try {
        if ($script:items.Count -ge 256) { $null = Invoke-WtQueuedStoreWrite -Action { param($v) Set-WtSetting 'memo.tabs' $v } -ArgumentList (, $value) }
        else { $null = Set-WtSetting 'memo.tabs' $value }
    } catch { }   # 설정을 못 남겨도 메모 쓰기는 막지 않는다
}

function Add-WtMemoUse([string]$Id) {
    $title = Get-WtMemoTitle $Id
    if ($script:items.Count -ge 256) {
        Invoke-WtQueuedStoreWrite -Action { param($id, $name) Add-WtUse -Page 'memo' -Key $id -Title $name -Sub '메모' -Icon 0xE70B } -ArgumentList $Id, $title
    } else { Add-WtUse -Page 'memo' -Key $Id -Title $title -Sub '메모' -Icon 0xE70B }
}

# 저장 상태 표시 (칸마다): saved · dirty · writing · error · ''(숨김)
function Set-WtMemoStatus($Pane, [string]$State, [string]$Detail = '') {
    $s = $Pane.Status
    $m = if ($Pane.Current) { Get-WtMemoById $Pane.Current.Id } else { $null }
    $stamp = if ($State -eq 'saved' -and $m) { [string]$m.updated } else { '' }
    $key = @($State, $Detail, $stamp) -join "`n"
    if ($s.Tag -ceq $key) { return }
    switch ($State) {
        'saved' {
            $s.Content = New-WtButtonContent '저장됨' 0xE73E
            Set-WtResource $s 'Foreground' 'B.Success'
            $s.Visibility = 'Visible'
        }
        'dirty' {
            $s.Content = New-WtButtonContent '저장 안 됨' 0xE70F
            Set-WtResource $s 'Foreground' 'B.SubText'
            $s.Visibility = 'Visible'
        }
        'error' {
            $s.Content = New-WtButtonContent "저장하지 못했습니다. $Detail" 0xE783
            Set-WtResource $s 'Foreground' 'B.Danger'
            $s.Visibility = 'Visible'
        }
        'writing' {
            # 실패가 아니다: 데이터 폴더가 늦게 답해 저장 통로가 이어서 쓰는 중. 파일에 쓰이면 「저장됨」이 된다 (Update-WtMemoSaveStatus)
            $s.Content = New-WtButtonContent '저장하는 중 · 데이터 폴더가 늦게 답합니다' 0xE895
            Set-WtResource $s 'Foreground' 'B.Warn'
            $s.Visibility = 'Visible'
        }
        default { $s.Visibility = 'Collapsed' }
    }
    $s.Tag = $key
}

# 칸에 지금 탭의 메모를 채운다 (없으면 빈 칸 안내). 고친 표시는 지운다: 부르기 전에 저장한다
function Show-WtMemoPane($Pane) {
    $m = if ($Pane.Current) { Get-WtMemoById $Pane.Current.Id } else { $null }
    $Pane.Loading = $true
    try {
        if ($m) {
            $Pane.TitleText.Text = $m.title
            $Pane.TitleBox.Text = $m.title
            Set-WtMemoMeta $Pane $m
            $null = Set-WtMemoEditorText $Pane.Editor ([string]$m.body)
            $null = Set-WtMemoEditorState $Pane.Editor $Pane.Current.State
        } else {
            $Pane.TitleText.Text = ''
            $Pane.TitleBox.Text = ''
            Set-WtMemoMeta $Pane $null
            $null = Set-WtMemoEditorText $Pane.Editor ''
        }
    } finally { $Pane.Loading = $false }
    $Pane.Dirty = $false
    $vis = if ($m) { 'Visible' } else { 'Collapsed' }
    $Pane.Head.Visibility = $vis
    $Pane.Editor.Root.Visibility = $vis
    $Pane.Empty.Visibility = if ($m) { 'Collapsed' } else { 'Visible' }
    $null = Set-WtMemoEditorEnabled $Pane.Editor ([bool]$m)
    $Pane.More.IsEnabled = [bool]$m
    $Pane.More.ToolTip = if ($m) { '메모 정리' } else { '메모를 먼저 여세요' }
    $Pane.EmptyText.Text = if ($script:items.Count) { '열린 메모가 없습니다. 목록에서 고르거나 새로 만드세요.' } else { '메모가 없습니다.' }
    $Pane.EmptyQuick.IsEnabled = [bool]$script:items.Count
    $Pane.EmptyQuick.ToolTip = if ($script:items.Count) { '빠른 이동 (Ctrl+O)' } else { '메모가 없습니다' }
    Update-WtMemoPaneMode $Pane
    if ($m) { $look = Get-WtMemoSaveLook; Set-WtMemoStatus $Pane $look[0] $look[1] } else { Set-WtMemoStatus $Pane '' }
    if ([object]::ReferenceEquals($Pane, (Get-WtMemoActivePane))) { Update-WtMemoToc }
}

# 저장한 뒤 칸의 제목 · 날짜를 고치고, 다른 칸에서 저장해 글이 달라졌으면 다시 불러온다 (커서 · 스크롤 유지)
function Update-WtMemoPaneContent($Pane) {
    $m = Get-WtMemoById $Pane.Current.Id
    if (-not $m) { return }
    $Pane.Loading = $true
    try {
        $Pane.TitleText.Text = $m.title
        if (-not $Pane.TitleBox.IsKeyboardFocused -and $Pane.TitleBox.Text -cne $m.title) { $Pane.TitleBox.Text = $m.title }
        Set-WtMemoMeta $Pane $m
        if ((Get-WtMemoEditorText $Pane.Editor) -cne [string]$m.body) {
            $state = Get-WtMemoEditorState $Pane.Editor
            $null = Set-WtMemoEditorText $Pane.Editor ([string]$m.body)
            $null = Set-WtMemoEditorState $Pane.Editor $state
        }
    } finally { $Pane.Loading = $false }
}

# 태그 · 수정일. 칸이 좁으면 …로 줄이고, 생성일은 툴팁에 둔다
function Set-WtMemoMeta($Pane, $Memo) {
    $Pane.Meta.Text = if ($Memo) { "수정일 $(Format-WtMemoTime $Memo.updated)" } else { '' }
    $Pane.Meta.ToolTip = if ($Memo) { "생성일 $($Memo.created)`n수정일 $($Memo.updated)" } else { $null }
    $Pane.Tags.Children.Clear()
    foreach ($tag in @(if ($Memo) { $Memo.tags })) {
        if (-not $tag) { continue }
        $b = [System.Windows.Controls.Button]::new()
        Set-WtStyle $b 'Memo.Tag'
        $b.Content = "#$tag"; $b.Tag = [string]$tag; $b.ToolTip = '이 태그로 찾기'
        $b.Add_Click({ param($s, $e) Set-WtMemoSearch "#$($s.Tag)" })
        [void]$Pane.Tags.Children.Add($b)
    }
}

function Update-WtMemoPaneMode($Pane) {
    $mode = if ($Pane.Current -and $Pane.Current.Mode) { [string]$Pane.Current.Mode } else { $script:mode }
    $null = Set-WtMemoEditorMode $Pane.Editor $mode
    $read = $mode -eq 'read'
    $Pane.TitleBox.Visibility = if ($read) { 'Collapsed' } else { 'Visible' }
    $Pane.TitleText.Visibility = if ($read) { 'Visible' } else { 'Collapsed' }
    $look = @{ live = @(0xE70F, '편집 보기 (Ctrl+E)'); source = @(0xE943, '원문 보기 (Ctrl+E)'); read = @(0xE736, '읽기 보기 (Ctrl+E)') }[$mode]
    $Pane.ViewButton.Content = New-WtIcon $look[0]
    $Pane.ViewButton.ToolTip = $look[1]
    [System.Windows.Automation.AutomationProperties]::SetName($Pane.ViewButton, $look[1])
    if ([object]::ReferenceEquals($Pane, (Get-WtMemoActivePane))) { $script:mode = $mode }
}

# 칸 폭에 맞춰 글 좌우 여백을 정한다. 글은 가운데 최대 680, 좁으면 44, 두 칸으로 아주 좁으면 20
function Update-WtMemoPaneSide($Pane, [double]$Width) {
    $side = if ($Width -lt 480) { 20 } else { [Math]::Floor([Math]::Max(44, ($Width - 680) / 2)) }
    $Pane.Head.Margin = [System.Windows.Thickness]::new($side, 16, $side, 8)
    $null = Set-WtMemoEditorSide $Pane.Editor $side
}

# ---- 탭 줄 ------------------------------------------------------------------------------------

function New-WtMemoTabButton($Pane, $Tab) {
    $b = [System.Windows.Controls.Button]::new()
    Set-WtStyle $b 'Memo.Tab'
    $b.Tag = @{ Pane = $Pane; Tab = $Tab }
    $row = [System.Windows.Controls.DockPanel]::new()
    $x = [System.Windows.Controls.Button]::new()
    Set-WtStyle $x 'Memo.TabClose'
    $glyph = New-WtIcon 0xE711
    Set-WtResource $glyph 'FontSize' 'F.Small'
    $x.Content = $glyph
    $x.ToolTip = '닫기 (Ctrl+W)'
    $x.Tag = $b.Tag
    $x.Add_Click({ param($s, $e) [void](Close-WtMemoTab $s.Tag.Pane $s.Tag.Tab); $e.Handled = $true })
    [System.Windows.Controls.DockPanel]::SetDock($x, 'Right')
    [void]$row.Children.Add($x)
    $text = [System.Windows.Controls.TextBlock]::new()
    Set-WtStyle $text 'Memo.TabText'
    [void]$row.Children.Add($text)
    $b.Content = $row
    $b.Add_Click({ param($s, $e) [void](Select-WtMemoTab $s.Tag.Pane $s.Tag.Tab) })
    # 가운데 클릭으로 닫기
    $b.Add_PreviewMouseDown({
            param($s, $e)
            if ($e.ChangedButton -eq [System.Windows.Input.MouseButton]::Middle) { [void](Close-WtMemoTab $s.Tag.Pane $s.Tag.Tab); $e.Handled = $true }
        })
    # 우클릭 메뉴: 닫기 · 다른 탭 닫기 · 오른쪽에 나눠 열기(나눴으면 다른 칸으로 옮기기)
    $menu = New-WtHomePinContextMenu
    $menu.Tag = $b.Tag
    foreach ($spec in @(@('close', '닫기', 'Ctrl+W'), @('others', '다른 탭 닫기', ''), @('side', '오른쪽에 나눠 열기', 'Ctrl+\'))) {
        $mi = [System.Windows.Controls.MenuItem]::new()
        $mi.Header = $spec[1]
        $mi.InputGestureText = $spec[2]
        $mi.Tag = $spec[0]
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($mi, $true)
        $mi.Add_Click({ param($s, $e) Invoke-WtMemoTabMenu $s.Parent.Tag.Pane $s.Parent.Tag.Tab ([string]$s.Tag) })
        [void]$menu.Items.Add($mi)
    }
    $b.ContextMenu = $menu
    $b.Add_ContextMenuOpening({
            param($s, $e)
            $items = $s.ContextMenu.Items
            $items[1].IsEnabled = $s.Tag.Pane.Tabs.Count -gt 1
            $items[1].ToolTip = if ($items[1].IsEnabled) { $null } else { '다른 탭이 없습니다' }
            $items[2].Header = if ($script:panes.Count -gt 1) { '다른 칸으로 옮기기' } else { '오른쪽에 나눠 열기' }
            $items[2].InputGestureText = if ($script:panes.Count -gt 1) { '' } else { 'Ctrl+\' }
        })
    $Tab.Button = $b
    $Tab.Text = $text
    $Tab.Close = $x
    $Tab.Style = 'Memo.Tab'
    $Tab.NaturalKey = ''
    $b
}

function Invoke-WtMemoTabMenu($Pane, $Tab, [string]$Action) {
    switch ($Action) {
        'close' { [void](Close-WtMemoTab $Pane $Tab) }
        'others' {
            if (-not (Select-WtMemoTab $Pane $Tab)) { return }
            foreach ($t in @($Pane.Tabs)) { if (-not [object]::ReferenceEquals($t, $Tab)) { [void](Close-WtMemoTab $Pane $t) } }
        }
        'side' {
            if ($script:panes.Count -gt 1) { [void](Move-WtMemoTab $Pane $Tab) }
            else { [void](Open-WtMemo $Tab.Id 'side' $Pane) }
        }
    }
}

# 칸의 탭 줄을 탭 목록대로 다시 만든다 (탭을 열고 닫을 때)
function Update-WtMemoTabStrip($Pane) {
    $Pane.Strip.Children.Clear()
    foreach ($t in $Pane.Tabs) { [void]$Pane.Strip.Children.Add((New-WtMemoTabButton $Pane $t)) }
    Update-WtMemoTabTexts
    Update-WtMemoTabFit $Pane
    Update-WtMemoTabStyles
}

function Update-WtMemoTabTexts {
    foreach ($p in $script:panes) {
        $changed = $false
        foreach ($t in $p.Tabs) {
            if (-not $t.Text) { continue }
            $title = Get-WtMemoTitle $t.Id
            if ($t.Text.Text -cne $title) { $t.Text.Text = $title; $t.Button.ToolTip = $title; $changed = $true }
        }
        if ($changed) { Update-WtMemoTabFit $p }
    }
}

# 탭 줄의 탭 폭 상한. Windows 탭(TabView)처럼 다 들어가면 최대 폭(글자 폭대로), 모자라면 좁은 탭은 두고
# 넓은 탭부터 같은 폭으로 줄인다(최소 폭까지). 최소 폭으로도 넘치면 -1: 최소 폭으로 두고 가로로 스크롤한다.
# $Natural: 줄이지 않은 탭 폭 · $Room: 탭이 쓸 수 있는 폭 · $Gap: 탭마다 오른쪽에 붙는 간격
function Get-WtMemoTabCap([double[]]$Natural, [double]$Room, [double]$Gap, [double]$Min, [double]$Max) {
    $n = $Natural.Count
    if (-not $n) { return $Max }
    $free = $Room - $Gap * $n
    # 창 크기를 끄는 동안 자주 불리므로 파이프라인 없이 정렬한다
    $sorted = [double[]]::new($n)
    $sum = 0.0
    for ($k = 0; $k -lt $n; $k++) { $sorted[$k] = [Math]::Min($Max, [Math]::Max($Min, $Natural[$k])); $sum += $sorted[$k] }
    [Array]::Sort($sorted)
    if ($sum -le $free) { return $Max }
    if ($Min * $n -gt $free) { return -1 }
    $fixed = 0.0
    for ($k = 0; $k -lt $n; $k++) {
        $cap = ($free - $fixed) / ($n - $k)
        if ($cap -le $sorted[$k]) { return [Math]::Max($Min, [Math]::Floor($cap)) }
        $fixed += $sorted[$k]
    }
    $Max
}

# 줄이지 않았을 때의 탭 폭: 제목 글자 폭 + 탭 좌우 여백 + 닫기 영역 (최소 · 최대 폭은 Get-WtMemoTabCap이 맞춘다).
# 제목 · 글꼴 · 화면 배율이 그대로면 다시 재지 않는다. 모양을 아직 못 받았으면 NaN
function Get-WtMemoTabNatural($Tab) {
    $t = $Tab.Text; $b = $Tab.Button
    $dpi = [System.Windows.Media.VisualTreeHelper]::GetDpi($t).PixelsPerDip
    $key = "$($t.Text)`n$($t.FontFamily)`n$($t.FontSize)`n$($t.FontWeight)`n$dpi`n$($b.Padding)`n$($Tab.Close.Width)"
    if ($Tab.NaturalKey -cne $key) {
        $face = [System.Windows.Media.Typeface]::new($t.FontFamily, $t.FontStyle, $t.FontWeight, $t.FontStretch)
        $ft = [System.Windows.Media.FormattedText]::new($t.Text, [System.Globalization.CultureInfo]::CurrentUICulture,
            [System.Windows.FlowDirection]::LeftToRight, $face, $t.FontSize, $t.Foreground, $dpi)
        $Tab.Natural = [Math]::Ceiling($ft.WidthIncludingTrailingWhitespace) + $b.Padding.Left + $b.Padding.Right + $Tab.Close.Width
        $Tab.NaturalKey = $key
    }
    [double]$Tab.Natural
}

# 탭 줄 폭 맞추기. 칸 폭 · 탭 수 · 제목이 바뀔 때 부른다(탭 줄 크기가 바뀌어도 다시 온다).
# 다 들어가면 글자 폭대로, 모자라면 넓은 탭부터 최소 폭까지 줄이고(넘친 제목은 말줄임, 전체는 툴팁),
# 최소 폭으로도 넘치면 양 끝 ‹ › 단추를 보이고 가로로 스크롤한다. 보기 · More 단추는 스크롤 밖 오른쪽 끝이라 늘 보인다
function Update-WtMemoTabFit($Pane) {
    $grid = $Pane.BarGrid
    if (-not $grid -or $grid.ActualWidth -le 0) { return }
    $min = $grid.TryFindResource('F.MemoTab.MinWidth'); $max = $grid.TryFindResource('F.MemoTab.MaxWidth')
    if ($null -eq $min -or $null -eq $max) { return }
    $tools = $Pane.BarTools
    $room = $grid.ActualWidth - $tools.ActualWidth - $tools.Margin.Left - $tools.Margin.Right
    $natural = [System.Collections.Generic.List[double]]::new()
    $gap = 0.0
    foreach ($t in $Pane.Tabs) {
        if (-not $t.Button) { continue }
        $w = Get-WtMemoTabNatural $t
        if ([double]::IsNaN($w)) { return }   # 아직 모양을 못 받았다. 배치되면 탭 줄 크기가 바뀌어 다시 온다
        $natural.Add($w)
        $gap = $t.Button.Margin.Left + $t.Button.Margin.Right
    }
    $cap = Get-WtMemoTabCap $natural.ToArray() $room $gap ([double]$min) ([double]$max)
    $overflow = $cap -lt 0
    if ($overflow) { $cap = [double]$min }
    $i = 0
    foreach ($t in $Pane.Tabs) {
        if (-not $t.Button) { continue }
        # 제목이 상한보다 긴 탭은 모두 상한 폭(말줄임), 나머지는 글자 폭대로 둔다
        $width = if ($natural[$i] -gt $cap) { $cap } else { [double]::NaN }
        $i++
        if ($t.Button.MaxWidth -ne $cap) { $t.Button.MaxWidth = $cap }
        if (-not $t.Button.Width.Equals($width)) { $t.Button.Width = $width }
    }
    $vis = if ($overflow) { 'Visible' } else { 'Collapsed' }
    foreach ($b in $Pane.ScrollLeft, $Pane.ScrollRight) { if ($b.Visibility -ne $vis) { $b.Visibility = $vis } }
    Update-WtMemoTabScrollButtons $Pane
    Show-WtMemoCurrentTab $Pane
}

# ‹ › 단추: 끝에 닿은 쪽은 끄고 이유를 툴팁에 둔다
function Update-WtMemoTabScrollButtons($Pane) {
    $sv = $Pane.Scroll
    $canLeft = $sv.HorizontalOffset -gt 0.5
    $canRight = $sv.HorizontalOffset -lt $sv.ScrollableWidth - 0.5
    foreach ($spec in @(@($Pane.ScrollLeft, $canLeft, '왼쪽 탭 보기', '더 왼쪽에 탭이 없습니다'), @($Pane.ScrollRight, $canRight, '오른쪽 탭 보기', '더 오른쪽에 탭이 없습니다'))) {
        $b = $spec[0]
        if ($b.IsEnabled -ne $spec[1]) { $b.IsEnabled = $spec[1] }
        $tip = if ($spec[1]) { $spec[2] } else { $spec[3] }
        if ($b.ToolTip -cne $tip) { $b.ToolTip = $tip }
    }
}

# ‹ › 한 번에 탭 하나: 가려진 다음 탭이 다 보이게(그 탭 끝을 보이는 영역 끝에 맞춰) 옮긴다
function Move-WtMemoTabScroll($Pane, [int]$Step) {
    $sv = $Pane.Scroll
    $from = $sv.HorizontalOffset; $view = $sv.ViewportWidth
    $to = if ($Step -gt 0) { $sv.ScrollableWidth } else { 0 }
    $tabs = @($Pane.Tabs | Where-Object { $_.Button })
    if ($Step -lt 0) { [array]::Reverse($tabs) }
    foreach ($t in $tabs) {
        $x = $t.Button.TransformToAncestor($Pane.Strip).Transform([System.Windows.Point]::new(0, 0)).X
        if ($Step -gt 0) {
            $end = $x + $t.Button.ActualWidth
            if ($end -gt $from + $view + 0.5) { $to = $end - $view; break }
        } elseif ($x -lt $from - 0.5) { $to = $x; break }
    }
    $sv.ScrollToHorizontalOffset([Math]::Max(0, [Math]::Min($sv.ScrollableWidth, $to)))
}

# 지금 탭이 탭 줄의 보이는 영역 안에 오게 스크롤한다. 스크롤 보기가 배치를 마친 뒤 실제 자리로 맞춘다
function Show-WtMemoCurrentTab($Pane) {
    if ($Pane.Current -and $Pane.Current.Button) { $Pane.Current.Button.BringIntoView() }
}

# 탭 줄 양 끝의 스크롤 단추. $Step -1 = 왼쪽(‹) · 1 = 오른쪽(›). 탭이 최소 폭으로도 넘칠 때만 보인다
function New-WtMemoTabScrollButton($Pane, [int]$Step) {
    $b = [System.Windows.Controls.Button]::new()
    Set-WtStyle $b $(if ($Step -lt 0) { 'Memo.TabScroll' } else { 'Memo.TabScroll.End' })
    $b.Content = [string][char]$(if ($Step -lt 0) { 0xE76B } else { 0xE76C })
    $b.Tag = @{ Pane = $Pane; Step = $Step }
    $b.Visibility = 'Collapsed'
    [System.Windows.Automation.AutomationProperties]::SetName($b, $(if ($Step -lt 0) { '왼쪽 탭 보기' } else { '오른쪽 탭 보기' }))
    $b.Add_Click({ param($s, $e) Move-WtMemoTabScroll $s.Tag.Pane $s.Tag.Step })
    $b
}

# 선택된 탭 표시: 포커스가 있는 칸의 지금 탭만 강조색, 다른 칸의 지금 탭은 덜 강조
function Update-WtMemoTabStyles {
    for ($i = 0; $i -lt $script:panes.Count; $i++) {
        $p = $script:panes[$i]
        foreach ($t in $p.Tabs) {
            if (-not $t.Button) { continue }
            $style = if (-not [object]::ReferenceEquals($t, $p.Current)) { 'Memo.Tab' } elseif ($i -eq $script:active) { 'Memo.Tab.Current' } else { 'Memo.Tab.Selected' }
            if ($t.Style -cne $style) { Set-WtStyle $t.Button $style; $t.Style = $style }
        }
        Show-WtMemoCurrentTab $p
    }
}

# ---- 칸 만들기 · 나누기 -----------------------------------------------------------------------

function New-WtMemoPane {
    $pane = @{ Tabs = [System.Collections.Generic.List[hashtable]]::new(); Current = $null; Dirty = $false; Loading = $false }
    $card = [System.Windows.Controls.Border]::new()
    Set-WtStyle $card 'Memo.Pane'
    $card.Tag = $pane
    $card.Add_PreviewMouseDown({ param($s, $e) Set-WtMemoActivePane $s.Tag })
    $card.Add_GotKeyboardFocus({ param($s, $e) Set-WtMemoActivePane $s.Tag })
    # 셸은 화면을 붙이기 전에 새로 고친다. 그때 다시 만든 탭은 모양을 못 받아 폭을 못 재므로, 붙은 뒤 탭 줄을 다시 맞춘다
    $card.Add_Loaded({ param($s, $e) Update-WtMemoTabFit $s.Tag })
    $dock = [System.Windows.Controls.DockPanel]::new()

    # 탭 줄: ‹ · 탭(넘치면 가로 스크롤, 마우스 휠로도) · › · 보기 · More. 폭 맞추기는 Update-WtMemoTabFit
    $bar = [System.Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Memo.TabBar'
    $barGrid = [System.Windows.Controls.Grid]::new()
    foreach ($star in $false, $true, $false, $false) {
        $col = [System.Windows.Controls.ColumnDefinition]::new()
        $col.Width = if ($star) { [System.Windows.GridLength]::new(1, 'Star') } else { [System.Windows.GridLength]::Auto }
        $barGrid.ColumnDefinitions.Add($col)
    }
    $barGrid.Tag = $pane
    $barGrid.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoTabFit $s.Tag } })
    $scrollLeft = New-WtMemoTabScrollButton $pane -1
    [void]$barGrid.Children.Add($scrollLeft)
    $scroll = [System.Windows.Controls.ScrollViewer]::new()
    $scroll.HorizontalScrollBarVisibility = 'Hidden'
    $scroll.VerticalScrollBarVisibility = 'Disabled'
    $scroll.Focusable = $false
    $scroll.Tag = $pane
    $scroll.Add_PreviewMouseWheel({ param($s, $e) $s.ScrollToHorizontalOffset($s.HorizontalOffset - $e.Delta); $e.Handled = $true })
    $scroll.Add_ScrollChanged({ param($s, $e) Update-WtMemoTabScrollButtons $s.Tag; $e.Handled = $true })
    $strip = [System.Windows.Controls.StackPanel]::new()
    Set-WtStyle $strip 'Memo.TabStrip'
    $strip.Tag = $pane
    # 탭을 열고 닫거나 제목 · 글자 크기 설정이 바뀌어 탭 줄 크기가 바뀌면 다시 맞춘다 (모양을 받은 뒤라 글자 폭을 잴 수 있다)
    $strip.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoTabFit $s.Tag } })
    $scroll.Content = $strip
    [System.Windows.Controls.Grid]::SetColumn($scroll, 1)
    [void]$barGrid.Children.Add($scroll)
    $scrollRight = New-WtMemoTabScrollButton $pane 1
    [System.Windows.Controls.Grid]::SetColumn($scrollRight, 2)
    [void]$barGrid.Children.Add($scrollRight)
    $viewButton = New-WtButton '' -Kind Icon -Icon 0xE70F -ToolTip '편집 보기 (Ctrl+E)'
    $viewButton.Tag = $pane
    $viewButton.Add_Click({ param($s, $e) Set-WtMemoActivePane $s.Tag; Switch-WtMemoView })
    $more = New-WtButton '' -Kind Icon -Icon 0xE712 -ToolTip '메모 정리'
    $more.Tag = $pane
    $more.ContextMenu = New-WtHomePinContextMenu
    $more.Add_Click({
            param($s, $e)
            $p = $s.Tag
            Set-WtMemoActivePane $p
            if (-not $p.Current) { return }
            Set-WtMemoActionItems $s.ContextMenu $p.Current.Id $p
            $s.ContextMenu.PlacementTarget = $s; $s.ContextMenu.Placement = 'Bottom'; $s.ContextMenu.IsOpen = $true
        })
    $barTools = New-WtStack Horizontal 4   # 보기와 More 사이 4 (디자인 3판 8절 메모)
    [void](Add-WtChild $barTools $viewButton)
    [void](Add-WtChild $barTools $more)
    [System.Windows.Controls.Grid]::SetColumn($barTools, 3)
    [void]$barGrid.Children.Add($barTools)
    $bar.Child = $barGrid
    [System.Windows.Controls.DockPanel]::SetDock($bar, 'Top')
    [void]$dock.Children.Add($bar)

    # 아래: 실행 취소 자리. 지운 뒤에만 보인다
    $undoHost = [System.Windows.Controls.ContentControl]::new()
    $undoHost.Focusable = $false
    $undoHost.Margin = [System.Windows.Thickness]::new(20, 8, 20, 8)
    [System.Windows.Controls.DockPanel]::SetDock($undoHost, 'Bottom')
    [void]$dock.Children.Add($undoHost)

    # 머리: 제목(편집이면 입력칸, 읽기면 글자) · 태그 · 수정일 · 저장 상태
    $head = New-WtStack Vertical 4
    $titleText = New-WtText '' 'T.H2'
    Set-WtResource $titleText 'FontSize' 'F.Memo.H1'
    $titleBox = [System.Windows.Controls.TextBox]::new()
    Set-WtStyle $titleBox 'Input.Title'
    $titleBox.ToolTip = '제목 (비우면 저장 시각)'
    $titleBox.Tag = $pane
    $titleBox.Add_TextChanged({ param($s, $e) Set-WtMemoDirty $s.Tag })
    $titleBox.Add_LostKeyboardFocus({ [void](Save-WtMemoNow) })
    # 제목에서 Enter: 본문 첫 줄로 간다(제목은 한 줄이다, 11-22 실사용 「헤맨 곳」). 포커스가 나가며 제목을 저장한다
    $titleBox.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -ne [System.Windows.Input.Key]::Return -or (Get-WtMemoModifiers) -ne [System.Windows.Input.ModifierKeys]::None) { return }
            $p = $s.Tag
            if (-not $p.Current) { return }
            $e.Handled = $true
            $null = Set-WtMemoEditorState $p.Editor @{ Line = 0; Col = 0; Scroll = 0 }
            $null = Set-WtMemoEditorFocus $p.Editor
        })
    $metaRow = [System.Windows.Controls.DockPanel]::new()
    $status = [System.Windows.Controls.Label]::new()
    Set-WtResource $status 'FontFamily' 'Font.UI'
    Set-WtResource $status 'FontSize' 'F.Small'
    $status.Padding = [System.Windows.Thickness]::new(0)
    $status.Margin = [System.Windows.Thickness]::new(12, 0, 0, 0)
    $status.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($status, 'Right')
    [void]$metaRow.Children.Add($status)
    $tags = New-WtStack Horizontal
    $tags.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($tags, 'Left')
    [void]$metaRow.Children.Add($tags)
    $meta = New-WtText '' 'T.Sub'
    $meta.VerticalAlignment = 'Center'
    $meta.TextWrapping = 'NoWrap'
    $meta.TextTrimming = 'CharacterEllipsis'
    [void]$metaRow.Children.Add($meta)
    [void](Add-WtChild $head $titleText)
    [void](Add-WtChild $head $titleBox)
    [void](Add-WtChild $head $metaRow)
    [System.Windows.Controls.DockPanel]::SetDock($head, 'Top')

    # 본문: 편집기 + 탭이 없을 때 안내. 머리와 함께 칸 폭을 따라 여백을 맞춘다
    $center = [System.Windows.Controls.DockPanel]::new()
    $center.Tag = $pane
    $center.Add_SizeChanged({ param($s, $e) Update-WtMemoPaneSide $s.Tag $e.NewSize.Width })
    [void]$center.Children.Add($head)
    $body = [System.Windows.Controls.Grid]::new()
    $ed = New-WtMemoEditor -OnChanged { param($ed) $p = Get-WtMemoPaneOf $ed; if ($p) { Set-WtMemoDirty $p } } `
        -OnLeave { param($ed) [void](Save-WtMemoNow) } `
        -OnLink { param($ed, $link, $how) Invoke-WtMemoLink $ed $link $how } `
        -OnTitles { param($ed, $prefix) Get-WtMemoTitles }
    [void]$body.Children.Add($ed.Root)
    $emptyAdd = New-WtButton '새 메모' -Icon 0xE710 -ToolTip '새 메모 (Ctrl+N)'
    $emptyAdd.Tag = $pane
    $emptyAdd.Add_Click({ param($s, $e) Set-WtMemoActivePane $s.Tag; [void](Add-WtMemo -Edit) })
    $emptyQuick = New-WtButton '빠른 이동' -Icon 0xE721
    $emptyQuick.Tag = $pane
    $emptyQuick.Add_Click({ param($s, $e) Set-WtMemoActivePane $s.Tag; Open-WtMemoQuick })
    [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($emptyQuick, $true)
    $empty = New-WtEmptyState -Buttons $emptyAdd, $emptyQuick
    [void]$body.Children.Add($empty.Root)
    [void]$center.Children.Add($body)
    [void]$dock.Children.Add($center)
    $card.Child = $dock

    $pane.Root = $card; $pane.Strip = $strip; $pane.Scroll = $scroll; $pane.Head = $head
    $pane.BarGrid = $barGrid; $pane.BarTools = $barTools; $pane.ScrollLeft = $scrollLeft; $pane.ScrollRight = $scrollRight
    $pane.TitleText = $titleText; $pane.TitleBox = $titleBox; $pane.Meta = $meta; $pane.Tags = $tags; $pane.Status = $status
    $pane.Editor = $ed; $pane.Empty = $empty.Root; $pane.EmptyText = $empty.Text; $pane.EmptyQuick = $emptyQuick
    $pane.ViewButton = $viewButton; $pane.More = $more; $pane.UndoHost = $undoHost
    Update-WtMemoPaneSide $pane 0
    $pane
}

# 칸을 하나 더한다 (오른쪽). 더한 칸은 $script:panes의 마지막
function Add-WtMemoPane {
    $pane = @(New-WtMemoPane | Where-Object { $_ -is [hashtable] })[-1]
    $script:panes.Add($pane)
    [void]$script:ui.PaneGrid.Children.Add($pane.Root)
    $null = Update-WtMemoSplit
    $null = Show-WtMemoPane $pane
}

function Get-WtMemoLastPane { $script:panes[$script:panes.Count - 1] }

# 칸을 뺀다 (탭이 없어진 칸). 실행 취소 막대가 거기 있었으면 남은 칸으로 옮긴다
function Remove-WtMemoPaneAt([int]$Index) {
    $pane = $script:panes[$Index]
    $script:panes.RemoveAt($Index)
    $script:ui.PaneGrid.Children.Remove($pane.Root)
    if ($pane.UndoHost.Content) {
        $bar = $pane.UndoHost.Content
        $pane.UndoHost.Content = $null
        $script:panes[0].UndoHost.Content = $bar
    }
    if ($script:active -ge $Index -and $script:active -gt 0) { $script:active-- }
    Update-WtMemoSplit
}

# 두 칸 중 빈 칸을 정리한다: 둘째 칸이 비면 나눔을 풀고, 첫 칸이 비고 둘째 칸에 탭이 있으면 하나로 합친다
function Update-WtMemoPaneLayout {
    if ($script:panes.Count -lt 2) { return }
    if (-not $script:panes[1].Tabs.Count) { Remove-WtMemoPaneAt 1 }
    elseif (-not $script:panes[0].Tabs.Count) { Remove-WtMemoPaneAt 0 }
}

function Update-WtMemoSplit {
    $u = $script:ui
    $split = $script:panes.Count -gt 1
    $r = [Math]::Max(0.2, [Math]::Min(0.8, [double]$script:ratio))
    $u.PaneCol0.Width = [System.Windows.GridLength]::new($(if ($split) { $r } else { 1 }), 'Star')
    $u.PaneCol1.Width = [System.Windows.GridLength]::new($(if ($split) { 8 } else { 0 }))
    $u.PaneCol2.Width = if ($split) { [System.Windows.GridLength]::new(1 - $r, 'Star') } else { [System.Windows.GridLength]::new(0) }
    $u.PaneCol0.MinWidth = if ($split) { 280 } else { 0 }
    $u.PaneCol2.MinWidth = if ($split) { 280 } else { 0 }
    $u.Splitter.Visibility = if ($split) { 'Visible' } else { 'Collapsed' }
    for ($i = 0; $i -lt $script:panes.Count; $i++) { [System.Windows.Controls.Grid]::SetColumn($script:panes[$i].Root, $i * 2) }
    Update-WtMemoTabStyles
}

function Set-WtMemoActivePane($Pane) {
    $i = $script:panes.IndexOf($Pane)
    if ($i -lt 0 -or $i -eq $script:active) { return }
    $script:active = $i
    if ($Pane.Current -and $Pane.Current.Mode) { $script:mode = [string]$Pane.Current.Mode }
    Update-WtMemoTabStyles
    Sync-WtMemoListSelection
    Update-WtMemoToc
    Save-WtMemoTabs
}

# 다른 칸. 나누지 않았으면 -Create일 때 오른쪽 칸을 만든다
function Get-WtMemoOtherPane($Pane, [switch]$Create) {
    if ($script:panes.Count -lt 2) {
        if (-not $Create) { return $null }
        Add-WtMemoPane
        return Get-WtMemoLastPane
    }
    if ([object]::ReferenceEquals($script:panes[0], $Pane)) { $script:panes[1] } else { $script:panes[0] }
}

# ---- 탭 열기 · 닫기 · 옮기기 ------------------------------------------------------------------

# 메모를 연다. $How: here(지금 탭 · 그 칸에 이미 열려 있으면 그 탭) · tab(새 탭) · side(다른 칸, 나누지 않았으면 나눔)
# -History: 링크 · 빠른 이동으로 갈 때만. 지금 탭의 뒤로 기록에 쌓는다 (목록 클릭은 쌓지 않음)
function Open-WtMemo([string]$Id, [string]$How = 'here', $Pane, [switch]$History) {
    if (-not (Get-WtMemoById $Id)) { return $false }
    if (-not $Pane) { $Pane = Get-WtMemoActivePane }
    if (-not (Save-WtMemoNow)) { return $false }
    if ($How -eq 'side') { $Pane = Get-WtMemoOtherPane $Pane -Create }
    $existing = $Pane.Tabs | Where-Object { $_.Id -eq $Id } | Select-Object -First 1
    if ($existing) { return Select-WtMemoTab $Pane $existing }
    Save-WtMemoPaneState $Pane
    $replaced = ''
    if ($How -eq 'here' -and $Pane.Current) {
        $tab = $Pane.Current
        $replaced = [string]$tab.Id
        if ($History) { $tab.Back.Add($tab.Id); $tab.Forward.Clear() }
        $tab.Id = $Id
        $tab.State = $null
    } else {
        $tab = New-WtMemoTab $Id
        $at = if ($Pane.Current) { $Pane.Tabs.IndexOf($Pane.Current) + 1 } else { $Pane.Tabs.Count }
        $Pane.Tabs.Insert($at, $tab)
        $Pane.Current = $tab
        Update-WtMemoTabStrip $Pane
    }
    $script:active = $script:panes.IndexOf($Pane)
    Show-WtMemoPane $Pane
    Update-WtMemoTabTexts
    Update-WtMemoTabStyles
    Sync-WtMemoListSelection
    Save-WtMemoTabs
    Add-WtMemoUse $Id
    Add-WtMemoOpened $Id
    # 같은 탭에서 다른 메모를 열면 앞 메모는 닫힌 것이다. 빈 메모면 지운다(목록 고르기 중일 수 있어 목록은 그 뒤에 다시 그린다)
    if ($replaced -and $replaced -cne $Id -and (Remove-WtMemoIfEmpty $replaced)) { Request-WtMemoListUpdate }
    $true
}

# 제목 · 본문이 모두 비었는가(공백 · 빈 줄만 있는 것도 빈 것). 이런 메모는 닫힐 때 지운다(11-22 승호 결정)
function Test-WtMemoEmpty($Memo) {
    $null -ne $Memo -and -not ([string]$Memo.title).Trim() -and -not ([string]$Memo.body).Trim()
}

# 닫힌 빈 메모를 조용히 지운다. 지울 내용이 없으니 실행 취소 알림 줄은 띄우지 않는다.
# 다른 칸 · 탭에 아직 열려 있으면 두고, 마지막 탭이 닫힐 때만 지운다. 지웠으면 $true (목록은 부른 쪽이 다시 그린다)
function Remove-WtMemoIfEmpty([string]$Id) {
    $m = Get-WtMemoById $Id
    if (-not (Test-WtMemoEmpty $m)) { return $false }
    foreach ($p in $script:panes) { foreach ($t in $p.Tabs) { if ([string]$t.Id -ceq $Id) { return $false } } }
    $next = @($script:items | Where-Object { -not [object]::ReferenceEquals($_, $m) })
    try { Save-WtMemoItems $next } catch { return $false }   # 못 지우면 빈 메모가 남을 뿐이다
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $m -Removed
    $script:rowCache.Remove([string]$m.id)
    $true
}

# 끝낼 때: 열린 탭 가운데 빈 메모의 탭을 닫는다. 마지막 탭이 닫히며 메모도 지워진다(OnExit, 저장한 뒤)
function Close-WtMemoEmptyTabs {
    foreach ($p in @($script:panes)) {
        foreach ($t in @($p.Tabs)) {
            if (-not $script:panes.Contains($p) -or -not $p.Tabs.Contains($t)) { continue }
            if (Test-WtMemoEmpty (Get-WtMemoById $t.Id)) { [void](Close-WtMemoTab $p $t -NoHistory) }
        }
    }
}

# 목록을 지금 처리(목록에서 고르는 중 등)가 끝난 뒤 한 번 다시 그린다
function Request-WtMemoListUpdate {
    if ($script:listRefreshQueued -or -not $script:ui.List) { return }
    $script:listRefreshQueued = $true
    [void]$script:ui.List.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Normal, [Action] { $script:listRefreshQueued = $false; Update-WtMemoList })
}

function Select-WtMemoTab($Pane, $Tab) {
    if ([object]::ReferenceEquals($Pane.Current, $Tab)) {
        Set-WtMemoActivePane $Pane
        Add-WtMemoUse $Tab.Id
        return $true
    }
    if (-not (Save-WtMemoNow)) { return $false }
    Save-WtMemoPaneState $Pane
    $Pane.Current = $Tab
    $script:active = $script:panes.IndexOf($Pane)
    Show-WtMemoPane $Pane
    Update-WtMemoTabStyles
    Sync-WtMemoListSelection
    Save-WtMemoTabs
    Add-WtMemoUse $Tab.Id
    Add-WtMemoOpened $Tab.Id
    $true
}

# 탭을 닫는다. 고친 내용이 있으면 먼저 저장하고, 못 하면 닫지 않는다
function Close-WtMemoTab($Pane, $Tab, [switch]$NoHistory) {
    $wasCurrent = [object]::ReferenceEquals($Pane.Current, $Tab)
    if ($wasCurrent -and -not (Save-WtMemoNow)) { return $false }
    $i = $Pane.Tabs.IndexOf($Tab)
    if ($i -lt 0) { return $false }
    if (-not $NoHistory) {
        $script:closed.Add(@{ Id = $Tab.Id; Pane = $script:panes.IndexOf($Pane) })
        while ($script:closed.Count -gt 20) { $script:closed.RemoveAt(0) }
    }
    $Pane.Tabs.RemoveAt($i)
    if ($wasCurrent) {
        $Pane.Current = if ($Pane.Tabs.Count) { $Pane.Tabs[[Math]::Min($i, $Pane.Tabs.Count - 1)] } else { $null }
    }
    # 제목 · 본문이 모두 빈 메모는 마지막 탭이 닫힐 때 지운다(실행 취소 알림 없음)
    $removed = Remove-WtMemoIfEmpty ([string]$Tab.Id)
    Update-WtMemoTabStrip $Pane
    Update-WtMemoPaneLayout
    if ($wasCurrent -and $script:panes.Contains($Pane)) { Show-WtMemoPane $Pane }
    Update-WtMemoTabStyles
    if ($removed) { Update-WtMemoList } else { Sync-WtMemoListSelection }
    Save-WtMemoTabs
    $true
}

function Close-WtMemoCurrentTab {
    $p = Get-WtMemoActivePane
    if ($p -and $p.Current) { [void](Close-WtMemoTab $p $p.Current) }
}

# 닫은 탭 다시 열기 (지워진 메모는 건너뜀)
function Restore-WtMemoClosedTab {
    while ($script:closed.Count) {
        $c = $script:closed[$script:closed.Count - 1]
        $script:closed.RemoveAt($script:closed.Count - 1)
        if (-not (Get-WtMemoById $c.Id)) { continue }
        $pane = if ($c.Pane -lt $script:panes.Count) { $script:panes[$c.Pane] } else { Get-WtMemoActivePane }
        [void](Open-WtMemo $c.Id 'tab' $pane)
        return
    }
}

# 탭을 다른 칸으로 옮긴다 (나눠 있을 때)
function Move-WtMemoTab($Pane, $Tab) {
    $other = Get-WtMemoOtherPane $Pane
    if (-not $other) { return $false }
    if ([object]::ReferenceEquals($Pane.Current, $Tab) -and -not (Save-WtMemoNow)) { return $false }
    $memoId = $Tab.Id
    $state = if ([object]::ReferenceEquals($Pane.Current, $Tab)) { Get-WtMemoEditorState $Pane.Editor } else { $Tab.State }
    if (-not (Close-WtMemoTab $Pane $Tab -NoHistory)) { return $false }
    # 닫으면서 칸이 합쳐졌을 수 있다
    if (-not $script:panes.Contains($other)) { $other = $script:panes[0] }
    $ok = Open-WtMemo $memoId 'tab' $other
    if ($ok -and $other.Current -and $other.Current.Id -eq $memoId -and $state) { $null = Set-WtMemoEditorState $other.Editor $state }
    $ok
}

# 칸의 지금 탭을 다음/이전 탭으로 (끝에서 처음으로 돈다)
function Select-WtMemoNextTab([int]$Step) {
    $p = Get-WtMemoActivePane
    if (-not $p -or $p.Tabs.Count -lt 2) { return }
    $i = $p.Tabs.IndexOf($p.Current)
    $n = $p.Tabs.Count
    [void](Select-WtMemoTab $p $p.Tabs[(($i + $Step) % $n + $n) % $n])
}

# Ctrl+\: 나누지 않았으면 지금 메모를 오른쪽 칸에 열고 그 칸으로 포커스, 나눴으면 다른 칸으로 포커스.
# 「다른 칸」은 키보드 포커스가 있는 칸의 반대쪽이다. 나눈 직후 · 링크나 메뉴로 다른 칸에 연 뒤에는 지금 칸(active)만 옮겨 가고
# 포커스는 앞 칸에 남아 있어서, active 기준으로 고르면 포커스가 있던 칸으로 되돌아가 옮겨지지 않았다(11-24 실사용)
function Split-WtMemoRight {
    $p = Get-WtMemoActivePane
    if (-not $p) { return }
    if ($script:panes.Count -gt 1) {
        foreach ($q in $script:panes) { if ($q.Root.IsKeyboardFocusWithin) { $p = $q; break } }
        $other = Get-WtMemoOtherPane $p
        Set-WtMemoActivePane $other
        if ($other.Current) { $null = Set-WtMemoEditorFocus $other.Editor }
        return
    }
    if (-not $p.Current) { return }
    [void](Open-WtMemo $p.Current.Id 'side' $p)
    $side = Get-WtMemoActivePane
    if ($script:panes.Count -gt 1 -and $side.Current -and -not [object]::ReferenceEquals($side, $p)) { $null = Set-WtMemoEditorFocus $side.Editor }
}

# 뒤로(-1) · 앞으로(1). 탭마다 기록이 따로 있다
function Move-WtMemoHistory([int]$Step) {
    $p = Get-WtMemoActivePane
    if (-not $p -or -not $p.Current) { return }
    $tab = $p.Current
    # if 식으로 받으면 목록이 풀려 나오므로 그대로 대입한다
    if ($Step -lt 0) { $from = $tab.Back; $to = $tab.Forward } else { $from = $tab.Forward; $to = $tab.Back }
    while ($from.Count -and -not (Get-WtMemoById $from[$from.Count - 1])) { $from.RemoveAt($from.Count - 1) }
    if (-not $from.Count) { return }
    if (-not (Save-WtMemoNow)) { return }
    Save-WtMemoPaneState $p
    $target = $from[$from.Count - 1]
    $from.RemoveAt($from.Count - 1)
    $replaced = [string]$tab.Id
    $to.Add($tab.Id)
    $tab.Id = $target
    $tab.State = $null
    Show-WtMemoPane $p
    Update-WtMemoTabTexts
    Sync-WtMemoListSelection
    Save-WtMemoTabs
    # 같은 탭에서 다른 메모로 갔다: 앞 메모가 빈 메모면 지운다(되돌아갈 때는 건너뛴다)
    if ($replaced -cne [string]$target -and (Remove-WtMemoIfEmpty $replaced)) { Update-WtMemoList }
}

# 지운 메모의 탭을 모든 칸에서 닫는다 (저장은 이미 한 뒤). 지금 탭이 바뀐 칸만 다시 채운다
function Close-WtMemoTabsFor([string]$Id) {
    $changed = [System.Collections.Generic.List[hashtable]]::new()
    foreach ($p in @($script:panes)) {
        $hits = @($p.Tabs | Where-Object { $_.Id -eq $Id })
        if (-not $hits.Count) { continue }
        foreach ($t in $hits) {
            $wasCurrent = [object]::ReferenceEquals($p.Current, $t)
            $i = $p.Tabs.IndexOf($t)
            $p.Tabs.RemoveAt($i)
            if ($wasCurrent) {
                $p.Dirty = $false
                $p.Current = if ($p.Tabs.Count) { $p.Tabs[[Math]::Min($i, $p.Tabs.Count - 1)] } else { $null }
                $changed.Add($p)
            }
        }
        Update-WtMemoTabStrip $p
    }
    Update-WtMemoPaneLayout
    foreach ($p in $changed) { if ($script:panes.Contains($p)) { Show-WtMemoPane $p } }
    Update-WtMemoTabStyles
}

# 설정에 남은 탭을 불러온다. 지워진 메모 id는 뺀다. 남은 것이 없으면 최근 메모 하나를 연다
function Restore-WtMemoTabs {
    $present = @{}
    foreach ($m in $script:items) { $present[[string]$m.id] = $true }
    $v = Get-WtSetting 'memo.tabs'
    $specs = @()
    $activeIndex = 0
    try {
        if ($v) {
            $specs = @(@($v.panes) | Where-Object { $_ } | Select-Object -First 2)
            if ($null -ne $v.ratio) { $script:ratio = [Math]::Max(0.2, [Math]::Min(0.8, [double]$v.ratio)) }
            if ($null -ne $v.active) { $activeIndex = [int]$v.active }
        }
    } catch { $specs = @() }
    $built = 0
    foreach ($spec in $specs) {
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($x in @($spec.tabs)) { $s = [string]$x; if ($present.ContainsKey($s) -and -not $ids.Contains($s)) { $ids.Add($s) } }
        if (-not $ids.Count) { continue }
        if ($built -gt 0) { Add-WtMemoPane }
        $pane = Get-WtMemoLastPane
        $modes = @{}
        $savedIds = @($spec.tabs); $savedModes = @($spec.modes)
        for ($n = 0; $n -lt $savedIds.Count -and $n -lt $savedModes.Count; $n++) { if ([string]$savedModes[$n] -cin 'live', 'source', 'read') { $modes[[string]$savedIds[$n]] = [string]$savedModes[$n] } }
        foreach ($s in $ids) {
            $tab = New-WtMemoTab $s
            if ($modes.ContainsKey($s)) { $tab.Mode = $modes[$s] }
            $pane.Tabs.Add($tab)
        }
        $cur = 0
        try { $cur = [int]$spec.current } catch { $cur = 0 }
        $pane.Current = $pane.Tabs[[Math]::Max(0, [Math]::Min($cur, $pane.Tabs.Count - 1))]
        $built++
    }
    if (-not $built -and $script:items.Count) {
        $t = New-WtMemoTab ([string]$script:items[0].id)
        $script:panes[0].Tabs.Add($t)
        $script:panes[0].Current = $t
    }
    $script:active = [Math]::Max(0, [Math]::Min($activeIndex, $script:panes.Count - 1))
    foreach ($p in $script:panes) { Update-WtMemoTabStrip $p; Show-WtMemoPane $p }
    Update-WtMemoSplit
    $script:restored = $true
    Save-WtMemoTabs
}

# ---- 저장 -------------------------------------------------------------------------------------

# 저장 표시: 시간이 아니라 저장 통로의 memo.json 상태(받아들인 내용이 파일에 쓰였는지)로 정한다. @(상태, 설명)
function Get-WtMemoSaveLook {
    $st = Get-WtDataWriteStatus (Get-WtStorePath 'memo')
    switch ($st.State) {
        'writing' { @('writing', '') }
        'failed' { @('error', "$($st.Message) Ctrl+S로 다시 저장합니다.") }
        default { @('saved', '') }
    }
}

# 고친 칸이 없는 칸의 저장 표시를 저장 통로 상태에 맞춘다
function Update-WtMemoSaveStatus {
    if (-not $script:ui.Count) { return }
    $look = Get-WtMemoSaveLook
    foreach ($p in $script:panes) { if ($p.Current -and -not $p.Dirty) { Set-WtMemoStatus $p $look[0] $look[1] } }
}

# 고친 칸을 모두 바로 저장한다. 저장 시각 · 탭 제목 · 목록도 고친다. 편집 중인 메모를 찾지 못하면 $false (고친 표시는 남긴다).
# 쓰는 중이거나 쓰지 못해도 저장 통로가 이 내용을 가지고 있으므로 $true다 (표시: 「저장하는 중」 → 「저장됨」, 또는 「저장하지 못했습니다」).
# -Retry(Ctrl+S): 고친 칸이 없어도, 늦게 실패해 앱이 가지고 있는 메모 내용이 있으면 다시 써 본다
function Save-WtMemoNow([switch]$Retry) {
    if ($script:saveTimer) { $script:saveTimer.Stop() }
    $dirty = @($script:panes | Where-Object { $_.Dirty })
    if (-not $dirty.Count) {
        if ($Retry -and (Get-WtDataWriteStatus (Get-WtStorePath 'memo')).State -eq 'failed') {
            try { Resume-WtDataWrites (Get-WtStorePath 'memo') } catch { }
            Update-WtMemoSaveStatus
        }
        return $true
    }
    # 같은 메모를 두 칸에서 고쳤으면 포커스가 있는 칸의 글을 마지막에 써서 그 글이 남게 한다
    $activePane = Get-WtMemoActivePane
    $ordered = @($dirty | Where-Object { -not [object]::ReferenceEquals($_, $activePane) }) + @($dirty | Where-Object { [object]::ReferenceEquals($_, $activePane) })
    $byId = [ordered]@{}
    foreach ($p in $ordered) {
        $m = if ($p.Current) { Get-WtMemoById $p.Current.Id } else { $null }
        if (-not $m) { Set-WtMemoStatus $p 'error' '편집 중인 메모를 찾을 수 없습니다.'; return $false }
        $candidate = if ($byId.Contains([string]$m.id)) { $byId[[string]$m.id] } else { Copy-WtItem $m }
        [void](Set-WtMemoContent $candidate $p.TitleBox.Text (Get-WtMemoEditorText $p.Editor))
        $byId[[string]$m.id] = $candidate
    }
    if ($script:itemsById.Count -eq $script:items.Count) {
        $next = $script:items.Clone()
        foreach ($id in $byId.Keys) { $next[[array]::IndexOf($script:items, $script:itemsById[$id])] = $byId[$id] }
    } else {
        $next = @(foreach ($item in $script:items) { if ($byId.Contains([string]$item.id)) { $byId[[string]$item.id] } else { $item } })
    }
    try { Save-WtMemoItems $next }
    catch {
        $msg = $_.Exception.Message
        foreach ($p in $dirty) { Set-WtMemoStatus $p 'error' $msg }
        return $false
    }
    foreach ($p in $dirty) { $p.Dirty = $false }
    $script:items = @(Get-WtMemoSorted $next)
    $script:viewStamp = Get-WtMemoViewStamp
    foreach ($id in $byId.Keys) { Update-WtMemoIndexItem $byId[$id] }
    # 같은 메모를 연 다른 칸은 글을 다시 불러온다 (그 칸은 포커스가 없어 고치는 중이 아님)
    $look = Get-WtMemoSaveLook
    foreach ($p in $script:panes) {
        if (-not $p.Current -or -not $byId.Contains([string]$p.Current.Id)) { continue }
        Update-WtMemoPaneContent $p
        Set-WtMemoStatus $p $look[0] $look[1]
    }
    Update-WtMemoTabTexts
    Update-WtMemoList
    Update-WtMemoToc
    $true
}

function Set-WtMemoDirty($Pane) {
    if (-not $Pane -or $Pane.Loading -or -not $Pane.Current) { return }
    $Pane.Dirty = $true
    Set-WtMemoStatus $Pane 'dirty'
    $script:saveTimer.Stop()
    $script:saveTimer.Start()
}

# ---- 메모 만들기 · 지우기 ---------------------------------------------------------------------

# 새 메모를 만들어 연다. -Edit: 새 메모 버튼 · Ctrl+N (읽기 모드면 편집으로 바꾸고 제목칸으로)
function Add-WtMemo([string]$Title = '', [string]$How = 'tab', $Pane, [switch]$History, [switch]$Edit) {
    if (-not (Save-WtMemoNow)) { return $null }
    $m = New-WtMemo
    if ($Title) { $m.title = $Title }
    $next = @($m) + @($script:items)
    try { Save-WtMemoItems $next } catch { Show-WtError $_ '새 메모 저장'; return $null }
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $m
    Clear-WtMemoFilter
    [void](Open-WtMemo $m.id $How $Pane -History:$History)
    if ($Edit) {
        if ($script:mode -eq 'read') { Set-WtMemoMode $script:editMode }
        $p = Get-WtMemoActivePane
        if ($p) { [void]$p.TitleBox.Focus() }
    }
    $m
}

function Remove-WtMemoCurrent($Pane) {
    if (-not $Pane) { $Pane = Get-WtMemoActivePane }
    if (-not (Save-WtMemoNow)) { return }
    if (-not $Pane -or -not $Pane.Current) { return }
    Remove-WtMemoItem ([string]$Pane.Current.Id) $Pane
}

function Remove-WtMemoItem([string]$Id, $Pane) {
    if (-not (Save-WtMemoNow)) { return }
    if (-not $Pane) { $Pane = Get-WtMemoActivePane }
    $m = Get-WtMemoById $Id
    if (-not $m) { return }
    $index = [array]::IndexOf(@($script:items), $m)
    $next = @($script:items | Where-Object { $_.id -ne $m.id })
    try { Save-WtMemoItems $next } catch { Show-WtError $_ '메모 삭제'; return }
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $m -Removed
    $script:rowCache.Remove($m.id)
    $script:lastDeleted = @{ Memo = $m; Index = $index }
    $paneIndex = $script:panes.IndexOf($Pane)
    Close-WtMemoTabsFor $m.id
    Update-WtMemoList
    Save-WtMemoTabs
    # 되돌리기: 10초 동안 실행 취소 버튼 (지운 칸 아래에, 그 칸이 없어졌으면 첫 칸 아래에)
    $bar = $script:ui.UndoBar
    if ($bar.Parent) { $bar.Parent.Content = $null }
    $script:panes[[Math]::Max(0, [Math]::Min($paneIndex, $script:panes.Count - 1))].UndoHost.Content = $bar
    $title = if ([string]$m.title) { [string]$m.title } else { '제목 없음' }
    $script:ui.UndoText.Text = "'$title"
    $script:ui.UndoText.ToolTip = $title
    $bar.Visibility = 'Visible'
    $script:undoTimer.Stop()
    $script:undoTimer.Start()
}

function Restore-WtMemoDeleted {
    if (-not (Save-WtMemoNow)) { return }
    $d = $script:lastDeleted
    if (-not $d) { return }
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($x in $script:items) { $list.Add($x) }
    $list.Insert([Math]::Min([Math]::Max(0, $d.Index), $list.Count), $d.Memo)
    $next = @(Get-WtMemoSorted $list.ToArray())
    try { Save-WtMemoItems $next } catch { Show-WtError $_ '삭제 실행 취소'; return }
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $d.Memo
    $script:lastDeleted = $null
    $script:ui.UndoBar.Visibility = 'Collapsed'
    Update-WtMemoList
    [void](Open-WtMemo $d.Memo.id 'tab')
}

# ---- 모드 (편집 · 원문 · 읽기) ----------------------------------------------------------------

# 포커스가 있는 칸의 지금 탭 보기를 바꾼다. 새 탭은 마지막으로 쓴 보기로 연다
function Set-WtMemoMode([string]$Mode) {
    if ($Mode -notin 'live', 'source', 'read') { $Mode = 'live' }
    $pane = Get-WtMemoActivePane
    if ($Mode -ne $script:mode -and -not (Save-WtMemoNow)) { return }
    if ($Mode -ne 'read') { $script:editMode = $Mode }
    $script:mode = $Mode
    $script:lastMode = $Mode
    if ($pane) {
        if ($pane.Current) { $pane.Current.Mode = $Mode }
        Update-WtMemoPaneMode $pane
    }
    Save-WtMemoTabs
}

# Ctrl+E · 보기 단추: 편집 → 원문 → 읽기 → 편집
function Switch-WtMemoView { Set-WtMemoMode $(@{ live = 'source'; source = 'read'; read = 'live' }[$script:mode]) }

# Ctrl+/: 원문 ↔ 편집
function Switch-WtMemoSource { Set-WtMemoMode $(if ($script:mode -eq 'source') { 'live' } else { 'source' }) }

# ---- 링크 · 빠른 이동 --------------------------------------------------------------------------

function Get-WtMemoTitles { Initialize-WtMemoLookup; $script:memoTitles }

# 본문의 링크를 눌렀을 때. [[제목]]은 제목이 같은 메모를 열고(없으면 그 제목으로 만든다), #태그는 그 태그로 찾는다. 처리했으면 $true
function Invoke-WtMemoLink($Ed, $Link, [string]$How = 'here') {
    $pane = if ($Ed) { Get-WtMemoPaneOf $Ed } else { $null }
    if (-not $pane) { $pane = Get-WtMemoActivePane }
    if ($How -notin 'here', 'tab', 'side') { $How = 'here' }
    switch ($Link.Kind) {
        'wiki' {
            $name = ([string]$Link.Target -split '#')[0].Trim()
            if (-not $name) { return $false }   # [[#제목]]: 같은 글 안 이동은 보기가 한다
            Initialize-WtMemoLookup
            $m = $script:itemsByTitle[$name]
            if ($m) { [void](Open-WtMemo $m.id $How $pane -History) }
            else { [void](Add-WtMemo -Title $name -How $How -Pane $pane -History) }
            return $true
        }
        'tag' {
            Set-WtMemoSearch "#$($Link.Target)"
            return $true
        }
    }
    $false
}

function Open-WtMemoQuick {
    $q = $script:ui.Quick
    $script:quickOpen = $true
    $q.Host.Visibility = 'Visible'
    if ($q.Box.Text) { $q.Box.Text = '' } else { Update-WtMemoQuickResults }
    [void]$q.Box.Focus()
}

function Close-WtMemoQuick([switch]$Refocus) {
    if (-not $script:quickOpen) { return }
    $script:quickOpen = $false
    $script:ui.Quick.Host.Visibility = 'Collapsed'
    if ($Refocus) {
        $p = Get-WtMemoActivePane
        if ($p -and $p.Current) { $null = Set-WtMemoEditorFocus $p.Editor }
    }
}

function Update-WtMemoQuickResults {
    $q = $script:ui.Quick
    $query = ([string]$q.Box.Text).Trim()
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($m in @(Find-WtMemoQuick $script:items $query)) {
        $sub = Format-WtMemoTime ([string]$m.updated)
        $snip = Get-WtMarkdownSnippet ([string]$m.body) 80
        if ($snip) { $sub = "$sub · $snip" }
        $rows.Add([pscustomobject]@{ Id = [string]$m.id; Title = (Get-WtMemoTitle $m.id); Sub = $sub; Create = $false })
    }
    Initialize-WtMemoLookup
    $exact = $script:itemsByTitle[$query]
    if ($query -and -not $exact) { $rows.Add([pscustomobject]@{ Id = ''; Title = "새 메모 만들기: $query"; Sub = ''; Create = $true; Query = $query }) }
    $q.List.ItemsSource = $rows.ToArray()
    if ($rows.Count) { $q.List.SelectedIndex = 0 }
}

function Move-WtMemoQuickSelection([int]$Step) {
    $l = $script:ui.Quick.List
    if (-not $l.Items.Count) { return }
    $l.SelectedIndex = [Math]::Max(0, [Math]::Min($l.Items.Count - 1, $l.SelectedIndex + $Step))
    $l.ScrollIntoView($l.SelectedItem)
}

# 빠른 이동에서 고른 것을 연다. Enter 지금 탭 · Ctrl+Enter 새 탭
function Invoke-WtMemoQuickPick([switch]$NewTab) {
    $row = $script:ui.Quick.List.SelectedItem
    if (-not $row) { return }
    $how = if ($NewTab) { 'tab' } else { 'here' }
    Close-WtMemoQuick
    if ($row.Create) { [void](Add-WtMemo -Title $row.Query -How $how -History) }
    else { [void](Open-WtMemo $row.Id $how -History) }
    $p = Get-WtMemoActivePane
    if ($p -and $p.Current) { $null = Set-WtMemoEditorFocus $p.Editor }
}

# ---- 목록 -------------------------------------------------------------------------------------

function New-WtMemoListItem($Memo) {
    (New-WtMemoViewRows -Items @($Memo) -Getters $script:rowGetters -Cache $script:rowCache)[0]
}

# 목록 선택은 포커스가 있는 칸의 지금 탭 메모를 따라간다
function Sync-WtMemoListSelection {
    $list = $script:ui.List
    if (-not $list) { return }
    $keep = Get-WtMemoCurrentId
    $script:listUpdating = $true
    try {
        $selected = $null
        foreach ($row in $script:listRows) { if ([string]$row.Id -eq $keep) { $selected = $row; break } }
        $list.SelectedItem = $selected
    }
    finally { $script:listUpdating = $false }
}

# 목록에서 메모 하나를 고른다(클릭과 같음: 지금 탭에서 연다). 조건에 걸러져 안 보이면 조건을 지운다
function Select-WtMemoItem([string]$Id) {
    $list = $script:ui.List
    $find = { foreach ($row in $script:listRows) { if ([string]$row.Id -eq $Id) { return $row } } }
    Add-WtMemoListPageUntil $Id
    $li = & $find
    if (-not $li) {
        Clear-WtMemoFilter
        Add-WtMemoListPageUntil $Id
        $li = & $find
    }
    if ($li) {
        $list.SelectedItem = $li
        $list.ScrollIntoView($li)
    }
}

# ---- 목록: 검색 색인 ---------------------------------------------------------------------------

# 처음 열 때 화면을 막지 않게 색인은 뒤에서 조금씩 만든다. 그동안 조건 없는 목록은 읽어 둔 메모로 보여 준다
function Start-WtMemoIndexBuild {
    if ($script:preparedMemo -and [object]::ReferenceEquals($script:preparedMemo.Document, $script:memoStore.Doc)) {
        $script:memoIndex = $script:preparedMemo.Index
        Set-WtMemoIndexProperties $script:memoIndex
        $script:indexBuild = $null
        $script:preparedMemo = $null
        Start-WtMemoLinkBuild
        return
    }
    $script:memoIndex = $null
    $folders = try { @(Get-WtMemoFolders $script:memoStore) } catch { @() }
    $script:indexBuild = @{ Index = (New-WtMemoIndex @() -Folders $folders); Items = @($script:items); At = 0 }
    if (-not $script:indexTimer) {
        $script:indexTimer = [System.Windows.Threading.DispatcherTimer]::new([System.Windows.Threading.DispatcherPriority]::Background)
        $script:indexTimer.Interval = [TimeSpan]::Zero
        # 간격이 0이라 실패한 채 돌면 화면 스레드를 계속 깨운다. 실패하면 멈추고, 찾을 때 Get-WtMemoIndex가 다시 만든다
        $script:indexTimer.Add_Tick({ param($s, $e) try { Step-WtMemoIndexBuild 64 } catch { $s.Stop() } })
    }
    $script:indexTimer.Start()
}

function Step-WtMemoIndexBuild([int]$Count) {
    $b = $script:indexBuild
    if (-not $b) { $script:indexTimer.Stop(); return }
    $take = [Math]::Min($Count, $b.Items.Count - $b.At)
    if ($take -gt 0) { Add-WtMemoIndexEntries -Index $b.Index -Memos @($b.Items[$b.At..($b.At + $take - 1)]); $b.At += $take }
    if ($b.At -lt $b.Items.Count) { return }
    $script:indexTimer.Stop()
    $script:memoIndex = $b.Index
    $script:indexBuild = $null
    Start-WtMemoLinkBuild
}

# 받는 연결 수와 연결 조건에 쓰는 해석. 메모마다 마크다운을 읽으므로 화면이 쉴 때만 조금씩 한다
function Start-WtMemoLinkBuild {
    $script:linkFailed = $false
    if ($script:items.Count -lt 256) {
        if (-not $script:linkTimer) {
            $script:linkTimer = [System.Windows.Threading.DispatcherTimer]::new([System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
            $script:linkTimer.Interval = [TimeSpan]::FromMilliseconds(30)
            $script:linkTimer.Add_Tick({
                param($s, $e)
                try {
                    if ($script:memoIndex -and -not (Step-WtMemoLinks $script:memoIndex)) { return }
                    $s.Stop()
                    if ($script:listWaitLinks) { Update-WtMemoList }
                } catch { $s.Stop(); $script:linkFailed = $true }
            })
        }
        $script:linkTimer.Start()
        return
    }
    if ($script:memoIndex -and $script:memoIndex.LinksReady) { return }
    if ($script:linkWork -and -not $script:linkWork.Finished) { return }
    $script:linkWork = Start-WtMemoBackgroundIndex -Items $script:items -Folders @(Get-WtMemoFolders $script:memoStore) -Context $script:items -OnDone {
        param($w)
        $script:linkWork = $null
        if ($w.State -ne 'done') { $script:linkFailed = $true; return }
        if (-not [object]::ReferenceEquals($w.Context, $script:items)) { Start-WtMemoLinkBuild; return }
        $script:memoIndex = $w.Result
        Set-WtMemoIndexProperties $script:memoIndex
        if ($script:listWaitLinks) { Update-WtMemoList }
    }
}

# 찾을 때는 남은 색인을 바로 끝낸다
function Get-WtMemoIndex {
    if ($script:indexBuild) { Step-WtMemoIndexBuild ([int]::MaxValue) }
    if (-not $script:memoIndex) { Start-WtMemoIndexBuild; Step-WtMemoIndexBuild ([int]::MaxValue) }
    $script:memoIndex
}

function Update-WtMemoIndexItem($Memo, [switch]$Removed) {
    $script:rowCache.Remove([string]$Memo.id)
    if ($script:indexBuild) { Start-WtMemoIndexBuild; return }
    if (-not $script:memoIndex) { return }
    if ($Removed) { Update-WtMemoIndex -Index $script:memoIndex -Remove ([string]$Memo.id) }
    else { Update-WtMemoIndex -Index $script:memoIndex -Memo $Memo }
}

# 최근 열기 보기 · 정렬에 쓴다. 열람 기록은 화면이 한가할 때 남긴다 (수정일은 바꾸지 않는다)
function Add-WtMemoOpened([string]$Id) {
    $now = [datetime]::UtcNow
    if ($script:openedAt.ContainsKey($Id) -and ($now - $script:openedAt[$Id]).TotalSeconds -lt 60) { return }
    $script:openedAt[$Id] = $now
    $script:openedPending = $Id
    $target = $script:ui.List
    if (-not $target) { return }
    [void]$target.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ApplicationIdle, [Action] {
            try {
                # 메모를 쓰지 못하는 동안에는 열람 기록을 더하지 않는다. 다음에 열 때 남는다
                if ((Get-WtDataWriteStatus (Get-WtStorePath 'memo')).State -in 'writing', 'failed') { return }
                if (-not $script:openedStore) { $script:openedStore = Open-WtStore -Name 'memo-state' -Schema 1 }
                $saved = Set-WtMemoOpened -Id ([string]$script:openedPending) -Store $script:openedStore -MemoStore $script:memoStore
                if ($saved) { $script:openedStore = $saved }
            } catch { $script:openedStore = $null }
        })
}

# ---- 목록: 조건 ---------------------------------------------------------------------------------

function Get-WtMemoFilterText { (@($script:listChips | ForEach-Object { $_.Query }) + @([string]$script:ui.Search.Text)) -join ' ' }

function Test-WtMemoFiltered { [bool](Get-WtMemoFilterText).Trim() -or $script:listView -ne 'normal' -or $script:listSort -or $script:listSaved }

function Get-WtMemoChipLabel($Node, [string]$Text) {
    if ($Node.Kind -eq 'not') { return "제외: $(Get-WtMemoChipLabel $Node.Child $Text)" }
    if ($Node.Kind -ne 'term') { return $Text }
    $when = { param($v) if ($v -match '^(\d+)d$') { "최근 $($Matches[1])일" } else { [string]$v } }
    switch ($Node.Field) {
        'tag' { "#$($Node.Value)" }
        'folder' { "폴더: $($Node.Value)" }
        'is' { '고정' }
        'no' { '태그 없음' }
        'has' { if ($Node.Value -ceq 'backlink') { '받은 연결 있음' } else { '연결 있음' } }
        'updated' { "수정일: $(& $when $Node.Value)" }
        'created' { "생성일: $(& $when $Node.Value)" }
        'linksto' { "연결: $($Node.Value)" }
        'title' { "제목: $($Node.Value)" }
        'body' { "본문: $($Node.Value)" }
        default { $Text }
    }
}

function Add-WtMemoChip([string]$Query, [string]$Label) {
    if (@($script:listChips | Where-Object { $_.Query -ceq $Query }).Count) { return }
    if (-not $Label) {
        $tree = ConvertFrom-WtMemoQuery $Query
        $Label = if ($tree.Success) { Get-WtMemoChipLabel $tree.Root $Query } else { $Query }
    }
    $script:listChips.Add(@{ Query = $Query; Label = $Label })
}

function Update-WtMemoChips {
    $host_ = $script:ui.Chips
    $host_.Children.Clear()
    foreach ($chip in $script:listChips) {
        $c = New-WtFilterChip $chip.Label
        $c.Remove.Tag = $chip
        $c.Remove.ToolTip = '조건 지우기'
        $c.Remove.Add_Click({ param($s, $e) [void]$script:listChips.Remove($s.Tag); Update-WtMemoList })
        $c.Root.Margin = [System.Windows.Thickness]::new(0, 0, 4, 4)
        [void]$host_.Children.Add($c.Root)
    }
    $host_.Visibility = if ($script:listChips.Count) { 'Visible' } else { 'Collapsed' }
}

# Enter: 검색창의 조건(#태그 · folder: · updated: 등)을 칩으로 옮긴다. 낱말과 괄호 묶음 밖의 것은 그대로 둔다
function Move-WtMemoQueryToChips {
    $box = $script:ui.Search
    $tree = ConvertFrom-WtMemoQuery ([string]$box.Text)
    if (-not $tree.Success) { return }
    if ($tree.Scope -ne 'active') { $script:listView = $tree.Scope }
    $nodes = if ($tree.Root.Kind -eq 'and') { @($tree.Root.Children) } elseif ($tree.Root.Kind -eq 'all') { @() } else { @($tree.Root) }
    $rest = [System.Collections.Generic.List[string]]::new()
    foreach ($node in $nodes) {
        $text = ConvertTo-WtMemoQuery ([pscustomobject]@{ Success = $true; Scope = 'active'; Root = $node })
        if ($node.Kind -eq 'term' -and $node.Field -ceq 'text') { $rest.Add($(if ([string]$node.Value -match '[\s"]') { $text } else { [string]$node.Value })); continue }
        Add-WtMemoChip $text (Get-WtMemoChipLabel $node $text)
    }
    $script:listUpdating = $true
    try { $box.Text = $rest -join ' ' } finally { $script:listUpdating = $false }
    Update-WtMemoList
}

function Set-WtMemoSearch([string]$Text) {
    $script:searchTimer.Stop()
    if ($script:ui.Search.Text -ceq $Text) { Update-WtMemoList } else { $script:ui.Search.Text = $Text }
}

function Clear-WtMemoFilter {
    $script:listChips.Clear()
    $script:listView = 'normal'; $script:listSaved = $null; $script:listSort = ''; $script:listDir = ''
    $script:listUpdating = $true
    try { $script:ui.Search.Text = '' } finally { $script:listUpdating = $false }
    Update-WtMemoList
}

function Get-WtMemoViewLabel {
    if ($script:listSaved) {
        $same = (Get-WtMemoFilterText).Trim() -ceq $script:listSavedText
        return $(if ($same) { [string]$script:listSaved.name } else { "$($script:listSaved.name) · 변경됨" })
    }
    @{ normal = '일반'; pinned = '고정'; recent = '최근 열기'; archived = '보관'; all = '모두' }[$script:listView]
}

function Get-WtMemoScope { @{ archived = 'archived'; all = 'all' }[$script:listView] ?? 'active' }

function Use-WtMemoSavedView($View) {
    $script:listChips.Clear()
    $script:listView = @{ archived = 'archived'; all = 'all' }[[string]$View.scope] ?? 'normal'
    $script:listSaved = $View
    $script:listSort = [string]$View.sort.by; $script:listDir = [string]$View.sort.dir
    $script:listUpdating = $true
    try { $script:ui.Search.Text = [string]$View.query } finally { $script:listUpdating = $false }
    Move-WtMemoQueryToChips
    # 칩으로 옮기면 글 모양이 바뀌므로 변경 여부는 옮긴 뒤의 글과 견준다
    $script:listSavedText = (Get-WtMemoFilterText).Trim()
    Update-WtMemoList
}

# 지금 조건을 저장한다. -Update면 지금 쓰는 보기를 고친다
function Save-WtMemoCurrentView([string]$Name, [switch]$Update) {
    $sort = @{ by = $(if ($script:listSort) { $script:listSort } else { 'updated' }); dir = $(if ($script:listDir) { $script:listDir } else { 'desc' }) }
    $id = if ($Update -and $script:listSaved) { [string]$script:listSaved.id } else { '' }
    $query = (Get-WtMemoFilterText).Trim()
    try { [void](Save-WtMemoView -Name $Name -Query $query -Sort $sort -Scope (Get-WtMemoScope) -Id $id) }
    catch { Show-WtError $_ '보기 저장'; return }
    $script:listSaved = @(Get-WtMemoViews | Where-Object { $(if ($id) { $_.id -ceq $id } else { $_.name -ceq $Name }) } | Select-Object -Last 1)[0]
    $script:listSavedText = $query
    Update-WtMemoList
}

# ---- 목록: 메뉴 (항목은 core\Ui.psm1의 New-WtMenuItem · New-WtMenuCaption) ----------------------

function Set-WtMemoViewMenu($Menu) {
    $Menu.Items.Clear()
    foreach ($spec in @(@('normal', '일반'), @('pinned', '고정'), @('recent', '최근 열기'), @('archived', '보관'), @('all', '모두'))) {
        $on = $script:listView -ceq $spec[0] -and -not $script:listSaved
        [void]$Menu.Items.Add((New-WtMenuItem $spec[1] { param($v) $script:listSaved = $null; $script:listView = $v; Update-WtMemoList } $spec[0] -Checked:$on))
    }
    $views = @(try { Get-WtMemoViews } catch { })
    if ($views.Count) {
        [void]$Menu.Items.Add((New-WtMenuCaption '저장한 보기'))
        foreach ($view in $views) {
            $on = $script:listSaved -and [string]$script:listSaved.id -ceq [string]$view.id
            [void]$Menu.Items.Add((New-WtMenuItem ([string]$view.name) { param($v) Use-WtMemoSavedView $v } $view -Checked:$on))
        }
    }
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    if ($folders.Count) {
        [void]$Menu.Items.Add((New-WtMenuCaption '폴더'))
        foreach ($folder in $folders) {
            [void]$Menu.Items.Add((New-WtMenuItem ([string]$folder.name) { param($v) Add-WtMemoChip "folder:`"$v`"" "폴더: $v"; Update-WtMemoList } ([string]$folder.name)))
        }
    }
    [void]$Menu.Items.Add((New-WtMenuCaption '보기 저장'))
    if ($script:listSaved) {
        [void]$Menu.Items.Add((New-WtMenuItem '보기 업데이트' { Save-WtMemoCurrentView ([string]$script:listSaved.name) -Update }))
        [void]$Menu.Items.Add((New-WtMenuItem '이 보기 삭제' { try { [void](Set-WtMemoViewDeleted -Id ([string]$script:listSaved.id)) } catch { Show-WtError $_ '보기 삭제'; return }; $script:listSaved = $null; Update-WtMemoList }))
    }
    [void]$Menu.Items.Add((New-WtMenuItem '새 보기로 저장...' { $name = Read-WtName '보기 저장' '보기 이름'; if ($name) { Save-WtMemoCurrentView $name } }))
}

function Set-WtMemoFilterMenu($Menu) {
    $Menu.Items.Clear()
    $add = { param($v) Add-WtMemoChip $v ''; Update-WtMemoList }
    [void]$Menu.Items.Add((New-WtMenuCaption '수정일'))
    foreach ($days in 1, 7, 30) { [void]$Menu.Items.Add((New-WtMenuItem $(if ($days -eq 1) { '오늘' } else { "최근 ${days}일" }) $add "updated:${days}d")) }
    [void]$Menu.Items.Add((New-WtMenuCaption '상태'))
    foreach ($spec in @(@('고정', 'is:pinned'), @('연결 있음', 'has:link'), @('받은 연결 있음', 'has:backlink'), @('태그 없음', 'no:tag'))) {
        [void]$Menu.Items.Add((New-WtMenuItem $spec[0] $add $spec[1]))
    }
    $tags = @($script:items | ForEach-Object { @($_.tags) } | Where-Object { $_ } | Group-Object | Sort-Object -Property @{ Expression = 'Count'; Descending = $true }, Name | Select-Object -First 8)
    if ($tags.Count) {
        [void]$Menu.Items.Add((New-WtMenuCaption '태그'))
        foreach ($tag in $tags) { [void]$Menu.Items.Add((New-WtMenuItem "#$($tag.Name)" $add "tag:`"$($tag.Name)`"")) }
    }
}

function Set-WtMemoSortMenu($Menu) {
    $Menu.Items.Clear()
    $use = { param($v) $script:listSort = $v; $script:listDir = ''; Update-WtMemoList }
    foreach ($spec in @(@('', '기본'), @('updated', '수정일'), @('created', '생성일'), @('title', '제목'), @('opened', '최근 열기'), @('backlinks', '받은 연결 수'))) {
        [void]$Menu.Items.Add((New-WtMenuItem $spec[1] $use $spec[0] -Checked:($script:listSort -ceq $spec[0])))
    }
    if ($script:listSort) {
        $dir = if ($script:listDir) { $script:listDir } elseif ($script:listSort -ceq 'title') { 'asc' } else { 'desc' }
        [void]$Menu.Items.Add((New-WtMenuCaption '방향'))
        foreach ($spec in @(@('desc', '내림차순'), @('asc', '오름차순'))) {
            [void]$Menu.Items.Add((New-WtMenuItem $spec[1] { param($v) $script:listDir = $v; Update-WtMemoList } $spec[0] -Checked:($dir -ceq $spec[0])))
        }
    }
}

# 메모 하나를 정리하는 메뉴: 고정(목록 위 · 홈) ─ 정리(보관 · 폴더) ─ 삭제. 칸의 ⋯ 단추와 목록 우클릭이 같이 쓴다.
# 묶음 · 아이콘 · 위험 항목은 디자인 3판 7절 「메뉴」, 항목은 8절 메모
function Set-WtMemoActionItems($Menu, [string]$Id, $Pane) {
    $Menu.Items.Clear()
    $m = Get-WtMemoById $Id
    if (-not $m) { return }
    $pinned = $m.pinned -eq $true; $archived = $m.archived -eq $true
    $onHome = Test-WtHomePin -Page 'memo' -Key $Id
    [void]$Menu.Items.Add((New-WtMenuItem $(if ($pinned) { '목록 위 고정 해제' } else { '목록 위에 고정' }) { param($v) Invoke-WtMemoAction pin $v.Id $v.Value } @{ Id = $Id; Value = -not $pinned } -Icon $(if ($pinned) { 0xE77A } else { 0xE718 })))
    [void]$Menu.Items.Add((New-WtMenuItem $(if ($onHome) { '홈 고정 해제' } else { '홈에 고정' }) {
                param($v) Set-WtHomePin -Page 'memo' -Key $v -Title (Get-WtMemoTitle $v) -Sub '메모' -Icon 0xE70B -Pinned:(-not (Test-WtHomePin -Page 'memo' -Key $v))
            } $Id -Icon 0xE80F))
    [void]$Menu.Items.Add([System.Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add((New-WtMenuItem $(if ($archived) { '보관 해제' } else { '보관' }) { param($v) Invoke-WtMemoAction archive $v.Id $v.Value } @{ Id = $Id; Value = -not $archived } -Icon 0xE7B8))
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    if ($folders.Count) {
        $move = New-WtSubmenuItem '폴더로 옮기기' -Icon 0xE8DE
        [void]$Menu.Items.Add($move)
        foreach ($folder in @($folders) + @([pscustomobject]@{ id = ''; name = '폴더 없음' })) {
            $on = [string]$m.folder -ceq [string]$folder.id
            [void]$move.Items.Add((New-WtMenuItem ([string]$folder.name) { param($v) Invoke-WtMemoAction folder $v.Id $v.Value } @{ Id = $Id; Value = [string]$folder.id } -Checked:$on))
        }
    }
    [void]$Menu.Items.Add([System.Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add((New-WtMenuItem '삭제' { param($v) Remove-WtMemoItem $v.Id $v.Pane } @{ Id = $Id; Pane = $Pane } -Icon 0xE74D -Danger))
}

# 목록 우클릭: 열기 묶음 + 정리 메뉴(Set-WtMemoActionItems)
function Set-WtMemoListMenu($Menu, [string]$Id) {
    Set-WtMemoActionItems $Menu $Id $null
    $Menu.Tag = $Id
    if ($Menu.Items.Count) { $Menu.Items.Insert(0, [System.Windows.Controls.Separator]::new()) }
    $open = @(
        (New-WtMenuItem '새 탭에서 열기' { param($v) [void](Open-WtMemo $v 'tab') } $Id -Icon 0xE8A7),
        (New-WtMenuItem '오른쪽에 열기' { param($v) [void](Open-WtMemo $v 'side') } $Id -Icon 0xE90D))
    $open[0].InputGestureText = 'Ctrl+클릭'
    for ($i = $open.Count - 1; $i -ge 0; $i--) { $Menu.Items.Insert(0, $open[$i]) }
}

function Invoke-WtMemoAction([string]$Action, [string]$Id, $Value) {
    if (-not (Save-WtMemoNow)) { return }
    try {
        $script:memoStore = switch ($Action) {
            'pin' { Set-WtMemoPinned -Id $Id -Pinned ([bool]$Value) -Store $script:memoStore }
            'archive' { Set-WtMemoArchived -Id $Id -Archived ([bool]$Value) -Store $script:memoStore }
            'folder' { Set-WtMemoFolder -Id $Id -Folder ([string]$Value) -Store $script:memoStore }
        }
    } catch { Show-WtError $_ '메모 정리'; return }
    $item = $null
    foreach ($m in $script:memoStore.Items) { if ($m.id -ceq $Id) { $item = $m; break } }
    $next = $script:items.Clone()
    # 정리의 id는 ordinal이다. 화면 열기의 대소문자 무시 조회로 바꾸면 A/a 중 다른 행을 덮을 수 있다.
    $position = [array]::IndexOf([string[]](Get-WtMemoIdArray $script:items), $Id)
    if ($position -ge 0) { $next[$position] = $item }
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $item
    Update-WtMemoList
}

# ---- 목록: 그리기 -------------------------------------------------------------------------------

function Get-WtMemoListResult {
    $query = Get-WtMemoFilterText
    $firstList = $script:firstMemoList
    $script:firstMemoList = $false
    # 조건 없는 처음 목록은 색인을 기다리지 않는다
    if (-not (Test-WtMemoFiltered) -and ($firstList -or -not $script:memoIndex)) {
        $ordered = Get-WtMemoInitialOrder $script:items
        return @{ Count = $ordered.Count; Items = $ordered; Find = $null; Query = $query }
    }
    $index = Get-WtMemoIndex
    # 연결 조건은 해석이 끝나야 답할 수 있다. 화면을 세우지 않고 앞 결과를 둔 채 뒤에서 끝낸 다음 다시 그린다
    $script:listWaitLinks = $false
    if (-not $index.LinksReady -and -not $script:linkFailed) {
        $tree = ConvertFrom-WtMemoQuery $query
        if (($script:listSort -ceq 'backlinks' -or ($tree.Success -and (Test-WtMemoQueryLinks $tree.Root))) -and
            ($script:items.Count -ge 256 -or -not (Step-WtMemoLinks $index $script:linkWaitMs))) {
            Start-WtMemoLinkBuild
            $script:listWaitLinks = $true
            return @{ Error = [pscustomobject]@{ Reason = '연결을 정리하는 중입니다. 끝나면 결과를 보여 줍니다.' } }
        }
    }
    $params = @{ Index = $index; Query = $query; View = $script:listView; First = $script:listPage; SnippetLimit = $script:listPage; SkipBacklinks = $true }
    if ($script:listSort) { $params.Sort = $script:listSort; if ($script:listDir) { $params.Dir = $script:listDir } }
    if ($script:listView -ceq 'recent' -or $script:listSort -ceq 'opened') {
        try { $params.OpenedMap = Open-WtStore -Name 'memo-state' -Schema 1 } catch { }
    }
    $found = Find-WtMemo @params
    if (-not $found.Success) { return @{ Error = $found.Error } }
    @{ Count = $found.Count; Items = @($found.Items); Find = $found; Query = $query }
}

function Get-WtMemoListPage($Result, [int]$Skip, [int]$Take) {
    $context = "$([bool]$Result.Find)|$($Result.Query)|$([datetime]::Today.Ticks)"
    if ($script:rowContext -cne $context) { $script:rowCache.Clear(); $script:rowContext = $context }
    if ($Result.Find) {
        # 찾기 결과는 앞 $script:listPage줄만 들고 있다. 스크롤로 더 만든 뒤 다시 그릴 때는 그만큼 새로 만든다
        $have = @($Result.Items)
        $rows = if ($Skip -eq 0 -and ($Take -le $have.Count -or $have.Count -ge $Result.Count)) { $have } else { @(Get-WtMemoResultRows -Result $Result.Find -Skip $Skip -First $Take) }
        $viewRows = New-WtMemoViewRows -Items $rows -Getters $script:rowGetters -Cache $script:rowCache -Search -Reuse
        Complete-WtMemoRowText $viewRows
        $viewRows
        return
    }
    $last = [Math]::Min($Skip + $Take, $Result.Count) - 1
    if ($last -ge $Skip) {
        $viewRows = New-WtMemoViewRows -Items @($Result.Items[$Skip..$last]) -Getters $script:rowGetters -Cache $script:rowCache -Reuse
        Complete-WtMemoRowText $viewRows
        $viewRows
    }
}

# 앞/뒤 한 페이지의 짧은 수정일만 완성한다. 본문 요약은 툴팁을 열 때 getter가 한 번 만든다.
function Complete-WtMemoRowText([object[]]$Rows) {
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        if ($i -ge $script:listPage -and $i -lt $Rows.Count - $script:listPage) { $i = $Rows.Count - $script:listPage - 1; continue }
        $row = $Rows[$i]
        if ($row.PSObject.Properties['Stamp'] -isnot [Management.Automation.PSScriptProperty]) { continue }
        $row.StampValue = Format-WtMemoListTime $row.Updated
        $row.PSObject.Properties.Remove('Stamp')
        $row.PSObject.Properties.Add([Management.Automation.PSNoteProperty]::new('Stamp', $row.StampValue))
    }
}

# 목록을 다시 그린다. 열린 메모는 다시 채우지 않는다 (편집 중 글자 위치 유지). 편집 중인 메모가 조건에서 빠져도 편집기는 그대로 둔다
function Update-WtMemoList {
    if ($script:listUpdating) { return }
    if ($script:searchTimer) { $script:searchTimer.Stop() }
    $list = $script:ui.List
    $result = Get-WtMemoListResult
    Update-WtMemoChips
    $script:ui.ViewLabel.Text = Get-WtMemoViewLabel
    # 쓰는 중인 검색식이 틀리면 앞의 결과를 그대로 둔다
    if ($result.Error) {
        $script:ui.ListNote.Text = '이전 조건 결과'
        $script:ui.ListNote.ToolTip = [string]$result.Error.Reason
        $script:ui.ListNote.Visibility = 'Visible'
        return
    }
    $script:ui.ListNote.Visibility = 'Collapsed'
    $script:listResult = $result
    $script:ui.ListCount.Text = "  $($result.Count)"
    # 이미 보던 먼 위치를 유지한다. 앞 200줄로 줄이면 레이아웃 도중 ScrollChanged가 끝까지 다시 붙인다.
    $take = [Math]::Max($script:listPage, $(if ($script:listRows) { $script:listRows.Count } else { 0 }))
    $rows = @(Get-WtMemoListPage $result 0 $take)
    $script:listUpdating = $true
    try {
        $same = $script:listRows -and $script:listRows.Count -eq $rows.Count
        for ($i = 0; $same -and $i -lt $rows.Count; $i++) { $same = [object]::ReferenceEquals($script:listRows[$i], $rows[$i]) }
        if (-not $same) {
            $script:listRows = [System.Collections.ObjectModel.ObservableCollection[object]]::new([Collections.Generic.IEnumerable[object]]$rows)
            $list.ItemsSource = $script:listRows
        }
    } finally { $script:listUpdating = $false }
    $script:ui.ListEmpty.Visibility = if ($result.Count) { 'Collapsed' } elseif (Test-WtMemoFiltered) { 'Visible' } else { 'Collapsed' }
    Sync-WtMemoListSelection
}

# 스크롤이 끝에 가까워지면 다음 줄을 만든다
function Add-WtMemoListPage {
    $r = $script:listResult
    if (-not $r -or -not $script:listRows -or $script:listRows.Count -ge $r.Count) { return }
    foreach ($row in @(Get-WtMemoListPage $r $script:listRows.Count $script:listPage)) { $script:listRows.Add($row) }
}

function Add-WtMemoListPageUntil([string]$Id) {
    if (-not $script:listRows) { return }
    foreach ($row in $script:listRows) { if ([string]$row.Id -ceq $Id) { return } }
    $r = $script:listResult
    $position = -1
    if ($r.Find) {
        $slot = [array]::IndexOf([string[]]$r.Find.Columns[0], $Id)
        if ($slot -ge 0) { $position = [array]::IndexOf([int[]]$r.Find.Order, $slot) }
    } else {
        for ($i = 0; $i -lt $r.Items.Count; $i++) { if ([string]$r.Items[$i].id -ceq $Id) { $position = $i; break } }
    }
    if ($position -lt 0) { return }
    $take = [Math]::Min($r.Count, [int]([Math]::Ceiling(($position + 1) / [double]$script:listPage) * $script:listPage))
    $more = @(Get-WtMemoListPage $r $script:listRows.Count ($take - $script:listRows.Count))
    $all = [object[]]::new($script:listRows.Count + $more.Count)
    $script:listRows.CopyTo($all, 0)
    [array]::Copy($more, 0, $all, $script:listRows.Count, $more.Count)
    $script:listUpdating = $true
    try {
        $script:listRows = [Collections.ObjectModel.ObservableCollection[object]]::new([Collections.Generic.IEnumerable[object]]$all)
        $script:ui.List.ItemsSource = $script:listRows
    } finally { $script:listUpdating = $false }
}

# ---- 목차 ---------------------------------------------------------------------------------------

function Get-WtMemoTocRows($Memo) {
    $title = [string]$Memo.title
    [pscustomobject]@{ Text = $(if ($title) { $title } else { '제목 없음' }); Line = -1; Indent = [System.Windows.Thickness]::new(0) }
    foreach ($h in @(Get-WtMarkdownHeadings ([string]$Memo.body))) {
        if ([int]$h.Level -eq 1 -and $h.Text -ceq $title) { continue }
        [pscustomobject]@{ Text = [string]$h.Text; Line = [int]$h.Line - 1; Indent = [System.Windows.Thickness]::new(([Math]::Min([int]$h.Level, 4) - 1) * 12 + 8, 0, 0, 0) }
    }
}

function Update-WtMemoToc {
    $list = $script:ui.Toc
    if (-not $list) { return }
    $p = Get-WtMemoActivePane
    $m = if ($p -and $p.Current) { Get-WtMemoById $p.Current.Id } else { $null }
    $key = if ($m) { "$($m.id)|$($m.updated)|$($m.title)" } else { '' }
    if ($script:tocKey -ceq $key) { return }
    $script:tocKey = $key
    $list.ItemsSource = @(if ($m) { Get-WtMemoTocRows $m })
}

function Invoke-WtMemoTocPick($Row) {
    $p = Get-WtMemoActivePane
    if ($p -and $p.Current -and $Row) { $null = Show-WtMemoEditorLine $p.Editor ([int]$Row.Line) }
}

function Get-WtMemoViewStamp { @((Get-WtStoreStamp 'memo'), [datetime]::Today.Ticks) -join '|' }

# ---- 단축키 -----------------------------------------------------------------------------------

# 메모 화면의 단축키. 처리했으면 $true. 편집기 단축키(Ctrl+B · I · K · L · F, Alt+↑↓ 등)와 겹치지 않는다
function Invoke-WtMemoKey([System.Windows.Input.Key]$Key, [System.Windows.Input.ModifierKeys]$Mods) {
    $ctrl = ($Mods -band [System.Windows.Input.ModifierKeys]::Control) -ne 0
    $shift = ($Mods -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
    $alt = ($Mods -band [System.Windows.Input.ModifierKeys]::Alt) -ne 0
    # 같은 값에 이름이 여럿인 키(Enter = Return, \ = Oem5 = OemPipe …)는 이름 하나로 맞춘다
    $name = switch ([int]$Key) {
        ([int][System.Windows.Input.Key]::Enter) { 'Enter' }
        ([int][System.Windows.Input.Key]::Oem5) { 'Backslash' }          # \ (한국어 키보드의 ₩)
        ([int][System.Windows.Input.Key]::OemBackslash) { 'Backslash' }
        ([int][System.Windows.Input.Key]::Oem2) { 'Slash' }              # /
        ([int][System.Windows.Input.Key]::Divide) { 'Slash' }
        default { [string]$Key }
    }
    if ($script:quickOpen) {
        switch ($name) {
            'Escape' { Close-WtMemoQuick -Refocus; return $true }
            'Up' { Move-WtMemoQuickSelection -1; return $true }
            'Down' { Move-WtMemoQuickSelection 1; return $true }
            'Enter' { Invoke-WtMemoQuickPick -NewTab:$ctrl; return $true }
        }
    }
    if ($alt -and -not $ctrl -and -not $shift) {
        if ($name -eq 'Left') { Move-WtMemoHistory -1; return $true }
        if ($name -eq 'Right') { Move-WtMemoHistory 1; return $true }
        return $false
    }
    if (-not $ctrl -or $alt) { return $false }
    switch ($name) {
        'N' { if ($shift) { return $false }; [void](Add-WtMemo -Edit); return $true }
        'S' { [void](Save-WtMemoNow -Retry); return $true }
        'W' { Close-WtMemoCurrentTab; return $true }
        'Tab' { Select-WtMemoNextTab $(if ($shift) { -1 } else { 1 }); return $true }
        'T' { if (-not $shift) { return $false }; Restore-WtMemoClosedTab; return $true }
        'O' { if ($script:quickOpen) { Close-WtMemoQuick -Refocus } else { Open-WtMemoQuick }; return $true }
        'F' {
            if (-not $shift) { $pane = Get-WtMemoActivePane; if (-not $pane.Current) { return $false }; Open-WtMemoFind $pane.Editor; return $true }
            Close-WtMemoQuick
            [void]$script:ui.Search.Focus(); $script:ui.Search.SelectAll()
            return $true
        }
        'H' {
            if ($shift) { return $false }
            $pane = Get-WtMemoActivePane
            if (-not $pane.Current) { return $false }
            if ($pane.Editor.Mode -eq 'read') {
                Set-WtMemoEditorMode $pane.Editor 'live' -NoFocus
                Set-WtMemoMode 'live'
            }
            Open-WtMemoFind $pane.Editor -Replace
            return $true
        }
        'E' { Switch-WtMemoView; return $true }
        'Backslash' { Split-WtMemoRight; return $true }
        'Slash' { Switch-WtMemoSource; return $true }
    }
    $false
}

# 메모 화면이 떠 있는데 키보드 포커스가 화면 밖(왼쪽 메뉴 · 제목 줄 · 창 자체)에 있을 때 셸이 넘기는 키 (등록 -PageKey).
# 메뉴로 메모를 연 직후 · 창을 다시 켜며 포커스를 되돌리지 못했을 때도 메모 단축키와 찾기 막대 Esc가 먹게 한다(11-22 실사용 5)
function Invoke-WtMemoPageKey([System.Windows.Input.Key]$Key, [System.Windows.Input.ModifierKeys]$Modifiers) {
    if (-not $script:ui.Count) { return $false }
    if (@(Invoke-WtMemoKey $Key $Modifiers)[-1] -eq $true) { return $true }
    $pane = Get-WtMemoActivePane
    if ($Key -eq [System.Windows.Input.Key]::Escape -and $Modifiers -eq [System.Windows.Input.ModifierKeys]::None -and
        $pane -and $pane.Current -and $pane.Editor.Find.Bar.Visibility -eq 'Visible') {
        Close-WtMemoFind $pane.Editor
        return $true
    }
    $false
}

# ---- 화면 만들기 ------------------------------------------------------------------------------

function New-WtMemoView {
    $script:viewStamp = $null
    $script:restored = $false
    $script:quickOpen = $false
    $script:active = 0
    $script:panes = [System.Collections.Generic.List[hashtable]]::new()
    $script:closed = [System.Collections.Generic.List[hashtable]]::new()
    $script:mode = Get-WtMemoModeSetting
    $script:lastMode = $script:mode
    if ($script:mode -ne 'read') { $script:editMode = $script:mode }
    $script:ui = @{}
    if (-not $script:saveTimer) {
        $script:saveTimer = [System.Windows.Threading.DispatcherTimer]::new()
        $script:saveTimer.Interval = [TimeSpan]::FromMilliseconds(800)
        $script:saveTimer.Add_Tick({ [void](Save-WtMemoNow) })
        $script:undoTimer = [System.Windows.Threading.DispatcherTimer]::new()
        $script:undoTimer.Interval = [TimeSpan]::FromSeconds(10)
        $script:undoTimer.Add_Tick({ param($s, $e) $s.Stop(); $script:ui.UndoBar.Visibility = 'Collapsed'; $script:lastDeleted = $null })
    }

    $page = New-WtPage -Fill

    $grid = [System.Windows.Controls.Grid]::new()
    $c1 = [System.Windows.Controls.ColumnDefinition]::new()
    $c1.Width = [System.Windows.GridLength]::Auto
    $c2 = [System.Windows.Controls.ColumnDefinition]::new()
    $c2.Width = [System.Windows.GridLength]::new(1, 'Star')
    $c3 = [System.Windows.Controls.ColumnDefinition]::new()
    $c3.Width = [System.Windows.GridLength]::Auto
    $grid.ColumnDefinitions.Add($c1)
    $grid.ColumnDefinitions.Add($c2)
    $grid.ColumnDefinitions.Add($c3)

    # 왼쪽: 검색 줄 → 조건 칩 → 보기 고르기 → 목록
    if (-not $script:searchTimer) {
        # 입력이 멈춘 뒤에 찾는다. 마지막 글만 찾으므로 빠르게 쳐도 입력이 멈칫하지 않는다
        $script:searchTimer = [System.Windows.Threading.DispatcherTimer]::new()
        $script:searchTimer.Interval = [TimeSpan]::FromMilliseconds(120)
        $script:searchTimer.Add_Tick({ param($s, $e) $s.Stop(); Update-WtMemoList })
    }
    $script:listChips.Clear(); $script:listView = 'normal'; $script:listSaved = $null; $script:listSort = ''; $script:listDir = ''
    $script:listRows = $null; $script:listResult = $null; $script:tocKey = ''
    $ldock = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $ldock 'Memo.ListBody'
    $searchRow = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $searchRow 'Memo.SearchRow'
    $sortButton = New-WtButton '' -Kind Icon -Icon 0xE8CB -ToolTip '정렬'
    $filterButton = New-WtButton '' -Kind Icon -Icon 0xE71C -ToolTip '조건 더하기'
    foreach ($spec in @(@($sortButton, 'sort'), @($filterButton, 'filter'))) {
        $button = $spec[0]
        $button.Tag = $spec[1]
        $button.Margin = [System.Windows.Thickness]::new(4, 0, 0, 0)
        $button.ContextMenu = New-WtHomePinContextMenu
        $button.Add_Click({
                param($s, $e)
                if ($s.Tag -ceq 'sort') { Set-WtMemoSortMenu $s.ContextMenu } else { Set-WtMemoFilterMenu $s.ContextMenu }
                $s.ContextMenu.PlacementTarget = $s; $s.ContextMenu.Placement = 'Bottom'; $s.ContextMenu.IsOpen = $true
            })
        [System.Windows.Controls.DockPanel]::SetDock($button, 'Right')
        [void]$searchRow.Children.Add($button)
    }
    $sb = New-WtSearchBox '찾기'
    $search = $sb.Box
    $search.ToolTip = '제목 · 본문을 찾습니다. #태그 folder:업무 updated:7d 도 씁니다. Enter는 조건을 칩으로 옮깁니다 (Ctrl+Shift+F)'
    $search.Add_TextChanged({
            param($s, $e)
            if ($script:listUpdating) { return }
            if ($s.IsKeyboardFocused) { $script:searchTimer.Stop(); $script:searchTimer.Start() } else { Update-WtMemoList }
        })
    $search.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -eq [System.Windows.Input.Key]::Enter -and $s.Text) { Move-WtMemoQueryToChips; $e.Handled = $true }
            elseif ($e.Key -eq [System.Windows.Input.Key]::Down -and $script:ui.List.Items.Count) {
                $script:ui.List.SelectedIndex = [Math]::Max(0, $script:ui.List.SelectedIndex)
                $item = $script:ui.List.ItemContainerGenerator.ContainerFromIndex($script:ui.List.SelectedIndex)
                if ($item) { [void]$item.Focus() }
                $e.Handled = $true
            }
        })
    [void]$searchRow.Children.Add($sb.Root)
    [System.Windows.Controls.DockPanel]::SetDock($searchRow, 'Top')
    [void]$ldock.Children.Add($searchRow)
    $chips = [System.Windows.Controls.WrapPanel]::new()
    Set-WtStyle $chips 'Memo.Chips'
    $chips.Visibility = 'Collapsed'
    [System.Windows.Controls.DockPanel]::SetDock($chips, 'Top')
    [void]$ldock.Children.Add($chips)
    $viewRow = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $viewRow 'Memo.ViewRow'
    $note = New-WtText '' 'T.CaptionMuted'
    $note.Visibility = 'Collapsed'
    $note.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($note, 'Right')
    [void]$viewRow.Children.Add($note)
    $viewPick = [System.Windows.Controls.Button]::new()
    Set-WtStyle $viewPick 'Memo.ViewPick'
    $viewRowInner = New-WtStack Horizontal 4
    $viewLabel = New-WtText '일반' 'T.Sub'
    $viewLabel.VerticalAlignment = 'Center'
    Set-WtResource $viewLabel 'Foreground' 'B.Text.Secondary'
    $viewChevron = New-WtIcon 0xE70D
    $viewChevron.FontSize = 10
    $viewChevron.VerticalAlignment = 'Center'
    [void]$viewRowInner.Children.Add($viewLabel)
    [void]$viewRowInner.Children.Add($viewChevron)
    $viewPick.Content = $viewRowInner
    $viewPick.ToolTip = '보기 고르기'
    $viewPick.ContextMenu = New-WtHomePinContextMenu
    $viewPick.Add_Click({
            param($s, $e)
            Set-WtMemoViewMenu $s.ContextMenu
            $s.ContextMenu.PlacementTarget = $s; $s.ContextMenu.Placement = 'Bottom'; $s.ContextMenu.IsOpen = $true
        })
    [void]$viewRow.Children.Add($viewPick)
    [System.Windows.Controls.DockPanel]::SetDock($viewRow, 'Top')
    [void]$ldock.Children.Add($viewRow)
    $listArea = [System.Windows.Controls.Grid]::new()
    $listEmpty = New-WtStack Vertical 8
    $listEmpty.HorizontalAlignment = 'Center'; $listEmpty.VerticalAlignment = 'Center'; $listEmpty.Visibility = 'Collapsed'
    [void](Add-WtChild $listEmpty (New-WtText '찾은 메모가 없습니다.' 'T.Sub'))
    $listClear = New-WtButton '조건 지우기' -Kind Link
    $listClear.Add_Click({ Clear-WtMemoFilter })
    [void](Add-WtChild $listEmpty $listClear)
    $list = [System.Windows.Controls.ListBox]::new()
    Set-WtStyle $list 'Memo.List'
    # 공통 한 줄 행과 글자 스타일을 쓰고, 메모의 한 줄 배치만 이 탭에 둔다.
    $rowStyle = [System.Windows.Style]::new([System.Windows.Controls.ListBoxItem], (Get-WtStyleDictionary)['Row'])
    $rowStyle.Setters.Add([System.Windows.Setter]::new([System.Windows.FrameworkElement]::ToolTipProperty, ''))
    # 화면 읽기 이름은 메모 제목(없으면 행 객체 글 「@{Id=…}」이 읽힌다, 11-17 실제 화면 시험). 제목이 빈 메모는 탭 · 목차처럼 「제목 없음」
    $rowStyle.Setters.Add([System.Windows.Setter]::new([System.Windows.Automation.AutomationProperties]::NameProperty, [System.Windows.Data.Binding]::new('Title')))
    $untitled = [System.Windows.DataTrigger]::new()
    $untitled.Binding = [System.Windows.Data.Binding]::new('Title')
    $untitled.Value = ''
    $untitled.Setters.Add([System.Windows.Setter]::new([System.Windows.Automation.AutomationProperties]::NameProperty, '제목 없음'))
    $rowStyle.Triggers.Add($untitled)
    # 툴팁 이벤트는 Direct이므로 가상화로 만든 행 자신에게 연결한다. 표시 내용은 아직 만들지 않는다.
    $rowStyle.Setters.Add([System.Windows.EventSetter]::new([System.Windows.Controls.ToolTipService]::ToolTipOpeningEvent,
        [System.Windows.Controls.ToolTipEventHandler]{ param($s, $e) Open-WtMemoRowToolTip $s }))
    $rowStyle.Setters.Add([System.Windows.EventSetter]::new([System.Windows.Controls.ToolTipService]::ToolTipClosingEvent,
        [System.Windows.Controls.ToolTipEventHandler]{ param($s, $e) $s.ToolTip = '' }))
    $list.ItemContainerStyle = $rowStyle
    $list.ItemTemplate = ConvertFrom-WtXaml @'
<DataTemplate {NS}>
  <DockPanel>
    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" Margin="12,0,0,0" VerticalAlignment="Center">
      <TextBlock Text="&#xE718;" Visibility="{Binding PinShown}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Caption}" Foreground="{DynamicResource B.Text.Tertiary}" Margin="0,0,4,0"/>
      <TextBlock Text="{Binding Stamp}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap"/>
    </StackPanel>
    <TextBlock x:Name="Title" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
  </DockPanel>
  <DataTemplate.Triggers>
    <DataTrigger Binding="{Binding Title}" Value="">
      <Setter TargetName="Title" Property="Text" Value="제목 없음"/>
      <Setter TargetName="Title" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    </DataTrigger>
  </DataTemplate.Triggers>
</DataTemplate>
'@
    $list.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent, [System.Windows.Controls.ScrollChangedEventHandler] {
            param($s, $e)
            if ($e.ExtentHeight -gt 0 -and $e.VerticalOffset + $e.ViewportHeight -ge $e.ExtentHeight - 8) { Add-WtMemoListPage }
        })
    # 클릭 · 방향키: 지금 탭에서 연다
    $list.Add_SelectionChanged({
            param($s, $e)
            if ($script:listUpdating -or -not $s.SelectedItem) { return }
            $memoId = [string]$s.SelectedItem.Id
            if ($memoId -eq (Get-WtMemoCurrentId)) { return }
            if (@(Open-WtMemo $memoId 'here')[-1] -ne $true) { Sync-WtMemoListSelection }
        })
    # Ctrl+클릭 · 가운데 클릭: 새 탭. 우클릭: 대상 줄을 먼저 고르고 메뉴를 연다.
    $list.Add_PreviewMouseDown({
            param($s, $e)
            $c = $null
            try { $c = [System.Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if (-not $c -or -not $c.DataContext) { return }
            $memoId = [string]$c.DataContext.Id
            $ctrlDown = ((Get-WtMemoModifiers) -band [System.Windows.Input.ModifierKeys]::Control) -ne 0
            if ($e.ChangedButton -eq [System.Windows.Input.MouseButton]::Middle -or ($e.ChangedButton -eq [System.Windows.Input.MouseButton]::Left -and $ctrlDown)) {
                [void](Open-WtMemo $memoId 'tab')
                $e.Handled = $true
            } elseif ($e.ChangedButton -eq [System.Windows.Input.MouseButton]::Right) {
                $script:listMenuId = $memoId
                $updating = $script:listUpdating
                $script:listUpdating = $true
                try { $s.SelectedItem = $c.DataContext } finally { $script:listUpdating = $updating }
                $e.Handled = $true
            }
        })
    $list.ContextMenu = New-WtHomePinContextMenu
    $list.Add_ContextMenuOpening({
            param($s, $e)
            $memoId = if ($script:listMenuId) { $script:listMenuId } elseif ($s.SelectedItem) { [string]$s.SelectedItem.Id } else { '' }
            $script:listMenuId = ''
            if (-not $memoId) { $e.Handled = $true; return }
            Set-WtMemoListMenu $s.ContextMenu $memoId
        })
    [void]$listArea.Children.Add($list)
    [void]$listArea.Children.Add($listEmpty)
    [void]$ldock.Children.Add($listArea)
    $left = New-WtSidePanel -Content $ldock -Side Left -Key 'memo.listCollapsed' -Title '메모' -Width 280
    [System.Windows.Controls.Grid]::SetColumn($left, 0)
    [void]$grid.Children.Add($left)
    $listTitle = $left.FindName('Title')
    $listCount = [System.Windows.Documents.Run]::new('')
    $listCount.FontWeight = 'Normal'
    $listCount.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary')
    $listTitle.Inlines.Add($listCount)
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새로 만들기 (Ctrl+N)'
    $add.Add_Click({ [void](Add-WtMemo -Edit) })
    [System.Windows.Controls.DockPanel]::SetDock($add, 'Right')
    $listHeader = $left.FindName('Header')
    $listHeader.Children.Insert(1, $add)

    # 오른쪽: 칸 1~2개 + 사이 경계
    $paneGrid = [System.Windows.Controls.Grid]::new()
    $pc0 = [System.Windows.Controls.ColumnDefinition]::new()
    $pc1 = [System.Windows.Controls.ColumnDefinition]::new()
    $pc2 = [System.Windows.Controls.ColumnDefinition]::new()
    $paneGrid.ColumnDefinitions.Add($pc0)
    $paneGrid.ColumnDefinitions.Add($pc1)
    $paneGrid.ColumnDefinitions.Add($pc2)
    $splitter = [System.Windows.Controls.GridSplitter]::new()
    Set-WtStyle $splitter 'Memo.Splitter'
    $splitter.ToolTip = '끌어서 두 칸의 폭을 바꿉니다'
    $splitter.Add_DragCompleted({
            $w0 = $script:ui.PaneCol0.ActualWidth; $w2 = $script:ui.PaneCol2.ActualWidth
            if ($w0 + $w2 -gt 0) { $script:ratio = $w0 / ($w0 + $w2) }
            Update-WtMemoSplit
            Save-WtMemoTabs
        })
    [System.Windows.Controls.Grid]::SetColumn($splitter, 1)
    [void]$paneGrid.Children.Add($splitter)
    [System.Windows.Controls.Grid]::SetColumn($paneGrid, 1)
    [void]$grid.Children.Add($paneGrid)

    # 오른쪽: 목차. 제목을 누르면 그 자리로 간다
    $toc = [System.Windows.Controls.ListBox]::new()
    Set-WtStyle $toc 'Memo.Toc'
    $toc.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $c = $null
            try { $c = [System.Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if ($c) { Invoke-WtMemoTocPick $c.DataContext }
        })
    $toc.Add_KeyDown({ param($s, $e) if ($e.Key -eq [System.Windows.Input.Key]::Enter -and $s.SelectedItem) { Invoke-WtMemoTocPick $s.SelectedItem; $e.Handled = $true } })
    $right = New-WtSidePanel -Content $toc -Side Right -Key 'memo.tocCollapsed' -Title '목차' -Width 220 -Independent
    [System.Windows.Controls.Grid]::SetColumn($right, 2)
    [void]$grid.Children.Add($right)

    # 실행 취소 막대: 지운 칸 아래에 붙인다. 「'제목' 삭제함 [실행 취소]」에서 넘치는 것은 제목뿐이다:
    # 단추 · 「' 삭제함」을 먼저 오른쪽에 대고 제목이 남는 폭을 쓴다. 막대는 왼쪽 맞춤이라 짧은 제목이면 단추가 글 바로 옆에 온다(11-22 실사용 1)
    $undoBar = [System.Windows.Controls.DockPanel]::new()
    $undoBar.HorizontalAlignment = 'Left'
    $undoBar.Visibility = 'Collapsed'
    $undo = New-WtButton '실행 취소' -Kind Link -Icon 0xE7A7 -ToolTip '삭제 되돌리기'
    $undo.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    $undo.Add_Click({ Restore-WtMemoDeleted })
    [System.Windows.Controls.DockPanel]::SetDock($undo, 'Right')
    [void]$undoBar.Children.Add($undo)
    $undoSuffix = New-WtText "' 삭제함" 'T.Sub'
    $undoSuffix.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($undoSuffix, 'Right')
    [void]$undoBar.Children.Add($undoSuffix)
    $undoText = New-WtText '' 'T.Sub'
    $undoText.VerticalAlignment = 'Center'
    $undoText.TextWrapping = 'NoWrap'
    $undoText.TextTrimming = 'CharacterEllipsis'
    [void]$undoBar.Children.Add($undoText)

    # 빠른 이동 (Ctrl+O): 화면 위에 겹쳐 뜬다
    $qHost = [System.Windows.Controls.Grid]::new()
    Set-WtStyle $qHost 'Memo.QuickHost'
    $qHost.Visibility = 'Collapsed'
    [System.Windows.Controls.Grid]::SetColumnSpan($qHost, 3)
    [System.Windows.Controls.Panel]::SetZIndex($qHost, 1)
    $qShadow = [System.Windows.Controls.Border]::new()
    Set-WtStyle $qShadow 'Overlay.Shadow'
    $qPanel = [System.Windows.Controls.Border]::new()
    Set-WtStyle $qPanel 'Memo.QuickPanel'
    $qDock = [System.Windows.Controls.DockPanel]::new()
    $qsb = New-WtSearchBox '메모 이름으로 이동'
    $qsb.Box.ToolTip = 'Enter 열기 · Ctrl+Enter 새 탭 · Esc 닫기'
    # 툴팁은 칸 위에 띄운다. 기본(마우스 아래)이면 열자마자 첫 결과를 가린다(11-22 실사용 8)
    [System.Windows.Controls.ToolTipService]::SetPlacement($qsb.Box, [System.Windows.Controls.Primitives.PlacementMode]::Top)
    $qsb.Box.Add_TextChanged({ Update-WtMemoQuickResults })
    [System.Windows.Controls.DockPanel]::SetDock($qsb.Root, 'Top')
    [void]$qDock.Children.Add($qsb.Root)
    $qList = [System.Windows.Controls.ListBox]::new()
    Set-WtStyle $qList 'Memo.QuickList'
    $qList.Focusable = $false
    $qList.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $c = $null
            try { $c = [System.Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if (-not $c) { return }
            $s.SelectedItem = $c.DataContext
            Invoke-WtMemoQuickPick -NewTab:(((Get-WtMemoModifiers) -band [System.Windows.Input.ModifierKeys]::Control) -ne 0)
            $e.Handled = $true
        })
    [void]$qDock.Children.Add($qList)
    $qPanel.Child = $qDock
    [void]$qHost.Children.Add($qShadow)
    [void]$qHost.Children.Add($qPanel)
    $qHost.Add_IsKeyboardFocusWithinChanged({ param($s, $e) if (-not $e.NewValue -and $script:quickOpen) { Close-WtMemoQuick } })
    [void]$grid.Children.Add($qHost)
    [void]$page.Panel.Children.Add($grid)

    # 빠른 이동 밖을 누르면 닫는다
    $page.Root.Add_PreviewMouseDown({ if ($script:quickOpen -and -not $script:ui.Quick.Host.IsMouseOver) { Close-WtMemoQuick } })
    # 메모 화면 안 단축키
    $page.Root.Add_PreviewKeyDown({
            param($s, $e)
            $key = if ($e.Key -eq [System.Windows.Input.Key]::System) { $e.SystemKey } else { $e.Key }
            $r = Invoke-WtMemoKey $key (Get-WtMemoModifiers)
            if (@($r)[-1] -eq $true) { $e.Handled = $true }
        })

    $script:ui = @{
        Search = $search; List = $list; PaneGrid = $paneGrid; PaneCol0 = $pc0; PaneCol1 = $pc1; PaneCol2 = $pc2; Splitter = $splitter
        UndoBar = $undoBar; UndoText = $undoText; Add = $add; Chips = $chips; ViewLabel = $viewLabel; ListNote = $note; ListCount = $listCount
        ListEmpty = $listEmpty; Toc = $toc; ListPanel = $left; TocPanel = $right; FilterButton = $filterButton; SortButton = $sortButton; ViewPick = $viewPick
        Quick = @{ Host = $qHost; Box = $qsb.Box; List = $qList }
    }
    [void](Add-WtMemoPane)
    $page.Root
}

function Update-WtMemoView {
    if (-not (Save-WtMemoNow)) { return }
    $stamp = Get-WtMemoViewStamp
    if ($script:viewStamp -cne $stamp) {
        $script:rowCache.Clear()
        $script:firstMemoList = $true
        $reusePrepared = $script:preparedMemo -and [object]::ReferenceEquals($script:preparedMemo.Document, $script:memoStore.Doc) -and
            $stamp -ceq "$($script:shortcutStamp)|$([datetime]::Today.Ticks)"
        if (-not $reusePrepared) { $loaded = @(Get-WtMemoItems) }
        # if 결과로 받으면 항목 하나짜리 배열이 풀리므로 분기 안에서 목록을 대입한다.
        if ($script:preparedMemo) { $script:items = @($script:preparedMemo.Items) }
        else { $script:items = @(Get-WtMemoSorted $loaded) }
        Start-WtMemoIndexBuild
        $present = @{}
        foreach ($item in $script:items) { $present[$item.id] = $true }
        foreach ($k in @($script:rowCache.Keys)) { if (-not $present.ContainsKey($k)) { $script:rowCache.Remove($k) } }
        $script:viewStamp = $stamp
        if ($script:restored) {
            # 밖에서 바뀌었다 (예전 데이터 다시 가져오기 등): 없어진 메모의 탭을 닫고 열린 칸을 다시 채운다
            foreach ($p in @($script:panes)) {
                foreach ($t in @($p.Tabs)) { if (-not $present.ContainsKey([string]$t.Id)) { Close-WtMemoTabsFor $t.Id } }
            }
            foreach ($p in $script:panes) { Save-WtMemoPaneState $p; Show-WtMemoPane $p }
            Update-WtMemoTabTexts
            Save-WtMemoTabs
        }
    }
    if (-not $script:restored) { Restore-WtMemoTabs }
    Update-WtMemoList
    Start-WtMemoQueryWarmUp
}

# 첫 찾기가 느리지 않게 메모 화면이 뜬 뒤 쉬는 틈에 한 번 돌려 둔다. 앱을 켤 때 돌리면 창이 약 0.9초 늦게 뜬다
function Start-WtMemoQueryWarmUp {
    if ($script:queryWarmAsked -or -not $script:ui.List) { return }
    $script:queryWarmAsked = $true
    [void]$script:ui.List.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ApplicationIdle, [Action] { try { Initialize-WtMemoQueryRuntime } catch { } })
}

# 바로 가기의 메모가 남아 있는지. 홈을 그릴 때 줄마다 불리므로 memo.json이 바뀌었을 때만 다시 읽고,
# 메모 화면이 같은 내용을 들고 있으면 파일을 읽지 않는다.
# 다시 읽을 때는 저장 핸들도 함께 바꾼다. id 확인에는 편집용 항목 사본이 필요하지 않다.
function Update-WtMemoShortcutCache {
    $stamp = Get-WtStoreStamp 'memo'
    if ($script:shortcutIds -and $script:shortcutStamp -ceq $stamp) { return }
    $fresh = $script:viewStamp -ceq "$stamp|$([datetime]::Today.Ticks)"
    if ($fresh) { $items = $script:items }
    else {
        Read-WtMemoStore
        $items = if ($script:preparedMemo) { $script:preparedMemo.Live } else { Get-WtMemoLiveItems $script:memoStore.Items }
    }
    $script:shortcutIds = [Collections.Generic.HashSet[string]]::new([Collections.Generic.IEnumerable[string]](Get-WtMemoIdArray $items), [StringComparer]::Ordinal)
    $script:shortcutItems = $items
    $script:shortcutTitles = $null
    $script:shortcutStamp = $stamp
}

function Test-WtMemoShortcut([string]$Key) {
    Update-WtMemoShortcutCache
    $script:shortcutIds.Contains($Key)
}

# 바로 가기에 쓸 지금 제목. 연 뒤 이름을 바꿨으면 바뀐 이름, 제목이 빈 메모는 탭 · 목록처럼 「제목 없음」. 없는 메모는 $null
function Get-WtMemoShortcutTitle([string]$Key) {
    Update-WtMemoShortcutCache
    if (-not $script:shortcutTitles) {
        $titles = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
        foreach ($m in @($script:shortcutItems)) { if ($null -ne $m) { $titles[[string]$m.id] = [string]$m.title } }
        $script:shortcutTitles = $titles
    }
    $title = $null
    if (-not $script:shortcutTitles.TryGetValue($Key, [ref]$title)) { return $null }
    if ($title) { $title } else { '제목 없음' }
}

# ---- 다른 탭과 잇기 (일정 2단계, 설계 13.5). 코어 등록 목록 -Related로만 불린다 ----------------------

$script:relatedMap = $null    # id → 메모 (memo.json 표식이 바뀔 때만 다시 만든다. 일정 줄마다 불림)
$script:relatedStamp = ''
$script:memoWindows = @{}     # id → 새 창 (메모마다 하나)

function Test-WtMemoViewFresh { [bool]$script:ui.Count -and $script:viewStamp -ceq "$(Get-WtStoreStamp 'memo')|$([datetime]::Today.Ticks)" }

# 지금 메모 목록(지운 것 빼고). 메모 화면이 같은 내용을 들고 있으면 파일을 읽지 않는다
function Get-WtMemoRelatedLive {
    if (Test-WtMemoViewFresh) { return , @($script:items) }
    Read-WtMemoStore
    $live = if ($script:preparedMemo) { $script:preparedMemo.Live } else { Get-WtMemoLiveItems $script:memoStore.Items }
    , @($live)
}

function Get-WtMemoRelatedMap {
    $stamp = Get-WtStoreStamp 'memo'
    if ($script:relatedMap -and $script:relatedStamp -ceq $stamp -and -not ($script:ui.Count -and -not [object]::ReferenceEquals($script:relatedItems, $script:items) -and (Test-WtMemoViewFresh))) { return $script:relatedMap }
    $map = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    $live = Get-WtMemoRelatedLive
    foreach ($m in $live) { if ($m -and [string]$m.id) { $map[[string]$m.id] = $m } }
    $script:relatedMap = $map; $script:relatedStamp = $stamp; $script:relatedItems = $script:items
    $map
}

# 지운 메모의 제목. 지운 표시가 남은 원자료에서 찾고, 90일이 지나 내용이 비었으면 「지운 메모」
function Get-WtMemoDeletedTitle([string]$Id) {
    if ($script:memoStore) {
        foreach ($i in @($script:memoStore.Items)) {
            if ((Test-WtRecordObject $i) -and [string](Get-WtField $i 'id') -ceq $Id) { $t = [string](Get-WtField $i 'title'); if ($t) { return $t } }
        }
    }
    '지운 메모'
}

# Find: 키마다 @{ Key; Title; Sub; Missing }
function Find-WtMemoRelated([string[]]$Keys) {
    $map = Get-WtMemoRelatedMap
    foreach ($key in @($Keys)) {
        if (-not $key) { continue }
        $m = $null
        if ($map.TryGetValue($key, [ref]$m)) {
            $title = if ([string]$m.title) { [string]$m.title } else { '제목 없음' }
            [pscustomobject]@{ Key = $key; Title = $title; Sub = "수정일 $(Format-WtMemoTime ([string]$m.updated))"; Missing = $false }
        } else { [pscustomobject]@{ Key = $key; Title = (Get-WtMemoDeletedTitle $key); Sub = ''; Missing = $true } }
    }
}

# New: 메모 저장 통로로 새 메모를 앞에 넣고 id를 돌려준다. Seed = @{ Template = blank | call; Title; Subject }
function Get-WtMemoTemplateBody([string]$Template, [string]$Subject) {
    if ($Template -cne 'call') { return '' }
    @("## 통화: <상대> · $Subject", '- [ ] 할 말 1', '- [ ] 할 말 2', '', '들은 것:', '', '다음 할 일:', '') -join "`r`n"
}
function New-WtMemoRelated($Seed) {
    if ($script:ui.Count -and -not (Save-WtMemoNow)) { throw '고치던 메모를 먼저 저장하지 못했습니다.' }
    if ($script:ui.Count -and -not (Test-WtMemoViewFresh)) { Update-WtMemoView }
    $body = Get-WtMemoTemplateBody ([string]$Seed.Template) ([string]$Seed.Subject)
    $m = New-WtMemo
    $m.title = ([string]$Seed.Title).Trim(); $m.body = $body; $m.tags = @(Get-WtMemoTags $body)
    $base = if ($script:ui.Count) { @($script:items) } else { @(Get-WtMemoItems) }
    $next = @($m) + $base
    Save-WtMemoItems $next
    if ($script:ui.Count) {
        $script:items = $next
        $script:viewStamp = Get-WtMemoViewStamp
        Update-WtMemoIndexItem $m
        Update-WtMemoList
    }
    $script:relatedMap = $null
    [string]$m.id
}

# 새 창의 할 일 체크: 고치던 칸을 먼저 저장하고, 그 줄의 [ ] ↔ [x]만 바꿔 저장한다. 줄 바꿈 모양은 그대로 둔다
function Set-WtMemoTaskLine([string]$Id, [int]$Line) {
    if ($script:ui.Count) {
        if (-not (Save-WtMemoNow)) { throw '고치던 메모를 먼저 저장하지 못했습니다.' }
        if (-not (Test-WtMemoViewFresh)) { Update-WtMemoView }
    }
    $items = if ($script:ui.Count) { @($script:items) } else { @(Get-WtMemoItems) }
    $index = -1
    for ($i = 0; $i -lt $items.Count; $i++) { if ([string]$items[$i].id -ceq $Id) { $index = $i; break } }
    if ($index -lt 0) { throw '메모를 찾을 수 없습니다. 지웠는지 확인하세요.' }
    $memo = $items[$index]
    $lines = ([string]$memo.body) -split "`n"
    $target = $Line - 1
    $match = if ($target -ge 0 -and $target -lt $lines.Count) { [regex]::Match($lines[$target], '^(\s*(?:>\s*)*(?:[-*+]|\d{1,9}[.)])\s+\[)([ xX])\]') } else { $null }
    if (-not $match -or -not $match.Success) { throw '할 일 줄을 찾지 못했습니다. 메모가 바뀌었으면 창을 다시 여세요.' }
    $mark = if ($match.Groups[2].Value -eq ' ') { 'x' } else { ' ' }
    $lines[$target] = $lines[$target].Substring(0, $match.Groups[2].Index) + $mark + $lines[$target].Substring($match.Groups[2].Index + 1)
    $copy = Copy-WtItem $memo
    [void](Set-WtMemoContent $copy ([string]$memo.title) ($lines -join "`n"))
    $next = [object[]]$items.Clone(); $next[$index] = $copy
    Save-WtMemoItems $next
    if ($script:ui.Count) {
        $script:items = @(Get-WtMemoSorted $next)
        $script:viewStamp = Get-WtMemoViewStamp
        Update-WtMemoIndexItem $copy
        foreach ($p in $script:panes) { if ($p.Current -and [string]$p.Current.Id -ceq $Id) { Update-WtMemoPaneContent $p } }
        Update-WtMemoTabTexts; Update-WtMemoList; Update-WtMemoToc
    }
    $script:relatedMap = $null
    $copy
}

# Pick: 메모 고르기 창(모달). 이미 붙은 메모(Exclude)는 흐리게 두고 고를 수 없다. 고른 id 또는 $null
function Show-WtMemoPicker([string[]]$Exclude) {
    $live = Get-WtMemoRelatedLive
    $index = if (Test-WtMemoViewFresh) { Get-WtMemoIndex } else {
        $folders = try { @(Get-WtMemoFolders $script:memoStore) } catch { @() }
        New-WtMemoIndex @($live) -Folders $folders
    }
    $modal = New-WtModal '메모 고르기'
    $search = New-WtSearchBox '찾기'
    $grid = [Windows.Controls.Grid]::new()
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Memo.PickList'
    [Windows.Automation.AutomationProperties]::SetName($list, '메모 목록'); [Windows.Automation.AutomationProperties]::SetName($search.Box, '메모 찾기')
    $empty = New-WtText '찾은 메모가 없습니다.' 'Memo.PickEmpty'; $empty.Visibility = 'Collapsed'
    [void]$grid.Children.Add($list); [void]$grid.Children.Add($empty)
    [void](Add-WtChild $modal.Body $search.Root); [void](Add-WtChild $modal.Body $grid)
    $attach = New-WtButton '붙이기' Primary; $attach.IsDefault = $false
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    [void](Add-WtChild $modal.Buttons $attach); [void](Add-WtChild $modal.Buttons $cancel)
    $ctx = @{ Index = $index; Excluded = [Collections.Generic.HashSet[string]]::new([string[]]@($Exclude | Where-Object { $_ }), [StringComparer]::Ordinal)
        List = $list; Empty = $empty; Error = $modal.Error; Box = $search.Box; Window = $modal.Window; Attach = $attach; Result = $null; Timer = $null }
    $timer = [Windows.Threading.DispatcherTimer]::new(); $timer.Interval = [TimeSpan]::FromMilliseconds(120); $timer.Tag = $ctx; $ctx.Timer = $timer
    $timer.Add_Tick({ param($s, $e) $s.Stop(); Update-WtMemoPickList $s.Tag })
    foreach ($el in $list, $attach, $modal.Window) { $el.Tag = $ctx }
    # 찾기 칸의 Tag는 예시 글자(New-WtSearchBox)가 쓰므로, 찾기 칸 처리는 창의 Tag(ctx)를 쓴다
    $search.Box.Add_TextChanged({ param($s, $e) $c = [Windows.Window]::GetWindow($s).Tag; $c.Timer.Stop(); $c.Timer.Start() })
    $search.Box.Add_PreviewKeyDown({
            param($s, $e)
            $c = [Windows.Window]::GetWindow($s).Tag
            if ($e.Key -eq [Windows.Input.Key]::Down -and $c.List.Items.Count) { $e.Handled = $true; Move-WtMemoPickFocus $c }
            elseif ($e.Key -eq [Windows.Input.Key]::Enter) { $e.Handled = $true; $c.Timer.Stop(); Update-WtMemoPickList $c; Complete-WtMemoPick $c }
        })
    $list.Add_SelectionChanged({ param($s, $e) $s.Tag.Attach.IsEnabled = $null -ne $s.SelectedItem -and $s.SelectedItem.Selectable })
    $list.Add_MouseDoubleClick({ param($s, $e) Complete-WtMemoPick $s.Tag })
    $list.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq [Windows.Input.Key]::Enter) { $e.Handled = $true; Complete-WtMemoPick $s.Tag } })
    $attach.Add_Click({ param($s, $e) Complete-WtMemoPick $s.Tag })
    $modal.Window.Add_Loaded({ param($s, $e) [void]$s.Tag.Box.Focus() })
    $modal.Window.Add_Closed({ param($s, $e) $s.Tag.Timer.Stop() })
    Update-WtMemoPickList $ctx
    [void]$modal.Window.ShowDialog()
    $ctx.Result
}
function Update-WtMemoPickList($Ctx) {
    $found = Find-WtMemo -Index $Ctx.Index -Query ([string]$Ctx.Box.Text) -First 50 -SnippetLimit 50 -SkipBacklinks
    if (-not $found.Success) {
        # 쓰다 만 식은 앞 목록을 그대로 두고 이유만 보인다
        $Ctx.Error.Text = "찾기 식을 확인하세요. $($found.Error.Reason)"; $Ctx.Error.Visibility = 'Visible'; return
    }
    $Ctx.Error.Visibility = 'Collapsed'
    $rows = @(foreach ($r in @($found.Items)) {
            $id = [string]$r.Id; $linked = $Ctx.Excluded.Contains($id)
            $snippet = Get-WtMarkdownSnippet ([string]$r.Snippet)
            $stamp = Format-WtMemoTime ([string]$r.Updated)
            [pscustomobject]@{ Id = $id; Title = $(if ([string]$r.Title) { [string]$r.Title } else { '제목 없음' }); Sub = $(if ($snippet) { "$stamp · $snippet" } else { $stamp })
                Linked = $linked; LinkedShown = $(if ($linked) { 'Visible' } else { 'Collapsed' }); Selectable = -not $linked }
        })
    $Ctx.List.ItemsSource = $rows
    $Ctx.Empty.Visibility = if ($rows.Count) { 'Collapsed' } else { 'Visible' }
    $Ctx.List.SelectedItem = @($rows | Where-Object Selectable | Select-Object -First 1)[0]
    $Ctx.Attach.IsEnabled = $null -ne $Ctx.List.SelectedItem
}
function Move-WtMemoPickFocus($Ctx) {
    $item = $Ctx.List.SelectedItem
    if (-not $item) { return }
    $Ctx.List.ScrollIntoView($item); $Ctx.List.UpdateLayout()
    $container = $Ctx.List.ItemContainerGenerator.ContainerFromItem($item)
    if ($container) { [void]$container.Focus() }
}
function Complete-WtMemoPick($Ctx) {
    $item = $Ctx.List.SelectedItem
    if (-not $item -or -not $item.Selectable) { return }
    $Ctx.Result = [string]$item.Id
    $Ctx.Window.DialogResult = $true
}

# Window: 읽기 보기 새 창. 메모마다 하나이고, 같은 메모를 다시 열면 그 창을 앞으로 가져온다
function Show-WtMemoWindow([string]$Id) {
    if ($script:memoWindows.ContainsKey($Id)) {
        $w = $script:memoWindows[$Id]
        if ($w.Window.IsVisible) {
            if ($w.Window.WindowState -eq 'Minimized') { $w.Window.WindowState = 'Normal' }
            Update-WtMemoWindow $w; [void]$w.Window.Activate(); return $w
        }
        $script:memoWindows.Remove($Id)
    }
    if (-not (Get-WtMemoRelatedMap).ContainsKey($Id)) { throw '메모를 찾을 수 없습니다. 지웠는지 확인하세요.' }
    $side = New-WtSideWindow '메모'
    $w = @{ Id = $Id; Window = $side.Window; Title = $side.Title; Shown = '' }
    [void]$side.ToolLeft.Children.Add((New-WtText ([string][char]0xE736) 'SideWindow.ToolIcon'))
    [void]$side.ToolLeft.Children.Add((New-WtText '읽기 보기' 'SideWindow.ToolText'))
    $open = New-WtButton '메모 탭에서 열기'; $open.Tag = $w; $w.Open = $open
    $open.Add_Click({
            param($s, $e)
            Open-WtPage -Id 'memo' -Args @{ Key = $s.Tag.Id }
            $main = Get-WtWindow; if ($main) { [void]$main.Activate() }
        })
    [void]$side.ToolRight.Children.Add($open)
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $text = New-WtStack; Set-WtStyle $text 'MemoWindow.Text'; $w.Text = $text
    $w.Heading = New-WtText '' 'MemoWindow.Title'; $w.Meta = New-WtText '' 'MemoWindow.Meta'
    $w.View = New-WtMarkdownView -OnTask { param($line, $el) Invoke-WtMemoWindowTask ([string]$el.Tag.State.MemoId) $line }
    $w.View.Tag.MemoId = $Id
    foreach ($child in $w.Heading, $w.Meta, $w.View) { [void]$text.Children.Add($child) }
    $scroll.Content = $text; $side.Body.Child = $scroll
    $side.Window.Tag = $w
    $side.Window.Add_Activated({ param($s, $e) try { Update-WtMemoWindow $s.Tag } catch { } })
    $side.Window.Add_SizeChanged({ param($s, $e) Set-WtStyle $s.Tag.Text $(if ($s.ActualWidth -lt 480) { 'MemoWindow.TextNarrow' } else { 'MemoWindow.Text' }) })
    $side.Window.Add_Closed({ param($s, $e) $script:memoWindows.Remove($s.Tag.Id) })
    Update-WtMemoWindow $w
    $script:memoWindows[$Id] = $w
    $side.Window.Show()
    $w
}
# 메모가 바뀌었으면 다시 그린다(창이 다시 활성화될 때). 지운 메모면 그렇다고 쓰고 [메모 탭에서 열기]를 끈다
function Update-WtMemoWindow($W) {
    $m = $null
    if (-not (Get-WtMemoRelatedMap).TryGetValue($W.Id, [ref]$m)) {
        if ($W.Shown -ceq 'missing') { return }
        $W.Shown = 'missing'; $W.Meta.Text = '지운 메모입니다.'; Set-WtMarkdownText $W.View ''
        $W.Open.IsEnabled = $false; $W.Open.ToolTip = '지운 메모입니다.'; [Windows.Controls.ToolTipService]::SetShowOnDisabled($W.Open, $true)
        return
    }
    $key = "$($m.updated)|$($m.rev)|$($m.title)|$(([string]$m.body).Length)"
    if ($W.Shown -ceq $key) { return }
    $W.Shown = $key
    $title = if ([string]$m.title) { [string]$m.title } else { '제목 없음' }
    $W.Window.Title = $title; $W.Title.Text = $title; $W.Heading.Text = $title
    $W.Meta.Text = "수정일 $(Format-WtMemoTime ([string]$m.updated))"
    $W.Open.IsEnabled = $true; $W.Open.ToolTip = $null
    Set-WtMarkdownText $W.View ([string]$m.body)
}
function Invoke-WtMemoWindowTask([string]$Id, [int]$Line) {
    [void](Set-WtMemoTaskLine $Id $Line)
    if ($script:memoWindows.ContainsKey($Id)) { Update-WtMemoWindow $script:memoWindows[$Id] }
}

# 다른 탭이 메모 탭을 열 때(Open-WtPage memo @{ Key; Edit }). Edit면 읽기 보기를 편집 보기로 바꾸고 제목 칸으로
function Open-WtMemoFromArgs($OpenArgs) {
    if (-not $OpenArgs.Key -or -not (Get-WtMemoById ([string]$OpenArgs.Key))) { return }
    Clear-WtMemoFilter
    [void](Open-WtMemo ([string]$OpenArgs.Key))
    if ($OpenArgs.Edit) {
        if ($script:mode -eq 'read') { Set-WtMemoMode $script:editMode }
        $p = Get-WtMemoActivePane
        if ($p) { [void]$p.TitleBox.Focus() }
    }
}

# ---- 빠른 메모 (바로 가기 키 → 코어 빠른 적기 -QuickCapture → 이 탭) ------------------------------------
# 작은 창(core\Ui.psm1 New-WtCaptureWindow) 하나에 메모장처럼 탭을 둔다. 탭 하나 = 빠른 메모 하나(메모 탭의 메모 그대로).
#   제목은 늘 「20261125-091230-빠른메모」(그 탭에 쓰기 시작한 시각), 적은 글은 첫 줄까지 모두 본문이고 폴더 「빠른 메모」에 넣는다.
#   탭 글자는 본문에서 글이 있는 첫 줄이다(마크다운 표지는 뗀다). 빈 탭은 메모를 만들지 않고, 만들었다 비우면 지운다(메모 탭의 빈 메모 규칙).
#   탭을 닫아도(X · Ctrl+W · 가운데 클릭) 메모는 남는다. 부를 때마다(바로 가기 키 · Ctrl+Shift+M) 빈 새 탭에 커서를 둔다: 옛 글에 새 글이 섞이지 않게.
#   새 탭 · 찾아 연 탭은 맨 왼쪽에 넣는다(왼쪽이 최근). 열어 둔 탭 · 창 크기 · 글자 크기는 설정 memo.quick = @{ tabs; width; height; zoom }에 남긴다.
#   「빠른 메모 전부」 = 폴더가 「빠른 메모」인 메모 + 제목이 옛 무늬(숫자8-숫자6-빠른메모)인 메모. Ctrl+O 목록이 여기서 찾는다.
# 쉬면 1초 뒤 · Ctrl+S · 탭을 옮길 때 · 닫을 때 저장한다. 메모 화면이 떠 있으면 목록 · 색인 · 같은 메모를 연 칸도 같이 고친다.
# 탭마다 글 칸(TextBox)이 따로다: 탭을 옮길 때 포커스를 새 칸에 먼저 주어 옛 칸의 한글 조합이 그 칸에 맺힌 뒤에 숨기고 저장한다.
# 이벤트 처리기는 $script:capture만 쓴다

# 떠 있는 빠른 메모 창 @{ Window; Frame; Tabs; Current; Boxes; Strip; Scroll; ScrollLeft; ScrollRight; BarGrid; Add; Tools; Status; Open; Timer; Quick; … }
# 탭 @{ Id(없으면 아직 메모가 아님); Saved(저장한 글); Started; Dirty; HasText; Error; Label; Box; Button; Text; Close; … }
$script:capture = $null
$script:captureShow = { param($Window) $Window.Show() }             # 검사가 바꿔 끼운다(창을 띄우지 않게)
$script:captureClose = { param($Window) $Window.Close() }
$script:captureArea = { [System.Windows.SystemParameters]::WorkArea }
$script:captureOpenPage = { param($Id) Show-WtMainWindow; Open-WtPage -Id 'memo' -Args @{ Key = $Id; Edit = $true } }
# 창을 띄운 뒤로 미루는 일(열어 둔 탭 불러오기: 창이 먼저 뜨게). 검사는 바로 부르게 바꿔 끼운다
$script:captureLater = { param($Window, [scriptblock]$Action) [void]$Window.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]$Action) }
$script:captureFolder = 'quick'          # 폴더 id. 이름은 「빠른 메모」
$script:captureFolderName = '빠른 메모'
$script:captureTitle = [regex]::new('\A[0-9]{8}-[0-9]{6}-빠른메모\z')
# 탭 글자에서 떼는 줄 앞 표지: 제목 # · 인용 > · 목록 - * + · 할 일 [ ] · 번호 1. (겹쳐 있어도)
$script:captureMarks = [regex]::new('\A(?:\s*(?:#{1,6}\s+|>\s?|[-*+]\s+\[[ xX]\]\s+|[-*+]\s+|[0-9]{1,9}[.)]\s+))+')
$script:captureBare = [regex]::new('\A(?:[-*_=#>`~\s]*|(?:```|~~~).*)\z')   # 글 없이 기호뿐인 줄(---) · 코드 블록을 여닫는 줄(```powershell)
$script:captureBreaks = [char[]]"`r`n"
$script:captureZooms = 80, 90, 100, 110, 125, 150, 175, 200   # 글자 크기 단계(%)
Register-WtSettingDefault 'memo.quick' $null

# ---- 빠른 메모: 화면 없이 ----

# 탭 · 목록에 보일 글: 본문에서 글이 있는 첫 줄. 줄 앞 마크다운 표지는 떼고 탭 문자는 공백으로. 없으면 빈 글
function Get-WtMemoCaptureLabel([string]$Body, [int]$Max = 200) {
    $at = 0; $n = $Body.Length
    while ($at -lt $n) {
        $end = $Body.IndexOfAny($script:captureBreaks, $at)
        if ($end -lt 0) { $end = $n }
        if ($end -gt $at) {
            $line = $script:captureMarks.Replace($Body.Substring($at, $end - $at).Replace("`t", ' '), '').Trim()
            if ($line -and -not $script:captureBare.IsMatch($line)) {
                if ($line.Length -gt $Max) {
                    if ([char]::IsHighSurrogate($line[$Max - 1])) { $Max-- }   # 글자 쌍은 쪼개지 않는다
                    $line = $line.Substring(0, $Max)
                }
                return $line
            }
        }
        $at = $end + 1
    }
    ''
}

# 빠른 메모인지: 폴더가 「빠른 메모」이거나 제목이 옛 무늬
function Test-WtMemoCaptureItem($Memo) {
    [string]$Memo.folder -ceq $script:captureFolder -or $script:captureTitle.IsMatch([string]$Memo.title)
}

# 찾아 열기 결과: 빠른 메모 가운데 띄어 쓴 낱말이 본문에 모두 든 것(받은 순서 그대로 = 최근 고친 순)
function Find-WtMemoCaptureItems([object[]]$Items, [string]$Query, [int]$Limit = 50) {
    $words = @($Query -split '\s+' | Where-Object { $_ })
    $count = 0
    foreach ($m in $Items) {
        if (-not (Test-WtMemoCaptureItem $m)) { continue }
        $body = [string]$m.body; $hit = $true
        foreach ($w in $words) { if ($body.IndexOf($w, [StringComparison]::OrdinalIgnoreCase) -lt 0) { $hit = $false; break } }
        if (-not $hit) { continue }
        $m
        if (++$count -ge $Limit) { break }
    }
}

# 지금 메모 목록. 메모 화면이 떠 있으면 고치던 것을 저장하고 새로 읽은 그 목록, 아니면 파일에서 읽는다
function Get-WtMemoCaptureItems {
    if ($script:ui.Count) {
        if (-not (Save-WtMemoNow)) { throw '메모 탭에서 고치던 메모를 먼저 저장하지 못했습니다.' }
        if (-not (Test-WtMemoViewFresh)) { Update-WtMemoView }
        return , @($script:items)
    }
    , @(Get-WtMemoItems)
}

# 폴더 「빠른 메모」가 없으면 만든다(맨 뒤 순서). 만들지 못해도 메모 쓰기는 막지 않는다: 제목 무늬로도 빠른 메모를 알아본다
function Confirm-WtMemoCaptureFolder {
    try {
        if (-not $script:memoStore) { $script:memoStore = Open-WtMemoStore }
        $folders = @(Get-WtMemoFolders $script:memoStore)
        $order = 0
        foreach ($f in $folders) {
            if ([string](Get-WtField $f 'id') -ceq $script:captureFolder) { return $true }
            $o = Get-WtField $f 'order'
            if ($o -is [ValueType] -and [double]$o -gt $order) { $order = [long]$o }
        }
        $new = [pscustomobject]@{ id = $script:captureFolder; name = $script:captureFolderName; order = $order + 10; created = $null }
        $script:memoStore = Save-WtMemoFolders -Folders (@($folders) + @($new)) -Store $script:memoStore
        $all = @(Get-WtMemoFolders $script:memoStore)
        if ($script:memoIndex) { $script:memoIndex.Folders = $all }
        if ($script:indexBuild) { $script:indexBuild.Index.Folders = $all }
        $true
    } catch { $false }
}

# ---- 빠른 메모: 탭 ----

function New-WtMemoCaptureTab([string]$Id = '', [string]$Body = '') {
    @{ Id = $Id; Saved = $Body; Started = (Get-Date); Dirty = $false; HasText = [bool]$Body.Trim(); Error = ''; Seen = $false
        Label = (Get-WtMemoCaptureLabel $Body); Box = $null; Button = $null; Text = $null; Close = $null; Style = ''; NaturalKey = ''; Natural = [double]::NaN }
}

function Get-WtMemoCaptureTabText($Tab) { if ($Tab.Box) { [string]$Tab.Box.Text } else { [string]$Tab.Saved } }

# 아직 메모가 아니고 글도 없는 탭
function Test-WtMemoCaptureTabEmpty($Tab) { -not $Tab.Id -and -not (Get-WtMemoCaptureTabText $Tab).Trim() }

# 탭의 글 칸. 처음 고를 때 만든다(불러온 탭마다 만들어 두지 않는다)
function Get-WtMemoCaptureBox($Tab) {
    if ($Tab.Box) { return $Tab.Box }
    $q = $script:capture
    $box = [System.Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Capture.Box'
    [System.Windows.Automation.AutomationProperties]::SetName($box, '빠른 메모 내용')
    $box.Text = [string]$Tab.Saved
    $box.Visibility = 'Collapsed'
    $box.Tag = $Tab
    $box.Add_TextChanged({ param($s, $e) Invoke-WtMemoCaptureChanged $s.Tag })
    # Ctrl+휠: 글자 크기
    $box.Add_PreviewMouseWheel({
            param($s, $e)
            if (((Get-WtMemoModifiers) -band [System.Windows.Input.ModifierKeys]::Control) -eq 0) { return }
            $e.Handled = $true
            Step-WtMemoCaptureZoom $(if ($e.Delta -gt 0) { 1 } else { -1 })
        })
    [void]$q.Boxes.Children.Add($box)
    $Tab.Box = $box
    Set-WtMemoCaptureBoxZoom $box
    $box
}

function Invoke-WtMemoCaptureChanged($Tab) {
    $q = $script:capture
    if (-not $q -or $q.Loading) { return }
    $text = [string]$Tab.Box.Text
    $Tab.Dirty = $true; $Tab.Error = ''; $q.Fault = ''
    $Tab.HasText = -not [string]::IsNullOrWhiteSpace($text)
    $q.Timer.Stop(); $q.Timer.Start()
    Update-WtMemoCaptureTabLabel $Tab $text
    Update-WtMemoCaptureStatus
}

# 탭 글자 · 툴팁. 글이 없으면 「새 메모」. 글자가 바뀌었을 때만 탭 줄을 다시 맞춘다
function Update-WtMemoCaptureTabLabel($Tab, [string]$Body) {
    $label = Get-WtMemoCaptureLabel $Body
    if ($label -ceq $Tab.Label -and $Tab.Text -and $Tab.Text.Text) { return }
    $Tab.Label = $label
    if (-not $Tab.Text) { return }
    $name = if ($label) { $label } else { '새 메모' }
    $Tab.Text.Text = if ($name.Length -gt 80) { $name.Substring(0, $(if ([char]::IsHighSurrogate($name[79])) { 79 } else { 80 })) } else { $name }
    $Tab.Button.ToolTip = $name
    [System.Windows.Automation.AutomationProperties]::SetName($Tab.Button, $name)
    Update-WtMemoCaptureTabFit
}

# 탭 하나(메모 탭 줄과 같은 모양). 누르면 고르고, X · 가운데 클릭은 탭만 닫는다(메모는 남는다). 우클릭: 메모 탭에서 열기 ─ 닫기 ─ 삭제
function New-WtMemoCaptureTabButton($Tab) {
    $b = [System.Windows.Controls.Button]::new()
    Set-WtStyle $b 'Memo.Tab'
    $b.Tag = $Tab
    $row = [System.Windows.Controls.DockPanel]::new()
    $x = [System.Windows.Controls.Button]::new()
    Set-WtStyle $x 'Memo.TabClose'
    $x.ToolTip = '닫기 (Ctrl+W)'
    [System.Windows.Automation.AutomationProperties]::SetName($x, '탭 닫기')
    $x.Tag = $Tab
    $x.Add_Click({ param($s, $e) $e.Handled = $true; if ((Close-WtMemoCaptureTab $s.Tag) -and $script:capture) { Set-WtMemoCaptureFocus } })
    [System.Windows.Controls.DockPanel]::SetDock($x, 'Right')
    [void]$row.Children.Add($x)
    # 글자는 TextBlock이라 SRV_01의 _가 접근 키로 먹히지 않는다
    $text = [System.Windows.Controls.TextBlock]::new()
    Set-WtStyle $text 'Memo.TabText'
    [void]$row.Children.Add($text)
    $b.Content = $row
    $b.Add_Click({ param($s, $e) Select-WtMemoCaptureTab $s.Tag })
    $b.Add_PreviewMouseDown({
            param($s, $e)
            if ($e.ChangedButton -ne [System.Windows.Input.MouseButton]::Middle) { return }
            $e.Handled = $true
            if ((Close-WtMemoCaptureTab $s.Tag) -and $script:capture) { Set-WtMemoCaptureFocus }
        })
    $b.ContextMenu = New-WtHomePinContextMenu
    $b.Add_ContextMenuOpening({ param($s, $e) Set-WtMemoCaptureTabMenu $s.ContextMenu $s.Tag })
    $Tab.Button = $b; $Tab.Text = $text; $Tab.Close = $x; $Tab.Style = 'Memo.Tab'; $Tab.NaturalKey = ''
    $name = if ($Tab.Label) { $Tab.Label } else { '새 메모' }
    $text.Text = if ($name.Length -gt 80) { $name.Substring(0, $(if ([char]::IsHighSurrogate($name[79])) { 79 } else { 80 })) } else { $name }
    $b.ToolTip = $name
    [System.Windows.Automation.AutomationProperties]::SetName($b, $name)
    $b
}

# 탭 우클릭 메뉴(디자인 7절 「메뉴」): 열기 ─ 닫기 ─ 삭제(위험). 글이 없는 탭은 열기 · 삭제가 꺼지고 이유는 툴팁
function Set-WtMemoCaptureTabMenu($Menu, $Tab) {
    $Menu.Items.Clear()
    $has = [bool](Get-WtMemoCaptureTabText $Tab).Trim()
    $open = New-WtMenuItem '메모 탭에서 열기' { param($t) Open-WtMemoCaptureInTab $t } $Tab -Icon 0xE8A7
    $close = New-WtMenuItem '닫기' { param($t) if ((Close-WtMemoCaptureTab $t) -and $script:capture) { Set-WtMemoCaptureFocus } } $Tab -Icon 0xE711
    $close.InputGestureText = 'Ctrl+W'
    $delete = New-WtMenuItem '삭제' { param($t) Remove-WtMemoCaptureTab $t } $Tab -Icon 0xE74D -Danger
    foreach ($pair in @(@($open, '글을 쓰면 열 수 있습니다.'), @($delete, '지울 글이 없습니다.'))) {
        $pair[0].IsEnabled = $has
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
        $pair[0].ToolTip = if ($has) { $null } else { $pair[1] }
    }
    [void]$Menu.Items.Add($open)
    [void]$Menu.Items.Add([System.Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add($close)
    [void]$Menu.Items.Add([System.Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add($delete)
}

# 탭 줄을 탭 목록대로 다시 놓는다(탭을 열고 닫을 때)
function Update-WtMemoCaptureTabStrip {
    $q = $script:capture
    if (-not $q) { return }
    $q.Strip.Children.Clear()
    foreach ($t in $q.Tabs) {
        if (-not $t.Button) { [void](New-WtMemoCaptureTabButton $t) }
        [void]$q.Strip.Children.Add($t.Button)
    }
    Update-WtMemoCaptureTabStyles
    Update-WtMemoCaptureTabFit
}

function Update-WtMemoCaptureTabStyles {
    $q = $script:capture
    if (-not $q) { return }
    foreach ($t in $q.Tabs) {
        if (-not $t.Button) { continue }
        $style = if ([object]::ReferenceEquals($t, $q.Current)) { 'Memo.Tab.Current' } else { 'Memo.Tab' }
        if ($t.Style -cne $style) { Set-WtStyle $t.Button $style; $t.Style = $style }
    }
    Show-WtMemoCurrentTab $q
}

# 탭 줄 폭 맞추기(메모 탭 줄과 같은 규칙: 넓은 탭부터 최소 폭까지 줄이고, 그래도 넘치면 ‹ › 로 가로 스크롤).
# 새 탭 단추는 마지막 탭 바로 옆이라, 탭이 쓸 수 있는 폭은 줄 폭에서 새 탭 단추와 오른쪽 도구(상태 글 · 열기)를 뺀 것이다
function Update-WtMemoCaptureTabFit {
    $q = $script:capture
    if (-not $q) { return }
    # 쓸 수 있는 폭은 탭 줄 테두리(Border)에서 잰다. 안쪽 Grid는 탭이 넘친 동안 제 내용만큼 넓게 배치돼 폭이 부풀어 보인다
    $bar = $q.Bar
    if (-not $bar -or $bar.ActualWidth -le 0) { return }
    $min = $bar.TryFindResource('F.MemoTab.MinWidth'); $max = $bar.TryFindResource('F.MemoTab.MaxWidth')
    if ($null -eq $min -or $null -eq $max) { return }
    $room = $bar.ActualWidth - $bar.Padding.Left - $bar.Padding.Right - $bar.BorderThickness.Left - $bar.BorderThickness.Right
    foreach ($x in $q.AddTab, $q.Tools) { $room -= $x.ActualWidth + $x.Margin.Left + $x.Margin.Right }
    $natural = [System.Collections.Generic.List[double]]::new()
    $gap = 0.0
    foreach ($t in $q.Tabs) {
        if (-not $t.Button) { continue }
        $w = Get-WtMemoTabNatural $t
        if ([double]::IsNaN($w)) { return }   # 아직 모양을 못 받았다. 배치되면 탭 줄 크기가 바뀌어 다시 온다
        $natural.Add($w)
        $gap = $t.Button.Margin.Left + $t.Button.Margin.Right
    }
    $cap = Get-WtMemoTabCap $natural.ToArray() $room $gap ([double]$min) ([double]$max)
    $overflow = $cap -lt 0
    if ($overflow) { $cap = [double]$min }
    $i = 0
    foreach ($t in $q.Tabs) {
        if (-not $t.Button) { continue }
        $width = if ($natural[$i] -gt $cap) { $cap } else { [double]::NaN }
        $i++
        if ($t.Button.MaxWidth -ne $cap) { $t.Button.MaxWidth = $cap }
        if (-not $t.Button.Width.Equals($width)) { $t.Button.Width = $width }
    }
    $vis = if ($overflow) { 'Visible' } else { 'Collapsed' }
    $side = 0.0
    foreach ($b in $q.ScrollLeft, $q.ScrollRight) {
        if ($b.Visibility -ne $vis) { $b.Visibility = $vis }
        if ($overflow) { $side += $(if ([double]::IsNaN($b.Width)) { 24.0 } else { $b.Width }) + $b.Margin.Left + $b.Margin.Right }
    }
    $limit = [Math]::Max(0.0, $room - $side)
    if ($q.Scroll.MaxWidth -ne $limit) { $q.Scroll.MaxWidth = $limit }
    Update-WtMemoTabScrollButtons $q
    Show-WtMemoCurrentTab $q
}

# 지금 탭의 글 칸에 커서를 둔다(찾아 열기 목록이 떠 있으면 그 찾기 칸)
function Set-WtMemoCaptureFocus {
    $q = $script:capture
    if (-not $q -or -not $q.Current) { return }
    if ($q.QuickOpen) { [void]$q.Quick.Box.Focus(); return }
    $box = Get-WtMemoCaptureBox $q.Current
    [System.Windows.Input.FocusManager]::SetFocusedElement($q.Window, $box)
    [void]$box.Focus()
}

# 탭을 고른다. 포커스를 새 칸에 먼저 준다: 옛 칸에서 조합 중이던 한글이 그 칸에 맺힌 뒤에 숨기고 저장한다
function Select-WtMemoCaptureTab($Tab, [switch]$NoFocus) {
    $q = $script:capture
    if (-not $q -or -not $Tab) { return }
    $old = $q.Current
    $box = Get-WtMemoCaptureBox $Tab
    $box.Visibility = 'Visible'
    $q.Current = $Tab
    if (-not $Tab.Seen) {
        # 이어 쓰게 커서를 글 끝에 두고, 긴 글이면 배치된 뒤 끝이 보이게 내린다
        $Tab.Seen = $true
        $box.CaretIndex = $box.Text.Length
        if ($box.Text.Length) {
            [void]$box.Dispatcher.BeginInvoke([System.Action[object]] { param($b) $b.ScrollToEnd() }, [System.Windows.Threading.DispatcherPriority]::Loaded, [object[]]@($box))
        }
    }
    if (Test-WtMemoCaptureTabEmpty $Tab) { $Tab.Started = Get-Date }               # 빈 탭은 고른 때가 쓰기 시작한 때다
    if (-not $NoFocus) { Set-WtMemoCaptureFocus }
    if ($old -and -not [object]::ReferenceEquals($old, $Tab)) {
        if ($old.Box) { $old.Box.Visibility = 'Collapsed' }
        if ($q.Tabs.Contains($old)) { [void](Save-WtMemoCaptureTab $old) }
    }
    Update-WtMemoCaptureTabStyles
    Update-WtMemoCaptureStatus
}

# 빈 탭. 있으면 그것, 없으면 맨 왼쪽에 새로 만든다
function Get-WtMemoCaptureEmptyTab {
    $q = $script:capture
    foreach ($t in $q.Tabs) { if (Test-WtMemoCaptureTabEmpty $t) { return $t } }
    $t = New-WtMemoCaptureTab
    $q.Tabs.Insert(0, $t)
    Update-WtMemoCaptureTabStrip
    $t
}

# 새 탭(+ · Ctrl+N)
function Add-WtMemoCaptureTab {
    if (-not $script:capture) { return }
    Close-WtMemoCaptureQuick
    Select-WtMemoCaptureTab (Get-WtMemoCaptureEmptyTab)
}

function Select-WtMemoCaptureNextTab([int]$Step) {
    $q = $script:capture
    if (-not $q -or $q.Tabs.Count -lt 2) { return }
    $n = $q.Tabs.Count
    $i = $q.Tabs.IndexOf($q.Current)
    Select-WtMemoCaptureTab $q.Tabs[(($i + $Step) % $n + $n) % $n]
}

# 탭을 닫는다. 메모는 남는다. 저장하지 못하면 닫지 않고 그 탭에 글을 남긴다($false).
# 마지막 탭이면 빈 탭 하나를 남기고, 그 마지막 탭이 빈 탭이면 창을 닫는다
function Close-WtMemoCaptureTab($Tab) {
    $q = $script:capture
    if (-not $q -or -not $Tab) { return $true }
    $i = $q.Tabs.IndexOf($Tab)
    if ($i -lt 0) { return $true }
    $added = $null
    if ([object]::ReferenceEquals($q.Current, $Tab)) {
        if ($q.Tabs.Count -eq 1) {
            if (Test-WtMemoCaptureTabEmpty $Tab) { return (Close-WtMemoCapture) }
            $added = New-WtMemoCaptureTab
            $q.Tabs.Insert(0, $added)
            Update-WtMemoCaptureTabStrip
            $next = $added
        } else { $next = $q.Tabs[$(if ($i + 1 -lt $q.Tabs.Count) { $i + 1 } else { $i - 1 })] }
        Select-WtMemoCaptureTab $next   # 포커스를 옮기며 닫는 탭의 조합을 맺고 저장한다
    }
    if (-not (Save-WtMemoCaptureTab $Tab)) {
        if ($added) { [void]$q.Tabs.Remove($added); if ($added.Box) { $q.Boxes.Children.Remove($added.Box) } }
        Update-WtMemoCaptureTabStrip
        Select-WtMemoCaptureTab $Tab
        return $false
    }
    [void]$q.Tabs.Remove($Tab)
    if ($Tab.Box) { $q.Boxes.Children.Remove($Tab.Box); $Tab.Box = $null }
    Update-WtMemoCaptureTabStrip
    Update-WtMemoCaptureStatus
    Save-WtMemoCaptureSetting
    $true
}

# ---- 빠른 메모: 저장 ----

# 저장 상태: 글이 없으면 없음, 고쳤거나 쓰는 중이면 「저장 중…」, 쓰였으면 「저장됨」, 실패면 「저장하지 못했습니다」(이유는 툴팁).
# 글자 크기를 바꾼 직후에는 잠깐 「글자 110%」
function Update-WtMemoCaptureStatus {
    $q = $script:capture
    if (-not $q) { return }
    $text = ''; $tip = $null; $style = 'Capture.Status'
    $failed = $null; $dirty = $false; $any = $false
    foreach ($t in $q.Tabs) {
        if ($t.Error -and -not $failed) { $failed = $t }
        if ($t.Dirty) { $dirty = $true }
        if ($t.Id) { $any = $true }
    }
    $look = if ($any) { Get-WtMemoSaveLook } else { @('saved', '') }
    if ($q.Fault) { $text = '삭제하지 못했습니다'; $tip = $q.Fault; $style = 'Capture.Status.Error' }
    elseif ($failed -or $look[0] -eq 'error') {
        $text = '저장하지 못했습니다'; $tip = if ($failed) { "$($failed.Error) Ctrl+S로 다시 저장합니다." } else { $look[1] }; $style = 'Capture.Status.Error'
    }
    elseif ($q.Note) { $text = $q.Note }
    elseif ($dirty -or $look[0] -eq 'writing') { $text = '저장 중…' }
    elseif ($q.Current -and $q.Current.Id) { $text = '저장됨' }
    if ($q.Status.Text -cne $text) { $q.Status.Text = $text }
    $q.Status.ToolTip = $tip
    if ($q.StatusStyle -cne $style) { Set-WtStyle $q.Status $style; $q.StatusStyle = $style }
    $has = [bool]($q.Current -and $q.Current.HasText)
    if ($q.Open.IsEnabled -ne $has) { $q.Open.IsEnabled = $has }
    $q.Open.ToolTip = if ($has) { '메모 탭에서 열기' } else { '글을 쓰면 열 수 있습니다.' }
}

# 탭 하나의 글을 저장한다. 처음 저장할 때 새 메모를 목록 맨 앞에 넣고(폴더 「빠른 메모」), 그다음은 그 메모의 본문만 바꾼다. 비면 만든 메모를 지운다.
# 저장 통로가 글을 받아들였으면 $true(쓰는 중 · 늦은 실패도 통로가 가지고 있다). 메모 화면과 겹친 저장을 못 하면 $false(글은 그 탭에 남는다)
function Save-WtMemoCaptureTab($Tab) {
    $q = $script:capture
    if (-not $q -or -not $Tab) { return $true }
    if (-not $Tab.Dirty -and -not $Tab.Error) { return $true }   # 고친 적 없는 탭은 글을 읽지도 않는다
    $text = Get-WtMemoCaptureTabText $Tab
    if ($text -ceq $Tab.Saved -and -not $Tab.Error) { $Tab.Dirty = $false; return $true }
    try {
        $items = Get-WtMemoCaptureItems
        $index = -1
        if ($Tab.Id) { for ($i = 0; $i -lt $items.Count; $i++) { if ([string]$items[$i].id -ceq $Tab.Id) { $index = $i; break } } }
        $memo = $null; $removed = $null; $created = $false; $next = $null
        if (-not $text.Trim()) {
            $open = $false
            if ($index -ge 0) { foreach ($p in $script:panes) { foreach ($t in $p.Tabs) { if ([string]$t.Id -ceq $Tab.Id) { $open = $true } } } }
            if ($index -ge 0 -and -not $open) { $removed = $items[$index]; $next = @(for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $index) { $items[$i] } }) }
            if (-not $open) { $Tab.Id = ''; $Tab.Started = Get-Date }
        } else {
            if ($index -ge 0) { $memo = Copy-WtItem $items[$index]; $title = [string]$memo.title }
            else {
                $memo = New-WtMemo; $created = $true
                $title = $Tab.Started.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture) + '-빠른메모'
                if (Confirm-WtMemoCaptureFolder) { $memo | Add-Member -NotePropertyName folder -NotePropertyValue $script:captureFolder }
            }
            [void](Set-WtMemoContent $memo $title $text)
            if ($created) { $next = @($memo) + $items } else { $next = [object[]]$items.Clone(); $next[$index] = $memo }
        }
        if ($null -ne $next) { Save-WtMemoItems $next }
        if ($memo) { $Tab.Id = [string]$memo.id }
        $Tab.Saved = $text; $Tab.Error = ''; $Tab.Dirty = $false
        if ($null -ne $next -and $script:ui.Count) {
            $script:items = @(Get-WtMemoSorted $next)
            $script:viewStamp = Get-WtMemoViewStamp
            if ($memo) { Update-WtMemoIndexItem $memo }
            if ($removed) { Update-WtMemoIndexItem $removed -Removed; $script:rowCache.Remove([string]$removed.id) }
            foreach ($p in $script:panes) { if ($memo -and $p.Current -and [string]$p.Current.Id -ceq [string]$memo.id -and -not $p.Dirty) { Update-WtMemoPaneContent $p } }
            Update-WtMemoTabTexts; Update-WtMemoList; Update-WtMemoToc
        }
        $script:relatedMap = $null
        # 홈 바로 가기(최근 쓴 것)에 바로 보이게 쓴 기록을 남긴다(Add-WtMemoUse와 같음. 메모 화면이 없을 때도 제목을 안다)
        if ($created) {
            if ($next.Count -ge 256) { Invoke-WtQueuedStoreWrite -Action { param($id, $name) Add-WtUse -Page 'memo' -Key $id -Title $name -Sub '메모' -Icon 0xE70B } -ArgumentList $Tab.Id, $memo.title }
            else { Add-WtUse -Page 'memo' -Key $Tab.Id -Title $memo.title -Sub '메모' -Icon 0xE70B }
        }
        if ($created -or $removed) { Save-WtMemoCaptureSetting }
        $true
    } catch {
        $Tab.Error = $_.Exception.Message
        $false
    }
}

# 고친 탭을 모두 저장한다. 하나라도 못 하면 $false(글은 그 탭에 남는다)
function Save-WtMemoCapture {
    $q = $script:capture
    if (-not $q) { return $true }
    $q.Timer.Stop()
    $ok = $true
    foreach ($t in @($q.Tabs)) { if (-not (Save-WtMemoCaptureTab $t)) { $ok = $false } }
    Update-WtMemoCaptureStatus
    $ok
}

# 열어 둔 탭(왼쪽부터) · 창 크기 · 글자 크기를 설정에 남긴다. 바뀐 것이 없으면 쓰지 않는다(탭을 옮기는 것만으로는 쓰지 않는다)
function Save-WtMemoCaptureSetting {
    $q = $script:capture
    if (-not $q -or -not $q.Restored) { return }
    $value = [ordered]@{
        tabs = [string[]]@(foreach ($t in $q.Tabs) { if ($t.Id) { [string]$t.Id } })
        width = [int]$q.Width; height = [int]$q.Height; zoom = [int]$q.Zoom
    }
    $json = ConvertTo-Json -InputObject $value -Compress -Depth 4
    if ($json -ceq $q.SettingJson) { return }
    $q.SettingJson = $json
    try { $null = Set-WtSetting 'memo.quick' $value } catch { }   # 설정을 못 남겨도 메모 쓰기는 막지 않는다
}

# 설정에 남은 탭을 불러와 지금 탭들 오른쪽에 붙인다. 지워진 메모는 뺀다. 창을 띄운 뒤에 한 번 한다
function Restore-WtMemoCaptureTabs {
    $q = $script:capture
    if (-not $q -or $q.Restored) { return }
    $q.Restored = $true
    $stored = Get-WtSetting 'memo.quick'
    $list = Get-WtField $stored 'tabs'
    $ids = @(foreach ($x in @($list)) { if ($x -is [string] -and $x) { $x } })
    if ($ids.Count) {
        $items = @(); try { $items = Get-WtMemoCaptureItems } catch { }
        $byId = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($m in $items) { $byId[[string]$m.id] = $m }
        $have = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($t in $q.Tabs) { if ($t.Id) { [void]$have.Add([string]$t.Id) } }
        foreach ($id in $ids) { if ($byId.ContainsKey($id) -and $have.Add($id)) { $q.Tabs.Add((New-WtMemoCaptureTab $id ([string]$byId[$id].body))) } }
        Update-WtMemoCaptureTabStrip
    }
    # 불러온 그대로면 설정을 다시 쓰지 않는다
    $q.SettingJson = ''
    if ($stored) {
        $same = [ordered]@{ tabs = [string[]]@(foreach ($t in $q.Tabs) { if ($t.Id) { [string]$t.Id } }); width = [int]$q.Width; height = [int]$q.Height; zoom = [int]$q.Zoom }
        $before = [ordered]@{ tabs = [string[]]$ids; width = [int](Get-WtField $stored 'width'); height = [int](Get-WtField $stored 'height'); zoom = [int](Get-WtField $stored 'zoom') }
        $now = ConvertTo-Json -InputObject $same -Compress -Depth 4
        if ($now -ceq (ConvertTo-Json -InputObject $before -Compress -Depth 4)) { $q.SettingJson = $now }
    }
}

# 메모 탭에서 고친 글을 가져온다(창이 앞으로 올 때). 이 창에서 고치는 중인 탭은 건드리지 않는다
function Sync-WtMemoCaptureTabs {
    $q = $script:capture
    if (-not $q -or -not $q.Restored -or -not $script:ui.Count) { return }
    foreach ($t in @($q.Tabs)) {
        if (-not $t.Id -or $t.Dirty -or $t.Error) { continue }
        $m = Get-WtMemoById $t.Id
        if (-not $m) { continue }   # 메모 탭에서 지웠다: 글은 그대로 두고, 다시 쓰면 새 메모가 된다
        $body = [string]$m.body
        if ($body -ceq $t.Saved) { continue }
        $t.Saved = $body; $t.HasText = [bool]$body.Trim()
        if ($t.Box) { $q.Loading = $true; try { $t.Box.Text = $body } finally { $q.Loading = $false } }
        Update-WtMemoCaptureTabLabel $t $body
    }
    Update-WtMemoCaptureStatus
}

# ---- 빠른 메모: 삭제 · 실행 취소 ----

# 탭의 메모를 지운다(우클릭 「삭제」). 탭을 닫고 메모 탭과 같은 「실행 취소」를 이 창 아래에 10초 둔다
function Remove-WtMemoCaptureTab($Tab) {
    $q = $script:capture
    if (-not $q -or -not $Tab) { return }
    $at = $q.Tabs.IndexOf($Tab)
    if ($at -lt 0 -or -not (Close-WtMemoCaptureTab $Tab)) { return }
    $q = $script:capture
    if (-not $q -or -not $Tab.Id) { return }   # 빈 글이었다: 지울 메모가 없다
    $id = [string]$Tab.Id
    try {
        $items = Get-WtMemoCaptureItems
        $index = -1
        for ($i = 0; $i -lt $items.Count; $i++) { if ([string]$items[$i].id -ceq $id) { $index = $i; break } }
        if ($index -lt 0) { return }
        $memo = $items[$index]
        $next = @(for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $index) { $items[$i] } })
        Save-WtMemoItems $next
        if ($script:ui.Count) {
            $script:items = $next
            $script:viewStamp = Get-WtMemoViewStamp
            Update-WtMemoIndexItem $memo -Removed
            Close-WtMemoTabsFor $id
            Update-WtMemoList
            Save-WtMemoTabs
        }
        $script:relatedMap = $null
        $q.Deleted = @{ Memo = $memo; Index = $index; Tab = $at }
        $name = if ($Tab.Label) { $Tab.Label } else { '새 메모' }
        $q.UndoText.Text = "'$name"
        $q.UndoText.ToolTip = $name
        $q.UndoBar.Visibility = 'Visible'
        $q.UndoTimer.Stop(); $q.UndoTimer.Start()
        Save-WtMemoCaptureSetting
        Set-WtMemoCaptureFocus
    } catch {
        # 지우지 못했다: 탭을 되돌리고 이유를 상태 글에 둔다
        $back = New-WtMemoCaptureTab $id ([string]$Tab.Saved)
        $q.Tabs.Insert([Math]::Min($at, $q.Tabs.Count), $back)
        Update-WtMemoCaptureTabStrip
        Select-WtMemoCaptureTab $back
        $q.Fault = $_.Exception.Message
        Update-WtMemoCaptureStatus
    }
}

function Restore-WtMemoCaptureDeleted {
    $q = $script:capture
    if (-not $q -or -not $q.Deleted) { return }
    $d = $q.Deleted
    try {
        $items = Get-WtMemoCaptureItems
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($x in $items) { $list.Add($x) }
        $list.Insert([Math]::Min([Math]::Max(0, $d.Index), $list.Count), $d.Memo)
        $next = @(Get-WtMemoSorted $list.ToArray())
        Save-WtMemoItems $next
        if ($script:ui.Count) {
            $script:items = $next
            $script:viewStamp = Get-WtMemoViewStamp
            Update-WtMemoIndexItem $d.Memo
            Update-WtMemoList
        }
        $script:relatedMap = $null
    } catch { $q.Fault = $_.Exception.Message; Update-WtMemoCaptureStatus; return }
    Hide-WtMemoCaptureUndo
    $tab = New-WtMemoCaptureTab ([string]$d.Memo.id) ([string]$d.Memo.body)
    $q.Tabs.Insert([Math]::Min([Math]::Max(0, $d.Tab), $q.Tabs.Count), $tab)
    Update-WtMemoCaptureTabStrip
    Select-WtMemoCaptureTab $tab
}

function Hide-WtMemoCaptureUndo {
    $q = $script:capture
    if (-not $q) { return }
    $q.UndoTimer.Stop()
    $q.Deleted = $null
    $q.UndoBar.Visibility = 'Collapsed'
}

# ---- 빠른 메모: 찾아 열기 (Ctrl+O) ----

# 카드 위쪽에 겹쳐 뜨는 목록(메모 빠른 이동과 같은 키): 닫은 것까지 빠른 메모 전부에서 찾는다. 빈 찾기는 최근 고친 순
function Open-WtMemoCaptureQuick {
    $q = $script:capture
    if (-not $q) { return }
    [void](Save-WtMemoCapture)   # 방금 쓴 글도 목록에 나오게
    $all = @(); try { $all = Get-WtMemoCaptureItems } catch { }
    $q.Quick.Items = @(Find-WtMemoCaptureItems @(Get-WtMemoSorted $all) '' ([int]::MaxValue))
    $q.QuickOpen = $true
    $q.Quick.Host.Visibility = 'Visible'
    if ($q.Quick.Box.Text) { $q.Quick.Box.Text = '' } else { Update-WtMemoCaptureQuickResults }
    [void]$q.Quick.Box.Focus()
}

# 닫을 때 포커스를 지금 탭의 글 칸으로 먼저 옮긴 뒤 숨긴다(찾기 칸에서 조합 중이던 글이 글 칸으로 새지 않게).
# -NoFocus: 포커스가 이미 다른 데로 갔을 때(창이 뒤로 감 등)
function Close-WtMemoCaptureQuick([switch]$NoFocus) {
    $q = $script:capture
    if (-not $q -or -not $q.QuickOpen) { return }
    $q.QuickOpen = $false
    if (-not $NoFocus) { Set-WtMemoCaptureFocus }
    $q.Quick.Host.Visibility = 'Collapsed'
    $q.Quick.Items = @()
}

function Update-WtMemoCaptureQuickResults {
    $q = $script:capture
    if (-not $q -or -not $q.QuickOpen) { return }
    $rows = @(foreach ($m in @(Find-WtMemoCaptureItems $q.Quick.Items ([string]$q.Quick.Box.Text))) {
            $label = Get-WtMemoCaptureLabel ([string]$m.body)
            [pscustomobject]@{ Id = [string]$m.id; Title = $(if ($label) { $label } else { [string]$m.title }); Stamp = (Format-WtMemoListTime ([string]$m.updated)) }
        })
    $q.Quick.List.ItemsSource = $rows
    if ($rows.Count) { $q.Quick.List.SelectedIndex = 0 }
    $q.Quick.List.Visibility = if ($rows.Count) { 'Visible' } else { 'Collapsed' }
    $q.Quick.Empty.Text = if (@($q.Quick.Items).Count) { '찾은 메모가 없습니다.' } else { '빠른 메모가 없습니다.' }
    $q.Quick.Empty.Visibility = if ($rows.Count) { 'Collapsed' } else { 'Visible' }
}

function Move-WtMemoCaptureQuickSelection([int]$Step) {
    $l = $script:capture.Quick.List
    if (-not $l.Items.Count) { return }
    $l.SelectedIndex = [Math]::Max(0, [Math]::Min($l.Items.Count - 1, $l.SelectedIndex + $Step))
    $l.ScrollIntoView($l.SelectedItem)
}

# 고른 메모를 탭으로 연다. 이미 열려 있으면 그 탭으로, 아니면 맨 왼쪽에 새 탭으로
function Invoke-WtMemoCaptureQuickPick {
    $q = $script:capture
    if (-not $q) { return }
    $row = $q.Quick.List.SelectedItem
    if (-not $row) { return }
    $memo = $null
    foreach ($m in $q.Quick.Items) { if ([string]$m.id -ceq $row.Id) { $memo = $m; break } }
    $tab = $null
    foreach ($t in $q.Tabs) { if ([string]$t.Id -ceq $row.Id) { $tab = $t; break } }
    if (-not $tab -and $memo) {
        $tab = New-WtMemoCaptureTab $row.Id ([string]$memo.body)
        $q.Tabs.Insert(0, $tab)
        Update-WtMemoCaptureTabStrip
    }
    # 고른 탭의 글 칸으로 포커스를 옮긴 뒤 목록을 숨긴다
    $q.QuickOpen = $false
    if ($tab) { Select-WtMemoCaptureTab $tab } else { Set-WtMemoCaptureFocus }
    $q.Quick.Host.Visibility = 'Collapsed'
    $q.Quick.Items = @()
}

# ---- 빠른 메모: 글자 크기 (Ctrl + + · - · 0 · 휠) ----

# 글 칸의 글자 크기 · 줄 높이를 창의 배율로 맞춘다. 100%면 모양(앱 글자 크기 설정) 그대로, 아니면 그 값에 곱한다
function Set-WtMemoCaptureBoxZoom($Box) {
    $q = $script:capture
    $zoom = if ($q) { [int]$q.Zoom } else { 100 }
    if ($zoom -eq 100) {
        $Box.ClearValue([System.Windows.Controls.Control]::FontSizeProperty)
        $Box.ClearValue([System.Windows.Controls.TextBlock]::LineHeightProperty)
        return
    }
    $size = $Box.TryFindResource('F.Memo.Body'); $line = $Box.TryFindResource('F.Memo.Body.LineHeight')
    if ($null -eq $size -or $null -eq $line) { return }
    $Box.FontSize = [Math]::Round([double]$size * $zoom / 100, 1)
    [System.Windows.Controls.TextBlock]::SetLineHeight($Box, [Math]::Round([double]$line * $zoom / 100))
}

function Set-WtMemoCaptureZoom([int]$Percent) {
    $q = $script:capture
    if (-not $q) { return }
    if ($script:captureZooms -notcontains $Percent) { $Percent = 100 }
    $q.Zoom = $Percent
    foreach ($t in $q.Tabs) { if ($t.Box) { Set-WtMemoCaptureBoxZoom $t.Box } }
    # 지금 배율을 상태 글 자리에 잠깐 보인다
    $q.Note = "글자 $Percent%"
    $q.NoteTimer.Stop(); $q.NoteTimer.Start()
    Update-WtMemoCaptureStatus
    Save-WtMemoCaptureSetting
}

function Step-WtMemoCaptureZoom([int]$Step) {
    $q = $script:capture
    if (-not $q) { return }
    $i = [array]::IndexOf($script:captureZooms, [int]$q.Zoom)
    if ($i -lt 0) { $i = [array]::IndexOf($script:captureZooms, 100) }
    Set-WtMemoCaptureZoom $script:captureZooms[[Math]::Max(0, [Math]::Min($script:captureZooms.Count - 1, $i + $Step))]
}

# ---- 빠른 메모: 창 ----

# 단축키로 부른다. 창이 없으면 띄우고, 있으면 앞으로 가져온다. 어느 쪽이든 빈 새 탭에 커서를 둔다(빈 탭이 이미 있으면 그 탭)
function Show-WtMemoCapture {
    $q = $script:capture
    if ($q) {
        Close-WtMemoCaptureQuick
        Select-WtMemoCaptureTab (Get-WtMemoCaptureEmptyTab)
        Set-WtMemoCaptureFront $q
        return $q
    }
    $parts = New-WtCaptureWindow 'WorkTool · 빠른 메모'
    $w = $parts.Window
    $saved = Get-WtSetting 'memo.quick'
    $zoom = Get-WtField $saved 'zoom'
    $timer = [System.Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromSeconds(1)
    $noteTimer = [System.Windows.Threading.DispatcherTimer]::new()
    $noteTimer.Interval = [TimeSpan]::FromMilliseconds(1500)
    $undoTimer = [System.Windows.Threading.DispatcherTimer]::new()
    $undoTimer.Interval = [TimeSpan]::FromSeconds(10)
    $q = @{ Window = $w; Frame = $parts.Frame; ChromeClose = $parts.Close; Tabs = [System.Collections.Generic.List[hashtable]]::new(); Current = $null
        Timer = $timer; NoteTimer = $noteTimer; UndoTimer = $undoTimer; Note = ''; Fault = ''; Deleted = $null; StatusStyle = 'Capture.Status'
        Zoom = $(if ($zoom -is [ValueType] -and $script:captureZooms -contains [int]$zoom) { [int]$zoom } else { 100 })
        Width = $w.Width; Height = $w.Height; Restored = $false; SettingJson = ''; QuickOpen = $false; Loading = $false; Closing = $false }
    $script:capture = $q

    # 기억한 창 크기(최소 크기 이상, 작업 영역 안)
    $area = & $script:captureArea
    foreach ($side in @(@('Width', 'width', $w.MinWidth, $area.Width), @('Height', 'height', $w.MinHeight, $area.Height))) {
        $value = Get-WtField $saved $side[1]
        if ($value -is [ValueType] -and [double]$value -ge $side[2]) { $w.($side[0]) = [Math]::Max($side[2], [Math]::Min([double]$value, $side[3] - 32)); $q[$side[0]] = $w.($side[0]) }
    }

    $root = [System.Windows.Controls.Grid]::new()
    $dock = [System.Windows.Controls.DockPanel]::new()

    # 탭 줄: ‹ · 탭(넘치면 가로 스크롤, 마우스 휠로도) · › · 새 탭 … 상태 글 · 메모 탭에서 열기. 폭 맞추기는 Update-WtMemoCaptureTabFit
    $bar = [System.Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Memo.TabBar'
    $barGrid = [System.Windows.Controls.Grid]::new()
    foreach ($star in $false, $false, $false, $false, $true, $false) {
        $col = [System.Windows.Controls.ColumnDefinition]::new()
        $col.Width = if ($star) { [System.Windows.GridLength]::new(1, 'Star') } else { [System.Windows.GridLength]::Auto }
        $barGrid.ColumnDefinitions.Add($col)
    }
    $bar.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoCaptureTabFit } })
    $scrollLeft = New-WtMemoTabScrollButton $q -1
    [void]$barGrid.Children.Add($scrollLeft)
    $scroll = [System.Windows.Controls.ScrollViewer]::new()
    $scroll.HorizontalScrollBarVisibility = 'Hidden'
    $scroll.VerticalScrollBarVisibility = 'Disabled'
    $scroll.Focusable = $false
    $scroll.Add_PreviewMouseWheel({ param($s, $e) $s.ScrollToHorizontalOffset($s.HorizontalOffset - $e.Delta); $e.Handled = $true })
    $scroll.Add_ScrollChanged({ param($s, $e) if ($script:capture) { Update-WtMemoTabScrollButtons $script:capture }; $e.Handled = $true })
    $strip = [System.Windows.Controls.StackPanel]::new()
    Set-WtStyle $strip 'Memo.TabStrip'
    $strip.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoCaptureTabFit } })
    $scroll.Content = $strip
    [System.Windows.Controls.Grid]::SetColumn($scroll, 1)
    [void]$barGrid.Children.Add($scroll)
    $scrollRight = New-WtMemoTabScrollButton $q 1
    [System.Windows.Controls.Grid]::SetColumn($scrollRight, 2)
    [void]$barGrid.Children.Add($scrollRight)
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새 탭 (Ctrl+N)'
    Set-WtStyle $add 'Capture.Add'
    [System.Windows.Automation.AutomationProperties]::SetName($add, '새 탭')
    $add.Add_Click({ param($s, $e) Add-WtMemoCaptureTab })
    [System.Windows.Controls.Grid]::SetColumn($add, 3)
    [void]$barGrid.Children.Add($add)
    $tools = [System.Windows.Controls.StackPanel]::new()
    $tools.Orientation = 'Horizontal'
    $tools.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoCaptureTabFit } })
    $status = [System.Windows.Controls.TextBlock]::new()
    Set-WtStyle $status 'Capture.Status'
    [void]$tools.Children.Add($status)
    $open = New-WtButton '' -Kind Icon -Icon 0xE8A7
    Set-WtStyle $open 'Capture.Tool'
    [System.Windows.Automation.AutomationProperties]::SetName($open, '메모 탭에서 열기')
    $open.Add_Click({ param($s, $e) Open-WtMemoCaptureInTab $null })
    [void]$tools.Children.Add($open)
    [System.Windows.Controls.Grid]::SetColumn($tools, 5)
    [void]$barGrid.Children.Add($tools)
    $bar.Child = $barGrid
    [System.Windows.Controls.DockPanel]::SetDock($bar, 'Top')
    [void]$dock.Children.Add($bar)

    # 아래: 실행 취소 줄. 지운 뒤 10초만 보인다. 「'첫 줄' 삭제함 [실행 취소]」에서 넘치는 것은 첫 줄뿐이다(메모 탭과 같음)
    $undoBar = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $undoBar 'Capture.Undo'
    $undoBar.Visibility = 'Collapsed'
    $undo = New-WtButton '실행 취소' -Kind Link -Icon 0xE7A7 -ToolTip '삭제 되돌리기'
    $undo.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    $undo.Add_Click({ param($s, $e) Restore-WtMemoCaptureDeleted })
    [System.Windows.Controls.DockPanel]::SetDock($undo, 'Right')
    [void]$undoBar.Children.Add($undo)
    $undoSuffix = New-WtText "' 삭제함" 'T.Sub'
    $undoSuffix.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($undoSuffix, 'Right')
    [void]$undoBar.Children.Add($undoSuffix)
    $undoText = New-WtText '' 'T.Sub'
    $undoText.VerticalAlignment = 'Center'
    $undoText.TextWrapping = 'NoWrap'
    $undoText.TextTrimming = 'CharacterEllipsis'
    [void]$undoBar.Children.Add($undoText)
    [System.Windows.Controls.DockPanel]::SetDock($undoBar, 'Bottom')
    [void]$dock.Children.Add($undoBar)

    # 글 칸 자리: 탭마다 칸이 하나씩 겹쳐 있고 지금 탭의 칸만 보인다
    $boxes = [System.Windows.Controls.Grid]::new()
    [void]$dock.Children.Add($boxes)
    [void]$root.Children.Add($dock)

    # 찾아 열기 (Ctrl+O): 카드 위에 겹쳐 뜬다
    $qHost = [System.Windows.Controls.Grid]::new()
    Set-WtStyle $qHost 'Capture.QuickHost'
    $qHost.Visibility = 'Collapsed'
    [System.Windows.Controls.Panel]::SetZIndex($qHost, 1)
    $qPanel = [System.Windows.Controls.Border]::new()
    Set-WtStyle $qPanel 'Memo.QuickPanel'
    $qDock = [System.Windows.Controls.DockPanel]::new()
    $qsb = New-WtSearchBox '빠른 메모 찾기'
    $qsb.Box.ToolTip = 'Enter 열기 · Esc 닫기'
    [System.Windows.Controls.ToolTipService]::SetPlacement($qsb.Box, [System.Windows.Controls.Primitives.PlacementMode]::Top)
    [System.Windows.Automation.AutomationProperties]::SetName($qsb.Box, '빠른 메모 찾기')
    $qsb.Box.Add_TextChanged({ param($s, $e) Update-WtMemoCaptureQuickResults })
    [System.Windows.Controls.DockPanel]::SetDock($qsb.Root, 'Top')
    [void]$qDock.Children.Add($qsb.Root)
    $qEmpty = New-WtText '' 'T.Sub'
    $qEmpty.Margin = [System.Windows.Thickness]::new(0, 8, 0, 0)
    $qEmpty.Visibility = 'Collapsed'
    [System.Windows.Controls.DockPanel]::SetDock($qEmpty, 'Top')
    [void]$qDock.Children.Add($qEmpty)
    $qList = [System.Windows.Controls.ListBox]::new()
    Set-WtStyle $qList 'Capture.QuickList'
    $qList.Focusable = $false
    $qList.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $c = $null
            try { $c = [System.Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if (-not $c) { return }
            $s.SelectedItem = $c.DataContext
            $e.Handled = $true
            Invoke-WtMemoCaptureQuickPick
        })
    [void]$qDock.Children.Add($qList)
    $qPanel.Child = $qDock
    [void]$qHost.Children.Add($qPanel)
    $qHost.Add_IsKeyboardFocusWithinChanged({ param($s, $e) if (-not $e.NewValue) { Close-WtMemoCaptureQuick -NoFocus } })
    [void]$root.Children.Add($qHost)
    $parts.Body.Child = $root

    $q.Bar = $bar; $q.BarGrid = $barGrid; $q.Strip = $strip; $q.Scroll = $scroll; $q.ScrollLeft = $scrollLeft; $q.ScrollRight = $scrollRight
    $q.AddTab = $add; $q.Tools = $tools; $q.Status = $status; $q.Open = $open; $q.Boxes = $boxes
    $q.UndoBar = $undoBar; $q.UndoText = $undoText; $q.Undo = $undo
    $q.Quick = @{ Host = $qHost; Box = $qsb.Box; List = $qList; Empty = $qEmpty; Items = @() }

    $timer.Add_Tick({ param($s, $e) $s.Stop(); [void](Save-WtMemoCapture) })
    $noteTimer.Add_Tick({ param($s, $e) $s.Stop(); if ($script:capture) { $script:capture.Note = ''; Update-WtMemoCaptureStatus } })
    $undoTimer.Add_Tick({ param($s, $e) $s.Stop(); Hide-WtMemoCaptureUndo })
    $parts.Frame.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoCaptureKey $e })
    # 찾아 열기 목록 밖을 누르면 닫는다
    $parts.Frame.Add_PreviewMouseDown({ param($s, $e) $q = $script:capture; if ($q -and $q.QuickOpen -and -not $q.Quick.Host.IsMouseOver) { Close-WtMemoCaptureQuick } })
    $w.Add_Activated({
            param($s, $e)
            $q = $script:capture
            if (-not $q -or -not [object]::ReferenceEquals($q.Window, $s)) { return }
            Sync-WtMemoCaptureTabs
            Set-WtMemoCaptureFocus
        })
    $w.Add_SizeChanged({
            param($s, $e)
            $q = $script:capture
            if (-not $q -or -not [object]::ReferenceEquals($q.Window, $s) -or $s.WindowState -ne 'Normal') { return }
            $q.Width = [Math]::Round($e.NewSize.Width); $q.Height = [Math]::Round($e.NewSize.Height)
        })
    $w.Add_Closing({
            param($s, $e)
            $q = $script:capture
            if (-not $q -or $q.Closing -or -not [object]::ReferenceEquals($q.Window, $s)) { return }
            # Alt+F4 · 작업 표시줄에서 닫기: 저장하지 못하면 글을 잃지 않게 닫지 않는다
            Complete-WtMemoCaptureInput
            if (-not (Save-WtMemoCapture)) { $e.Cancel = $true; return }
            if (-not $q.Restored) { Restore-WtMemoCaptureTabs }
            Save-WtMemoCaptureSetting
            $q.Closing = $true; $q.Timer.Stop(); $q.NoteTimer.Stop(); $q.UndoTimer.Stop(); $script:capture = $null
        })
    $parts.Close.Add_Click({ param($s, $e) [void](Close-WtMemoCapture) })

    $place = Get-WtCapturePlacement $area $w.Width $w.Height
    $w.Left = $place.X; $w.Top = $place.Y
    $first = New-WtMemoCaptureTab
    $q.Tabs.Add($first)
    Update-WtMemoCaptureTabStrip
    Select-WtMemoCaptureTab $first -NoFocus
    [System.Windows.Input.FocusManager]::SetFocusedElement($w, $first.Box)
    & $script:captureShow $w
    # 앱을 막 켠 프로세스의 첫 창이면 바로 가기 「실행: 최소화」를 따라 최소화돼서 뜰 수 있다 → 원래 크기로
    if ($w.WindowState -eq 'Minimized') { $w.WindowState = 'Normal'; [void]$w.Activate() }
    Set-WtMemoCaptureFocus
    # 열어 둔 탭은 창을 띄운 뒤에 불러온다(메모 파일을 읽느라 창이 늦게 뜨지 않게)
    & $script:captureLater $w { Restore-WtMemoCaptureTabs }
    $q
}

function Set-WtMemoCaptureFront($Q) {
    $w = $Q.Window
    if (-not $w.IsVisible) { & $script:captureShow $w }
    if ($w.WindowState -eq 'Minimized') { $w.WindowState = 'Normal' }
    # 맨 위 무리 안에서도 가장 앞으로(나중에 뜬 알람 창보다 앞)
    $w.Topmost = $false; $w.Topmost = $true
    [void]$w.Activate()
    Set-WtMemoCaptureFocus
}

# 조합 중인 한글을 글 칸에 맺는다: 포커스를 글 칸에서 뗀다(그 뒤에 글을 읽어 저장한다)
function Complete-WtMemoCaptureInput {
    $q = $script:capture
    if (-not $q -or -not $q.Current -or -not $q.Current.Box) { return }
    if ($q.Current.Box.IsKeyboardFocused) { [System.Windows.Input.Keyboard]::ClearFocus() }
}

# Esc · Ctrl+Enter = 저장하고 창 닫기, Ctrl+S = 저장, Ctrl+N 새 탭 · Ctrl+W 탭 닫기 · Ctrl+Tab 탭 옮기기 · Ctrl+O 찾아 열기 · Ctrl + + - 0 글자 크기.
# 한글 조합 중 누른 Ctrl 조합은 입력기가 가져간 키(ImeProcessedKey)로 온다. 보조 키 없이 온 것(조합 글자 · 조합을 취소하는 Esc)은 건드리지 않는다
function Invoke-WtMemoCaptureKey($KeyArgs) {
    $q = $script:capture
    if (-not $q) { return }
    $mods = Get-WtMemoModifiers
    $ctrl = ($mods -band [System.Windows.Input.ModifierKeys]::Control) -ne 0
    $shift = ($mods -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
    if (($mods -band [System.Windows.Input.ModifierKeys]::Alt) -ne 0) { return }
    $key = $KeyArgs.Key
    if ($key -eq [System.Windows.Input.Key]::ImeProcessed) {
        if (-not $ctrl) { return }
        $key = $KeyArgs.ImeProcessedKey
    }
    $name = [string]$key
    if ($q.QuickOpen) {
        # 찾아 열기 목록이 떠 있을 때: ↑↓ 고르기 · Enter 열기 · Esc 닫기. 글자는 찾기 칸이 받는다
        $done = $true
        switch ($name) {
            'Escape' { Close-WtMemoCaptureQuick }
            'Up' { Move-WtMemoCaptureQuickSelection -1 }
            'Down' { Move-WtMemoCaptureQuickSelection 1 }
            'Return' { Invoke-WtMemoCaptureQuickPick }
            default { $done = $false }
        }
        if ($done) { $KeyArgs.Handled = $true; return }
        if (-not $ctrl) { return }
    }
    if (-not $ctrl) {
        if ($name -ceq 'Escape' -and -not $shift) { $KeyArgs.Handled = $true; [void](Close-WtMemoCapture) }
        return
    }
    $done = $true
    switch ($name) {
        'Return' { [void](Close-WtMemoCapture) }
        'Tab' { Close-WtMemoCaptureQuick; Select-WtMemoCaptureNextTab $(if ($shift) { -1 } else { 1 }) }
        { $_ -cin 'OemPlus', 'Add' } { Step-WtMemoCaptureZoom 1 }
        { $_ -cin 'OemMinus', 'Subtract' } { Step-WtMemoCaptureZoom -1 }
        { $_ -cin 'D0', 'NumPad0' } { Set-WtMemoCaptureZoom 100 }
        default {
            if ($shift) { $done = $false; break }
            switch ($name) {
                'S' { [void](Save-WtMemoCapture) }
                'N' { Add-WtMemoCaptureTab }
                'W' { Close-WtMemoCaptureQuick; if ((Close-WtMemoCaptureTab $q.Current) -and $script:capture) { Set-WtMemoCaptureFocus } }
                'O' { if ($q.QuickOpen) { Close-WtMemoCaptureQuick } else { Open-WtMemoCaptureQuick } }
                default { $done = $false }
            }
        }
    }
    if ($done) { $KeyArgs.Handled = $true }
}

# 저장하고 창을 닫는다(X · Esc · Ctrl+Enter). 탭은 남아서 다음에 부르면 그대로 있다. 저장하지 못하면 창을 두고 이유를 보인다.
# -Force: 앱을 끝낼 때(그래도 닫는다)
function Close-WtMemoCapture([switch]$Force) {
    $q = $script:capture
    if (-not $q) { return $true }
    Complete-WtMemoCaptureInput
    if (-not (Save-WtMemoCapture) -and -not $Force) { Set-WtMemoCaptureFocus; return $false }
    if (-not $q.Restored) { Restore-WtMemoCaptureTabs }
    Save-WtMemoCaptureSetting
    $q.Closing = $true; $q.Timer.Stop(); $q.NoteTimer.Stop(); $q.UndoTimer.Stop(); $script:capture = $null
    try { & $script:captureClose $q.Window } catch { }
    $true
}

# 메모 탭에서 열기(탭 줄 오른쪽 단추 · 탭 우클릭): 저장하고 창을 닫은 뒤 앱 창을 앞으로 가져와 메모 탭에서 그 메모를 연다
function Open-WtMemoCaptureInTab($Tab) {
    $q = $script:capture
    if (-not $q) { return }
    if (-not $Tab) { $Tab = $q.Current }
    if (-not $Tab -or -not (Get-WtMemoCaptureTabText $Tab).Trim()) { return }
    if (-not (Close-WtMemoCapture)) { return }
    if ($Tab.Id) { & $script:captureOpenPage $Tab.Id }
}

# 앱 글자 크기 설정이 바뀌면 배율을 곱한 글 칸의 크기를 다시 맞춘다(자원이 바뀐 뒤에)
Register-WtSettingHandler {
    param($key, $value)
    if ($key -cne 'ui.fontScale' -or -not $script:capture) { return }
    [void]$script:capture.Window.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Loaded, [Action]{
            $q = $script:capture
            if (-not $q) { return }
            foreach ($t in $q.Tabs) { if ($t.Box) { Set-WtMemoCaptureBoxZoom $t.Box } }
        })
}

# ---- 도움말 -----------------------------------------------------------------------------------

$script:helpMd = $null
$script:helpRaw = $null

# 도움말의 마크다운 예시. 원문 · 보기를 바꿔 가며 문법을 본다
$script:markdownSample = @'
# 제목은 `#`, 소제목은 `##`

**굵게**, *기울임*, ~~취소선~~, ==형광펜==, `코드`, [링크](https://github.com)
[[메모 제목]]을 누르면 그 메모로, #태그 를 누르면 그 태그로 찾습니다.
줄을 한 번만 바꿔도 줄이 바뀝니다 (Obsidian과 같음).

- [x] 끝낸 일
- [ ] 할 일
- 목록
    1. 안쪽 번호 목록

> [!tip] 콜아웃
> `> [!종류] 제목`으로 씁니다. 종류: note · info · tip · success · question · warning · danger · bug · example · quote

> [!warning]- 접는 콜아웃 (눌러서 펼치기)
> `-`는 접힌 채로, `+`는 펼친 채로 시작합니다.

| 서버 | IP | 상태 |
|:--|:--|:-:|
| SRV-01 | 10.0.0.10 | 정상 |
| SRV-02 | 10.0.0.11 | 점검 |

```powershell
Get-Service | Where-Object Status -eq 'Running'   # 코드 블록은 [복사]로 한 번에 복사
```

```mermaid
flowchart LR
    A[요청] --> B{승인?}
    B -->|예| C[작업]
    B -->|아니오| D([반려])
```
'@

function New-WtMemoMarkdownHelpCard {
    $card = New-WtCard
    $col = New-WtStack Vertical 8
    [void](Add-WtChild $col (New-WtCardHeader '마크다운'))
    [void](Add-WtChild $col (New-WtText '메모 본문은 마크다운으로 보입니다. 원문을 누르면 아래 보기를 만든 글이 나옵니다.' 'T.Sub'))
    $mode = New-WtSegmented @(@('preview', '보기'), @('raw', '원문')) 'preview' 'WtHelpMd' {
        param($value)
        $script:helpMd.Visibility = if ($value -eq 'raw') { 'Collapsed' } else { 'Visible' }
        $script:helpRaw.Visibility = if ($value -eq 'raw') { 'Visible' } else { 'Collapsed' }
    }
    [void](Add-WtChild $col $mode)
    # 도움말에서는 [[링크]] · #태그가 갈 곳이 없으므로 무엇을 하는지만 알려 준다
    $script:helpMd = New-WtMarkdownView -OnLink {
        param($link)
        if ($link.Kind -eq 'wiki') { Show-WtMessage '메모에서 누르면 제목이 같은 메모를 엽니다.'; return $true }
        if ($link.Kind -eq 'tag') { Show-WtMessage '메모에서 누르면 이 태그로 찾습니다.'; return $true }
        $false
    }
    $script:helpMd.Margin = [System.Windows.Thickness]::new(0, 8, 0, 0)
    Set-WtMarkdownText $script:helpMd $script:markdownSample
    $script:helpRaw = [System.Windows.Controls.TextBox]::new()
    Set-WtStyle $script:helpRaw 'Reader'
    Set-WtResource $script:helpRaw 'FontFamily' 'Font.Mono'
    $script:helpRaw.Text = $script:markdownSample
    $script:helpRaw.Visibility = 'Collapsed'
    $script:helpRaw.Margin = [System.Windows.Thickness]::new(0, 8, 0, 0)
    [void](Add-WtChild $col $script:helpMd)
    [void](Add-WtChild $col $script:helpRaw)
    $card.Child = $col
    $card
}

# memo.json의 저장 상태가 바뀌면(쓰임 · 실패로 남음) 칸의 표시만 고친다. 다시 저장하지 않는다 (내용은 저장 통로가 가지고 있다)
Register-WtDataWriteHandler {
    param($path, $state)
    if ($path -ine (Get-WtStorePath 'memo')) { return }
    if ($script:ui.Count) { Update-WtMemoSaveStatus }
    if ($script:capture) { Update-WtMemoCaptureStatus }
}

Register-WtAddon -Id 'memo' -Title '메모' -Icon 0xE70B -Group '작업' -Order 40 -WarmUp Full `
    -NewView { New-WtMemoView } `
    -Refresh { param($view) Update-WtMemoView } `
    -OnOpen { param($OpenArgs) Open-WtMemoFromArgs $OpenArgs } `
    -Related @{
        Name = '메모'; Templates = @(@{ Id = 'blank'; Name = '빈 메모' }, @{ Id = 'call'; Name = '통화 메모' })
        Find = { param([string[]]$Keys) Find-WtMemoRelated $Keys }
        Pick = { param([string[]]$Exclude) Show-WtMemoPicker $Exclude }
        New = { param($Seed) New-WtMemoRelated $Seed }
        Window = { param($Key) [void](Show-WtMemoWindow $Key) }
    } `
    -ShortcutExists { param($Key) Test-WtMemoShortcut $Key } `
    -ShortcutTitle { param($Key) Get-WtMemoShortcutTitle $Key } `
    -PageKey { param($Key, $Modifiers) Invoke-WtMemoPageKey $Key $Modifiers } `
    -ImportLegacy { param($folder) Import-WtMemoLegacy $folder } `
    -FocusBack { $pane = Get-WtMemoActivePane; if ($pane -and $pane.Current) { Set-WtMemoEditorFocus $pane.Editor } } `
    -QuickCapture @{ Name = '빠른 메모'; Key = 'Ctrl + Alt + M'; Open = { [void](Show-WtMemoCapture) } } `
    -SavePending { (Save-WtMemoCapture) -and $(if ($script:ui.Count) { Save-WtMemoNow } else { $true }) } `
    -OnExit { [void](Close-WtMemoCapture -Force); if ($script:ui.Count) { [void](Save-WtMemoNow); Close-WtMemoEmptyTabs }; foreach ($w in @($script:memoWindows.Values)) { try { $w.Window.Close() } catch { } }; foreach ($timer in $script:saveTimer, $script:undoTimer, $script:indexTimer, $script:linkTimer, $script:searchTimer) { if ($timer) { $timer.Stop() } } } `
    -Help @('마크다운 메모를 탭과 두 칸으로 엽니다.', 'Ctrl+E로 편집 · 원문 · 읽기를 차례로 바꿉니다.', '찾기 칸에 #태그 · folder:업무 · updated:7d 같은 조건을 쓸 수 있습니다.',
        '백틱은 한 줄 선택을 인라인 코드로, 여러 줄 선택을 코드 블록으로 감싸며 빈 짝을 넣습니다. 닫는 백틱은 건너뛰고, 빈 짝 직후 Backspace는 둘 다 지웁니다.',
        '편집기 찾기 막대에서 Alt+C는 대소문자 구분, Alt+R은 정규식을 켜고 끕니다.',
        '정규식 바꾸기: $1 · ${이름} · $$ · \1~\9(그룹) · \n(줄바꿈) · \t(탭) · \\(역슬래시).') `
    -Shortcuts @(
        # 셋째 값은 도움말 → 단축키에서 이 탭 안의 주제(소제목). 많아서 주제별로 나눈다(11-24 승호)
        @('Ctrl + N', '새로 만들기 (새 탭)', '탭 · 창'), @('Ctrl + S', '바로 저장', '탭 · 창'), @('Ctrl + O', '메모 이름으로 찾아 열기', '탭 · 창'),
        @('Ctrl + W', '탭 닫기', '탭 · 창'), @('Ctrl + Shift + T', '닫은 탭 다시 열기', '탭 · 창'), @('Ctrl + Tab / Ctrl + Shift + Tab', '다음 / 이전 탭', '탭 · 창'),
        @('Ctrl + \', '오른쪽에 나눠 열기 (나눴으면 다른 칸으로)', '탭 · 창'), @('Alt + ← / Alt + →', '뒤로 / 앞으로 (링크 · 빠른 이동으로 간 메모)', '탭 · 창'),
        @('Ctrl + 클릭 · 가운데 클릭', '목록 · 링크를 새 탭에서 열기', '탭 · 창'),
        @('Ctrl + E', '편집 → 원문 → 읽기', '보기'), @('Ctrl + /', '편집 / 원문', '보기'),
        @('Ctrl + B / Ctrl + I', '굵게 / 기울임 (다시 누르면 풀기)', '서식'), @('Alt + Shift + 5', '취소선', '서식'),
        @('Ctrl + Shift + `', '인라인 코드 (다시 누르면 풀기)', '서식'), @('Ctrl + K', '링크 만들기', '서식'),
        @('Ctrl + L', '할 일 체크박스 넣기 · 완료 / 해제', '서식'),
        @('`', '한 줄은 인라인 코드 · 여러 줄은 코드 블록 · 빈 짝 넣기 · 닫는 짝 넘기기 (빈 짝 직후 Backspace = 둘 다 삭제)', '서식'),
        @('```', '줄 맨 앞에 치면 닫는 ``` 를 자동으로', '서식'), @('[[', '메모 링크 자동 완성 (↑↓ 고르기 · Enter)', '서식'),
        @('Enter', '목록 · 할 일 · 인용 이어 쓰기 (빈 항목 · 빈 인용 줄에서 Enter = 빈 줄을 두고 끝)', '목록 · 줄'),
        @('Tab / Shift + Tab', '목록 들여쓰기 / 내어쓰기', '목록 · 줄'), @('Alt + ↑ / Alt + ↓', '줄 옮기기', '목록 · 줄'),
        @('Ctrl + F / Ctrl + H / F3', '찾기 / 바꾸기 / 다음 찾기', '찾기 · 바꾸기'), @('Ctrl + Shift + F', '목록 찾기 칸으로', '찾기 · 바꾸기'),
        @('Alt + C / Alt + R', '찾기 막대에서 대소문자 구분 / 정규식', '찾기 · 바꾸기'),
        @('정규식 바꾸기', '$1 · ${이름} · $$ · \1~\9(그룹) · \n(줄바꿈) · \t(탭) · \\(역슬래시)', '찾기 · 바꾸기'),
        @('Ctrl + Z / Ctrl + Y', '실행 취소 / 다시 실행', '편집 · 붙여넣기'), @('Ctrl + Shift + V', '바꾸지 않고 붙여넣기', '편집 · 붙여넣기'),
        @('붙여넣기', '글을 고르고 URL을 붙이면 링크, 파일 경로는 경로 링크로', '편집 · 붙여넣기'),
        @('끌어 놓기', '탐색기의 파일 · 폴더를 놓으면 링크', '편집 · 붙여넣기'),
        @('Ctrl + Alt + M', '어디서든 빠른 메모 창을 열고 새 탭으로 (바로 가기 키를 만든 경우, 도움말 → 정보)', '빠른 메모'),
        @('Ctrl + N / Ctrl + W', '새 탭 / 탭 닫기 (메모는 남음)', '빠른 메모'), @('Ctrl + Tab / Ctrl + Shift + Tab', '다음 / 이전 탭', '빠른 메모'),
        @('Ctrl + O', '빠른 메모 찾아 열기 (닫은 것까지)', '빠른 메모'), @('Ctrl + + / Ctrl + - / Ctrl + 0', '글자 크게 / 작게 / 원래대로 (Ctrl + 휠)', '빠른 메모'),
        @('Esc / Ctrl + Enter', '저장하고 창 닫기 (빈 탭은 메모를 만들지 않음)', '빠른 메모'), @('Ctrl + S', '바로 저장', '빠른 메모')) `
    -HelpCard { New-WtMemoMarkdownHelpCard }

Export-ModuleMember -Function Get-WtMemoItems, Get-WtMemoSorted, Format-WtMemoTime, Import-WtMemoLegacy,
    New-WtMemo, Get-WtMemoTags, Set-WtMemoContent, Save-WtMemoItems,
    Find-WtMemoRelated, New-WtMemoRelated, Set-WtMemoTaskLine, Get-WtMemoTemplateBody
