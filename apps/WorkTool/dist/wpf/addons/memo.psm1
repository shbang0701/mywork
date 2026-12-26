# @wt-addon {"id":"memo","needs":["markdown"],"title":"메모","icon":59147,"group":"작업","order":40,"quickCapture":true,"captureName":"빠른 메모","captureKey":"Ctrl + Alt + M","related":{"name":"메모","templates":[{"id":"blank","name":"빈 메모"},{"id":"call","name":"통화 메모"}]},"hooks":["ShortcutExists","ShortcutTitle","SettingRows","ImportLegacy"],"styles":["Editor"]}
# WorkTool 새 버전(WPF) — memo 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\memo\Memo.psm1 ----
New-Module -Name 'WorkTool.addon.memo.Memo' -ScriptBlock {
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
#       memo.modal (메모 모달 창: 창 크기. 아래 「메모 모달 창」)
# 단축키(메모 화면 안)는 맨 아래 Register-WtAddon -Shortcuts. 편집 단축키(Ctrl+B · I · K · F 등)는 편집기가 처리한다.

$ErrorActionPreference = 'Stop'

$script:memoStore = $null   # 읽은 원자료/버전. 저장 뒤에는 새 핸들로 바꾼다 (MemoData.psm1).
$script:items = @()
$script:panes = [Collections.Generic.List[hashtable]]::new()   # 칸. 칸 = @{ Tabs; Current; Dirty; Loading; Editor; 화면 요소 … }
$script:active = 0           # 포커스가 있는 칸 번호
$script:ratio = 0.5          # 두 칸일 때 왼쪽 칸 비율
$script:closed = [Collections.Generic.List[hashtable]]::new()  # 닫은 탭 (Ctrl+Shift+T)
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
$script:listMenuRow = $null
$script:listMode = 'folder'       # folder · all · pinned · archived (설정 memo.listMode)
$script:baseListMode = 'folder'   # 필터 해제 시 복귀할 기본 모드 (folder · all)
$script:modeSyncing = $false
$script:expandedFolders = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
$script:selectedFolderId = ''     # 트리에서 선택한 폴더 id ('' = 없음, '__unfiled__' = 미분류)
$script:clickedFolderId = ''
$script:dragStartPoint = $null
$script:dragRow = $null
$script:dropTargetItem = $null
$script:indentCache = @{}
$script:unfiledFolderId = '__unfiled__'
$script:rowCache = @{}
$script:rowGetters = [scriptblock[]]@(
    { if ($null -eq $this.StampValue) { $this.StampValue = Format-WtMemoTime $this.Updated -Short }; $this.StampValue },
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
$script:listChips = [Collections.Generic.List[hashtable]]::new()   # 조건 칩 @{ Query; Label }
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
$script:shortcutIds = $null   # 바로 가기의 존재와 제목을 같은 id 사전에서 찾는다.
$script:shortcutStamp = ''
$script:listPage = 40        # 한 번에 만드는 목록 줄 수

Register-WtSettingDefault 'memo.mode' 'live'
Register-WtSettingDefault 'memo.tabs' $null
Register-WtSettingDefault 'memo.listMode' 'folder'
Register-WtSettingDefault 'memo.expandedFolders' @()

# ---- 데이터 (WPF 없이)
function Read-WtMemoStore {
    $script:memoStore = Open-WtMemoStore
    if ($script:memoStore.State -notin 'ok', 'missing') { throw $script:memoStore.Error }
    $prepared = Get-WtStorePreparation 'memo'
    $script:preparedMemo = if ($prepared -and $prepared.Value -and [object]::ReferenceEquals($script:memoStore.Doc, $prepared.Value.Document)) { $prepared.Value } else { $null }
}

function Get-WtMemoItems {
    Read-WtMemoStore
    if ($script:preparedMemo) { $script:preparedMemo.Live; return }
    (Get-WtMemoDetachedItems (Get-WtMemoLiveItems $script:memoStore.Items))
}

function Save-WtMemoItems([object[]]$Items) {
    if (-not $script:memoStore) { $script:memoStore = Open-WtMemoStore }
    $script:memoStore = Save-WtMemoDataItems -Store $script:memoStore -Items @($Items)
}

function Get-WtMemoSorted([object[]]$Items) { (Get-WtMemoUpdatedOrder $Items) }

function Format-WtMemoTime([string]$Stamp, [switch]$Short) {
    $t = [datetime]::MinValue
    if (-not [datetime]::TryParse($Stamp, [ref]$t)) { return $Stamp }
    Format-WtDate $t -Kind memo -Short:$Short
}

function Open-WtMemoRowToolTip($Element) {
    $row = $Element.DataContext
    if (-not $row) { return }
    if ($row.PSObject.Properties['RowKind'] -and $row.RowKind -ceq 'folder') {
        if ($row.IsUnfiled) {
            $Element.ToolTip = "미분류 ($($row.Count)개)"
        } else {
            $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
            $pathText = @(Get-WtMemoFolderPath -Folders $folders -FolderId ([string]$row.FolderId)) -join ' › '
            $label = if ($pathText) { $pathText } else { [string]$row.Title }
            $Element.ToolTip = "$label ($($row.Count)개)"
        }
        return
    }
    if (-not $row.PSObject.Properties['SnippetSource']) { return }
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
    [pscustomobject]@{ id = New-WtId; title = ''; body = ''; tags = @(); created = $now; updated = $now }
}

function Get-WtMemoTagModel([string]$Body) {
    if ($Body.Contains('#') -or $Body.Contains('&')) { ConvertTo-WtMarkdownModel $Body }
}

function Get-WtMemoTags([string]$Body, $Model = $null) {
    if ($null -eq $Model) { $Model = Get-WtMemoTagModel $Body }
    if ($null -eq $Model) { return }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $tags = [Collections.Generic.List[string]]::new()
    $walk = {
        param($list)
        foreach ($x in @($list)) {
            if ($null -eq $x) { continue }
            if ($x.T -eq 'tag' -and $seen.Add($x.Text)) { $tags.Add($x.Text) }
            foreach ($k in 'Inl', 'Title', 'Blocks', 'Items') { if ($x.$k) { & $walk $x.$k } }
            if ($x.Cells) { foreach ($c in $x.Cells) { & $walk $c } }
        }
    }
    & $walk $Model.Blocks
    $tags.ToArray()
}

function Set-WtMemoContent($Memo, [string]$Title, [string]$Body, [datetime]$When = (Get-Date), $Model = $null) {
    Set-WtMemoTextFields $Memo $Title $Body $When
    Set-WtField $Memo 'tags' @(Get-WtMemoTags $Body $Model)
    $Memo
}

function Set-WtMemoTextFields($Memo, [string]$Title, [string]$Body, [datetime]$When) {
    $t = $Title.Trim()
    if (-not $t -and $Body.Trim()) { $t = $When.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) }
    $Memo.title = $t
    $Memo.body = $Body
    Set-WtItemEdited $Memo (Get-WtMemoStamp $When)
}

function Find-WtMemoQuick([object[]]$Items, [string]$Query, [int]$Limit = 50) {
    (Find-WtMemoQuickData $Items $Query $Limit)
}

function Import-WtMemoLegacy([string]$Folder) {
    $rows = Import-WtLegacyCsv $Folder 'memo'
    if ($null -eq $rows) { return $null }
    $items = foreach ($r in $rows) {
        [ordered]@{
            id      = [string]$r.Id
            title   = [string]$r.Title
            body    = [string]$r.Body
            tags    = @()
            created = [string]$r.Created
            updated = [string]$r.Updated
        }
    }
    $script:memoStore = Save-WtMemoDataItems -Store (Open-WtMemoStore) -Items @($items) -Extra @{ importedFrom = $Folder }
    @($items).Count
}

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

# ---- 화면: 칸 · 탭 상태
function Initialize-WtMemoLookup {
    if ([object]::ReferenceEquals($script:lookupItems, $script:items)) { return }
    $script:lookupItems = $script:items
    $lookup = Get-WtMemoLookupData $script:items
    $script:itemsById = $lookup[0]
    $script:itemsByTitle = $lookup[1]
    $script:memoTitles = $lookup[2]
}

function Get-WtMemoById([string]$Id) { Initialize-WtMemoLookup; $script:itemsById[$Id] }

function Get-WtMemoModifiers { [Windows.Input.Keyboard]::Modifiers }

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
    @{ Id = $Id; Mode = $script:lastMode; Back = [Collections.Generic.List[string]]::new(); Forward = [Collections.Generic.List[string]]::new(); State = $null; Button = $null; Text = $null; Style = $null }
}

function Save-WtMemoPaneState($Pane) {
    if ($Pane.Current -and (Get-WtMemoById $Pane.Current.Id)) { $Pane.Current.State = @(Get-WtMemoEditorState $Pane.Editor)[-1] }
}

function Save-WtMemoTabs([switch]$IfChanged) {
    if (-not $script:restored) { return }
    $value = [ordered]@{
        mode   = $script:lastMode
        panes  = @(foreach ($p in $script:panes) {
                [ordered]@{ tabs = @(foreach ($t in $p.Tabs) { [string]$t.Id }); modes = @(foreach ($t in $p.Tabs) { [string]$t.Mode }); current = [int]$p.Tabs.IndexOf($p.Current) }
            })
        active = [int]$script:active
        ratio  = [Math]::Round([double]$script:ratio, 3)
    }
    if ($IfChanged -and (ConvertTo-Json $value -Depth 5 -Compress) -ceq (ConvertTo-Json (Get-WtSetting 'memo.tabs') -Depth 5 -Compress)) { return }
    try {
        $null = Set-WtSetting 'memo.tabs' $value -Deferred -UiState
    } catch { }   # 설정을 못 남겨도 메모 쓰기는 막지 않는다
}

function Add-WtMemoUse([string]$Id) {
    $title = Get-WtMemoTitle $Id
    Add-WtUse -Page 'memo' -Key $Id -Title $title -Sub '메모' -Icon 0xE70B
}

function Set-WtMemoStatus($Pane, [string]$State, [string]$Detail = '') {
    $s = $Pane.Status
    $stamp = if ($State -eq 'saved' -and $Pane.Current) { [string](Get-WtMemoById $Pane.Current.Id).updated } else { '' }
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
            $s.Content = New-WtButtonContent '저장하는 중 · 데이터 폴더가 늦게 답합니다' 0xE895
            Set-WtResource $s 'Foreground' 'B.Warn'
            $s.Visibility = 'Visible'
        }
        default { $s.Visibility = 'Collapsed' }
    }
    $s.Tag = $key
}

function Show-WtMemoPane($Pane) {
    $m = if ($Pane.Current) { Get-WtMemoById $Pane.Current.Id } else { $null }
    $mode = if ($Pane.Current -and $Pane.Current.Mode) { [string]$Pane.Current.Mode } else { $script:mode }
    $Pane.Loading = $true
    try {
        if ($m) {
            $Pane.TitleText.Text = $m.title
            $Pane.TitleBox.Text = $m.title
            Set-WtMemoMeta $Pane $m
            $null = Set-WtMemoEditorText $Pane.Editor ([string]$m.body) $mode
            $null = Set-WtMemoEditorState $Pane.Editor $Pane.Current.State
        } else {
            $Pane.TitleText.Text = ''
            $Pane.TitleBox.Text = ''
            Set-WtMemoMeta $Pane $null
            $null = Set-WtMemoEditorText $Pane.Editor '' $mode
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

function Set-WtMemoMeta($Pane, $Memo) {
    Update-WtMemoFolderCrumb $Pane $Memo
    $Pane.Meta.Text = if ($Memo) { "수정일 $(Format-WtMemoTime $Memo.updated)" } else { '' }
    $Pane.Meta.ToolTip = if ($Memo) { "생성일 $($Memo.created)`n수정일 $($Memo.updated)" } else { $null }
    $Pane.Tags.Children.Clear()
    foreach ($tag in @(if ($Memo) { $Memo.tags })) {
        if (-not $tag) { continue }
        $b = [Windows.Controls.Button]::new()
        Set-WtStyle $b 'Memo.Tag'
        $b.Content = "#$tag"; $b.Tag = [string]$tag; $b.ToolTip = '이 태그로 찾기'
        $b.Add_Click({ param($s, $e) Set-WtMemoSearch "#$($s.Tag)" })
        [void]$Pane.Tags.Children.Add($b)
    }
}

function Update-WtMemoFolderCrumb($Pane, $Memo) {
    if (-not $Pane -or -not $Pane.FolderCrumb) { return }
    if (-not $Memo) { $Pane.FolderCrumb.Visibility = 'Collapsed'; return }
    $Pane.FolderCrumb.Visibility = 'Visible'
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $fid = [string]$Memo.folder
    $parts = if ($fid) { @(Get-WtMemoFolderPath -Folders $folders -FolderId $fid) } else { @() }
    if ($parts.Count) {
        $label = $parts -join ' › '
        $Pane.FolderCrumbText.Text = $label
        Set-WtStyle $Pane.FolderCrumb 'Memo.FolderCrumb'
        [Windows.Automation.AutomationProperties]::SetName($Pane.FolderCrumb, "폴더: $label")
    } else {
        $Pane.FolderCrumbText.Text = '미분류'
        Set-WtStyle $Pane.FolderCrumb 'Memo.FolderCrumb.Unfiled'
        [Windows.Automation.AutomationProperties]::SetName($Pane.FolderCrumb, '폴더: 미분류')
    }
}

function Update-WtMemoAllFolderCrumbs {
    foreach ($p in $script:panes) {
        if ($p.Current) { Update-WtMemoFolderCrumb $p (Get-WtMemoById $p.Current.Id) }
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
    [Windows.Automation.AutomationProperties]::SetName($Pane.ViewButton, $look[1])
    if ([object]::ReferenceEquals($Pane, (Get-WtMemoActivePane))) { $script:mode = $mode }
}

function Update-WtMemoPaneSide($Pane, [double]$Width) {
    $side = if ($Width -lt 480) { 20 } else { [Math]::Floor([Math]::Max(44, ($Width - 680) / 2)) }
    $Pane.Head.Margin = [Windows.Thickness]::new($side, 16, $side, 8)
    $null = Set-WtMemoEditorSide $Pane.Editor $side
}

# ---- 탭 줄
function Invoke-WtMemoTabClose($Context) {
    if ($Context.Pane) { [void](Close-WtMemoTab $Context.Pane $Context.Tab) }
    elseif ((Close-WtMemoCaptureTab $Context) -and $script:capture) { Set-WtMemoCaptureFocus }
}

function New-WtMemoTabControl($Tab,$Context) {
    $button=[Windows.Controls.Button]::new()
    $row=[Windows.Controls.DockPanel]::new()
    $x=[Windows.Controls.Button]::new()
    $text=[Windows.Controls.TextBlock]::new()
    Set-WtStyle $button 'Memo.Tab'
    Set-WtStyle $x 'Memo.TabClose'
    Set-WtStyle $text 'Memo.TabText'
    $x.ToolTip='닫기 (Ctrl+W)'
    [Windows.Automation.AutomationProperties]::SetName($x,'탭 닫기')
    $x.Tag=$button.Tag=$Context
    $x.Add_Click({ param($s,$e) $e.Handled=$true; Invoke-WtMemoTabClose $s.Tag })
    $button.Add_PreviewMouseDown({
        param($s,$e)
        if ($e.ChangedButton -ne [Windows.Input.MouseButton]::Middle) { return }
        $e.Handled=$true
        Invoke-WtMemoTabClose $s.Tag
    })
    [Windows.Controls.DockPanel]::SetDock($x,'Right')
    [void]$row.Children.Add($x); [void]$row.Children.Add($text)
    $button.Content=$row
    $Tab.Button=$button; $Tab.Text=$text; $Tab.Close=$x; $Tab.Style='Memo.Tab'; $Tab.NaturalKey=''
    $button
}

function New-WtMemoTabButton($Pane, $Tab) {
    if ($Tab.Button -and !$Tab.Button.Parent -and [object]::ReferenceEquals($Tab.Button.Tag.Pane,$Pane)) { return $Tab.Button }
    $b=New-WtMemoTabControl $Tab @{Pane=$Pane; Tab=$Tab}
    $b.Add_Click({ param($s, $e) [void](Select-WtMemoTab $s.Tag.Pane $s.Tag.Tab) })
    $menu = New-WtHomePinContextMenu
    $menu.Tag = $b.Tag
    foreach ($spec in @(@('close', '닫기', 'Ctrl+W'), @('others', '다른 탭 닫기', ''), @('side', '오른쪽에 나눠 열기', 'Ctrl+\'))) {
        $mi = [Windows.Controls.MenuItem]::new()
        $mi.Header = $spec[1]
        $mi.InputGestureText = $spec[2]
        $mi.Tag = $spec[0]
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($mi, $true)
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

function Get-WtMemoTabCap([double[]]$Natural, [double]$Room, [double]$Gap, [double]$Min, [double]$Max) {
    $n = $Natural.Count
    if (-not $n) { return $Max }
    $free = $Room - $Gap * $n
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

function Get-WtMemoTabNatural($Tab) {
    $t = $Tab.Text; $b = $Tab.Button
    $dpi = [Windows.Media.VisualTreeHelper]::GetDpi($t).PixelsPerDip
    $key = "$($t.Text)`n$($t.FontFamily)`n$($t.FontSize)`n$($t.FontWeight)`n$dpi`n$($b.Padding)`n$($Tab.Close.Width)"
    if ($Tab.NaturalKey -cne $key) {
        $face = [Windows.Media.Typeface]::new($t.FontFamily, $t.FontStyle, $t.FontWeight, $t.FontStretch)
        $ft = [Windows.Media.FormattedText]::new($t.Text, [Globalization.CultureInfo]::CurrentUICulture,
            [Windows.FlowDirection]::LeftToRight, $face, $t.FontSize, $t.Foreground, $dpi)
        $Tab.Natural = [Math]::Ceiling($ft.WidthIncludingTrailingWhitespace) + $b.Padding.Left + $b.Padding.Right + $Tab.Close.Width
        $Tab.NaturalKey = $key
    }
    [double]$Tab.Natural
}

function Update-WtMemoTabFit($Pane) {
    $grid = $Pane.BarGrid
    if (-not $grid -or $grid.ActualWidth -le 0) { return }
    $min = $grid.TryFindResource('F.MemoTab.MinWidth'); $max = $grid.TryFindResource('F.MemoTab.MaxWidth')
    if ($null -eq $min -or $null -eq $max) { return }
    $tools = $Pane.BarTools
    $room = $grid.ActualWidth - $tools.ActualWidth - $tools.Margin.Left - $tools.Margin.Right
    Set-WtMemoTabFit $Pane $room $min $max
}

function Set-WtMemoTabFit($Pane,[double]$Room,[double]$Min,[double]$Max,[switch]$Capture) {
    $natural = [Collections.Generic.List[double]]::new()
    $gap = 0.0
    foreach ($t in $Pane.Tabs) {
        if (-not $t.Button) { continue }
        $w = Get-WtMemoTabNatural $t
        if ([double]::IsNaN($w)) { return }   # 아직 모양을 못 받았다. 배치되면 탭 줄 크기가 바뀌어 다시 온다
        $natural.Add($w)
        $gap = $t.Button.Margin.Left + $t.Button.Margin.Right
    }
    $cap = Get-WtMemoTabCap $natural.ToArray() $Room $gap $Min $Max
    $overflow = $cap -lt 0
    if ($overflow) { $cap = $Min }
    $i = 0
    foreach ($t in $Pane.Tabs) {
        if (-not $t.Button) { continue }
        $width = if ($natural[$i] -gt $cap) { $cap } else { [double]::NaN }
        $i++
        if ($t.Button.MaxWidth -ne $cap) { $t.Button.MaxWidth = $cap }
        if (-not $t.Button.Width.Equals($width)) { $t.Button.Width = $width }
    }
    $vis = if ($overflow) { 'Visible' } else { 'Collapsed' }
    $side=0.0
    foreach ($b in $Pane.ScrollLeft, $Pane.ScrollRight) {
        if ($b.Visibility -ne $vis) { $b.Visibility = $vis }
        if ($Capture -and $overflow) { $side += $(if ([double]::IsNaN($b.Width)) { 24.0 } else { $b.Width }) + $b.Margin.Left + $b.Margin.Right }
    }
    if ($Capture) { $Pane.Scroll.MaxWidth=[Math]::Max(0.0,$Room-$side) }
    Update-WtMemoTabScrollButtons $Pane
    Show-WtMemoCurrentTab $Pane
}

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

function Move-WtMemoTabScroll($Pane, [int]$Step) {
    $sv = $Pane.Scroll
    $from = $sv.HorizontalOffset; $view = $sv.ViewportWidth
    $to = if ($Step -gt 0) { $sv.ScrollableWidth } else { 0 }
    $tabs = @($Pane.Tabs | Where-Object { $_.Button })
    if ($Step -lt 0) { [array]::Reverse($tabs) }
    foreach ($t in $tabs) {
        $x = $t.Button.TransformToAncestor($Pane.Strip).Transform([Windows.Point]::new(0, 0)).X
        if ($Step -gt 0) {
            $end = $x + $t.Button.ActualWidth
            if ($end -gt $from + $view + 0.5) { $to = $end - $view; break }
        } elseif ($x -lt $from - 0.5) { $to = $x; break }
    }
    $sv.ScrollToHorizontalOffset([Math]::Max(0, [Math]::Min($sv.ScrollableWidth, $to)))
}

function Show-WtMemoCurrentTab($Pane) {
    if ($Pane.Current -and $Pane.Current.Button) { $Pane.Current.Button.BringIntoView() }
}

function New-WtMemoTabScrollButton($Pane, [int]$Step) {
    $b = [Windows.Controls.Button]::new()
    Set-WtStyle $b $(if ($Step -lt 0) { 'Memo.TabScroll' } else { 'Memo.TabScroll.End' })
    $b.Content = [string][char]$(if ($Step -lt 0) { 0xE76B } else { 0xE76C })
    $b.Tag = @{ Pane = $Pane; Step = $Step }
    $b.Visibility = 'Collapsed'
    [Windows.Automation.AutomationProperties]::SetName($b, $(if ($Step -lt 0) { '왼쪽 탭 보기' } else { '오른쪽 탭 보기' }))
    $b.Add_Click({ param($s, $e) Move-WtMemoTabScroll $s.Tag.Pane $s.Tag.Step })
    $b
}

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

# ---- 칸 만들기 · 나누기
function New-WtMemoPane {
    $pane = @{ Tabs = [Collections.Generic.List[hashtable]]::new(); Current = $null; Dirty = $false; Loading = $false }
    $card = [Windows.Controls.Border]::new()
    Set-WtStyle $card 'Memo.Pane'
    $card.Tag = $pane
    $card.Add_PreviewMouseDown({ param($s, $e) Set-WtMemoActivePane $s.Tag })
    $card.Add_GotKeyboardFocus({ param($s, $e) Set-WtMemoActivePane $s.Tag })
    $card.Add_Loaded({ param($s, $e) Update-WtMemoTabFit $s.Tag })
    $dock = [Windows.Controls.DockPanel]::new()

    $bar = [Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Memo.TabBar'
    $barGrid = [Windows.Controls.Grid]::new()
    foreach ($star in $false, $true, $false, $false) {
        $col = [Windows.Controls.ColumnDefinition]::new()
        $col.Width = if ($star) { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }
        $barGrid.ColumnDefinitions.Add($col)
    }
    $barGrid.Tag = $pane
    $barGrid.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoTabFit $s.Tag } })
    $scrollLeft = New-WtMemoTabScrollButton $pane -1
    [void]$barGrid.Children.Add($scrollLeft)
    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.HorizontalScrollBarVisibility = 'Hidden'
    $scroll.VerticalScrollBarVisibility = 'Disabled'
    $scroll.Focusable = $false
    $scroll.Tag = $pane
    $scroll.Add_PreviewMouseWheel({ param($s, $e) $s.ScrollToHorizontalOffset($s.HorizontalOffset - $e.Delta); $e.Handled = $true })
    $scroll.Add_ScrollChanged({ param($s, $e) Update-WtMemoTabScrollButtons $s.Tag; $e.Handled = $true })
    $strip = [Windows.Controls.StackPanel]::new()
    Set-WtStyle $strip 'Memo.TabStrip'
    $strip.Tag = $pane
    $strip.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoTabFit $s.Tag } })
    $scroll.Content = $strip
    [Windows.Controls.Grid]::SetColumn($scroll, 1)
    [void]$barGrid.Children.Add($scroll)
    $scrollRight = New-WtMemoTabScrollButton $pane 1
    [Windows.Controls.Grid]::SetColumn($scrollRight, 2)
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
    [Windows.Controls.Grid]::SetColumn($barTools, 3)
    [void]$barGrid.Children.Add($barTools)
    $bar.Child = $barGrid
    [Windows.Controls.DockPanel]::SetDock($bar, 'Top')
    [void]$dock.Children.Add($bar)

    $undoHost = [Windows.Controls.ContentControl]::new()
    $undoHost.Focusable = $false
    $undoHost.Margin = [Windows.Thickness]::new(20, 8, 20, 8)
    [Windows.Controls.DockPanel]::SetDock($undoHost, 'Bottom')
    [void]$dock.Children.Add($undoHost)

    $head = New-WtStack Vertical 4
    $folderCrumb = [Windows.Controls.Button]::new()
    Set-WtStyle $folderCrumb 'Memo.FolderCrumb.Unfiled'
    [Windows.Automation.AutomationProperties]::SetAutomationId($folderCrumb, 'Memo-FolderCrumb')
    [Windows.Automation.AutomationProperties]::SetName($folderCrumb, '폴더: 미분류')
    $crumbRow = New-WtStack Horizontal 6
    $crumbIcon = New-WtIcon 0xE8B7
    Set-WtResource $crumbIcon 'FontSize' 'F.Caption'
    $crumbIcon.VerticalAlignment = 'Center'
    $folderCrumbText = [Windows.Controls.TextBlock]::new()
    $folderCrumbText.Text = '미분류'
    $folderCrumbText.VerticalAlignment = 'Center'
    $folderCrumbText.TextWrapping = 'NoWrap'
    $folderCrumbText.TextTrimming = 'CharacterEllipsis'
    [void](Add-WtChild $crumbRow $crumbIcon)
    [void](Add-WtChild $crumbRow $folderCrumbText)
    $folderCrumb.Content = $crumbRow
    $folderCrumb.ToolTip = '눌러서 폴더 바꾸기'
    $folderCrumb.Tag = $pane
    $folderCrumb.ContextMenu = New-WtHomePinContextMenu
    $folderCrumb.Add_Click({
            param($s, $e)
            $p = $s.Tag
            Set-WtMemoActivePane $p
            if (-not $p.Current) { return }
            Set-WtMemoFolderMoveMenu $s.ContextMenu $p.Current.Id -NewFolderLabel '새 폴더로 옮기기…'
            Open-WtButtonMenu $s
        })
    $titleText = New-WtText '' 'Memo.TitleText'
    $titleBox = [Windows.Controls.TextBox]::new()
    Set-WtStyle $titleBox 'Input.Title'
    $titleBox.ToolTip = '제목 (비우면 저장 시각)'
    $titleBox.Tag = $pane
    $titleBox.Add_TextChanged({ param($s, $e) Set-WtMemoDirty $s.Tag })
    $titleBox.Add_LostKeyboardFocus({ [void](Save-WtMemoNow) })
    $titleBox.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -notin 'Return', 'Tab' -or (Get-WtMemoModifiers) -ne [Windows.Input.ModifierKeys]::None) { return }
            $p = $s.Tag
            if (-not $p.Current) { return }
            $e.Handled = $true
            $null = Set-WtMemoEditorState $p.Editor @{ Line = 0; Col = 0; Scroll = 0 }
            $null = Set-WtMemoEditorFocus $p.Editor
        })
    $metaRow = [Windows.Controls.DockPanel]::new()
    $status = [Windows.Controls.Label]::new()
    Set-WtResource $status 'FontFamily' 'Font.UI'
    Set-WtResource $status 'FontSize' 'F.Small'
    $status.Padding = [Windows.Thickness]::new(0)
    $status.Margin = [Windows.Thickness]::new(12, 0, 0, 0)
    $status.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($status, 'Right')
    [void]$metaRow.Children.Add($status)
    $tags = New-WtStack Horizontal
    $tags.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($tags, 'Left')
    [void]$metaRow.Children.Add($tags)
    $meta = New-WtText '' 'T.Sub'
    $meta.VerticalAlignment = 'Center'
    $meta.TextWrapping = 'NoWrap'
    $meta.TextTrimming = 'CharacterEllipsis'
    [void]$metaRow.Children.Add($meta)
    [void](Add-WtChild $head $folderCrumb)
    [void](Add-WtChild $head $titleText)
    [void](Add-WtChild $head $titleBox)
    [void](Add-WtChild $head $metaRow)
    [Windows.Controls.DockPanel]::SetDock($head, 'Top')

    $center = [Windows.Controls.DockPanel]::new()
    $center.Tag = $pane
    $center.Add_SizeChanged({ param($s, $e) Update-WtMemoPaneSide $s.Tag $e.NewSize.Width })
    [void]$center.Children.Add($head)
    $body = [Windows.Controls.Grid]::new()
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
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($emptyQuick, $true)
    $empty = New-WtEmptyState -Buttons $emptyAdd, $emptyQuick
    [void]$body.Children.Add($empty.Root)
    [void]$center.Children.Add($body)
    [void]$dock.Children.Add($center)
    $card.Child = $dock

    $pane.Root = $card; $pane.Strip = $strip; $pane.Scroll = $scroll; $pane.Head = $head
    $pane.BarGrid = $barGrid; $pane.BarTools = $barTools; $pane.ScrollLeft = $scrollLeft; $pane.ScrollRight = $scrollRight
    $pane.TitleText = $titleText; $pane.TitleBox = $titleBox; $pane.Meta = $meta; $pane.Tags = $tags; $pane.Status = $status
    $pane.FolderCrumb = $folderCrumb; $pane.FolderCrumbText = $folderCrumbText
    $pane.Editor = $ed; $pane.Empty = $empty.Root; $pane.EmptyText = $empty.Text; $pane.EmptyQuick = $emptyQuick
    $pane.ViewButton = $viewButton; $pane.More = $more; $pane.UndoHost = $undoHost
    Update-WtMemoPaneSide $pane 0
    $pane
}

function Add-WtMemoPane {
    $pane = @(New-WtMemoPane | Where-Object { $_ -is [hashtable] })[-1]
    $script:panes.Add($pane)
    [void]$script:ui.PaneGrid.Children.Add($pane.Root)
    $null = Update-WtMemoSplit
}

function Get-WtMemoLastPane { $script:panes[$script:panes.Count - 1] }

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

function Update-WtMemoPaneLayout {
    if ($script:panes.Count -lt 2) { return }
    if (-not $script:panes[1].Tabs.Count) { Remove-WtMemoPaneAt 1 }
    elseif (-not $script:panes[0].Tabs.Count) { Remove-WtMemoPaneAt 0 }
}

function Update-WtMemoSplit {
    $u = $script:ui
    $split = $script:panes.Count -gt 1
    $r = [Math]::Max(0.2, [Math]::Min(0.8, [double]$script:ratio))
    $u.PaneCol0.Width = [Windows.GridLength]::new($(if ($split) { $r } else { 1 }), 'Star')
    $u.PaneCol1.Width = [Windows.GridLength]::new($(if ($split) { 8 } else { 0 }))
    $u.PaneCol2.Width = if ($split) { [Windows.GridLength]::new(1 - $r, 'Star') } else { [Windows.GridLength]::new(0) }
    $u.PaneCol0.MinWidth = if ($split) { 280 } else { 0 }
    $u.PaneCol2.MinWidth = if ($split) { 280 } else { 0 }
    $u.Splitter.Visibility = if ($split) { 'Visible' } else { 'Collapsed' }
    for ($i = 0; $i -lt $script:panes.Count; $i++) { [Windows.Controls.Grid]::SetColumn($script:panes[$i].Root, $i * 2) }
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

function Get-WtMemoOtherPane($Pane, [switch]$Create) {
    if ($script:panes.Count -lt 2) {
        if (-not $Create) { return $null }
        Add-WtMemoPane
        return Get-WtMemoLastPane
    }
    if ([object]::ReferenceEquals($script:panes[0], $Pane)) { $script:panes[1] } else { $script:panes[0] }
}

# ---- 탭 열기 · 닫기 · 옮기기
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
    $script:selectedFolderId = ''
    $openedMemo = Get-WtMemoById $Id
    $treeExpanded = $false
    if ($openedMemo -and (Test-WtMemoTreeMode)) {
        $treeExpanded = Expand-WtMemoAncestors ([string]$openedMemo.folder)
    }
    Show-WtMemoPane $Pane
    Update-WtMemoTabTexts
    Update-WtMemoTabStyles
    if ($treeExpanded) { Update-WtMemoList } else { Sync-WtMemoListSelection }
    Save-WtMemoTabs
    Add-WtMemoUse $Id
    Add-WtMemoOpened $Id
    if ($replaced -and $replaced -cne $Id -and (Remove-WtMemoIfEmpty $replaced)) { Request-WtMemoListUpdate }
    $true
}

function Test-WtMemoEmpty($Memo) {
    $null -ne $Memo -and -not ([string]$Memo.title).Trim() -and -not ([string]$Memo.body).Trim()
}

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

function Close-WtMemoEmptyTabs {
    foreach ($p in @($script:panes)) {
        foreach ($t in @($p.Tabs)) {
            if (-not $script:panes.Contains($p) -or -not $p.Tabs.Contains($t)) { continue }
            if (Test-WtMemoEmpty (Get-WtMemoById $t.Id)) { [void](Close-WtMemoTab $p $t -NoHistory) }
        }
    }
}

function Request-WtMemoListUpdate {
    if ($script:listRefreshQueued -or -not $script:ui.List) { return }
    $script:listRefreshQueued = $true
    [void]$script:ui.List.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal, [Action] { $script:listRefreshQueued = $false; Update-WtMemoList })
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
    $script:selectedFolderId = ''
    $tabMemo = Get-WtMemoById $Tab.Id
    $treeExpanded = $false
    if ($tabMemo -and (Test-WtMemoTreeMode)) {
        $treeExpanded = Expand-WtMemoAncestors ([string]$tabMemo.folder)
    }
    Show-WtMemoPane $Pane
    Update-WtMemoTabStyles
    if ($treeExpanded) { Update-WtMemoList } else { Sync-WtMemoListSelection }
    Save-WtMemoTabs
    Add-WtMemoUse $Tab.Id
    Add-WtMemoOpened $Tab.Id
    $true
}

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

function Move-WtMemoTab($Pane, $Tab) {
    $other = Get-WtMemoOtherPane $Pane
    if (-not $other) { return $false }
    if ([object]::ReferenceEquals($Pane.Current, $Tab) -and -not (Save-WtMemoNow)) { return $false }
    $memoId = $Tab.Id
    $state = if ([object]::ReferenceEquals($Pane.Current, $Tab)) { Get-WtMemoEditorState $Pane.Editor } else { $Tab.State }
    if (-not (Close-WtMemoTab $Pane $Tab -NoHistory)) { return $false }
    if (-not $script:panes.Contains($other)) { $other = $script:panes[0] }
    $ok = Open-WtMemo $memoId 'tab' $other
    if ($ok -and $other.Current -and $other.Current.Id -eq $memoId -and $state) { $null = Set-WtMemoEditorState $other.Editor $state }
    $ok
}

function Select-WtMemoNextTab([int]$Step) {
    $p = Get-WtMemoActivePane
    if (-not $p -or $p.Tabs.Count -lt 2) { return }
    $i = $p.Tabs.IndexOf($p.Current)
    $n = $p.Tabs.Count
    [void](Select-WtMemoTab $p $p.Tabs[(($i + $Step) % $n + $n) % $n])
}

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

function Move-WtMemoHistory([int]$Step) {
    $p = Get-WtMemoActivePane
    if (-not $p -or -not $p.Current) { return }
    $tab = $p.Current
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
    if ($replaced -cne [string]$target -and (Remove-WtMemoIfEmpty $replaced)) { Update-WtMemoList }
}

function Close-WtMemoTabsFor([string]$Id) {
    $changed = [Collections.Generic.List[hashtable]]::new()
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
        $ids = [Collections.Generic.List[string]]::new()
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
    $curId = Get-WtMemoCurrentId
    if ($curId) {
        $curMemo = Get-WtMemoById $curId
        if ($curMemo) { [void](Expand-WtMemoAncestors ([string]$curMemo.folder)) }
    }
    foreach ($p in $script:panes) { Update-WtMemoTabStrip $p; Show-WtMemoPane $p }
    Update-WtMemoSplit
    $script:restored = $true
    Save-WtMemoTabs -IfChanged
}

# ---- 저장
function Get-WtMemoSaveLook {
    $st = Get-WtDataWriteStatus (Get-WtStorePath 'memo')
    switch ($st.State) {
        'writing' { @('writing', '') }
        'failed' { @('error', "$($st.Message) Ctrl+S로 다시 저장합니다.") }
        default { @('saved', '') }
    }
}

function Update-WtMemoSaveStatus {
    if (-not $script:ui.Count) { return }
    $look = Get-WtMemoSaveLook
    foreach ($p in $script:panes) { if ($p.Current -and -not $p.Dirty) { Set-WtMemoStatus $p $look[0] $look[1] } }
}

function Save-WtMemoNow([switch]$Retry, $Timer = $null) {
    if ($script:saveTimer) { $script:saveTimer.Stop() }
    $dirty = @($script:panes | Where-Object { $_.Dirty })
    $pending = $script:saveTimer.Tag
    if (-not $dirty.Count) {
        if ($Retry -and (Get-WtDataWriteStatus (Get-WtStorePath 'memo')).State -eq 'failed') {
            try { Resume-WtDataWrites (Get-WtStorePath 'memo') } catch { }
            Update-WtMemoSaveStatus
        }
        if (-not $pending) { return $true }
    }
    $activePane = Get-WtMemoActivePane
    $ordered = @($dirty | Where-Object { -not [object]::ReferenceEquals($_, $activePane) }) + @($dirty | Where-Object { [object]::ReferenceEquals($_, $activePane) })
    $byId = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($id in $pending.Keys) { $byId[$id] = Copy-WtItem $pending[$id] }
    $modelsById = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    foreach ($p in $ordered) {
        $m = if ($p.Current) { Get-WtMemoById $p.Current.Id } else { $null }
        if (-not $m) { Set-WtMemoStatus $p 'error' '편집 중인 메모를 찾을 수 없습니다.'; return $false }
        $candidate = if ($byId.ContainsKey([string]$m.id)) { $byId[[string]$m.id] } else { Copy-WtItem $m }
        Set-WtMemoTextFields $candidate $p.TitleBox.Text (Get-WtMemoEditorText $p.Editor) (Get-Date)
        $byId[[string]$m.id] = $candidate
    }
    $defer = $Timer -and $dirty.Count
    $write = $dirty.Count -gt 0
    if (-not $defer) {
        foreach ($item in $byId.Values) {
            $model = ConvertTo-WtMarkdownModel $item.body
            $modelsById[$item.id] = $model
            $tags = @(Get-WtMemoTags $item.body $model)
            if ($item.tags -isnot [array] -or ($item.tags -join "`n") -cne ($tags -join "`n")) {
                Set-WtField $item 'tags' $tags
                $write = $true
            }
        }
    }
    try {
        if ($write) {
            $records = $script:memoStore.Items.Clone()
            $ids = Get-WtMemoIdArray $records
            foreach ($id in $byId.Keys) {
                $at = [array]::IndexOf($ids, $id)
                while ($at -ge 0 -and $records[$at].id -isnot [string]) { $at = [array]::IndexOf($ids, $id, $at + 1) }
                if ($at -lt 0 -or (Test-WtDeleted $records[$at])) { throw '편집 중인 메모를 찾을 수 없습니다.' }
                $records[$at] = Copy-WtItem $byId[$id]
            }
            $script:memoStore = Save-WtStore $script:memoStore $records -Background
        }
    } catch {
        $msg = $_.Exception.Message
        foreach ($p in $script:panes) { if ($p.Current.Id -cin $byId.Keys) { Set-WtMemoStatus $p 'error' $msg } }
        return $false
    }
    foreach ($p in $dirty) { $p.Dirty = $false }
    if ($write) { $script:viewStamp = Get-WtMemoViewStamp }
    if ($defer) {
        $Timer.Tag = $byId
        $Timer.Start()
        Update-WtMemoSaveStatus
        return $true
    }
    $script:saveTimer.Tag = $null
    $next = $script:items.Clone()
    foreach ($id in $byId.Keys) { $next[[array]::IndexOf($script:items, $script:itemsById[$id])] = $byId[$id] }
    $first = $script:items[0]
    $written = $byId[[string]$first.id]
    $same = $byId.Count -eq 1 -and $written -and $written.title -ceq $first.title
    if ($same) {
        $script:items = $next
        $script:lookupItems = $next
        $script:itemsById[$written.id] = $written
        $script:itemsByTitle[$written.title.Trim()] = $written
    } else { $script:items = @(Get-WtMemoSorted $next) }
    $slot = if ($same -and $script:listResult.Tree -and (Test-WtMemoTreeMode)) { $script:listRows.IndexOf($script:rowCache[$first.id]) } else { -1 }
    foreach ($id in $byId.Keys) { Update-WtMemoIndexItem $byId[$id] -Model $modelsById[$id] }
    $look = Get-WtMemoSaveLook
    foreach ($p in $script:panes) {
        if (-not $p.Current -or -not $byId.ContainsKey([string]$p.Current.Id)) { continue }
        Update-WtMemoPaneContent $p
        Set-WtMemoStatus $p $look[0] $look[1]
    }
    Update-WtMemoTabTexts
    if ($slot -ge 0) {
        $row = $script:listRows[$slot]
        $script:listUpdating = $true
        try { $script:listRows[$slot] = (New-WtMemoViewRows @($written) $script:rowGetters $script:rowCache -Tree -Depth $row.Depth -Indent $row.Indent)[0] } finally { $script:listUpdating = $false }
        Sync-WtMemoListSelection
    } else { Update-WtMemoList }
    $activeId = if ($activePane -and $activePane.Current) { [string]$activePane.Current.Id } else { '' }
    if ($activeId -and $modelsById.ContainsKey($activeId)) { Update-WtMemoToc $modelsById[$activeId] $activeId } else { Update-WtMemoToc }
    $true
}

function Set-WtMemoDirty($Pane) {
    if (-not $Pane -or $Pane.Loading -or -not $Pane.Current) { return }
    $Pane.Dirty = $true
    Set-WtMemoStatus $Pane 'dirty'
    $script:saveTimer.Stop()
    $script:saveTimer.Start()
}

# ---- 메모 만들기 · 지우기
function Get-WtMemoNewTargetFolder([switch]$Explicit, [AllowNull()][string]$Folder) {
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $valid = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($entry in $folders) {
        $fid = [string](Get-WtField $entry 'id')
        if ($fid) { [void]$valid.Add($fid) }
    }
    if ($Explicit) {
        if ($Folder -and $Folder -cne $script:unfiledFolderId -and $valid.Contains($Folder)) { return $Folder }
        return $null
    }
    if ($script:selectedFolderId) {
        if ($script:selectedFolderId -cne $script:unfiledFolderId -and $valid.Contains($script:selectedFolderId)) { return $script:selectedFolderId }
        return $null
    }
    $curId = Get-WtMemoCurrentId
    if ($curId) {
        $cur = Get-WtMemoById $curId
        if ($cur) {
            $curFolder = [string]$cur.folder
            if ($curFolder -and $valid.Contains($curFolder)) { return $curFolder }
        }
    }
    $null
}

function Add-WtMemo([string]$Title = '', [string]$How = 'tab', $Pane, [switch]$History, [switch]$Edit, [AllowNull()][string]$Folder) {
    if (-not (Save-WtMemoNow)) { return $null }
    $m = New-WtMemo
    if ($Title) { $m.title = $Title }
    $targetFolder = Get-WtMemoNewTargetFolder -Explicit:$PSBoundParameters.ContainsKey('Folder') -Folder $Folder
    if ($targetFolder) { $m | Add-Member -NotePropertyName folder -NotePropertyValue $targetFolder -Force }
    $next = @($m) + @($script:items)
    try { Save-WtMemoItems $next } catch { Show-WtError $_ '새 메모 저장'; return $null }
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $m
    [void](Expand-WtMemoAncestors $targetFolder)
    $script:selectedFolderId = ''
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
    $list = [Collections.Generic.List[object]]::new()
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

# ---- 모드 (편집 · 원문 · 읽기)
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

function Switch-WtMemoView { Set-WtMemoMode $(@{ live = 'source'; source = 'read'; read = 'live' }[$script:mode]) }

function Switch-WtMemoSource { Set-WtMemoMode $(if ($script:mode -eq 'source') { 'live' } else { 'source' }) }

# ---- 링크 · 빠른 이동
function Get-WtMemoTitles { Initialize-WtMemoLookup; $script:memoTitles }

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
    $rows = [Collections.Generic.List[object]]::new()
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

# ---- 목록
function New-WtMemoListItem($Memo) {
    (New-WtMemoViewRows -Items @($Memo) -Getters $script:rowGetters -Cache $script:rowCache)[0]
}

function Sync-WtMemoListSelection {
    $list = $script:ui.List
    if (-not $list) { return }
    $keep = Get-WtMemoCurrentId
    $script:listUpdating = $true
    try {
        $selected = $null
        if ((Test-WtMemoTreeMode) -and $script:selectedFolderId) {
            foreach ($row in $script:listRows) {
                if ($row.PSObject.Properties['RowKind'] -and $row.RowKind -ceq 'folder' -and [string]$row.FolderId -ceq $script:selectedFolderId) { $selected = $row; break }
            }
        }
        if (-not $selected) {
            foreach ($row in $script:listRows) {
                if ((-not $row.PSObject.Properties['RowKind'] -or $row.RowKind -ceq 'memo') -and [string]$row.Id -ceq $keep) { $selected = $row; break }
            }
        }
        $list.SelectedItem = $selected
    }
    finally { $script:listUpdating = $false }
}

function Select-WtMemoItem([string]$Id) {
    $list = $script:ui.List
    $script:selectedFolderId = ''
    if (Test-WtMemoTreeMode) {
        $targetMemo = Get-WtMemoById $Id
        if ($targetMemo -and (Expand-WtMemoAncestors ([string]$targetMemo.folder))) { Update-WtMemoList }
    }
    $find = { foreach ($row in $script:listRows) { if ((-not $row.PSObject.Properties['RowKind'] -or $row.RowKind -ceq 'memo') -and [string]$row.Id -ceq $Id) { return $row } } }
    Add-WtMemoListPageUntil $Id
    $li = & $find
    if (-not $li) {
        Clear-WtMemoFilter
        if (Test-WtMemoTreeMode) {
            $targetMemo = Get-WtMemoById $Id
            if ($targetMemo -and (Expand-WtMemoAncestors ([string]$targetMemo.folder))) { Update-WtMemoList }
        }
        Add-WtMemoListPageUntil $Id
        $li = & $find
    }
    if ($li) {
        $list.SelectedItem = $li
        $list.ScrollIntoView($li)
    }
}

# ---- 목록: 검색 색인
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
        $script:indexTimer = [Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::Background)
        $script:indexTimer.Interval = [TimeSpan]::Zero
        $script:indexTimer.Tag = (Get-WtUiWorkBudget).Items
        $script:indexTimer.Add_Tick({ param($s, $e) try { Step-WtMemoIndexBuild $s.Tag } catch { $s.Stop() } })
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

function Start-WtMemoLinkBuild {
    $script:linkFailed = $false
    if (!$script:linkTimer) {
        $script:linkTimer=[Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $script:linkTimer.Interval=[TimeSpan]::FromMilliseconds(30)
        $script:linkTimer.Add_Tick({
            param($s,$e)
            if (!$script:memoIndex -or $script:memoIndex.LinksReady) { $s.Stop(); return }
            if ($script:linkWork) { return }
            try { Start-WtMemoLinkWorker }
            catch { $s.Stop(); $script:linkFailed=$true }
        })
    }
    if ($script:memoIndex -and !$script:memoIndex.LinksReady) { $script:linkTimer.Start() }
}

function Start-WtMemoLinkWorker {
    if ($script:memoIndex -and $script:memoIndex.LinksReady) { return }
    if ($script:linkWork -and -not $script:linkWork.Finished) { return }
    $script:linkWork = Start-WtMemoBackgroundIndex -Items $script:items -Folders @(Get-WtMemoFolders $script:memoStore) -Context $script:items -OnDone {
        param($w)
        $script:linkWork = $null
        $script:linkTimer.Stop()
        if ($w.State -ne 'done') { $script:linkFailed = $true; return }
        if (-not [object]::ReferenceEquals($w.Context, $script:items)) { Start-WtMemoLinkBuild; return }
        $script:memoIndex = $w.Result
        Set-WtMemoIndexFolders $script:memoIndex @(Get-WtMemoFolders $script:memoStore)
        Set-WtMemoIndexProperties $script:memoIndex
        if ($script:listWaitLinks) { Update-WtMemoList }
    }
}

function Get-WtMemoIndex {
    if ($script:indexBuild) { Step-WtMemoIndexBuild ([int]::MaxValue) }
    if (-not $script:memoIndex) { Start-WtMemoIndexBuild; Step-WtMemoIndexBuild ([int]::MaxValue) }
    $script:memoIndex
}

function Update-WtMemoIndexItem($Memo, [switch]$Removed, $Model = $null) {
    $script:rowCache.Remove([string]$Memo.id)
    if ($script:indexBuild) { Start-WtMemoIndexBuild; return }
    if (-not $script:memoIndex) { return }
    if ($Removed) { Update-WtMemoIndex -Index $script:memoIndex -Remove ([string]$Memo.id) }
    else { Update-WtMemoIndex -Index $script:memoIndex -Memo $Memo -Model $Model }
}

function Add-WtMemoOpened([string]$Id) {
    $now = [datetime]::UtcNow
    if ($script:openedAt.ContainsKey($Id) -and ($now - $script:openedAt[$Id]).TotalSeconds -lt 60) { return }
    $script:openedAt[$Id] = $now
    $script:openedPending = $Id
    $target = $script:ui.List
    if (-not $target) { return }
    [void]$target.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, [Action] {
            try {
                if ((Get-WtDataWriteStatus (Get-WtStorePath 'memo')).State -in 'writing', 'failed') { return }
                if (-not $script:openedStore) { $script:openedStore = Open-WtStore -Name 'memo-state' -Schema 1 }
                $saved = Set-WtMemoOpened -Id ([string]$script:openedPending) -Store $script:openedStore -MemoStore $script:memoStore
                if ($saved) { $script:openedStore = $saved }
            } catch { $script:openedStore = $null }
        })
}

# ---- 목록: 조건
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
        $c.Root.Margin = [Windows.Thickness]::new(0, 0, 4, 4)
        [void]$host_.Children.Add($c.Root)
    }
    $host_.Visibility = if ($script:listChips.Count) { 'Visible' } else { 'Collapsed' }
}

function Move-WtMemoQueryToChips {
    $box = $script:ui.Search
    $tree = ConvertFrom-WtMemoQuery ([string]$box.Text)
    if (-not $tree.Success) { return }
    if ($tree.Scope -ne 'active') { $script:listView = $tree.Scope }
    $nodes = if ($tree.Root.Kind -eq 'and') { @($tree.Root.Children) } elseif ($tree.Root.Kind -eq 'all') { @() } else { @($tree.Root) }
    $rest = [Collections.Generic.List[string]]::new()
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
    if ($script:listMode -cin 'pinned', 'archived') { $script:listMode = $script:baseListMode }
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
    $script:listSavedText = (Get-WtMemoFilterText).Trim()
    Update-WtMemoList
}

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

# ---- 목록: 메뉴 (항목은 core\Ui.psm1의 New-WtMenuItem · New-WtMenuCaption)
function Set-WtMemoViewMenu($Menu) {
    $Menu.Items.Clear()
    foreach ($spec in @(@('normal', '일반'), @('pinned', '고정'), @('recent', '최근 열기'), @('archived', '보관'), @('all', '모두'))) {
        $on = $script:listView -ceq $spec[0] -and -not $script:listSaved
        [void]$Menu.Items.Add((New-WtMenuItem $spec[1] {
                    param($v)
                    $script:listSaved = $null
                    $script:listView = $v
                    if ($v -ceq 'pinned') { $script:listMode = 'pinned' }
                    elseif ($v -ceq 'archived') { $script:listMode = 'archived' }
                    elseif ($v -ceq 'normal' -and $script:listMode -cin 'pinned', 'archived') { $script:listMode = $script:baseListMode }
                    Update-WtMemoList
                } $spec[0] -Checked:$on))
    }
    if (@(Get-WtMemoDeleted $script:memoStore).Count) {
        [void]$Menu.Items.Add((New-WtSubmenuItem '지운 메모' -Fill {
                    foreach ($item in @(Get-WtMemoDeleted $script:memoStore)) {
                        $label = if ([string]$item.title) { [string]$item.title } else { ([string]$item.body).Trim().Split("`n")[0] }
                        $entry = New-WtMenuItem $label {
                            param($v)
                            $memo = Copy-WtItem $v
                            Set-WtField $memo 'deleted' $null
                            $script:lastDeleted = @{ Memo = $memo; Index = 0 }
                            Restore-WtMemoDeleted
                        } $item
                        $entry.InputGestureText = Format-WtDate ([datetime]$item.deleted) -Kind table
                        $entry
                    }
                }))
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
        foreach ($entry in @(Get-WtMemoOrderedFolderEntries $folders)) {
            $indent = '  ' * [int]$entry.Depth
            $queryTarget = if ($entry.Path) { $entry.Path } else { $entry.Name }
            [void]$Menu.Items.Add((New-WtMenuItem ($indent + $entry.Name) { param($v) Add-WtMemoChip "folder:`"$v`"" "폴더: $v"; Update-WtMemoList } $queryTarget))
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

function Format-WtMemoPrintMeta([string]$Stamp) {
    if (-not $Stamp) { return '' }
    $dto = ConvertFrom-WtStamp $Stamp
    if ($null -ne $dto) { return "수정일 $($dto.ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture))" }
    $dt = [datetime]::MinValue
    if ([datetime]::TryParse($Stamp, [ref]$dt)) { return "수정일 $($dt.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture))" }
    "수정일 $Stamp"
}

function Open-WtMemoPrintById([string]$Id, $Pane = $null) {
    if ($script:ui.Count) { [void](Save-WtMemoNow) }
    $memo = Get-WtMemoById $Id
    $title = ''; $body = ''; $tags = @(); $meta = ''
    if ($Pane -and $Pane.Current -and [string]$Pane.Current.Id -ceq $Id -and $Pane.Dirty) {
        $title = ([string]$Pane.TitleBox.Text).Trim()
        $body = [string](Get-WtMemoEditorText $Pane.Editor)
        $tags = @(Get-WtMemoTags $body)
        if ($memo -and $memo.updated) { $meta = Format-WtMemoPrintMeta ([string]$memo.updated) }
    } elseif ($memo) {
        $title = ([string]$memo.title).Trim()
        $body = [string]$memo.body
        $tags = @($memo.tags)
        if ($memo.updated) { $meta = Format-WtMemoPrintMeta ([string]$memo.updated) }
    } else {
        return
    }
    if (-not $title) { $title = '제목 없음' }
    Show-WtMemoPrintModal @{
        Title   = $title
        Body    = $body
        Tags    = $tags
        Meta    = $meta
        BaseDir = (Get-WtDataRoot)
        Outline = ((Get-WtSetting 'memo.numberStyle') -ceq 'outline')
    }
}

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
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $printItem = New-WtMenuItem '인쇄…' { param($v) Open-WtMemoPrintById $v.Id $v.Pane } @{ Id = $Id; Pane = $Pane } -Icon 0xE749
    $printItem.InputGestureText = 'Ctrl+P'
    [void]$Menu.Items.Add($printItem)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add((New-WtMenuItem $(if ($archived) { '보관 해제' } else { '보관' }) { param($v) Invoke-WtMemoAction archive $v.Id $v.Value } @{ Id = $Id; Value = -not $archived } -Icon 0xE7B8))
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    if ($folders.Count) {
        $move = New-WtSubmenuItem '폴더로 옮기기' -Icon 0xE8DE
        [void]$Menu.Items.Add($move)
        Set-WtMemoFolderMoveMenu $move $Id -NewFolderLabel '새 폴더…' -UnfiledLast
    }
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add((New-WtMenuItem '삭제' { param($v) Remove-WtMemoItem $v.Id $v.Pane } @{ Id = $Id; Pane = $Pane } -Icon 0xE74D -Danger))
}

# ---- 폴더 계층 트리 · 관리 · 드래그 앤 드롭
function Get-WtMemoIndentThickness([int]$Depth) {
    if (-not $script:indentCache.ContainsKey($Depth)) {
        $script:indentCache[$Depth] = [Windows.Thickness]::new([double]($Depth * 14), 0, 0, 0)
    }
    $script:indentCache[$Depth]
}

function Test-WtMemoTreeMode {
    if ($script:listMode -cne 'folder') { return $false }
    if (Test-WtMemoFiltered) { return $false }
    $true
}

function Expand-WtMemoAncestors([AllowNull()][string]$FolderId, [switch]$Save) {
    $changed = $false
    if (-not $FolderId -or $FolderId -ceq $script:unfiledFolderId) {
        $changed = $script:expandedFolders.Add($script:unfiledFolderId)
        if ($changed -and $Save) { Save-WtMemoExpandedFolders }
        return $changed
    }
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $byId=Get-WtMemoFolderMap $folders
    if (-not $byId.ContainsKey($FolderId)) {
        $changed = $script:expandedFolders.Add($script:unfiledFolderId)
        if ($changed -and $Save) { Save-WtMemoExpandedFolders }
        return $changed
    }
    $visited = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $cur = $FolderId
    while ($cur -and $byId.ContainsKey($cur) -and $visited.Add($cur)) {
        if ($script:expandedFolders.Add($cur)) { $changed = $true }
        $rawParent = Get-WtField $byId[$cur] 'parentId'
        $cur = if ($rawParent -is [string] -and $rawParent) { $rawParent } else { $null }
    }
    if ($changed -and $Save) { Save-WtMemoExpandedFolders }
    $changed
}

function Save-WtMemoExpandedFolders {
    $arr = [string[]]@($script:expandedFolders)
    try {
        $null = Set-WtSetting -UiState 'memo.expandedFolders' $arr -Deferred
    } catch { }
}

function Set-WtMemoFolderExpanded([string]$FolderId, [bool]$Expanded, [switch]$Save) {
    if (-not $FolderId) { return $false }
    $changed = if ($Expanded) { $script:expandedFolders.Add($FolderId) } else { $script:expandedFolders.Remove($FolderId) }
    if ($changed -and $Save) { Save-WtMemoExpandedFolders }
    $changed
}

function Toggle-WtMemoFolderExpanded([string]$FolderId) {
    if (-not $FolderId) { return }
    $nextExpanded = -not $script:expandedFolders.Contains($FolderId)
    [void](Set-WtMemoFolderExpanded $FolderId $nextExpanded -Save)
    $script:selectedFolderId = $FolderId
    Update-WtMemoList
}

function Get-WtMemoFolderTree([object[]]$Folders) {
    $byId=Get-WtMemoFolderMap $Folders
    $childrenOf = [Collections.Generic.Dictionary[string,Collections.Generic.List[object]]]::new([StringComparer]::Ordinal)
    foreach ($entry in @($Folders)) {
        $fid = [string](Get-WtField $entry 'id')
        if (-not $fid) { continue }
        $rawParent = Get-WtField $entry 'parentId'
        $parentKey = if ($rawParent -is [string] -and $rawParent -and $byId.ContainsKey($rawParent) -and $rawParent -cne $fid) { $rawParent } else { '' }
        if (-not $childrenOf.ContainsKey($parentKey)) { $childrenOf[$parentKey] = [Collections.Generic.List[object]]::new() }
        $childrenOf[$parentKey].Add($entry)
    }
    foreach ($pkey in @($childrenOf.Keys)) {
        $sorted = @($childrenOf[$pkey] | Sort-Object -Property @{ Expression = { $o = ConvertFrom-WtWhole (Get-WtField $_ 'order') ([long]::MinValue) ([long]::MaxValue); if ($null -eq $o) { [long]::MaxValue } else { $o } } },
            @{ Expression = { ([string](Get-WtField $_ 'name')).ToLowerInvariant() } },
            @{ Expression = { [string](Get-WtField $_ 'id') } })
        $childrenOf[$pkey] = [Collections.Generic.List[object]]::new([Collections.Generic.IEnumerable[object]]$sorted)
    }
    @{ ById=$byId; Children=$childrenOf }
}

function Get-WtMemoOrderedFolderEntries([object[]]$Folders) {
    $tree=Get-WtMemoFolderTree $Folders
    $byId=$tree.ById; $childrenOf=$tree.Children
    $result = [Collections.Generic.List[object]]::new()
    $walk = $null
    $walk = {
        param($node, [int]$depth, $seen, [string[]]$pathParts)
        $nid = [string](Get-WtField $node 'id')
        if (-not $seen.Add($nid)) { return }
        $nname = [string](Get-WtField $node 'name')
        $nextParts = @($pathParts) + @($nname)
        $rawP = Get-WtField $node 'parentId'
        $parentId = if ($rawP -is [string] -and $rawP -and $byId.ContainsKey($rawP)) { $rawP } else { $null }
        $result.Add([pscustomobject]@{ Folder = $node; Id = $nid; Name = $nname; ParentId = $parentId; Depth = $depth; Path = ($nextParts -join '/') })
        if ($childrenOf.ContainsKey($nid)) {
            foreach ($child in $childrenOf[$nid]) { & $walk $child ($depth + 1) $seen $nextParts }
        }
    }
    if ($childrenOf.ContainsKey('')) {
        foreach ($entry in $childrenOf['']) {
            & $walk $entry 0 ([Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)) @()
        }
    }
    $result.ToArray()
}

function Set-WtMemoListMode([string]$Mode, [switch]$NoSave) {
    if ($Mode -cnotin 'folder', 'all', 'pinned', 'archived') { $Mode = 'folder' }
    $script:listMode = $Mode
    if ($Mode -cin 'folder', 'all') { $script:baseListMode = $Mode }
    $script:listSaved = $null
    switch ($Mode) {
        'folder' {
            $script:listChips.Clear()
            $script:listView = 'normal'; $script:listSort = ''; $script:listDir = ''
            if ($script:ui.Search) {
                $wasUpdating = $script:listUpdating
                $script:listUpdating = $true
                try { $script:ui.Search.Text = '' } finally { $script:listUpdating = $wasUpdating }
            }
        }
        'all' { $script:listView = 'normal' }
        'pinned' { $script:listView = 'pinned' }
        'archived' { $script:listView = 'archived' }
    }
    if (-not $NoSave) {
        try {
            $null = Set-WtSetting -UiState 'memo.listMode' $Mode -Deferred
        } catch { }
    }
    Update-WtMemoList
}

function Update-WtMemoModeStrip {
    $modes = $script:ui.ListModes
    if (-not $modes) { return }
    $activeMode = if (Test-WtMemoTreeMode) { 'folder' }
        elseif ($script:listView -ceq 'pinned') { 'pinned' }
        elseif ($script:listView -ceq 'archived') { 'archived' }
        else { 'all' }
    $script:modeSyncing = $true
    try {
        foreach ($key in 'folder', 'all', 'pinned', 'archived') {
            $btn = $modes[$key]
            if ($btn) {
                $on = ($key -ceq $activeMode)
                if ($btn.IsChecked -ne $on) { $btn.IsChecked = $on }
            }
        }
    } finally { $script:modeSyncing = $false }
}

function Sync-WtMemoAfterFolderChange([string[]]$ChangedMemoIds = @()) {
    $allFolders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $script:relatedMap = $null
    if ($script:memoIndex) { Set-WtMemoIndexFolders $script:memoIndex $allFolders }
    if ($script:indexBuild) { Set-WtMemoIndexFolders $script:indexBuild.Index $allFolders }
    if ($ChangedMemoIds.Count) {
        $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($m in $script:memoStore.Items) {
            if ($null -ne $m -and $m -isnot [array] -and $m -isnot [string] -and $m -isnot [ValueType] -and [string]$m.id) {
                $byId[[string]$m.id] = $m
            }
        }
        $next = $script:items.Clone()
        $idArr = [string[]](Get-WtMemoIdArray $script:items)
        foreach ($cid in $ChangedMemoIds) {
            $pos = [array]::IndexOf($idArr, $cid)
            if ($pos -ge 0 -and $byId.ContainsKey($cid)) {
                $updatedMemo = $byId[$cid]
                $next[$pos] = $updatedMemo
                Update-WtMemoIndexItem $updatedMemo
            }
        }
        $script:items = $next
        $script:viewStamp = Get-WtMemoViewStamp
        $script:relatedMap = $null
    }
    $script:rowCache.Clear()
    Update-WtMemoAllFolderCrumbs
    Update-WtMemoList
}

function Invoke-WtMemoFolderAdd([AllowNull()][string]$ParentId = $null, [string]$Name = '') {
    if (-not (Save-WtMemoNow)) { return $null }
    if (-not $Name) {
        $promptTitle = if ($ParentId) { '새 하위 폴더' } else { '새 폴더' }
        $Name = Read-WtName $promptTitle '폴더 이름'
    }
    if (-not $Name -or -not $Name.Trim()) { return $null }
    try {
        if (-not $script:memoStore) { $script:memoStore = Open-WtMemoStore }
        $script:memoStore = Add-WtMemoFolder -Name $Name -ParentId $ParentId -Store $script:memoStore
    } catch { Show-WtError $_ '새 폴더'; return $null }
    $added = $script:memoStore.Folder
    if ($ParentId) { [void](Set-WtMemoFolderExpanded $ParentId $true -Save) }
    $script:selectedFolderId = [string]$added.id
    Sync-WtMemoAfterFolderChange
    $added
}

function Invoke-WtMemoFolderRename([string]$FolderId, [string]$Name = '') {
    if (-not $FolderId -or $FolderId -ceq $script:unfiledFolderId) { return $false }
    if (-not (Save-WtMemoNow)) { return $false }
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $target = $null
    foreach ($entry in $folders) { if ([string](Get-WtField $entry 'id') -ceq $FolderId) { $target = $entry; break } }
    if (-not $target) { return $false }
    if (-not $Name) { $Name = Read-WtName '폴더 이름 바꾸기' '폴더 이름' '' ([string]$target.name) }
    if (-not $Name -or -not $Name.Trim() -or $Name.Trim() -ceq [string]$target.name) { return $false }
    try {
        $script:memoStore = Rename-WtMemoFolder -Id $FolderId -Name $Name -Store $script:memoStore
    } catch { Show-WtError $_ '폴더 이름 바꾸기'; return $false }
    Sync-WtMemoAfterFolderChange
    $true
}

function Invoke-WtMemoFolderMove([string]$FolderId, [AllowNull()][string]$ParentId = $null, [Nullable[int]]$Order = $null, [switch]$KeepParent) {
    if (-not $FolderId -or $FolderId -ceq $script:unfiledFolderId) { return $false }
    if (-not (Save-WtMemoNow)) { return $false }
    $moveParams = @{ Id = $FolderId; Store = $script:memoStore }
    if (-not $KeepParent) { $moveParams.ParentId = $ParentId }
    if ($null -ne $Order) { $moveParams.Order = [int]$Order }
    try {
        $script:memoStore = Move-WtMemoFolder @moveParams
    } catch { Show-WtError $_ '폴더 이동'; return $false }
    if (-not $KeepParent -and $ParentId) { [void](Set-WtMemoFolderExpanded $ParentId $true -Save) }
    $script:selectedFolderId = $FolderId
    Sync-WtMemoAfterFolderChange
    $true
}

function Get-WtMemoFolderPosition([string]$FolderId) {
    $tree=Get-WtMemoFolderTree @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $entry=$tree.ById[$FolderId]
    if (!$entry) { return }
    $parentId=[string](Get-WtField $entry 'parentId')
    $siblings=$tree.Children[$parentId] ?? $tree.Children['']
    if (!$siblings) { return }
    @{ Index=$siblings.IndexOf($entry); Count=$siblings.Count; ParentId=$parentId }
}

function Invoke-WtMemoFolderStep([string]$FolderId, [int]$Step) {
    if (-not $FolderId -or $FolderId -ceq $script:unfiledFolderId) { return $false }
    $position=Get-WtMemoFolderPosition $FolderId
    if (!$position) { return $false }
    $idx=$position.Index
    $nextIdx = $idx + $Step
    if ($idx -lt 0 -or $nextIdx -lt 0 -or $nextIdx -ge $position.Count) { return $false }
    Invoke-WtMemoFolderMove -FolderId $FolderId -Order $nextIdx -KeepParent
}

function Invoke-WtMemoFolderOut([string]$FolderId) {
    if (-not $FolderId -or $FolderId -ceq $script:unfiledFolderId) { return $false }
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($entry in $folders) {
        $fid = [string](Get-WtField $entry 'id')
        if ($fid) { $byId[$fid] = $entry }
    }
    if (-not $byId.ContainsKey($FolderId)) { return $false }
    $rawParent = Get-WtField $byId[$FolderId] 'parentId'
    $parentId = if ($rawParent -is [string] -and $rawParent) { $rawParent } else { $null }
    if (-not $parentId) { return $false }
    $grandParentId = $null
    if ($byId.ContainsKey($parentId)) {
        $rawGrand = Get-WtField $byId[$parentId] 'parentId'
        if ($rawGrand -is [string] -and $rawGrand) { $grandParentId = $rawGrand }
    }
    Invoke-WtMemoFolderMove -FolderId $FolderId -ParentId $grandParentId
}

function Invoke-WtMemoFolderRemove([string]$FolderId, [switch]$Force) {
    if (-not $FolderId -or $FolderId -ceq $script:unfiledFolderId) { return $false }
    if (-not (Save-WtMemoNow)) { return $false }
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $target = $null
    foreach ($entry in $folders) { if ([string](Get-WtField $entry 'id') -ceq $FolderId) { $target = $entry; break } }
    if (-not $target) { return $false }
    $desc = Get-WtMemoFolderDescendants -Folders $folders -FolderId $FolderId
    $hasChildFolder = $desc.Count -gt 1
    $hasMemo = $false
    $affectedIds = [Collections.Generic.List[string]]::new()
    foreach ($m in $script:items) {
        $mf = [string]$m.folder
        if ($mf -ceq $FolderId) { $affectedIds.Add([string]$m.id); $hasMemo = $true }
        elseif ($mf -and $desc.Contains($mf)) { $hasMemo = $true }
    }
    if (-not $Force -and ($hasChildFolder -or $hasMemo)) {
        $confirmed = Show-WtConfirm "「$($target.name)」 폴더를 삭제할까요?" '폴더만 삭제하고 안의 메모는 상위 폴더(또는 미분류)로 옮깁니다.' '삭제' '취소'
        if (-not $confirmed) { return $false }
    }
    $rawParent = Get-WtField $target 'parentId'
    $promotedParent = if ($rawParent -is [string] -and $rawParent) { $rawParent } else { '' }
    try {
        $script:memoStore = Remove-WtMemoFolder -Id $FolderId -Store $script:memoStore
    } catch { Show-WtError $_ '폴더 삭제'; return $false }
    [void](Set-WtMemoFolderExpanded $FolderId $false -Save)
    if ($script:selectedFolderId -ceq $FolderId) { $script:selectedFolderId = $promotedParent }
    Sync-WtMemoAfterFolderChange -ChangedMemoIds $affectedIds.ToArray()
    $true
}

function Set-WtMemoFolderMoveMenu($Container, [string]$MemoId, [string]$NewFolderLabel = '새 폴더…', [switch]$UnfiledLast) {
    $Container.Items.Clear()
    $m = Get-WtMemoById $MemoId
    $curFolder = if ($m) { [string]$m.folder } else { '' }
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    foreach ($entry in @(Get-WtMemoOrderedFolderEntries $folders)) {
        $indentLabel = ('  ' * [int]$entry.Depth) + $entry.Name
        $on = $curFolder -ceq $entry.Id
        [void]$Container.Items.Add((New-WtMenuItem $indentLabel { param($v) Invoke-WtMemoAction folder $v.Id $v.Value } @{ Id = $MemoId; Value = $entry.Id } -Checked:$on))
    }
    if ($Container.Items.Count) { [void]$Container.Items.Add([Windows.Controls.Separator]::new()) }
    $createAction = {
        param($v)
        $created = Invoke-WtMemoFolderAdd
        if ($created) { Invoke-WtMemoAction folder $v ([string]$created.id) }
    }
    $unfiledItem = New-WtMenuItem '폴더 없음' { param($v) Invoke-WtMemoAction folder $v '' } $MemoId -Checked:(-not $curFolder)
    $createItem = New-WtMenuItem $NewFolderLabel $createAction $MemoId
    if ($UnfiledLast) {
        [void]$Container.Items.Add($createItem)
        [void]$Container.Items.Add($unfiledItem)
    } else {
        [void]$Container.Items.Add($unfiledItem)
        [void]$Container.Items.Add($createItem)
    }
}

function Set-WtMemoFolderMenu($Menu, [string]$FolderId) {
    $Menu.Items.Clear()
    if ($FolderId -ceq $script:unfiledFolderId) {
        [void]$Menu.Items.Add((New-WtMenuItem '이 폴더에 새 메모' { [void](Add-WtMemo -Edit -Folder '') } $null -Icon 0xE710))
        return
    }
    $position=Get-WtMemoFolderPosition $FolderId
    if (!$position) { return }
    $idx=$position.Index; $parentId=$position.ParentId
    [void]$Menu.Items.Add((New-WtMenuItem '이 폴더에 새 메모' { param($v) [void](Add-WtMemo -Edit -Folder $v) } $FolderId -Icon 0xE710))
    [void]$Menu.Items.Add((New-WtMenuItem '새 하위 폴더…' { param($v) [void](Invoke-WtMemoFolderAdd -ParentId $v) } $FolderId -Icon 0xE8F4))
    $renameItem = New-WtMenuItem '이름 바꾸기' { param($v) [void](Invoke-WtMemoFolderRename $v) } $FolderId -Icon 0xE8AC
    $renameItem.InputGestureText = 'F2'
    [void]$Menu.Items.Add($renameItem)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $upItem = New-WtMenuItem '위로 이동' { param($v) [void](Invoke-WtMemoFolderStep $v -1) } $FolderId -Icon 0xE74A
    $upItem.IsEnabled = $idx -gt 0
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($upItem, $true)
    if (-not $upItem.IsEnabled) { $upItem.ToolTip = '이미 맨 위입니다.' }
    [void]$Menu.Items.Add($upItem)
    $downItem = New-WtMenuItem '아래로 이동' { param($v) [void](Invoke-WtMemoFolderStep $v 1) } $FolderId -Icon 0xE74B
    $downItem.IsEnabled = $idx -ge 0 -and $idx -lt ($position.Count - 1)
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($downItem, $true)
    if (-not $downItem.IsEnabled) { $downItem.ToolTip = '이미 맨 아래입니다.' }
    [void]$Menu.Items.Add($downItem)
    if ($parentId) {
        [void]$Menu.Items.Add((New-WtMenuItem '상위 폴더로 빼기' { param($v) [void](Invoke-WtMemoFolderOut $v) } $FolderId -Icon 0xE8DE))
    }
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add((New-WtMenuItem '폴더 삭제' { param($v) [void](Invoke-WtMemoFolderRemove $v) } $FolderId -Icon 0xE74D -Danger))
}

function Test-WtMemoCanDrop($Payload, $TargetRow) {
    if (-not $Payload -or -not $TargetRow) { return $false }
    if (-not $TargetRow.PSObject.Properties['RowKind'] -or $TargetRow.RowKind -cne 'folder') { return $false }
    if ($Payload.Kind -ceq 'memo') {
        $m = Get-WtMemoById ([string]$Payload.Id)
        if (-not $m) { return $false }
        $curFolder = [string]$m.folder
        $destFolder = if ($TargetRow.IsUnfiled) { '' } else { [string]$TargetRow.FolderId }
        return ($curFolder -cne $destFolder)
    }
    if ($Payload.Kind -ceq 'folder') {
        if ($TargetRow.IsUnfiled) { return $false }
        $sourceId = [string]$Payload.Id
        $destId = [string]$TargetRow.FolderId
        if (-not $sourceId -or -not $destId -or $sourceId -ceq $destId) { return $false }
        $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
        $desc = Get-WtMemoFolderDescendants -Folders $folders -FolderId $sourceId
        if ($desc.Contains($destId)) { return $false }
        foreach ($entry in $folders) {
            if ([string](Get-WtField $entry 'id') -ceq $sourceId) {
                $curParent = [string](Get-WtField $entry 'parentId')
                if ($curParent -ceq $destId) { return $false }
                break
            }
        }
        return $true
    }
    $false
}

function Invoke-WtMemoDrop($Payload, $TargetRow) {
    if (-not (Test-WtMemoCanDrop $Payload $TargetRow)) { return $false }
    if ($Payload.Kind -ceq 'memo') {
        $destId = if ($TargetRow.IsUnfiled) { '' } else { [string]$TargetRow.FolderId }
        Invoke-WtMemoAction 'folder' ([string]$Payload.Id) $destId
        return $true
    }
    if ($Payload.Kind -ceq 'folder') {
        return (Invoke-WtMemoFolderMove -FolderId ([string]$Payload.Id) -ParentId ([string]$TargetRow.FolderId))
    }
    $false
}

function Clear-WtMemoDropHighlight {
    if ($script:dropTargetItem) {
        $script:dropTargetItem.ClearValue([Windows.Controls.Control]::BackgroundProperty)
        $script:dropTargetItem.ClearValue([Windows.Controls.Control]::BorderBrushProperty)
        $script:dropTargetItem.ClearValue([Windows.Controls.Control]::BorderThicknessProperty)
        $script:dropTargetItem = $null
    }
}

function Set-WtMemoDropHighlight($Container) {
    if ([object]::ReferenceEquals($script:dropTargetItem, $Container)) { return }
    Clear-WtMemoDropHighlight
    if (-not $Container) { return }
    $script:dropTargetItem = $Container
    Set-WtResource $Container 'Background' 'B.Bg.Selected'
    Set-WtResource $Container 'BorderBrush' 'B.Accent'
    $Container.BorderThickness = [Windows.Thickness]::new(1)
}

function Invoke-WtMemoListKey($List, $KeyEvent) {
    $row = $List.SelectedItem
    if (-not $row) { return }
    $mods = Get-WtMemoModifiers
    if ($mods -ne [Windows.Input.ModifierKeys]::None) { return }
    $key = $KeyEvent.Key
    $isFolder = $row.PSObject.Properties['RowKind'] -and $row.RowKind -ceq 'folder'
    if ($isFolder) {
        $fid = [string]$row.FolderId
        switch ($key) {
            'Right' {
                if (-not $row.IsExpanded) {
                    [void](Set-WtMemoFolderExpanded $fid $true -Save)
                    $script:selectedFolderId = $fid
                    Update-WtMemoList
                } else {
                    $idx = $List.SelectedIndex
                    if ($idx -ge 0 -and $idx + 1 -lt $List.Items.Count) {
                        $nextRow = $List.Items[$idx + 1]
                        if ([int]$nextRow.Depth -gt [int]$row.Depth) { $List.SelectedIndex = $idx + 1 }
                    }
                }
                $KeyEvent.Handled = $true
            }
            'Left' {
                if ($row.IsExpanded) {
                    [void](Set-WtMemoFolderExpanded $fid $false -Save)
                    $script:selectedFolderId = $fid
                    Update-WtMemoList
                } elseif ($row.ParentId) {
                    $script:selectedFolderId = [string]$row.ParentId
                    Sync-WtMemoListSelection
                }
                $KeyEvent.Handled = $true
            }
            { $_ -in 'Return', 'Space' } {
                Toggle-WtMemoFolderExpanded $fid
                $KeyEvent.Handled = $true
            }
            'F2' {
                if (-not $row.IsUnfiled) { [void](Invoke-WtMemoFolderRename $fid) }
                $KeyEvent.Handled = $true
            }
        }
        return
    }
    if ((Test-WtMemoTreeMode) -and $key -eq 'Left') {
        $targetFolder = if ($row.PSObject.Properties['FolderId'] -and [string]$row.FolderId) { [string]$row.FolderId } else { $script:unfiledFolderId }
        $script:selectedFolderId = $targetFolder
        Sync-WtMemoListSelection
        $KeyEvent.Handled = $true
    }
}

function Get-WtMemoTreeRows {
    $folders = @(try { Get-WtMemoFolders $script:memoStore } catch { })
    $tree=Get-WtMemoFolderTree $folders
    $folderById=$tree.ById; $childrenByParent=$tree.Children
    $activeItems = Get-WtMemoInitialOrder $script:items
    $memosByFolder = [Collections.Generic.Dictionary[string, Collections.Generic.List[object]]]::new([StringComparer]::Ordinal)
    $unfiled = [Collections.Generic.List[object]]::new()
    foreach ($m in $activeItems) {
        $mf = [string]$m.folder
        if ($mf -and $folderById.ContainsKey($mf)) {
            if (-not $memosByFolder.ContainsKey($mf)) { $memosByFolder[$mf] = [Collections.Generic.List[object]]::new() }
            $memosByFolder[$mf].Add($m)
        } else {
            $unfiled.Add($m)
        }
    }
    $totalCounts = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    $countOf = $null
    $countOf = {
        param([string]$nodeId, $nodeSeen)
        if ($totalCounts.ContainsKey($nodeId)) { return $totalCounts[$nodeId] }
        if (-not $nodeSeen.Add($nodeId)) { return 0 }
        $sum = if ($memosByFolder.ContainsKey($nodeId)) { $memosByFolder[$nodeId].Count } else { 0 }
        if ($childrenByParent.ContainsKey($nodeId)) {
            foreach ($ch in $childrenByParent[$nodeId]) {
                $sum += & $countOf ([string](Get-WtField $ch 'id')) $nodeSeen
            }
        }
        $totalCounts[$nodeId] = $sum
        $sum
    }
    foreach ($fid in $folderById.Keys) {
        if (-not $totalCounts.ContainsKey($fid)) {
            [void](& $countOf $fid ([Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)))
        }
    }
    $activeFolderId = $script:selectedFolderId
    if (-not $activeFolderId) {
        $curId = Get-WtMemoCurrentId
        if ($curId) {
            $curMemo = Get-WtMemoById $curId
            if ($curMemo) {
                $cf = [string]$curMemo.folder
                $activeFolderId = if ($cf -and $folderById.ContainsKey($cf)) { $cf } else { $script:unfiledFolderId }
            }
        }
    }
    $context = "tree|$([datetime]::Today.Ticks)"
    if ($script:rowContext -cne $context) { $script:rowCache.Clear(); $script:rowContext = $context }
    $out = [Collections.Generic.List[object]]::new()
    $emit = $null
    $emit = {
        param($nodeFolder, [int]$nodeDepth, $nodeSeen)
        $nid = [string](Get-WtField $nodeFolder 'id')
        if (-not $nodeSeen.Add($nid)) { return }
        $expanded = $script:expandedFolders.Contains($nid)
        $cnt = if ($totalCounts.ContainsKey($nid)) { $totalCounts[$nid] } else { 0 }
        $hasChildren = ($childrenByParent.ContainsKey($nid) -and $childrenByParent[$nid].Count -gt 0) -or ($memosByFolder.ContainsKey($nid) -and $memosByFolder[$nid].Count -gt 0)
        $rawP = Get-WtField $nodeFolder 'parentId'
        $parentId = if ($rawP -is [string] -and $rawP -and $folderById.ContainsKey($rawP)) { $rawP } else { $null }
        $out.Add([pscustomobject]@{
                RowKind        = 'folder'
                IsTreeRow      = $true
                IsUnfiled      = $false
                Id             = $nid
                FolderId       = $nid
                ParentId       = $parentId
                Title          = [string](Get-WtField $nodeFolder 'name')
                Depth          = $nodeDepth
                Indent         = (Get-WtMemoIndentThickness $nodeDepth)
                IsExpanded     = $expanded
                HasChildren    = $hasChildren
                ChevronGlyph   = $(if ($expanded) { [string][char]0xE70D } else { [string][char]0xE76C })
                FolderGlyph    = $(if ($expanded) { [string][char]0xE838 } else { [string][char]0xE8B7 })
                Count          = $cnt
                CountText      = [string]$cnt
                IsActiveFolder = ($activeFolderId -ceq $nid)
                DocIconShown   = 'Collapsed'
                PinShown       = 'Collapsed'
                Stamp          = ''
            })
        if ($expanded) {
            if ($childrenByParent.ContainsKey($nid)) {
                foreach ($ch in $childrenByParent[$nid]) { & $emit $ch ($nodeDepth + 1) $nodeSeen }
            }
            if ($memosByFolder.ContainsKey($nid) -and $memosByFolder[$nid].Count -gt 0) {
                $memoDepth = $nodeDepth + 1
                $memoRows = New-WtMemoViewRows -Items $memosByFolder[$nid].ToArray() -Getters $script:rowGetters -Cache $script:rowCache -Reuse -Tree -Depth $memoDepth -Indent (Get-WtMemoIndentThickness $memoDepth)
                Complete-WtMemoRowText $memoRows
                $out.AddRange([object[]]$memoRows)
            }
        }
    }
    if ($childrenByParent.ContainsKey('')) {
        foreach ($rootFolder in $childrenByParent['']) {
            & $emit $rootFolder 0 ([Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal))
        }
    }
    $unfiledExpanded = $script:expandedFolders.Contains($script:unfiledFolderId)
    $out.Add([pscustomobject]@{
            RowKind        = 'folder'
            IsTreeRow      = $true
            IsUnfiled      = $true
            Id             = $script:unfiledFolderId
            FolderId       = $script:unfiledFolderId
            ParentId       = $null
            Title          = '미분류'
            Depth          = 0
            Indent         = (Get-WtMemoIndentThickness 0)
            IsExpanded     = $unfiledExpanded
            HasChildren    = ($unfiled.Count -gt 0)
            ChevronGlyph   = $(if ($unfiledExpanded) { [string][char]0xE70D } else { [string][char]0xE76C })
            FolderGlyph    = [string][char]0xE8B7
            Count          = $unfiled.Count
            CountText      = [string]$unfiled.Count
            IsActiveFolder = ($activeFolderId -ceq $script:unfiledFolderId)
            DocIconShown   = 'Collapsed'
            PinShown       = 'Collapsed'
            Stamp          = ''
        })
    if ($unfiledExpanded -and $unfiled.Count -gt 0) {
        $unfiledRows = New-WtMemoViewRows -Items $unfiled.ToArray() -Getters $script:rowGetters -Cache $script:rowCache -Reuse -Tree -Depth 1 -Indent (Get-WtMemoIndentThickness 1)
        Complete-WtMemoRowText $unfiledRows
        $out.AddRange([object[]]$unfiledRows)
    }
    @{ Count = $activeItems.Count; Rows = $out.ToArray() }
}

function Set-WtMemoListMenu($Menu, [string]$Id) {
    Set-WtMemoActionItems $Menu $Id $null
    $Menu.Tag = $Id
    if ($Menu.Items.Count) { $Menu.Items.Insert(0, [Windows.Controls.Separator]::new()) }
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
    $position = [array]::IndexOf([string[]](Get-WtMemoIdArray $script:items), $Id)
    if ($position -ge 0) { $next[$position] = $item }
    $script:items = $next
    $script:viewStamp = Get-WtMemoViewStamp
    Update-WtMemoIndexItem $item
    if ($Action -ceq 'folder') {
        [void](Expand-WtMemoAncestors ([string]$Value))
        $script:selectedFolderId = ''
        Update-WtMemoAllFolderCrumbs
    }
    Update-WtMemoList
}

# ---- 목록: 그리기
function Get-WtMemoListResult {
    $query = Get-WtMemoFilterText
    $firstList = $script:firstMemoList
    $script:firstMemoList = $false
    if (-not (Test-WtMemoFiltered) -and ($firstList -or -not $script:memoIndex)) {
        $ordered = Get-WtMemoInitialOrder $script:items
        return @{ Count = $ordered.Count; Items = $ordered; Find = $null; Query = $query }
    }
    $index = Get-WtMemoIndex
    $script:listWaitLinks = $false
    if (-not $index.LinksReady -and -not $script:linkFailed) {
        $tree = ConvertFrom-WtMemoQuery $query
        if (($script:listSort -ceq 'backlinks' -or ($tree.Success -and (Test-WtMemoQueryLinks $tree.Root))) -and
            ($script:linkWork -or -not (Step-WtMemoLinks $index $script:linkWaitMs))) {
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
    $context = "flat|$([bool]$Result.Find)|$($Result.Query)|$([datetime]::Today.Ticks)"
    if ($script:rowContext -cne $context) { $script:rowCache.Clear(); $script:rowContext = $context }
    $zero = Get-WtMemoIndentThickness 0
    if ($Result.Find) {
        $have = @($Result.Items)
        $rows = if ($Skip -eq 0 -and ($Take -le $have.Count -or $have.Count -ge $Result.Count)) { $have } else { @(Get-WtMemoResultRows -Result $Result.Find -Skip $Skip -First $Take) }
        $viewRows = New-WtMemoViewRows -Items $rows -Getters $script:rowGetters -Cache $script:rowCache -Search -Reuse -Indent $zero
        Complete-WtMemoRowText $viewRows
        $viewRows
        return
    }
    $last = [Math]::Min($Skip + $Take, $Result.Count) - 1
    if ($last -ge $Skip) {
        $viewRows = New-WtMemoViewRows -Items @($Result.Items[$Skip..$last]) -Getters $script:rowGetters -Cache $script:rowCache -Reuse -Indent $zero
        Complete-WtMemoRowText $viewRows
        $viewRows
    }
}

function Complete-WtMemoRowText([object[]]$Rows) {
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        if ($i -ge $script:listPage -and $i -lt $Rows.Count - $script:listPage) { $i = $Rows.Count - $script:listPage - 1; continue }
        $row = $Rows[$i]
        if ($row.PSObject.Properties['Stamp'] -isnot [Management.Automation.PSScriptProperty]) { continue }
        $row.StampValue = Format-WtMemoTime $row.Updated -Short
        $row.PSObject.Properties.Remove('Stamp')
        $row.PSObject.Properties.Add([Management.Automation.PSNoteProperty]::new('Stamp', $row.StampValue))
    }
}

function Sync-WtMemoRows([object[]]$Rows) {
    $context = @($script:listMode, $script:listView, $script:listSaved.id, $script:listSort, $script:listDir, (Get-WtMemoFilterText)) -join [char]0
    $list = $script:listRows
    $script:listUpdating = $true
    try {
        if ($null -eq $list -or $context -cne $script:listContext -or [Math]::Abs($list.Count - $Rows.Count) -gt 200) {
            $script:listContext = $context
            $script:listRows = [Collections.ObjectModel.ObservableCollection[object]]::new([Collections.Generic.IEnumerable[object]]$Rows)
            $script:ui.List.ItemsSource = $script:listRows
            return
        }
        $wanted = [Collections.Generic.HashSet[string]]::new([string[]]@(foreach ($row in $Rows) { "$($row.RowKind)|$($row.Id)" }))
        $kept = [Collections.Generic.HashSet[string]]::new()
        for ($i = $list.Count - 1; $i -ge 0; $i--) {
            $key = "$($list[$i].RowKind)|$($list[$i].Id)"
            if ($wanted.Contains($key)) { [void]$kept.Add($key) } else { $list.RemoveAt($i) }
        }
        for ($i = 0; $i -lt $Rows.Count; $i++) {
            $row = $Rows[$i]
            if ($i -lt $list.Count -and [object]::ReferenceEquals($list[$i], $row)) { continue }
            if (-not $kept.Contains("$($row.RowKind)|$($row.Id)")) { $list.Insert($i, $row); continue }
            $at = $i
            while ($list[$at].Id -cne $row.Id -or $list[$at].RowKind -cne $row.RowKind) { $at++ }
            if ($at -ne $i) { $list.Move($at, $i) }
            if ($row.RowKind -cne 'folder' -or ($list[$i].PSObject.Properties.Value -join '|') -cne ($row.PSObject.Properties.Value -join '|')) { $list[$i] = $row }
        }
    } finally { $script:listUpdating = $false }
}

function Update-WtMemoList {
    if ($script:listUpdating) { return }
    if ($script:searchTimer) { $script:searchTimer.Stop() }
    Update-WtMemoChips
    $script:ui.ViewLabel.Text = Get-WtMemoViewLabel
    if ($script:ui.ViewPick) { $script:ui.ViewPick.ToolTip = "보기 고르기 · $($script:ui.ViewLabel.Text)" }
    Update-WtMemoModeStrip
    if (Test-WtMemoTreeMode) {
        $script:ui.ListNote.Visibility = 'Collapsed'
        $tree = Get-WtMemoTreeRows
        $script:listResult = @{ Count = $tree.Count; Items = @(); Find = $null; Query = ''; Tree = $true }
        $script:ui.ListCount.Text = "  $($tree.Count)"
        Sync-WtMemoRows $tree.Rows
        $script:ui.ListEmpty.Visibility = 'Collapsed'
        Sync-WtMemoListSelection
        return
    }
    $result = Get-WtMemoListResult
    if ($result.Error) {
        $script:ui.ListNote.Text = '이전 조건 결과'
        $script:ui.ListNote.ToolTip = [string]$result.Error.Reason
        $script:ui.ListNote.Visibility = 'Visible'
        return
    }
    $script:ui.ListNote.Visibility = 'Collapsed'
    $script:listResult = $result
    $script:ui.ListCount.Text = "  $($result.Count)"
    $take = [Math]::Max($script:listPage, $(if ($script:listRows -and -not ($script:listRows.Count -and $script:listRows[0].PSObject.Properties['RowKind'] -and $script:listRows[0].RowKind -ceq 'folder')) { $script:listRows.Count } else { 0 }))
    $rows = @(Get-WtMemoListPage $result 0 $take)
    Sync-WtMemoRows $rows
    $script:ui.ListEmpty.Visibility = if ($result.Count) { 'Collapsed' } elseif (Test-WtMemoFiltered) { 'Visible' } else { 'Collapsed' }
    Sync-WtMemoListSelection
}

function Add-WtMemoListPage {
    $r = $script:listResult
    if (-not $r -or $r.Tree -or -not $script:listRows -or $script:listRows.Count -ge $r.Count) { return }
    foreach ($row in @(Get-WtMemoListPage $r $script:listRows.Count $script:listPage)) { $script:listRows.Add($row) }
}

function Add-WtMemoListPageUntil([string]$Id) {
    if (-not $script:listRows) { return }
    $r = $script:listResult
    if ($r -and $r.Tree) { return }
    foreach ($row in $script:listRows) { if ([string]$row.Id -ceq $Id) { return } }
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

# ---- 목차
function Get-WtMemoTocRows($Memo, $Model = $null) {
    $title = [string]$Memo.title
    [pscustomobject]@{ Text = $(if ($title) { $title } else { '제목 없음' }); Line = -1; Indent = [Windows.Thickness]::new(0) }
    $headings = if ($null -ne $Model) { @($Model.Headings) } else { @(Get-WtMarkdownHeadings ([string]$Memo.body)) }
    foreach ($h in $headings) {
        if ([int]$h.Level -eq 1 -and $h.Text -ceq $title) { continue }
        [pscustomobject]@{ Text = [string]$h.Text; Line = [int]$h.Line - 1; Indent = [Windows.Thickness]::new(([Math]::Min([int]$h.Level, 4) - 1) * 12 + 8, 0, 0, 0) }
    }
}

function Update-WtMemoToc($Model = $null, [string]$ModelId = '') {
    $list = $script:ui.Toc
    if (-not $list) { return }
    $p = Get-WtMemoActivePane
    $m = if ($p -and $p.Current) { Get-WtMemoById $p.Current.Id } else { $null }
    $key = if ($m) { "$($m.id)|$($m.rev)|$($m.updated)|$($m.title)" } else { '' }
    if ($script:tocKey -ceq $key) { return }
    $script:tocKey = $key
    $useModel = if ($m -and $null -ne $Model -and $ModelId -ceq [string]$m.id) { $Model } else { $null }
    $list.ItemsSource = @(if ($m) { Get-WtMemoTocRows $m $useModel })
}

function Invoke-WtMemoTocPick($Row) {
    $p = Get-WtMemoActivePane
    if ($p -and $p.Current -and $Row) { $null = Show-WtMemoEditorLine $p.Editor ([int]$Row.Line) }
}

function Get-WtMemoViewStamp { @((Get-WtStoreStamp 'memo'), [datetime]::Today.Ticks) -join '|' }

# ---- 단축키
function Invoke-WtMemoKey([Windows.Input.Key]$Key, [Windows.Input.ModifierKeys]$Mods) {
    $ctrl = ($Mods -band [Windows.Input.ModifierKeys]::Control) -ne 0
    $shift = ($Mods -band [Windows.Input.ModifierKeys]::Shift) -ne 0
    $alt = ($Mods -band [Windows.Input.ModifierKeys]::Alt) -ne 0
    $name = switch ([int]$Key) {
        ([int][Windows.Input.Key]::Enter) { 'Enter' }
        ([int][Windows.Input.Key]::Oem5) { 'Backslash' }          # \ (한국어 키보드의 ₩)
        ([int][Windows.Input.Key]::OemBackslash) { 'Backslash' }
        ([int][Windows.Input.Key]::Oem2) { 'Slash' }              # /
        ([int][Windows.Input.Key]::Divide) { 'Slash' }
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
        'P' {
            if ($shift) { return $false }
            $pane = Get-WtMemoActivePane
            if (-not $pane -or -not $pane.Current) { return $false }
            Open-WtMemoPrintById $pane.Current.Id $pane
            return $true
        }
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

function Invoke-WtMemoPageKey([Windows.Input.Key]$Key, [Windows.Input.ModifierKeys]$Modifiers) {
    if (-not $script:ui.Count) { return $false }
    if (@(Invoke-WtMemoKey $Key $Modifiers)[-1] -eq $true) { return $true }
    $pane = Get-WtMemoActivePane
    if ($Key -eq [Windows.Input.Key]::Escape -and $Modifiers -eq [Windows.Input.ModifierKeys]::None -and
        $pane -and $pane.Current -and $pane.Editor.FindBar.Bar.Visibility -eq 'Visible') {
        Close-WtMemoFind $pane.Editor
        return $true
    }
    $false
}

# ---- 화면 만들기
function New-WtMemoUndoBar([scriptblock]$Restore,[switch]$Capture) {
    $bar=[Windows.Controls.DockPanel]::new()
    if ($Capture) { Set-WtStyle $bar 'Capture.Undo' } else { $bar.HorizontalAlignment='Left' }
    $bar.Visibility='Collapsed'
    $undo=New-WtButton '실행 취소' -Kind Link -Icon 0xE7A7 -ToolTip '삭제 되돌리기'
    $undo.Margin='8,0,0,0'
    $undo.Add_Click($Restore)
    $suffix=New-WtText "' 삭제함" 'T.Sub'
    $suffix.VerticalAlignment='Center'
    foreach ($element in $undo,$suffix) {
        [Windows.Controls.DockPanel]::SetDock($element,'Right')
        [void]$bar.Children.Add($element)
    }
    $title=New-WtText '' 'T.Sub'
    $title.VerticalAlignment='Center'; $title.TextWrapping='NoWrap'; $title.TextTrimming='CharacterEllipsis'
    [void]$bar.Children.Add($title)
    $bar,$title,$undo
}

function New-WtMemoQuickPanel([switch]$Capture) {
    $panel=[Windows.Controls.Grid]::new()
    $panel.Visibility='Collapsed'
    [Windows.Controls.Panel]::SetZIndex($panel,1)
    $frame=[Windows.Controls.Border]::new(); Set-WtStyle $frame 'Memo.QuickPanel'
    $dock=[Windows.Controls.DockPanel]::new(); $frame.Child=$dock
    $list=[Windows.Controls.ListBox]::new(); $list.Focusable=$false
    $empty=$null
    if ($Capture) {
        Set-WtStyle $panel 'Capture.QuickHost'
        Set-WtStyle $list 'Capture.QuickList'
        $search=New-WtSearchBox '빠른 메모 찾기'
        $search.Box.ToolTip='Enter 열기 · Esc 닫기'
        [Windows.Automation.AutomationProperties]::SetName($search.Box,'빠른 메모 찾기')
        $search.Box.Add_TextChanged({ Update-WtMemoCaptureQuickResults })
        $empty=New-WtText '' 'T.Sub'; $empty.Margin='0,8,0,0'; $empty.Visibility='Collapsed'
        $panel.Add_IsKeyboardFocusWithinChanged({ param($s,$e) if (!$e.NewValue) { Close-WtMemoCaptureQuick -NoFocus } })
    } else {
        Set-WtStyle $panel 'Memo.QuickHost'
        Set-WtStyle $list 'Memo.QuickList'
        [Windows.Controls.Grid]::SetColumnSpan($panel,3)
        $shadow=[Windows.Controls.Border]::new(); Set-WtStyle $shadow 'Overlay.Shadow'
        [void]$panel.Children.Add($shadow)
        $search=New-WtSearchBox '메모 이름으로 이동'
        $search.Box.ToolTip='Enter 열기 · Ctrl+Enter 새 탭 · Esc 닫기'
        $search.Box.Add_TextChanged({ Update-WtMemoQuickResults })
        $panel.Add_IsKeyboardFocusWithinChanged({ param($s,$e) if (!$e.NewValue -and $script:quickOpen) { Close-WtMemoQuick } })
    }
    [Windows.Controls.ToolTipService]::SetPlacement($search.Box,'Top')
    foreach ($element in $search.Root,$empty) {
        if (!$element) { continue }
        [Windows.Controls.DockPanel]::SetDock($element,'Top')
        [void]$dock.Children.Add($element)
    }
    $list.Tag=[bool]$Capture
    $list.Add_PreviewMouseLeftButtonUp({
        param($s,$e)
        try { $item=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource) } catch { return }
        if (!$item) { return }
        $s.SelectedItem=$item.DataContext; $e.Handled=$true
        if ($s.Tag) { Invoke-WtMemoCaptureQuickPick }
        else { Invoke-WtMemoQuickPick -NewTab:(((Get-WtMemoModifiers) -band [Windows.Input.ModifierKeys]::Control) -ne 0) }
    })
    [void]$dock.Children.Add($list)
    [void]$panel.Children.Add($frame)
    @{ Host=$panel; Box=$search.Box; List=$list; Empty=$empty; Items=@() }
}

function New-WtMemoView {
    $script:viewStamp = $null
    $script:restored = $false
    $script:quickOpen = $false
    $script:active = 0
    $script:panes = [Collections.Generic.List[hashtable]]::new()
    $script:closed = [Collections.Generic.List[hashtable]]::new()
    $script:mode = Get-WtMemoModeSetting
    $script:lastMode = $script:mode
    if ($script:mode -ne 'read') { $script:editMode = $script:mode }
    $script:ui = @{}
    if (-not $script:saveTimer) {
        $script:saveTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:saveTimer.Interval = [TimeSpan]::FromMilliseconds(800)
        $script:saveTimer.Add_Tick({ param($s, $e) [void](Save-WtMemoNow -Timer $s) })
        $script:undoTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:undoTimer.Interval = [TimeSpan]::FromSeconds(10)
        $script:undoTimer.Add_Tick({ param($s, $e) $s.Stop(); $script:ui.UndoBar.Visibility = 'Collapsed'; $script:lastDeleted = $null })
    }

    $page = New-WtPage -Fill

    $grid = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new()
    $c1.Width = [Windows.GridLength]::Auto
    $c2 = [Windows.Controls.ColumnDefinition]::new()
    $c2.Width = [Windows.GridLength]::new(1, 'Star')
    $c3 = [Windows.Controls.ColumnDefinition]::new()
    $c3.Width = [Windows.GridLength]::Auto
    $grid.ColumnDefinitions.Add($c1)
    $grid.ColumnDefinitions.Add($c2)
    $grid.ColumnDefinitions.Add($c3)

    if (-not $script:searchTimer) {
        $script:searchTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:searchTimer.Interval = [TimeSpan]::FromMilliseconds(120)
        $script:searchTimer.Add_Tick({ param($s, $e) $s.Stop(); Update-WtMemoList })
    }
    $savedMode = [string](Get-WtSetting 'memo.listMode')
    $script:listMode = if ($savedMode -cin 'folder', 'all', 'pinned', 'archived') { $savedMode } else { 'folder' }
    $script:baseListMode = if ($script:listMode -ceq 'all') { 'all' } else { 'folder' }
    $script:listChips.Clear(); $script:listSaved = $null; $script:listSort = ''; $script:listDir = ''
    $script:listView = switch ($script:listMode) { 'pinned' { 'pinned' }; 'archived' { 'archived' }; default { 'normal' } }
    $script:expandedFolders.Clear()
    $savedExpanded = Get-WtSetting 'memo.expandedFolders'
    foreach ($expId in @($savedExpanded)) { if ($expId -is [string] -and $expId) { [void]$script:expandedFolders.Add($expId) } }
    $script:selectedFolderId = ''; $script:clickedFolderId = ''; $script:listMenuRow = $null
    $script:dragStartPoint = $null; $script:dragRow = $null; $script:dropTargetItem = $null
    $script:listRows = $null; $script:listResult = $null; $script:tocKey = ''
    $ldock = [Windows.Controls.DockPanel]::new()
    Set-WtStyle $ldock 'Memo.ListBody'
    $searchRow = [Windows.Controls.DockPanel]::new()
    Set-WtStyle $searchRow 'Memo.SearchRow'
    $sortButton = New-WtButton '' -Kind Icon -Icon 0xE8CB -ToolTip '정렬'
    $filterButton = New-WtButton '' -Kind Icon -Icon 0xE71C -ToolTip '조건 더하기'
    foreach ($spec in @(@($sortButton, 'sort'), @($filterButton, 'filter'))) {
        $button = $spec[0]
        $button.Tag = $spec[1]
        $button.Margin = [Windows.Thickness]::new(4, 0, 0, 0)
        $button.ContextMenu = New-WtHomePinContextMenu
        $button.Add_Click({
                param($s, $e)
                if ($s.Tag -ceq 'sort') { Set-WtMemoSortMenu $s.ContextMenu } else { Set-WtMemoFilterMenu $s.ContextMenu }
                $s.ContextMenu.PlacementTarget = $s; $s.ContextMenu.Placement = 'Bottom'; $s.ContextMenu.IsOpen = $true
            })
        [Windows.Controls.DockPanel]::SetDock($button, 'Right')
        [void]$searchRow.Children.Add($button)
    }
    $sb = New-WtSearchBox '찾기'
    $search = $sb.Box
    $search.ToolTip = '제목 · 본문을 찾습니다. #태그 folder:업무/정기점검 updated:7d 도 씁니다. Enter는 조건을 칩으로 옮깁니다 (Ctrl+Shift+F)'
    $search.Add_TextChanged({
            param($s, $e)
            if ($script:listUpdating) { return }
            if ($s.IsKeyboardFocused) { $script:searchTimer.Stop(); $script:searchTimer.Start() } else { Update-WtMemoList }
        })
    $search.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -eq [Windows.Input.Key]::Enter -and $s.Text) { Move-WtMemoQueryToChips; $e.Handled = $true }
            elseif ($e.Key -eq [Windows.Input.Key]::Down -and $script:ui.List.Items.Count) {
                $script:ui.List.SelectedIndex = [Math]::Max(0, $script:ui.List.SelectedIndex)
                $item = $script:ui.List.ItemContainerGenerator.ContainerFromIndex($script:ui.List.SelectedIndex)
                if ($item) { [void]$item.Focus() }
                $e.Handled = $true
            }
        })
    [void]$searchRow.Children.Add($sb.Root)
    [Windows.Controls.DockPanel]::SetDock($searchRow, 'Top')
    [void]$ldock.Children.Add($searchRow)
    $chips = [Windows.Controls.WrapPanel]::new()
    Set-WtStyle $chips 'Memo.Chips'
    $chips.Visibility = 'Collapsed'
    [Windows.Controls.DockPanel]::SetDock($chips, 'Top')
    [void]$ldock.Children.Add($chips)
    $viewRow = [Windows.Controls.DockPanel]::new()
    Set-WtStyle $viewRow 'Memo.ViewRow'
    $viewPick = [Windows.Controls.Button]::new()
    Set-WtStyle $viewPick 'Memo.ViewPick'
    $viewPick.Margin = [Windows.Thickness]::new(4, 0, 0, 0)
    $viewPick.MaxWidth = 84
    $viewRowInner = New-WtStack Horizontal 2
    $viewLabel = New-WtText '일반' 'T.Sub'
    $viewLabel.VerticalAlignment = 'Center'
    $viewLabel.TextWrapping = 'NoWrap'
    $viewLabel.TextTrimming = 'CharacterEllipsis'
    $viewLabel.MaxWidth = 64
    Set-WtResource $viewLabel 'Foreground' 'B.Text.Secondary'
    $viewChevron = New-WtIcon 0xE70D
    $viewChevron.FontSize = 10
    $viewChevron.VerticalAlignment = 'Center'
    [void]$viewRowInner.Children.Add($viewLabel)
    [void]$viewRowInner.Children.Add($viewChevron)
    $viewPick.Content = $viewRowInner
    $viewPick.ToolTip = '보기 고르기'
    [Windows.Automation.AutomationProperties]::SetName($viewPick, '보기 고르기')
    $viewPick.ContextMenu = New-WtHomePinContextMenu
    $viewPick.Add_Click({
            param($s, $e)
            Set-WtMemoViewMenu $s.ContextMenu
            Open-WtButtonMenu $s -Right
        })
    [Windows.Controls.DockPanel]::SetDock($viewPick, 'Right')
    [void]$viewRow.Children.Add($viewPick)
    $modeStrip = [Windows.Controls.Border]::new()
    Set-WtStyle $modeStrip 'Memo.ModeStrip'
    $modeGrid = [Windows.Controls.Primitives.UniformGrid]::new()
    $modeGrid.Columns = 4
    $listModes = @{}
    foreach ($modeSpec in @(@('folder', '폴더', 'Memo-ModeFolder'), @('all', '전체', 'Memo-ModeAll'), @('pinned', '고정', 'Memo-ModePinned'), @('archived', '보관', 'Memo-ModeArchived'))) {
        $modeBtn = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $modeBtn 'Memo.ModeTab'
        $modeBtn.GroupName = 'WtMemoListMode'
        $modeBtn.Content = $modeSpec[1]
        $modeBtn.Tag = $modeSpec[0]
        $modeBtn.ToolTip = "$($modeSpec[1]) 보기"
        [Windows.Automation.AutomationProperties]::SetAutomationId($modeBtn, $modeSpec[2])
        [Windows.Automation.AutomationProperties]::SetName($modeBtn, $modeSpec[1])
        $modeBtn.IsChecked = ($script:listMode -ceq $modeSpec[0])
        $modeBtn.Add_Checked({
                param($s, $e)
                if ($script:modeSyncing) { return }
                Set-WtMemoListMode ([string]$s.Tag)
            })
        $listModes[$modeSpec[0]] = $modeBtn
        [void]$modeGrid.Children.Add($modeBtn)
    }
    $modeStrip.Child = $modeGrid
    [void]$viewRow.Children.Add($modeStrip)
    [Windows.Controls.DockPanel]::SetDock($viewRow, 'Top')
    [void]$ldock.Children.Add($viewRow)
    $note = New-WtText '' 'T.CaptionMuted'
    $note.Visibility = 'Collapsed'
    $note.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    $note.HorizontalAlignment = 'Right'
    [Windows.Controls.DockPanel]::SetDock($note, 'Top')
    [void]$ldock.Children.Add($note)
    $listArea = [Windows.Controls.Grid]::new()
    $listEmpty = New-WtStack Vertical 8
    $listEmpty.HorizontalAlignment = 'Center'; $listEmpty.VerticalAlignment = 'Center'; $listEmpty.Visibility = 'Collapsed'
    [void](Add-WtChild $listEmpty (New-WtText '찾은 메모가 없습니다.' 'T.Sub'))
    $listClear = New-WtButton '조건 지우기' -Kind Link
    $listClear.Add_Click({ Clear-WtMemoFilter })
    [void](Add-WtChild $listEmpty $listClear)
    $list = [Windows.Controls.ListBox]::new()
    Set-WtStyle $list 'Memo.List'
    $list.AllowDrop = $true
    $rowStyle = [Windows.Style]::new([Windows.Controls.ListBoxItem], (Get-WtStyleDictionary Editor)['Memo.Row'])
    $rowStyle.Setters.Add([Windows.EventSetter]::new([Windows.Controls.ToolTipService]::ToolTipOpeningEvent,
        [Windows.Controls.ToolTipEventHandler]{ param($s, $e) Open-WtMemoRowToolTip $s }))
    $rowStyle.Setters.Add([Windows.EventSetter]::new([Windows.Controls.ToolTipService]::ToolTipClosingEvent,
        [Windows.Controls.ToolTipEventHandler]{ param($s, $e) $s.ToolTip = '' }))
    $list.ItemContainerStyle = $rowStyle
    $list.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler] {
            param($s, $e)
            if ($e.ExtentHeight -gt 0 -and $e.VerticalOffset + $e.ViewportHeight -ge $e.ExtentHeight - 8) { Add-WtMemoListPage }
        })
    $list.Add_SelectionChanged({
            param($s, $e)
            if ($script:listUpdating -or -not $s.SelectedItem) { return }
            $row = $s.SelectedItem
            if ($row.PSObject.Properties['RowKind'] -and $row.RowKind -ceq 'folder') {
                $script:selectedFolderId = [string]$row.FolderId
                return
            }
            $script:selectedFolderId = ''
            $memoId = [string]$row.Id
            if ($memoId -eq (Get-WtMemoCurrentId)) { return }
            if (@(Open-WtMemo $memoId 'here')[-1] -ne $true) { Sync-WtMemoListSelection }
        })
    $list.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoListKey $s $e })
    $list.Add_PreviewMouseDown({
            param($s, $e)
            $script:clickedFolderId = ''
            $script:dragStartPoint = $null
            $script:dragRow = $null
            $c = $null
            try { $c = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if (-not $c -or -not $c.DataContext) { return }
            $row = $c.DataContext
            $ctrlDown = ((Get-WtMemoModifiers) -band [Windows.Input.ModifierKeys]::Control) -ne 0
            if ($row.PSObject.Properties['RowKind'] -and $row.RowKind -ceq 'folder') {
                if ($e.ChangedButton -eq [Windows.Input.MouseButton]::Right) {
                    $script:listMenuId = ''
                    $script:listMenuRow = $row
                    $script:selectedFolderId = [string]$row.FolderId
                    $updating = $script:listUpdating
                    $script:listUpdating = $true
                    try { $s.SelectedItem = $row } finally { $script:listUpdating = $updating }
                    $e.Handled = $true
                } elseif ($e.ChangedButton -eq [Windows.Input.MouseButton]::Left) {
                    $script:clickedFolderId = [string]$row.FolderId
                    if (-not $row.IsUnfiled) {
                        $script:dragStartPoint = $e.GetPosition($s)
                        $script:dragRow = $row
                    }
                }
                return
            }
            $memoId = [string]$row.Id
            if ($e.ChangedButton -eq [Windows.Input.MouseButton]::Middle -or ($e.ChangedButton -eq [Windows.Input.MouseButton]::Left -and $ctrlDown)) {
                [void](Open-WtMemo $memoId 'tab')
                $e.Handled = $true
            } elseif ($e.ChangedButton -eq [Windows.Input.MouseButton]::Right) {
                $script:listMenuId = $memoId
                $script:listMenuRow = $row
                $updating = $script:listUpdating
                $script:listUpdating = $true
                try { $s.SelectedItem = $row } finally { $script:listUpdating = $updating }
                $e.Handled = $true
            } elseif ($e.ChangedButton -eq [Windows.Input.MouseButton]::Left) {
                $script:dragStartPoint = $e.GetPosition($s)
                $script:dragRow = $row
            }
        })
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $fid = $script:clickedFolderId
            $script:clickedFolderId = ''
            $script:dragStartPoint = $null
            $script:dragRow = $null
            if (-not $fid) { return }
            $c = $null
            try { $c = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if ($c -and $c.DataContext -and $c.DataContext.PSObject.Properties['RowKind'] -and $c.DataContext.RowKind -ceq 'folder' -and [string]$c.DataContext.FolderId -ceq $fid) {
                Toggle-WtMemoFolderExpanded $fid
            }
        })
    $list.Add_PreviewMouseMove({
            param($s, $e)
            if ($e.LeftButton -ne [Windows.Input.MouseButtonState]::Pressed -or -not $script:dragStartPoint -or -not $script:dragRow) { return }
            $pos = $e.GetPosition($s)
            $dx = [Math]::Abs($pos.X - $script:dragStartPoint.X)
            $dy = [Math]::Abs($pos.Y - $script:dragStartPoint.Y)
            if ($dx -lt [Windows.SystemParameters]::MinimumHorizontalDragDistance -and $dy -lt [Windows.SystemParameters]::MinimumVerticalDragDistance) { return }
            $row = $script:dragRow
            $script:dragStartPoint = $null
            $script:dragRow = $null
            $script:clickedFolderId = ''
            $dragData = [Windows.DataObject]::new('WtMemoDragRow', @{ Kind = $(if ($row.PSObject.Properties['RowKind']) { [string]$row.RowKind } else { 'memo' }); Id = [string]$row.Id })
            try { [void][Windows.DragDrop]::DoDragDrop($s, $dragData, [Windows.DragDropEffects]::Move) }
            finally { Clear-WtMemoDropHighlight }
        })
    $list.Add_DragOver({
            param($s, $e)
            if (-not $e.Data.GetDataPresent('WtMemoDragRow')) { return }
            $payload = $e.Data.GetData('WtMemoDragRow')
            $c = $null
            try { $c = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            $targetRow = if ($c) { $c.DataContext } else { $null }
            $canDrop = Test-WtMemoCanDrop $payload $targetRow
            if ($canDrop) {
                $e.Effects = [Windows.DragDropEffects]::Move
                Set-WtMemoDropHighlight $c
            } else {
                $e.Effects = [Windows.DragDropEffects]::None
                Clear-WtMemoDropHighlight
            }
            $e.Handled = $true
        })
    $list.Add_DragLeave({ param($s, $e) Clear-WtMemoDropHighlight })
    $list.Add_Drop({
            param($s, $e)
            Clear-WtMemoDropHighlight
            if (-not $e.Data.GetDataPresent('WtMemoDragRow')) { return }
            $payload = $e.Data.GetData('WtMemoDragRow')
            $c = $null
            try { $c = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            $targetRow = if ($c) { $c.DataContext } else { $null }
            if ($targetRow) { [void](Invoke-WtMemoDrop $payload $targetRow) }
            $e.Handled = $true
        })
    $list.ContextMenu = New-WtHomePinContextMenu
    $list.Add_ContextMenuOpening({
            param($s, $e)
            $menuRow = if ($script:listMenuRow) { $script:listMenuRow } elseif ($s.SelectedItem) { $s.SelectedItem } else { $null }
            $memoId = $script:listMenuId
            $script:listMenuRow = $null
            $script:listMenuId = ''
            if ($menuRow -and $menuRow.PSObject.Properties['RowKind'] -and $menuRow.RowKind -ceq 'folder') {
                Set-WtMemoFolderMenu $s.ContextMenu ([string]$menuRow.FolderId)
                if (-not $s.ContextMenu.Items.Count) { $e.Handled = $true }
                return
            }
            if (-not $memoId -and $menuRow) { $memoId = [string]$menuRow.Id }
            if (-not $memoId) { $e.Handled = $true; return }
            Set-WtMemoListMenu $s.ContextMenu $memoId
        })
    [void]$listArea.Children.Add($list)
    [void]$listArea.Children.Add($listEmpty)
    [void]$ldock.Children.Add($listArea)
    $left = New-WtSidePanel -Content $ldock -Side Left -Key 'memo.listCollapsed' -Title '메모' -Width 280
    [Windows.Controls.Grid]::SetColumn($left, 0)
    [void]$grid.Children.Add($left)
    $listTitle = $left.FindName('Title')
    $listCount = [Windows.Documents.Run]::new('')
    $listCount.FontWeight = 'Normal'
    $listCount.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary')
    $listTitle.Inlines.Add($listCount)
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새로 만들기 (Ctrl+N)'
    $add.Add_Click({ [void](Add-WtMemo -Edit) })
    [Windows.Controls.DockPanel]::SetDock($add, 'Right')
    $newFolder = New-WtButton '' -Kind Icon -Icon 0xE8F4 -ToolTip '새 폴더'
    $newFolder.Margin = [Windows.Thickness]::new(0, 0, 4, 0)
    [Windows.Automation.AutomationProperties]::SetAutomationId($newFolder, 'Memo-NewFolder')
    [Windows.Automation.AutomationProperties]::SetName($newFolder, '새 폴더')
    $newFolder.Add_Click({ [void](Invoke-WtMemoFolderAdd) })
    [Windows.Controls.DockPanel]::SetDock($newFolder, 'Right')
    $listHeader = $left.FindName('Header')
    $listHeader.Children.Insert(1, $add)
    $listHeader.Children.Insert(2, $newFolder)

    $paneGrid = [Windows.Controls.Grid]::new()
    $pc0 = [Windows.Controls.ColumnDefinition]::new()
    $pc1 = [Windows.Controls.ColumnDefinition]::new()
    $pc2 = [Windows.Controls.ColumnDefinition]::new()
    $paneGrid.ColumnDefinitions.Add($pc0)
    $paneGrid.ColumnDefinitions.Add($pc1)
    $paneGrid.ColumnDefinitions.Add($pc2)
    $splitter = [Windows.Controls.GridSplitter]::new()
    Set-WtStyle $splitter 'Memo.Splitter'
    $splitter.ToolTip = '끌어서 두 칸의 폭을 바꿉니다'
    $splitter.Add_DragCompleted({
            $w0 = $script:ui.PaneCol0.ActualWidth; $w2 = $script:ui.PaneCol2.ActualWidth
            if ($w0 + $w2 -gt 0) { $script:ratio = $w0 / ($w0 + $w2) }
            Update-WtMemoSplit
            Save-WtMemoTabs
        })
    [Windows.Controls.Grid]::SetColumn($splitter, 1)
    [void]$paneGrid.Children.Add($splitter)
    [Windows.Controls.Grid]::SetColumn($paneGrid, 1)
    [void]$grid.Children.Add($paneGrid)

    $toc = [Windows.Controls.ListBox]::new()
    Set-WtStyle $toc 'Memo.Toc'
    $toc.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $c = $null
            try { $c = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            if ($c) { Invoke-WtMemoTocPick $c.DataContext }
        })
    $toc.Add_KeyDown({ param($s, $e) if ($e.Key -eq [Windows.Input.Key]::Enter -and $s.SelectedItem) { Invoke-WtMemoTocPick $s.SelectedItem; $e.Handled = $true } })
    $right = New-WtSidePanel -Content $toc -Side Right -Key 'memo.tocCollapsed' -Title '목차' -Width 220 -Independent
    [Windows.Controls.Grid]::SetColumn($right, 2)
    [void]$grid.Children.Add($right)

    $undoBar,$undoText,$undo=New-WtMemoUndoBar { Restore-WtMemoDeleted }

    $quick=New-WtMemoQuickPanel
    [void]$grid.Children.Add($quick.Host)
    [void]$page.Panel.Children.Add($grid)

    $page.Root.Add_PreviewMouseDown({ if ($script:quickOpen -and -not $script:ui.Quick.Host.IsMouseOver) { Close-WtMemoQuick } })
    $page.Root.Add_PreviewKeyDown({
            param($s, $e)
            $mods = Get-WtMemoModifiers
            if (-not $script:quickOpen -and -not ($mods -band ([Windows.Input.ModifierKeys]::Control -bor [Windows.Input.ModifierKeys]::Alt))) { return }
            $key = if ($e.Key -eq [Windows.Input.Key]::System) { $e.SystemKey } else { $e.Key }
            $r = Invoke-WtMemoKey $key $mods
            if (@($r)[-1] -eq $true) { $e.Handled = $true }
        })

    $script:ui = @{
        Search = $search; List = $list; PaneGrid = $paneGrid; PaneCol0 = $pc0; PaneCol1 = $pc1; PaneCol2 = $pc2; Splitter = $splitter
        UndoBar = $undoBar; UndoText = $undoText; Add = $add; NewFolder = $newFolder; Chips = $chips; ViewLabel = $viewLabel; ListNote = $note; ListCount = $listCount
        ListEmpty = $listEmpty; Toc = $toc; ListPanel = $left; TocPanel = $right; FilterButton = $filterButton; SortButton = $sortButton; ViewPick = $viewPick; ListModes = $listModes
        Quick = $quick
    }
    [void](Add-WtMemoPane)
    $page.Root
}

function Update-WtMemoView {
    if (-not (Save-WtMemoNow)) { return }
    $stamp = Get-WtMemoViewStamp
    $changed = $script:viewStamp -cne $stamp
    if ($changed) {
        $script:rowCache.Clear()
        $script:firstMemoList = $true
        $reusePrepared = $script:preparedMemo -and [object]::ReferenceEquals($script:preparedMemo.Document, $script:memoStore.Doc) -and
            $stamp -ceq "$($script:shortcutStamp)|$([datetime]::Today.Ticks)"
        if (-not $reusePrepared) { $loaded = @(Get-WtMemoItems) }
        if ($script:preparedMemo) { $script:items = @($script:preparedMemo.Items) }
        else { $script:items = @(Get-WtMemoSorted $loaded) }
        Start-WtMemoIndexBuild
        $script:viewStamp = $stamp
        if ($script:restored) {
            $present = @{}
            foreach ($item in $script:items) { $present[$item.id] = $true }
            foreach ($p in @($script:panes)) {
                foreach ($t in @($p.Tabs)) { if (-not $present.ContainsKey([string]$t.Id)) { Close-WtMemoTabsFor $t.Id } }
            }
            foreach ($p in $script:panes) { Save-WtMemoPaneState $p; Show-WtMemoPane $p }
            Update-WtMemoTabTexts
            Save-WtMemoTabs
        }
    }
    $restoring = -not $script:restored
    if ($restoring) { Restore-WtMemoTabs }
    if ($changed -or $restoring -or -not $script:listRows -or $script:listWaitLinks -or $script:listView -ceq 'recent' -or $script:listSort -ceq 'opened') {
        Update-WtMemoList
    }
}

function Update-WtMemoShortcutCache {
    $stamp = Get-WtStoreStamp 'memo'
    if ($null -ne $script:shortcutIds -and $script:shortcutStamp -ceq $stamp) { return }
    $fresh = $script:viewStamp -ceq "$stamp|$([datetime]::Today.Ticks)"
    if ($fresh) { $items = $script:items }
    else {
        Read-WtMemoStore
        if ($script:preparedMemo) { $items = $script:preparedMemo.Live }
        else { $items = Get-WtMemoLiveItems $script:memoStore.Items }
    }
    $titles = [Collections.Generic.Dictionary[string, string]]::new($items.Count, [StringComparer]::Ordinal)
    foreach ($m in $items) { if ($null -ne $m) { $titles[[string]$m.id] = [string]$m.title } }
    $script:shortcutIds = $titles
    $script:shortcutStamp = $stamp
}

function Test-WtMemoShortcut([string]$Key) {
    Update-WtMemoShortcutCache
    $script:shortcutIds.ContainsKey($Key)
}

function Get-WtMemoShortcutTitle([string]$Key) {
    Update-WtMemoShortcutCache
    $title = $null
    if (-not $script:shortcutIds.TryGetValue($Key, [ref]$title)) { return $null }
    if ($title) { $title } else { '제목 없음' }
}

# ---- 다른 탭과 잇기 (일정 2단계, 설계 13.5). 코어 등록 목록 -Related로만 불린다
$script:relatedMap = $null    # id → 메모 (memo.json 표식이 바뀔 때만 다시 만든다. 일정 줄마다 불림)
$script:relatedFolders = @()
$script:relatedStamp = ''

function Test-WtMemoViewFresh { [bool]$script:ui.Count -and $script:viewStamp -ceq "$(Get-WtStoreStamp 'memo')|$([datetime]::Today.Ticks)" }

function Get-WtMemoRelatedLive {
    $null=Invoke-WtReadAction { Get-WtMemoRelatedMap }
    , $script:relatedItems
}

function Get-WtMemoRelatedMap {
    $stamp = Get-WtStoreStamp 'memo'
    $fresh = $script:ui.Count -and $script:viewStamp -ceq "$stamp|$([datetime]::Today.Ticks)"
    if ($null -ne $script:relatedMap -and $script:relatedStamp -ceq $stamp -and
        (!$fresh -or [object]::ReferenceEquals($script:relatedItems,$script:items))) { return $script:relatedMap }
    if ($fresh) {
        Initialize-WtMemoLookup
        $map=$script:itemsById
        $script:relatedItems=$script:items
        $script:relatedIndex=$null
    } else {
        $script:relatedItems=@(Get-WtMemoItems)
        $map=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
        foreach ($m in $script:relatedItems) { if ($m -and [string]$m.id) { $map[[string]$m.id]=$m } }
        $script:relatedIndex=$script:preparedMemo.Index
    }
    $script:relatedFolders = @(try { if ($script:memoStore) { Get-WtMemoFolders $script:memoStore } } catch { })
    $script:relatedMap = $map; $script:relatedStamp = $stamp
    $map
}

function Get-WtMemoRelatedIndex {
    $null=Get-WtMemoRelatedMap
    if ([object]::ReferenceEquals($script:relatedItems,$script:items)) { return Get-WtMemoIndex }
    if (!$script:relatedIndex) { $script:relatedIndex=New-WtMemoIndex $script:relatedItems -Folders $script:relatedFolders }
    $script:relatedIndex
}

function Get-WtMemoDeletedTitles([string[]]$Keys, $Live) {
    $missing = [Collections.Generic.HashSet[string]]::new([StringComparer]::InvariantCulture)
    $titles = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::InvariantCulture)
    foreach ($key in $Keys) { if ($key -and -not $Live.ContainsKey($key)) { [void]$missing.Add($key) } }
    foreach ($item in $script:memoStore.Items) {
        if (-not (Test-WtRecordObject $item)) { continue }
        $id = [string](Get-WtField $item 'id')
        if (-not $missing.Contains($id)) { continue }
        $title = [string](Get-WtField $item 'title')
        if (-not $title) { continue }
        $titles[$id] = $title
        [void]$missing.Remove($id)
        if (-not $missing.Count) { break }
    }
    $titles
}

function Find-WtMemoRelated([string[]]$Keys) {
    $map = Invoke-WtReadAction { Get-WtMemoRelatedMap }
    $folders = $script:relatedFolders
    $index = if ([object]::ReferenceEquals($script:relatedItems,$script:items)) { $script:memoIndex } else { $script:relatedIndex }
    $deleted = $null
    foreach ($key in @($Keys)) {
        if (-not $key) { continue }
        $m = $null
        if ($map.TryGetValue($key, [ref]$m)) {
            $title = if ([string]$m.title) { [string]$m.title } else { '제목 없음' }
            $stamp = Format-WtMemoTime ([string]$m.updated); $first = Get-WtMemoCaptureLabel ([string]$m.body) 80
            $slot=0
            if ($index -and $index.Slots.TryGetValue($key,[ref]$slot)) {
                $folderPath=$index.Columns.FolderPath[$slot]
                $checklist=@(if ($index.Columns.HasChecklist[$slot]) { Get-WtMemoChecklistItems $index.Columns.Body[$slot] })
            } else {
                $checklist=@(Get-WtMemoChecklistItems ([string]$m.body))
                $fid=[string]$m.folder
                $folderPath=if ($fid) { @(Get-WtMemoFolderPath -Folders $folders -FolderId $fid) -join ' › ' } else { '' }
            }
            [pscustomobject]@{ Key = $key; Title = $title; Sub = "수정일 $stamp"; Missing = $false
                Detail = $(if ($first) { "$stamp · $first" } else { $stamp })
                Checklist = [string[]]$checklist; FolderPath = $folderPath }
        } else {
            if ($null -eq $deleted) { $deleted = Get-WtMemoDeletedTitles $Keys $map }
            $title = if ($deleted.ContainsKey($key)) { $deleted[$key] } else { '지운 메모' }
            [pscustomobject]@{ Key = $key; Title = $title; Sub = ''; Missing = $true; Detail = ''; Checklist = [string[]]@(); FolderPath = '' }
        }
    }
}

function Get-WtMemoTemplateBody([string]$Template, [string]$Subject) {
    if ($Template -cne 'call') { return '' }
    @("## 통화: <상대> · $Subject", '- [ ] 할 말 1', '- [ ] 할 말 2', '', '들은 것:', '', '다음 할 일:', '') -join "`r`n"
}
function New-WtMemoRelated($Seed) {
    if ($script:ui.Count -and -not (Save-WtMemoNow)) { throw '고치던 메모를 먼저 저장하지 못했습니다.' }
    if ($script:ui.Count -and -not (Test-WtMemoViewFresh)) { Update-WtMemoView }
    $body = Get-WtMemoTemplateBody ([string]$Seed.Template) ([string]$Seed.Subject)
    $m = New-WtMemo
    $model = Get-WtMemoTagModel $body
    $m.title = ([string]$Seed.Title).Trim(); $m.body = $body; $m.tags = @(Get-WtMemoTags $body $model)
    $base = Get-WtMemoCaptureItems
    $next = @($m) + $base
    Save-WtMemoRelatedItem $next $m -Model $model
    if ($script:ui.Count) {
        $script:items = $next
        $script:viewStamp = Get-WtMemoViewStamp
        Update-WtMemoIndexItem $m -Model $model
        Update-WtMemoList
    }
    [string]$m.id
}

function New-WtMemoPickerModal([string[]]$Exclude, [hashtable]$Options = $null) {
    $checklistOnly = [bool]($Options -and $Options.ChecklistOnly)
    $index = Invoke-WtReadAction { Get-WtMemoRelatedIndex }
    $titleText = if ($Options -and $Options.Title) { [string]$Options.Title } elseif ($checklistOnly) { '체크리스트 메모 고르기' } else { '메모 고르기' }
    $acceptLabel = if ($Options -and $Options.AcceptLabel) { [string]$Options.AcceptLabel } elseif ($checklistOnly) { '가져오기' } else { '붙이기' }
    $emptyText = if ($checklistOnly) { '체크리스트(- [ ])가 있는 메모가 없습니다.' } else { '찾은 메모가 없습니다.' }
    $parts = $script:pickerModal
    if (!$parts) { $parts=$script:pickerModal=New-WtMemoPickerFrame }
    $ctx=$parts.Ctx
    $parts.Modal.Heading.Text=$titleText
    $ctx.Index=$index; $ctx.ChecklistOnly=$checklistOnly
    $ctx.Excluded=[Collections.Generic.HashSet[string]]::new([string[]]@($Exclude | Where-Object { $_ }),[StringComparer]::Ordinal)
    $ctx.Attach.Content=$acceptLabel; $ctx.Empty.Text=$emptyText
    $ctx.Result=$null; $ctx.Error.Text=''; $ctx.Error.Visibility='Collapsed'
    $ctx.Box.IsUndoEnabled=$false
    $ctx.Box.Clear(); $ctx.Box.IsUndoEnabled=$true; $ctx.Timer.Stop()
    $ctx.List.SelectedIndex=-1
    $scroll=Get-WtVisualChild $ctx.List ([Windows.Controls.ScrollViewer])
    if ($scroll) { $scroll.ScrollToTop() }
    Update-WtMemoPickList $ctx
    $parts
}

function New-WtMemoPickerFrame {
    [void](Get-WtStyleDictionary Editor)
    $modal = New-WtModal '메모 고르기'
    $search = New-WtSearchBox '찾기'
    $grid = [Windows.Controls.Grid]::new()
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Memo.PickList'
    [Windows.Automation.AutomationProperties]::SetName($list, '메모 목록'); [Windows.Automation.AutomationProperties]::SetName($search.Box, '메모 찾기')
    $empty = New-WtText '' 'Memo.PickEmpty'; $empty.Visibility = 'Collapsed'
    [void]$grid.Children.Add($list); [void]$grid.Children.Add($empty)
    [void](Add-WtChild $modal.Body $search.Root); [void](Add-WtChild $modal.Body $grid)
    $attach = New-WtButton '붙이기' Primary; $attach.IsDefault = $false
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    [void](Add-WtChild $modal.Buttons $attach); [void](Add-WtChild $modal.Buttons $cancel)
    $ctx = @{
        List = $list; Empty = $empty; Error = $modal.Error; Box = $search.Box; Window = $modal.Window; Attach = $attach; Result = $null; Timer = $null }
    $timer = [Windows.Threading.DispatcherTimer]::new(); $timer.Interval = [TimeSpan]::FromMilliseconds(120); $timer.Tag = $ctx; $ctx.Timer = $timer
    $timer.Add_Tick({ param($s, $e) $s.Stop(); Update-WtMemoPickList $s.Tag })
    foreach ($el in $list, $attach, $modal.Window) { $el.Tag = $ctx }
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
    $modal.Window.Add_IsVisibleChanged({ param($s,$e)
        if ($s.IsVisible) { [void]$s.Tag.Box.Focus() } else { $s.Tag.Timer.Stop() }
    })
    $modal.Window.Add_Closing({ param($s,$e)
        if ($s.IsVisible -and !$s.Tag.Dispose) { Hide-WtMemoDialogOnClose $s $e }
    })
    $modal.Window.Add_Closed({ param($s,$e) $s.Tag.Timer.Stop(); $script:pickerModal=$null })
    @{ Modal = $modal; Window = $modal.Window; Ctx = $ctx }
}
function Show-WtMemoPicker([string[]]$Exclude, [hashtable]$Options = $null) {
    $parts = New-WtMemoPickerModal $Exclude $Options
    try {
        [void]$parts.Window.ShowDialog()
        $key=$parts.Ctx.Result
        if ($key -and $Options.ChecklistOnly) {
            $Options.Hit=@(Find-WtMemoRelated @($key))[0]
        }
        $key
    } finally { $parts.Ctx.Timer.Stop(); $parts.Ctx.Index=$null; $parts.Ctx.List.ItemsSource=$null }
}
function Update-WtMemoPickList($Ctx) {
    $checklistOnly = [bool]$Ctx.ChecklistOnly
    $limit = if ($checklistOnly) { 200 } else { 50 }
    $found = Find-WtMemo -Index $Ctx.Index -Query ([string]$Ctx.Box.Text) -First $limit -SnippetLimit 50 -SkipBacklinks -ChecklistOnly:$checklistOnly
    if (-not $found.Success) {
        $Ctx.Error.Text = "찾기 식을 확인하세요. $($found.Error.Reason)"; $Ctx.Error.Visibility = 'Visible'; return
    }
    $Ctx.Error.Visibility = 'Collapsed'
    if ($checklistOnly) {
        $priority = [Collections.Generic.List[object]]::new()
        $normal = [Collections.Generic.List[object]]::new()
        foreach ($r in @($found.Items)) {
            $id = [string]$r.Id; $linked = $Ctx.Excluded.Contains($id)
            $slot=$Ctx.Index.Slots[$id]
            $count=$Ctx.Index.Columns.ChecklistCount[$slot]
            $fpath=$Ctx.Index.Columns.FolderPath[$slot]
            $sub = if ($fpath) { "체크 ${count}항목 · $fpath" } else { "체크 ${count}항목" }
            $rowObj = [pscustomobject]@{ Id = $id; Title = $(if ([string]$r.Title) { [string]$r.Title } else { '제목 없음' }); Sub = $sub
                Linked = $linked; LinkedShown = $(if ($linked) { 'Visible' } else { 'Collapsed' }); Selectable = -not $linked
                CheckCount = $count; FolderPath = $fpath }
            if ($fpath -like '*체크리스트*') { $priority.Add($rowObj) } else { $normal.Add($rowObj) }
        }
        $rows = @($priority.ToArray()) + @($normal.ToArray())
        if ($rows.Count -gt 50) { $rows = @($rows[0..49]) }
    } else {
        $rows = @(foreach ($r in @($found.Items)) {
                $id = [string]$r.Id; $linked = $Ctx.Excluded.Contains($id)
                $snippet = Get-WtMarkdownSnippet ([string]$r.Snippet)
                $stamp = Format-WtMemoTime ([string]$r.Updated)
                [pscustomobject]@{ Id = $id; Title = $(if ([string]$r.Title) { [string]$r.Title } else { '제목 없음' }); Sub = $(if ($snippet) { "$stamp · $snippet" } else { $stamp })
                    Linked = $linked; LinkedShown = $(if ($linked) { 'Visible' } else { 'Collapsed' }); Selectable = -not $linked }
            })
    }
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
    $Ctx.Window.Hide()
}

function Hide-WtMemoDialogOnClose($Window,$Event) {
    $Event.Cancel=$true
    [void]$Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal,
        [Action]{ if ($Window.IsVisible) { $Window.Hide() } }.GetNewClosure())
}

# ---- 메모 모달 창 (다른 탭이 메모 하나를 그 자리에서 보고 고친다. -Related의 Edit, 디자인 8절 메모 「메모 모달 창」)

$script:memoModal = $null
$script:memoModalShow = { param($Window) [void]$Window.ShowDialog() }   # 검사가 바꿔 끼운다(창을 띄우지 않게)
$script:memoModalClose = { param($Window) $Window.Hide() }
$script:memoModalAsk = { param($Text) Read-WtSaveChoice $Text }
$script:memoModalOpenPage = { param($OpenArgs) Open-WtPage -Id 'memo' -Args $OpenArgs; $main = Get-WtWindow; if ($main) { [void]$main.Activate() } }
Register-WtSettingDefault 'memo.modal' $null

function Show-WtMemoModal([string]$Id, [bool]$New) {
    $m = Open-WtMemoModal $Id $New
    try { & $script:memoModalShow $m.Window }
    finally { $after = Complete-WtMemoModal }
    if ($after) { & $script:memoModalOpenPage $after }
}

function Open-WtMemoModal([string]$Id, [bool]$New) {
    if ($script:memoModal) { throw '메모 창이 이미 열려 있습니다.' }
    [void](Save-WtMemoCapture)   # 빠른 메모 창에서 고치던 글이 있으면 먼저 저장한다
    if ($script:ui.Count -and !(Save-WtMemoNow)) { throw '메모 탭에서 고치던 메모를 먼저 저장하지 못했습니다.' }
    $map=Invoke-WtReadAction { Get-WtMemoRelatedMap }
    if (!$map.ContainsKey($Id)) { throw '메모를 찾을 수 없습니다. 지웠는지 확인하세요.' }
    $items=$script:relatedItems
    $m = @(New-WtMemoModal | Where-Object { $_ -is [hashtable] })[-1]
    $pref = if ($script:ui.Count) { $script:lastMode } else { Get-WtMemoModeSetting }
    $m.EditMode = if ($pref -ceq 'source') { 'source' } elseif ($pref -ceq 'read' -and $script:ui.Count -and $script:editMode -ceq 'source') { 'source' } else { 'live' }
    $m.Mode = if ($New -or $pref -cne 'read') { 'edit' } else { 'read' }
    $m.New = $New
    try { Set-WtMemoModalMemo $Id $items } catch { $script:memoModal = $null; $m.Timer.Stop(); throw }
    $m
}

function Complete-WtMemoModal {
    $m = $script:memoModal
    if (-not $m) { return $null }
    $m.Timer.Stop(); $m.Closing = $true
    $script:memoModal = $null
    $m.History.Clear(); $m.Items=@(); $m.Lookup=$m.LookupFor=$null
    $m.PendingMode=''; $m.Loading=$m.Dirty=$m.SegSync=$false
    if ($m.Editor.FindBar) {
        $m.Editor.Find.Bar.Visibility='Collapsed'
        foreach ($box in $m.Editor.Find.Query,$m.Editor.Find.Replace) {
            $box.IsUndoEnabled=$false
            try { $box.Clear() } finally { $box.IsUndoEnabled=$true }
        }
        $m.Editor.Find.KeepFocus=$false
    }
    if ($m.Editor.RenderTimer) { $m.Editor.RenderTimer.Stop() }
    $m.Editor.FocusPending=$m.Editor.Drag=$m.Editor.LeavePending=$null
    if ($m.Editor.Suggest) { $m.Editor.Suggest.Popup.IsOpen=$false }
    $m.After
}

function New-WtMemoModal {
    $width = 760; $height = 600
    $saved = Get-WtSetting 'memo.modal'
    $sw = Get-WtField $saved 'width'; $sh = Get-WtField $saved 'height'
    if ($sw -is [ValueType] -and [double]$sw -ge 480) { $width = [double]$sw }
    if ($sh -is [ValueType] -and [double]$sh -ge 360) { $height = [double]$sh }
    if ($script:modalFrame) {
        $m=$script:memoModal=$script:modalFrame
        if (!$m.Window.Content) { $m.Window.Content=$m.Frame }
        $m.Window.WindowState='Normal'
        Set-WtEditModalSize $m.Window $width $height
        $m.Width=$m.Window.Width; $m.Height=$m.Window.Height
        $m.SavedSize="$([int]$width)x$([int]$height)"; $m.HasSaved=[bool]$saved
        $m.Closing=$false; $m.After=$null
        return $m
    }
    $parts = New-WtEditModal '메모' $width $height
    $w = $parts.Window
    $m = @{ Window = $w; Frame = $parts.Frame; Status = $parts.Status; StatusStyle = 'EditModal.Status'; Id = ''; New = $false; Items = @(); Lookup = $null; LookupFor = $null
        Dirty = $false; Error = ''; Loading = $false; Closing = $false; After = $null; Mode = 'edit'; EditMode = 'live'; SegSync = $false; PendingMode = ''
        History = [Collections.Generic.List[string]]::new(); Width = [double]$w.Width; Height = [double]$w.Height
        SavedSize = "$([int]$width)x$([int]$height)"; HasSaved = [bool]$saved }
    $script:memoModal = $m

    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'MemoModal.Head'
    $row = [Windows.Controls.DockPanel]::new()
    $tools = [Windows.Controls.StackPanel]::new(); Set-WtStyle $tools 'MemoModal.Tools'
    $seg = New-WtSegmented @(@('read', '보기'), @('edit', '편집')) 'edit' 'WtMemoModalMode' { param($value) Set-WtMemoModalMode $value }
    $seg.ToolTip = '보기 · 편집 바꾸기 (Ctrl+E)'; $seg.VerticalAlignment = 'Center'
    [Windows.Automation.AutomationProperties]::SetName($seg, '보기 · 편집')
    $open = New-WtButton '' -Kind Icon -Icon 0xE8A7 -ToolTip '메모 탭에서 열기'; Set-WtStyle $open 'MemoModal.Open'
    [Windows.Automation.AutomationProperties]::SetName($open, '메모 탭에서 열기')
    $open.Add_Click({ $mm = $script:memoModal; if ($mm) { [void](Close-WtMemoModal @{ Key = $mm.Id }) } })
    [void]$tools.Children.Add($seg); [void]$tools.Children.Add($open)
    [Windows.Controls.DockPanel]::SetDock($tools, 'Right'); [void]$row.Children.Add($tools)
    $back = New-WtButton '' -Kind Icon -Icon 0xE76B -ToolTip '앞에 보던 메모로 (Alt+←)'; Set-WtStyle $back 'MemoModal.Back'
    [Windows.Automation.AutomationProperties]::SetName($back, '앞에 보던 메모로')
    $back.Visibility = 'Collapsed'
    $back.Add_Click({ Move-WtMemoModalBack })
    [Windows.Controls.DockPanel]::SetDock($back, 'Left'); [void]$row.Children.Add($back)
    $title = [Windows.Controls.TextBox]::new(); Set-WtStyle $title 'MemoModal.Title'
    $title.ToolTip = '제목 (비우면 저장 시각)'
    [Windows.Automation.AutomationProperties]::SetName($title, '메모 제목')
    $title.Add_TextChanged({ Set-WtMemoModalDirty })
    $title.Add_LostKeyboardFocus({ [void](Save-WtMemoModal) })
    $title.Add_PreviewKeyDown({
            param($s, $e)
            $mm = $script:memoModal
            if (-not $mm -or $e.Key -notin 'Return', 'Tab' -or (Get-WtMemoModifiers) -ne [Windows.Input.ModifierKeys]::None -or $mm.Mode -ceq 'read') { return }
            $e.Handled = $true
            $null = Set-WtMemoEditorState $mm.Editor @{ Line = 0; Col = 0; Scroll = 0 }
            $null = Set-WtMemoEditorFocus $mm.Editor
        })
    [void]$row.Children.Add($title)
    $head.Child = $row

    $ed = New-WtMemoEditor -OnChanged { param($ed) Set-WtMemoModalDirty } `
        -OnLeave { param($ed) [void](Save-WtMemoModal) } `
        -OnLink { param($ed, $link, $how) Invoke-WtMemoModalLink $link } `
        -OnTitles { param($ed, $prefix) Get-WtMemoModalTitles }
    $dock = [Windows.Controls.DockPanel]::new()
    [Windows.Controls.DockPanel]::SetDock($head, 'Top')
    [void]$dock.Children.Add($head); [void]$dock.Children.Add($ed.Root)
    $dock.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoModalSide $e.NewSize.Width } })
    $parts.Body.Child = $dock

    $close = New-WtButton '닫기' -ToolTip '저장하고 닫기 (Esc)'
    $close.Add_Click({ [void](Close-WtMemoModal) })
    [void](Add-WtChild $parts.Buttons $close)

    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(800)
    $timer.Add_Tick({ param($s, $e) $s.Stop(); [void](Save-WtMemoModal) })

    $m.Editor = $ed; $m.TitleBox = $title; $m.HeadRow = $row; $m.Seg = $seg; $m.Back = $back; $m.Open = $open; $m.CloseButton = $close; $m.Timer = $timer
    Update-WtMemoModalSide 0

    $parts.Frame.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoModalKey $e })
    $parts.Frame.Add_KeyDown({
            param($s, $e)
            if ($e.Key -eq [Windows.Input.Key]::Escape -and (Get-WtMemoModifiers) -eq [Windows.Input.ModifierKeys]::None) { $e.Handled = $true; [void](Close-WtMemoModal) }
        })
    $w.Add_Closing({
            param($s, $e)
            $mm = $script:memoModal
            if (-not $mm -or $mm.Closing -or -not [object]::ReferenceEquals($mm.Window, $s)) { return }
            if (Confirm-WtMemoModalClose) {
                $mm.Closing=$true; $mm.Timer.Stop()
                Hide-WtMemoDialogOnClose $s $e
            } else { $e.Cancel = $true }
        })
    $w.Add_SizeChanged({
            param($s, $e)
            $mm = $script:memoModal
            if (-not $mm -or -not [object]::ReferenceEquals($mm.Window, $s) -or $s.WindowState -ne 'Normal') { return }
            $mm.Width = $e.NewSize.Width; $mm.Height = $e.NewSize.Height
        })
    $w.Add_IsVisibleChanged({ param($s,$e)
        if ($s.IsVisible) { [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]{ Set-WtMemoModalFocus }) }
    })
    $w.Add_Closed({ $script:modalFrame=$null })
    $script:modalFrame=$m
    $m
}

function Update-WtMemoModalSide([double]$Width) {
    $m = $script:memoModal
    if (-not $m) { return }
    $side = if ($Width -lt 480) { 20 } else { [Math]::Floor([Math]::Max(44, ($Width - 680) / 2)) }
    $m.HeadRow.Margin = [Windows.Thickness]::new($side, 0, 0, 0)
    $null = Set-WtMemoEditorSide $m.Editor $side
}

function Set-WtMemoModalFocus {
    $m = $script:memoModal
    if (-not $m) { return }
    $ed = $m.Editor
    if ($m.New -and $m.Mode -cne 'read') { $null = Set-WtMemoEditorFocus $ed -End; return }
    switch ($ed.Mode) { 'source' { [void]$ed.Source.Focus() } 'live' { [void]$ed.Live.Focus() } 'read' { [void]$ed.View.Focus() } }
}

function Get-WtMemoModalLookup {
    $m = $script:memoModal
    if (-not $m.Lookup -or -not [object]::ReferenceEquals($m.LookupFor, $m.Items)) { $m.Lookup = Get-WtMemoLookupData $m.Items; $m.LookupFor = $m.Items }
    , $m.Lookup
}
function Get-WtMemoModalTitles { if ($script:memoModal) { (Get-WtMemoModalLookup)[2] } }

function Set-WtMemoModalMemo([string]$Id, [object[]]$Items) {
    $m = $script:memoModal
    $memo = $null
    foreach ($x in $Items) { if ([string]$x.id -ceq $Id) { $memo = $x; break } }
    if (-not $memo) { throw '메모를 찾을 수 없습니다. 지웠는지 확인하세요.' }
    $m.Timer.Stop()
    $m.Id = $Id; $m.Items = $Items
    $m.Loading = $true
    try {
        $m.TitleBox.IsUndoEnabled=$false
        try { $m.TitleBox.Text = [string]$memo.title; $m.TitleBox.Select(0,0) }
        finally { $m.TitleBox.IsUndoEnabled=$true }
        $null = Set-WtMemoEditorText $m.Editor ([string]$memo.body) $(if ($m.Mode -ceq 'read') { 'read' } else { $m.EditMode })
    } finally { $m.Loading = $false }
    $m.Dirty = $false; $m.Error = ''
    Update-WtMemoModalMode
    $m.Back.Visibility = if ($m.History.Count) { 'Visible' } else { 'Collapsed' }
    Update-WtMemoModalStatus
}

function Update-WtMemoModalMode {
    $m = $script:memoModal
    if (-not $m) { return }
    $null = Set-WtMemoEditorMode $m.Editor $(if ($m.Mode -ceq 'read') { 'read' } else { $m.EditMode })
    $m.TitleBox.IsReadOnly = $m.Mode -ceq 'read'
    $m.SegSync = $true
    try { foreach ($rb in @($m.Seg.Child.Children)) { $on = [string]$rb.Tag.Value -ceq $m.Mode; if ($rb.IsChecked -ne $on) { $rb.IsChecked = $on } } }
    finally { $m.SegSync = $false }
}

function Set-WtMemoModalMode([string]$Mode) {
    $m = $script:memoModal
    if (-not $m -or $m.SegSync -or $Mode -cnotin 'read', 'edit') { return }
    if ($Mode -cne $m.Mode) {
        if (-not (Save-WtMemoModal)) { Update-WtMemoModalMode; return }
        $m.Mode = $Mode
    }
    Update-WtMemoModalMode
}

function Switch-WtMemoModalMode([bool]$Composing) {
    $m = $script:memoModal
    if (-not $m) { return }
    $next = if ($m.Mode -ceq 'read') { 'edit' } else { 'read' }
    if ($Composing -and $m.Editor.Root.IsKeyboardFocusWithin) {
        $m.PendingMode = $next
        [void]$m.CloseButton.Focus()
        [void]$m.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action] {
                $mm = $script:memoModal
                if (-not $mm -or -not $mm.PendingMode) { return }
                $mode = $mm.PendingMode; $mm.PendingMode = ''
                Set-WtMemoModalMode $mode
                Set-WtMemoModalFocusBody
            })
        return
    }
    $had = $m.Editor.Root.IsKeyboardFocusWithin
    Set-WtMemoModalMode $next
    if (-not $had) { Set-WtMemoModalFocusBody }
}

function Set-WtMemoModalFocusBody {
    $m = $script:memoModal
    if ($m) { $null = Set-WtMemoEditorFocus $m.Editor }
}

function Set-WtMemoModalDirty {
    $m = $script:memoModal
    if (-not $m -or $m.Loading -or $m.Closing) { return }
    $m.Dirty = $true
    Update-WtMemoModalStatus
    $m.Timer.Stop(); $m.Timer.Start()
}

function Update-WtMemoModalStatus {
    $m = $script:memoModal
    if (-not $m) { return }
    $text = '저장됨'; $tip = $null; $style = 'EditModal.Status'
    $look = Get-WtMemoSaveLook
    if ($m.Error -or $look[0] -eq 'error') {
        $text = '저장하지 못했습니다'; $tip = if ($m.Error) { "$($m.Error) Ctrl+S로 다시 저장합니다." } else { $look[1] }; $style = 'EditModal.Status.Error'
    }
    elseif ($m.Dirty -or $look[0] -eq 'writing') { $text = '저장 중…' }
    if ($m.Status.Text -cne $text) { $m.Status.Text = $text }
    $m.Status.ToolTip = $tip
    if ($m.StatusStyle -cne $style) { Set-WtStyle $m.Status $style; $m.StatusStyle = $style }
}

function Save-WtMemoModal([switch]$Retry) {
    $m = $script:memoModal
    if (-not $m) { return $true }
    $m.Timer.Stop()
    if (-not $m.Dirty -and -not $m.Error) {
        if ($Retry -and (Get-WtDataWriteStatus (Get-WtStorePath 'memo')).State -eq 'failed') {
            try { Resume-WtDataWrites (Get-WtStorePath 'memo') } catch { }
            Update-WtMemoModalStatus
        }
        return $true
    }
    $ok = $false
    try {
        $items = Get-WtMemoCaptureItems
        $index = -1
        for ($i = 0; $i -lt $items.Count; $i++) { if ([string]$items[$i].id -ceq $m.Id) { $index = $i; break } }
        if ($index -lt 0) { throw '메모를 찾을 수 없습니다. 다른 창에서 지웠는지 확인하세요.' }
        $title = [string]$m.TitleBox.Text; $body = Get-WtMemoEditorText $m.Editor
        if ($title -ceq [string]$items[$index].title -and $body -ceq [string]$items[$index].body) { $m.Items = $items }
        else {
            $memo = Copy-WtItem $items[$index]
            $model = Get-WtMemoTagModel $body
            [void](Set-WtMemoContent $memo $title $body -Model $model)
            $next = [object[]]$items.Clone(); $next[$index] = $memo
            Save-WtMemoRelatedItem $next $memo -Model $model
            $m.Items = $next
            if ($script:ui.Count) {
                $script:items = @(Get-WtMemoSorted $next)
                $script:viewStamp = Get-WtMemoViewStamp
                Update-WtMemoIndexItem $memo -Model $model
                foreach ($p in $script:panes) { if ($p.Current -and [string]$p.Current.Id -ceq $m.Id -and -not $p.Dirty) { Update-WtMemoPaneContent $p } }
                Update-WtMemoTabTexts; Update-WtMemoList; Update-WtMemoToc
            }
            Set-WtMemoCaptureBody $m.Id $body
            if (-not $m.TitleBox.IsKeyboardFocused -and $m.TitleBox.Text -cne [string]$memo.title) {
                $m.Loading = $true
                try { $m.TitleBox.Text = [string]$memo.title } finally { $m.Loading = $false }
            }
        }
        $m.Dirty = $false; $m.Error = ''
        $ok = $true
    } catch { $m.Error = $_.Exception.Message }
    Update-WtMemoModalStatus
    $ok
}

function Save-WtMemoModalSetting {
    $m = $script:memoModal
    if (-not $m) { return }
    $size = "$([int]$m.Width)x$([int]$m.Height)"
    if ($size -ceq $m.SavedSize) { return }
    $m.SavedSize = $size
    try { $null = Set-WtSetting -UiState -Deferred 'memo.modal' ([ordered]@{ width = [int]$m.Width; height = [int]$m.Height }) } catch { }
}

function Confirm-WtMemoModalClose {
    $m = $script:memoModal
    if (-not $m) { return $true }
    if ($m.Editor.Root.IsKeyboardFocusWithin -or $m.TitleBox.IsKeyboardFocused) { [void]$m.CloseButton.Focus() }
    while (-not (Save-WtMemoModal)) {
        $name = if ([string]$m.TitleBox.Text) { [string]$m.TitleBox.Text } else { '제목 없음' }
        $choice = [string](@(& $script:memoModalAsk "「$name」 메모를 저장하지 못했습니다. $($m.Error)") | Select-Object -Last 1)
        if ($choice -ceq 'discard') { $m.Dirty = $false; $m.Error = ''; break }
        if ($choice -cne 'save') { return $false }
    }
    Save-WtMemoModalSetting
    $true
}

function Close-WtMemoModal([hashtable]$After) {
    $m = $script:memoModal
    if (-not $m -or $m.Closing) { return $true }
    if (-not (Confirm-WtMemoModalClose)) { return $false }
    $m.After = $After; $m.Closing = $true; $m.Timer.Stop()
    try { & $script:memoModalClose $m.Window } catch { }
    $true
}

function Open-WtMemoModalMemo([string]$Id, [switch]$Push) {
    $m = $script:memoModal
    if (-not $m -or $Id -ceq $m.Id) { return $false }
    if (-not (Save-WtMemoModal)) { return $false }
    $items = Get-WtMemoCaptureItems
    if (-not @($items | Where-Object { [string]$_.id -ceq $Id }).Count) { return $false }
    if ($Push -and $m.Id) { $m.History.Add($m.Id) }
    $m.New = $false
    Set-WtMemoModalMemo $Id $items
    Set-WtMemoModalFocus
    $true
}

function Move-WtMemoModalBack {
    $m = $script:memoModal
    if (-not $m) { return }
    while ($m.History.Count) {
        $id = $m.History[$m.History.Count - 1]
        $m.History.RemoveAt($m.History.Count - 1)
        if (Open-WtMemoModalMemo $id) { return }
        if ($m.Error) { $m.History.Add($id); return }   # 저장하지 못해 못 옮겼다: 기록은 그대로
    }
    $m.Back.Visibility = 'Collapsed'
}

function Invoke-WtMemoModalLink($Link) {
    $m = $script:memoModal
    if (-not $m) { return $false }
    switch ($Link.Kind) {
        'wiki' {
            $name = ([string]$Link.Target -split '#')[0].Trim()
            if (-not $name) { return $false }   # [[#제목]]: 같은 글 안 이동은 보기가 한다
            if (-not (Save-WtMemoModal)) { return $true }
            $target = (Get-WtMemoModalLookup)[1][$name]
            try {
                $id = if ($target) { [string]$target.id } else { [string](@(New-WtMemoRelated @{ Template = 'blank'; Title = $name; Subject = $name }) | Select-Object -Last 1) }
                [void](Open-WtMemoModalMemo $id -Push)
            } catch { $m.Error = $_.Exception.Message; Update-WtMemoModalStatus }
            return $true
        }
        'tag' {
            [void](Close-WtMemoModal @{ Search = "#$($Link.Target)" })
            return $true
        }
    }
    $false
}

function Open-WtMemoModalPrint {
    $mm = $script:memoModal
    if (-not $mm) { return }
    [void](Save-WtMemoModal)
    $title = ([string]$mm.TitleBox.Text).Trim()
    $body = [string](Get-WtMemoEditorText $mm.Editor)
    $tags = @(Get-WtMemoTags $body)
    $saved = Get-WtMemoById $mm.Id
    $meta = if ($saved -and $saved.updated) { Format-WtMemoPrintMeta ([string]$saved.updated) } else { '' }
    Show-WtMemoPrintModal @{
        Title   = if ($title) { $title } else { '제목 없음' }
        Body    = $body
        Tags    = $tags
        Meta    = $meta
        BaseDir = (Get-WtDataRoot)
        Outline = ((Get-WtSetting 'memo.numberStyle') -ceq 'outline')
    } -Owner $mm.Window
}

function Invoke-WtMemoModalKey($KeyArgs) {
    $m = $script:memoModal
    if (-not $m -or $KeyArgs.Handled) { return }
    $mods = Get-WtMemoModifiers
    $ctrl = ($mods -band [Windows.Input.ModifierKeys]::Control) -ne 0
    $shift = ($mods -band [Windows.Input.ModifierKeys]::Shift) -ne 0
    $alt = ($mods -band [Windows.Input.ModifierKeys]::Alt) -ne 0
    $key = $KeyArgs.Key; $composing = $false
    if ($key -eq [Windows.Input.Key]::System) { $key = $KeyArgs.SystemKey }
    if ($key -eq [Windows.Input.Key]::ImeProcessed) {
        if (-not $ctrl) { return }
        $key = $KeyArgs.ImeProcessedKey; $composing = $true
    }
    $name = [string]$key
    if ($alt -and -not $ctrl -and -not $shift) {
        if ($name -ceq 'Left' -and $m.History.Count) { $KeyArgs.Handled = $true; Move-WtMemoModalBack }
        return
    }
    if (-not $ctrl -or $alt -or $shift) { return }
    switch ($name) {
        'E' { $KeyArgs.Handled = $true; Switch-WtMemoModalMode $composing }
        'S' { $KeyArgs.Handled = $true; [void](Save-WtMemoModal -Retry) }
        'P' { $KeyArgs.Handled = $true; Open-WtMemoModalPrint }
    }
}

function Open-WtMemoFromArgs($OpenArgs) {
    if ($OpenArgs.Search) { Clear-WtMemoFilter; Set-WtMemoSearch ([string]$OpenArgs.Search); return }
    if (-not $OpenArgs.Key -or -not (Get-WtMemoById ([string]$OpenArgs.Key))) { return }
    Clear-WtMemoFilter
    [void](Open-WtMemo ([string]$OpenArgs.Key))
    if ($OpenArgs.Edit) {
        if ($script:mode -eq 'read') { Set-WtMemoMode $script:editMode }
        $p = Get-WtMemoActivePane
        if ($p) { [void]$p.TitleBox.Focus() }
    }
}

# ---- 빠른 메모 (바로 가기 키 → 코어 빠른 적기 -QuickCapture → 이 탭)

$script:capture = $null
$script:captureShow = { param($Window) $Window.Show() }             # 검사가 바꿔 끼운다(창을 띄우지 않게)
$script:captureClose = { param($Window) $Window.Close() }
$script:captureArea = { [Windows.SystemParameters]::WorkArea }
$script:captureOpenPage = { param($Id) Show-WtMainWindow; Open-WtPage -Id 'memo' -Args @{ Key = $Id; Edit = $true } }
$script:captureLater = { param($Window, [scriptblock]$Action) [void]$Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]$Action) }
$script:captureFolder = 'quick'          # 폴더 id. 이름은 「빠른 메모」
$script:captureFolderName = '빠른 메모'
$script:captureTitle = [regex]::new('\A[0-9]{8}-[0-9]{6}-빠른메모\z')
$script:captureMarks = [regex]::new('\A(?:\s*(?:#{1,6}\s+|>\s?|[-*+]\s+\[[ xX]\]\s+|[-*+]\s+|[0-9]{1,9}[.)]\s+))+')
$script:captureBare = [regex]::new('\A(?:[-*_=#>`~\s]*|(?:```|~~~).*)\z')   # 글 없이 기호뿐인 줄(---) · 코드 블록을 여닫는 줄(```powershell)
$script:captureBreaks = [char[]]"`r`n"
$script:captureZooms = 80, 90, 100, 110, 125, 150, 175, 200   # 글자 크기 단계(%)
Register-WtSettingDefault 'memo.quick' $null

# ---- 빠른 메모: 화면 없이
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

function Test-WtMemoCaptureItem($Memo) {
    [string]$Memo.folder -ceq $script:captureFolder -or $script:captureTitle.IsMatch([string]$Memo.title)
}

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

function Get-WtMemoCaptureItems {
    if ($script:ui.Count) {
        if (-not (Save-WtMemoNow)) { throw '메모 탭에서 고치던 메모를 먼저 저장하지 못했습니다.' }
        if (-not (Test-WtMemoViewFresh)) { Update-WtMemoView }
        return , @($script:items)
    }
    $null=Invoke-WtReadAction { Get-WtMemoRelatedMap }
    try { Assert-WtStoreCurrent $script:memoStore } catch {
        $script:relatedMap=$null
        $null=Invoke-WtReadAction { Get-WtMemoRelatedMap }
    }
    , $script:relatedItems
}

function Save-WtMemoRelatedItem([object[]]$Next,$Memo,[switch]$Removed,$Model) {
    Save-WtMemoItems $Next
    if ($script:ui.Count -or !$Memo -or $null -eq $script:relatedMap) { $script:relatedMap=$null; return }
    try {
        $id=[string]$Memo.id
        if ($Removed) {
            [void]$script:relatedMap.Remove($id)
            if ($script:relatedIndex) { Update-WtMemoIndex -Index $script:relatedIndex -Remove $id }
        } else {
            $script:relatedMap[$id]=$Memo
            if ($script:relatedIndex) { Update-WtMemoIndex -Index $script:relatedIndex -Memo $Memo -Model $Model }
        }
        $script:relatedItems=$Next; $script:relatedStamp=Get-WtStoreStamp 'memo'
    } catch { $script:relatedMap=$null }
}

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
        if ($script:memoIndex) { Set-WtMemoIndexFolders $script:memoIndex $all }
        if ($script:indexBuild) { Set-WtMemoIndexFolders $script:indexBuild.Index $all }
        $script:relatedFolders=$all
        if ($script:relatedIndex) { Set-WtMemoIndexFolders $script:relatedIndex $all }
        $true
    } catch { $false }
}

# ---- 빠른 메모: 탭
function New-WtMemoCaptureTab([string]$Id = '', [string]$Body = '') {
    @{ Id = $Id; Saved = $Body; Started = (Get-Date); Dirty = $false; HasText = [bool]$Body.Trim(); Error = ''; Seen = $false
        Label = (Get-WtMemoCaptureLabel $Body); Box = $null; Button = $null; Text = $null; Close = $null; Style = ''; NaturalKey = ''; Natural = [double]::NaN }
}

function Get-WtMemoCaptureTabText($Tab) { if ($Tab.Box) { [string]$Tab.Box.Text } else { [string]$Tab.Saved } }

function Test-WtMemoCaptureTabEmpty($Tab) { -not $Tab.Id -and -not (Get-WtMemoCaptureTabText $Tab).Trim() }

function Get-WtMemoCaptureBox($Tab) {
    if ($Tab.Box) { return $Tab.Box }
    $q = $script:capture
    $box = [Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Capture.Box'
    [Windows.Automation.AutomationProperties]::SetName($box, '빠른 메모 내용')
    $box.Text = [string]$Tab.Saved
    $box.Visibility = 'Collapsed'
    $box.Tag = $Tab
    $box.Add_TextChanged({ param($s, $e) Invoke-WtMemoCaptureChanged $s.Tag })
    $box.Add_PreviewMouseWheel({
            param($s, $e)
            if (((Get-WtMemoModifiers) -band [Windows.Input.ModifierKeys]::Control) -eq 0) { return }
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

function Update-WtMemoCaptureTabLabel($Tab, [string]$Body) {
    $label = Get-WtMemoCaptureLabel $Body
    if ($label -ceq $Tab.Label -and $Tab.Text -and $Tab.Text.Text) { return }
    $Tab.Label = $label
    if (-not $Tab.Text) { return }
    Set-WtMemoCaptureTabLabel $Tab
    Update-WtMemoCaptureTabFit
}

function Set-WtMemoCaptureTabLabel($Tab) {
    $name = if ($Tab.Label) { $Tab.Label } else { '새 메모' }
    $Tab.Text.Text = if ($name.Length -gt 80) { $name.Substring(0, $(if ([char]::IsHighSurrogate($name[79])) { 79 } else { 80 })) } else { $name }
    $Tab.Button.ToolTip = $name
    [Windows.Automation.AutomationProperties]::SetName($Tab.Button, $name)
}

function New-WtMemoCaptureTabButton($Tab) {
    $b=New-WtMemoTabControl $Tab $Tab
    $b.Add_Click({ param($s, $e) Select-WtMemoCaptureTab $s.Tag })
    $b.ContextMenu = New-WtHomePinContextMenu
    $b.Add_ContextMenuOpening({ param($s, $e) Set-WtMemoCaptureTabMenu $s.ContextMenu $s.Tag })
    Set-WtMemoCaptureTabLabel $Tab
    $b
}

function Set-WtMemoCaptureTabMenu($Menu, $Tab) {
    $Menu.Items.Clear()
    $has = [bool](Get-WtMemoCaptureTabText $Tab).Trim()
    $open = New-WtMenuItem '메모 탭에서 열기' { param($t) Open-WtMemoCaptureInTab $t } $Tab -Icon 0xE8A7
    $close = New-WtMenuItem '닫기' { param($t) if ((Close-WtMemoCaptureTab $t) -and $script:capture) { Set-WtMemoCaptureFocus } } $Tab -Icon 0xE711
    $close.InputGestureText = 'Ctrl+W'
    $delete = New-WtMenuItem '삭제' { param($t) Remove-WtMemoCaptureTab $t } $Tab -Icon 0xE74D -Danger
    foreach ($pair in @(@($open, '글을 쓰면 열 수 있습니다.'), @($delete, '지울 글이 없습니다.'))) {
        $pair[0].IsEnabled = $has
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
        $pair[0].ToolTip = if ($has) { $null } else { $pair[1] }
    }
    [void]$Menu.Items.Add($open)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add($close)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add($delete)
}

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

function Update-WtMemoCaptureTabFit {
    $q = $script:capture
    if (-not $q) { return }
    $bar = $q.Bar
    if (-not $bar -or $bar.ActualWidth -le 0) { return }
    $min = $bar.TryFindResource('F.MemoTab.MinWidth'); $max = $bar.TryFindResource('F.MemoTab.MaxWidth')
    if ($null -eq $min -or $null -eq $max) { return }
    $room = $bar.ActualWidth - $bar.Padding.Left - $bar.Padding.Right - $bar.BorderThickness.Left - $bar.BorderThickness.Right
    foreach ($x in $q.AddTab, $q.Tools) { $room -= $x.ActualWidth + $x.Margin.Left + $x.Margin.Right }
    Set-WtMemoTabFit $q $room $min $max -Capture
}

function Set-WtMemoCaptureFocus {
    $q = $script:capture
    if (-not $q -or -not $q.Current) { return }
    if ($q.QuickOpen) { [void]$q.Quick.Box.Focus(); return }
    $box = Get-WtMemoCaptureBox $q.Current
    [Windows.Input.FocusManager]::SetFocusedElement($q.Window, $box)
    [void]$box.Focus()
}

function Select-WtMemoCaptureTab($Tab, [switch]$NoFocus) {
    $q = $script:capture
    if (-not $q -or -not $Tab) { return }
    $old = $q.Current
    $box = Get-WtMemoCaptureBox $Tab
    $box.Visibility = 'Visible'
    $q.Current = $Tab
    if (-not $Tab.Seen) {
        $Tab.Seen = $true
        $box.CaretIndex = $box.Text.Length
        if ($box.Text.Length) {
            [void]$box.Dispatcher.BeginInvoke([Action[object]] { param($b) $b.ScrollToEnd() }, [Windows.Threading.DispatcherPriority]::Loaded, [object[]]@($box))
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

function Get-WtMemoCaptureEmptyTab {
    $q = $script:capture
    foreach ($t in $q.Tabs) { if (Test-WtMemoCaptureTabEmpty $t) { return $t } }
    $t = New-WtMemoCaptureTab
    $q.Tabs.Insert(0, $t)
    Update-WtMemoCaptureTabStrip
    $t
}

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

# ---- 빠른 메모: 저장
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
            $model = Get-WtMemoTagModel $text
            [void](Set-WtMemoContent $memo $title $text -Model $model)
            if ($created) { $next = @($memo) + $items } else { $next = [object[]]$items.Clone(); $next[$index] = $memo }
        }
        if ($null -ne $next) { Save-WtMemoRelatedItem $next ($memo ?? $removed) -Removed:([bool]$removed) -Model $model }
        if ($memo) { $Tab.Id = [string]$memo.id }
        $Tab.Saved = $text; $Tab.Error = ''; $Tab.Dirty = $false
        if ($null -ne $next -and $script:ui.Count) {
            $script:items = @(Get-WtMemoSorted $next)
            $script:viewStamp = Get-WtMemoViewStamp
            if ($memo) { Update-WtMemoIndexItem $memo -Model $model; if ($created) { [void](Expand-WtMemoAncestors ([string]$memo.folder)) } }
            if ($removed) { Update-WtMemoIndexItem $removed -Removed; $script:rowCache.Remove([string]$removed.id) }
            foreach ($p in $script:panes) { if ($memo -and $p.Current -and [string]$p.Current.Id -ceq [string]$memo.id -and -not $p.Dirty) { Update-WtMemoPaneContent $p } }
            Update-WtMemoTabTexts; Update-WtMemoList; Update-WtMemoToc
        }
        if ($created) {
            Add-WtUse -Page 'memo' -Key $Tab.Id -Title $memo.title -Sub '메모' -Icon 0xE70B
        }
        if ($created -or $removed) { Save-WtMemoCaptureSetting }
        $true
    } catch {
        $Tab.Error = $_.Exception.Message
        $false
    }
}

function Save-WtMemoCapture {
    $q = $script:capture
    if (-not $q) { return $true }
    $q.Timer.Stop()
    $ok = $true
    foreach ($t in @($q.Tabs)) { if (-not (Save-WtMemoCaptureTab $t)) { $ok = $false } }
    Update-WtMemoCaptureStatus
    $ok
}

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
    try { $null = Set-WtSetting -UiState 'memo.quick' $value -Deferred } catch { }   # 설정을 못 남겨도 메모 쓰기는 막지 않는다
}

function Restore-WtMemoCaptureTabs {
    $q = $script:capture
    if (-not $q -or $q.Restored) { return }
    $q.Restored = $true
    $stored = Get-WtSetting 'memo.quick'
    $list = Get-WtField $stored 'tabs'
    $ids = @(foreach ($x in @($list)) { if ($x -is [string] -and $x) { $x } })
    if ($ids.Count) {
        $items = @(); try { $items = Get-WtMemoCaptureItems } catch { }
        $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($m in $items) { $byId[[string]$m.id] = $m }
        $have = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($t in $q.Tabs) { if ($t.Id) { [void]$have.Add([string]$t.Id) } }
        foreach ($id in $ids) { if ($byId.ContainsKey($id) -and $have.Add($id)) { $q.Tabs.Add((New-WtMemoCaptureTab $id ([string]$byId[$id].body))) } }
        Update-WtMemoCaptureTabStrip
    }
    $q.SettingJson = ''
    if ($stored) {
        $same = [ordered]@{ tabs = [string[]]@(foreach ($t in $q.Tabs) { if ($t.Id) { [string]$t.Id } }); width = [int]$q.Width; height = [int]$q.Height; zoom = [int]$q.Zoom }
        $before = [ordered]@{ tabs = [string[]]$ids; width = [int](Get-WtField $stored 'width'); height = [int](Get-WtField $stored 'height'); zoom = [int](Get-WtField $stored 'zoom') }
        $now = ConvertTo-Json -InputObject $same -Compress -Depth 4
        if ($now -ceq (ConvertTo-Json -InputObject $before -Compress -Depth 4)) { $q.SettingJson = $now }
    }
}

function Sync-WtMemoCaptureTabs {
    $q = $script:capture
    if (-not $q -or -not $q.Restored -or -not $script:ui.Count) { return }
    foreach ($t in @($q.Tabs)) {
        if (-not $t.Id -or $t.Dirty -or $t.Error) { continue }
        $m = Get-WtMemoById $t.Id
        if (-not $m) { continue }   # 메모 탭에서 지웠다: 글은 그대로 두고, 다시 쓰면 새 메모가 된다
        Set-WtMemoCaptureTabBody $t ([string]$m.body)
    }
    Update-WtMemoCaptureStatus
}

function Set-WtMemoCaptureTabBody($Tab, [string]$Body) {
    $q = $script:capture
    if ($Body -ceq $Tab.Saved) { return }
    $Tab.Saved = $Body; $Tab.HasText = [bool]$Body.Trim()
    if ($Tab.Box) { $q.Loading = $true; try { $Tab.Box.Text = $Body } finally { $q.Loading = $false } }
    Update-WtMemoCaptureTabLabel $Tab $Body
}

function Set-WtMemoCaptureBody([string]$Id, [string]$Body) {
    $q = $script:capture
    if (-not $q) { return }
    foreach ($t in @($q.Tabs)) { if ([string]$t.Id -ceq $Id -and -not $t.Dirty -and -not $t.Error) { Set-WtMemoCaptureTabBody $t $Body } }
    Update-WtMemoCaptureStatus
}

# ---- 빠른 메모: 삭제 · 실행 취소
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
        Save-WtMemoRelatedItem $next $memo -Removed
        if ($script:ui.Count) {
            $script:items = $next
            $script:viewStamp = Get-WtMemoViewStamp
            Update-WtMemoIndexItem $memo -Removed
            Close-WtMemoTabsFor $id
            Update-WtMemoList
            Save-WtMemoTabs
        }
        $q.Deleted = @{ Memo = $memo; Index = $index; Tab = $at }
        $name = if ($Tab.Label) { $Tab.Label } else { '새 메모' }
        $q.UndoText.Text = "'$name"
        $q.UndoText.ToolTip = $name
        $q.UndoBar.Visibility = 'Visible'
        $q.UndoTimer.Stop(); $q.UndoTimer.Start()
        Save-WtMemoCaptureSetting
        Set-WtMemoCaptureFocus
    } catch {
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
        $list = [Collections.Generic.List[object]]::new()
        foreach ($x in $items) { $list.Add($x) }
        $list.Insert([Math]::Min([Math]::Max(0, $d.Index), $list.Count), $d.Memo)
        $next = @(Get-WtMemoSorted $list.ToArray())
        Save-WtMemoRelatedItem $next $d.Memo
        if ($script:ui.Count) {
            $script:items = $next
            $script:viewStamp = Get-WtMemoViewStamp
            Update-WtMemoIndexItem $d.Memo
            Update-WtMemoList
        }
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

# ---- 빠른 메모: 찾아 열기 (Ctrl+O)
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
            [pscustomobject]@{ Id = [string]$m.id; Title = $(if ($label) { $label } else { [string]$m.title }); Stamp = (Format-WtMemoTime ([string]$m.updated) -Short) }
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
    $q.QuickOpen = $false
    if ($tab) { Select-WtMemoCaptureTab $tab } else { Set-WtMemoCaptureFocus }
    $q.Quick.Host.Visibility = 'Collapsed'
    $q.Quick.Items = @()
}

# ---- 빠른 메모: 글자 크기 (Ctrl + + · - · 0 · 휠)
function Set-WtMemoCaptureBoxZoom($Box) {
    $q = $script:capture
    $zoom = if ($q) { [int]$q.Zoom } else { 100 }
    if ($zoom -eq 100) {
        $Box.ClearValue([Windows.Controls.Control]::FontSizeProperty)
        $Box.ClearValue([Windows.Controls.TextBlock]::LineHeightProperty)
        return
    }
    $size = $Box.TryFindResource('F.Memo.Body'); $line = $Box.TryFindResource('F.Memo.Body.LineHeight')
    if ($null -eq $size -or $null -eq $line) { return }
    $Box.FontSize = [Math]::Round([double]$size * $zoom / 100, 1)
    [Windows.Controls.TextBlock]::SetLineHeight($Box, [Math]::Round([double]$line * $zoom / 100))
}

function Set-WtMemoCaptureZoom([int]$Percent) {
    $q = $script:capture
    if (-not $q) { return }
    if ($script:captureZooms -notcontains $Percent) { $Percent = 100 }
    $q.Zoom = $Percent
    foreach ($t in $q.Tabs) { if ($t.Box) { Set-WtMemoCaptureBoxZoom $t.Box } }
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

# ---- 빠른 메모: 창
function Show-WtMemoCapture {
    [void](Get-WtStyleDictionary Editor)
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
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromSeconds(1)
    $noteTimer = [Windows.Threading.DispatcherTimer]::new()
    $noteTimer.Interval = [TimeSpan]::FromMilliseconds(1500)
    $undoTimer = [Windows.Threading.DispatcherTimer]::new()
    $undoTimer.Interval = [TimeSpan]::FromSeconds(10)
    $q = @{ Window = $w; Frame = $parts.Frame; ChromeClose = $parts.Close; Tabs = [Collections.Generic.List[hashtable]]::new(); Current = $null
        Timer = $timer; NoteTimer = $noteTimer; UndoTimer = $undoTimer; Note = ''; Fault = ''; Deleted = $null; StatusStyle = 'Capture.Status'
        Zoom = $(if ($zoom -is [ValueType] -and $script:captureZooms -contains [int]$zoom) { [int]$zoom } else { 100 })
        Width = $w.Width; Height = $w.Height; Restored = $false; SettingJson = ''; QuickOpen = $false; Loading = $false; Closing = $false }
    $script:capture = $q

    $area = & $script:captureArea
    foreach ($side in @(@('Width', 'width', $w.MinWidth, $area.Width), @('Height', 'height', $w.MinHeight, $area.Height))) {
        $value = Get-WtField $saved $side[1]
        if ($value -is [ValueType] -and [double]$value -ge $side[2]) { $w.($side[0]) = [Math]::Max($side[2], [Math]::Min([double]$value, $side[3] - 32)); $q[$side[0]] = $w.($side[0]) }
    }

    $root = [Windows.Controls.Grid]::new()
    $dock = [Windows.Controls.DockPanel]::new()

    $bar = [Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Memo.TabBar'
    $barGrid = [Windows.Controls.Grid]::new()
    foreach ($star in $false, $false, $false, $false, $true, $false) {
        $col = [Windows.Controls.ColumnDefinition]::new()
        $col.Width = if ($star) { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }
        $barGrid.ColumnDefinitions.Add($col)
    }
    $bar.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoCaptureTabFit } })
    $scrollLeft = New-WtMemoTabScrollButton $q -1
    [void]$barGrid.Children.Add($scrollLeft)
    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.HorizontalScrollBarVisibility = 'Hidden'
    $scroll.VerticalScrollBarVisibility = 'Disabled'
    $scroll.Focusable = $false
    $scroll.Add_PreviewMouseWheel({ param($s, $e) $s.ScrollToHorizontalOffset($s.HorizontalOffset - $e.Delta); $e.Handled = $true })
    $scroll.Add_ScrollChanged({ param($s, $e) if ($script:capture) { Update-WtMemoTabScrollButtons $script:capture }; $e.Handled = $true })
    $strip = [Windows.Controls.StackPanel]::new()
    Set-WtStyle $strip 'Memo.TabStrip'
    $strip.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoCaptureTabFit } })
    $scroll.Content = $strip
    [Windows.Controls.Grid]::SetColumn($scroll, 1)
    [void]$barGrid.Children.Add($scroll)
    $scrollRight = New-WtMemoTabScrollButton $q 1
    [Windows.Controls.Grid]::SetColumn($scrollRight, 2)
    [void]$barGrid.Children.Add($scrollRight)
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새 탭 (Ctrl+N)'
    Set-WtStyle $add 'Capture.Add'
    [Windows.Automation.AutomationProperties]::SetName($add, '새 탭')
    $add.Add_Click({ param($s, $e) Add-WtMemoCaptureTab })
    [Windows.Controls.Grid]::SetColumn($add, 3)
    [void]$barGrid.Children.Add($add)
    $tools = [Windows.Controls.StackPanel]::new()
    $tools.Orientation = 'Horizontal'
    $tools.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-WtMemoCaptureTabFit } })
    $status = [Windows.Controls.TextBlock]::new()
    Set-WtStyle $status 'Capture.Status'
    [void]$tools.Children.Add($status)
    $open = New-WtButton '' -Kind Icon -Icon 0xE8A7
    Set-WtStyle $open 'Capture.Tool'
    [Windows.Automation.AutomationProperties]::SetName($open, '메모 탭에서 열기')
    $open.Add_Click({ param($s, $e) Open-WtMemoCaptureInTab $null })
    [void]$tools.Children.Add($open)
    [Windows.Controls.Grid]::SetColumn($tools, 5)
    [void]$barGrid.Children.Add($tools)
    $bar.Child = $barGrid
    [Windows.Controls.DockPanel]::SetDock($bar, 'Top')
    [void]$dock.Children.Add($bar)

    $undoBar,$undoText,$undo=New-WtMemoUndoBar { Restore-WtMemoCaptureDeleted } -Capture
    [Windows.Controls.DockPanel]::SetDock($undoBar, 'Bottom')
    [void]$dock.Children.Add($undoBar)

    $boxes = [Windows.Controls.Grid]::new()
    Set-WtResource $boxes LayoutTransform 'F.BodyWidth'
    [void]$dock.Children.Add($boxes)
    [void]$root.Children.Add($dock)

    $q.Quick=New-WtMemoQuickPanel -Capture
    [void]$root.Children.Add($q.Quick.Host)
    $parts.Body.Child = $root

    $q.Bar = $bar; $q.BarGrid = $barGrid; $q.Strip = $strip; $q.Scroll = $scroll; $q.ScrollLeft = $scrollLeft; $q.ScrollRight = $scrollRight
    $q.AddTab = $add; $q.Tools = $tools; $q.Status = $status; $q.Open = $open; $q.Boxes = $boxes
    $q.UndoBar = $undoBar; $q.UndoText = $undoText; $q.Undo = $undo

    $timer.Add_Tick({ param($s, $e) $s.Stop(); [void](Save-WtMemoCapture) })
    $noteTimer.Add_Tick({ param($s, $e) $s.Stop(); if ($script:capture) { $script:capture.Note = ''; Update-WtMemoCaptureStatus } })
    $undoTimer.Add_Tick({ param($s, $e) $s.Stop(); Hide-WtMemoCaptureUndo })
    $parts.Frame.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoCaptureKey $e })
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
    [Windows.Input.FocusManager]::SetFocusedElement($w, $first.Box)
    & $script:captureShow $w
    if ($w.WindowState -eq 'Minimized') { $w.WindowState = 'Normal'; [void]$w.Activate() }
    Set-WtMemoCaptureFocus
    & $script:captureLater $w { Restore-WtMemoCaptureTabs }
    $q
}

function Set-WtMemoCaptureFront($Q) {
    $w = $Q.Window
    if (-not $w.IsVisible) { & $script:captureShow $w }
    if ($w.WindowState -eq 'Minimized') { $w.WindowState = 'Normal' }
    $w.Topmost = $false; $w.Topmost = $true
    [void]$w.Activate()
    Set-WtMemoCaptureFocus
}

function Complete-WtMemoCaptureInput {
    $q = $script:capture
    if (-not $q -or -not $q.Current -or -not $q.Current.Box) { return }
    if ($q.Current.Box.IsKeyboardFocused) { [Windows.Input.Keyboard]::ClearFocus() }
}

function Open-WtMemoCapturePrint {
    $q = $script:capture
    if (-not $q -or -not $q.Current) { return }
    $curTab = $q.Current
    Complete-WtMemoCaptureInput
    $text = [string](Get-WtMemoCaptureTabText $curTab)
    if ($text.Trim()) { [void](Save-WtMemoCapture) }
    $title = Get-WtMemoCaptureLabel $text
    if (-not $title) { $title = if ($curTab.Id) { Get-WtMemoTitle $curTab.Id } else { '빠른 메모' } }
    $tags = @(Get-WtMemoTags $text)
    $meta = ''
    if ($curTab.Id) {
        $saved = Get-WtMemoById $curTab.Id
        if ($saved -and $saved.updated) { $meta = Format-WtMemoPrintMeta ([string]$saved.updated) }
    }
    Show-WtMemoPrintModal @{
        Title   = $title
        Body    = $text
        Tags    = $tags
        Meta    = $meta
        BaseDir = (Get-WtDataRoot)
        Outline = ((Get-WtSetting 'memo.numberStyle') -ceq 'outline')
    } -Owner $q.Window
}

function Invoke-WtMemoCaptureKey($KeyArgs) {
    $q = $script:capture
    if (-not $q) { return }
    $mods = Get-WtMemoModifiers
    $ctrl = ($mods -band [Windows.Input.ModifierKeys]::Control) -ne 0
    $shift = ($mods -band [Windows.Input.ModifierKeys]::Shift) -ne 0
    if (($mods -band [Windows.Input.ModifierKeys]::Alt) -ne 0) { return }
    $key = $KeyArgs.Key
    if ($key -eq [Windows.Input.Key]::ImeProcessed) {
        if (-not $ctrl) { return }
        $key = $KeyArgs.ImeProcessedKey
    }
    $name = [string]$key
    if ($q.QuickOpen) {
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
                'V' { $done = -not $q.QuickOpen -and $q.Current.Box.IsKeyboardFocused -and (Invoke-WtMemoImagePaste $q.Current.Box) }
                'S' { [void](Save-WtMemoCapture) }
                'P' { Close-WtMemoCaptureQuick; Open-WtMemoCapturePrint }
                'N' { Add-WtMemoCaptureTab }
                'W' { Close-WtMemoCaptureQuick; if ((Close-WtMemoCaptureTab $q.Current) -and $script:capture) { Set-WtMemoCaptureFocus } }
                'O' { if ($q.QuickOpen) { Close-WtMemoCaptureQuick } else { Open-WtMemoCaptureQuick } }
                default { $done = $false }
            }
        }
    }
    if ($done) { $KeyArgs.Handled = $true }
}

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

function Open-WtMemoCaptureInTab($Tab) {
    $q = $script:capture
    if (-not $q) { return }
    if (-not $Tab) { $Tab = $q.Current }
    if (-not $Tab -or -not (Get-WtMemoCaptureTabText $Tab).Trim()) { return }
    if (-not (Close-WtMemoCapture)) { return }
    if ($Tab.Id) { & $script:captureOpenPage $Tab.Id }
}

Register-WtSettingHandler {
    param($key, $value)
    if ($key -cnotin 'ui.fontScale','ui.bodyLine' -or -not $script:capture) { return }
    [void]$script:capture.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{
            $q = $script:capture
            if (-not $q) { return }
            foreach ($t in $q.Tabs) { if ($t.Box) { Set-WtMemoCaptureBoxZoom $t.Box } }
        })
}

# ---- 도움말
$script:helpMd = $null
$script:helpRaw = $null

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
    $script:helpMd = New-WtMarkdownView -OnLink {
        param($link)
        if ($link.Kind -eq 'wiki') { Show-WtMessage '메모에서 누르면 제목이 같은 메모를 엽니다.'; return $true }
        if ($link.Kind -eq 'tag') { Show-WtMessage '메모에서 누르면 이 태그로 찾습니다.'; return $true }
        $false
    }
    $script:helpMd.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    Set-WtMarkdownText $script:helpMd $script:markdownSample
    $script:helpRaw = [Windows.Controls.TextBox]::new()
    Set-WtStyle $script:helpRaw 'Reader'
    Set-WtResource $script:helpRaw 'FontFamily' 'Font.Mono'
    $script:helpRaw.Text = $script:markdownSample
    $script:helpRaw.Visibility = 'Collapsed'
    $script:helpRaw.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    [void](Add-WtChild $col $script:helpMd)
    [void](Add-WtChild $col $script:helpRaw)
    $card.Child = $col
    $card
}

Register-WtDataWriteHandler {
    param($path, $state)
    if ($path -ine (Get-WtStorePath 'memo')) { return }
    if ($script:ui.Count) { Update-WtMemoSaveStatus }
    if ($script:capture) { Update-WtMemoCaptureStatus }
    if ($script:memoModal) { Update-WtMemoModalStatus }
}

function New-WtMemoSettingRows {
    $sizes = @(@('s', '좁게'), @('m', '보통'), @('l', '넓게'))
    foreach ($spec in @('줄 간격', 'ui.bodyLine', '메모 본문과 빠른 메모의 한 줄 높이를 바꿉니다.'),
        @('문단 간격', 'ui.paragraphGap', '메모의 편집 · 읽기 보기에서 문단 사이의 여백을 바꿉니다.'),
        @('글 폭', 'ui.bodyWidth', '본문 전체의 가로 배율입니다. 글자 모양과 간격이 함께 달라집니다.'),
        @('하위 번호', 'memo.numberStyle', '편집 · 읽기 보기의 번호 표시만 바꿉니다. 원문은 그대로입니다.')) {
        $key = $spec[1]
        $options = $sizes
        if ($key -ceq 'memo.numberStyle') { $options = @(@('plain', '1. 2. 3.'), @('outline', '1.1 1.2')) }
        $control = New-WtSegmented $options ([string](Get-WtSetting $key)) $key ({ param($value) Set-WtSetting $key $value }.GetNewClosure())
        [Windows.Automation.AutomationProperties]::SetName($control, $spec[0])
        @{ Group = '본문'; Label = $spec[0]; Control = $control; Note = $spec[2] }
    }
}

Register-WtAddon -Id 'memo' -Title '메모' -Icon 0xE70B -Group '작업' -Order 40 -WarmUp Full `
    -SettingRows { New-WtMemoSettingRows } `
    -NewView { New-WtMemoView } `
    -Refresh {
        param($view)
        $force=$script:listWaitLinks -or $script:listView -ceq 'recent' -or $script:listSort -ceq 'opened'
        Invoke-WtCachedView $script:ui 'list' -Force:$force -Refresh { Update-WtMemoView } -Dirty {
            foreach ($p in $script:panes) { if ($p.Dirty -or $p.Editor.Composing) { return $true } }
            $false
        }
    } `
    -OnOpen { param($OpenArgs) Open-WtMemoFromArgs $OpenArgs } `
    -Related @{
        Name = '메모'; Templates = @(@{ Id = 'blank'; Name = '빈 메모' }, @{ Id = 'call'; Name = '통화 메모' })
        Find = { param([string[]]$Keys) Find-WtMemoRelated $Keys }
        Pick = { param([string[]]$Exclude, [hashtable]$Options = $null) Show-WtMemoPicker $Exclude $Options }
        New = { param($Seed) New-WtMemoRelated $Seed }
        Edit = { param($Key, $New) Show-WtMemoModal ([string]$Key) ([bool]$New) }
    } `
    -ShortcutExists { param($Key) Test-WtMemoShortcut $Key } `
    -ShortcutTitle { param($Key) Get-WtMemoShortcutTitle $Key } `
    -PageKey { param($Key, $Modifiers) Invoke-WtMemoPageKey $Key $Modifiers } `
    -ImportLegacy { param($folder) Import-WtMemoLegacy $folder } `
    -FocusBack { $pane = Get-WtMemoActivePane; if ($pane -and $pane.Current) { Set-WtMemoEditorFocus $pane.Editor } } `
    -QuickCapture @{ Name = '빠른 메모'; Key = 'Ctrl + Alt + M'; Open = { [void](Show-WtMemoCapture) } } `
    -SavePending { (Save-WtMemoModal) -and (Save-WtMemoCapture) -and $(if ($script:ui.Count) { Save-WtMemoNow } else { $true }) } `
    -OnExit {
        if ($script:memoModal) { [void](Save-WtMemoModal); $script:memoModal.Closing=$true; $script:memoModal.Timer.Stop() }
        if ($script:modalFrame) { $script:modalFrame.Window.Close() }
        if ($script:pickerModal) { $script:pickerModal.Ctx.Dispose=$true; $script:pickerModal.Window.Close() }
        [void](Close-WtMemoCapture -Force)
        if ($script:ui.Count) { [void](Save-WtMemoNow); Close-WtMemoEmptyTabs }
        foreach ($timer in $script:saveTimer, $script:undoTimer, $script:indexTimer, $script:linkTimer, $script:searchTimer) { if ($timer) { $timer.Stop() } }
    } `
    -Help @('마크다운 메모를 계층 폴더 트리와 탭 · 두 칸으로 정리하고 엽니다.', 'Ctrl+E로 편집 · 원문 · 읽기를 차례로 바꿉니다.', '일정에 붙인 메모는 일정 화면에서 창으로 떠서 그 자리에서 읽고 고칩니다(저절로 저장, Esc로 닫기).', '찾기 칸에 #태그 · folder:업무/정기점검 · updated:7d 같은 조건을 쓸 수 있습니다.',
        '폴더 우클릭과 드래그 앤 드롭으로 하위 폴더와 메모를 정리하며, 폴더를 삭제해도 안의 메모는 상위 폴더(또는 미분류)로 옮겨져 보존됩니다.',
        '백틱은 한 줄 선택을 인라인 코드로, 여러 줄 선택을 코드 블록으로 감싸며 빈 짝을 넣습니다. 닫는 백틱은 건너뛰고, 빈 짝 직후 Backspace는 둘 다 지웁니다.',
        '편집기 찾기 막대에서 Alt+C는 대소문자 구분, Alt+R은 정규식을 켜고 끕니다.',
        '정규식 바꾸기: $1 · ${이름} · $$ · \1~\9(그룹) · \n(줄바꿈) · \t(탭) · \\(역슬래시).') `
    -Shortcuts @(
        @('Ctrl + N', '새로 만들기 (선택 폴더에 새 탭)', '탭 · 창'), @('Ctrl + S', '바로 저장', '탭 · 창'), @('Ctrl + P', '메모 인쇄 · PDF 저장', '탭 · 창'), @('Ctrl + O', '메모 이름으로 찾아 열기', '탭 · 창'),
        @('Ctrl + W', '탭 닫기', '탭 · 창'), @('Ctrl + Shift + T', '닫은 탭 다시 열기', '탭 · 창'), @('Ctrl + Tab / Ctrl + Shift + Tab', '다음 / 이전 탭', '탭 · 창'),
        @('Ctrl + \', '오른쪽에 나눠 열기 (나눴으면 다른 칸으로)', '탭 · 창'), @('Alt + ← / Alt + →', '뒤로 / 앞으로 (링크 · 빠른 이동으로 간 메모)', '탭 · 창'),
        @('Ctrl + 클릭 · 가운데 클릭', '목록 · 링크를 새 탭에서 열기', '탭 · 창'),
        @('→ / ← / Enter', '폴더 트리 펼치기 / 접기 / 토글', '폴더 트리'), @('F2', '선택한 폴더 이름 바꾸기', '폴더 트리'), @('끌어 놓기', '메모를 폴더 · 미분류로 옮기기, 폴더를 다른 폴더 아래로 옮기기', '폴더 트리'),
        @('Ctrl + E', '편집 → 원문 → 읽기', '보기'), @('Ctrl + /', '편집 / 원문', '보기'),
        @('Ctrl + B / Ctrl + I', '굵게 / 기울임 (다시 누르면 풀기)', '서식'), @('Alt + Shift + 5', '취소선', '서식'),
        @('Ctrl + Shift + `', '인라인 코드 (다시 누르면 풀기)', '서식'), @('Ctrl + K', '링크 만들기', '서식'),
        @('Ctrl + L', '할 일 체크박스 넣기 · 완료 / 해제', '서식'),
        @('`', '한 줄은 인라인 코드 · 여러 줄은 코드 블록 · 빈 짝 넣기 · 닫는 짝 넘기기 (빈 짝 직후 Backspace = 둘 다 삭제)', '서식'),
        @('```', '줄 맨 앞에 치면 닫는 ``` 를 자동으로', '서식'), @('[[', '메모 링크 자동 완성 (↑↓ 고르기 · Enter)', '서식'),
        @('Enter', '목록 · 할 일 · 인용 이어 쓰기 (빈 항목 · 빈 인용 줄에서 Enter = 빈 줄을 두고 끝)', '목록 · 줄'),
        @('Tab / Enter', '제목에서 본문 첫 줄로', '목록 · 줄'),
        @('Tab / Shift + Tab', '목록 항목을 하위로 넣기 / 밖으로 빼기 (자식 항목도 같이)', '목록 · 줄'),
        @('Tab → * → 공백', '하위 번호 대신 글머리표로 쓰기', '목록 · 줄'),
        @('Backspace', '항목 글 맨 앞에서: 안쪽 항목은 밖으로 빼기 · 맨 바깥 항목은 표지 지우기', '목록 · 줄'), @('Alt + ↑ / Alt + ↓', '줄 옮기기', '목록 · 줄'),
        @('Ctrl + F / Ctrl + H / F3', '찾기 / 바꾸기 / 다음 찾기', '찾기 · 바꾸기'), @('Ctrl + Shift + F', '목록 찾기 칸으로', '찾기 · 바꾸기'),
        @('Alt + C / Alt + R', '찾기 막대에서 대소문자 구분 / 정규식', '찾기 · 바꾸기'),
        @('정규식 바꾸기', '$1 · ${이름} · $$ · \1~\9(그룹) · \n(줄바꿈) · \t(탭) · \\(역슬래시)', '찾기 · 바꾸기'),
        @('Ctrl + Z / Ctrl + Y', '실행 취소 / 다시 실행', '편집 · 붙여넣기'), @('Ctrl + Shift + V', '바꾸지 않고 붙여넣기', '편집 · 붙여넣기'),
        @('Ctrl + V', '클립보드 그림은 PNG로 저장하고, 탐색기에서 복사한 그림 파일은 원본에 연결', '편집 · 붙여넣기'),
        @('붙여넣기', '글을 고르고 URL을 붙이면 링크, 파일 경로는 경로 링크로', '편집 · 붙여넣기'),
        @('끌어 놓기', '탐색기의 파일 · 폴더를 놓으면 링크', '편집 · 붙여넣기'),
        @('Ctrl + Alt + M', '어디서든 빠른 메모 창을 열고 새 탭으로 (바로 가기 키를 만든 경우, 도움말 → 정보)', '빠른 메모'),
        @('Ctrl + N / Ctrl + W', '새 탭 / 탭 닫기 (메모는 남음)', '빠른 메모'), @('Ctrl + Tab / Ctrl + Shift + Tab', '다음 / 이전 탭', '빠른 메모'),
        @('Ctrl + O', '빠른 메모 찾아 열기 (닫은 것까지)', '빠른 메모'), @('Ctrl + + / Ctrl + - / Ctrl + 0', '글자 크게 / 작게 / 원래대로 (Ctrl + 휠)', '빠른 메모'),
        @('Esc / Ctrl + Enter', '저장하고 창 닫기 (빈 탭은 메모를 만들지 않음)', '빠른 메모'), @('Ctrl + S', '바로 저장', '빠른 메모'), @('Ctrl + P', '메모 인쇄 · PDF 저장', '빠른 메모'),
        @('Ctrl + E', '보기 / 편집 바꾸기', '메모 창 (일정에서 연 메모)'), @('Esc', '저장하고 창 닫기', '메모 창 (일정에서 연 메모)'),
        @('Ctrl + S', '바로 저장', '메모 창 (일정에서 연 메모)'), @('Ctrl + P', '메모 인쇄 · PDF 저장', '메모 창 (일정에서 연 메모)'), @('Alt + ←', '앞에 보던 메모로 (메모 링크로 옮겨 갔을 때)', '메모 창 (일정에서 연 메모)')) `
    -HelpCard { New-WtMemoMarkdownHelpCard }

Export-ModuleMember -Function Get-WtMemoItems, Get-WtMemoSorted, Format-WtMemoTime, Import-WtMemoLegacy,
    New-WtMemo, Get-WtMemoTags, Set-WtMemoContent, Save-WtMemoItems,
    Find-WtMemoRelated, New-WtMemoRelated, Get-WtMemoTemplateBody
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\memo\Memo.psm1 끝 ----

# ---- addons\memo\MemoData.psm1 ----
New-Module -Name 'WorkTool.addon.memo.MemoData' -ScriptBlock {
# 메모 데이터 · 검색. 화면과 파일 I/O 없이 core/Storage.psm1의 핸들만 쓴다.
$ErrorActionPreference = 'Stop'
$script:memoInv = [Globalization.CultureInfo]::InvariantCulture
$script:memoRelativeDays = [regex]::new('^([0-9]+)d$', 'Compiled, CultureInvariant')
$script:memoDateRange = [regex]::new('\.\.', 'Compiled, CultureInvariant')

# ---- 검색식: Scope(검색 전체) + Root(칩과 공유하는 조건 트리)
$script:memoQuerySpec = @{
    Default = 'text'; Hash = 'tag'
    Fields = @('text', 'title', 'body', 'tag', 'folder', 'is', 'scope', 'updated', 'created', 'has', 'no', 'linksto')
    Globals = @('scope')
    Plain = @('updated', 'created', 'is', 'has', 'no')
    Check = {
        param([string]$Field, [string]$Value)
        switch ($Field) {
            'is' { if ($Value -ine 'pinned') { throw 'is:에는 pinned를 씁니다.' }; return 'pinned' }
            'has' { if ($Value.ToLowerInvariant() -notin 'link', 'backlink') { throw 'has:에는 link 또는 backlink를 씁니다.' }; return $Value.ToLowerInvariant() }
            'no' { if ($Value -ine 'tag') { throw 'no:에는 tag를 씁니다.' }; return 'tag' }
            'scope' {
                $scope = $Value.ToLowerInvariant()
                if ($scope -notin 'archived', 'all') { throw 'scope:에는 archived 또는 all을 씁니다.' }
                return $scope
            }
            { $_ -in 'updated', 'created' } { return ConvertFrom-WtQueryDate $Value -Relative }
        }
        $Value
    }
}

function ConvertFrom-WtMemoQuery {
    param([Parameter(Position = 0)][AllowEmptyString()][string]$Text = '')
    $parsed = ConvertFrom-WtQuery -Text $Text -Spec $script:memoQuerySpec
    if (-not $parsed.Success) { return [pscustomobject]@{ Success = $false; Scope = 'active'; Root = $null; Error = $parsed.Error } }
    $scope = if ($parsed.Globals.Contains('scope')) { [string]$parsed.Globals['scope'] } else { 'active' }
    [pscustomobject]@{ Success = $true; Scope = $scope; Root = $parsed.Root; Error = $null }
}

function ConvertTo-WtMemoQuery {
    param([Parameter(Mandatory, Position = 0)]$Query)
    if ($Query.Success -eq $false) { throw '오류가 있는 검색식은 글로 만들 수 없습니다.' }
    if ($Query.Scope -notin 'active', 'all', 'archived') { throw '모르는 검색 범위입니다.' }
    $text = ConvertTo-WtQuery $Query.Root -Spec $script:memoQuerySpec
    if ($Query.Scope -ne 'active') { $text = ("scope:$($Query.Scope) " + $text).TrimEnd() }
    $check = ConvertFrom-WtMemoQuery $text
    if (-not $check.Success) { throw $check.Error.Reason }
    $text
}

# .NET 식 트리는 아래에 적힌 배열 반복/객체 생성만 실행한다. 문자열 코드를 해석하거나 형식을 정의하지 않는다.
function New-WtMemoObjectExpression([string[]]$Names, [Linq.Expressions.Expression[]]$Values) {
    $expr = [Linq.Expressions.Expression]
    $rowVar = $expr::Variable([Management.Automation.PSObject], 'row')
    $propertiesVar = $expr::Variable([Management.Automation.PSMemberInfoCollection[Management.Automation.PSPropertyInfo]], 'properties')
    $steps = [Collections.Generic.List[Linq.Expressions.Expression]]::new()
    $constructor = [Management.Automation.PSObject].GetConstructor([type[]]@([int]))
    $steps.Add($expr::Assign($rowVar, $script:memoNewExpression.Invoke($constructor, [Linq.Expressions.Expression[]]@($expr::Constant($Names.Length)))))
    $steps.Add($expr::Assign($propertiesVar, $expr::Property($rowVar, 'Properties')))
    $noteConstructor = [Management.Automation.PSNoteProperty].GetConstructor([type[]]@([string], [object]))
    $addProperty = [Management.Automation.PSMemberInfoCollection[Management.Automation.PSPropertyInfo]].GetMethod('Add', [type[]]@([Management.Automation.PSPropertyInfo], [bool]))
    for ($property = 0; $property -lt $Names.Length; $property++) {
        $note = $script:memoNewExpression.Invoke($noteConstructor, [Linq.Expressions.Expression[]]@($expr::Constant($Names[$property]), $expr::Convert($Values[$property], [object])))
        $steps.Add($expr::Call($propertiesVar, $addProperty, [Linq.Expressions.Expression[]]@($note, $expr::Constant($true))))
    }
    $steps.Add($expr::Convert($rowVar, [object]))
    $expr::Block([Linq.Expressions.ParameterExpression[]]@($rowVar, $propertiesVar), $steps)
}

function New-WtMemoLoopExpression($Iterator, $Length, $Body) {
    $expr = [Linq.Expressions.Expression]; $finish = $expr::Label()
    $step = $expr::Block([Linq.Expressions.Expression[]]@($Body, $expr::PostIncrementAssign($Iterator), $expr::Empty()))
    $expr::Loop($expr::IfThenElse($expr::LessThan($Iterator, $Length), $step, $expr::Break($finish)), $finish)
}

function New-WtMemoArrayFactory([type]$ElementType, $Arguments, $Number, $Length, $Element) {
    $expr = [Linq.Expressions.Expression]; $arrayType = $ElementType.MakeArrayType()
    $arrayVar = $expr::Variable($arrayType, 'result')
    $body = $expr::Block([Linq.Expressions.ParameterExpression[]]@($arrayVar, $Number), [Linq.Expressions.Expression[]]@(
        $expr::Assign($arrayVar, $expr::NewArrayBounds($ElementType, [Linq.Expressions.Expression[]]@($Length))),
        (New-WtMemoLoopExpression $Number $Length ($expr::Assign($expr::ArrayAccess($arrayVar, [Linq.Expressions.Expression[]]@($Number)), $Element))), $arrayVar))
    $delegateType = [Func``2].MakeGenericType([type[]]@([object[]], $arrayType))
    $expr::Lambda($delegateType, $body, [Linq.Expressions.ParameterExpression[]]@($Arguments)).Compile()
}

function Initialize-WtMemoSearchEngine {
    if ($script:memoRowsFactory) { return }
    $expr = [Linq.Expressions.Expression]

    $numberVar = $expr::Variable([int], 'number')
    $searchInput = $expr::Parameter([object[]], 'search')
    $texts = $expr::Convert($expr::ArrayIndex($searchInput, $expr::Constant(0)), [Collections.Generic.List[string]])
    $needle = $expr::Convert($expr::ArrayIndex($searchInput, $expr::Constant(1)), [string])
    $textAt = $expr::Property($texts, 'Item', [Linq.Expressions.Expression[]]@($numberVar))
    $indexOf = [string].GetMethod('IndexOf', [type[]]@([string], [StringComparison]))
    $position = $expr::Condition($expr::Equal($textAt, $expr::Constant($null, [string])), $expr::Constant(-1),
        $expr::Call($textAt, $indexOf, [Linq.Expressions.Expression[]]@($needle, $expr::Constant([StringComparison]::Ordinal))))
    $script:memoPositionsFactory = New-WtMemoArrayFactory ([int]) $searchInput $numberVar ($expr::Property($texts, 'Count')) $position

    $maskInput = $expr::Parameter([object[]], 'input')
    $candidateColumn = $expr::Convert($expr::ArrayIndex($maskInput, $expr::Constant(0)), [bool[]])
    $candidateAt = $expr::ArrayIndex($candidateColumn, $numberVar)
    $secondArg = $expr::ArrayIndex($maskInput, $expr::Constant(1)); $thirdArg = $expr::ArrayIndex($maskInput, $expr::Constant(2))
    $boolAt = $expr::ArrayIndex($expr::Convert($secondArg, [bool[]]), $numberVar)
    $intAt = $expr::ArrayIndex($expr::Convert($secondArg, [int[]]), $numberVar)
    $dayAt = $expr::ArrayIndex($expr::Convert($secondArg, [long[]]), $numberVar)
    $tagsAt = $expr::ArrayIndex($expr::Convert($secondArg, [Collections.Generic.HashSet[string][]]), $numberVar)
    $fromValue = $expr::Convert($thirdArg, [long])
    $positiveInt = $expr::GreaterThanOrEqual($intAt, $expr::Constant(0))
    $predicates = @{
        position = $positiveInt
        text = $expr::OrElse($positiveInt, $expr::GreaterThanOrEqual($expr::ArrayIndex($expr::Convert($thirdArg, [int[]]), $numberVar), $expr::Constant(0)))
        tag = $expr::Call($tagsAt, [Collections.Generic.HashSet[string]].GetMethod('Contains'), [Linq.Expressions.Expression[]]@($expr::Convert($thirdArg, [string])))
        no = $expr::Equal($expr::Property($tagsAt, 'Count'), $expr::Constant(0))
        flag = $boolAt
        backlink = $expr::GreaterThan($intAt, $expr::Constant(0))
        folder = $expr::Call($expr::Convert($thirdArg, [Collections.Generic.HashSet[string]]), [Collections.Generic.HashSet[string]].GetMethod('Contains'), [Linq.Expressions.Expression[]]@($expr::ArrayIndex($expr::Convert($secondArg, [string[]]), $numberVar)))
        before = $expr::AndAlso($expr::GreaterThanOrEqual($dayAt, $expr::Constant(0L)), $expr::LessThan($dayAt, $fromValue))
        after = $expr::GreaterThan($dayAt, $fromValue)
        range = $expr::AndAlso($expr::GreaterThanOrEqual($dayAt, $fromValue), $expr::LessThanOrEqual($dayAt, $expr::Convert($expr::ArrayIndex($maskInput, $expr::Constant(3)), [long])))
        not = $expr::Not($boolAt)
    }
    $script:memoMaskFactories = @{}
    foreach ($name in $predicates.Keys) {
        $script:memoMaskFactories[$name] = New-WtMemoArrayFactory ([bool]) $maskInput $numberVar ($expr::ArrayLength($candidateColumn)) ($expr::AndAlso($candidateAt, $predicates[$name]))
    }
    $script:memoMaskFactories.or = New-WtMemoArrayFactory ([bool]) $maskInput $numberVar ($expr::ArrayLength($candidateColumn)) ($expr::OrElse($candidateAt, $boolAt))

    $rankArg = $expr::Parameter([object[]], 'input')
    $rankTypes = [type[]]@([string[]], [string[]], [string[]], [int[][]], [int[][]], [bool[]], [string])
    $rankColumns = @(for ($column = 0; $column -lt $rankTypes.Length; $column++) {
        $expr::Convert($expr::ArrayIndex($rankArg, $expr::Constant($column)), $rankTypes[$column])
    })
    $ranksVar = $expr::Variable([int[]], 'ranks'); $startsVar = $expr::Variable([int[]], 'starts'); $locationsVar = $expr::Variable([object[]], 'locations')
    $termVar = $expr::Variable([int], 'term'); $titleAtVar = $expr::Variable([int], 'titleAt'); $bodyAtVar = $expr::Variable([int], 'bodyAt')
    $rankVar = $expr::Variable([int], 'rank'); $bodyStartVar = $expr::Variable([int], 'bodyStart')
    $titleHitsVar = $expr::Variable([int], 'titleHits'); $matchedVar = $expr::Variable([int], 'matched')
    $hitsVar = $expr::Variable([Collections.Generic.List[object]], 'hits')
    $needleAt = $expr::ArrayIndex($rankColumns[2], $termVar)
    $termLength = $expr::Property($needleAt, 'Length'); $termCount = $expr::ArrayLength($rankColumns[2])
    $titleLocations = $expr::ArrayIndex($rankColumns[3], $termVar); $bodyLocations = $expr::ArrayIndex($rankColumns[4], $termVar)
    $titleFound = $expr::GreaterThanOrEqual($titleAtVar, $expr::Constant(0)); $bodyFound = $expr::GreaterThanOrEqual($bodyAtVar, $expr::Constant(0))
    $equalText = [string].GetMethod('Equals', [type[]]@([string], [string], [StringComparison]))
    $addHit = [Collections.Generic.List[object]].GetMethod('Add')
    $termStep = $expr::Block([Linq.Expressions.Expression[]]@(
        $expr::Assign($titleAtVar, $expr::Condition($expr::Equal($titleLocations, $expr::Constant($null, [int[]])), $expr::Constant(-1), $expr::ArrayIndex($titleLocations, $numberVar))),
        $expr::Assign($bodyAtVar, $expr::Condition($expr::Equal($bodyLocations, $expr::Constant($null, [int[]])), $expr::Constant(-1), $expr::ArrayIndex($bodyLocations, $numberVar))),
        $expr::IfThen($expr::OrElse($titleFound, $bodyFound), $expr::PostIncrementAssign($matchedVar)),
        $expr::IfThen($titleFound, $expr::Block([Linq.Expressions.Expression[]]@(
            $expr::PostIncrementAssign($titleHitsVar),
            $expr::Call($hitsVar, $addHit, [Linq.Expressions.Expression[]]@((New-WtMemoObjectExpression @('Field', 'Start', 'Length') @($expr::Constant('title'), $titleAtVar, $termLength)))),
            $expr::IfThen($expr::Call($equalText, [Linq.Expressions.Expression[]]@($expr::ArrayIndex($rankColumns[0], $numberVar), $needleAt, $expr::Constant([StringComparison]::InvariantCultureIgnoreCase))), $expr::Assign($rankVar, $expr::Constant(0)))))),
        $expr::IfThen($bodyFound, $expr::Block([Linq.Expressions.Expression[]]@(
            $expr::Call($hitsVar, $addHit, [Linq.Expressions.Expression[]]@((New-WtMemoObjectExpression @('Field', 'Start', 'Length') @($expr::Constant('body'), $bodyAtVar, $termLength)))),
            $expr::IfThen($expr::OrElse($expr::LessThan($bodyStartVar, $expr::Constant(0)), $expr::LessThan($bodyAtVar, $bodyStartVar)), $expr::Assign($bodyStartVar, $bodyAtVar)))))))
    $exactTitle = $expr::AndAlso($expr::Equal($titleHitsVar, $termCount), $expr::Call($equalText, [Linq.Expressions.Expression[]]@(
        $expr::ArrayIndex($rankColumns[1], $numberVar), $rankColumns[6], $expr::Constant([StringComparison]::OrdinalIgnoreCase))))
    $rankStep = $expr::Block([Linq.Expressions.Expression[]]@(
        $expr::Assign($rankVar, $expr::Constant(3)), $expr::Assign($bodyStartVar, $expr::Constant(-1)),
        $expr::Assign($titleHitsVar, $expr::Constant(0)), $expr::Assign($matchedVar, $expr::Constant(0)), $expr::Assign($termVar, $expr::Constant(0)),
        $expr::Assign($hitsVar, $script:memoNewExpression.Invoke([Collections.Generic.List[object]].GetConstructor([type[]]@([int])), [Linq.Expressions.Expression[]]@($expr::Multiply($termCount, $expr::Constant(2))))),
        (New-WtMemoLoopExpression $termVar $termCount $termStep),
        $expr::IfThenElse($exactTitle, $expr::Assign($rankVar, $expr::Constant(0)),
            $expr::IfThen($expr::NotEqual($rankVar, $expr::Constant(0)), $expr::Assign($rankVar, $expr::Condition(
                $expr::AndAlso($expr::GreaterThan($titleHitsVar, $expr::Constant(0)), $expr::Equal($titleHitsVar, $matchedVar)), $expr::Constant(1), $expr::Constant(2))))),
        $expr::Assign($expr::ArrayAccess($ranksVar, [Linq.Expressions.Expression[]]@($numberVar)), $rankVar),
        $expr::Assign($expr::ArrayAccess($locationsVar, [Linq.Expressions.Expression[]]@($numberVar)), $expr::Call($hitsVar, [Collections.Generic.List[object]].GetMethod('ToArray'))),
        $expr::Assign($expr::ArrayAccess($startsVar, [Linq.Expressions.Expression[]]@($numberVar)),
            $expr::Call([Math].GetMethod('Max', [type[]]@([int], [int])), [Linq.Expressions.Expression[]]@($expr::Constant(0), $expr::Subtract($bodyStartVar, $expr::Constant(24)))))))
    $rankCount = $expr::ArrayLength($rankColumns[5])
    $rankBody = $expr::Block([Linq.Expressions.ParameterExpression[]]@($ranksVar, $startsVar, $locationsVar, $numberVar, $termVar, $titleAtVar, $bodyAtVar, $rankVar, $bodyStartVar, $titleHitsVar, $matchedVar, $hitsVar), [Linq.Expressions.Expression[]]@(
        $expr::Assign($ranksVar, $expr::NewArrayBounds([int], [Linq.Expressions.Expression[]]@($rankCount))),
        $expr::Assign($startsVar, $expr::NewArrayBounds([int], [Linq.Expressions.Expression[]]@($rankCount))),
        $expr::Assign($locationsVar, $expr::NewArrayBounds([object], [Linq.Expressions.Expression[]]@($rankCount))),
        (New-WtMemoLoopExpression $numberVar $rankCount ($expr::IfThen($expr::ArrayIndex($rankColumns[5], $numberVar), $rankStep))),
        $expr::NewArrayInit([object], [Linq.Expressions.Expression[]]@($expr::Convert($ranksVar, [object]), $expr::Convert($startsVar, [object]), $expr::Convert($locationsVar, [object])))))
    $script:memoRanksFactory = $expr::Lambda([Func[object[], object[]]], $rankBody, [Linq.Expressions.ParameterExpression[]]@($rankArg)).Compile()

    $orderArg = $expr::Parameter([int[]], 'order'); $maskArg = $expr::Parameter([bool[]], 'mask'); $ranksArg = $expr::Parameter([int[]], 'ranks'); $rankedArg = $expr::Parameter([bool], 'ranked')
    $selectedVar = $expr::Variable([Collections.Generic.List[int]], 'selected'); $passVar = $expr::Variable([int], 'pass')
    $orderAt = $expr::ArrayIndex($orderArg, $numberVar)
    $selectedStep = $expr::IfThen($expr::AndAlso($expr::ArrayIndex($maskArg, $orderAt),
        $expr::OrElse($expr::Not($rankedArg), $expr::Equal($expr::ArrayIndex($ranksArg, $orderAt), $passVar))),
        $expr::Call($selectedVar, [Collections.Generic.List[int]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($orderAt)))
    $selectBody = $expr::Block([Linq.Expressions.ParameterExpression[]]@($selectedVar, $numberVar, $passVar), [Linq.Expressions.Expression[]]@(
        $expr::Assign($selectedVar, $script:memoNewExpression.Invoke([Collections.Generic.List[int]].GetConstructor([type[]]@([int])), [Linq.Expressions.Expression[]]@($expr::ArrayLength($orderArg)))),
        (New-WtMemoLoopExpression $passVar ($expr::Condition($rankedArg, $expr::Constant(4), $expr::Constant(1))) ($expr::Block([Linq.Expressions.Expression[]]@(
            $expr::Assign($numberVar, $expr::Constant(0)), (New-WtMemoLoopExpression $numberVar ($expr::ArrayLength($orderArg)) $selectedStep))))),
        $expr::Call($selectedVar, [Collections.Generic.List[int]].GetMethod('ToArray'))))
    $script:memoSelectFactory = $expr::Lambda([Func[int[], bool[], int[], bool, int[]]], $selectBody, [Linq.Expressions.ParameterExpression[]]@($orderArg, $maskArg, $ranksArg, $rankedArg)).Compile()

    $sortInput = $expr::Parameter([object[]], 'input')
    $sortTypes = [type[]]@([bool[]], [long[]], [long[]], [int[]], [int[]], [long[]], [bool], [int[]])
    $sortColumns = @(for ($column = 0; $column -lt $sortTypes.Length; $column++) {
        $expr::Convert($expr::ArrayIndex($sortInput, $expr::Constant($column)), $sortTypes[$column])
    })
    $sortSlot = $expr::ArrayIndex($sortColumns[7], $numberVar)
    $pinAt = $expr::ArrayIndex($sortColumns[0], $sortSlot); $updatedAt = $expr::ArrayIndex($sortColumns[2], $sortSlot)
    $primaryAt = $expr::ArrayIndex($sortColumns[5], $sortSlot)
    $keyType = [Tuple[long, int, long, long, int, int]]
    $sortKey = $script:memoNewExpression.Invoke($keyType.GetConstructors()[0], [Linq.Expressions.Expression[]]@(
        $expr::Condition($sortColumns[6], $expr::Negate($primaryAt), $primaryAt),
        $expr::Condition($pinAt, $expr::Constant(0), $expr::Constant(1)),
        $expr::Condition($pinAt, $expr::ArrayIndex($sortColumns[1], $sortSlot), $expr::Constant(0L)),
        $expr::Condition($expr::GreaterThanOrEqual($updatedAt, $expr::Constant(0L)), $expr::Negate($updatedAt), $expr::Constant([long]::MaxValue)),
        $expr::ArrayIndex($sortColumns[3], $sortSlot), $expr::ArrayIndex($sortColumns[4], $sortSlot)))
    $script:memoSortFactory = New-WtMemoArrayFactory $keyType $sortInput $numberVar ($expr::ArrayLength($sortColumns[7])) $sortKey

    $columnsArg = $expr::Parameter([object[]], 'columns'); $itemsArg = $expr::Parameter([int[]], 'items'); $limitArg = $expr::Parameter([int], 'limit')
    $rowsVar = $expr::Variable([object[]], 'rows'); $atVar = $expr::Variable([int], 'at'); $slotVar = $expr::Variable([int], 'slot')
    $folderVar = $expr::Variable([string[]], 'folder')
    $types = [type[]]@([string[]], [string[]], [object[]], [string[]], [int[]], [string[]], [object[]], [Collections.Generic.HashSet[string][]], [bool[]], [long[]], [bool[]], [int[]], [object[]], [object[]], [object[]], [int[]])
    $values = [Linq.Expressions.Expression[]]::new($types.Length)
    for ($column = 0; $column -lt $types.Length; $column++) {
        $values[$column] = $expr::ArrayIndex($expr::Convert($expr::ArrayIndex($columnsArg, $expr::Constant($column)), $types[$column]), $slotVar)
    }
    $bodyText = $values[3]; $start = $values[4]
    $snippetLength = $expr::Call([Math].GetMethod('Min', [type[]]@([int], [int])), [Linq.Expressions.Expression[]]@(
        $expr::Constant(80), $expr::Subtract($expr::Property($bodyText, 'Length'), $start)))
    $values[3] = $expr::Condition($expr::LessThan($atVar, $limitArg),
        $expr::Call($bodyText, [string].GetMethod('Substring', [type[]]@([int], [int])), [Linq.Expressions.Expression[]]@($start, $snippetLength)), $expr::Constant(''))
    $values[7] = $expr::Call([Linq.Enumerable].GetMethod('ToArray').MakeGenericMethod([string]), [Linq.Expressions.Expression[]]@($values[7]))
    $folderMapType = [Collections.Generic.Dictionary[string, string[]]]
    $folderMap = $expr::Convert($expr::ArrayIndex($columnsArg, $expr::Constant(6)), $folderMapType)
    $missingFolder = [string[]]::new(2); $missingFolder[1] = '폴더 없음'
    $folderStep = $expr::IfThen($expr::Not($expr::Call($folderMap, $folderMapType.GetMethod('TryGetValue'), [Linq.Expressions.Expression[]]@($values[5], $folderVar))),
        $expr::Assign($folderVar, $expr::Constant($missingFolder)))
    $values[5] = $expr::ArrayIndex($folderVar, $expr::Constant(0)); $values[6] = $expr::ArrayIndex($folderVar, $expr::Constant(1))
    $rowExpression = New-WtMemoObjectExpression @('Id', 'Title', 'Matches', 'Snippet', 'SnippetStart', 'Folder', 'FolderName', 'Tags', 'Pinned', 'PinOrder', 'Archived', 'Rank', 'Updated', 'Created', 'Opened', 'Backlinks') $values
    $rowStep = $expr::Block([Linq.Expressions.Expression[]]@(
        $expr::Assign($slotVar, $expr::ArrayIndex($itemsArg, $atVar)), $folderStep, $expr::Assign($expr::ArrayAccess($rowsVar, [Linq.Expressions.Expression[]]@($atVar)), $rowExpression)))
    $body = $expr::Block([Linq.Expressions.ParameterExpression[]]@($rowsVar, $atVar, $slotVar, $folderVar), [Linq.Expressions.Expression[]]@(
        $expr::Assign($rowsVar, $expr::NewArrayBounds([object], [Linq.Expressions.Expression[]]@($expr::ArrayLength($itemsArg)))),
        (New-WtMemoLoopExpression $atVar ($expr::ArrayLength($itemsArg)) $rowStep), $rowsVar))
    $script:memoRowsFactory = $expr::Lambda([Func[object[], int[], int, object[]]], $body, [Linq.Expressions.ParameterExpression[]]@($columnsArg, $itemsArg, $limitArg)).Compile()
}

# ---- 색인: 나란한 칸 목록. 메모 번호는 갱신/삭제 후에도 바꾸지 않는다.
function New-WtMemoStringSet { , [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }

$script:memoLinkHint = [regex]::new('[\[<]|://|www\.|mailto:|tel:', [Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant)

function Get-WtMemoLinkInfo([string]$Body, $Model = $null) {
    $outgoing = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $hasLink = $false
    if (-not $script:memoLinkHint.IsMatch($Body)) { return @{ Outgoing = $outgoing; HasLink = $false } }
    $stack = [Collections.Generic.Stack[object]]::new()
    $blocks = if ($null -ne $Model) { $Model.Blocks } else { (ConvertTo-WtMarkdownModel $Body).Blocks }
    $stack.Push($blocks)
    while ($stack.Count) {
        $nodes = $stack.Pop()
        foreach ($node in $nodes) {
            if ($null -eq $node) { continue }
            if ($node.T -eq 'link') {
                $hasLink = $true
                if ($node.Kind -eq 'wiki') {
                    $target = [string]$node.Target; $hashAt = $target.IndexOf('#', [StringComparison]::Ordinal)
                    if ($hashAt -ge 0) { $target = $target.Substring(0, $hashAt) }
                    $target = $target.Trim().ToLowerInvariant()
                    if ($target) { [void]$outgoing.Add($target) }
                }
            }
            foreach ($key in 'Inl', 'Title', 'Blocks', 'Items') { if ($node.$key -is [array]) { $stack.Push($node.$key) } }
            foreach ($cell in $node.Cells) { if ($cell) { $stack.Push($cell) } }
        }
    }
    @{ Outgoing = $outgoing; HasLink = $hasLink }
}

function Get-WtMemoIndexedTime([string]$Text) {
    $at = ConvertFrom-WtStamp $Text
    if ($null -ne $at) { return $at }
    $old = ConvertFrom-WtLegacyStamp $Text
    if ($old) { return ConvertFrom-WtStamp $old }
    $null
}

function Get-WtMemoIndexEntries($Index) {
    Initialize-WtMemoLinks $Index
    if ($Index.OrderDirty) { Update-WtMemoIndexOrder $Index }
    $c = $Index.Columns
    $entries = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    for ($n = 0; $n -lt $c.Id.Count; $n++) {
        if (-not $c.Alive[$n]) { continue }
        $entries[$c.Id[$n]] = [pscustomobject]@{
            Id = $c.Id[$n]; Title = $c.Title[$n]; Body = $c.Body[$n]; TitleLower = $c.TitleLower[$n]; BodyLower = $c.BodyLower[$n]
            Tags = $c.Tags[$n]; Folder = $c.Folder[$n]; Pinned = $c.Pinned[$n]; PinOrder = $c.PinOrder[$n]; Archived = $c.Archived[$n]
            Created = $c.Created[$n]; Updated = $c.Updated[$n]; Outgoing = $c.Outgoing[$n]; HasLink = $c.HasLink[$n]
            ChecklistCount = $c.ChecklistCount[$n]; FolderPath = $c.FolderPath[$n]; Fingerprint = $c.Fingerprint[$n]
            BacklinkCount = $c.BacklinkCount[$n]; TitleOrdinal = $c.TitleOrdinal[$n]; IdOrdinal = $c.IdOrdinal[$n]
        }
    }
    , $entries
}

function Update-WtMemoBacklinks($Index, [string]$TitleLower) {
    if (-not $Index.Titles.ContainsKey($TitleLower)) { return }
    $count = if ($Index.Titles[$TitleLower].Count -eq 1 -and $Index.LinkSources.ContainsKey($TitleLower)) { $Index.LinkSources[$TitleLower].Count } else { 0 }
    foreach ($id in $Index.Titles[$TitleLower]) { $Index.Columns.BacklinkCount[$Index.Slots[$id]] = $count }
}

function Initialize-WtMemoLinks($Index) {
    if ($Index.LinksReady) { return }
    $c = $Index.Columns
    $cache = $Index.LinkCache
    for ($n = 0; $n -lt $c.Id.Count; $n++) {
        if (-not $c.Alive[$n]) { continue }
        $body = $c.Body[$n]
        if (-not $cache.ContainsKey($body)) { $cache[$body] = Get-WtMemoLinkInfo $body }
        $info = $cache[$body]; $c.Outgoing[$n] = $info.Outgoing; $c.HasLink[$n] = $info.HasLink
        foreach ($target in $info.Outgoing) {
            if (-not $Index.LinkSources.ContainsKey($target)) { $Index.LinkSources[$target] = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
            [void]$Index.LinkSources[$target].Add($c.Id[$n])
        }
    }
    $Index.LinksReady = $true
    $cache.Clear()
    foreach ($target in $Index.LinkSources.Keys) { Update-WtMemoBacklinks $Index $target }
}

function Step-WtMemoLinks {
    param([Parameter(Mandatory)]$Index, [int]$Milliseconds = 8)
    if ($Index.LinksReady) { return $true }
    $c = $Index.Columns; $cache = $Index.LinkCache
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while ($Index.LinkCursor -lt $c.Id.Count) {
        $n = $Index.LinkCursor; $Index.LinkCursor = $n + 1
        if ($c.Alive[$n] -and -not $cache.ContainsKey($c.Body[$n])) { $cache[$c.Body[$n]] = Get-WtMemoLinkInfo $c.Body[$n] }
        if ($watch.ElapsedMilliseconds -ge $Milliseconds) { return $false }
    }
    Initialize-WtMemoLinks $Index
    $true
}

function Test-WtMemoQueryLinks($Node) {
    if ($Node.Kind -eq 'term') { return $Node.Field -in 'has', 'linksto' }
    if ($Node.Kind -eq 'not') { return Test-WtMemoQueryLinks $Node.Child }
    foreach ($child in @($Node.Children)) { if ($child -and (Test-WtMemoQueryLinks $child)) { return $true } }
    $false
}

function Update-WtMemoIndexOrder($Index) {
    $c = $Index.Columns
    $titles = [string[]]@($Index.Titles.Keys); [Array]::Sort($titles, [StringComparer]::Ordinal)
    $ids = [string[]]@($Index.Slots.Keys); [Array]::Sort($ids, [StringComparer]::Ordinal)
    $script:memoIndexOrderFactory.Invoke($titles, $ids, $Index.Slots, $c.TitleLower, $c.TitleOrdinal, $c.IdOrdinal)
    $Index.OrderDirty = $false
}

$script:checkLine = [regex]::new('(?:\A|(?<=[\r\n]))(?:[^\S\r\n]{0,3}(?<fence>`{3,}|~{3,})(?<tail>[^\r\n]*)|[^\S\r\n]*[-*+][^\S\r\n]+\[[ xX]\][^\S\r\n]+(?<item>[^\r\n]+))', 'Compiled,CultureInvariant')
function Get-WtMemoChecklistItems([string]$Body) {
    if (!$Body -or !$Body.Contains('[')) { return }
    $fence=''; $count=0
    for ($match=$script:checkLine.Match($Body); $match.Success; $match=$match.NextMatch()) {
        $marker=$match.Groups['fence'].Value
        if ($marker) {
            $tail=$match.Groups['tail'].Value
            if ($fence) {
                if ($marker[0] -eq $fence[0] -and $marker.Length -ge $fence.Length -and !$tail.Trim()) { $fence='' }
            } elseif ($marker[0] -ne '`' -or !$tail.Contains('`')) { $fence=$marker }
        } elseif (!$fence) {
            $text=$match.Groups['item'].Value.Trim()
            if ($text) { $text; if (++$count -eq 50) { break } }
        }
    }
}

function Set-WtMemoIndexFolders($Index,[object[]]$Folders) {
    $Index.Folders=@($Folders)
    $paths=$Index.FolderPaths
    $paths.Clear(); $Index.QueryPaths.Clear()
    $byId=Get-WtMemoFolderMap $Folders
    foreach ($id in $byId.Keys) {
        $parts=@(Get-WtMemoPathParts $byId $id)
        $paths[$id]=$parts -join ' › '
        $Index.QueryPaths[$id]=$parts -join '/'
    }
    $c=$Index.Columns
    foreach ($n in $Index.Slots.Values) { $c.FolderPath[$n]=[string]$paths[$c.Folder[$n]] }
}

function Set-WtMemoIndexEntry($Index, [object[]]$Memos, $Model = $null, $CachedEntries = $null) {
    $c = $Index.Columns; $slots = $Index.Slots; $titles = $Index.Titles; $sources = $Index.LinkSources
    $Index.SortOrders.Clear()
    $affected = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $bodyLowers = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
    $timeParts = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($memo in $Memos) {
        if ($null -eq $memo -or $memo -is [string] -or $memo -is [ValueType] -or $memo -is [array]) { continue }
        $id = $memo.id
        if ($id -isnot [string] -or -not $id) { continue }
        $deleted = $memo.deleted
        $isDeleted = $null -ne $deleted -and -not ($deleted -is [bool] -and -not $deleted) -and "$deleted" -ne ''
        if ($slots.ContainsKey($id)) {
            $n = $slots[$id]; $oldTitle = $c.TitleLower[$n]; $oldBody = $c.Body[$n]
            [void]$affected.Add($oldTitle)
            [void]$titles[$oldTitle].Remove($id)
            if (-not $titles[$oldTitle].Count) { [void]$titles.Remove($oldTitle) }
            if ($Index.LinksReady) {
                foreach ($target in $c.Outgoing[$n]) {
                    [void]$affected.Add($target); [void]$sources[$target].Remove($id)
                    if (-not $sources[$target].Count) { [void]$sources.Remove($target) }
                }
            }
            if ($isDeleted) {
                $c.ChecklistCount[$n]=0; $c.HasChecklist[$n]=$false; $c.FolderPath[$n]=$c.Fingerprint[$n]=''
                $c.Alive[$n] = $false; [void]$slots.Remove($id); $Index.OrderDirty = $true
                continue
            }
        } else {
            if ($isDeleted) { continue }
            if ($Index.NextSlot -eq $c.Id.Count) {
                foreach ($name in 'Id', 'Title', 'Body', 'TitleLower', 'BodyLower', 'Folder', 'FolderPath', 'Fingerprint') { $c[$name].AddRange([string[]]::new($Memos.Count)) }
                foreach ($name in 'Pinned', 'Archived', 'Alive', 'HasLink', 'HasChecklist') { $c[$name].AddRange([bool[]]::new($Memos.Count)) }
                foreach ($name in 'PinOrder', 'CreatedTicks', 'UpdatedTicks', 'CreatedDay', 'UpdatedDay') { $c[$name].AddRange([long[]]::new($Memos.Count)) }
                foreach ($name in 'BacklinkCount', 'TitleOrdinal', 'IdOrdinal', 'ChecklistCount') { $c[$name].AddRange([int[]]::new($Memos.Count)) }
                foreach ($name in 'Created', 'Updated', 'Outgoing', 'Tags') { $c[$name].AddRange([object[]]::new($Memos.Count)) }
            }
            $n = $Index.NextSlot; $Index.NextSlot++; $slots[$id] = $n; $oldTitle = $null; $oldBody = $null
            $Index.OrderDirty = $true
        }
        $title = [string]$memo.title; $body = [string]$memo.body; $titleLower = $title.ToLowerInvariant()
        $c.Id[$n] = $id; $c.Title[$n] = $title; $c.Body[$n] = $body
        $bodyLower = $null
        if (-not $bodyLowers.TryGetValue($body, [ref]$bodyLower)) {
            $bodyLower = $body.ToLowerInvariant()
            if ([string]::Equals($body, $bodyLower, [StringComparison]::Ordinal)) { $bodyLower = $body }
            $bodyLowers.Add($body, $bodyLower)
        }
        $c.TitleLower[$n] = $titleLower; $c.BodyLower[$n] = $bodyLower
        $tags = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($tag in $memo.tags) { if ($tag -is [string]) { [void]$tags.Add($tag.ToLowerInvariant()) } }
        $c.Tags[$n] = $tags; $c.Folder[$n] = [string]$memo.folder; $c.Pinned[$n] = ($memo.pinned -eq $true)
        $c.FolderPath[$n] = [string]$Index.FolderPaths[$c.Folder[$n]]
        if (![string]::Equals($oldBody,$body,[StringComparison]::Ordinal) -or !$c.Fingerprint[$n]) {
            $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($body)))
            $c.Fingerprint[$n] = $hash
            $entry = if ($CachedEntries) { $CachedEntries[$id] }
            $c.ChecklistCount[$n] = if ($entry -and $entry.Fingerprint -ceq $hash -and
                ($entry.ChecklistCount -is [long] -or $entry.ChecklistCount -is [int]) -and $entry.ChecklistCount -ge 0 -and $entry.ChecklistCount -le 50) {
                $entry.ChecklistCount
            } elseif ($body.Contains('[')) { @(Get-WtMemoChecklistItems $body).Count } else { 0 }
            $c.HasChecklist[$n] = $c.ChecklistCount[$n] -gt 0
        }
        $c.Archived[$n] = ($memo.archived -eq $true); $c.Alive[$n] = $true
        $order = $memo.pinOrder
        if ($order -isnot [long] -and $order -isnot [int] -and $null -ne $order) { $order = ConvertFrom-WtWhole $order ([long]::MinValue) ([long]::MaxValue) }
        $c.PinOrder[$n] = if ($null -eq $order) { [long]::MaxValue } else { [long]$order }
        foreach ($name in 'Created', 'Updated') {
            $text = [string]$memo.$name
            if (-not $timeParts.ContainsKey($text)) {
                if (-not $Index.TimeCache.ContainsKey($text)) {
                    $stamp = [DateTimeOffset]::MinValue
                    $valid = [DateTimeOffset]::TryParseExact($text, "yyyy-MM-dd'T'HH:mm:sszzz", $script:memoInv, [Globalization.DateTimeStyles]::None, [ref]$stamp)
                    $Index.TimeCache[$text] = if ($valid) { $stamp } elseif ($text) { Get-WtMemoIndexedTime $text } else { $null }
                }
                $stamp = $Index.TimeCache[$text]
                $timeParts[$text] = if ($null -eq $stamp) { [object[]]@($null, -1L, -1L) } else { [object[]]@($stamp, $stamp.UtcTicks, $stamp.LocalDateTime.Date.Ticks) }
            }
            $parts = $timeParts[$text]; $c[$name][$n] = $parts[0]
            $c[$name + 'Ticks'][$n] = $parts[1]; $c[$name + 'Day'][$n] = $parts[2]
        }
        if (-not $titles.ContainsKey($titleLower)) { $titles[$titleLower] = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
        [void]$titles[$titleLower].Add($id); [void]$affected.Add($titleLower)
        if ($null -eq $oldTitle -or -not [string]::Equals($oldTitle, $titleLower, [StringComparison]::Ordinal)) { $Index.OrderDirty = $true }
        if ($Index.LinksReady) {
            if ($null -eq $c.Outgoing[$n] -or -not [string]::Equals($oldBody, $body, [StringComparison]::Ordinal)) {
                $entryModel = if ($Memos.Count -eq 1) { $Model } else { $null }
                $info = Get-WtMemoLinkInfo $body $entryModel; $c.Outgoing[$n] = $info.Outgoing; $c.HasLink[$n] = $info.HasLink
            }
            foreach ($target in $c.Outgoing[$n]) {
                [void]$affected.Add($target)
                if (-not $sources.ContainsKey($target)) { $sources[$target] = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
                [void]$sources[$target].Add($id)
            }
        }
    }
    if ($Index.LinksReady) { foreach ($target in $affected) { Update-WtMemoBacklinks $Index $target } }
}

function New-WtMemoIndex {
    param([Parameter(Position = 0)][AllowEmptyCollection()][object[]]$Memos = @(), [object[]]$Folders, $Cache = $null)
    if (-not $PSBoundParameters.ContainsKey('Folders')) { $Folders = @(Get-WtMemoDefaultFolders) }
    $c = @{}
    foreach ($name in 'Id', 'Title', 'Body', 'TitleLower', 'BodyLower', 'Folder', 'FolderPath', 'Fingerprint') { $c[$name] = [Collections.Generic.List[string]]::new($Memos.Count) }
    foreach ($name in 'Pinned', 'Archived', 'Alive', 'HasLink', 'HasChecklist') { $c[$name] = [Collections.Generic.List[bool]]::new($Memos.Count) }
    foreach ($name in 'PinOrder', 'CreatedTicks', 'UpdatedTicks', 'CreatedDay', 'UpdatedDay') { $c[$name] = [Collections.Generic.List[long]]::new($Memos.Count) }
    foreach ($name in 'BacklinkCount', 'TitleOrdinal', 'IdOrdinal', 'ChecklistCount') { $c[$name] = [Collections.Generic.List[int]]::new($Memos.Count) }
    foreach ($name in 'Created', 'Updated', 'Outgoing', 'Tags') { $c[$name] = [Collections.Generic.List[object]]::new($Memos.Count) }
    $index = [pscustomobject]@{
        Columns = $c; Slots = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
        Titles = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        LinkSources = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        FolderPaths = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
        QueryPaths = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
        Folders = @($Folders); LinksReady = $false; OrderDirty = $true; NextSlot = 0
        LinkCache = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal); LinkCursor = 0
        SortOrders = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        TimeCache = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    }
    Set-WtMemoIndexProperties $index
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $unique = [Collections.Generic.List[object]]::new($Memos.Count)
    foreach ($memo in $Memos) {
        $id = if ($memo -is [Collections.IDictionary]) { $memo['id'] } elseif ($memo -is [pscustomobject]) { $memo.id } elseif ($null -ne $memo) { $memo.PSObject.Properties['id'].Value } else { $null }
        if ($id -is [string] -and $seen.Add($id)) { $unique.Add($memo) }
    }
    Set-WtMemoIndexFolders $index $Folders
    $entries = if ($Cache.Version -eq 2 -and $Cache.Entries -is [Collections.IDictionary]) { $Cache.Entries }
    Set-WtMemoIndexEntry $index $unique.ToArray() -CachedEntries $entries
    Update-WtMemoIndexOrder $index
    $index
}

function Set-WtMemoIndexProperties($Index) {
    $Index.PSObject.Properties.Remove('Entries')
    $Index.PSObject.Properties.Add([Management.Automation.PSScriptProperty]::new('Entries', { Get-WtMemoIndexEntries $this }))
}

function Update-WtMemoIndex {
    [CmdletBinding(DefaultParameterSetName = 'memo')]
    param([Parameter(Mandatory)]$Index, [Parameter(Mandatory, ParameterSetName = 'memo')]$Memo,
        [Parameter(Mandatory, ParameterSetName = 'remove')][string]$Remove,
        [Parameter(ParameterSetName = 'memo')]$Model = $null)
    if ($PSCmdlet.ParameterSetName -eq 'remove') {
        if (-not $Index.Slots.ContainsKey($Remove)) { return }
        Set-WtMemoIndexEntry $Index @([pscustomobject]@{ id = $Remove; deleted = $true })
    } else {
        $rawId = Get-WtField $Memo 'id'
        if ($rawId -isnot [string]) {
            $id = [string]$rawId
            if ($Index.Slots.ContainsKey($id)) { Set-WtMemoIndexEntry $Index @([pscustomobject]@{ id = $id; deleted = $true }) }
            return
        }
        Set-WtMemoIndexEntry $Index @($Memo) $Model
    }
}

function Get-WtMemoQueryTerms($Node, [switch]$Negated) {
    if ($Node.Kind -eq 'term') { if (-not $Negated) { $Node }; return }
    if ($Node.Kind -eq 'not') { Get-WtMemoQueryTerms $Node.Child -Negated:(-not $Negated); return }
    foreach ($child in @($Node.Children)) { if ($child) { Get-WtMemoQueryTerms $child -Negated:$Negated } }
}

function Get-WtMemoTextPositions($Index, [string]$Field, [string]$Needle, $Positions) {
    $key = $Field + ':' + $Needle
    if ($Positions.ContainsKey($key)) { return , $Positions[$key] }
    $found = $script:memoPositionsFactory.Invoke([object[]]@($Index.Columns[$Field + 'Lower'], $Needle))
    $Positions[$key] = $found
    , $found
}

function Get-WtMemoMatchSet($Index, $Node, [datetime]$Today, [bool[]]$Candidate, $Positions) {
    $c = $Index.Columns; $count = $c.Id.Count
    $mask = [bool[]]::new($count)
    switch ($Node.Kind) {
        'all' { return , $Candidate.Clone() }
        'not' {
            $part = Get-WtMemoMatchSet $Index $Node.Child $Today $Candidate $Positions
            return , $script:memoMaskFactories.not.Invoke([object[]]@($Candidate, $part))
        }
        'and' {
            $mask = $Candidate.Clone()
            foreach ($pass in 0, 1) {
                foreach ($child in $Node.Children) {
                    $cheap = $child.Kind -eq 'term' -and $child.Field -in 'folder', 'is', 'tag', 'no', 'created', 'updated'
                    if (($pass -eq 0) -ne $cheap) { continue }
                    $mask = Get-WtMemoMatchSet $Index $child $Today $mask $Positions
                }
            }
            return , $mask
        }
        'or' {
            foreach ($child in $Node.Children) {
                $part = Get-WtMemoMatchSet $Index $child $Today $Candidate $Positions
                $mask = $script:memoMaskFactories.or.Invoke([object[]]@($mask, $part))
            }
            return , $mask
        }
    }
    $value = ([string]$Node.Value).ToLowerInvariant(); $field = [string]$Node.Field
    switch ($field) {
        'text' {
            [int[]]$titleAt = Get-WtMemoTextPositions $Index 'title' $value $Positions
            [int[]]$bodyAt = Get-WtMemoTextPositions $Index 'body' $value $Positions
            $mask = $script:memoMaskFactories.text.Invoke([object[]]@($Candidate, $titleAt, $bodyAt))
        }
        'title' {
            [int[]]$titleAt = Get-WtMemoTextPositions $Index 'title' $value $Positions
            $mask = $script:memoMaskFactories.position.Invoke([object[]]@($Candidate, $titleAt))
        }
        'body' {
            [int[]]$bodyAt = Get-WtMemoTextPositions $Index 'body' $value $Positions
            $mask = $script:memoMaskFactories.position.Invoke([object[]]@($Candidate, $bodyAt))
        }
        'tag' {
            [Collections.Generic.HashSet[string][]]$tags = $c.Tags.ToArray()
            $mask = $script:memoMaskFactories.tag.Invoke([object[]]@($Candidate, $tags, $value))
        }
        'no' {
            [Collections.Generic.HashSet[string][]]$tags = $c.Tags.ToArray()
            $mask = $script:memoMaskFactories.no.Invoke([object[]]@($Candidate, $tags))
        }
        'is' {
            [bool[]]$pins = $c.Pinned.ToArray()
            $mask = $script:memoMaskFactories.flag.Invoke([object[]]@($Candidate, $pins))
        }
        'folder' {
            $folderIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            $rawFolder = [string]$Node.Value
            $normPath = $rawFolder.Trim('/')
            $usePath = $rawFolder.Contains('/')
            foreach ($folder in $Index.Folders) {
                $fid = [string]$folder.id
                $matched = [string]::Equals($fid, $rawFolder, [StringComparison]::Ordinal) -or
                    [string]::Equals([string]$folder.name, $value, [StringComparison]::OrdinalIgnoreCase)
                if (-not $matched -and $usePath) {
                    $pathText = $Index.QueryPaths[$fid]
                    $matched = [string]::Equals($pathText, $normPath, [StringComparison]::OrdinalIgnoreCase)
                }
                if ($matched) {
                    $desc = Get-WtMemoFolderDescendants -Folders $Index.Folders -FolderId $fid
                    $folderIds.UnionWith($desc)
                }
            }
            [string[]]$folders = $c.Folder.ToArray()
            $mask = $script:memoMaskFactories.folder.Invoke([object[]]@($Candidate, $folders, $folderIds))
        }
        'has' {
            Initialize-WtMemoLinks $Index
            if ($value -eq 'link') {
                [bool[]]$links = $c.HasLink.ToArray()
                $mask = $script:memoMaskFactories.flag.Invoke([object[]]@($Candidate, $links))
            } else {
                [int[]]$backlinks = $c.BacklinkCount.ToArray()
                $mask = $script:memoMaskFactories.backlink.Invoke([object[]]@($Candidate, $backlinks))
            }
        }
        'linksto' {
            Initialize-WtMemoLinks $Index
            $targetTitle = $value
            if ($Index.Slots.ContainsKey([string]$Node.Value)) { $targetTitle = $c.TitleLower[$Index.Slots[[string]$Node.Value]] }
            if ($Index.Titles.ContainsKey($targetTitle)) {
                if ($Index.Titles[$targetTitle].Count -gt 1) { throw [ArgumentException]::new("같은 제목이 여럿입니다. 메모 id로 대상을 골라 주세요: $($Node.Value)") }
                if ($Index.LinkSources.ContainsKey($targetTitle)) {
                    foreach ($id in $Index.LinkSources[$targetTitle]) { $n = $Index.Slots[$id]; $mask[$n] = $Candidate[$n] }
                }
            }
        }
        { $_ -in 'updated', 'created' } {
            $from = $null; $to = $null; $compare = ''
            $relative = $script:memoRelativeDays.Match($value)
            if ($relative.Success) { $from = $Today.AddDays(1 - [int]$relative.Groups[1].Value); $to = $Today }
            elseif ($value.StartsWith('<') -or $value.StartsWith('>')) { $compare = $value.Substring(0, 1); $from = ConvertFrom-WtDateText $value.Substring(1) }
            else {
                $parts = $script:memoDateRange.Split($value); $from = ConvertFrom-WtDateText $parts[0]
                $to = if ($parts.Count -eq 2) { ConvertFrom-WtDateText $parts[1] } else { $from }
            }
            $fromTicks = $from.Ticks; $toTicks = if ($null -ne $to) { $to.Ticks } else { 0L }
            [long[]]$days = if ($field -eq 'updated') { $c.UpdatedDay.ToArray() } else { $c.CreatedDay.ToArray() }
            if ($compare -eq '<') {
                $mask = $script:memoMaskFactories.before.Invoke([object[]]@($Candidate, $days, $fromTicks))
            } elseif ($compare -eq '>') {
                $mask = $script:memoMaskFactories.after.Invoke([object[]]@($Candidate, $days, $fromTicks))
            } else {
                $mask = $script:memoMaskFactories.range.Invoke([object[]]@($Candidate, $days, $fromTicks, $toTicks))
            }
        }
    }
    , $mask
}

function Get-WtMemoOpenedMap($State, $Index) {
    $map = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    if ($null -eq $State) { return , $map }
    $isMap = $State -is [Collections.IDictionary]
    $hasItems = $isMap -and (@($State.Keys) -ccontains 'items') -and $State['items'] -is [array]
    $items = if ($hasItems) { $State['items'] } elseif ($State.PSObject.Properties['Items']) { $State.Items } else { $State }
    if ($isMap -and -not $hasItems) {
        foreach ($key in $State.Keys) { if ($Index.Slots.ContainsKey([string]$key)) { $map[[string]$key] = $State[$key] } }
    } else {
        foreach ($item in @($items)) { if ($item.id -and $Index.Slots.ContainsKey([string]$item.id) -and -not $map.ContainsKey([string]$item.id)) { $map[[string]$item.id] = $item.opened } }
    }
    , $map
}

function Get-WtMemoSortOrder($Index, [string]$Sort, [string]$Dir, [long[]]$OpenedTicks) {
    $key = $Sort + '/' + $Dir
    if ($Sort -ne 'opened' -and $Index.SortOrders.ContainsKey($key)) { return , $Index.SortOrders[$key] }
    $c = $Index.Columns
    [bool[]]$alive = $c.Alive.ToArray()
    $allSlots = [Linq.Enumerable]::ToArray[int]([Linq.Enumerable]::Range(0, $alive.Length))
    $items = $script:memoSelectFactory.Invoke($allSlots, $alive, [int[]]::new(0), $false)
    [long[]]$primaryValues = $null
    switch ($Sort) {
        'title' { $primaryValues = $c.TitleOrdinal.ToArray() }
        'backlinks' { $primaryValues = $c.BacklinkCount.ToArray() }
        'updated' { $primaryValues = $c.UpdatedTicks.ToArray() }
        'created' { $primaryValues = $c.CreatedTicks.ToArray() }
        'opened' { $primaryValues = $OpenedTicks }
        default { $primaryValues = [long[]]::new($alive.Length) }
    }
    $sortColumns = [object[]]@($c.Pinned.ToArray(), $c.PinOrder.ToArray(), $c.UpdatedTicks.ToArray(),
        $c.TitleOrdinal.ToArray(), $c.IdOrdinal.ToArray(), $primaryValues, ($Dir -eq 'desc'), $items)
    $keys = $script:memoSortFactory.Invoke($sortColumns)
    if ($items.Length -gt 1) { [Array]::Sort($keys, $items) }
    if ($Sort -ne 'opened') { $Index.SortOrders[$key] = $items }
    , $items
}

function Get-WtMemoOrderPage([int[]]$Order, [int]$Skip, [int]$Take) {
    $count = [Math]::Max(0, [Math]::Min($Take, $Order.Length - $Skip))
    $page = [int[]]::new($count)
    if ($count) { [Array]::Copy($Order, $Skip, $page, 0, $count) }
    , $page
}

function Get-WtMemoResultRows {
    param([Parameter(Mandatory)]$Result, [int]$Skip = 0, [int]$First = 40)
    $script:memoRowsFactory.Invoke($Result.Columns, (Get-WtMemoOrderPage $Result.Order $Skip $First), [int]::MaxValue)
}

function Add-WtMemoIndexEntries {
    param([Parameter(Mandatory)]$Index, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Memos)
    Set-WtMemoIndexEntry $Index $Memos
    $Index.OrderDirty = $true
}

function Find-WtMemo {
    param([Parameter(Mandatory)]$Index, $Query = '', [ValidateSet('updated', 'created', 'title', 'opened', 'backlinks')][string]$Sort,
        [ValidateSet('asc', 'desc')][string]$Dir, [ValidateSet('normal', 'pinned', 'recent', 'archived', 'all', '일반', '고정', '최근 열기', '보관', '모두')][string]$View = 'normal', $OpenedMap,
        [ValidateRange(0, [int]::MaxValue)][int]$SnippetLimit = 200, [ValidateRange(0, [int]::MaxValue)][int]$First = [int]::MaxValue,
        [switch]$SkipBacklinks, [switch]$ChecklistOnly)
    Initialize-WtMemoSearchEngine
    $tree = if ($Query -is [string]) { ConvertFrom-WtMemoQuery $Query } else { $Query }
    if ($tree.Success -eq $false) { return [pscustomobject]@{ Success = $false; Items = @(); Count = 0; Error = $tree.Error } }
    try {
        if ($Query -isnot [string]) { $tree = ConvertFrom-WtMemoQuery (ConvertTo-WtMemoQuery $tree) }
        $scope = $tree.Scope
        if ($scope -eq 'active') {
            if ($View -in 'archived', '보관') { $scope = 'archived' } elseif ($View -in 'all', '모두') { $scope = 'all' }
        }
        $c = $Index.Columns; $count = $c.Id.Count
        $opened = Get-WtMemoOpenedMap $OpenedMap $Index
        [bool[]]$pins = $c.Pinned.ToArray(); [bool[]]$archives = $c.Archived.ToArray(); [bool[]]$alive = $c.Alive.ToArray(); [string[]]$ids = $c.Id.ToArray()
        $pinnedOnly = $View -in 'pinned', '고정'; $recentOnly = $View -in 'recent', '최근 열기'
        if ($scope -eq 'active') { $candidate = $script:memoMaskFactories.not.Invoke([object[]]@($alive, $archives)) }
        elseif ($scope -eq 'archived') { $candidate = $script:memoMaskFactories.flag.Invoke([object[]]@($alive, $archives)) }
        else { $candidate = [bool[]]$alive.Clone() }
        if ($ChecklistOnly) { $candidate = $script:memoMaskFactories.flag.Invoke([object[]]@($candidate, $c.HasChecklist.ToArray())) }
        if ($pinnedOnly) { $candidate = $script:memoMaskFactories.flag.Invoke([object[]]@($candidate, $pins)) }
        if ($recentOnly) {
            $recent = [bool[]]::new($count)
            foreach ($id in $opened.Keys) { $recent[$Index.Slots[$id]] = $true }
            $candidate = $script:memoMaskFactories.flag.Invoke([object[]]@($candidate, $recent))
        }
        $positions = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        $mask = Get-WtMemoMatchSet $Index $tree.Root ([datetime]::Today) $candidate $positions
        if ($Index.OrderDirty) { Update-WtMemoIndexOrder $Index }
        if (-not $SkipBacklinks -or $Sort -ceq 'backlinks') { Initialize-WtMemoLinks $Index }
        $needles = [Collections.Generic.List[string]]::new(); $termFields = [Collections.Generic.List[string]]::new(); $words = [Collections.Generic.List[string]]::new()
        foreach ($term in (Get-WtMemoQueryTerms $tree.Root)) {
            if ($term.Field -in 'text', 'title', 'body') {
                $needles.Add(([string]$term.Value).ToLowerInvariant()); $words.Add([string]$term.Value); $termFields.Add([string]$term.Field)
            }
        }
        $joined = [string]::Join(' ', $words); $termCount = $needles.Count
        if (-not $Sort -and $recentOnly) { $Sort = 'opened' }
        if ($Sort -and -not $Dir) { $Dir = if ($Sort -eq 'title') { 'asc' } else { 'desc' } }
        $openedTimes = [object[]]::new($count); $openedTicks = [long[]]::new($count)
        [Array]::Fill[long]($openedTicks, -1L)
        foreach ($id in $opened.Keys) {
            $text = [string]$opened[$id]
            if (-not $Index.TimeCache.ContainsKey($text)) {
                $at = [DateTimeOffset]::MinValue
                $valid = [DateTimeOffset]::TryParseExact($text, "yyyy-MM-dd'T'HH:mm:sszzz", $script:memoInv, [Globalization.DateTimeStyles]::None, [ref]$at)
                $Index.TimeCache[$text] = if ($valid) { $at } else { Get-WtMemoIndexedTime $text }
            }
            $stamp = $Index.TimeCache[$text]; $n = $Index.Slots[$id]; $openedTimes[$n] = $stamp
            if ($null -ne $stamp) { $openedTicks[$n] = $stamp.UtcTicks }
        }
        $baseOrder = Get-WtMemoSortOrder $Index $Sort $Dir $openedTicks
        $titleText = $c.Title.ToArray()
        if ($termCount) {
            [string[]]$needleArray = $needles.ToArray(); [string[]]$fieldArray = $termFields.ToArray()
            $titlePositions = [int[][]]::new($termCount); $bodyPositions = [int[][]]::new($termCount)
            for ($t = 0; $t -lt $termCount; $t++) {
                if ($fieldArray[$t] -ne 'body') { $titlePositions[$t] = Get-WtMemoTextPositions $Index 'title' $needleArray[$t] $positions }
                if ($fieldArray[$t] -ne 'title') { $bodyPositions[$t] = Get-WtMemoTextPositions $Index 'body' $needleArray[$t] $positions }
            }
            $rankColumns = [object[]]@($c.TitleLower.ToArray(), $titleText, $needleArray, $titlePositions, $bodyPositions, $mask, $joined)
            $rankResult = $script:memoRanksFactory.Invoke($rankColumns)
            $ranks = $rankResult[0]; $starts = $rankResult[1]; $locations = $rankResult[2]
        } else {
            $ranks = [int[]]::new($count); $starts = [int[]]::new($count); $locations = [object[]]::new($count)
            [Array]::Fill[int]($ranks, 3); [Array]::Fill[object]($locations, [object[]]::new(0))
        }
        $items = $script:memoSelectFactory.Invoke($baseOrder, $mask, $ranks, ($termCount -gt 0 -and -not $Sort)); $length = $items.Length
        $folderMap = [Collections.Generic.Dictionary[string, string[]]]::new([StringComparer]::Ordinal)
        foreach ($folder in $Index.Folders) {
            if (-not $folderMap.ContainsKey([string]$folder.id)) {
                $folderValue = [string[]]::new(2); $folderValue[1] = '폴더 없음'
                if ($folder) { $folderValue[0] = [string]$folder.id; $folderValue[1] = [string]$folder.name }
                $folderMap[[string]$folder.id] = $folderValue
            }
        }
        $rowColumns = [object[]]@($ids, $titleText, $locations, $c.Body.ToArray(), $starts, $c.Folder.ToArray(), $folderMap,
            [Collections.Generic.HashSet[string][]]$c.Tags.ToArray(), $pins, $c.PinOrder.ToArray(), $archives, $ranks, $c.Updated.ToArray(), $c.Created.ToArray(), $openedTimes, $c.BacklinkCount.ToArray())
        $page = $items   # if 식으로 받으면 빈 배열이 $null로 풀린다
        if ($First -lt $length) { $page = Get-WtMemoOrderPage $items 0 $First }
        $rows = $script:memoRowsFactory.Invoke($rowColumns, $page, $SnippetLimit)
        [pscustomobject]@{ Success = $true; Items = $rows; Count = $length; Error = $null; Order = $items; Columns = $rowColumns }
    } catch {
        [pscustomobject]@{ Success = $false; Items = @(); Count = 0; Error = [pscustomobject]@{ Position = 0; Length = 0; Reason = $_.Exception.Message } }
    }
}

# ---- 저장: 공통 핸들 · 깊은 복사 · 모르는 칸/키/깨진 줄 보존
function Open-WtMemoStore { Open-WtStore -Name 'memo' -Schema 1 }

function Get-WtMemoDeleted($Store) {
    @(foreach ($i in $script:memoDeletedSlotsFactory.Invoke($Store.Items)) { if ("$($Store.Items[$i].title)$($Store.Items[$i].body)".Trim()) { $Store.Items[$i] } }) |
        Sort-Object deleted -Descending | Select-Object -First 10
}

function Save-WtMemoStoreItems($Store, [object[]]$Items, [hashtable]$Extra) {
    if ($Store.Name -cne 'memo') { throw '메모 저장소 핸들이 아닙니다.' }
    $compact = $Items.Clone()
    $slots = $script:memoDeletedSlotsFactory.Invoke($Items)
    if ($slots.Length) {
        $deleted = [object[]]::new($slots.Length)
        for ($i = 0; $i -lt $slots.Length; $i++) { $deleted[$i] = $Items[$slots[$i]] }
        $packed = @(Compress-WtDeletedItems $deleted)
        for ($i = 0; $i -lt $slots.Length; $i++) { $compact[$slots[$i]] = $packed[$i] }
    }
    Save-WtStore $Store $compact -Extra $Extra -Background
}

function Get-WtMemoDataStamp($At) {
    $when = if ($null -eq $At) { [DateTimeOffset]::Now } else { [DateTimeOffset]$At }
    Get-WtStamp ($when.ToOffset([timespan]::FromHours(9)))
}

function Get-WtMemoDefaultFolders {
    $names = '업무', '절차', '장애', '개인'; $ids = 'work', 'procedure', 'incident', 'personal'
    for ($i = 0; $i -lt 4; $i++) { [pscustomobject]@{ id = $ids[$i]; name = $names[$i]; order = ($i + 1) * 10; created = $null } }
}

function Get-WtMemoFolderParentId($Folder) {
    $parent = Get-WtField $Folder 'parentId'
    if ($parent -is [string] -and $parent) { $parent } else { $null }
}

function Get-WtMemoFolderPath {
    param([AllowEmptyCollection()][object[]]$Folders = @(), [AllowNull()][string]$FolderId)
    if ($FolderId) { Get-WtMemoPathParts (Get-WtMemoFolderMap $Folders) $FolderId }
}

function Get-WtMemoFolderMap([object[]]$Folders) {
    $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($entry in @($Folders)) {
        if ($null -eq $entry) { continue }
        $id = [string](Get-WtField $entry 'id')
        if ($id -and -not $byId.ContainsKey($id)) { $byId[$id] = $entry }
    }
    $byId
}

function Get-WtMemoPathParts($ById,[string]$FolderId) {
    $names = [Collections.Generic.List[string]]::new()
    $visited = New-WtMemoStringSet
    $cur = $FolderId
    while ($cur -and $ById.ContainsKey($cur) -and $visited.Add($cur)) {
        $entry = $ById[$cur]
        $names.Add([string](Get-WtField $entry 'name'))
        $cur = Get-WtMemoFolderParentId $entry
    }
    $names.Reverse()
    $names.ToArray()
}

function Get-WtMemoFolderDescendants {
    param([AllowEmptyCollection()][object[]]$Folders = @(), [AllowNull()][string]$FolderId)
    $set = New-WtMemoStringSet
    if (-not $FolderId) { return , $set }
    $exists = New-WtMemoStringSet
    $childrenOf = [Collections.Generic.Dictionary[string, Collections.Generic.List[string]]]::new([StringComparer]::Ordinal)
    foreach ($entry in @($Folders)) {
        if ($null -eq $entry) { continue }
        $id = [string](Get-WtField $entry 'id')
        if (-not $id -or -not $exists.Add($id)) { continue }
        $parent = Get-WtMemoFolderParentId $entry
        if ($parent) {
            if (-not $childrenOf.ContainsKey($parent)) { $childrenOf[$parent] = [Collections.Generic.List[string]]::new() }
            $childrenOf[$parent].Add($id)
        }
    }
    if (-not $exists.Contains($FolderId)) { return , $set }
    $queue = [Collections.Generic.Queue[string]]::new()
    [void]$set.Add($FolderId)
    $queue.Enqueue($FolderId)
    while ($queue.Count) {
        $cur = $queue.Dequeue()
        if ($childrenOf.ContainsKey($cur)) {
            foreach ($child in $childrenOf[$cur]) {
                if ($set.Add($child)) { $queue.Enqueue($child) }
            }
        }
    }
    , $set
}

function Get-WtMemoSortedSiblings([object[]]$Folders, [AllowNull()][string]$ParentId, [string]$ExcludeId = '') {
    $list = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Folders)) {
        $id = [string](Get-WtField $entry 'id')
        if ($ExcludeId -and $id -ceq $ExcludeId) { continue }
        $parent = Get-WtMemoFolderParentId $entry
        $sameParent = if ($ParentId) { $parent -ceq $ParentId } else { $null -eq $parent }
        if ($sameParent) { $list.Add($entry) }
    }
    $sorted = @($list | Sort-Object -Property @{ Expression = { $o = ConvertFrom-WtWhole (Get-WtField $_ 'order') ([long]::MinValue) ([long]::MaxValue); if ($null -eq $o) { [long]::MaxValue } else { $o } } },
        @{ Expression = { ([string](Get-WtField $_ 'name')).ToLowerInvariant() } },
        @{ Expression = { [string](Get-WtField $_ 'id') } })
    $sorted
}

function ConvertTo-WtMemoValidatedFolders([object[]]$Folders, [object[]]$OldFolders) {
    $ids = New-WtMemoStringSet
    $list = [Collections.Generic.List[object]]::new()
    $parentById = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
    foreach ($folder in $Folders) {
        $id = Get-WtField $folder 'id'; $name = Get-WtField $folder 'name'
        $order = ConvertFrom-WtWhole (Get-WtField $folder 'order') ([long]::MinValue) ([long]::MaxValue)
        if ($id -isnot [string] -or -not $id -or -not $ids.Add($id) -or $name -isnot [string] -or -not $name.Trim() -or $null -eq $order) {
            throw '폴더 id · 이름 · 순서를 확인하세요(id는 중복할 수 없습니다).'
        }
        $hasParentKey = if ($folder -is [Collections.IDictionary]) { $folder.Contains('parentId') } elseif ($null -ne $folder) { $null -ne $folder.PSObject.Properties['parentId'] } else { $false }
        $rawParent = Get-WtField $folder 'parentId'
        $parentId = $null
        if ($null -ne $rawParent -and "$rawParent" -ne '') {
            if ($rawParent -isnot [string]) { throw '상위 폴더 id가 올바르지 않습니다.' }
            $parentId = $rawParent
        }
        $existing = @($OldFolders | Where-Object { [string]::Equals([string]$_.id, $id, [StringComparison]::Ordinal) })
        $copy = if ($existing.Count) { Copy-WtItem $existing[0] } else { Copy-WtItem $folder }
        Set-WtField $copy 'name' $name; Set-WtField $copy 'order' $order
        if (-not (Get-WtField $copy 'created')) { Set-WtField $copy 'created' (Get-WtMemoDataStamp) }
        $copyHadParent = $null -ne $copy.PSObject.Properties['parentId']
        if ($parentId) {
            Set-WtField $copy 'parentId' $parentId
            $parentById[$id] = $parentId
        } elseif ($hasParentKey -or $copyHadParent) {
            Set-WtField $copy 'parentId' $null
        }
        $list.Add($copy)
    }
    foreach ($checkId in $ids) {
        if (-not $parentById.ContainsKey($checkId)) { continue }
        $parent = $parentById[$checkId]
        if ($parent -ceq $checkId) { throw '폴더 자신을 상위 폴더로 지정할 수 없습니다.' }
        if (-not $ids.Contains($parent)) { throw "상위 폴더를 찾을 수 없습니다: $parent" }
        $visited = New-WtMemoStringSet
        $cur = $checkId
        while ($cur) {
            if (-not $visited.Add($cur)) { throw "폴더 계층에 순환 참조가 있습니다: $checkId" }
            $cur = if ($parentById.ContainsKey($cur)) { $parentById[$cur] } else { $null }
        }
    }
    @{ Ids = $ids; List = $list.ToArray() }
}

function Get-WtMemoFolders {
    param($Store = (Open-WtMemoStore))
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $folders = Get-WtField $Store.Doc 'folders'
    if ($null -eq $folders) { return @(Get-WtMemoDefaultFolders) }
    if ($folders -isnot [array]) { throw 'folders가 목록이 아닙니다. 원문을 보존합니다.' }
    foreach ($folder in $folders) { , $folder }
}

function Get-WtMemoEditable($Store, [string]$Id) {
    $edit = Get-WtMemoRecordEdit $Store $Id
    if (-not $edit.Success) { throw $edit.Reason }
    if (Test-WtDeleted $edit.Item) { throw '지운 메모는 정리할 수 없습니다.' }
    $edit
}

function Copy-WtMemoFields($Item) {
    if ($Item -is [Collections.IDictionary]) {
        $copy = [ordered]@{}
        foreach ($name in $Item.Keys) { $copy[$name] = $Item[$name] }
        return [pscustomobject]$copy
    }
    $Item.PSObject.Copy()
}

function Get-WtMemoRecordEdit($Store, [string]$Id) {
    if ($Store.State -notin 'ok', 'missing') { throw "$($Store.Name).json은 읽지 못해서 저장하지 않습니다. ($($Store.Error))" }
    $r = [pscustomobject]@{ Success = $false; Reason = ''; Items = $Store.Items.Clone(); Index = -1; Item = $null }
    if (-not $Id) { $r.Success = $true; return $r }
    for ($i = 0; $i -lt $r.Items.Count; $i++) {
        $item = $r.Items[$i]
        if ($null -ne $item -and $item -isnot [string] -and $item -isnot [ValueType] -and $item -isnot [array] -and [string]$item.id -ceq $Id) {
            if ($r.Index -ge 0) { $r.Reason = 'id가 겹쳐 편집할 줄을 정할 수 없습니다'; return $r }
            $r.Index = $i
        }
    }
    if ($r.Index -lt 0) { $r.Reason = '항목을 찾지 못했습니다'; return $r }
    $r.Item = Copy-WtMemoFields $r.Items[$r.Index]
    $r.Items[$r.Index] = $r.Item
    $r.Success = $true
    $r
}

function Set-WtMemoFolder {
    param([Parameter(Mandatory)][string]$Id, [AllowNull()][string]$Folder, $Store = (Open-WtMemoStore))
    $edit = Get-WtMemoEditable $Store $Id
    if ($Folder -and -not @(Get-WtMemoFolders $Store | Where-Object { [string]::Equals([string]$_.id, $Folder, [StringComparison]::Ordinal) }).Count) { throw '없는 폴더입니다.' }
    Set-WtField $edit.Item 'folder' $(if ($Folder) { $Folder } else { $null })
    Set-WtItemEdited $edit.Item (Get-WtMemoDataStamp)
    Save-WtMemoStoreItems $Store $edit.Items
}

function Set-WtMemoPinned {
    param([Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][bool]$Pinned, $Order, $Store = (Open-WtMemoStore))
    $edit = Get-WtMemoEditable $Store $Id
    if ($PSBoundParameters.ContainsKey('Order')) {
        $number = ConvertFrom-WtWhole $Order ([long]::MinValue) ([long]::MaxValue)
        if ($null -eq $number) { throw '고정 순서는 정수여야 합니다.' }
        Set-WtField $edit.Item 'pinOrder' $number
    }
    Set-WtField $edit.Item 'pinned' $Pinned
    Set-WtItemEdited $edit.Item (Get-WtMemoDataStamp)
    Save-WtMemoStoreItems $Store $edit.Items
}

function Set-WtMemoArchived {
    param([Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][bool]$Archived, $Store = (Open-WtMemoStore))
    $edit = Get-WtMemoEditable $Store $Id; $now = Get-WtMemoDataStamp
    Set-WtField $edit.Item 'archived' $Archived
    Set-WtField $edit.Item 'archivedAt' $(if ($Archived) { $now } else { $null })
    Set-WtItemEdited $edit.Item $now
    Save-WtMemoStoreItems $Store $edit.Items
}

function Save-WtMemoFolders {
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Folders, $Store = (Open-WtMemoStore))
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $oldFolders = @(Get-WtMemoFolders $Store)
    $validated = ConvertTo-WtMemoValidatedFolders $Folders $oldFolders
    $ids = $validated.Ids
    $removed = New-WtMemoStringSet
    foreach ($folder in $oldFolders) { if (-not $ids.Contains([string]$folder.id)) { [void]$removed.Add([string]$folder.id) } }
    $items = $Store.Items.Clone()
    for ($i = 0; $i -lt $items.Count; $i++) {
        $item = $items[$i]
        if ($null -ne $item -and $item -isnot [array] -and $item -isnot [string] -and $item -isnot [ValueType] -and $removed.Contains([string]$item.folder)) {
            $item = Copy-WtMemoFields $item; $items[$i] = $item
            Set-WtField $item 'folder' $null; Set-WtItemEdited $item (Get-WtMemoDataStamp)
        }
    }
    $saved = Save-WtMemoStoreItems $Store $items -Extra @{ folders = $validated.List }
    $saved.Doc = if ($Store.Doc) { $Store.Doc.PSObject.Copy() } else { [pscustomobject]@{} }
    Set-WtField $saved.Doc 'folders' $validated.List
    $saved
}

function Add-WtMemoFolder {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Name,
        [AllowNull()][string]$ParentId = $null,
        $Store = (Open-WtMemoStore)
    )
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $trimmed = $Name.Trim()
    if (-not $trimmed) { throw '폴더 이름이 비었습니다.' }
    $parent = if ($ParentId) { $ParentId } else { $null }
    $folders = @(Get-WtMemoFolders $Store)
    $existingIds = New-WtMemoStringSet
    $maxOrder = 0L
    $hasSibling = $false
    foreach ($entry in $folders) {
        $fid = [string](Get-WtField $entry 'id')
        if ($fid) { [void]$existingIds.Add($fid) }
        $entryParent = Get-WtMemoFolderParentId $entry
        $sameParent = if ($parent) { $entryParent -ceq $parent } else { $null -eq $entryParent }
        if ($sameParent) {
            $orderVal = ConvertFrom-WtWhole (Get-WtField $entry 'order') ([long]::MinValue) ([long]::MaxValue)
            if ($null -ne $orderVal -and (-not $hasSibling -or $orderVal -gt $maxOrder)) { $maxOrder = $orderVal; $hasSibling = $true }
        }
    }
    if ($parent -and -not $existingIds.Contains($parent)) { throw "상위 폴더를 찾을 수 없습니다: $parent" }
    do { $newId = New-WtId } while (-not $existingIds.Add($newId))
    $nextOrder = if ($hasSibling) { $maxOrder + 10L } else { 10L }
    $newFolder = if ($parent) {
        [pscustomobject]@{ id = $newId; name = $trimmed; order = $nextOrder; parentId = $parent; created = (Get-WtMemoDataStamp) }
    } else {
        [pscustomobject]@{ id = $newId; name = $trimmed; order = $nextOrder; created = (Get-WtMemoDataStamp) }
    }
    $saved = Save-WtMemoFolders -Folders (@($folders) + @($newFolder)) -Store $Store
    $saved | Add-Member -NotePropertyName Folder -NotePropertyValue $newFolder -Force
    $saved
}

function Rename-WtMemoFolder {
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Name,
        $Store = (Open-WtMemoStore)
    )
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $trimmed = $Name.Trim()
    if (-not $trimmed) { throw '폴더 이름이 비었습니다.' }
    $folders = @(Get-WtMemoFolders $Store)
    $found = $false
    $next = @(foreach ($entry in $folders) {
            $copy = Copy-WtItem $entry
            if ([string](Get-WtField $copy 'id') -ceq $Id) { Set-WtField $copy 'name' $trimmed; $found = $true }
            $copy
        })
    if (-not $found) { throw "폴더를 찾을 수 없습니다: $Id" }
    Save-WtMemoFolders -Folders $next -Store $Store
}

function Move-WtMemoFolder {
    param(
        [Parameter(Mandatory)][string]$Id,
        [AllowNull()][string]$ParentId,
        [Nullable[int]]$Order,
        $Store = (Open-WtMemoStore)
    )
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $folders = @(Get-WtMemoFolders $Store)
    $target = $null
    $existingIds = New-WtMemoStringSet
    foreach ($entry in $folders) {
        $fid = [string](Get-WtField $entry 'id')
        if ($fid) { [void]$existingIds.Add($fid) }
        if ($fid -ceq $Id) { $target = $entry }
    }
    if ($null -eq $target) { throw "폴더를 찾을 수 없습니다: $Id" }
    $newParent = if ($PSBoundParameters.ContainsKey('ParentId')) { if ($ParentId) { $ParentId } else { $null } } else { Get-WtMemoFolderParentId $target }
    if ($newParent) {
        if ($newParent -ceq $Id) { throw '폴더 자신을 상위 폴더로 옮길 수 없습니다.' }
        if (-not $existingIds.Contains($newParent)) { throw "상위 폴더를 찾을 수 없습니다: $newParent" }
        $descendants = Get-WtMemoFolderDescendants -Folders $folders -FolderId $Id
        if ($descendants.Contains($newParent)) { throw '하위 폴더 안으로는 옮길 수 없습니다.' }
    }
    $siblings = @(Get-WtMemoSortedSiblings $folders $newParent $Id)
    $reordered = [Collections.Generic.List[object]]::new()
    foreach ($entry in $siblings) { $reordered.Add($entry) }
    $insertAt = if ($null -ne $Order) { [Math]::Max(0, [Math]::Min([int]$Order, $reordered.Count)) } else { $reordered.Count }
    $reordered.Insert($insertAt, $target)
    $newOrderById = [Collections.Generic.Dictionary[string, long]]::new([StringComparer]::Ordinal)
    for ($pos = 0; $pos -lt $reordered.Count; $pos++) {
        $newOrderById[[string](Get-WtField $reordered[$pos] 'id')] = [long](($pos + 1) * 10)
    }
    $next = @(foreach ($entry in $folders) {
            $copy = Copy-WtItem $entry
            $fid = [string](Get-WtField $copy 'id')
            if ($fid -ceq $Id) { Set-WtField $copy 'parentId' $newParent }
            if ($newOrderById.ContainsKey($fid)) { Set-WtField $copy 'order' $newOrderById[$fid] }
            $copy
        })
    Save-WtMemoFolders -Folders $next -Store $Store
}

function Remove-WtMemoFolder {
    param(
        [Parameter(Mandatory)][string]$Id,
        $Store = (Open-WtMemoStore)
    )
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $folders = @(Get-WtMemoFolders $Store)
    $target = $null
    foreach ($entry in $folders) {
        if ([string](Get-WtField $entry 'id') -ceq $Id) { $target = $entry; break }
    }
    if ($null -eq $target) { throw "폴더를 찾을 수 없습니다: $Id" }
    $promotedParent = Get-WtMemoFolderParentId $target
    $promotedChildren = @(Get-WtMemoSortedSiblings $folders $Id)
    $parentSiblings = @(Get-WtMemoSortedSiblings $folders $promotedParent)
    $mergedSiblings = [Collections.Generic.List[object]]::new()
    foreach ($entry in $parentSiblings) {
        if ([string](Get-WtField $entry 'id') -ceq $Id) {
            foreach ($child in $promotedChildren) { $mergedSiblings.Add($child) }
        } else {
            $mergedSiblings.Add($entry)
        }
    }
    $newOrderById = [Collections.Generic.Dictionary[string, long]]::new([StringComparer]::Ordinal)
    for ($pos = 0; $pos -lt $mergedSiblings.Count; $pos++) {
        $newOrderById[[string](Get-WtField $mergedSiblings[$pos] 'id')] = [long](($pos + 1) * 10)
    }
    $nextFolders = @(foreach ($entry in $folders) {
            $fid = [string](Get-WtField $entry 'id')
            if ($fid -ceq $Id) { continue }
            $copy = Copy-WtItem $entry
            if ((Get-WtMemoFolderParentId $copy) -ceq $Id) { Set-WtField $copy 'parentId' $promotedParent }
            if ($newOrderById.ContainsKey($fid)) { Set-WtField $copy 'order' $newOrderById[$fid] }
            $copy
        })
    $validated = ConvertTo-WtMemoValidatedFolders $nextFolders $folders
    $items = $Store.Items.Clone()
    for ($i = 0; $i -lt $items.Count; $i++) {
        $item = $items[$i]
        if ($null -ne $item -and $item -isnot [array] -and $item -isnot [string] -and $item -isnot [ValueType] -and [string]$item.folder -ceq $Id) {
            $item = Copy-WtMemoFields $item; $items[$i] = $item
            Set-WtField $item 'folder' $promotedParent; Set-WtItemEdited $item (Get-WtMemoDataStamp)
        }
    }
    $saved = Save-WtMemoStoreItems $Store $items -Extra @{ folders = $validated.List }
    $saved.Doc = if ($Store.Doc) { $Store.Doc.PSObject.Copy() } else { [pscustomobject]@{} }
    Set-WtField $saved.Doc 'folders' $validated.List
    $saved
}

function Save-WtMemoDataItems {
    param([Parameter(Mandatory)]$Store, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Items, [hashtable]$Extra)
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    if (-not $script:memoSaveFactory) { Initialize-WtMemoSaveFactory }
    $plan = $script:memoSaveFactory.Invoke($Store.Items, $Items)
    foreach ($i in $plan.Changed) {
        $old = $plan.Olds[$i]
        if ($null -ne $old) {
            $item = $Items[$i]
            $same = $old.rev -eq $item.rev -and [string]$old.updated -ceq [string]$item.updated -and
                [string]$old.title -ceq [string]$item.title -and [string]$old.body -ceq [string]$item.body
            if ($same -and -not (Test-WtDeleted $old)) { $copy = $old }
            else {
                $copy = Copy-WtItem $old
                Merge-WtRecordPatch $copy $item
                if (Test-WtDeleted $old) { Set-WtField $copy 'deleted' $null; Set-WtItemEdited $copy (Get-WtMemoDataStamp) }
            }
        } else { $copy = Copy-WtItem $Items[$i] }
        $plan.Next[$plan.Targets[$i]] = $copy
    }
    foreach ($i in $plan.Deleted) {
        $copy = Copy-WtMemoFields $plan.Next[$i]; $now = Get-WtMemoDataStamp
        Set-WtField $copy 'deleted' $now; Set-WtItemEdited $copy $now
        $plan.Next[$i] = $copy
    }
    Save-WtMemoStoreItems $Store $plan.Next -Extra $Extra
}

function Assert-WtMemoOpenable($Store, [string]$Id) {
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $found = $null
    foreach ($item in $Store.Items) {
        if ([string]$item.id -cne $Id -or -not (Test-WtRecordObject $item)) { continue }
        if ($null -ne $found) { throw 'id가 겹쳐 편집할 줄을 정할 수 없습니다' }
        $found = $item
    }
    if ($null -eq $found) { throw '항목을 찾지 못했습니다' }
    if (Test-WtDeleted $found) { throw '지운 메모는 정리할 수 없습니다.' }
}

function Set-WtMemoOpened {
    param([Parameter(Mandatory)][string]$Id, $Store = (Open-WtStore -Name 'memo-state' -Schema 1),
        $MemoStore = (Open-WtMemoStore), [string]$At = (Get-WtMemoDataStamp))
    Assert-WtMemoOpenable $MemoStore $Id
    $now = ConvertFrom-WtStamp $At
    if (-not $now) { throw '열람 시각이 앱 시각 모양이 아닙니다.' }
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $edit = Get-WtMemoRecordEdit $Store $Id
    if (-not $edit.Success -and $edit.Reason -ne '항목을 찾지 못했습니다') { throw $edit.Reason }
    if ($edit.Success) {
        $before = ConvertFrom-WtStamp ([string](Get-WtField $edit.Item 'opened'))
        if ($before -and ($now - $before).TotalSeconds -ge 0 -and ($now - $before).TotalSeconds -lt 60) { return $Store }
        Set-WtField $edit.Item 'opened' ($now.ToOffset([timespan]::FromHours(9)).ToString("yyyy-MM-dd'T'HH:mm:sszzz", $script:memoInv))
    } else { $edit.Items += [pscustomobject]@{ id = $Id; opened = (Get-WtMemoDataStamp $now) } }
    Save-WtStore $Store $edit.Items -Background:($edit.Items.Count -ge 256)
}

function Get-WtMemoViews {
    param($Store = (Open-WtStore -Name 'memo-views' -Schema 1))
    if ($Store.State -notin 'ok', 'missing') { throw $Store.Error }
    $seen = New-WtMemoStringSet
    foreach ($item in $Store.Items) {
        $id = Get-WtField $item 'id'
        if ($id -is [string] -and $id -and $seen.Add($id) -and -not (Test-WtDeleted $item)) { $item }
    }
}

function Save-WtMemoView {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][AllowEmptyString()][string]$Query,
        [Parameter(Mandatory)]$Sort, [ValidateSet('active', 'archived', 'all')][string]$Scope = 'active', [string]$Id,
        $Store = (Open-WtStore -Name 'memo-views' -Schema 1))
    if (-not $Name.Trim()) { throw '보기 이름이 비었습니다.' }
    $parsed = ConvertFrom-WtMemoQuery $Query
    if (-not $parsed.Success) { throw $parsed.Error.Reason }
    if ($parsed.Scope -ne 'active' -and $parsed.Scope -ne $Scope) { throw '검색식과 저장한 보기의 범위가 다릅니다.' }
    if ($Sort.by -notin 'updated', 'created', 'title', 'opened', 'backlinks' -or $Sort.dir -notin 'asc', 'desc') { throw '보기 정렬을 확인하세요.' }
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { throw $edit.Reason }
    $now = Get-WtMemoDataStamp
    if (-not $Id) {
        $edit.Item = [pscustomobject]@{ id = (New-WtId); name = ''; query = ''; sort = [pscustomobject]@{}; scope = $Scope; created = $now; updated = $now; rev = 0; deleted = $null }
        $edit.Items += $edit.Item
    } else {
        if (Test-WtDeleted $edit.Item) { throw '지운 보기는 고칠 수 없습니다.' }
        Set-WtItemEdited $edit.Item $now
    }
    Set-WtField $edit.Item 'name' $Name; Set-WtField $edit.Item 'query' $Query; Set-WtField $edit.Item 'scope' $Scope
    Merge-WtRecordPatch $edit.Item @{ sort = $Sort }
    Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items)
}

function Set-WtMemoViewDeleted {
    param([Parameter(Mandatory)][string]$Id, [bool]$Deleted = $true, $Store = (Open-WtStore -Name 'memo-views' -Schema 1))
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { throw $edit.Reason }
    $reason = Set-WtRecordDeleted $edit.Item $Deleted (Get-WtMemoDataStamp)
    if ($reason) { throw $reason }
    Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items)
}

function Initialize-WtMemoWorker($Context) {
    foreach ($name in $Context.Keys) { $ExecutionContext.SessionState.PSVariable.Set("script:$name", $Context[$name]) }
}

function New-WtMemoFieldExpression($Object, [string]$Name, [switch]$String) {
    $e = [Linq.Expressions.Expression]
    $ps = $e::Variable([Management.Automation.PSObject], 'record')
    $property = $e::Variable([Management.Automation.PSPropertyInfo], 'property')
    $wrap = $e::Call([Management.Automation.PSObject].GetMethod('AsPSObject', [type[]]@([object])), [Linq.Expressions.Expression[]]@($Object))
    $base = $e::Property($ps, 'BaseObject')
    $none = $e::Constant($null, [object])
    $find = $e::Property($e::Property($ps, 'Properties'), 'Item', [Linq.Expressions.Expression[]]@($e::Constant($Name)))
    $readProperty = $e::Block($e::Assign($property, $find),
        $e::Condition($e::Equal($property, $e::Constant($null, [Management.Automation.PSPropertyInfo])), $none, $e::Property($property, 'Value')))
    $readKey = $e::Property($e::Convert($base, [Collections.IDictionary]), 'Item', [Linq.Expressions.Expression[]]@($e::Constant($Name, [object])))
    $read = $e::Block([Linq.Expressions.ParameterExpression[]]@($ps, $property), [Linq.Expressions.Expression[]]@(
        $e::Assign($ps, $wrap), $e::Condition($e::TypeIs($base, [Collections.IDictionary]), $readKey, $readProperty)))
    $value = $e::Condition($e::Equal($Object, $none), $none, $read)
    if ($String) {
        $raw = $e::Variable([object], 'value')
        $convert = $e::Call([Management.Automation.LanguagePrimitives].GetMethod('ConvertTo', [type[]]@([object], [type])),
            [Linq.Expressions.Expression[]]@($raw, $e::Constant([string], [type])))
        return $e::Block([Linq.Expressions.ParameterExpression[]]@($raw), [Linq.Expressions.Expression[]]@(
            $e::Assign($raw, $value), $e::Coalesce($e::TypeAs($raw, [string]), $e::Coalesce($e::Convert($convert, [string]), $e::Constant('')))))
    }
    $value
}

function Initialize-WtMemoViewFactories {
    $e = [Linq.Expressions.Expression]
    $memoArg = $e::Parameter([object], 'memo')
    $script:memoUpdatedKeyFactory = $e::Lambda([Func[object, string]], (New-WtMemoFieldExpression $memoArg 'updated' -String), [Linq.Expressions.ParameterExpression[]]@($memoArg)).Compile()
    $flagEquals = [Management.Automation.LanguagePrimitives].GetMethod('Equals', [type[]]@([object], [object], [bool]))
    $pinFlag = $e::Call($flagEquals, [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $memoArg 'pinned'), $e::Constant($true, [object]), $e::Constant($true)))
    $archiveFlag = $e::Call($flagEquals, [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $memoArg 'archived'), $e::Constant($true, [object]), $e::Constant($true)))
    $script:memoPinnedFactory = $e::Lambda([Func[object, bool]], $pinFlag, [Linq.Expressions.ParameterExpression[]]@($memoArg)).Compile()
    $script:memoActiveFactory = $e::Lambda([Func[object, bool]], $e::Not($archiveFlag), [Linq.Expressions.ParameterExpression[]]@($memoArg)).Compile()
    $inputArg = $e::Parameter([object[]], 'items'); $i = $e::Variable([int], 'i')
    $item = $e::ArrayIndex($inputArg, $i)
    $script:memoIdFactory = New-WtMemoArrayFactory ([string]) $inputArg $i ($e::ArrayLength($inputArg)) (New-WtMemoFieldExpression $item 'id' -String)
    $asObject = $e::Call([Management.Automation.PSObject].GetMethod('AsPSObject', [type[]]@([object])), [Linq.Expressions.Expression[]]@($item))
    $script:memoDetachedFactory = New-WtMemoArrayFactory ([object]) $inputArg $i ($e::ArrayLength($inputArg)) ($e::Convert($e::Call($asObject, [Management.Automation.PSObject].GetMethod('Copy', [type[]]@())), [object]))
    $dictType = [Collections.Generic.Dictionary[string, object]]
    $byId = $e::Variable($dictType, 'ids'); $byTitle = $e::Variable($dictType, 'titles')
    $titleList = $e::Variable([Collections.Generic.List[string]], 'names')
    $id = $e::Variable([string], 'id'); $title = $e::Variable([string], 'title'); $trimmed = $e::Variable([string], 'trimmed')
    $dictNew = $script:memoNewExpression.Invoke($dictType.GetConstructor([type[]]@([Collections.Generic.IEqualityComparer[string]])),
        [Linq.Expressions.Expression[]]@($e::Constant([StringComparer]::InvariantCultureIgnoreCase, [Collections.Generic.IEqualityComparer[string]])))
    $step = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($id, (New-WtMemoFieldExpression $item 'id' -String)),
        $e::Assign($title, (New-WtMemoFieldExpression $item 'title' -String)),
        $e::Assign($trimmed, $e::Call($title, [string].GetMethod('Trim', [type[]]@()))),
        $e::IfThen($e::Not($e::Call($byId, $dictType.GetMethod('ContainsKey'), [Linq.Expressions.Expression[]]@($id))),
            $e::Call($byId, $dictType.GetMethod('Add'), [Linq.Expressions.Expression[]]@($id, $item))),
        $e::IfThen($e::Not($e::Call($byTitle, $dictType.GetMethod('ContainsKey'), [Linq.Expressions.Expression[]]@($trimmed))),
            $e::Call($byTitle, $dictType.GetMethod('Add'), [Linq.Expressions.Expression[]]@($trimmed, $item))),
        $e::IfThen($e::GreaterThan($e::Property($title, 'Length'), $e::Constant(0)),
            $e::Call($titleList, [Collections.Generic.List[string]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($title)))))
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $id, $title, $trimmed, $byId, $byTitle, $titleList), [Linq.Expressions.Expression[]]@(
        $e::Assign($byId, $script:memoNewExpression.Invoke($dictType.GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())),
        $e::Assign($byTitle, $dictNew),
        $e::Assign($titleList, $script:memoNewExpression.Invoke([Collections.Generic.List[string]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($inputArg)) $step),
        $e::NewArrayInit([object], [Linq.Expressions.Expression[]]@($byId, $byTitle, $e::Call($titleList, [Collections.Generic.List[string]].GetMethod('ToArray'))))))
    $script:memoLookupFactory = $e::Lambda([Func[object[], object[]]], $body, [Linq.Expressions.ParameterExpression[]]@($inputArg)).Compile()

    $seen = $e::Variable([Collections.Generic.HashSet[string]], 'seen'); $live = $e::Variable([Collections.Generic.List[object]], 'live')
    $rawId = $e::Variable([object], 'rawId')
    $validId = $e::AndAlso($e::TypeIs($rawId, [string]), $e::GreaterThan($e::Property($e::Convert($rawId, [string]), 'Length'), $e::Constant(0)))
    $take = $e::AndAlso($validId, $e::AndAlso($e::Call($seen, [Collections.Generic.HashSet[string]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($e::Convert($rawId, [string]))), $e::Not((New-WtMemoDeletedExpression $item))))
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $seen, $live, $rawId), [Linq.Expressions.Expression[]]@(
        $e::Assign($seen, $script:memoNewExpression.Invoke([Collections.Generic.HashSet[string]].GetConstructor([type[]]@([Collections.Generic.IEqualityComparer[string]])), [Linq.Expressions.Expression[]]@($e::Constant([StringComparer]::Ordinal, [Collections.Generic.IEqualityComparer[string]])))),
        $e::Assign($live, $script:memoNewExpression.Invoke([Collections.Generic.List[object]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($inputArg)) ($e::Block([Linq.Expressions.Expression[]]@(
            $e::Assign($rawId, (New-WtMemoFieldExpression $item 'id')),
            $e::IfThen($take, $e::Call($live, [Collections.Generic.List[object]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($item))))))),
        $e::Call($live, [Collections.Generic.List[object]].GetMethod('ToArray'))))
    $script:memoLiveFactory = $e::Lambda([Func[object[], object[]]], $body, [Linq.Expressions.ParameterExpression[]]@($inputArg)).Compile()
    $slots = $e::Variable([Collections.Generic.List[int]], 'slots')
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $slots), [Linq.Expressions.Expression[]]@(
        $e::Assign($slots, $script:memoNewExpression.Invoke([Collections.Generic.List[int]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($inputArg)) ($e::IfThen((New-WtMemoDeletedExpression $item), $e::Call($slots, [Collections.Generic.List[int]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($i))))),
        $e::Call($slots, [Collections.Generic.List[int]].GetMethod('ToArray'))))
    $script:memoDeletedSlotsFactory = $e::Lambda([Func[object[], int[]]], $body, [Linq.Expressions.ParameterExpression[]]@($inputArg)).Compile()

    $cache = $e::Parameter([Collections.IDictionary], 'cache'); $getters = $e::Parameter([Management.Automation.ScriptBlock[]], 'getters')
    $reuse = $e::Parameter([bool], 'reuse'); $isTree = $e::Parameter([bool], 'isTree'); $depthArg = $e::Parameter([int], 'depth'); $indentArg = $e::Parameter([object], 'indent')
    $row = $e::Variable([Management.Automation.PSObject], 'row')
    $rows = $e::Variable([object[]], 'rows')
    $cached = $e::Variable([object], 'cached')
    $script:memoViewRowFactories = @{}
    foreach ($bodyField in 'body', 'Snippet') {
        $pin = New-WtMemoFieldExpression $item 'pinned'
        $pinned = $e::Call([Management.Automation.LanguagePrimitives].GetMethod('Equals', [type[]]@([object], [object], [bool])),
            [Linq.Expressions.Expression[]]@($pin, $e::Constant($true, [object]), $e::Constant($true)))
        $values = @((New-WtMemoFieldExpression $item 'id' -String), (New-WtMemoFieldExpression $item 'title' -String),
            (New-WtMemoFieldExpression $item 'updated' -String), $e::Constant($null, [object]),
            (New-WtMemoFieldExpression $item $bodyField -String), $e::Constant($null, [object]),
            $e::Condition($pinned, $e::Constant('Visible'), $e::Constant('Collapsed')), $e::Property($null, [datetime].GetProperty('Today')), $e::Constant($bodyField -eq 'Snippet'),
            $e::Constant('memo'), $isTree, $e::Constant($false), $depthArg, $e::Coalesce($indentArg, $e::Constant('0', [object])),
            $e::Condition($isTree, $e::Constant('Visible'), $e::Constant('Collapsed')), (New-WtMemoFieldExpression $item 'folder' -String))
        $newRow = New-WtMemoObjectExpression @('Id', 'Title', 'Updated', 'StampValue', 'SnippetSource', 'SnippetValue', 'PinShown', 'Day', 'IsSearch', 'RowKind', 'IsTreeRow', 'IsUnfiled', 'Depth', 'Indent', 'DocIconShown', 'FolderId') $values
        $steps = [Collections.Generic.List[Linq.Expressions.Expression]]::new()
        $steps.Add($e::Assign($row, $e::Convert($newRow, [Management.Automation.PSObject])))
        $propCtor = [Management.Automation.PSScriptProperty].GetConstructor([type[]]@([string], [Management.Automation.ScriptBlock]))
        $add = [Management.Automation.PSMemberInfoCollection[Management.Automation.PSPropertyInfo]].GetMethod('Add', [type[]]@([Management.Automation.PSPropertyInfo], [bool]))
        $j = 0
        foreach ($name in 'Stamp', 'Snippet', 'Sub') {
            $prop = $script:memoNewExpression.Invoke($propCtor, [Linq.Expressions.Expression[]]@($e::Constant($name), $e::ArrayIndex($getters, $e::Constant($j))))
            $steps.Add($e::Call($e::Property($row, 'Properties'), $add, [Linq.Expressions.Expression[]]@($prop, $e::Constant($true))))
            $j++
        }
        $rowObject = $e::Convert($row, [object])
        $key = $e::Convert($values[0], [object])
        $same = $e::NotEqual($cached, $e::Constant($null, [object]))
        foreach ($pair in @(@('Title', 1), @('Updated', 2), @('SnippetSource', 4), @('PinShown', 6), @('FolderId', 15))) {
            $same = $e::AndAlso($same, $e::Call([string].GetMethod('Equals', [type[]]@([string], [string], [StringComparison])),
                [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $cached $pair[0] -String), $values[$pair[1]], $e::Constant([StringComparison]::Ordinal))))
        }
        $same = $e::AndAlso($same, $e::Call([Management.Automation.LanguagePrimitives].GetMethod('Equals', [type[]]@([object], [object])),
            [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $cached 'Day'), $e::Convert($values[7], [object]))))
        $sameLayout = $e::AndAlso(
            $e::Call([Management.Automation.LanguagePrimitives].GetMethod('Equals', [type[]]@([object], [object])),
                [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $cached 'IsTreeRow'), $e::Convert($isTree, [object]))),
            $e::Call([Management.Automation.LanguagePrimitives].GetMethod('Equals', [type[]]@([object], [object])),
                [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $cached 'Depth'), $e::Convert($depthArg, [object]))))
        $same = $e::AndAlso($e::NotEqual($cached, $e::Constant($null, [object])), $e::AndAlso($sameLayout, $e::OrElse($reuse, $same)))
        $steps.Add($e::Call($cache, [Collections.IDictionary].GetMethod('set_Item'), [Linq.Expressions.Expression[]]@($key, $rowObject)))
        $steps.Add($e::Assign($e::ArrayAccess($rows, [Linq.Expressions.Expression[]]@($i)), $rowObject))
        $rowStep = $e::Block([Linq.Expressions.Expression[]]@(
            $e::Assign($cached, $e::Call($cache, [Collections.IDictionary].GetMethod('get_Item'), [Linq.Expressions.Expression[]]@($key))),
            $e::IfThenElse($same, $e::Assign($e::ArrayAccess($rows, [Linq.Expressions.Expression[]]@($i)), $cached), $e::Block($steps))))
        $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $row, $rows, $cached), [Linq.Expressions.Expression[]]@(
            $e::Assign($rows, $e::NewArrayBounds([object], [Linq.Expressions.Expression[]]@($e::ArrayLength($inputArg)))),
            (New-WtMemoLoopExpression $i ($e::ArrayLength($inputArg)) $rowStep), $rows))
        $script:memoViewRowFactories[$bodyField] = $e::Lambda([Func[object[], Management.Automation.ScriptBlock[], Collections.IDictionary, bool, bool, int, object, object[]]], $body, [Linq.Expressions.ParameterExpression[]]@($inputArg, $getters, $cache, $reuse, $isTree, $depthArg, $indentArg)).Compile()
    }
}

function New-WtMemoDeletedExpression($Object) {
    $e = [Linq.Expressions.Expression]
    $value = New-WtMemoFieldExpression $Object 'deleted'
    $falseBool = $e::AndAlso($e::TypeIs($value, [bool]), $e::Not($e::Convert($value, [bool])))
    $text = New-WtMemoFieldExpression $Object 'deleted' -String
    $e::AndAlso($e::NotEqual($value, $e::Constant($null, [object])), $e::AndAlso($e::Not($falseBool), $e::NotEqual($text, $e::Constant(''))))
}

function Initialize-WtMemoSaveFactory {
    $e = [Linq.Expressions.Expression]
    $source = $e::Parameter([object[]], 'source'); $inputArg = $e::Parameter([object[]], 'incomingItems')
    $i = $e::Variable([int], 'i'); $at = $e::Variable([int], 'at')
    $item = $e::Variable([object], 'item'); $old = $e::Variable([object], 'old'); $rawId = $e::Variable([object], 'rawId'); $id = $e::Variable([string], 'id')
    $dictType = [Collections.Generic.Dictionary[string, object]]
    $original = $e::Variable($dictType, 'original'); $incoming = $e::Variable([Collections.Generic.HashSet[string]], 'incoming'); $seen = $e::Variable([Collections.Generic.HashSet[string]], 'seen')
    $active = $e::Variable([object[]], 'active'); $olds = $e::Variable([object[]], 'olds'); $targets = $e::Variable([int[]], 'targets')
    $next = $e::Variable([Collections.Generic.List[object]], 'next'); $changed = $e::Variable([Collections.Generic.List[int]], 'changed'); $deleted = $e::Variable([Collections.Generic.List[int]], 'deleted')
    $comparer = $e::Constant([StringComparer]::Ordinal, [Collections.Generic.IEqualityComparer[string]])
    $newDict = $script:memoNewExpression.Invoke($dictType.GetConstructor([type[]]@([Collections.Generic.IEqualityComparer[string]])), [Linq.Expressions.Expression[]]@($comparer))
    $newSet = $script:memoNewExpression.Invoke([Collections.Generic.HashSet[string]].GetConstructor([type[]]@([Collections.Generic.IEqualityComparer[string]])), [Linq.Expressions.Expression[]]@($comparer))
    $newObjectList = $script:memoNewExpression.Invoke([Collections.Generic.List[object]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())
    $newIntList = $script:memoNewExpression.Invoke([Collections.Generic.List[int]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())
    $valid = $e::AndAlso($e::TypeIs($rawId, [string]), $e::GreaterThan($e::Property($e::Convert($rawId, [string]), 'Length'), $e::Constant(0)))
    $readId = $e::Assign($rawId, (New-WtMemoFieldExpression $item 'id'))
    $setId = $e::Assign($id, $e::Convert($rawId, [string]))
    $sourceStep = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($item, $e::ArrayIndex($source, $i)), $readId,
        $e::IfThen($valid, $e::Block([Linq.Expressions.Expression[]]@($setId,
            $e::IfThen($e::Not($e::Call($original, $dictType.GetMethod('ContainsKey'), [Linq.Expressions.Expression[]]@($id))),
                $e::Call($original, $dictType.GetMethod('Add'), [Linq.Expressions.Expression[]]@($id, $item))))))))
    $oldRevision = New-WtMemoFieldExpression $old 'rev'; $newRevision = New-WtMemoFieldExpression $item 'rev'
    $sameFields = $e::AndAlso($e::Not($e::OrElse($e::TypeIs($oldRevision, [array]), $e::TypeIs($newRevision, [array]))),
        $e::Call([Management.Automation.LanguagePrimitives].GetMethod('Equals', [type[]]@([object], [object], [bool])), [Linq.Expressions.Expression[]]@($oldRevision, $newRevision, $e::Constant($true))))
    foreach ($name in 'updated', 'title', 'body') {
        $sameFields = $e::AndAlso($sameFields, $e::Call([string].GetMethod('Equals', [type[]]@([string], [string], [StringComparison])),
            [Linq.Expressions.Expression[]]@((New-WtMemoFieldExpression $old $name -String), (New-WtMemoFieldExpression $item $name -String), $e::Constant([StringComparison]::Ordinal))))
    }
    $same = $e::AndAlso($e::NotEqual($old, $e::Constant($null, [object])), $e::AndAlso(
        $e::OrElse($e::Call([object].GetMethod('ReferenceEquals'), [Linq.Expressions.Expression[]]@($old, $item)), $sameFields),
        $e::Not((New-WtMemoDeletedExpression $old))))
    $bad = $script:memoNewExpression.Invoke([ArgumentException].GetConstructor([type[]]@([string])), [Linq.Expressions.Expression[]]@($e::Constant('저장할 메모 id가 없거나 겹칩니다.')))
    $incomingStep = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($item, $e::ArrayIndex($inputArg, $i)), $readId,
        $e::IfThen($e::Not($valid), $e::Throw($bad)), $setId,
        $e::IfThen($e::Not($e::Call($incoming, [Collections.Generic.HashSet[string]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($id))), $e::Throw($bad)),
        $e::Assign($old, $e::Constant($null, [object])),
        $e::Call($original, $dictType.GetMethod('TryGetValue'), [Linq.Expressions.Expression[]]@($id, $old)),
        $e::Assign($e::ArrayAccess($olds, [Linq.Expressions.Expression[]]@($i)), $old),
        $e::IfThenElse($same,
            $e::Block([Linq.Expressions.Expression[]]@($e::Assign($e::ArrayAccess($active, [Linq.Expressions.Expression[]]@($i)), $old), $e::Empty())),
            $e::Call($changed, [Collections.Generic.List[int]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($i)))))
    $addOld = $e::Call($next, [Collections.Generic.List[object]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($item))
    $addActive = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($e::ArrayAccess($targets, [Linq.Expressions.Expression[]]@($at)), $e::Property($next, 'Count')),
        $e::Call($next, [Collections.Generic.List[object]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($e::ArrayIndex($active, $at))),
        $e::PostIncrementAssign($at), $e::Empty()))
    $nextStep = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($item, $e::ArrayIndex($source, $i)), $readId,
        $e::IfThenElse($valid,
            $e::Block([Linq.Expressions.Expression[]]@($setId,
                $e::IfThenElse($e::Call($seen, [Collections.Generic.HashSet[string]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($id)),
                    $e::IfThenElse($e::Call($incoming, [Collections.Generic.HashSet[string]].GetMethod('Contains'), [Linq.Expressions.Expression[]]@($id)), $addActive,
                        $e::Block([Linq.Expressions.Expression[]]@(
                            $e::IfThen($e::Not((New-WtMemoDeletedExpression $item)), $e::Call($deleted, [Collections.Generic.List[int]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($e::Property($next, 'Count')))), $addOld))), $addOld))), $addOld)))
    $finish = $e::Label()
    $tail = $e::Loop($e::IfThenElse($e::LessThan($at, $e::ArrayLength($inputArg)), $addActive, $e::Break($finish)), $finish)
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $at, $item, $old, $rawId, $id, $original, $incoming, $seen, $active, $olds, $targets, $next, $changed, $deleted), [Linq.Expressions.Expression[]]@(
        $e::Assign($original, $newDict), $e::Assign($incoming, $newSet), $e::Assign($seen, $newSet),
        $e::Assign($active, $e::Convert($e::Call($inputArg, [array].GetMethod('Clone')), [object[]])),
        $e::Assign($olds, $e::NewArrayBounds([object], [Linq.Expressions.Expression[]]@($e::ArrayLength($inputArg)))),
        $e::Assign($targets, $e::NewArrayBounds([int], [Linq.Expressions.Expression[]]@($e::ArrayLength($inputArg)))),
        $e::Assign($next, $newObjectList), $e::Assign($changed, $newIntList), $e::Assign($deleted, $newIntList),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($source)) $sourceStep), $e::Assign($i, $e::Constant(0)),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($inputArg)) $incomingStep), $e::Assign($i, $e::Constant(0)),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($source)) $nextStep), $tail,
        (New-WtMemoObjectExpression @('Olds', 'Targets', 'Next', 'Changed', 'Deleted') @($olds, $targets,
            $e::Call($next, [Collections.Generic.List[object]].GetMethod('ToArray')), $e::Call($changed, [Collections.Generic.List[int]].GetMethod('ToArray')), $e::Call($deleted, [Collections.Generic.List[int]].GetMethod('ToArray'))))))
    $script:memoSaveFactory = $e::Lambda([Func[object[], object[], object]], $body, [Linq.Expressions.ParameterExpression[]]@($source, $inputArg)).Compile()
}

function Get-WtMemoLookupData([object[]]$Items) { if ($null -eq $Items) { $Items = [object[]]::new(0) }; , $script:memoLookupFactory.Invoke($Items) }
function Get-WtMemoIdArray([object[]]$Items) { if ($null -eq $Items) { $Items = [object[]]::new(0) }; , $script:memoIdFactory.Invoke($Items) }
function Get-WtMemoDetachedItems([object[]]$Items) { if ($null -eq $Items) { $Items = [object[]]::new(0) }; , $script:memoDetachedFactory.Invoke($Items) }
function Get-WtMemoLiveItems([object[]]$Items) { if ($null -eq $Items) { $Items = [object[]]::new(0) }; , $script:memoLiveFactory.Invoke($Items) }
function Get-WtMemoUpdatedOrder([object[]]$Items) {
    if ($null -eq $Items) { return , [object[]]::new(0) }
    , [Linq.Enumerable]::ToArray[object]([Linq.Enumerable]::OrderByDescending[object, string]($Items, $script:memoUpdatedKeyFactory, [StringComparer]::CurrentCultureIgnoreCase))
}
function Get-WtMemoInitialOrder([object[]]$Items) {
    if ($null -eq $Items) { return , [object[]]::new(0) }
    , [Linq.Enumerable]::ToArray[object]([Linq.Enumerable]::OrderByDescending[object, bool]([Linq.Enumerable]::Where[object]($Items, $script:memoActiveFactory), $script:memoPinnedFactory))
}

function Initialize-WtMemoQuickFactory {
    $e = [Linq.Expressions.Expression]
    $items = $e::Parameter([object[]], 'items'); $patterns = $e::Parameter([Management.Automation.WildcardPattern[]], 'patterns'); $limit = $e::Parameter([int], 'limit')
    $i = $e::Variable([int], 'i'); $j = $e::Variable([int], 'j'); $match = $e::Variable([bool], 'match'); $title = $e::Variable([string], 'title'); $text = $e::Variable([string], 'text')
    $titles = $e::Variable([Collections.Generic.List[object]], 'titles'); $bodies = $e::Variable([Collections.Generic.List[object]], 'bodies')
    $item = $e::ArrayIndex($items, $i)
    $test = $e::Call($e::ArrayIndex($patterns, $j), [Management.Automation.WildcardPattern].GetMethod('IsMatch'), [Linq.Expressions.Expression[]]@($text))
    $check = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($j, $e::Constant(0)), $e::Assign($match, $e::Constant($true)),
        (New-WtMemoLoopExpression $j ($e::ArrayLength($patterns)) ($e::Assign($match, $e::AndAlso($match, $test))))))
    $step = $e::Block([Linq.Expressions.Expression[]]@(
        $e::Assign($title, (New-WtMemoFieldExpression $item 'title' -String)), $e::Assign($text, $title), $check,
        $e::IfThenElse($match,
            $e::Call($titles, [Collections.Generic.List[object]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($item)),
            $e::IfThen($e::LessThan($e::Property($bodies, 'Count'), $limit), $e::Block([Linq.Expressions.Expression[]]@(
                $e::Assign($text, $e::Call([string].GetMethod('Concat', [type[]]@([string], [string], [string])), [Linq.Expressions.Expression[]]@($title, $e::Constant("`n"), (New-WtMemoFieldExpression $item 'body' -String)))),
                $check, $e::IfThen($match, $e::Call($bodies, [Collections.Generic.List[object]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($item))))))),
        $e::PostIncrementAssign($i), $e::Empty()))
    $done = $e::Label()
    $loop = $e::Loop($e::IfThenElse($e::AndAlso($e::LessThan($i, $e::ArrayLength($items)), $e::LessThan($e::Property($titles, 'Count'), $limit)), $step, $e::Break($done)), $done)
    $newList = $script:memoNewExpression.Invoke([Collections.Generic.List[object]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $j, $match, $title, $text, $titles, $bodies), [Linq.Expressions.Expression[]]@(
        $e::Assign($titles, $newList), $e::Assign($bodies, $newList), $loop,
        $e::Call($titles, [Collections.Generic.List[object]].GetMethod('AddRange'), [Linq.Expressions.Expression[]]@($bodies)),
        $e::IfThen($e::GreaterThan($e::Property($titles, 'Count'), $limit),
            $e::Call($titles, [Collections.Generic.List[object]].GetMethod('RemoveRange'), [Linq.Expressions.Expression[]]@($limit, $e::Subtract($e::Property($titles, 'Count'), $limit)))),
        $e::Call($titles, [Collections.Generic.List[object]].GetMethod('ToArray'))))
    $script:memoQuickFactory = $e::Lambda([Func[object[], Management.Automation.WildcardPattern[], int, object[]]], $body, [Linq.Expressions.ParameterExpression[]]@($items, $patterns, $limit)).Compile()
}

function Find-WtMemoQuickData([object[]]$Items, [string]$Query, [int]$Limit = 50) {
    if ($null -eq $Items -or $Limit -eq 0) { return , [object[]]::new(0) }
    if (-not $script:memoQuickFactory) { Initialize-WtMemoQuickFactory }
    $patterns = [Management.Automation.WildcardPattern[]]@(foreach ($word in ($Query -split '\s+')) {
        if ($word) { [Management.Automation.WildcardPattern]::new("*$word*", [Management.Automation.WildcardOptions]::IgnoreCase) }
    })
    , $script:memoQuickFactory.Invoke($Items, $patterns, $Limit)
}

function Initialize-WtMemoIndexOrderFactory {
    $e = [Linq.Expressions.Expression]
    $titles = $e::Parameter([string[]], 'titles'); $ids = $e::Parameter([string[]], 'ids')
    $slots = $e::Parameter([Collections.Generic.Dictionary[string, int]], 'slots'); $lower = $e::Parameter([Collections.Generic.List[string]], 'lower')
    $titleRanks = $e::Parameter([Collections.Generic.List[int]], 'titleRanks'); $idRanks = $e::Parameter([Collections.Generic.List[int]], 'idRanks')
    $map = $e::Variable([Collections.Generic.Dictionary[string, int]], 'ranks'); $i = $e::Variable([int], 'i'); $slot = $e::Variable([int], 'slot')
    $dictType = [Collections.Generic.Dictionary[string, int]]
    $newMap = $script:memoNewExpression.Invoke($dictType.GetConstructor([type[]]@([Collections.Generic.IEqualityComparer[string]])), [Linq.Expressions.Expression[]]@($e::Constant([StringComparer]::Ordinal, [Collections.Generic.IEqualityComparer[string]])))
    $get = $dictType.GetMethod('get_Item'); $set = [Collections.Generic.List[int]].GetMethod('set_Item')
    $rank = $e::Call($map, $get, [Linq.Expressions.Expression[]]@($e::Call($lower, [Collections.Generic.List[string]].GetMethod('get_Item'), [Linq.Expressions.Expression[]]@($slot))))
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($map, $i, $slot), [Linq.Expressions.Expression[]]@(
        $e::Assign($map, $newMap),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($titles)) ($e::Call($map, $dictType.GetMethod('Add'), [Linq.Expressions.Expression[]]@($e::ArrayIndex($titles, $i), $i)))),
        $e::Assign($i, $e::Constant(0)),
        (New-WtMemoLoopExpression $i ($e::ArrayLength($ids)) ($e::Block([Linq.Expressions.Expression[]]@(
            $e::Assign($slot, $e::Call($slots, $get, [Linq.Expressions.Expression[]]@($e::ArrayIndex($ids, $i)))),
            $e::Call($titleRanks, $set, [Linq.Expressions.Expression[]]@($slot, $rank)),
            $e::Call($idRanks, $set, [Linq.Expressions.Expression[]]@($slot, $i))))))))
    $script:memoIndexOrderFactory = $e::Lambda([Action[string[], string[], Collections.Generic.Dictionary[string, int], Collections.Generic.List[string], Collections.Generic.List[int], Collections.Generic.List[int]]], $body,
        [Linq.Expressions.ParameterExpression[]]@($titles, $ids, $slots, $lower, $titleRanks, $idRanks)).Compile()
}
function New-WtMemoViewRows([object[]]$Items, [Management.Automation.ScriptBlock[]]$Getters, [Collections.IDictionary]$Cache, [switch]$Search, [switch]$Reuse, [switch]$Tree, [int]$Depth = 0, [object]$Indent = $null) {
    if ($null -eq $Items) { return , [object[]]::new(0) }
    , $script:memoViewRowFactories[$(if ($Search) { 'Snippet' } else { 'body' })].Invoke($Items, $Getters, $Cache, [bool]$Reuse, [bool]$Tree, $Depth, $Indent)
}

function Get-WtMemoCachedLinks($Index, $Cache) {
    if (-not $Cache -or $Cache.Version -ne 2 -or $Cache.Entries -isnot [Collections.IDictionary]) { return }
    $c = $Index.Columns
    for ($i = 0; $i -lt $c.Id.Count; $i++) {
        if (-not $c.Alive[$i]) { continue }
        $entry = $Cache.Entries[$c.Id[$i]]
        if (-not $entry -or $entry.Fingerprint -isnot [string] -or $entry.Fingerprint -cne $c.Fingerprint[$i] -or $entry.Outgoing -isnot [array] -or $entry.HasLink -isnot [bool]) { continue }
        $outgoing = New-WtMemoStringSet
        $valid = $true
        foreach ($target in $entry.Outgoing) { if ($target -isnot [string]) { $valid = $false; break }; [void]$outgoing.Add($target) }
        if ($valid) { $Index.LinkCache[$c.Body[$i]] = @{ Outgoing = $outgoing; HasLink = $entry.HasLink } }
    }
}

function New-WtMemoPreparedData($Doc, $Cache, $Context) {
    Initialize-WtMemoWorker $Context
    if ($null -ne $Doc -and ($Doc -isnot [pscustomobject] -or $Doc.schema -ne 1 -or $Doc.items -isnot [array])) { return $null }
    $live = Get-WtMemoDetachedItems (Get-WtMemoLiveItems $Doc.items)
    $items = @($live | Sort-Object -Property @{ Expression = { [string]$_.updated }; Descending = $true })
    $folders = if ($null -ne $Doc.folders -and $Doc.folders -is [array]) { $Doc.folders } else { @(Get-WtMemoDefaultFolders) }
    $index = New-WtMemoIndex $items -Folders $folders -Cache $Cache
    Get-WtMemoCachedLinks $index $Cache
    $allCached = $true
    for ($i = 0; $i -lt $index.Columns.Id.Count; $i++) { if ($index.Columns.Alive[$i] -and -not $index.LinkCache.ContainsKey($index.Columns.Body[$i])) { $allCached = $false; break } }
    if ($allCached) { Initialize-WtMemoLinks $index }
    @{ Items = $items; Live = $live; Index = $index; Document = $Doc }
}

function Complete-WtMemoBackgroundIndex($Items, $Folders, $CachePath, $Context) {
    Initialize-WtMemoWorker $Context
    $cache = Read-WtCacheFile $CachePath
    $index = New-WtMemoIndex $Items -Folders $Folders -Cache $cache
    Get-WtMemoCachedLinks $index $cache
    Initialize-WtMemoLinks $index
    $entries = [hashtable]::new([StringComparer]::Ordinal)
    $c = $index.Columns
    for ($i = 0; $i -lt $c.Id.Count; $i++) {
        if ($c.Alive[$i]) { $entries[$c.Id[$i]] = @{
            Fingerprint = $c.Fingerprint[$i]; ChecklistCount = $c.ChecklistCount[$i]; FolderPath = $c.FolderPath[$i]
            HasLink = $c.HasLink[$i]; Outgoing = @($c.Outgoing[$i]) } }
    }
    Write-WtCacheFile $CachePath @{ Version = 2; Entries = $entries }
    $index
}

function Start-WtMemoBackgroundIndex {
    param([object[]]$Items, [object[]]$Folders, [scriptblock]$OnDone, $Context)
    Start-WtWork -Script { param($items, $folders, $cachePath, $context) Complete-WtMemoBackgroundIndex $items $folders $cachePath $context } `
        -ArgumentList $Items, $Folders, (Get-WtStorePath 'memo-index-cache'), $script:memoWorkerContext `
        -Functions $script:memoWorkerFunctions -Session Default -OnDone $OnDone -Context $Context
}

function Register-WtMemoPreparation {
    $recordModule = (Get-Command ConvertFrom-WtStamp).Module
    $markdownModule = (Get-Command ConvertTo-WtMarkdownModel).Module
    $recordFunctions = & $recordModule { Get-Command Get-WtField, Test-WtRecordObject, Test-WtDeleted, ConvertFrom-WtWhole, ConvertFrom-WtStamp, ConvertFrom-WtLegacyStamp, ConvertFrom-WtLegacyDate, ConvertFrom-WtLegacyTime, Get-WtStamp }
    $markdownFunctions = & $markdownModule { Get-Command -ListImported -CommandType Function ConvertTo-WtMarkdownModel, Get-WtMarkdownPipeline, ConvertFrom-WtMd*, Get-WtMdLines, Add-WtMdText, Add-WtMdPlain, Get-WtMdLinkKind, New-WtMdLinkModel, New-WtMdImageModel, Get-WtMdInlineText, Get-WtMdBlocksText, Get-WtMdAnchorKey }
    $script:memoWorkerContext = & $recordModule {
        $values = @{}
        foreach ($name in 'inv', 'ko', 'stampFormat', 'minYear', 'maxYear', 'legacyDates', 'legacyTimes', 'legacyTimesKo', 'legacyStamps', 'legacyStampsKo') { $values[$name] = $ExecutionContext.SessionState.PSVariable.GetValue("script:$name") }
        $values
    }
    $markdownContext = & $markdownModule { @{ callouts = $script:callouts; obsidianRe = $script:obsidianRe; imageExt = $script:imageExt } }
    foreach ($name in $markdownContext.Keys) { $script:memoWorkerContext[$name] = $markdownContext[$name] }
    $script:memoWorkerContext.checkLine = $script:checkLine
    $script:memoWorkerContext.memoInv = $script:memoInv
    $script:memoWorkerContext.memoLinkHint = $script:memoLinkHint
    $script:memoWorkerContext.memoIndexOrderFactory = $script:memoIndexOrderFactory
    $script:memoWorkerContext.memoDetachedFactory = $script:memoDetachedFactory
    $script:memoWorkerContext.memoLiveFactory = $script:memoLiveFactory
    $script:memoWorkerFunctions = @(Get-Command New-WtMemoIndex, Set-WtMemoIndexEntry, Update-WtMemoIndexOrder, Get-WtMemoIndexedTime, Get-WtMemoDefaultFolders,
        Get-WtMemoChecklistItems, Get-WtMemoFolderMap, Get-WtMemoPathParts, Get-WtMemoFolderParentId, Set-WtMemoIndexFolders,
        New-WtMemoStringSet, Get-WtMemoLinkInfo, Initialize-WtMemoLinks, Update-WtMemoBacklinks, Get-WtMemoIndexEntries, Set-WtMemoIndexProperties,
        Initialize-WtMemoWorker, Get-WtMemoCachedLinks, Complete-WtMemoBackgroundIndex, Get-WtMemoDetachedItems, Get-WtMemoLiveItems, Read-WtCacheFile, Write-WtCacheFile) + @($recordFunctions) + @($markdownFunctions)
    Register-WtStorePreparation -Name 'memo' -Prepare (Get-Command New-WtMemoPreparedData) -Functions $script:memoWorkerFunctions -Context $script:memoWorkerContext -CacheName 'memo-index-cache'
}

$script:memoNewExpression = [Linq.Expressions.Expression].GetMethod('New', [type[]]@([Reflection.ConstructorInfo], [Collections.Generic.IEnumerable[Linq.Expressions.Expression]])).CreateDelegate(
        [Func[Reflection.ConstructorInfo, Collections.Generic.IEnumerable[Linq.Expressions.Expression], Linq.Expressions.NewExpression]])
Initialize-WtMemoViewFactories
Initialize-WtMemoIndexOrderFactory
Register-WtMemoPreparation

Export-ModuleMember -Function Get-WtMemoChecklistItems, Set-WtMemoIndexFolders, ConvertFrom-WtMemoQuery, ConvertTo-WtMemoQuery, New-WtMemoIndex, Update-WtMemoIndex, Add-WtMemoIndexEntries, Find-WtMemo, Get-WtMemoResultRows, Step-WtMemoLinks, Test-WtMemoQueryLinks,
    Get-WtMemoFolderMap, Set-WtMemoFolder, Set-WtMemoPinned, Set-WtMemoArchived, Get-WtMemoFolders, Save-WtMemoFolders, Get-WtMemoFolderPath, Get-WtMemoFolderDescendants, Add-WtMemoFolder, Rename-WtMemoFolder, Move-WtMemoFolder, Remove-WtMemoFolder, Set-WtMemoOpened,
    Get-WtMemoDeleted, Get-WtMemoViews, Save-WtMemoView, Set-WtMemoViewDeleted, Open-WtMemoStore, Save-WtMemoDataItems, Start-WtMemoBackgroundIndex, Get-WtMemoLookupData, New-WtMemoViewRows, Get-WtMemoUpdatedOrder, Get-WtMemoLiveItems, Get-WtMemoInitialOrder, Set-WtMemoIndexProperties, Find-WtMemoQuickData, Get-WtMemoIdArray, Get-WtMemoDetachedItems
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\memo\MemoData.psm1 끝 ----

# ---- addons\memo\MemoEditor.psm1 ----
New-Module -Name 'WorkTool.addon.memo.MemoEditor' -ScriptBlock {
# 메모 편집기. 메모 화면의 칸(pane)마다 하나씩 만든다. 화면 배치 · 탭 · 저장은 Memo.psm1이 하고, 여기는 본문 한 칸만 맡는다.
#
# 모드
#   live    Obsidian처럼 그린 글 위에서 바로 고친다. 고치는 블록만 원문으로 보인다(섬)
#   source  원문(마크다운 그대로)
#   read    읽기 전용으로 그린 글
#
# 쓰는 법 (Memo.psm1)
#   $ed = New-WtMemoEditor -OnChanged { param($ed) ... } -OnLeave { param($ed) ... } `
#           -OnLink { param($ed, $link, $how) ...; $true } -OnTitles { param($ed, $prefix) ... }
#   $ed.Root를 화면에 넣는다
#   Set-WtMemoEditorText $ed $text      불러오기 (OnChanged를 부르지 않는다. 실행 취소 기록을 비운다)
#   Get-WtMemoEditorText $ed            지금 글 전체
#   Set-WtMemoEditorMode $ed 'live'     모드 바꾸기 (글은 그대로)
#   Set-WtMemoEditorEnabled $ed $false  메모가 없을 때
#   Set-WtMemoEditorFocus $ed [-End]    포커스 (커서는 마지막 자리, -End면 글 끝)
#   Get-WtMemoEditorState $ed / Set-WtMemoEditorState $ed $state   탭을 오갈 때 커서 · 스크롤 기억
#   Set-WtMemoEditorSide $ed $side      글 좌우 여백 (스크롤 막대는 칸 끝에 남는다)
#   Show-WtMemoEditorLine $ed $line     그 줄을 보기 맨 위로 (목차)
#
# 알림
#   OnChanged  사용자가 글을 고쳤을 때
#   OnLeave    편집기 밖으로 포커스가 나갈 때 (저장)
#   OnLink     링크 · [[위키 링크]] · #태그를 눌렀을 때. $how = 'here' | 'tab'(Ctrl) | 'side'(Ctrl+Alt). 처리했으면 $true
#   OnTitles   [[ 자동 완성 후보. 메모 제목 문자열 배열을 돌려준다
#
# 실시간(live) 모드의 짜임
#   - 글은 줄 목록($ed.Lines)으로 들고, Get-WtMarkdownUnits로 블록(단위)을 나눠 단위마다 Section 하나로 그린다.
#   - 커서가 있는 단위만 BlockUIContainer 안의 TextBox(섬)로 바꿔 원문을 고친다. 한글 입력 · 선택 · 붙여넣기는 TextBox 그대로다.
#   - 섬 밖으로 나가면(↑↓←→ · 클릭) 고친 줄을 되돌려 넣고 바뀐 단위만 다시 그린다(그린 Section은 원문이 같으면 다시 쓴다).
#   - 섬에서 줄 수가 바뀌어(Enter · 붙여넣기 · 줄 지우기) 단위가 여럿이 되면, 조합이 끝난 뒤 커서가 있는 단위만 남기고 나머지는 바로 그린다(섬 나누기).
#     빈 줄에 선 섬은 빈 줄만 덮는다.
#   - 목록 항목은 그 자리에서 고친다(항목 섬): 섬이 한 줄짜리 목록 항목 하나만 덮으면 표지 · 들여쓰기(앞머리)는 섬이 따로 들고
#     입력칸에는 글만 둔다. 화면에는 표지 보기(그린 항목과 같은 목록 부품)가 표지를 그린 그대로 보인다. Tab · Shift+Tab · 빈 안쪽 항목의 Enter ·
#     글 맨 앞 Backspace는 섬을 넓히지 않고 줄 목록에서 바로 고친 뒤 둘레만 다시 나눈다. 자세한 약속은 「실시간: 섬」 머리 주석.
#   - 실행 취소는 편집기가 따로 든다(글 전체 + 커서 자리). 섬을 옮겨 다녀도 이어진다.
#
# 이벤트 처리기는 나중에 불리므로 보낸 요소($s)의 Tag(= $ed, 보기는 Tag.Editor)와 $script: 변수만 쓴다.

$ErrorActionPreference = 'Stop'

$script:editors = [Collections.Generic.List[WeakReference]]::new()
$script:undoPause = [TimeSpan]::FromMilliseconds(1200)   # 이만큼 쉬었다 치면 실행 취소 단위를 새로 나눈다
$script:undoLimit = 200
$script:textInset = 2   # 입력칸(TextBox) 안 글자가 안쪽 여백에서 더 들어가는 폭(WPF 글자 상자 기본 2). 빈 본문 예시 글자를 첫 글자 자리에 맞춘다
Register-WtSettingDefault 'memo.find.case' $false
Register-WtSettingDefault 'memo.find.regex' $false
Register-WtSettingDefault 'memo.numberStyle' 'plain'
foreach ($key in 'ui.bodyLine', 'ui.bodyWidth', 'ui.paragraphGap') { Register-WtSettingDefault $key 'm' }

function Set-WtMemoBodyStyle($Ed) {
    $outline = (Get-WtSetting 'memo.numberStyle') -ceq 'outline'
    $gap = Get-WtBodyParagraphMargin
    foreach ($v in $Ed.Live, $Ed.ReadView) {
        if (!$v) { continue }
        $v.Tag.Outline = $outline
        $v.Tag.ParagraphMargin = $gap
    }
}

# ---- 만들기
function Initialize-WtMemoSource($ed) {
    $box = [Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Editor'
    $box.Tag = $ed
    $ed.SourceUndoAt = [datetime]::MinValue
    $box.IsInactiveSelectionHighlightEnabled = $true   # 찾기 칸에 포커스가 있어도 찾은 곳이 보이게
    $box.Add_TextChanged({
            param($s, $e)
            $ed = $s.Tag
            if ($ed.Loading) { return }
            $ed.SourceUndoAt = [datetime]::UtcNow + $script:undoPause
            Invoke-WtMemoEditorChanged $ed
        })
    Add-WtMemoBoxHandlers $box
    $box.Visibility='Collapsed'; $ed.Body.Children.Insert(0,$box)
    $ed.SourceBox = $box
    Register-WtKeyOwner $box 'Ctrl+B'
    Set-WtMemoEditorSide $ed $ed.Side
}
function Initialize-WtMemoReader($ed) {
    $view = New-WtMarkdownView -Scroll -BaseDir (Get-WtDataRoot) -OnLink { param($link, $st) Invoke-WtMemoEditorLink $link $st } -OnTask { param($line, $el) Invoke-WtMemoTaskClick $line $el }
    Set-WtStyle $view 'Memo.View'   # 문서 면: 바깥 포커스 네모 없음 (11-22 실사용 16)
    $view.Tag.Editor = $ed
    $view.IsInactiveSelectionHighlightEnabled = $true
    $view.Visibility='Collapsed'; $ed.Body.Children.Insert($ed.Body.Children.IndexOf($ed.Hint),$view)
    $ed.ReadView = $view
    Set-WtMemoBodyStyle $ed
    Set-WtMemoEditorSide $ed $ed.Side
}
function Initialize-WtMemoFindBar($ed) {
    $bar=New-WtMemoFindBar $ed
    [Windows.Controls.DockPanel]::SetDock($bar,'Top')
    $ed.Root.Children.Insert(0,$bar)
    Set-WtMemoEditorSide $ed $ed.Side
}
function New-WtMemoEditor {
    param([scriptblock]$OnChanged, [scriptblock]$OnLeave, [scriptblock]$OnLink, [scriptblock]$OnTitles)
    [void](Get-WtStyleDictionary Editor)
    $ed = @{
        Mode = 'live'; Lines = [Collections.Generic.List[string]]::new(); NewLine = "`r`n"
        Enabled = $true; Loading = $false; Busy = 0
        OnChanged = $OnChanged; OnLeave = $OnLeave; OnLink = $OnLink; OnTitles = $OnTitles
        Units = [Collections.Generic.List[object]]::new(); Sections = [Collections.Generic.List[object]]::new()
        Rendered = 0; RenderTimer = $null; NextListId = 1; Cache = [Collections.Generic.Dictionary[string, object]]::new()
        Island = $null; Caret = @{ Line = 0; Col = 0 }; Drag = $null
        Undo = [Collections.Generic.List[object]]::new(); Redo = [Collections.Generic.List[object]]::new()
        LastEdit = [datetime]::MinValue; IslandPrev = ''; ReadText = $null
        Composing = $false; ImePending = $null; LeavePending = $null; SplitWanted = $null; SplitQueued = $false; CaretPending = $false
    }
    $ed.Lines.Add('')
    $root = [Windows.Controls.DockPanel]::new()
    $root.Tag = $ed
    $ed.Root = $root
    $root.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoEditorKey $s $e })
    $ed.Side=0
    $ed.PSObject.Properties.Add([Management.Automation.PSScriptProperty]::new('Source',{
        if (!$this.SourceBox) { Initialize-WtMemoSource $this }
        $this.SourceBox
    }))
    $ed.PSObject.Properties.Add([Management.Automation.PSScriptProperty]::new('View',{
        if (!$this.ReadView) { Initialize-WtMemoReader $this }
        $this.ReadView
    }))
    $ed.PSObject.Properties.Add([Management.Automation.PSScriptProperty]::new('Find',{
        if (!$this.FindBar) { Initialize-WtMemoFindBar $this }
        $this.FindBar
    }))
    $body = [Windows.Controls.Grid]::new()
    Set-WtResource $body LayoutTransform 'F.BodyWidth'
    $body.Tag = $ed
    $body.Add_PreviewGotKeyboardFocus({
        param($s, $e)
        $f = $s.Tag.FindBar
        if ($f.KeepFocus -and $f.Bar.Visibility -eq 'Visible' -and $f.Bar.IsKeyboardFocusWithin) { $e.Handled = $true }
    })
    $body.Add_PreviewMouseDown({ param($s, $e) $s.Tag.FocusPending = $null; if ($s.Tag.FindBar) { $s.Tag.FindBar.KeepFocus = $false; $s.Tag.FindBar.LastMatch = $null } })
    $body.Add_PreviewDrop({ param($s, $e) $s.Tag.FocusPending = $null; if ($s.Tag.FindBar) { $s.Tag.FindBar.KeepFocus = $false } })
    [void]$root.Children.Add($body)
    $ed.Body = $body

    $dataRoot = Get-WtDataRoot
    $live = New-WtMarkdownView -Scroll -BaseDir $dataRoot -OnLink { param($link, $st) Invoke-WtMemoEditorLink $link $st } -OnTask { param($line, $el) Invoke-WtMemoTaskClick $line $el }
    Set-WtStyle $live 'Memo.View'   # 문서 면: 바깥 포커스 네모 없음
    $live.Tag.Editor = $ed
    $live.Tag.TableFocus = $false   # 누름은 이 보기가 받아 섬을 연다. 표 칸 안 상자가 포커스를 가져가면 치는 글이 갈 곳을 잃는다
    $live.Tag.TableKey = { param($holder) Get-WtMemoTableKey $holder }   # 섬을 열고 닫거나 다시 그려도 표마다 가로 위치를 기억한다
    $live.IsUndoEnabled = $false
    $live.Add_PreviewMouseLeftButtonDown({ param($s, $e) Invoke-WtMemoLiveMouseDown $s $e })
    $live.Add_PreviewMouseMove({ param($s, $e) Invoke-WtMemoLiveMouseMove $s $e })
    $live.Add_PreviewMouseLeftButtonUp({ param($s, $e) Invoke-WtMemoLiveMouseUp $s $e })
    $live.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoLiveKey $s $e })
    $live.Cursor = [Windows.Input.Cursors]::IBeam
    [void]$body.Children.Add($live)
    $ed.Live = $live
    Add-WtMemoContextMenu $live $ed
    Set-WtMarkdownText $live ''

    Set-WtMemoBodyStyle $ed

    $island = [Windows.Controls.TextBox]::new()
    Set-WtStyle $island 'Memo.Island'
    $island.Tag = $ed
    $island.IsUndoEnabled = $false
    $island.IsInactiveSelectionHighlightEnabled = $true
    $island.IsReadOnly = $false
    $island.Add_TextChanged({
            param($s, $e)
            $ed = $s.Tag
            if ($ed.Loading -or -not $ed.Island) { return }
            $prev = $ed.IslandPrev
            Add-WtMemoTypingUndo $ed
            $ed.IslandPrev = $s.Text
            Invoke-WtMemoEditorChanged $ed
            if ($ed.Island.Last -lt $ed.Island.First) { Update-WtMemoSpacing $ed ($ed.Island.First - 1) ($ed.Island.Last + 1) }
            if (Test-WtMemoLineChange $prev $s.Text $e.Changes) { Request-WtMemoIslandSplit $ed }
            elseif (Test-WtMemoItemLeadChange $ed $s.Text) { Request-WtMemoIslandSplit $ed }
        })
    Add-WtMemoBoxHandlers $island
    $island.Add_PreviewMouseWheel({ param($s, $e) Invoke-WtMemoIslandWheel $s $e })
    $ed.IslandBox = $island
    $panel = [Windows.Controls.Grid]::new()
    $panel.Tag = $ed
    $panel.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $panel.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $panel.ColumnDefinitions[0].Width = [Windows.GridLength]::new(0)
    $marker = New-WtMarkdownItemMarker
    $marker.Visibility = 'Collapsed'
    [Windows.Controls.Grid]::SetColumnSpan($marker, 2)
    [Windows.Controls.Grid]::SetColumn($island, 1)
    [void]$panel.Children.Add($marker)
    [void]$panel.Children.Add($island)
    $ed.IslandPanel = $panel
    $ed.IslandMarker = $marker
    $hint = New-WtText '내용을 입력하세요' 'Memo.BodyHint'
    [void]$body.Children.Add($hint)
    $ed.Hint = $hint
    $root.Add_LostKeyboardFocus({
            param($s, $e)
            Request-WtMemoEditorLeave $s.Tag $e.NewFocus -OldFocus $e.OldFocus
        })
    Register-WtKeyOwner $island 'Ctrl+B'
    for ($i = $script:editors.Count - 1; $i -ge 0; $i--) { if (-not $script:editors[$i].IsAlive) { $script:editors.RemoveAt($i) } }
    $script:editors.Add([WeakReference]::new($ed))
    Update-WtMemoEditorMode $ed
    $ed
}

function Test-WtMemoEditorHasFocus($Ed, $Focus) {
    if ($Ed.Root.IsKeyboardFocusWithin) { return $true }
    $owner = $Focus
    while ($owner -and $owner -isnot [Windows.Controls.ContextMenu]) { $owner = [Windows.LogicalTreeHelper]::GetParent($owner) }
    if ($owner -and [object]::ReferenceEquals($owner.Tag, $Ed)) { return $true }
    $Ed.IslandBox.ContextMenu.IsOpen -or $Ed.Live.ContextMenu.IsOpen -or $Ed.SourceBox.ContextMenu.IsOpen
}

function Request-WtMemoEditorLeave($Ed, $NewFocus, [switch]$MenuClosed, $OldFocus) {
    if ($Ed.Busy) { return }
    if (-not $MenuClosed) {
        if (Test-WtMemoEditorHasFocus $Ed $NewFocus) { return }
        if ($NewFocus) { $Ed.FocusPending = $null }
    }
    if ($Ed.LeavePending -and [object]::ReferenceEquals($Ed.LeavePending.Island, $Ed.Island)) { return }
    $request = @{ Editor = $Ed; Island = $Ed.Island; FromBox = [object]::ReferenceEquals($OldFocus, $Ed.IslandBox) }
    $Ed.LeavePending = $request
    [void]$Ed.Root.Dispatcher.BeginInvoke([Action[object]] {
        param($leave)
        $ed = $leave.Editor
        if (-not [object]::ReferenceEquals($ed.LeavePending, $leave)) { return }
        $ed.LeavePending = $null
        if (-not [object]::ReferenceEquals($ed.Island, $leave.Island)) { return }
        if ($ed.Busy -or (Test-WtMemoEditorHasFocus $ed ([Windows.Input.Keyboard]::FocusedElement))) {
            if ($ed.SplitWanted) { Request-WtMemoIslandSplit $ed }
            return
        }
        $window = Get-WtMemoEditorWindow $ed
        if ($ed.Island -and $leave.FromBox -and $window -and -not $window.IsActive -and $ed.Root.IsVisible) {
            Request-WtMemoWindowReturn $ed $window
        } elseif ($ed.Island) { Close-WtMemoIsland $ed }
        if ($ed.OnLeave) { & $ed.OnLeave $ed }
    }, [Windows.Threading.DispatcherPriority]::Background, [object[]]@($request))
}

function Get-WtMemoEditorWindow($Ed) { [Windows.Window]::GetWindow($Ed.Root) }

function Request-WtMemoWindowReturn($Ed, $Window) {
    $pending = @{ Editor = $Ed; Island = $Ed.Island; Window = $Window }
    $resume = [Action[object]] {
        param($request)
        $editor = $request.Editor
        if (-not [object]::ReferenceEquals($editor.Island, $request.Island) -or $editor.Busy -or
            -not $editor.Root.IsVisible -or -not $editor.Root.IsEnabled -or -not $request.Window.IsActive -or
            -not [object]::ReferenceEquals((Get-WtMemoEditorWindow $editor), $request.Window)) { return }
        $focus = [Windows.Input.Keyboard]::FocusedElement
        if (-not $focus -or [object]::ReferenceEquals($focus, $request.Window) -or [object]::ReferenceEquals($focus, $editor.Live)) {
            [void]$editor.IslandBox.Focus()
        } elseif (-not (Test-WtMemoEditorHasFocus $editor $focus)) {
            Close-WtMemoIsland $editor
            return
        }
        if ($editor.SplitWanted) { Request-WtMemoIslandSplit $editor }
    }
    $pending.Handler = [EventHandler]{
        param($sender, $eventArgs)
        $sender.Remove_Activated($pending.Handler)
        [void]$sender.Dispatcher.BeginInvoke($resume, [Windows.Threading.DispatcherPriority]::Input, [object[]]@($pending))
    }.GetNewClosure()
    $Window.Add_Activated($pending.Handler)
}

function Add-WtMemoBoxHandlers($Box) {
    Add-WtMemoContextMenu $Box $Box.Tag
    $Box.Add_PreviewKeyDown({
        param($s, $e)
        $ed = $s.Tag
        if ($e.Key -ge [Windows.Input.Key]::A -and $e.Key -le [Windows.Input.Key]::Z -and -not ((Get-WtMemoEditorModifiers) -band 'Control')) {
            $ed.BacktickPair = $null
            return
        }
        if ($ed.Suggest.Popup.IsOpen) { Invoke-WtMemoSuggestKey $s $e }
        if (-not $e.Handled -and $s -eq $ed.IslandBox) { Invoke-WtMemoIslandKey $s $e }
        if (-not $e.Handled) { Invoke-WtMemoBoxKey $s $e }
    })
    $Box.Add_TextChanged({ param($s, $e) if (-not $s.Tag.Loading) { Update-WtMemoSuggest $s }; $s.Tag.BacktickPair = $null })
    $Box.Add_SelectionChanged({ param($s, $e) if ($s.Tag.Suggest.Popup.IsOpen) { Update-WtMemoSuggest $s }; $s.Tag.BacktickPair = $null })
    $Box.Add_LostKeyboardFocus({ param($s, $e) Hide-WtMemoSuggest $s.Tag })
    $Box.Add_PreviewTextInput(${function:Invoke-WtMemoBoxText})
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputStartHandler($Box, [Windows.Input.TextCompositionEventHandler] {
        param($s, $e)
        $ed = $s.Tag
        if ($s -eq $ed.SourceBox -and [datetime]::UtcNow -gt $ed.SourceUndoAt) { $s.LockCurrentUndoUnit() }
        $ed.Composing = $true; $ed.BacktickPair = $null
    })
    $Box.AddHandler([Windows.Input.TextCompositionManager]::PreviewTextInputEvent, [Windows.Input.TextCompositionEventHandler] {
        param($s, $e)
        $s.Tag.Composing = $false
        if ($s.Tag.ImePending) { Request-WtMemoImeCompletion $s.Tag.ImePending }
        elseif ($s.Tag.SplitWanted) { Request-WtMemoIslandSplit $s.Tag }
    }, $true)
    $Box.Add_LostKeyboardFocus({
        param($s, $e)
        $ed = $s.Tag
        $ed.Composing = $false; $ed.ImePending = $null; $ed.BacktickPair = $null
        if ($ed.SplitWanted) { Request-WtMemoIslandSplit $ed }
    })
    [Windows.DataObject]::AddPastingHandler($Box, [Windows.DataObjectPastingEventHandler] { param($s, $e) Invoke-WtMemoBoxPaste $s $e })
    $Box.AllowDrop = $true
    $Box.Add_PreviewDragOver({ param($s, $e) Invoke-WtMemoBoxDragOver $s $e })
    $Box.Add_PreviewDrop({ param($s, $e) Invoke-WtMemoBoxDrop $s $e })
}

function New-WtMemoContextItem($Ed, [string]$Text, [string]$Action, [string]$Keys, [int]$Icon) {
    $item = New-WtMenuItem $Text { param($v) Invoke-WtMemoContextAction $v.Ed $v.Action } @{ Ed = $Ed; Action = $Action } -Icon $Icon
    $item.InputGestureText = $Keys
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
    $item
}

function Add-WtMemoContextMenu($Target, $Ed) {
    $menu = New-WtHomePinContextMenu
    $menu.Tag = $Ed
    foreach ($spec in @(@('잘라내기', 'Cut', 'Ctrl+X', 0xE8C6), @('복사', 'Copy', 'Ctrl+C', 0xE8C8), @('붙여넣기', 'Paste', 'Ctrl+V', 0xE77F),
            @('서식 없이 붙여넣기', 'PastePlain', 'Ctrl+Shift+V', 0xF0E3))) {
        [void]$menu.Items.Add((New-WtMemoContextItem $Ed @spec))
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    $format = New-WtSubmenuItem '서식' -Icon 0xE8D2
    $format.Tag = @{ Value = @{ Ed = $Ed; Action = 'Format' } }
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($format, $true)
    foreach ($spec in @(@('굵게', 'Bold', 'Ctrl+B', 0xE8DD), @('기울임', 'Italic', 'Ctrl+I', 0xE8DB), @('취소선', 'Strike', 'Alt+Shift+5', 0xEDE0),
            @('인라인 코드', 'Code', 'Ctrl+Shift+`', 0xE943), @('링크', 'Link', 'Ctrl+K', 0xE71B), @('할 일', 'Task', 'Ctrl+L', 0xE73A))) {
        [void]$format.Items.Add((New-WtMemoContextItem $Ed @spec))
    }
    [void]$menu.Items.Add($format)
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMemoContextItem $Ed '모두 선택' 'SelectAll' 'Ctrl+A' 0xE8B3))
    $Target.ContextMenu = $menu
    $Target.Add_ContextMenuOpening({ param($s, $e) Update-WtMemoContextMenu $s.ContextMenu })
    $menu.Add_Closed({
            param($s, $e)
            Request-WtMemoEditorLeave $s.Tag $null -MenuClosed
        })
}

function Update-WtMemoContextMenu($Menu) {
    $ed = $Menu.Tag
    $selected = [bool](Get-WtMemoSelectedText $ed)
    $paste = $image = $false
    try {
        $paste = [Windows.Clipboard]::ContainsText()
        $image = [Windows.Clipboard]::ContainsImage() -or [Windows.Clipboard]::ContainsData('PNG') -or
            ([Windows.Clipboard]::ContainsFileDropList() -and [bool](Get-WtMemoImageFile ([Windows.Clipboard]::GetDataObject())))
    } catch { }
    $hasText = [bool](Get-WtMemoEditorText $ed)
    foreach ($item in @($Menu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] })) {
        $action = [string]$item.Tag.Value.Action
        $allowed, $reason = switch ($action) {
            'Cut' { ($ed.Enabled -and $selected), '글을 먼저 선택하세요' }
            'Copy' { $selected, '글을 먼저 선택하세요' }
            'Paste' { ($ed.Enabled -and ($paste -or $image)), '붙여넣을 글이나 그림이 없습니다' }
            'PastePlain' { ($ed.Enabled -and $paste), '붙여넣을 글이 없습니다' }
            'SelectAll' { $hasText, '선택할 글이 없습니다' }
            default { [bool]$ed.Enabled, '' }
        }
        $item.IsEnabled = [bool]$allowed
        $item.ToolTip = if ($allowed) { $null } elseif (-not $ed.Enabled) { '메모를 먼저 선택하세요' } else { $reason }
    }
}

function Get-WtMemoFormatEdit($Box, [string]$Action) {
    $st = Get-WtMemoBoxState $Box
    switch ($Action) {
        'Bold' { Get-WtMemoWrapEdit $st '**' }
        'Italic' { Get-WtMemoWrapEdit $st '*' }
        'Strike' { Get-WtMemoWrapEdit $st '~~' }
        'Code' { Get-WtMemoWrapEdit $st '`' }
        'Link' { Get-WtMemoLinkEdit $st }
        'Task' { Get-WtMemoTaskEdit $st }
    }
}

function Invoke-WtMemoContextAction($Ed, [string]$Action) {
    if ($Ed.Mode -eq 'live') {
        if ($Action -eq 'SelectAll') {
            $Ed.Busy++
            try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
            Open-WtMemoIsland $Ed 0 $Ed.Lines.Count 0 0 ($Ed.Lines.Count - 1) $Ed.Lines[-1].Length
            return
        }
        if (-not $Ed.Island) { Open-WtMemoIslandAt $Ed $Ed.Caret.Line $Ed.Caret.Col }
        $box = $Ed.IslandBox
    } else { $box = $Ed.Source }
    if ($Action -eq 'SelectAll') { $box.SelectAll(); return }
    [void]$box.Focus()
    switch ($Action) {
        'Cut' { $box.Cut() }
        'Copy' { $box.Copy() }
        'Paste' { if (-not (Invoke-WtMemoImagePaste $box)) { $box.Paste() } }
        'PastePlain' { Invoke-WtMemoPlainPaste $box }
        default {
            try { [void](Invoke-WtMemoBoxEdit $box (Get-WtMemoFormatEdit $box $Action)) } catch { Show-WtError $_ '메모 편집' }
        }
    }
}

function Invoke-WtMemoEditorChanged($Ed) {
    Update-WtMemoBodyHint $Ed
    if ($Ed.FindBar.Bar.Visibility -eq 'Visible') { Request-WtMemoFindRecount $Ed }
    if ($Ed.OnChanged) { & $Ed.OnChanged $Ed }
}

function Invoke-WtMemoEditorLink($Link, $St) {
    $ed = if ($St -is [hashtable] -and $St.Editor) { $St.Editor } else { Find-WtMemoEditorFrom ([Windows.Input.Mouse]::DirectlyOver) }
    if (-not $ed -or -not $ed.OnLink) { return $false }
    $mods = [Windows.Input.Keyboard]::Modifiers
    $how = if (($mods -band 'Control') -and ($mods -band 'Alt')) { 'side' } elseif ($mods -band 'Control') { 'tab' } else { 'here' }
    $r = & $ed.OnLink $ed $Link $how | Select-Object -Last 1
    $r -eq $true
}

function Invoke-WtMemoTaskClick([int]$Line, $El) {
    $ed = Find-WtMemoEditorFrom $El
    if (-not $ed -or -not $ed.Enabled) { return }
    $target = $Line - 1
    if ($ed.Mode -eq 'live') {
        $sec = $El
        while ($sec -and -not ($sec -is [Windows.Documents.Section] -and $sec.Tag -is [hashtable] -and $sec.Tag.ContainsKey('Kind'))) {
            $sec = [Windows.LogicalTreeHelper]::GetParent($sec)
        }
        if ($sec) {
            $u = $sec.Tag
            $target = $u.Start + ($Line - 1 - $u.Base)
            $isl = $ed.Island
            if ($isl -and $u.Start -ge $isl.End) { $target += @($ed.IslandBox.Text -split "\r?\n").Count - ($isl.End - $isl.Start) }
        }
    }
    $ed.Busy++
    try {
        if ($ed.Island) { Close-WtMemoIsland $ed }
        if ($target -lt 0 -or $target -ge $ed.Lines.Count) { return }
        $text = $ed.Lines[$target]
        $m = [regex]::Match($text, '^(\s*(?:>\s*)*(?:[-*+]|\d{1,9}[.)])\s+\[)([ xX])\]')
        if (-not $m.Success) { return }
        $mark = if ($m.Groups[2].Value -eq ' ') { 'x' } else { ' ' }
        $next = $text.Substring(0, $m.Groups[2].Index) + $mark + $text.Substring($m.Groups[2].Index + 1)
        if ($ed.Mode -eq 'live') {
            Push-WtMemoUndo $ed
            $range = Get-WtMemoUnitRange $ed $target $target
            Open-WtMemoIsland $ed $range[0] $range[1] $target 0 -Raw   # 체크 표시는 앞머리 안에 있다: 원문 섬에서 바꾼다
            $box = $ed.IslandBox
            $i = Get-WtMemoIslandIndex $ed $target $m.Groups[2].Index
            $box.Select($i, 1)
            $box.SelectedText = $mark
            Close-WtMemoIsland $ed
            $ed.LastEdit = [datetime]::MinValue   # 다음에 치는 글은 따로 되돌리게
            [void]$ed.Live.Focus()
        } else {
            $sv = Get-WtMemoScroller $ed.View
            $y = if ($sv) { $sv.VerticalOffset } else { 0 }
            $ed.Lines[$target] = $next
            $ed.ReadText = $null
            Update-WtMemoRead $ed
            if ($sv) { $ed.View.UpdateLayout(); $sv.ScrollToVerticalOffset($y) }
            [void]$ed.View.Focus()
            Invoke-WtMemoEditorChanged $ed
        }
    } finally { $ed.Busy-- }
}

function Find-WtMemoEditorFrom($El) {
    while ($El) {
        if ($El -is [Windows.FrameworkElement] -and $El.Tag -is [hashtable]) {
            if ($El.Tag.ContainsKey('Editor') -and $El.Tag.Editor) { return $El.Tag.Editor }
            if ($El.Tag.ContainsKey('IslandBox')) { return $El.Tag }
        }
        $El = Get-WtMemoParent $El
    }
    $null
}

function Get-WtMemoParent($El) {
    if ($El -is [Windows.Media.Visual] -or $El -is [Windows.Media.Media3D.Visual3D]) {
        $p = [Windows.Media.VisualTreeHelper]::GetParent($El)
        if ($p) { return $p }
    }
    if ($El -is [Windows.DependencyObject]) { return [Windows.LogicalTreeHelper]::GetParent($El) }
    $null
}

# ---- 글 · 모드
function Set-WtMemoEditorText($Ed, [AllowEmptyString()][string]$Text, [string]$Mode = '') {
    $Text = [string]$Text
    $hadFocus = $Ed.Root.IsKeyboardFocusWithin -and -not $Ed.FindBar.Bar.IsKeyboardFocusWithin
    $Ed.Loading = $true
    $Ed.Busy++
    try {
        $Ed.LeavePending = $null; $Ed.ImePending = $null; $Ed.Composing = $false; $Ed.CaretPending = $false
        if ($Ed.RenderTimer) { $Ed.RenderTimer.Stop() }
        if ($Ed.IslandBox.IsKeyboardFocused) { [void]$Ed.Live.Focus() }
        if ($Mode -and $Ed.Mode -ne $Mode) {
            $Ed.Mode = $Mode
            Set-WtMemoEditorVisibility $Ed
        }
        if ($Ed.FindBar) { $Ed.FindBar.LastMatch = $null; $Ed.FindBar.NextFrom = $null; $Ed.FindBar.ReadIndex = -1 }
        Hide-WtMemoSuggest $Ed
        $Ed.NewLine = if ($Text.Contains("`r`n")) { "`r`n" } elseif ($Text.Contains("`n") -or $Text.Contains("`r")) { "`n" } else { "`r`n" }
        Set-WtMemoLines $Ed $Text
        $Ed.Undo.Clear()
        $Ed.Redo.Clear()
        $Ed.LastEdit = [datetime]::MinValue   # 불러온 뒤 처음 치는 글은 새 실행 취소 단위
        $Ed.LeftLiveText = $null
        if ($Ed.Island) { Reset-WtMemoIslandHeight $Ed; $Ed.Island.Holder.Child = $null }
        $Ed.Island = $null
        $Ed.Caret = @{ Line = 0; Col = 0 }
        $Ed.ReadText = $null
        $Ed.Cache.Clear()   # 다른 메모의 그린 블록을 붙잡고 있지 않게
        $Ed.Live.Tag.TableScroll.Clear()   # 다른 메모의 표는 가로 처음부터
        switch ($Ed.Mode) {
            'source' {
                $box=$Ed.Source; $box.IsUndoEnabled=$false
                try { $box.Text=$Text; $box.CaretIndex=0; $box.ScrollToHome() } finally { $box.IsUndoEnabled=$true }
            }
            'live' { Update-WtMemoLive $Ed; Get-WtMemoScroller $Ed.Live | ForEach-Object { $_.ScrollToHome() } }
            'read' { Update-WtMemoRead $Ed }
        }
        if ($hadFocus) {
            switch ($Ed.Mode) { 'source' { [void]$Ed.Source.Focus() } 'live' { [void]$Ed.Live.Focus() } 'read' { [void]$Ed.View.Focus() } }
        }
    } finally { $Ed.Loading = $false; $Ed.Busy-- }
    Update-WtMemoBodyHint $Ed
    if ($Ed.FindBar.Bar.Visibility -eq 'Visible') { Update-WtMemoFindCount $Ed }
}

function Set-WtMemoLines($Ed, [string]$Text) {
    $Ed.Lines.Clear()
    foreach ($l in ($Text -split "\r\n|\r|\n")) { $Ed.Lines.Add($l) }
}

function Get-WtMemoEditorText($Ed) {
    if ($Ed.Mode -eq 'source') { return [regex]::Replace([string]$Ed.Source.Text, "\r\n|\r|\n", $Ed.NewLine) }
    if ($Ed.Island) {
        $isl = $Ed.Island
        $mid = @((Get-WtMemoIslandText $Ed) -split "\r?\n")
        $before = if ($isl.Start -gt 0) { @($Ed.Lines.GetRange(0, $isl.Start)) } else { @() }
        $after = if ($isl.End -lt $Ed.Lines.Count) { @($Ed.Lines.GetRange($isl.End, $Ed.Lines.Count - $isl.End)) } else { @() }
        return (@($before) + @($mid) + @($after)) -join $Ed.NewLine
    }
    @($Ed.Lines) -join $Ed.NewLine
}

function Set-WtMemoEditorMode($Ed, [ValidateSet('live', 'source', 'read')][string]$Mode, [switch]$NoFocus) {
    if ($Ed.Mode -eq $Mode) { return }
    $hadFocus = $Ed.Root.IsKeyboardFocusWithin
    $Ed.Busy++
    try {
        $Ed.LeavePending = $null; $Ed.ImePending = $null; $Ed.Composing = $false
        if ($Ed.Island) { Close-WtMemoIsland $Ed -NoRender }
        $text = Get-WtMemoEditorText $Ed
        $norm = $text.Replace("`r`n", "`n").Replace("`r", "`n")
        if ($Ed.Mode -eq 'live') { $Ed.LeftLiveText = $norm }
        elseif ($Mode -eq 'live' -and $null -ne $Ed.LeftLiveText -and $Ed.LeftLiveText -cne $norm) {
            Add-WtMemoUndoEntry $Ed @{ Text = $Ed.LeftLiveText; Line = $Ed.Caret.Line; Col = $Ed.Caret.Col }
            $Ed.LastEdit = [datetime]::MinValue
        }
        $Ed.Mode = $Mode
        $Ed.Loading = $true
        try {
            Set-WtMemoLines $Ed $text
            if ($Mode -eq 'source') { $Ed.Source.Text = $text }
        } finally { $Ed.Loading = $false }
        Update-WtMemoEditorMode $Ed
    } finally { $Ed.Busy-- }
    if ($hadFocus -and -not $NoFocus) { Set-WtMemoEditorFocus $Ed }
}

function Update-WtMemoEditorMode($Ed) {
    switch ($Ed.Mode) {
        'live' { Update-WtMemoLive $Ed }
        'read' { Update-WtMemoRead $Ed }
    }
    Set-WtMemoEditorVisibility $Ed
    Update-WtMemoBodyHint $Ed
}

function Set-WtMemoEditorVisibility($Ed) {
    if ($Ed.Mode -eq 'source') { $Ed.Source.Visibility='Visible' }
    elseif ($Ed.SourceBox) { $Ed.SourceBox.Visibility='Collapsed' }
    if ($Ed.Mode -eq 'read') { $Ed.View.Visibility='Visible' }
    elseif ($Ed.ReadView) { $Ed.ReadView.Visibility='Collapsed' }
    $Ed.Live.Visibility = if ($Ed.Mode -eq 'live') { 'Visible' } else { 'Collapsed' }
}

function Update-WtMemoRead($Ed) {
    $text = @($Ed.Lines) -join "`n"
    if ($Ed.ReadText -ceq $text -and -not $Ed.View.Tag.Error) { return }
    Set-WtMarkdownText $Ed.View $text
    $Ed.ReadText = $text
}

function Set-WtMemoEditorEnabled($Ed, [bool]$Enabled) {
    $Ed.Enabled = $Enabled
    $Ed.Root.IsEnabled = $Enabled
    Update-WtMemoBodyHint $Ed
}

function Set-WtMemoEditorFocus($Ed, [switch]$End) {
    switch ($Ed.Mode) {
        'read' { [void]$Ed.View.Focus() }
        'source' {
            if ($End) { $Ed.Source.CaretIndex = $Ed.Source.Text.Length }
            [void]$Ed.Source.Focus()
        }
        'live' {
            if ($End) {
                if ($Ed.Island) { $Ed.Busy++; try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- } }
                $last = $Ed.Lines.Count - 1
                $Ed.Caret = @{ Line = $last; Col = $Ed.Lines[$last].Length }
            }
            if ($Ed.Island) { [void]$Ed.IslandBox.Focus(); return }
            Open-WtMemoIslandAt $Ed $Ed.Caret.Line $Ed.Caret.Col
        }
    }
}

function Get-WtMemoEditorState($Ed) {
    $sv = Get-WtMemoScroller $(if ($Ed.Mode -eq 'live') { $Ed.Live } elseif ($Ed.Mode -eq 'read') { $Ed.View } else { $Ed.Source })
    if ($Ed.Mode -eq 'live' -and $Ed.Island) { $Ed.Caret = Get-WtMemoIslandCaret $Ed }
    if ($Ed.Mode -eq 'source') {
        $b = $Ed.Source
        $parts = @($b.Text.Substring(0, $b.CaretIndex) -split "\r?\n")
        $Ed.Caret = @{ Line = $parts.Count - 1; Col = $parts[$parts.Count - 1].Length }
    }
    @{ Line = $Ed.Caret.Line; Col = $Ed.Caret.Col; Scroll = $(if ($sv) { $sv.VerticalOffset } else { 0 }) }
}

function Set-WtMemoEditorState($Ed, $State) {
    if (-not $State) { return }
    if ($null -ne $State.Line) {
        $lines = if ($Ed.Mode -eq 'source') { @($Ed.Source.Text -split "\r?\n") } else { @($Ed.Lines) }
        $line = [Math]::Max(0, [Math]::Min([int]$State.Line, $lines.Count - 1))
        $Ed.Caret = @{ Line = $line; Col = [Math]::Max(0, [Math]::Min([int]$State.Col, $lines[$line].Length)) }
        if ($Ed.Mode -eq 'source') {
            $nl = if ($Ed.Source.Text.Contains("`r`n")) { 2 } else { 1 }
            $idx = 0
            for ($i = 0; $i -lt $line; $i++) { $idx += $lines[$i].Length + $nl }
            $Ed.Source.CaretIndex = $idx + $Ed.Caret.Col
        }
    }
    $target = if ($Ed.Mode -eq 'live') { $Ed.Live } elseif ($Ed.Mode -eq 'read') { $Ed.View } else { $Ed.Source }
    $scroll = [double]$State.Scroll
    if ($Ed.Mode -eq 'live') {
        Complete-WtMemoRender $Ed (Find-WtMemoUnitIndex $Ed $Ed.Caret.Line)
        $sv = Get-WtMemoScroller $target
        $target.UpdateLayout()
        while ($sv -and $Ed.Rendered -lt $Ed.Units.Count -and $sv.ExtentHeight -lt $scroll + $sv.ViewportHeight) {
            Complete-WtMemoRender $Ed ($Ed.Rendered + 20)
            $target.UpdateLayout()
        }
        if ($Ed.Live.IsKeyboardFocused -and -not $Ed.Island) { Open-WtMemoIslandAt $Ed $Ed.Caret.Line $Ed.Caret.Col }
    } else {
        $target.UpdateLayout()
    }
    $sv = Get-WtMemoScroller $target
    if ($sv) { $sv.ScrollToVerticalOffset($scroll) }
}

function Set-WtMemoEditorSide($Ed, [double]$Side) {
    $Ed.Side=$Side
    $padding=[Windows.Thickness]::new($Side,0,$Side,0)
    if ($Ed.SourceBox) { $Ed.SourceBox.Padding=$padding }
    foreach ($view in $Ed.Live, $Ed.ReadView) { if ($view) { $view.Padding = [Windows.Thickness]::new($Side - 5, 0, $Side - 5, 0) } }
    if ($Ed.FindBar) { $Ed.FindBar.Rows.Margin=$padding }
    $inset = if ($Ed.Mode -eq 'source') { $script:textInset } else { 0 }
    $Ed.Hint.Margin = [Windows.Thickness]::new($Side + $inset, 0, $Side, 0)
}

function Update-WtMemoBodyHint($Ed) {
    $empty = if ($Ed.Mode -eq 'source') { -not $Ed.Source.Text } else {
        $Ed.Lines.Count -eq 1 -and -not $Ed.Lines[0] -and (-not $Ed.Island -or -not (Get-WtMemoIslandText $Ed))
    }
    $Ed.Hint.Visibility = if ($Ed.Enabled -and $Ed.Mode -ne 'read' -and $empty) { 'Visible' } else { 'Collapsed' }
    $look = if ($Ed.Mode -eq 'source') { 'Memo.BodyHint.Source' } else { 'Memo.BodyHint' }
    if ($Ed.HintLook -cne $look) {
        Set-WtStyle $Ed.Hint $look
        $Ed.HintLook = $look
        Set-WtMemoEditorSide $Ed $Ed.Side
    }
    if ($empty -and $Ed.Mode -eq 'live') {
        if (-not $Ed.IslandLift) { $Ed.IslandLift = [Windows.Media.TranslateTransform]::new() }
        $Ed.IslandLift.Y = - (Get-WtMemoBoxLift $Ed.Hint)
        $Ed.Hint.RenderTransform = $Ed.IslandLift
    } else { $Ed.Hint.ClearValue([Windows.UIElement]::RenderTransformProperty) }
}

function Show-WtMemoEditorLine($Ed, [int]$Line) {
    $target = if ($Ed.Mode -eq 'live') { $Ed.Live } elseif ($Ed.Mode -eq 'read') { $Ed.View } else { $Ed.Source }
    $sv = Get-WtMemoScroller $target
    if (-not $sv) { return }
    if ($Line -lt 0) { $Ed.Caret = @{ Line = 0; Col = 0 }; $sv.ScrollToHome(); return }
    if ($Ed.Mode -eq 'source') {
        $lines = @($Ed.Source.Text -split "\r?\n")
        $Line = [Math]::Min($Line, $lines.Count - 1)
        $nl = if ($Ed.Source.Text.Contains("`r`n")) { 2 } else { 1 }
        $index = 0
        for ($i = 0; $i -lt $Line; $i++) { $index += $lines[$i].Length + $nl }
        $Ed.Source.CaretIndex = $index
        $Ed.Source.UpdateLayout()
        $rect = $Ed.Source.GetRectFromCharacterIndex($index)
        if (-not $rect.IsEmpty) { $sv.ScrollToVerticalOffset($sv.VerticalOffset + $rect.Top) }
        return
    }
    $Line = [Math]::Max(0, [Math]::Min($Line, $Ed.Lines.Count - 1))
    $Ed.Caret = @{ Line = $Line; Col = 0 }
    $block = $null
    if ($Ed.Mode -eq 'read') { $block = $Ed.View.Tag.HeadingBlocks[$Line + 1] }
    else {
        $Ed.Busy++
        try {
            if ($Ed.Island) { Close-WtMemoIsland $Ed }
            $unit = Find-WtMemoUnitIndex $Ed $Line
            if ($unit -lt 0) { return }
            Complete-WtMemoRender $Ed ($unit + 20)
            $block = $Ed.Sections[$unit]
        } finally { $Ed.Busy-- }
    }
    if (-not $block) { return }
    $target.UpdateLayout()
    $rect = $block.ContentStart.GetCharacterRect([Windows.Documents.LogicalDirection]::Forward)
    if (-not $rect.IsEmpty) { $sv.ScrollToVerticalOffset($sv.VerticalOffset + $rect.Top) }
}

function Get-WtMemoScroller($El) {
    if (-not $El) { return $null }
    $El.ApplyTemplate() | Out-Null
    $queue = [Collections.Generic.Queue[object]]::new()
    $queue.Enqueue($El)
    while ($queue.Count) {
        $x = $queue.Dequeue()
        if ($x -is [Windows.Controls.ScrollViewer]) { return $x }
        $n = [Windows.Media.VisualTreeHelper]::GetChildrenCount($x)
        for ($i = 0; $i -lt $n; $i++) { $queue.Enqueue([Windows.Media.VisualTreeHelper]::GetChild($x, $i)) }
    }
    $null
}

# ---- 실시간: 그리기
$script:firstPaint = [TimeSpan]::FromMilliseconds(60)   # 처음에 바로 그릴 시간
$script:renderSlice = [TimeSpan]::FromMilliseconds(16)  # 뒤에 붙일 때 한 번에 쓸 시간

function Update-WtMemoLive($Ed) {
    $text = @($Ed.Lines) -join "`n"
    $units = Get-WtMarkdownUnits $text
    Set-WtMemoListIds $Ed $units 0 ($units.Count - 1)
    $Ed.Live.Document.Blocks.Clear()
    $Ed.Units = [Collections.Generic.List[object]]::new()
    foreach ($u in $units) { $Ed.Units.Add($u) }
    $Ed.Sections = [Collections.Generic.List[object]]::new()
    foreach ($u in $units) { $Ed.Sections.Add($null) }
    $Ed.Rendered = 0
    if ($Ed.Cache.Count) {
        $reuse = [Collections.Generic.Dictionary[string, object]]::new()
        foreach ($u in $units) {
            $key = Get-WtMemoUnitKey $u
            $sec = $null
            if ($Ed.Cache.TryGetValue($key, [ref]$sec)) { $reuse[$key] = $sec }
        }
        $Ed.Cache = $reuse
    }
    $deadline = [datetime]::UtcNow + $script:firstPaint
    while ($Ed.Rendered -lt $units.Count -and [datetime]::UtcNow -lt $deadline) { Add-WtMemoNextSection $Ed }
    Start-WtMemoRenderTimer $Ed
}

function Set-WtMemoListIds($Ed, $Units, [int]$From, [int]$To) {
    $id = 0
    if ($From -gt 0 -and $Units[$From - 1].Kind -eq 'list-item') { $id = $Units[$From - 1].ListId }
    $i = $From
    while ($i -lt $Units.Count -and ($i -le $To -or ($id -and $Units[$i].Kind -eq 'list-item' -and $Units[$i].ListId -ne $id))) {
        $u = $Units[$i]
        if ($u.Kind -ne 'list-item') { $id = 0 }
        else {
            if (-not $id) { $id = $Ed.NextListId; $Ed.NextListId++ }
            $u.ListId = $id
            $u.Last = -not ($i + 1 -lt $Units.Count -and $Units[$i + 1].Kind -eq 'list-item')
        }
        $i++
    }
}

function Get-WtMemoUnitKey($Unit) { '{0}|{1}|{2}|{3}|{4}' -f $Unit.Kind, $Unit.Depth, $Unit.Last, $Unit.ParentNumber, $Unit.Text }

function Get-WtMemoUnitSection($Ed, $Unit) {
    $key = Get-WtMemoUnitKey $Unit
    $sec = $null
    if ($Ed.Cache.TryGetValue($key, [ref]$sec) -and -not $sec.Parent -and -not ($Ed.Island -and $Ed.Sections.Contains($sec))) {
        $Unit.Base = $sec.Tag.Base
        $sec.Tag = $Unit
        return $sec
    }
    $sec = New-WtMarkdownUnitSection $Ed.Live $Unit
    $sec.Resources['Memo.CacheKey'] = $key
    $Ed.Cache[$key] = $sec
    $Ed.Live.Tag.Remeasure = $false
    $sec
}

function Remove-WtMemoCachedSection($Ed, $Section) {
    $key = $Section.Resources['Memo.CacheKey']
    $cached = $null
    if ($Ed.Cache.TryGetValue($key, [ref]$cached) -and [object]::ReferenceEquals($cached, $Section)) {
        [void]$Ed.Cache.Remove($key)
    }
}

function Add-WtMemoNextSection($Ed) {
    $i = $Ed.Rendered
    $sec = Get-WtMemoUnitSection $Ed $Ed.Units[$i]
    $Ed.Sections[$i] = $sec
    $Ed.Live.Document.Blocks.Add($sec)
    $Ed.Rendered = $i + 1
    Update-WtMemoSpacing $Ed $i $i
}

function Update-WtMemoSpacing($Ed, [int]$From, [int]$To) {
    $height = Get-WtFontSize 'BodyLine'
    $isl = $Ed.Island
    if ($isl -and -not $isl.Prefix -and $isl.Style -eq 'Memo.Island') {
        $trailing = $isl.Last -eq $Ed.Units.Count - 1 -and $isl.End -lt $Ed.Lines.Count
        $isl.Holder.Margin = if ($null -ne $isl.FittedMargin) { $isl.FittedMargin } elseif ($trailing -or $isl.Last -lt $isl.First) { [Windows.Thickness]::new(0) } else { $Ed.Live.Tag.ParagraphMargin }
    }
    for ($i = [Math]::Max(0, $From); $i -le [Math]::Min($To, $Ed.Rendered - 1); $i++) {
        $sec = $Ed.Sections[$i]
        if (-not $sec -or -not $sec.Parent) { continue }
        $firstBlock = $sec.Blocks.FirstBlock
        if (-not $sec.Resources.Contains('Memo.TopMargin')) { $sec.Resources['Memo.TopMargin'] = $firstBlock.Margin }
        $firstBlock.Margin = $sec.Resources['Memo.TopMargin']
        $u = $Ed.Units[$i]
        $prev = if ($i) { $Ed.Units[$i - 1].End } else { 0 }
        $gapStart = $prev + $(if ($i) { 1 } else { 0 })   # 블록 기본 여백이 첫 구분 빈 줄 몫이다.
        $top = $u.Start - $gapStart
        $bottom = if ($i -eq $Ed.Units.Count - 1) { $Ed.Lines.Count - $u.End } else { 0 }
        if ($bottom -gt 0 -and $u.Kind -eq 'para' -and $firstBlock -is [Windows.Documents.Paragraph]) {
            $firstBlock.Margin = [Windows.Thickness]::new(0)
        }
        if ($isl) {
            if ($isl.End -le $u.Start) { $top = $u.Start - [Math]::Max($gapStart, $isl.End) }
            if ($i -eq $Ed.Units.Count - 1 -and $isl.Start -ge $u.End) { $bottom = 0 }
        }
        $padding = [Math]::Max(0, $top) * $height
        $before = $sec.PreviousBlock
        $beforeMargin = if ($before -is [Windows.Documents.Section]) { $before.Blocks.LastBlock.Margin.Bottom } elseif ($before) { $before.Margin.Bottom } else { 0 }
        if ($isl -and $isl.Last -lt $isl.First -and $i -eq $isl.First -and $i -gt 0) {
            $overlap = [Math]::Min($Ed.Sections[$i - 1].Blocks.LastBlock.Margin.Bottom, $firstBlock.Margin.Top)
            $m = $firstBlock.Margin
            $firstBlock.Margin = [Windows.Thickness]::new($m.Left, $m.Top - $overlap, $m.Right, $m.Bottom)
        } elseif ($padding -gt 0) {
            $padding = [Math]::Max(0, $padding - [Math]::Min($beforeMargin, $firstBlock.Margin.Top))
        }
        $sec.Padding = [Windows.Thickness]::new(0, $padding, 0, $bottom * $height)
    }
    if ($isl) {
        $prev = if ($isl.First) { $Ed.Units[$isl.First - 1].End } else { 0 }
        $gapStart = $prev + $(if ($isl.First) { 1 } else { 0 })
        $bottom = if ($isl.Last -eq $Ed.Units.Count - 1) { [Math]::Max(0, $Ed.Lines.Count - $isl.End) } else { 0 }
        $isl.Holder.Padding = [Windows.Thickness]::new(0, [Math]::Max(0, $isl.Start - $gapStart) * $height, 0, $bottom * $height)
        if ($isl.Last -lt $isl.First) {
            $isl.Holder.Margin = [Windows.Thickness]::new(0)
            $side = $Ed.IslandBox.Margin.Left
            $Ed.IslandBox.Margin = [Windows.Thickness]::new($side, 0, $side, 0)
            if ($isl.First -gt 0 -and $isl.First -lt $Ed.Units.Count -and $isl.Start -eq $prev -and -not $Ed.IslandBox.Text.Trim()) {
                $Ed.IslandBox.Margin = [Windows.Thickness]::new($side, 0, $side, -$height)
            }
        }
        elseif ($isl.Style -like 'Memo.IslandH*') {
            $headingStyle = (Get-WtStyleDictionary Editor)[$isl.Style.Replace('Memo.Island', 'Md.')]
            while ($headingStyle) {
                $margin = @($headingStyle.Setters | Where-Object Property -EQ ([Windows.Documents.Block]::MarginProperty))
                if ($margin.Count) { $isl.Holder.Margin = $margin[0].Value; break }
                $headingStyle = $headingStyle.BasedOn
            }
        }
    }
}

function Complete-WtMemoRender($Ed, [int]$Index) {
    $Index = [Math]::Min($Index, $Ed.Units.Count - 1)
    while ($Ed.Rendered -le $Index) { Add-WtMemoNextSection $Ed }
}

function Start-WtMemoRenderTimer($Ed) {
    if ($Ed.Rendered -ge $Ed.Units.Count) { return }
    if (-not $Ed.RenderTimer) {
        $t = [Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::Background)
        $t.Interval = [TimeSpan]::Zero
        $t.Tag = $Ed
        $t.Add_Tick({
                param($s, $e)
                $ed = $s.Tag
                try {
                    $deadline = [datetime]::UtcNow + $script:renderSlice
                    while ($ed.Rendered -lt $ed.Units.Count -and [datetime]::UtcNow -lt $deadline) { Add-WtMemoNextSection $ed }
                } catch { $s.Stop(); Show-WtError $_ '메모 그리기'; return }
                if ($ed.Rendered -ge $ed.Units.Count) { $s.Stop() }
            })
        $Ed.RenderTimer = $t
    }
    $Ed.RenderTimer.Start()
}

function Find-WtMemoUnitIndex($Ed, [int]$Line) { Get-WtMemoUnitBefore $Ed ($Line + 1) -Start }

function Get-WtMemoUnitBefore($Ed, [int]$Line, [switch]$Start) {
    $units = $Ed.Units
    $lo = 0; $hi = $units.Count - 1; $ans = -1
    while ($lo -le $hi) {
        $mid = [int][Math]::Floor(($lo + $hi) / 2)
        $v = if ($Start) { $units[$mid].Start } else { $units[$mid].End }
        if ($v -le $Line - $(if ($Start) { 1 } else { 0 })) { $ans = $mid; $lo = $mid + 1 } else { $hi = $mid - 1 }
    }
    $ans
}

function Get-WtMemoUnitAfter($Ed, [int]$Line) {
    $units = $Ed.Units
    $lo = 0; $hi = $units.Count - 1; $ans = $units.Count
    while ($lo -le $hi) {
        $mid = [int][Math]::Floor(($lo + $hi) / 2)
        if ($units[$mid].Start -ge $Line) { $ans = $mid; $hi = $mid - 1 } else { $lo = $mid + 1 }
    }
    $ans
}

# ---- 실시간: 섬
$script:itemLead = [regex]'^([ \t]*)(?:[-*+]|\d{1,9}[.)])( {1,4})(\[[ xX]\][ \t]+)?'
$script:itemBlock = [regex]'^(?:[-*+](?:[ \t]|$)|\d{1,9}[.)](?:[ \t]|$)|#{1,6}(?:[ \t]|$)|>|```|~~~|[ \t]|([-*_])(?:[ \t]*\1){2,}[ \t]*$)'
$script:itemPad = [string][char]0x200B

function Get-WtMemoLineLead([string]$Line) {
    $m = $script:itemLead.Match($Line)
    if (-not $m.Success -or $script:itemBlock.IsMatch($Line.Substring($m.Length))) { return '' }
    $m.Value
}

function Get-WtMemoItemPrefix($Ed, [int]$First, [int]$Last, [string]$Source) {
    if ($First -ne $Last -or $First -lt 0 -or $First -ge $Ed.Units.Count -or $Source.IndexOf([char]10) -ge 0) { return '' }
    $u = $Ed.Units[$First]
    if ($u.Kind -ne 'list-item' -or $u.End - $u.Start -ne 1) { return '' }
    $lead = Get-WtMemoLineLead $Source
    if (-not $lead) { return '' }
    $sec = $Ed.Sections[$First]
    if (-not $sec -or $sec.Blocks.FirstBlock -isnot [Windows.Documents.List]) { return '' }
    $lead
}

function Get-WtMemoIslandPrefix($Ed) { if ($Ed.Island) { [string]$Ed.Island.Prefix } else { '' } }

function Get-WtMemoIslandText($Ed) { (Get-WtMemoIslandPrefix $Ed) + $Ed.IslandBox.Text }

function Get-WtMemoBoxShift($Box) {
    $ed = $Box.Tag
    if ($ed.Island -and [object]::ReferenceEquals($Box, $ed.IslandBox)) { return ([string]$ed.Island.Prefix).Length }
    0
}

function Get-WtMemoBoxLift($Box) {
    $line = [Windows.Controls.TextBlock]::GetLineHeight($Box)
    $family = $Box.FontFamily
    $size = [double]$Box.FontSize
    if ([double]::IsNaN($line) -or $line -le 0 -or -not $family -or $size -le 0) { return 0.0 }
    $natural = $family.LineSpacing * $size
    if ($natural -le 0 -or $line -le $natural) { return 0.0 }
    $lift = $family.Baseline * $size * ($line / $natural - 1)
    $scale = 1.0
    try { $scale = [Windows.Media.VisualTreeHelper]::GetDpi($Box).DpiScaleY } catch { }
    if ($scale -le 0) { $scale = 1.0 }
    [Math]::Round($lift * $scale) / $scale   # 화면 픽셀에 맞춘다(반 픽셀이면 글자가 흐려진다)
}

function Set-WtMemoIslandHost($Ed) {
    $isl = $Ed.Island
    $box = $Ed.IslandBox; $marker = $Ed.IslandMarker; $col = $Ed.IslandPanel.ColumnDefinitions[0]
    $fit = $null
    $task = $null
    if ($isl -and $isl.Prefix) {
        $m = $script:itemLead.Match([string]$isl.Prefix)
        if ($m.Groups[3].Success) { $task = $m.Groups[3].Value -match '[xX]' }
        $fit = Set-WtMarkdownItemMarker $marker $Ed.Sections[$isl.First] $task
    }
    if ($isl) {
        $look = if ($fit -and $task) { 'Memo.IslandDone' } else { [string]$isl.Style }
        if ($look -and -not [object]::ReferenceEquals($box.Style, (Get-WtStyleDictionary Editor)[$look])) { Set-WtStyle $box $look }
    }
    $alignText = $isl -and $isl.Style -match '^Memo\.Island(H[1-6])?$'
    $side = if (-not $fit -and $alignText) { -$script:textInset } else { 0 }
    $box.Margin = [Windows.Thickness]::new($side, 0, $side, 0)
    if ($fit -or $alignText) {
        if (-not $Ed.IslandLift) { $Ed.IslandLift = [Windows.Media.TranslateTransform]::new() }
        $Ed.IslandLift.Y = - (Get-WtMemoBoxLift $box)
        $box.RenderTransform = $Ed.IslandLift
    } else { $box.ClearValue([Windows.UIElement]::RenderTransformProperty) }
    if (-not $fit) {
        if ($marker.Visibility -ne 'Collapsed') {
            $marker.Visibility = 'Collapsed'
            $col.Width = [Windows.GridLength]::new(0)
            if ($isl) { $isl.Holder.ClearValue([Windows.Documents.Block]::MarginProperty) }
        }
        return (-not ($isl -and $isl.Prefix))
    }
    $marker.Visibility = 'Visible'
    $col.Width = [Windows.GridLength]::new([Math]::Max(0, $fit.Left - $script:textInset))
    $isl.TaskFrom = if ($fit.Lead -gt 0) { $fit.Left - $fit.Lead } else { -1 }   # 체크 상자가 시작하는 가로 자리(누르면 완료 표시를 바꾼다)
    $isl.Holder.Margin = [Windows.Thickness]::new(0, 0, 0, $fit.Bottom)
    $true
}

function Set-WtMemoIslandRaw($Ed) {
    $isl = $Ed.Island
    if (-not $isl -or -not $isl.Prefix) { return }
    $box = $Ed.IslandBox
    $p = [string]$isl.Prefix
    $start = $box.SelectionStart; $len = $box.SelectionLength
    $was = $Ed.Loading
    $Ed.Loading = $true
    $box.BeginChange()
    try {
        $box.Text = $p + $box.Text
        $box.Select($start + $p.Length, $len)
    } finally { $box.EndChange(); $Ed.Loading = $was }
    $isl.Prefix = ''
    $Ed.IslandPrev = $box.Text
    [void](Set-WtMemoIslandHost $Ed)
}

function Switch-WtMemoIslandTask($Ed) {
    $isl = $Ed.Island
    if (-not $isl -or -not $isl.Prefix) { return }
    $g = $script:itemLead.Match([string]$isl.Prefix).Groups[3]
    if (-not $g.Success) { return }
    Push-WtMemoUndo $Ed
    $mark = if ($g.Value[1] -eq ' ') { 'x' } else { ' ' }
    $isl.Prefix = $isl.Prefix.Substring(0, $g.Index + 1) + $mark + $isl.Prefix.Substring($g.Index + 2)
    Split-WtMemoIsland $Ed -Force
    $Ed.LastEdit = [datetime]::MinValue
    Invoke-WtMemoEditorChanged $Ed
}

function Test-WtMemoItemLeadChange($Ed, [string]$Text) {
    $isl = $Ed.Island
    if (-not $isl -or $isl.Raw -or $Text.Length -gt 4096) { return $false }
    $at = $Ed.IslandBox.SelectionStart
    $from = if ($at -gt 0) { $Text.LastIndexOf([char]10, $at - 1) + 1 } else { 0 }
    $to = $Text.IndexOf([char]10, $at)
    if ($to -lt 0) { $to = $Text.Length }
    elseif ($to -gt $from -and $Text[$to - 1] -eq "`r") { $to-- }
    $line = $Text.Substring($from, $to - $from)
    if ($from -eq 0) { $line = ([string]$isl.Prefix) + $line }
    $want = Get-WtMemoLineLead $line
    $want -cne [string]$isl.Prefix -and ($want -cne [string]$isl.NoFit -or ($want -and $from -gt 0))
}

function Open-WtMemoIslandAt($Ed, [int]$Line, [int]$Col, [int]$ToLine = -1, [int]$ToCol = -1, [switch]$NoFocus, [switch]$Raw) {
    if ($Ed.Island) {
        $Ed.Busy++
        try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
    }
    $Line = [Math]::Max(0, [Math]::Min($Line, $Ed.Lines.Count - 1))
    $from = $Line; $to = $Line
    if ($ToLine -ge 0) { $from = [Math]::Min($Line, $ToLine); $to = [Math]::Max($Line, $ToLine) }
    $range = Get-WtMemoUnitRange $Ed $from $to
    Open-WtMemoIsland $Ed $range[0] $range[1] $Line $Col $ToLine $ToCol -NoFocus:$NoFocus -Raw:$Raw
}

function Get-WtMemoUnitRange($Ed, [int]$From, [int]$To) {
    $units = $Ed.Units
    if (-not $units.Count) { return @(0, $Ed.Lines.Count) }
    $a = Find-WtMemoUnitIndex $Ed $From
    $b = Find-WtMemoUnitIndex $Ed $To
    $start = $From; $end = $To + 1
    if ($a -ge 0 -and $units[$a].End -gt $From) { $start = $units[$a].Start }
    if ($b -ge 0 -and $units[$b].End -gt $To) { $end = [Math]::Max($end, $units[$b].End) }
    @($start, [Math]::Min($end, $Ed.Lines.Count))
}

function Reset-WtMemoIslandHeight($Ed) {
    if ($Ed.HeightHandler) {
        $Ed.IslandPanel.Remove_LayoutUpdated($Ed.HeightHandler)
        $Ed.HeightHandler = $null
    }
    $Ed.IslandPanel.MinHeight = 0
    $Ed.IslandBox.ClearValue([Windows.Controls.Control]::PaddingProperty)
}

function Open-WtMemoIsland($Ed, [int]$Start, [int]$End, [int]$Line, [int]$Col, [int]$ToLine = -1, [int]$ToCol = -1, [switch]$NoFocus, [switch]$Raw) {
    if ($Ed.Island) { Close-WtMemoIsland $Ed }
    $Ed.LeavePending = $null
    $Ed.Busy++
    try {
        $doc = $Ed.Live.Document
        $units = $Ed.Units
        $first = (Get-WtMemoUnitBefore $Ed $Start) + 1          # End가 Start 이하인 단위 다음
        $last = (Get-WtMemoUnitAfter $Ed $End) - 1              # Start가 End 이상인 단위 앞
        if ($last -ge $first) {
            $Start = [Math]::Min($Start, $units[$first].Start)
            $End = [Math]::Max($End, $units[$last].End)
        }
        Complete-WtMemoRender $Ed ($last + 1)
        $next = $null
        if ($first -le $last -and $last + 1 -lt $Ed.Rendered -and
            $units[$first].Kind -in 'quote','callout','table','code','hr' -and $Ed.Live.IsArrangeValid) {
            $next = $Ed.Sections[$last + 1].ContentStart
            if ($next.HasValidLayout -and $Ed.Sections[$first].ContentStart.HasValidLayout) {
                $nextSection = $Ed.Sections[$last + 1]
                $edge = ${function:Get-WtMemoBlockEdge}
                $top = Get-WtMemoBlockEdge $Ed.Sections[$first] $Ed.Live
                $targetHeight = (Get-WtMemoBlockEdge $nextSection $Ed.Live) - $top
                $documentTop = $top + $Ed.Live.VerticalOffset
            } else { $next = $null }
        }
        $covered = [Collections.Generic.List[object]]::new()
        for ($i = $first; $i -le $last; $i++) {
            $covered.Add($units[$i])
            [void]$doc.Blocks.Remove($Ed.Sections[$i])
        }
        $box = $Ed.IslandBox
        $panel = $Ed.IslandPanel
        $holder = [Windows.Documents.BlockUIContainer]::new()
        Set-WtStyle $holder 'Memo.IslandBox'
        $style = Get-WtMemoIslandStyle $covered
        Set-WtStyle $box $style
        if ($panel.Parent) { $panel.Parent.Child = $null }
        $holder.Child = $panel
        if ($last + 1 -lt $Ed.Rendered) { $doc.Blocks.InsertBefore($Ed.Sections[$last + 1], $holder) } else { $doc.Blocks.Add($holder) }

        $source = @($Ed.Lines.GetRange($Start, $End - $Start)) -join "`r`n"
        $prefix = if ($Raw) { '' } else { Get-WtMemoItemPrefix $Ed $first $last $source }
        $Ed.Island = @{ Start = $Start; End = $End; Holder = $holder; Original = $source; First = $first; Last = $last; Style = $style; Prefix = $prefix; Raw = [bool]$Raw; NoFit = ''; Pad = -1 }
        if (-not (Set-WtMemoIslandHost $Ed)) { $Ed.Island.Prefix = ''; [void](Set-WtMemoIslandHost $Ed) }
        $Ed.Loading = $true
        try { $box.Text = $source.Substring(([string]$Ed.Island.Prefix).Length) } finally { $Ed.Loading = $false }
        $Ed.IslandPrev = $box.Text
        $Ed.FocusPending = if ($NoFocus) { $null } else { $Ed.Island }
        Update-WtMemoSpacing $Ed ([Math]::Max(0, $first - 1)) ($last + 1)
        if ($next) {
            $Ed.HeightHandler = [EventHandler]{
                if (-not $next.HasValidLayout -or -not $panel.IsArrangeValid -or $panel.ActualHeight -le 0) { return }
                $extra = (& $edge $nextSection $Ed.Live) + $Ed.Live.VerticalOffset - $documentTop - $targetHeight
                if ($extra -lt -0.5) { $panel.MinHeight = $panel.ActualHeight - $extra }
                elseif ($extra -gt 0.5) {
                    $bottom = $holder.Margin.Bottom
                    if ($bottom -gt 0) {
                        $holder.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Max(0, $bottom - $extra))
                        $Ed.Island.FittedMargin = $holder.Margin
                        if ($style -eq 'Memo.IslandCode') { return }
                    }
                    if ($style -eq 'Memo.IslandCode') {
                        $pad = $box.Padding
                        $vertical = [Math]::Max(2, $pad.Top - $extra / 2)
                        $box.Padding = [Windows.Thickness]::new($pad.Left, $vertical, $pad.Right, $vertical)
                    }
                }
                $panel.Remove_LayoutUpdated($Ed.HeightHandler)
                $Ed.HeightHandler = $null
            }.GetNewClosure()
            $panel.Add_LayoutUpdated($Ed.HeightHandler)
        }
        $Ed.Composing = $false
        $Ed.SplitWanted = $null
        $caret = Get-WtMemoIslandIndex $Ed $Line $Col
        if ($ToLine -ge 0) {
            $to = Get-WtMemoIslandIndex $Ed $ToLine $ToCol
            if ($to -lt $caret) { $Ed.Live.UpdateLayout() }
            Select-WtMemoIslandRange $box $caret $to
        } else {
            $box.Select($caret, 0)
        }
        if (-not $NoFocus) { [void]$box.Focus() }
        Request-WtMemoIslandCaret $Ed
    } finally { $Ed.Busy-- }
}

function Request-WtMemoIslandCaret($Ed) {
    if ($Ed.CaretPending) { return }
    $Ed.CaretPending = $true
    [void]$Ed.IslandBox.Dispatcher.BeginInvoke([Action[object]] {
        param($target)
        if ($target.CaretPending) {
            $target.CaretPending = $false
            Complete-WtMemoIslandFocus $target
            Show-WtMemoIslandCaret $target
        }
    }, [Windows.Threading.DispatcherPriority]::Loaded, [object[]]@($Ed))
}

function Select-WtMemoIslandRange($Box, [int]$Anchor, [int]$Active) {
    if ($Active -ge $Anchor) { $Box.Select($Anchor, $Active - $Anchor); return }
    $Box.Select($Anchor, 0)
    $cmds = [Windows.Documents.EditingCommands]
    for ($n = 0; $n -lt 100000 -and $Box.SelectionStart -gt $Active; $n++) {
        $was = $Box.SelectionStart
        $cmds::SelectUpByLine.Execute($null, $Box)
        if ($Box.SelectionStart -eq $was) { break }
    }
    for ($n = 0; $n -lt 100000 -and $Box.SelectionStart -gt $Active; $n++) {
        $was = $Box.SelectionStart
        $cmds::SelectLeftByCharacter.Execute($null, $Box)
        if ($Box.SelectionStart -eq $was) { break }
    }
    for ($n = 0; $n -lt 100000 -and $Box.SelectionStart -lt $Active -and $Box.SelectionLength; $n++) {
        $was = $Box.SelectionStart
        $cmds::SelectRightByCharacter.Execute($null, $Box)
        if ($Box.SelectionStart -eq $was) { break }
    }
}

function Get-WtMemoIslandStyle($Units) {
    if (@($Units).Count -eq 1) {
        $u = @($Units)[0]
        if ($u.Kind -eq 'heading') {
            $level = if ($u.Text -match '^\s{0,3}(#{1,6})(\s|$)') { $Matches[1].Length } elseif ($u.Text -match '\n\s*=+\s*$') { 1 } else { 2 }
            return "Memo.IslandH$level"
        }
        if ($u.Kind -eq 'code') { return 'Memo.IslandCode' }
    }
    'Memo.Island'
}

function Get-WtMemoIslandIndex($Ed, [int]$Line, [int]$Col) {
    $isl = $Ed.Island
    $lines = @($Ed.IslandBox.Text -split "\r?\n")
    $rel = [Math]::Max(0, [Math]::Min($Line - $isl.Start, $lines.Count - 1))
    $idx = 0
    for ($i = 0; $i -lt $rel; $i++) { $idx += $lines[$i].Length + 2 }
    if ($rel -eq 0) { $Col -= ([string]$isl.Prefix).Length }
    $idx + [Math]::Max(0, [Math]::Min($Col, $lines[$rel].Length))
}

function Get-WtMemoIslandCaret($Ed, [int]$Index = -1) {
    $box = $Ed.IslandBox
    if ($Index -lt 0) { $Index = $box.CaretIndex }
    $before = $box.Text.Substring(0, [Math]::Min($Index, $box.Text.Length))
    $parts = @($before -split "\r?\n")
    $col = $parts[-1].Length
    if ($parts.Count -eq 1) { $col += ([string]$Ed.Island.Prefix).Length }
    @{ Line = $Ed.Island.Start + $parts.Count - 1; Col = $col }
}

function Close-WtMemoIsland($Ed, [switch]$NoRender) {
    $isl = $Ed.Island
    if (-not $isl) { return }
    $box = $Ed.IslandBox
    $Ed.Busy++
    try {
        if ($box.IsKeyboardFocused) { [void]$Ed.Live.Focus() }
        $Ed.ImePending = $null; $Ed.LeavePending = $null; $Ed.SplitWanted = $null
        $Ed.Caret = Get-WtMemoIslandCaret $Ed
        $text = Get-WtMemoIslandText $Ed
        $doc = $Ed.Live.Document
        $Ed.Island = $null
        $after = $isl.Holder.NextBlock
        [void]$doc.Blocks.Remove($isl.Holder)
        Reset-WtMemoIslandHeight $Ed
        $isl.Holder.Child = $null
        if ($text -ceq $isl.Original -and -not ($isl.Pad -ge 0)) {
            if ($NoRender) { return }
            for ($i = $isl.First; $i -le $isl.Last; $i++) {
                if ($after) { $doc.Blocks.InsertBefore($after, $Ed.Sections[$i]) } else { $doc.Blocks.Add($Ed.Sections[$i]) }
            }
            Update-WtMemoSpacing $Ed ([Math]::Max(0, $isl.First - 1)) ($isl.Last + 1)
            return
        }
        $new = @($text -split "\r?\n")
        $oldCount = $isl.End - $isl.Start
        $Ed.Lines.RemoveRange($isl.Start, $oldCount)
        $Ed.Lines.InsertRange($isl.Start, [string[]]$new)
        if ($NoRender) { return }
        Update-WtMemoRegion $Ed $isl $new.Count $after
    } finally { $Ed.Busy-- }
}

# ---- 실시간: 섬 나누기 (Enter 등으로 줄 수가 바뀌었을 때)
function Test-WtMemoLineChange([string]$Prev, [string]$Text, $Changes) {
    $list = @($Changes)
    if ($list.Count -ne 1) { return ($Prev.Split("`n").Count -ne $Text.Split("`n").Count) }
    $c = $list[0]
    if ($c.AddedLength -and $c.Offset + $c.AddedLength -le $Text.Length -and $Text.IndexOf("`n", $c.Offset, $c.AddedLength) -ge 0) { return $true }
    if ($c.RemovedLength -and $c.Offset + $c.RemovedLength -le $Prev.Length -and $Prev.IndexOf("`n", $c.Offset, $c.RemovedLength) -ge 0) { return $true }
    $false
}

$script:splitPending = [Collections.Generic.List[object]]::new()
function Request-WtMemoIslandSplit($Ed) {
    if (-not $Ed.Island) { return }
    $Ed.SplitWanted = $Ed.Island
    if ($Ed.Composing -or $Ed.ImePending -or $Ed.LeavePending -or $Ed.SplitQueued) { return }
    $Ed.SplitQueued = $true
    $script:splitPending.Add($Ed)
    if ($script:splitPending.Count -eq 1) {
        [void]$Ed.Live.Dispatcher.BeginInvoke([Action] { Complete-WtMemoIslandSplits }, [Windows.Threading.DispatcherPriority]::Normal)
    }
}

function Complete-WtMemoIslandSplits {
    $list = @($script:splitPending)
    $script:splitPending.Clear()
    foreach ($ed in $list) {
        $ed.SplitQueued = $false
        try { Split-WtMemoIsland $ed } catch { Show-WtError $_ '메모 편집' }
    }
}

function Test-WtMemoSingleFence([string]$Text) {
    if ($Text -notmatch '\A(```|~~~)[\w.+#-]*\r?\n') { return $false }
    $mark = $Matches[1]
    if (-not $Text.EndsWith("`n$mark", [StringComparison]::Ordinal)) { return $false }
    [regex]::Match($Text, '\n[ \t]*' + $mark).Index -eq $Text.Length - 4
}

function Split-WtMemoIsland($Ed, [switch]$Force) {
    $isl = $Ed.Island
    if (-not $isl -or $Ed.Mode -ne 'live') { $Ed.SplitWanted = $null; return }
    if (-not $Force) {
        if (-not [object]::ReferenceEquals($Ed.SplitWanted, $isl)) { $Ed.SplitWanted = $null; return }
        if ($Ed.Composing -or $Ed.ImePending -or $Ed.LeavePending) { return }   # 확정 · 뒤처리 · 포커스 판정 뒤에 나눈다
    }
    $Ed.SplitWanted = $null
    if (-not $Force -and ($Ed.Busy -or $Ed.Drag)) { return }
    $box = $Ed.IslandBox
    if (-not $Force -and -not $isl.Refit -and $isl.Style -eq 'Memo.IslandCode' -and (Test-WtMemoSingleFence $box.Text)) { return }
    $hadFocus = $box.IsKeyboardFocused
    $lines = @((Get-WtMemoIslandText $Ed) -split "\r?\n")
    $islEnd = $isl.Start + $lines.Count
    $hasSel = $box.SelectionLength -gt 0
    $a = Get-WtMemoIslandCaret $Ed $box.SelectionStart
    $z = if ($hasSel) { Get-WtMemoIslandCaret $Ed ($box.SelectionStart + $box.SelectionLength) } else { $a }
    $padLine = -1
    if (-not $hasSel -and -not $isl.Raw) {
        $cur = $lines[$a.Line - $isl.Start]
        if ($cur -and (Get-WtMemoLineLead $cur) -ceq $cur) { $padLine = $a.Line }
    }
    $parse = $lines
    if ($padLine -ge 0) { $parse = [string[]]$lines.Clone(); $parse[$padLine - $isl.Start] += $script:itemPad }
    $units = Get-WtMarkdownUnits ($parse -join "`n") -LineOffset $isl.Start
    if ($null -eq $units) { $units = @() }
    $from = $a.Line; $to = $z.Line + 1
    $mine = [Collections.Generic.List[object]]::new()
    foreach ($u in $units) {
        if ($u.End -gt $a.Line -and $u.Start -le $z.Line) { $mine.Add($u); $from = [Math]::Min($from, $u.Start); $to = [Math]::Max($to, $u.End) }
    }
    if (-not $mine.Count) {
        while ($from -gt $isl.Start -and -not $lines[$from - 1 - $isl.Start].Trim()) { $from-- }
        while ($to -lt $islEnd -and -not $lines[$to - $isl.Start].Trim()) { $to++ }
    }
    $want = if ($isl.Raw -or $lines.Count -ne 1) { '' } else { Get-WtMemoLineLead $lines[0] }
    $refit = $Force -or $isl.Refit -or ($want -cne [string]$isl.Prefix -and $want -cne [string]$isl.NoFit)
    $isl.Refit = $false
    if (-not $refit -and $from -le $isl.Start -and $to -ge $islEnd -and ($mine.Count -or $isl.Last -lt $isl.First)) {
        $style = Get-WtMemoIslandStyle $units
        if ($style -ne $isl.Style) { Set-WtStyle $box $style; $isl.Style = $style }
        return
    }
    $Ed.Busy++
    try {
        $bare = -not $Ed.Units.Count -and $refit -and -not @($lines | Where-Object { $_ -match '^\s{0,3}(```|~~~)' }).Count -and
            (Get-WtMemoWideMarks ($lines -join "`n")) -ceq '0|0|0'
        if ((-not $bare -and (Test-WtMemoWideChange $Ed $isl $lines)) -or $isl.Last -ge $Ed.Rendered) {
            Close-WtMemoIsland $Ed
            if ($hasSel) { Open-WtMemoIsland $Ed $from $to $a.Line $a.Col $z.Line $z.Col -NoFocus:(-not $hadFocus) -Raw:$isl.Raw }
            else { Open-WtMemoIsland $Ed $from $to $a.Line $a.Col -NoFocus:(-not $hadFocus) -Raw:$isl.Raw }
            return
        }
        $Ed.Lines.RemoveRange($isl.Start, $isl.End - $isl.Start)
        $Ed.Lines.InsertRange($isl.Start, [string[]]$lines)
        $hole = @{ From = $from; To = $to; Holder = $isl.Holder; First = 0; Last = -1; Pad = $padLine }
        Update-WtMemoRegion $Ed $isl $lines.Count $isl.Holder.NextBlock $hole
        $first = $hole.First; $last = $hole.Last
        $start = $from; $end = $to
        if ($last -ge $first) {
            $start = [Math]::Min($start, $Ed.Units[$first].Start)
            $end = [Math]::Max($end, $Ed.Units[$last].End)
        }
        $style = Get-WtMemoIslandStyle @(for ($i = $first; $i -le $last; $i++) { $Ed.Units[$i] })
        if ($style -ne $isl.Style) { Set-WtStyle $box $style }
        $text = @($Ed.Lines.GetRange($start, $end - $start)) -join "`r`n"
        $prefix = if ($isl.Raw) { '' } else { Get-WtMemoItemPrefix $Ed $first $last $text }
        $noFit = if (-not $prefix -and $want -and $start -eq $isl.Start) { $want } else { '' }
        Reset-WtMemoIslandHeight $Ed
        $Ed.Island = @{ Start = $start; End = $end; Holder = $isl.Holder; Original = $text; First = $first; Last = $last; Style = $style; Prefix = $prefix; Raw = [bool]$isl.Raw; NoFit = $noFit; Pad = $padLine }
        $isl.Holder.ClearValue([Windows.Documents.Block]::MarginProperty)
        if (-not (Set-WtMemoIslandHost $Ed)) { $Ed.Island.Prefix = ''; $prefix = ''; [void](Set-WtMemoIslandHost $Ed) }
        $boxText = $text.Substring($prefix.Length)
        $Ed.IslandPrev = $boxText
        $Ed.SplitWanted = $null
        $Ed.Loading = $true
        $box.BeginChange()
        try {
            if ($box.Text -cne $boxText) { $box.Text = $boxText }
            $caret = Get-WtMemoIslandIndex $Ed $a.Line $a.Col
            if (-not $hasSel -and ($box.SelectionStart -ne $caret -or $box.SelectionLength)) { $box.Select($caret, 0) }
        } finally { $box.EndChange(); $Ed.Loading = $false }
        if ($hasSel) { Select-WtMemoIslandRange $box $caret (Get-WtMemoIslandIndex $Ed $z.Line $z.Col) }
        Update-WtMemoSpacing $Ed $hole.SpacingFrom $hole.SpacingTo
        if ($hadFocus) { $Ed.FocusPending = $Ed.Island }
        Request-WtMemoIslandCaret $Ed
    } finally { $Ed.Busy-- }
}

function Test-WtMemoWideChange($Ed, $Isl, [string[]]$NewLines) {
    if (-not $Ed.Units.Count) { return $true }
    $oldText = $Isl.Original -split "\r?\n"
    $header = '^---[ \t]*$'
    if ($Isl.Start -eq 0 -and (($oldText[0] -match $header) -ne ($NewLines[0] -match $header))) { return $true }
    if ($Ed.Lines[0] -match $header) {
        $delimiter = '^(---|\.\.\.)[ \t]*$'
        if (($oldText -match $delimiter).Count -ne ($NewLines -match $delimiter).Count) { return $true }
    }
    $fence = '^\s{0,3}(```|~~~)'
    $fenceOld = @(foreach ($line in ($oldText -match $fence)) { $line.Trim() }) -join "`n"
    $fenceNew = @(foreach ($line in ($NewLines -match $fence)) { $line.Trim() }) -join "`n"
    if ($fenceOld -cne $fenceNew) { return $true }
    if ($Isl.Style -eq 'Memo.IslandCode' -and (Test-WtMemoSingleFence $Isl.Original) -and (Test-WtMemoSingleFence ($NewLines -join "`n"))) { return $false }
    (Get-WtMemoWideMarks ($oldText -join "`n")) -cne (Get-WtMemoWideMarks ($NewLines -join "`n"))
}

function Get-WtMemoTopMarker([string]$Line) {
    $m = [regex]::Match($Line, '^(?:([-*+])|\d{1,9}([.)]))(?:[ \t]|$)')
    if (-not $m.Success) { return '' }
    if ($m.Groups[1].Success) { return $m.Groups[1].Value }
    $m.Groups[2].Value
}

function Test-WtMemoTightList($Units, [int]$Index, [hashtable]$Memo) {
    $i = $Index
    while ($i -gt 0 -and $Units[$i - 1].Kind -eq 'list-item') { $i-- }
    if ($Memo.ContainsKey($i)) { return $Memo[$i] }
    $ok = $true
    for ($k = $i; $k -lt $Units.Count -and $Units[$k].Kind -eq 'list-item'; $k++) {
        $u = $Units[$k]
        if ($u.Text.Contains("`n") -and $u.Text -match '\n[ \t]*(\n|$)') { $ok = $false; break }
        if ($k + 1 -lt $Units.Count -and $Units[$k + 1].Kind -eq 'list-item' -and $Units[$k + 1].Start -ne $u.End) { $ok = $false; break }
    }
    $Memo[$i] = $ok
    $ok
}

function Get-WtMemoWideMarks([string]$Text) {
    '{0}|{1}|{2}' -f ([regex]::Matches($Text, '<!--').Count), ([regex]::Matches($Text, '-->').Count), ([regex]::Matches($Text, '(?m)^\s*\$\$').Count)
}

function Update-WtMemoRegion($Ed, $Isl, [int]$NewCount, $After, $Hole = $null) {
    $units = $Ed.Units
    $delta = $NewCount - ($Isl.End - $Isl.Start)
    $islText = @($Ed.Lines.GetRange($Isl.Start, $NewCount))
    if (-not $Hole -and (Test-WtMemoWideChange $Ed $Isl $islText)) {
        Update-WtMemoLive $Ed
        return
    }
    $listy = '^\s*([-*+]|\d{1,9}[.)])(\s|$)'
    $hasList0 = ($islText -match $listy).Count -gt 0
    for ($i = $Isl.First; $i -le $Isl.Last; $i++) { if ($units[$i].Kind -eq 'list-item') { $hasList0 = $true } }
    $allowSibling = -not ($islText -match '^\s*$').Count
    $tight = @{}
    for ($try = 0; $try -lt 2; $try++) {
        $a = $Isl.First; $b = $Isl.Last
        $rs = $Isl.Start; $re = $Isl.Start + $NewCount
        $hasList = $hasList0
        $upSib = $false; $downSib = $false
        do {
            $grew = $false
            if ($a -gt 0) {
                $p = $units[$a - 1]
                $cur = if ($a -le $b) { $units[$a] } else { $null }
                $sameList = $p.Kind -eq 'list-item' -and $hasList -and (-not $cur -or ($cur.Kind -eq 'list-item' -and $cur.ListId -eq $p.ListId))
                $firstText = $null
                for ($l = $rs; $l -lt $re; $l++) { if ($Ed.Lines[$l].Trim()) { $firstText = $Ed.Lines[$l]; break } }
                $indented = $firstText -and $firstText -match '^\s'
                $listStart = $firstText -and $firstText -match $listy -and $p.Kind -ne 'list-item'
                $sibling = $false
                if ($allowSibling -and $p.Kind -eq 'list-item' -and $p.Depth -eq 0) {
                    $mk = Get-WtMemoTopMarker $Ed.Lines[$rs]
                    $sibling = $mk -and $mk -ceq (Get-WtMemoTopMarker $Ed.Lines[$p.Start]) -and (Test-WtMemoTightList $units ($a - 1) $tight)
                }
                $upSib = $sibling
                if (-not $sibling -and ($p.End -ge $rs -or $sameList -or $indented -or $listStart)) {
                    $a--; $rs = [Math]::Min($rs, $p.Start); $grew = $true
                    if ($p.Kind -eq 'list-item') { $hasList = $true }
                }
            }
            if ($b + 1 -lt $units.Count) {
                $n = $units[$b + 1]
                $cur = if ($a -le $b) { $units[$b] } else { $null }
                $sameList = $n.Kind -eq 'list-item' -and $hasList -and (-not $cur -or ($cur.Kind -eq 'list-item' -and $cur.ListId -eq $n.ListId))
                $nStart = $n.Start + $delta
                $indented = $Ed.Lines[$nStart] -match '^\s'
                $sibling = $false
                if ($allowSibling -and $n.Kind -eq 'list-item' -and $n.Depth -eq 0 -and $re -gt $rs) {
                    $mk = Get-WtMemoTopMarker $Ed.Lines[$nStart]
                    $sibling = $mk -and $mk -ceq (Get-WtMemoTopMarker $Ed.Lines[$re - 1]) -and (Test-WtMemoTightList $units ($b + 1) $tight)
                }
                $downSib = $sibling
                if (-not $sibling -and ($nStart -le $re -or $sameList -or $indented)) {
                    Complete-WtMemoRender $Ed ($b + 1)
                    $b++; $re = [Math]::Max($re, $n.End + $delta); $grew = $true
                    if ($n.Kind -eq 'list-item') { $hasList = $true }
                }
            }
        } while ($grew)
        $rs = [Math]::Min($rs, $Isl.Start)
        $re = [Math]::Max($re, $Isl.Start + $NewCount)
        $reParse = $re
        while ($reParse -lt $Ed.Lines.Count -and -not $Ed.Lines[$reParse].Trim()) { $reParse++ }
        $regionLines = [string[]]@($Ed.Lines.GetRange($rs, $reParse - $rs))
        $pad = if ($Hole -and $null -ne $Hole.Pad -and $Hole.Pad -ge $rs -and $Hole.Pad -lt $reParse) { [int]$Hole.Pad } else { -1 }
        if ($pad -ge 0) { $regionLines[$pad - $rs] += $script:itemPad }
        $region = $regionLines -join "`n"
        $fresh = Get-WtMarkdownUnits $region -LineOffset $rs   # 배열 하나로 돌려준다 (@()로 다시 감싸지 않는다)
        if ($null -eq $fresh) { $fresh = @() }
        if ($pad -ge 0) {
            foreach ($u in $fresh) { if ($u.Start -le $pad -and $u.End -gt $pad) { $u.Text = @($Ed.Lines.GetRange($u.Start, $u.End - $u.Start)) -join "`n" } }
        }
        if (-not ($upSib -or $downSib)) { break }
        $ok = $fresh.Count -gt 0
        if ($ok -and $upSib) { $f = $fresh[0]; $ok = $f.Kind -eq 'list-item' -and $f.Depth -eq 0 -and $f.Start -eq $rs }
        if ($ok -and $downSib) { $f = $fresh[$fresh.Count - 1]; $ok = $f.Kind -eq 'list-item' -and $f.Depth -eq 0 -and $f.Start -eq $re - 1 -and $f.End -eq $re }
        if ($ok) { break }
        $allowSibling = $false
    }

    $doc = $Ed.Live.Document
    $removed = $b - $a + 1
    $wasRendered = $b -lt $Ed.Rendered
    $oldUnits = @(for ($i = $a; $i -le $b; $i++) { $units[$i] })
    $oldSecs = @(for ($i = $a; $i -le $b; $i++) { $Ed.Sections[$i] })
    for ($i = $b + 1; $i -lt $units.Count; $i++) { $units[$i].Start += $delta; $units[$i].End += $delta }
    $units.RemoveRange($a, $removed)
    $Ed.Sections.RemoveRange($a, $removed)
    $units.InsertRange($a, [object[]]$fresh)
    $Ed.Sections.InsertRange($a, [object[]]::new($fresh.Count))
    if ($wasRendered) { $Ed.Rendered += $fresh.Count - $removed } else { $Ed.Rendered = [Math]::Min($Ed.Rendered, $a) }
    $from = [Math]::Max(0, $a - 1); $to = [Math]::Min($units.Count - 1, $a + $fresh.Count)
    $before = @(for ($i = $from; $i -le $to; $i++) { $units[$i].Last })
    Set-WtMemoListIds $Ed $units $from $to
    $keep = 0; $keepEnd = 0
    if ($wasRendered) {
        $n = [Math]::Min($oldUnits.Count, $fresh.Count)
        while ($keep -lt $n -and $a + $keep -lt $Isl.First) {
            $o = $oldUnits[$keep]; $f = $fresh[$keep]; $sec = $oldSecs[$keep]
            if (-not ($sec -and $sec.Parent -and $o.Start -eq $f.Start -and $o.Kind -ceq $f.Kind -and $o.Depth -eq $f.Depth -and $o.Last -eq $f.Last -and $o.ParentNumber -ceq $f.ParentNumber -and $o.Text -ceq $f.Text)) { break }
            $keep++
        }
        while ($keepEnd -lt $n - $keep) {
            $i = $oldUnits.Count - 1 - $keepEnd
            $o = $oldUnits[$i]; $f = $fresh[$fresh.Count - 1 - $keepEnd]; $sec = $oldSecs[$i]
            if ($a + $i -le $Isl.Last -or -not ($sec -and $sec.Parent -and $o.Start + $delta -eq $f.Start -and $o.Kind -ceq $f.Kind -and $o.Depth -eq $f.Depth -and $o.Last -eq $f.Last -and $o.ParentNumber -ceq $f.ParentNumber -and $o.Text -ceq $f.Text)) { break }
            $keepEnd++
        }
    }
    $cover = $fresh.Count; $coverEnd = $fresh.Count - 1
    if ($Hole) {
        $cover = 0
        while ($cover -lt $fresh.Count -and $fresh[$cover].End -le $Hole.From) { $cover++ }
        $coverEnd = $cover - 1
        while ($coverEnd + 1 -lt $fresh.Count -and $fresh[$coverEnd + 1].Start -lt $Hole.To) { $coverEnd++ }
        $Hole.First = $a + $cover; $Hole.Last = $a + $coverEnd
    }
    for ($o = $keep; $o -lt $oldUnits.Count - $keepEnd; $o++) {
        $sec = $oldSecs[$o]
        if ($sec -and $sec.Parent) {
            if ($After -eq $sec) { $After = $sec.NextBlock }
            [void]$doc.Blocks.Remove($sec)
        }
    }
    if ($keepEnd) { $After = $oldSecs[$oldUnits.Count - $keepEnd] }
    for ($k = 0; $k -lt $keep + $keepEnd; $k++) {
        $o = if ($k -lt $keep) { $k } else { $oldUnits.Count - $keepEnd + ($k - $keep) }
        $f = if ($k -lt $keep) { $k } else { $fresh.Count - $keepEnd + ($k - $keep) }
        $sec = $oldSecs[$o]
        $fresh[$f].Base = $oldUnits[$o].Base
        $sec.Tag = $fresh[$f]
        $Ed.Sections[$a + $f] = $sec
    }
    if ($wasRendered) {
        for ($k = $keep; $k -lt $fresh.Count - $keepEnd; $k++) {
            if ($k -ge $cover -and $k -le $coverEnd) { continue }
            $sec = Get-WtMemoUnitSection $Ed $fresh[$k]
            $Ed.Sections[$a + $k] = $sec
            $at = if ($Hole -and $k -lt $cover) { $Hole.Holder } else { $After }
            if ($at) { $doc.Blocks.InsertBefore($at, $sec) } else { $doc.Blocks.Add($sec) }
        }
        for ($k = $cover; $k -le $coverEnd; $k++) { $Ed.Sections[$a + $k] = Get-WtMemoUnitSection $Ed $fresh[$k] }
        foreach ($i in @($from, $to)) {
            if ($i -ge $a -and $i -lt $a + $fresh.Count) { continue }
            if ($i -ge $Ed.Rendered -or $units[$i].Last -eq $before[$i - $from]) { continue }
            $old = $Ed.Sections[$i]
            Remove-WtMemoCachedSection $Ed $old
            $sec = Get-WtMemoUnitSection $Ed $units[$i]
            $doc.Blocks.InsertBefore($old, $sec)
            [void]$doc.Blocks.Remove($old)
            $Ed.Sections[$i] = $sec
        }
    }
    for ($o = $keep; $o -lt $oldUnits.Count - $keepEnd; $o++) {
        $sec = $oldSecs[$o]
        if ($sec -and [object]::ReferenceEquals($sec.Tag, $oldUnits[$o])) { Remove-WtMemoCachedSection $Ed $sec }
    }
    Start-WtMemoRenderTimer $Ed
    if ($Hole) { $Hole.SpacingFrom = $from; $Hole.SpacingTo = $to }
    else { Update-WtMemoSpacing $Ed $from $to }
}

function Complete-WtMemoIslandFocus($Ed) {
    if ($Ed.Island -and [object]::ReferenceEquals($Ed.FocusPending, $Ed.Island)) {
        $Ed.FocusPending = $null
        $window = [Windows.Window]::GetWindow($Ed.Root)
        if ((-not $window -or $window.IsActive) -and -not $Ed.FindBar.Bar.IsKeyboardFocusWithin) { [void]$Ed.IslandBox.Focus() }
    }
}

function Show-WtMemoIslandCaret($Ed) {
    $box = $Ed.IslandBox
    try {
        $r = $box.GetRectFromCharacterIndex($box.CaretIndex)
        if (-not $r.IsEmpty) { $box.BringIntoView([Windows.Rect]::new($r.X, $r.Y - 8, [Math]::Max(1, $r.Width), $r.Height + 16)) }
    } catch { }
}

function Invoke-WtMemoIslandWheel($S, $E) {
    $ed = $S.Tag
    $sv = Get-WtMemoScroller $ed.Live
    if (-not $sv) { return }
    $E.Handled = $true
    $sv.ScrollToVerticalOffset($sv.VerticalOffset - $E.Delta / 120 * 48)
}

function Get-WtMemoNeighbor($Ed, [int]$Start, [int]$End, [string]$Dir) {
    if ($Dir -eq 'Up') {
        $i = Get-WtMemoUnitBefore $Ed $Start
        if ($i -ge 0) { return $Ed.Units[$i] }
        return $null
    }
    $i = Get-WtMemoUnitAfter $Ed $End
    if ($i -lt $Ed.Units.Count) { return $Ed.Units[$i] }
    $null
}

function Move-WtMemoIsland($Ed, [ValidateSet('Up', 'Down', 'Left', 'Right', 'Home', 'End')][string]$Dir, [switch]$Extend) {
    $box = $Ed.IslandBox
    $isl = $Ed.Island
    $caret = Get-WtMemoIslandCaret $Ed
    $islLines = @($box.Text -split "\r?\n").Count
    $start = $isl.Start
    $end = $start + $islLines
    if ($Extend) {
        $selStart = $box.SelectionStart
        $selEnd = $selStart + $box.SelectionLength
        $anchor = Get-WtMemoIslandCaret $Ed $(if ($Dir -eq 'Up') { $selEnd } else { $selStart })
        $active = Get-WtMemoIslandCaret $Ed $(if ($Dir -eq 'Up') { $selStart } else { $selEnd })
        $Ed.Busy++
        try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
        $side = Get-WtMemoNeighbor $Ed $start $end $Dir
        if (-not $side) {
            $toLine = if ($Dir -eq 'Up') { $start } else { $end - 1 }
            $toCol = if ($Dir -eq 'Up') { 0 } else { $Ed.Lines[$toLine].Length }
            Open-WtMemoIsland $Ed $start $end $anchor.Line $anchor.Col $toLine $toCol
            return $true
        }
        $toLine = if ($Dir -eq 'Up') { $side.End - 1 } else { $side.Start }
        $range = Get-WtMemoUnitRange $Ed ([Math]::Min($start, $side.Start)) ([Math]::Max($end - 1, $side.End - 1))
        Open-WtMemoIsland $Ed $range[0] $range[1] $anchor.Line $anchor.Col $toLine $active.Col
        return $true
    }
    $fromLine = [string]@((Get-WtMemoIslandText $Ed) -split "\r?\n")[$caret.Line - $start]
    $textCol = [Math]::Max(0, $caret.Col - (Get-WtMemoLineLead $fromLine).Length)
    $Ed.Busy++
    try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
    if ($Dir -in 'Up', 'Down', 'Left', 'Right') {
        $line = if ($Dir -in 'Up', 'Left') { $start - 1 } else { $end }
        if ($line -ge 0 -and $line -lt $Ed.Lines.Count) {
            $col = if ($Dir -eq 'Left') { $Ed.Lines[$line].Length } elseif ($Dir -eq 'Right') { 0 } else { (Get-WtMemoLineLead $Ed.Lines[$line]).Length + $textCol }
            if ($isl.Last -lt $isl.First -or -not $Ed.Lines[$line].Trim()) { $Ed.LastEdit = [datetime]::MinValue }
            Open-WtMemoIslandAt $Ed $line $col
            return $true
        }
        $line = if ($line -lt 0) { $start } else { $end - 1 }
        $col = if ($Dir -in 'Up', 'Left') { 0 } else { $Ed.Lines[$line].Length }
        Open-WtMemoIslandAt $Ed $line $col
        return $true
    }
    $units = $Ed.Units
    if (-not $units.Count) { Open-WtMemoIslandAt $Ed 0 0; return $true }
    switch ($Dir) {
        'Home' { $u = $units[0]; Open-WtMemoIsland $Ed $u.Start $u.End $u.Start 0 }
        'End' { $u = $units[$units.Count - 1]; Complete-WtMemoRender $Ed ($units.Count - 1); Open-WtMemoIsland $Ed $u.Start $u.End ($u.End - 1) $Ed.Lines[$u.End - 1].Length }
    }
    $true
}

function Join-WtMemoIsland($Ed, [switch]$Next) {
    $isl = $Ed.Island
    $box = $Ed.IslandBox
    $caret = Get-WtMemoIslandCaret $Ed
    $islEnd = $isl.Start + @($box.Text -split "\r?\n").Count
    $Ed.Busy++
    try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
    if ($Next) {
        $n = Get-WtMemoNeighbor $Ed $isl.Start $islEnd 'Down'
        $endLine = if ($n) { $n.End } else { $Ed.Lines.Count }
        $range = Get-WtMemoUnitRange $Ed $caret.Line ([Math]::Max($caret.Line, $endLine - 1))
    } else {
        $p = Get-WtMemoNeighbor $Ed $caret.Line $caret.Line 'Up'
        $from = if ($p) { $p.Start } else { 0 }
        $range = Get-WtMemoUnitRange $Ed $from $caret.Line
    }
    Open-WtMemoIsland $Ed $range[0] $range[1] $caret.Line $caret.Col
}

function Remove-WtMemoBoundaryBlank($Ed, [switch]$Next) {
    $isl = $Ed.Island
    $box = $Ed.IslandBox
    $blankIsland = $isl.Last -lt $isl.First -and -not $box.Text.Trim()
    $check = if ($blankIsland) { $isl.Start } elseif ($Next) { $isl.End } else { $isl.Start - 1 }
    if ($check -lt 0 -or $check -ge $Ed.Lines.Count -or $Ed.Lines[$check].Trim()) { return $false }
    $unit = Find-WtMemoUnitIndex $Ed $check
    if ($unit -ge 0 -and $Ed.Units[$unit].End -gt $check) { return $false }
    if (-not $Next -and $isl.First -eq $isl.Last -and $Ed.Units[$isl.First].Kind -eq 'para') {
        Push-WtMemoBackspaceUndo $Ed
        $isl.Start = $check
        $isl.Original = $Ed.Lines[$check] + "`r`n" + $isl.Original
        Split-WtMemoIsland $Ed -Force
        Invoke-WtMemoEditorChanged $Ed
        return $true
    }
    $caret = Get-WtMemoIslandCaret $Ed
    if ($Ed.Lines.Count - ($isl.End - $isl.Start) + @($box.Text -split '\r?\n').Count -le 1) { return $true }
    if ($Next) { Push-WtMemoUndo $Ed } else { Push-WtMemoBackspaceUndo $Ed }
    $Ed.Busy++
    try {
        Close-WtMemoIsland $Ed
        $line = if ($blankIsland) { $caret.Line } elseif ($Next) { $caret.Line + 1 } else { $caret.Line - 1 }
        $first = (Get-WtMemoUnitBefore $Ed $line) + 1
        Complete-WtMemoRender $Ed $first
        $after = if ($first -lt $Ed.Rendered) { $Ed.Sections[$first] } else { $null }
        $change = @{ Start = $line; End = $line + 1; First = $first; Last = $first - 1 }
        $Ed.Lines.RemoveAt($line)
        Update-WtMemoRegion $Ed $change 0 $after
        $to = if ($blankIsland -and -not $Next) { [Math]::Max(0, $line - 1) } else { [Math]::Min($caret.Line - $(if ($line -lt $caret.Line) { 1 } else { 0 }), $Ed.Lines.Count - 1) }
        $col = if ($blankIsland -and -not $Next) { $Ed.Lines[$to].Length } else { $caret.Col }
        Open-WtMemoIslandAt $Ed $to $col
        $Ed.LastEdit = [datetime]::MinValue
        Invoke-WtMemoEditorChanged $Ed
    } finally { $Ed.Busy-- }
    $true
}

# ---- 실시간: 키
function Get-WtMemoBoxLine($Box, [int]$Index) {
    $l = $Box.GetLineIndexFromCharacterIndex($Index)
    if ($l -lt 0 -or $Box.LineCount -lt 0) { $Box.UpdateLayout(); $l = $Box.GetLineIndexFromCharacterIndex($Index) }
    $l
}

function Invoke-WtMemoIslandKey($S, $E) {
    $ed = $S.Tag
    if (-not $ed.Island -or $E.Handled) { return }
    $key = Get-WtMemoKey $E
    $mods = [Windows.Input.Keyboard]::Modifiers
    $ctrl = ($mods -band 'Control') -ne 0
    $shift = ($mods -band 'Shift') -ne 0
    $alt = ($mods -band 'Alt') -ne 0
    $box = $S
    $len = $box.Text.Length
    $caret = $box.CaretIndex
    $noSel = $box.SelectionLength -eq 0
    try {
        if ($E.Key -eq 'ImeProcessed') {
            if ($key -in 'Up', 'Down' -and -not $ctrl -and -not $alt -and -not $shift) { Add-WtMemoImePending $box $(if ($key -eq 'Up') { 'up' } else { 'down' }) }
            return
        }
        switch ($key) {
            'Up' {
                if ($alt -or $ctrl) { return }
                $first = (Get-WtMemoBoxLine $box $caret) -le 0
                if ($first) { $E.Handled = Move-WtMemoIsland $ed Up -Extend:$shift }
            }
            'Down' {
                if ($alt -or $ctrl) { return }
                $at = Get-WtMemoBoxLine $box ($caret + $(if ($shift) { $box.SelectionLength } else { 0 }))
                $last = $at -ge $box.LineCount - 1
                if ($last) { $E.Handled = Move-WtMemoIsland $ed Down -Extend:$shift }
            }
            'Left' { if (-not $shift -and -not $ctrl -and $noSel -and $caret -eq 0) { $E.Handled = Move-WtMemoIsland $ed Left } }
            'Right' { if (-not $shift -and -not $ctrl -and $noSel -and $caret -eq $len) { $E.Handled = Move-WtMemoIsland $ed Right } }
            'Home' { if ($ctrl -and -not $shift) { $E.Handled = Move-WtMemoIsland $ed Home } }
            'End' { if ($ctrl -and -not $shift) { $E.Handled = Move-WtMemoIsland $ed End } }
            { $_ -in 'Prior', 'PageUp' } { $E.Handled = Move-WtMemoIslandPage $ed -1 }
            { $_ -in 'Next', 'PageDown' } { $E.Handled = Move-WtMemoIslandPage $ed 1 }
            'Back' {
                if ($noSel -and $caret -eq 0 -and -not $ctrl -and -not $shift -and -not $alt -and $ed.Island.Prefix) { Invoke-WtMemoItemBackspace $ed; $E.Handled = $true; break }
                if ($noSel -and -not $ctrl -and -not $alt -and $caret -gt 0 -and $box.Text[$caret - 1] -eq "`n") { Push-WtMemoBackspaceUndo $ed }
                if ($noSel -and $caret -eq 0 -and -not $ctrl -and (Remove-WtMemoBoundaryBlank $ed)) { $E.Handled = $true; break }
                if ($noSel -and $caret -eq 0 -and -not $ctrl -and $ed.Island.Start -gt 0) {
                    Push-WtMemoBackspaceUndo $ed
                    Join-WtMemoIsland $ed
                    $b = $ed.IslandBox
                    $i = $b.CaretIndex
                    if ($i -gt 0) {
                        $cut = if ($i -ge 2 -and $b.Text.Substring($i - 2, 2) -eq "`r`n") { 2 } else { 1 }
                        $b.Select($i - $cut, $cut)
                        $b.SelectedText = ''
                        $b.Select($i - $cut, 0)
                    }
                    $E.Handled = $true
                }
            }
            'Delete' {
                if ($noSel -and $caret -eq $len -and -not $ctrl -and (Remove-WtMemoBoundaryBlank $ed -Next)) { $E.Handled = $true; break }
                if ($noSel -and $caret -eq $len -and -not $ctrl -and $ed.Island.End -lt $ed.Lines.Count) {
                    Push-WtMemoUndo $ed
                    Join-WtMemoIsland $ed -Next
                    $b = $ed.IslandBox
                    $i = $b.CaretIndex
                    if ($i -lt $b.Text.Length) {
                        $cut = if ($b.Text.Length - $i -ge 2 -and $b.Text.Substring($i, 2) -eq "`r`n") { 2 } else { 1 }
                        $b.Select($i, $cut)
                        $b.SelectedText = ''
                        $b.Select($i, 0)
                    }
                    $E.Handled = $true
                }
            }
            'A' {
                if ($ctrl -and -not $shift -and -not $alt) {
                    $ed.Busy++
                    try { Close-WtMemoIsland $ed } finally { $ed.Busy-- }
                    $last = $ed.Lines.Count - 1
                    Open-WtMemoIsland $ed 0 $ed.Lines.Count 0 0 $last $ed.Lines[$last].Length
                    $E.Handled = $true
                }
            }
            'Z' { if ($ctrl -and -not $alt) { if ($shift) { Invoke-WtMemoRedo $ed } else { Invoke-WtMemoUndo $ed }; $E.Handled = $true } }
            'Y' { if ($ctrl -and -not $alt -and -not $shift) { Invoke-WtMemoRedo $ed; $E.Handled = $true } }
        }
    } catch { Show-WtError $_ '메모 편집' }
}

function Move-WtMemoIslandPage($Ed, [int]$Dir) {
    $sv = Get-WtMemoScroller $Ed.Live
    if (-not $sv) { return $false }
    $box = $Ed.IslandBox
    if ($Ed.CaretPending) {
        $Ed.Live.UpdateLayout()
        Show-WtMemoIslandCaret $Ed
        $Ed.CaretPending = $false
        $Ed.Live.UpdateLayout()
    }
    $r = $box.GetRectFromCharacterIndex($box.CaretIndex)
    $pt = $box.TranslatePoint([Windows.Point]::new($r.X, $r.Y + $r.Height / 2), $Ed.Live)
    if ($Dir -gt 0) {
        $Ed.Live.UpdateLayout()
        while ($Ed.Rendered -lt $Ed.Units.Count -and $sv.ExtentHeight -lt $sv.VerticalOffset + 2 * $sv.ViewportHeight) {
            Complete-WtMemoRender $Ed ($Ed.Rendered + 20)
            $Ed.Live.UpdateLayout()
        }
    }
    $was = $sv.VerticalOffset
    $sv.ScrollToVerticalOffset($was + $Dir * $sv.ViewportHeight)
    $Ed.Live.UpdateLayout()
    $edge = [Math]::Abs($sv.VerticalOffset - $was) -lt $sv.ViewportHeight - 1
    if ($Dir -gt 0 -and -not $edge -and $Ed.Rendered -eq $Ed.Units.Count -and $Ed.Rendered -gt 0) {
        $endBlock = $Ed.Sections[-1]
        if ($endBlock.Parent) {
            $endRect = $endBlock.ContentEnd.GetCharacterRect('Backward')
            $edge = -not $endRect.IsEmpty -and $endRect.Bottom -le $sv.ViewportHeight
        }
    }
    $Ed.Busy++
    try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
    if ($edge -and $Ed.Units.Count) {
        if ($Dir -gt 0) {
            Complete-WtMemoRender $Ed ($Ed.Units.Count - 1)
            $u = $Ed.Units[$Ed.Units.Count - 1]
            Open-WtMemoIsland $Ed $u.Start $u.End ($u.End - 1) $Ed.Lines[$u.End - 1].Length
        } else {
            $u = $Ed.Units[0]
            Open-WtMemoIsland $Ed $u.Start $u.End $u.Start 0
        }
        return $true
    }
    $Ed.Live.UpdateLayout()
    $hit = Find-WtMemoLiveHit $Ed $pt -BlocksOnly
    if ($hit) { Open-WtMemoIslandAt $Ed $hit.Line $hit.Col }
    else { Open-WtMemoIslandAt $Ed $Ed.Caret.Line $Ed.Caret.Col }
    $true
}

# ---- 실시간: 마우스
function Get-WtMemoBlockEdge($Block, $View, [switch]$End) {
    if ($Block -is [Windows.Documents.Section]) {
        $child = if ($End) { $Block.Blocks.LastBlock } else { $Block.Blocks.FirstBlock }
        $edge = Get-WtMemoBlockEdge $child $View -End:$End
        if ($End) { return $edge + $Block.Padding.Bottom + $Block.BorderThickness.Bottom }
        return $edge - $Block.Padding.Top - $Block.BorderThickness.Top
    }
    if ($Block -is [Windows.Documents.BlockUIContainer] -and $Block.Child) {
        $point = $Block.Child.TranslatePoint([Windows.Point]::new(0, 0), $View)
        return $point.Y + $(if ($End) { $Block.Child.ActualHeight } else { 0 })
    }
    $rect = if ($End) { $Block.ContentEnd.GetCharacterRect('Backward') } else { $Block.ContentStart.GetCharacterRect('Forward') }
    if ($End) {
        $height = $Block.LineHeight
        if ([double]::IsNaN($height)) { $height = $rect.Height }
        return $rect.Top + [Math]::Max($height, $rect.Height) + $Block.Padding.Bottom + $Block.BorderThickness.Bottom
    }
    $rect.Top - $Block.Padding.Top - $Block.BorderThickness.Top
}

function Find-WtMemoBlankHit($Ed, $Point, $Block) {
    $isl = $Ed.Island
    $delta = if ($isl) { @($Ed.IslandBox.Text -split '\r?\n').Count - ($isl.End - $isl.Start) } else { 0 }
    foreach ($next in @($Block, $Block.NextBlock)) {
        $prev = if ($next) { $next.PreviousBlock } else { $Block }
        $from = 0; $to = $Ed.Lines.Count + $delta
        if ($prev) {
            $from = if ($isl -and [object]::ReferenceEquals($prev, $isl.Holder)) { $isl.End + $delta } else { $prev.Tag.End + $(if ($isl -and $prev.Tag.Start -ge $isl.End) { $delta } else { 0 }) }
        }
        if ($next) {
            $to = if ($isl -and [object]::ReferenceEquals($next, $isl.Holder)) { $isl.Start } else { $next.Tag.Start + $(if ($isl -and $next.Tag.Start -ge $isl.End) { $delta } else { 0 }) }
        } elseif ($Ed.Rendered -lt $Ed.Units.Count) { continue }
        if ($to -le $from) { continue }
        $top = if ($prev) {
            $edge = if ($prev -is [Windows.Documents.Section]) { $prev.Blocks.LastBlock } else { $prev }
            Get-WtMemoBlockEdge $edge $Ed.Live -End
        } else { 0 }
        $bottom = if ($next) {
            $edge = if ($next -is [Windows.Documents.Section]) { $next.Blocks.FirstBlock } else { $next }
            Get-WtMemoBlockEdge $edge $Ed.Live
        } else { $top + ($to - $from) * (Get-WtFontSize 'BodyLine') }
        if (-not $prev) { $top = $bottom - ($to - $from) * (Get-WtFontSize 'BodyLine') }
        if ($bottom -gt $top -and $Point.Y -ge $top -and $Point.Y -lt $bottom) {
            $row = [Math]::Max(0, ($to - $from) - [Math]::Ceiling(($bottom - $Point.Y) / (Get-WtFontSize 'BodyLine')))
            $line = $from + [int]$row
            return @{ Line = $line; Col = 0; Unit = $null }
        }
    }
    $null
}

function Find-WtMemoLiveHit($Ed, [Windows.Point]$Point, [switch]$BlocksOnly) {
    $view = $Ed.Live
    $tp = Get-WtMarkdownPositionFromPoint $view $Point
    if (-not $tp) { return $null }
    $block = $tp.Parent
    while ($block -and -not [object]::ReferenceEquals($block.Parent, $view.Document)) { $block = [Windows.LogicalTreeHelper]::GetParent($block) }
    if ($block -and -not $BlocksOnly) {
        $blank = Find-WtMemoBlankHit $Ed $Point $block
        if ($blank) { return $blank }
    }
    $sec = $tp.Parent
    while ($sec -and -not ($sec -is [Windows.Documents.Section] -and $sec.Tag -is [hashtable] -and $sec.Tag.ContainsKey('Kind'))) {
        $sec = [Windows.LogicalTreeHelper]::GetParent($sec)
    }
    if (-not $sec) { return $null }
    $u = $sec.Tag
    $rendered = ''
    try {
        $table = Get-WtMarkdownTableBlock $tp
        $rendered = if ($table) { (Get-WtMemoRenderedPrefix $sec.ContentStart $table.ElementStart) + "`n" + (Get-WtMemoRenderedPrefix $tp.DocumentStart $tp) }
        else { Get-WtMemoRenderedPrefix $sec.ContentStart $tp }
    } catch { }
    $lead = if ($u.Kind -eq 'list-item' -and $u.End -eq $u.Start + 1) { Get-WtMemoLineLead $u.Text } else { '' }
    $offset = $lead.Length + (Get-WtMemoSourceOffset $rendered $u.Text.Substring($lead.Length))
    $parts = @($u.Text.Substring(0, $offset) -split "`n")
    $line = $u.Start + $parts.Count - 1
    $isl = $Ed.Island
    if ($isl -and $u.Start -ge $isl.End) { $line += @($Ed.IslandBox.Text -split "\r?\n").Count - ($isl.End - $isl.Start) }
    @{ Line = $line; Col = $parts[-1].Length; Unit = $u }
}

function Get-WtMemoTableKey($Holder) {
    $sec = $Holder
    while ($sec -and -not ($sec -is [Windows.Documents.Section] -and $sec.Tag -is [hashtable] -and $sec.Tag.ContainsKey('Kind'))) {
        $sec = [Windows.LogicalTreeHelper]::GetParent($sec)
    }
    if (-not $sec) { return $null }
    $u = $sec.Tag
    $start = $u.Start
    $ed = Find-WtMemoEditorFrom $sec.Parent
    $isl = if ($ed) { $ed.Island }
    if ($isl -and $u.Start -ge $isl.End) { $start += @($ed.IslandBox.Text -split "\r?\n").Count - ($isl.End - $isl.Start) }
    '{0}:{1}' -f $start, $sec.ContentStart.GetOffsetToPosition($Holder.ElementStart)
}

function Get-WtMemoRenderedPrefix($Start, $End) {
    $sb = [Text.StringBuilder]::new()
    $tp = $Start
    $guard = 0
    while ($tp -and $tp.CompareTo($End) -lt 0 -and $guard -lt 100000) {
        $guard++
        $ctx = $tp.GetPointerContext('Forward')
        if ($ctx -eq 'Text') {
            if ($tp.Parent.Tag -ceq 'OutlineNumber') { $tp = $tp.Parent.ElementEnd; continue }
            $run = $tp.GetTextInRun('Forward')
            $left = $tp.GetOffsetToPosition($End)
            if ($left -lt $run.Length) { [void]$sb.Append($run.Substring(0, [Math]::Max(0, $left))); break }
            [void]$sb.Append($run)
            $tp = $tp.GetPositionAtOffset($run.Length)
            continue
        }
        if ($ctx -eq 'ElementEnd' -or $ctx -eq 'EmbeddedElement') { [void]$sb.Append("`n") }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    $sb.ToString()
}

function Get-WtMemoSourceOffset([string]$Rendered, [string]$Source) {
    $j = 0
    foreach ($c in $Rendered.ToCharArray()) {
        if ([char]::IsWhiteSpace($c) -or ([int]$c -ge 0xE000 -and [int]$c -le 0xF8FF)) { continue }
        $k = $Source.IndexOf($c, $j)
        if ($k -lt 0 -or $k - $j -gt 400) { continue }
        $j = $k + 1
    }
    if ($Rendered.Length -and [char]::IsWhiteSpace($Rendered[$Rendered.Length - 1])) {
        while ($j -lt $Source.Length -and $Source[$j] -in ' ', "`t", '|', "`n") { $j++ }
    }
    if ($j -lt $Source.Length -and ($j -eq 0 -or $Source[$j - 1] -eq "`n")) {
        $m = [regex]::Match($Source.Substring($j), '^\s*(?:>\s?)*(?:#{1,6}\s+|(?:(?:[-*+]|\d{1,9}[.)])\s+(?:>\s?)*)+(?:\[[ xX]\]\s+)?)?')
        $j += $m.Length
    }
    $j
}

function Test-WtMemoClickThrough($El, $Stop) {
    $pending = [Collections.Generic.Queue[object]]::new()
    $seen = [Collections.Generic.HashSet[Windows.DependencyObject]]::new()
    if ($El) { $pending.Enqueue($El) }
    while ($pending.Count) {
        $node = $pending.Dequeue()
        if ([object]::ReferenceEquals($node, $Stop) -or -not $seen.Add($node)) { continue }
        if ($node -is [Windows.Controls.Primitives.ButtonBase] -or $node -is [Windows.Documents.Hyperlink] -or
            $node -is [Windows.Controls.Primitives.ScrollBar] -or $node -is [Windows.Controls.TextBox]) { return $true }
        $logical = [Windows.LogicalTreeHelper]::GetParent($node)
        if ($logical) { $pending.Enqueue($logical) }
        if ($node -is [Windows.Media.Visual] -or $node -is [Windows.Media.Media3D.Visual3D]) {
            $visual = [Windows.Media.VisualTreeHelper]::GetParent($node)
            if ($visual) { $pending.Enqueue($visual) }
        }
    }
    $false
}

function Invoke-WtMemoLiveMouseDown($S, $E) {
    $ed = $S.Tag.Editor
    if (-not $ed -or $ed.Mode -ne 'live' -or -not $ed.Enabled) { return }
    if (Test-WtMemoClickThrough $E.OriginalSource $S) { return }
    try {
        if ($ed.Island -and $ed.Island.Prefix -and $ed.IslandPanel.IsArrangeValid) {
            $in = $E.GetPosition($ed.IslandPanel)
            if ($in.X -ge 0 -and $in.Y -ge 0 -and $in.X -le $ed.IslandPanel.ActualWidth -and $in.Y -le $ed.IslandPanel.ActualHeight) {
                $box = $ed.IslandBox
                [void]$box.Focus()
                $at = $E.GetPosition($box)
                if ($at.X -ge 0) {
                    $y = [Math]::Max(1, [Math]::Min($at.Y, $box.ActualHeight - 1))
                    $i = $box.GetCharacterIndexFromPoint([Windows.Point]::new($at.X, $y), $true)
                    if ($i -ge 0) {
                        $r = $box.GetRectFromCharacterIndex($i)
                        if (-not $r.IsEmpty -and $i -lt $box.Text.Length -and $at.X -gt $r.X + $r.Width / 2) { $i++ }
                        $box.Select($i, 0)
                    }
                } elseif ($ed.Island.TaskFrom -ge 0 -and $in.X -ge $ed.Island.TaskFrom) { Switch-WtMemoIslandTask $ed }
                else { $box.Select(0, 0) }
                $E.Handled = $true
                return
            }
        }
        $pt = $E.GetPosition($S)
        $hit = Find-WtMemoLiveHit $ed $pt
        $shift = ([Windows.Input.Keyboard]::Modifiers -band 'Shift') -ne 0
        if ($shift -and $ed.Island) {
            $anchor = Get-WtMemoIslandCaret $ed $ed.IslandBox.SelectionStart
            if ($hit) { Open-WtMemoIslandAt $ed $anchor.Line $anchor.Col $hit.Line $hit.Col }
            $E.Handled = $true
            return
        }
        if (-not $hit) {
            $last = $ed.Lines.Count - 1
            $hit = @{ Line = $last; Col = $ed.Lines[$last].Length }
        }
        Open-WtMemoIslandAt $ed $hit.Line $hit.Col
        $ed.Drag = @{ Line = $hit.Line; Col = $hit.Col }
        [void]$S.CaptureMouse()
        $E.Handled = $true
    } catch { Show-WtError $_ '메모 편집' }
}

function Invoke-WtMemoLiveKey($S, $E) {
    $ed = $S.Tag.Editor
    if (-not $ed -or $ed.Island -or $ed.Mode -ne 'live' -or -not $ed.Enabled -or $E.Handled) { return }
    if (-not $S.IsKeyboardFocused) { return }   # 섬 · 단추 등 안쪽 요소의 키는 그쪽이 처리한다
    $mods = Get-WtMemoEditorModifiers
    if ($mods -eq 'Control' -and $E.Key -eq 'V') {
        $E.Handled = $true
        Invoke-WtMemoContextAction $ed 'Paste'
        return
    }
    if ($mods -band ([Windows.Input.ModifierKeys]::Control -bor [Windows.Input.ModifierKeys]::Alt)) { return }
    $key = Get-WtMemoKey $E
    $skip = 'LeftShift', 'RightShift', 'LeftCtrl', 'RightCtrl', 'LeftAlt', 'RightAlt', 'LWin', 'RWin', 'Escape', 'Tab', 'Apps', 'CapsLock', 'HangulMode', 'HanjaMode'
    if ($key -in $skip -or ($key -ge [Windows.Input.Key]::F1 -and $key -le [Windows.Input.Key]::F24)) { return }
    try {
        Open-WtMemoIslandAt $ed $ed.Caret.Line $ed.Caret.Col
        if ($key -in 'Up', 'Down', 'Left', 'Right') { Invoke-WtMemoIslandKey $ed.IslandBox $E }
        if ($key -in 'Up', 'Down', 'Left', 'Right', 'Home', 'End', 'PageUp', 'PageDown') { $E.Handled = $true }
    } catch { Show-WtError $_ '메모 편집' }
}

function Invoke-WtMemoLiveMouseMove($S, $E) {
    $ed = $S.Tag.Editor
    if (-not $ed -or -not $ed.Drag -or $E.LeftButton -ne 'Pressed' -or -not $ed.Island) { return }
    $box = $ed.IslandBox
    if (-not $box.IsArrangeValid) { return }
    $p = $E.GetPosition($box)
    $anchor = $ed.Drag
    if ($p.Y -ge 0 -and $p.Y -le $box.ActualHeight) {
        $i = $box.GetCharacterIndexFromPoint($p, $true)
        if ($i -ge 0) {
            $a = Get-WtMemoIslandIndex $ed $anchor.Line $anchor.Col
            Select-WtMemoIslandRange $box $a $i
        }
        return
    }
    $hit = Find-WtMemoLiveHit $ed ($E.GetPosition($S))
    if ($hit) { Open-WtMemoIslandAt $ed $anchor.Line $anchor.Col $hit.Line $hit.Col }
}

function Invoke-WtMemoLiveMouseUp($S, $E) {
    $ed = $S.Tag.Editor
    if (-not $ed -or -not $ed.Drag) { return }
    $ed.Drag = $null
    $S.ReleaseMouseCapture()
    if ($ed.Island) { [void]$ed.IslandBox.Focus() }
}

# ---- 실행 취소 (실시간 모드)
function Get-WtMemoSnapshot($Ed, $IslandText = $null) {
    $caret = if ($Ed.Island) { Get-WtMemoIslandCaret $Ed } else { $Ed.Caret }
    $text = if ($Ed.Island -and $null -ne $IslandText) {
        $isl = $Ed.Island
        $before = if ($isl.Start -gt 0) { @($Ed.Lines.GetRange(0, $isl.Start)) } else { @() }
        $after = if ($isl.End -lt $Ed.Lines.Count) { @($Ed.Lines.GetRange($isl.End, $Ed.Lines.Count - $isl.End)) } else { @() }
        (@($before) + @($IslandText -split "\r?\n") + @($after)) -join "`n"
    } else { (Get-WtMemoEditorText $Ed).Replace("`r`n", "`n") }
    @{ Text = $text; Line = $caret.Line; Col = $caret.Col }
}

function Push-WtMemoUndo($Ed) {
    if ($Ed.Mode -ne 'live') { return }
    Add-WtMemoUndoEntry $Ed (Get-WtMemoSnapshot $Ed)
    $Ed.LastEdit = [datetime]::MinValue
}

function Push-WtMemoBackspaceUndo($Ed) {
    Push-WtMemoUndo $Ed
    $caret = Get-WtMemoIslandCaret $Ed
    $Ed.Undo[-1].Line = $caret.Line; $Ed.Undo[-1].Col = $caret.Col
}

function Add-WtMemoTypingUndo($Ed) {
    $now = [datetime]::UtcNow
    if ($Ed.Redo.Count -and $Ed.Undo.Count) {
        $caret = Get-WtMemoIslandCaret $Ed
        $Ed.Undo[-1].Line = $caret.Line; $Ed.Undo[-1].Col = $caret.Col
        $Ed.Redo.Clear()
    } elseif ($now - $Ed.LastEdit -gt $script:undoPause) {
        Add-WtMemoUndoEntry $Ed (Get-WtMemoSnapshot $Ed ((Get-WtMemoIslandPrefix $Ed) + $Ed.IslandPrev))
    }
    $Ed.LastEdit = $now
}

function Add-WtMemoUndoEntry($Ed, $Snap) {
    if ($Ed.Redo.Count -and $Ed.Undo.Count) { $Ed.Undo.RemoveAt($Ed.Undo.Count - 1) }
    $Ed.Redo.Clear()
    if ($Ed.Undo.Count -and $Ed.Undo[$Ed.Undo.Count - 1].Text -ceq $Snap.Text) { return }
    $Ed.Undo.Add($Snap)
    if ($Ed.Undo.Count -gt $script:undoLimit) { $Ed.Undo.RemoveAt(0) }
}

function Invoke-WtMemoUndo($Ed) { Restore-WtMemoSnapshot $Ed $Ed.Undo $Ed.Redo }
function Invoke-WtMemoRedo($Ed) { Restore-WtMemoSnapshot $Ed $Ed.Redo $Ed.Undo }

function Restore-WtMemoSnapshot($Ed, $From, $To) {
    $current = Get-WtMemoSnapshot $Ed
    $snap = $null
    while ($From.Count) {
        $snap = $From[$From.Count - 1]
        $From.RemoveAt($From.Count - 1)
        if ($snap.Text -cne $current.Text) { break }
        $snap = $null
    }
    if (-not $snap) { return }
    $same = $Ed.Island -and $Ed.Island.Pad -lt 0 -and -not $Ed.Composing -and -not $Ed.ImePending -and
        [string]::Equals($snap.Text, [string]::Join("`n", $Ed.Lines), [StringComparison]::Ordinal)
    $Ed.Busy++
    try {
        $Ed.Loading = $true
        try {
            if ($Ed.Island) {
                $before = $Ed.IslandBox.Text
                if ($Ed.IslandBox.IsKeyboardFocused) { [void]$Ed.Live.Focus() }
                if ($before -cne $Ed.IslandBox.Text) { $current = Get-WtMemoSnapshot $Ed }
                if ($same) { $Ed.IslandBox.Text = $Ed.Island.Original.Substring(([string]$Ed.Island.Prefix).Length) }
                Close-WtMemoIsland $Ed -NoRender:(-not $same)
            }
            if ([object]::ReferenceEquals($To, $Ed.Undo) -and $To.Count) { $To.RemoveAt($To.Count - 1) }
            $To.Add($current)
            if ($Ed.Redo.Count) { $Ed.Undo.Add($snap) }
            if (-not $same) { Set-WtMemoLines $Ed $snap.Text }
        } finally { $Ed.Loading = $false }
        if (-not $same) { Update-WtMemoLive $Ed }
    } finally { $Ed.Busy-- }
    $Ed.LastEdit = [datetime]::MinValue
    Open-WtMemoIslandAt $Ed $snap.Line $snap.Col
    Invoke-WtMemoEditorChanged $Ed
}

# ---- 원문 칸 · 섬 공통: 편집 명령
function Get-WtMemoBoxState($Box) {
    $shift = Get-WtMemoBoxShift $Box
    if (-not $shift) { return @{ Text = $Box.Text; Start = $Box.SelectionStart; Length = $Box.SelectionLength } }
    @{ Text = ([string]$Box.Tag.Island.Prefix) + $Box.Text; Start = $Box.SelectionStart + $shift; Length = $Box.SelectionLength }
}

function Invoke-WtMemoBoxEdit($Box, $Edit) {
    if (-not $Edit) { return $false }
    $ed = $Box.Tag
    $shift = Get-WtMemoBoxShift $Box
    $change = [bool]($Edit.Length -or $Edit.Insert)
    $refit = $false
    if ($shift -and $change -and [int]$Edit.Start -lt $shift) {
        Push-WtMemoUndo $ed
        Set-WtMemoIslandRaw $ed
        $shift = 0; $refit = $true
    }
    if (-not $change) { $Box.Select([Math]::Max(0, [int]$Edit.SelStart - $shift), [int]$Edit.SelLength); return $true }
    if ($Box -eq $ed.IslandBox) { Push-WtMemoUndo $ed }
    $Box.BeginChange()
    try {
        $Box.Select($Edit.Start - $shift, $Edit.Length)
        $Box.SelectedText = [string]$Edit.Insert
        $Box.Select([Math]::Max(0, [int]$Edit.SelStart - $shift), [int]$Edit.SelLength)
    } finally { $Box.EndChange() }
    if ($Box -eq $ed.IslandBox) { $ed.LastEdit = [datetime]::MinValue }
    if ($refit -and $ed.Island) { $ed.Island.Refit = $true; Request-WtMemoIslandSplit $ed }
    $true
}

function Invoke-WtMemoItemEdit($Ed, [scriptblock]$GetEdit) {
    $isl = $Ed.Island
    $box = $Ed.IslandBox
    if (-not $isl -or -not $isl.Prefix -or $Ed.Busy -or $Ed.Drag -or $Ed.Composing -or $Ed.ImePending) { return 'wide' }
    if ($isl.End - $isl.Start -ne 1 -or $isl.Last -ne $isl.First -or $box.Text.IndexOf([char]10) -ge 0) { return 'wide' }
    $units = $Ed.Units
    $id = $units[$isl.First].ListId
    $a = $isl.First; while ($a -gt 0 -and $units[$a - 1].Kind -eq 'list-item' -and $units[$a - 1].ListId -eq $id) { $a-- }
    $b = $isl.First; while ($b + 1 -lt $units.Count -and $units[$b + 1].Kind -eq 'list-item' -and $units[$b + 1].ListId -eq $id) { $b++ }
    $ws = [Math]::Max(0, $units[$a].Start - 1); $we = $units[$b].End
    $k = $isl.Start - $ws
    $old = [string[]]@($Ed.Lines.GetRange($ws, $we - $ws))
    $prefix = [string]$isl.Prefix
    $old[$k] = $prefix + $box.Text
    $off = 0
    for ($i = 0; $i -lt $k; $i++) { $off += $old[$i].Length + 2 }
    $text = $old -join "`r`n"
    $edit = & $GetEdit @{ Text = $text; Start = $off + $prefix.Length + $box.SelectionStart; Length = $box.SelectionLength }
    if (-not $edit) { return 'none' }
    if (-not $edit.Length -and -not $edit.Insert) { return 'wide' }
    $newText = $text.Remove([int]$edit.Start, [int]$edit.Length).Insert([int]$edit.Start, [string]$edit.Insert)
    $new = @($newText -split "\r?\n")
    if ($new.Count -ne $old.Count) { return 'wide' }
    $newOff = 0
    for ($i = 0; $i -lt $k; $i++) { $newOff += $new[$i].Length + 2 }
    $lead = Get-WtMemoLineLead $new[$k]
    $selStart = [int]$edit.SelStart - $newOff - $lead.Length
    $content = $new[$k].Substring($lead.Length)
    if (-not $lead -or $selStart -lt 0 -or $selStart + [int]$edit.SelLength -gt $content.Length) { return 'wide' }
    $null = Push-WtMemoUndo $Ed
    for ($i = 0; $i -lt $new.Count; $i++) { if ($i -ne $k -and $new[$i] -cne $old[$i]) { $Ed.Lines[$ws + $i] = $new[$i] } }
    $isl.Prefix = $lead
    if ($content -cne $box.Text -or $box.SelectionStart -ne $selStart -or $box.SelectionLength -ne [int]$edit.SelLength) {
        $Ed.Loading = $true
        $box.BeginChange()
        try {
            if ($content -cne $box.Text) { $box.Text = $content }
            $box.Select($selStart, [int]$edit.SelLength)
        } finally { $box.EndChange(); $Ed.Loading = $false }
    }
    $Ed.IslandPrev = $box.Text
    $null = Split-WtMemoIsland $Ed -Force
    $Ed.LastEdit = [datetime]::MinValue
    $null = Invoke-WtMemoEditorChanged $Ed
    'done'
}

function Invoke-WtMemoItemBackspace($Ed) {
    $r = Invoke-WtMemoItemEdit $Ed { param($s) Get-WtMemoItemBackspaceEdit $s }
    if ($r -ne 'wide') { return }
    $box = Expand-WtMemoIslandFor $Ed.IslandBox 'Up'
    $edit = Get-WtMemoItemBackspaceEdit (Get-WtMemoBoxState $box)
    if ($edit) {
        [void](Invoke-WtMemoBoxEdit $box $edit)
        if ($Ed.Island) { $Ed.Island.Refit = $true; Request-WtMemoIslandSplit $Ed }
    }
}

function Get-WtMemoKey($E) {
    if ($E.Key -eq 'System') { return $E.SystemKey }
    if ($E.Key -eq 'ImeProcessed') { return $E.ImeProcessedKey }
    $E.Key
}

function Test-WtMemoEmptyItem($State, [switch]$Top) {
    if ($State.Length) { return $false }
    $t = $State.Text
    $i = $State.Start
    $ls = if ($i -gt 0) { $t.LastIndexOf("`n", $i - 1) + 1 } else { 0 }
    $le = $t.IndexOf("`n", $i)
    if ($le -lt 0) { $le = $t.Length }
    $line = $t.Substring($ls, $le - $ls).TrimEnd("`r")
    $line -match $(if ($Top) { '^([-*+]|\d{1,9}[.)])\s*(\[[ xX]\]\s*)?$' } else { '^\s+([-*+]|\d{1,9}[.)])\s*(\[[ xX]\]\s*)?$' })
}

function Add-WtMemoImePending($Box, [string]$Kind, $Extra = $null) {
    $ed = $Box.Tag
    $ed.ImePending = @{ Box = $Box; Kind = $Kind; Text = $Box.Text; Caret = $Box.CaretIndex; Extra = $Extra; Queued = $false; At = [datetime]::UtcNow }
    Request-WtMemoImeCompletion $ed.ImePending
}

function Request-WtMemoImeCompletion($Request) {
    if ($Request.Queued -or $Request.Box.Tag.Composing) { return }
    $Request.Queued = $true
    [void]$Request.Box.Dispatcher.BeginInvoke([Action[object]] { param($p) Complete-WtMemoImePending $p },
        [Windows.Threading.DispatcherPriority]::Background, [object[]]@($Request))
}

function Complete-WtMemoImePending($p) {
    $box = $p.Box
    $ed = $box.Tag
    if (-not [object]::ReferenceEquals($ed.ImePending, $p)) { return }
    $p.Queued = $false
    if ($ed.Composing) { return }
    $ed.ImePending = $null
    try {
        switch ($p.Kind) {
            'enter' {
                $i = $box.CaretIndex
                if ($box.SelectionLength -or $i -lt 2 -or $box.Text.Length -le $p.Text.Length -or $box.Text.Substring($i - 2, 2) -ne "`r`n") { return }
                $lead = if ($box -eq $ed.IslandBox) { Get-WtMemoIslandPrefix $ed } else { '' }
                $state = @{ Text = $lead + $box.Text.Remove($i - 2, 2); Start = $lead.Length + $i - 2; Length = 0 }
                $edit = Get-WtMemoEnterEdit $state
                if (-not $edit) { return }
                $box.Select($i - 2, 2)
                $box.SelectedText = ''
                $box.Select($i - 2, 0)
                [void](Invoke-WtMemoBoxEdit $box $edit)
            }
            'tab' {
                if ($box.SelectionLength -or ($box -eq $ed.IslandBox -and -not $ed.Island)) { return }
                if ($ed.TabKeyAt -and $ed.TabKeyAt -ge $p.At) { return }
                if ($p.Extra) { [void](Invoke-WtMemoIndentKey $box $true); return }
                $i = $box.CaretIndex
                if ($i -lt 1 -or $box.Text.Length -le $p.Text.Length -or $box.Text[$i - 1] -ne "`t") { return }
                $box.Select($i - 1, 1)
                $box.SelectedText = ''
                $box.Select($i - 1, 0)
                if (-not (Invoke-WtMemoIndentKey $box $false)) {
                    $j = $box.CaretIndex
                    $box.SelectedText = "`t"
                    $box.Select($j + 1, 0)
                }
            }
            { $_ -in 'up', 'down' } {
                if (-not $ed.Island -or $box -ne $ed.IslandBox -or $box.CaretIndex -ne $p.Caret) { return }
                $line = Get-WtMemoBoxLine $box $box.CaretIndex
                if ($p.Kind -eq 'up' -and $line -le 0) { [void](Move-WtMemoIsland $ed Up) }
                if ($p.Kind -eq 'down' -and $line -ge $box.LineCount - 1) { [void](Move-WtMemoIsland $ed Down) }
            }
            'suggest' {
                $i = $box.CaretIndex
                $cut = 0
                if ($i -ge 2 -and $box.Text.Substring($i - 2, 2) -eq "`r`n") { $cut = 2 } elseif ($i -ge 1 -and $box.Text[$i - 1] -eq "`t") { $cut = 1 }
                if ($cut -and $box.Text.Length -gt $p.Text.Length) { $box.Select($i - $cut, $cut); $box.SelectedText = ''; $box.Select($i - $cut, 0) }
                Complete-WtMemoSuggest $ed ([string]$p.Extra) -Target $box
            }
        }
    } catch { Show-WtError $_ '메모 편집' }
    finally {
        if ($ed.SplitWanted) { Request-WtMemoIslandSplit $ed }
    }
}

function Invoke-WtMemoBoxKey($S, $E) {
    if ($E.Handled) { return }
    $ed = $S.Tag
    $key = Get-WtMemoKey $E
    $mods = Get-WtMemoEditorModifiers
    $ctrl = ($mods -band 'Control') -ne 0
    $shift = ($mods -band 'Shift') -ne 0
    $alt = ($mods -band 'Alt') -ne 0
    $edit = $null
    $handled = $false
    $narrow = $false
    try {
        if ($key -eq 'Space' -and -not $ctrl -and -not $alt -and $S -eq $ed.SourceBox -and [datetime]::UtcNow -gt $ed.SourceUndoAt) { $S.LockCurrentUndoUnit() }
        if ($E.Key -eq 'ImeProcessed') {
            if ($key -eq 'Return' -and -not $ctrl -and -not $alt -and -not $shift) { Add-WtMemoImePending $S 'enter' }
            elseif ($key -eq 'Tab' -and -not $ctrl -and -not $alt -and -not $ed.ImePending -and -not ($ed.Suggest -and $ed.Suggest.Popup.IsOpen)) { Add-WtMemoImePending $S 'tab' $shift }
            return
        }
        $pair = $ed.BacktickPair
        $ed.BacktickPair = $null
        if (-not $ctrl -and -not $alt -and $key -notin 'Return','Tab','Space' -and -not ($pair -and $key -eq 'Back')) { return }
        $st = Get-WtMemoBoxState $S
        if ($ctrl -and -not $alt) {
            switch ($key) {
                'B' { if (-not $shift) { $edit = Get-WtMemoWrapEdit $st '**'; $handled = $true } }
                'I' { if (-not $shift) { $edit = Get-WtMemoWrapEdit $st '*'; $handled = $true } }
                'K' { if (-not $shift) { $edit = Get-WtMemoLinkEdit $st; $handled = $true } }
                'L' { if (-not $shift) { $edit = Get-WtMemoTaskEdit $st; $handled = $true } }
                'Oem3' { if ($shift) { $edit = Get-WtMemoWrapEdit $st '`'; $handled = $true } }
                'V' {
                    if ($shift) { Invoke-WtMemoPlainPaste $S; $handled = $true }
                    elseif (Invoke-WtMemoImagePaste $S) { $E.Handled = $true; return }
                }
            }
        } elseif ($alt -and -not $ctrl) {
            switch ($key) {
                'Up' { if (-not $shift) { $S = Expand-WtMemoIslandFor $S 'Up'; $edit = Get-WtMemoMoveLinesEdit (Get-WtMemoBoxState $S) -Up; $handled = $true; $narrow = $true } }
                'Down' { if (-not $shift) { $S = Expand-WtMemoIslandFor $S 'Down'; $edit = Get-WtMemoMoveLinesEdit (Get-WtMemoBoxState $S); $handled = $true; $narrow = $true } }
                'D5' { if ($shift) { $edit = Get-WtMemoWrapEdit $st '~~'; $handled = $true } }
            }
        } elseif (-not $ctrl -and -not $alt) {
            switch ($key) {
                'Back' {
                    if (-not $shift -and $pair -and [object]::ReferenceEquals($pair.Box, $S) -and
                        $pair.Pos -eq $st.Start -and $pair.Text -ceq $st.Text) {
                        $edit = Get-WtMemoBackspaceEdit $st
                        $handled = [bool]$edit
                    }
                }
                'Return' {
                    if (-not $shift) {
                        if ((Test-WtMemoEmptyItem $st) -and $S -eq $ed.IslandBox -and (Invoke-WtMemoItemEdit $ed { param($s) Get-WtMemoEnterEdit $s }) -eq 'done') {
                            $E.Handled = $true
                            return
                        }
                        if (Test-WtMemoEmptyItem $st) { $S = Expand-WtMemoIslandFor $S 'List'; $st = Get-WtMemoBoxState $S; $narrow = $true }
                        elseif (Test-WtMemoEmptyItem $st -Top) { $S = Expand-WtMemoIslandFor $S 'Up'; $st = Get-WtMemoBoxState $S }
                        $edit = Get-WtMemoEnterEdit $st
                        $handled = [bool]$edit
                    }
                }
                'Tab' {
                    $ed.TabKeyAt = [datetime]::UtcNow
                    if (Invoke-WtMemoIndentKey $S $shift) { $E.Handled = $true }
                    return
                }
                'Space' {
                    $edit = Get-WtMemoTypeEdit $st ' '
                    $handled = [bool]$edit
                }
            }
        }
        if ($handled) {
            $E.Handled = $true
            [void](Invoke-WtMemoBoxEdit $S $edit)
            if ($narrow -and $edit -and $ed.Island -and $S -eq $ed.IslandBox) { $ed.Island.Refit = $true; Request-WtMemoIslandSplit $ed }
            if ($key -eq 'Return' -and $S -eq $ed.IslandBox -and $edit -and -not $edit.Insert -and $edit.Length -gt 0 -and
                $st.Text.Substring($edit.Start, $edit.Length) -match '^(?:[ \t]*>[ \t]?)+[ \t]*$') { Request-WtMemoIslandSplit $ed }
        }
    } catch { Show-WtError $_ '메모 편집' }
}

function Invoke-WtMemoIndentKey($Box, [bool]$Outdent) {
    $ed = $Box.Tag
    $island = [bool]$ed.Island -and $Box -eq $ed.IslandBox
    if ($island -and $ed.Island.Prefix) {
        $get = if ($Outdent) { { param($s) Get-WtMemoIndentEdit $s -Outdent } } else { { param($s) Get-WtMemoIndentEdit $s } }
        if ((Invoke-WtMemoItemEdit $ed $get) -ne 'wide') { return $true }
    }
    $onItem = $false
    if ($island -and -not $Box.SelectionLength) {
        $at = Get-WtMemoIslandCaret $ed
        $ui = Find-WtMemoUnitIndex $ed $at.Line
        $onItem = $ui -ge 0 -and $ed.Units[$ui].End -gt $at.Line -and $ed.Units[$ui].Kind -eq 'list-item'
    }
    $Box = Expand-WtMemoIslandFor $Box 'List'
    $edit = Get-WtMemoIndentEdit (Get-WtMemoBoxState $Box) -Outdent:$Outdent
    $null = Invoke-WtMemoBoxEdit $Box $edit
    if (($edit -or $onItem) -and $ed.Island -and $Box -eq $ed.IslandBox) { $ed.Island.Refit = $true; $null = Request-WtMemoIslandSplit $ed }
    [bool]$edit -or $Outdent -or $onItem
}

function Expand-WtMemoIslandFor($Box, [string]$For) {
    $ed = $Box.Tag
    if ($Box -ne $ed.IslandBox -or -not $ed.Island) { return $Box }
    $isl = $ed.Island
    if ($For -eq 'List') {
        $hasList = $false
        for ($i = $isl.First; $i -le $isl.Last; $i++) {
            $unit = $ed.Units[$i]
            if ($unit.Kind -eq 'list-item' -and $unit.Start -lt $isl.End -and $unit.End -gt $isl.Start) { $hasList = $true; break }
        }
        if (-not $hasList) { return $Box }
    }
    $sel = Get-WtMemoIslandCaret $ed $Box.SelectionStart
    $selEnd = Get-WtMemoIslandCaret $ed ($Box.SelectionStart + $Box.SelectionLength)
    $islEnd = $isl.Start + @($Box.Text -split "\r?\n").Count
    $ed.Busy++
    try { Close-WtMemoIsland $ed } finally { $ed.Busy-- }
    $units = $ed.Units
    $from = $isl.Start; $to = $islEnd - 1
    switch ($For) {
        'Up' { $prev = Get-WtMemoUnitBefore $ed $isl.Start; if ($prev -ge 0) { $from = $units[$prev].Start } }
        'Down' { $next = Get-WtMemoUnitAfter $ed $islEnd; if ($next -lt $units.Count) { $to = $units[$next].End - 1 } }
        'List' {
            $first = (Get-WtMemoUnitBefore $ed $isl.Start) + 1
            for ($i = $first; $i -lt $units.Count -and $units[$i].Start -lt $islEnd; $i++) {
                if ($units[$i].Kind -ne 'list-item') { continue }
                $id = $units[$i].ListId
                foreach ($unit in $units) {
                    if ($unit.Kind -ne 'list-item' -or $unit.ListId -ne $id) { continue }
                    $from = [Math]::Min($from, $unit.Start)
                    $to = [Math]::Max($to, $unit.End - 1)
                }
                break
            }
        }
    }
    $range = Get-WtMemoUnitRange $ed $from $to
    Open-WtMemoIsland $ed $range[0] $range[1] $sel.Line $sel.Col $selEnd.Line $selEnd.Col
    $ed.IslandBox
}

function Invoke-WtMemoBoxText($S, $E) {
    if ($E.Handled -or -not $E.Text) { return }
    try {
        $S.Tag.BacktickPair = $null
        if ($E.Text -cnotin '`','[',']',' ') { return }
        $st = Get-WtMemoBoxState $S
        $edit = Get-WtMemoTypeEdit $st $E.Text
        if ($edit) {
            $E.Handled = $true
            [void](Invoke-WtMemoBoxEdit $S $edit)
            if ($E.Text -ceq '`' -and -not $st.Length -and $edit.Insert -ceq '``') {
                $now = Get-WtMemoBoxState $S   # 직후 Backspace가 견주는 것과 같은 기준(원문)으로 적는다
                $S.Tag.BacktickPair = @{ Box = $S; Pos = $now.Start; Text = $now.Text }
            }
        }
    } catch { Show-WtError $_ '메모 편집' }
}

function Get-WtMemoImageFile($Data) {
    if (-not $Data -or -not $Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { return }
    $paths = $Data.GetData([Windows.DataFormats]::FileDrop)
    if ($paths.Count -eq 1 -and $paths[0] -match '\.(?:png|jpe?g|gif|bmp|tiff?|ico|webp)$') { $paths[0] }
}

function Get-WtMemoClipboardImage($Data = [Windows.Clipboard]::GetDataObject()) {
    if (-not $Data) { return }
    $file = Get-WtMemoImageFile $Data
    if ($file) { return $file }
    if ($Data.GetDataPresent([Windows.DataFormats]::UnicodeText)) { return }
    if ($Data.GetDataPresent('PNG')) {
        try {
            $png = $Data.GetData('PNG')
            if ($png -is [byte[]]) { $png = [IO.MemoryStream]::new($png, $false) }
            if ($png -is [IO.Stream]) {
                if ($png.CanSeek) { $png.Position = 0 }
                $decoder = [Windows.Media.Imaging.PngBitmapDecoder]::new($png, 'PreservePixelFormat', 'OnLoad')
                return $decoder.Frames[0]
            }
        } catch { if (-not $Data.GetDataPresent([Windows.DataFormats]::Bitmap)) { throw } }
    }
    if ($Data.GetDataPresent([Windows.DataFormats]::Bitmap)) { $Data.GetData([Windows.DataFormats]::Bitmap) }
}

function Invoke-WtMemoImagePaste($Box) {
    if (-not $Box.IsEnabled -or $Box.IsReadOnly) { return $false }
    try {
        $image = Get-WtMemoClipboardImage
        if (-not $image) { return $false }
        if ($image -is [string]) {
            $link = '!' + (ConvertTo-WtMemoPathLink $image)
        } else {
            $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new()
            $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($image))
            $buffer = [IO.MemoryStream]::new()
            try {
                $encoder.Save($buffer)
                $path = Write-WtDataPng 'memo-images' $buffer.ToArray()
            } finally { $buffer.Dispose() }
            $link = "![그림]($path)"
        }
        if ($Box -eq $Box.Tag.IslandBox -and -not $Box.Text -and -not $Box.Tag.Island.Prefix) { $link += "`r`n" }
        $start = $Box.SelectionStart + (Get-WtMemoBoxShift $Box)
        [void](Invoke-WtMemoBoxEdit $Box @{ Start = $start; Length = $Box.SelectionLength; Insert = $link; SelStart = $start + $link.Length; SelLength = 0 })
    } catch { Show-WtError $_ '그림 붙여넣기' }
    $true
}

function Invoke-WtMemoBoxPaste($S, $E) {
    try {
        if (-not $E.DataObject.GetDataPresent([Windows.DataFormats]::UnicodeText)) { return }
        $clip = [string]$E.DataObject.GetData([Windows.DataFormats]::UnicodeText)
        $edit = Get-WtMemoPasteEdit (Get-WtMemoBoxState $S) $clip
        if ($edit) {
            $E.CancelCommand()
            [void](Invoke-WtMemoBoxEdit $S $edit)
        }
    } catch { Show-WtError $_ '붙여넣기' }
}

function Invoke-WtMemoPlainPaste($Box) {
    $clip = $null
    try { $clip = [Windows.Clipboard]::GetText() } catch { return }
    if (-not $clip) { return }
    $start = $Box.SelectionStart + (Get-WtMemoBoxShift $Box)
    [void](Invoke-WtMemoBoxEdit $Box @{ Start = $start; Length = $Box.SelectionLength; Insert = $clip; SelStart = $start + $clip.Length; SelLength = 0 })
}

function Invoke-WtMemoBoxDragOver($S, $E) {
    if ($E.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) {
        $E.Effects = [Windows.DragDropEffects]::Link
        $E.Handled = $true
    }
}

function Invoke-WtMemoBoxDrop($S, $E) {
    if (-not $E.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { return }
    try {
        $paths = @($E.Data.GetData([Windows.DataFormats]::FileDrop))
        $i = $S.GetCharacterIndexFromPoint($E.GetPosition($S), $true)
        if ($i -ge 0) { $S.Select($i, 0) }
        $edit = Get-WtMemoDropEdit (Get-WtMemoBoxState $S) ([string[]]$paths)
        [void](Invoke-WtMemoBoxEdit $S $edit)
        $E.Handled = $true
        [void]$S.Focus()
    } catch { Show-WtError $_ '끌어 놓기' }
}

# ---- [[ 자동 완성
$script:suggestMax = 30

function Get-WtMemoSuggestContext($Box) {
    if ($Box.SelectionLength) { return $null }
    $text = $Box.Text
    $i = $Box.CaretIndex
    if ($i -lt 2) { return $null }
    $at = $text.LastIndexOfAny([char[]]"[]|#`r`n", $i - 1)
    if ($at -lt 1 -or $text[$at] -ne '[' -or $text[$at - 1] -ne '[') { return $null }
    @{ Start = $at + 1; Query = $text.Substring($at + 1, $i - $at - 1); Closed = $i + 1 -lt $text.Length -and $text[$i] -eq ']' -and $text[$i + 1] -eq ']' }
}

function Find-WtMemoSuggestTitles([object[]]$Titles, [string]$Query) {
    $q = $Query.Trim()
    $words = $q -split '\s+'
    $cmp = [StringComparison]::OrdinalIgnoreCase
    $others = [Collections.Generic.List[object]]::new()
    $left = $script:suggestMax
    foreach ($candidate in $Titles) {
        if (-not $candidate) { continue }
        $title = [string]$candidate
        if ($title.StartsWith($q, $cmp)) {
            $candidate
            $left--
            if (-not $left) { return }
        } elseif ($others.Count -lt $left) {
            $match = $true
            foreach ($word in $words) {
                if ($title.IndexOf($word, $cmp) -lt 0) { $match = $false; break }
            }
            if ($match) { $others.Add($candidate) }
        }
    }
    for ($i = 0; $i -lt $left -and $i -lt $others.Count; $i++) { $others[$i] }
}

function Update-WtMemoSuggest($Box) {
    $ed = $Box.Tag
    if (-not $ed.OnTitles -or $ed.Mode -eq 'read') { return }
    $ctx = Get-WtMemoSuggestContext $Box
    if (-not $ctx) { Hide-WtMemoSuggest $ed; return }
    $hits = @(Find-WtMemoSuggestTitles @(& $ed.OnTitles $ed $ctx.Query) $ctx.Query)
    if (-not $hits.Count) { Hide-WtMemoSuggest $ed; return }
    $s = Get-WtMemoSuggestUi $ed
    $s.Box = $Box
    $s.List.ItemsSource = $hits
    $s.List.SelectedIndex = 0
    $r = $Box.GetRectFromCharacterIndex($ctx.Start)
    $s.Popup.PlacementTarget = $Box
    $s.Popup.HorizontalOffset = if ($r.IsEmpty) { 0 } else { $r.X }
    $s.Popup.VerticalOffset = if ($r.IsEmpty) { $Box.ActualHeight } else { $r.Bottom + 4 }
    $s.Popup.IsOpen = $true
}

function Hide-WtMemoSuggest($Ed) {
    if ($Ed.Suggest -and $Ed.Suggest.Popup.IsOpen) { $Ed.Suggest.Popup.IsOpen = $false }
}

function Get-WtMemoSuggestUi($Ed) {
    if ($Ed.Suggest) { return $Ed.Suggest }
    $pop = [Windows.Controls.Primitives.Popup]::new()
    $pop.StaysOpen = $true
    $pop.Placement = 'Relative'
    $border = [Windows.Controls.Border]::new()
    Set-WtStyle $border 'Memo.Suggest'
    $list = [Windows.Controls.ListBox]::new()
    Set-WtStyle $list 'Memo.SuggestList'
    $list.Focusable = $false
    $list.Tag = $Ed
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $item = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if (-not $item) { return }
            $e.Handled = $true
            try { Complete-WtMemoSuggest $s.Tag ([string]$item.DataContext) } catch { Show-WtError $_ '메모 링크' }
        })
    $border.Child = $list
    $pop.Child = $border
    [void]$Ed.Body.Children.Add($pop)
    $Ed.Suggest = @{ Popup = $pop; List = $list; Box = $null }
    $Ed.Suggest
}

function Complete-WtMemoSuggest($Ed, [string]$Title, $Target = $null) {
    $s = $Ed.Suggest
    $box = if ($Target) { $Target } else { $s.Box }
    Hide-WtMemoSuggest $Ed
    if (-not $box -or -not $Title) { return }
    $ctx = Get-WtMemoSuggestContext $box
    if (-not $ctx) { return }
    $caret = $box.CaretIndex
    $insert = if ($ctx.Closed) { $Title } else { "$Title]]" }
    $from = $ctx.Start + (Get-WtMemoBoxShift $box)   # 편집 위치는 원문 기준(항목 섬이면 앞머리만큼 뒤)
    [void](Invoke-WtMemoBoxEdit $box @{ Start = $from; Length = $caret - $ctx.Start; Insert = $insert; SelStart = $from + $Title.Length + 2; SelLength = 0 })
    [void]$box.Focus()
}

function Invoke-WtMemoSuggestKey($S, $E) {
    $ed = $S.Tag
    $sg = $ed.Suggest   # $s로 쓰면 매개변수 $S(입력칸)와 같은 변수가 된다
    if (-not $sg -or -not $sg.Popup.IsOpen -or $sg.Box -ne $S) { return }
    $list = $sg.List
    $n = $list.Items.Count
    if ($E.Key -eq 'ImeProcessed') {
        if ((Get-WtMemoKey $E) -in 'Return', 'Tab' -and $list.SelectedItem) { Add-WtMemoImePending $S 'suggest' ([string]$list.SelectedItem) }
        return
    }
    switch ($E.Key) {
        'Down' { $list.SelectedIndex = ($list.SelectedIndex + 1) % $n; $list.ScrollIntoView($list.SelectedItem); $E.Handled = $true }
        'Up' { $list.SelectedIndex = ($list.SelectedIndex - 1 + $n) % $n; $list.ScrollIntoView($list.SelectedItem); $E.Handled = $true }
        { $_ -in 'Return', 'Tab' } {
            $E.Handled = $true
            try { Complete-WtMemoSuggest $ed ([string]$list.SelectedItem) } catch { Show-WtError $_ '메모 링크' }
        }
        'Escape' { Hide-WtMemoSuggest $ed; $E.Handled = $true }
    }
}

# ---- 찾기 · 바꾸기
function New-WtMemoFindBar($Ed) {
    $f = New-WtFindBar 'memo.find' 'Memo-Find'
    $f.Bar.Tag = $Ed
    $f.Bar.Add_GotKeyboardFocus({
        param($s, $e)
        $s.Tag.Find.KeepFocus = $true
        $s.Tag.FocusPending = $null
    })
    foreach ($option in $f.Case, $f.Regex) { $option.Tag.Editor = $Ed }
    foreach ($x in $f.Close, $f.Next, $f.Prev, $f.One, $f.All, $f.QueryRoot, $f.ReplaceRoot) { $x.Tag = $Ed }
    $f.Close.Add_Click({ param($s, $e) Close-WtMemoFind $s.Tag })
    $f.Next.Add_Click({ param($s, $e) Invoke-WtMemoFind $s.Tag })
    $f.Prev.Add_Click({ param($s, $e) Invoke-WtMemoFind $s.Tag -Back })
    $f.Query.Add_TextChanged({ param($s, $e) Invoke-WtMemoFind $s.Parent.Tag -Here })
    $f.Query.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -ne 'Return') { return }
            $e.Handled = $true
            $back = ([Windows.Input.Keyboard]::Modifiers -band 'Shift') -ne 0
            Invoke-WtMemoFind $s.Parent.Tag -Back:$back
        })
    $f.All.Add_Click({ param($s, $e) Invoke-WtMemoReplace $s.Tag -All })
    $f.One.Add_Click({ param($s, $e) Invoke-WtMemoReplace $s.Tag })
    $f.Replace.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Invoke-WtMemoReplace $s.Parent.Tag } })
    $f.ReadIndex = -1; $f.LastMatch = $null; $f.KeepFocus = $false; $f.CountedText = $null; $f.RecountQueued = $false
    $Ed.FindBar = $f
    $f.Bar
}

function Set-WtMemoFindError($Ed, [string]$Reason = '') { Set-WtFindBarError $Ed.Find $Reason }

function Update-WtMemoReplaceButtons($Ed) { Update-WtFindBarButtons $Ed.Find }

function Open-WtMemoFind($Ed, [switch]$Replace) {
    $Ed.FocusPending = $null   # 찾기 칸으로 옮긴 포커스를 이전 섬의 Loaded 처리기가 가져가지 않게 한다.
    if ($Replace -and $Ed.Mode -eq 'read') { Set-WtMemoEditorMode $Ed 'live' -NoFocus }
    $f = $Ed.Find
    $sel = Get-WtMemoSelectedText $Ed
    $f.Bar.Visibility = 'Visible'
    $f.ReplaceRow.Visibility = if ($Replace -and $Ed.Mode -ne 'read') { 'Visible' } else { 'Collapsed' }
    if ($sel -and -not $sel.Contains("`n") -and (-not $Replace -or -not $f.Query.Text)) { $f.Query.Text = $sel }
    else { Update-WtMemoFindCount $Ed }
    [void]$f.Query.Focus()
    $f.Query.SelectAll()
}

function Close-WtMemoFind($Ed) {
    $Ed.Find.KeepFocus = $false
    $Ed.Find.Bar.Visibility = 'Collapsed'
    Set-WtMemoEditorFocus $Ed
}

function Get-WtMemoSelectedText($Ed) {
    switch ($Ed.Mode) {
        'source' { return $Ed.Source.SelectedText }
        'live' { if ($Ed.Island) { return $Ed.IslandBox.SelectedText } }
        'read' { return Get-WtMarkdownSelectedText $Ed.View }   # 표 칸에서 고른 글도
    }
    ''
}

function Get-WtMemoMatches([string]$Text, [string]$Query, [switch]$CaseSensitive, [switch]$RegexMode) {
    $out = [Collections.Generic.List[object]]::new()
    if (-not $Query) { return , $out }
    if ($RegexMode) {
        $options = [Text.RegularExpressions.RegexOptions]::Multiline
        if (-not $CaseSensitive) { $options = $options -bor [Text.RegularExpressions.RegexOptions]::IgnoreCase }
        $regex = [regex]::new($Query, $options, [timespan]::FromMilliseconds(500))
        $watch = [Diagnostics.Stopwatch]::StartNew()
        foreach ($match in $regex.Matches($Text)) {
            if ($watch.ElapsedMilliseconds -ge 500) { throw [Text.RegularExpressions.RegexMatchTimeoutException]::new($Text, $Query, $regex.MatchTimeout) }
            $out.Add($match)
        }
        return , $out
    }
    $comparison = if ($CaseSensitive) { [StringComparison]::Ordinal } else { [StringComparison]::OrdinalIgnoreCase }
    $i = 0
    while (($i = $Text.IndexOf($Query, $i, $comparison)) -ge 0) { $out.Add(@{ Index = $i; Length = $Query.Length }); $i += $Query.Length }
    , $out
}

function Get-WtMemoFindHits($Ed, [string]$Text, [switch]$Read) {
    $f = $Ed.Find
    try {
        $hits = if ($Read) { Get-WtMemoReadMatches $Ed $f.Query.Text } else {
            Get-WtMemoMatches $Text $f.Query.Text -CaseSensitive:($f.Case.IsChecked -eq $true) -RegexMode:($f.Regex.IsChecked -eq $true)
        }
        $f.Total = $hits.Count
        Set-WtMemoFindError $Ed
        return , $hits
    } catch {
        $f.Total = 0
        $reason = Get-WtFindProblem $_.Exception
        if (-not $reason) { throw }
        Set-WtMemoFindError $Ed $reason
        return $null
    }
}

function Get-WtMemoLineCol([string]$Text, [int]$Offset) {
    $before = $Text.Substring(0, [Math]::Min($Offset, $Text.Length))
    $parts = @($before -split "`n")
    @{ Line = $parts.Count - 1; Col = $parts[$parts.Count - 1].Length }
}

function Get-WtMemoOffset([string]$Text, [int]$Line, [int]$Col) {
    $off = 0
    $lines = $Text -split "`n"
    for ($i = 0; $i -lt [Math]::Min($Line, $lines.Count); $i++) { $off += $lines[$i].Length + 1 }
    $off + $Col
}

function Get-WtMemoSelectionOffsets($Ed, [string]$Text) {
    switch ($Ed.Mode) {
        'source' {
            $b = $Ed.Source
            $cr = { param($i) $i - ($b.Text.Substring(0, $i).Split("`r").Count - 1) }
            return @((& $cr $b.SelectionStart), (& $cr ($b.SelectionStart + $b.SelectionLength)))
        }
        'live' {
            if ($Ed.Island) {
                $box = $Ed.IslandBox
                $a = Get-WtMemoIslandCaret $Ed $box.SelectionStart
                $z = Get-WtMemoIslandCaret $Ed ($box.SelectionStart + $box.SelectionLength)
                return @((Get-WtMemoOffset $Text $a.Line $a.Col), (Get-WtMemoOffset $Text $z.Line $z.Col))
            }
            $o = Get-WtMemoOffset $Text $Ed.Caret.Line $Ed.Caret.Col
            return @($o, $o)
        }
    }
    @(0, 0)
}

function Select-WtMemoTextRange($Ed, [string]$Text, [int]$Offset, [int]$Length, [switch]$KeepFocus) {
    switch ($Ed.Mode) {
        'source' {
            $b = $Ed.Source
            $crlf = $b.Text.Contains("`r`n")
            $toBox = { param($o) if ($crlf) { $o + ($Text.Substring(0, $o).Split("`n").Count - 1) } else { $o } }
            $s = & $toBox $Offset
            $e = & $toBox ($Offset + $Length)
            $b.Select($s, $e - $s)
            if ($b.LineCount -gt 0) { $b.ScrollToLine([Math]::Max(0, $b.GetLineIndexFromCharacterIndex($s))) }
        }
        'live' {
            $a = Get-WtMemoLineCol $Text $Offset
            $z = Get-WtMemoLineCol $Text ($Offset + $Length)
            $isl = $Ed.Island
            $inLead = {
                param($p, [int]$at)
                $from = $at - $p.Col; $to = $Text.IndexOf([char]10, $from)
                if ($to -lt 0) { $to = $Text.Length }
                (Get-WtMemoLineLead $Text.Substring($from, $to - $from)).Length -gt $p.Col
            }
            $raw = $Length -gt 0 -and ((& $inLead $a $Offset) -or ($z.Line -ne $a.Line -and $z.Col -gt 0 -and (& $inLead $z ($Offset + $Length))))
            if ($raw -and $isl -and $isl.Prefix -and $a.Line -eq $isl.Start) { Set-WtMemoIslandRaw $Ed; $isl.Raw = $true }
            if ($isl -and $a.Line -ge $isl.Start -and $z.Line -lt $isl.Start + @($Ed.IslandBox.Text -split "\r?\n").Count) {
                if ($KeepFocus) { $Ed.FocusPending = $null }
                $start = Get-WtMemoIslandIndex $Ed $a.Line $a.Col
                $end = Get-WtMemoIslandIndex $Ed $z.Line $z.Col
                $Ed.IslandBox.Select($start, $end - $start)
                if (-not $KeepFocus) { [void]$Ed.IslandBox.Focus() }
                Show-WtMemoIslandCaret $Ed
                return
            }
            Open-WtMemoIslandAt $Ed $a.Line $a.Col $z.Line $z.Col -NoFocus:$KeepFocus -Raw:$raw
        }
    }
}

function Update-WtMemoFindCount($Ed, [int]$Current = -1, [int]$Total = -1) {
    $f = $Ed.Find
    if (-not $f.Query.Text) { $f.Total = 0; Set-WtMemoFindError $Ed; $f.Count.Text = ''; $f.LastMatch = $null; return }
    if ($Total -lt 0) {
        $text = (Get-WtMemoEditorText $Ed).Replace("`r`n", "`n")
        $hits = Get-WtMemoFindHits $Ed $text -Read:($Ed.Mode -eq 'read')
        $f.CountedText = $text
        if ($f.Error) { return }
        $Total = $hits.Count
    }
    $f.Total = $Total
    Update-WtMemoReplaceButtons $Ed
    $f.Count.Text = if (-not $Total) { '0개' } elseif ($Current -ge 0) { "$($Current + 1)/$Total" } else { "${Total}개" }
}

function Request-WtMemoFindRecount($Ed) {
    $f = $Ed.Find
    if ($f.RecountQueued) { return }
    $f.RecountQueued = $true
    [void]$Ed.Root.Dispatcher.BeginInvoke([Action[object]] {
            param($ed)
            $ed.Find.RecountQueued = $false
            if ($ed.Find.Bar.Visibility -ne 'Visible' -or -not $ed.Find.Query.Text) { return }
            if ((Get-WtMemoEditorText $ed).Replace("`r`n", "`n") -ceq $ed.Find.CountedText) { return }
            try { Update-WtMemoFindCount $ed } catch { Show-WtError $_ '찾기' }
        }, [Windows.Threading.DispatcherPriority]::Background, [object[]]@($Ed))
}

function Invoke-WtMemoFind($Ed, [switch]$Back, [switch]$Here) {
    $f = $Ed.Find
    $q = $f.Query.Text
    if (-not $q) { Update-WtMemoFindCount $Ed; return }
    $focusFind = $f.Query.IsKeyboardFocusWithin -or $f.Bar.IsKeyboardFocusWithin
    try {
        if ($Ed.Mode -eq 'read') { Invoke-WtMemoFindRead $Ed $q -Back:$Back -Here:$Here; return }
        $text = (Get-WtMemoEditorText $Ed).Replace("`r`n", "`n")
        $hits = Get-WtMemoFindHits $Ed $text
        $f.CountedText = $text
        if ($f.Error) { return }
        if (-not $hits.Count) { Update-WtMemoFindCount $Ed -1 0; return }
        $sel = Get-WtMemoSelectionOffsets $Ed $text
        $k = -1
        if ($Back) {
            for ($i = $hits.Count - 1; $i -ge 0; $i--) { if ($hits[$i].Index -lt $sel[0]) { $k = $i; break } }
            if ($k -lt 0) { $k = $hits.Count - 1 }
        } else {
            $from = if ($Here) { $sel[0] } else { $sel[1] }
            $last = $f.LastMatch
            if (-not $Here -and $last -and $last.Length -eq 0 -and $last.Index -eq $from -and $last.Text -ceq $text -and
                $last.Query -ceq $q -and $last.Case -eq $f.Case.IsChecked -and $last.Regex -eq $f.Regex.IsChecked) { $from++ }
            if ($null -ne $f.NextFrom) { $from = $f.NextFrom; $f.NextFrom = $null }
            for ($i = 0; $i -lt $hits.Count; $i++) { if ($hits[$i].Index -ge $from) { $k = $i; break } }
            if ($k -lt 0) { $k = 0 }
        }
        $hit = $hits[$k]
        Select-WtMemoTextRange $Ed $text $hit.Index $hit.Length -KeepFocus:$focusFind
        $f.LastMatch = @{ Index = $hit.Index; Length = $hit.Length; Text = $text; Query = $q; Case = $f.Case.IsChecked; Regex = $f.Regex.IsChecked }
        Update-WtMemoFindCount $Ed $(if ($Here -and $Ed.Mode -eq 'live') { -1 } else { $k }) $hits.Count
    } finally {
        if ($focusFind) { [void]$f.Query.Focus() }
    }
}

function Add-WtMemoReadPieces($Document, $Out) {
    $tp = $Document.ContentStart
    while ($tp) {
        $context = $tp.GetPointerContext('Forward')
        if ($context -eq 'Text') { $Out.Add(@{ Start = $tp; Text = $tp.GetTextInRun('Forward') }) }
        elseif ($context -eq 'ElementStart') {
            $element = $tp.GetAdjacentElement('Forward')
            if ($element -is [Windows.Documents.LineBreak]) { $Out.Add(@{ Break = 'line' }) }
            elseif ($element -is [Windows.Documents.Paragraph]) { $Out.Add(@{ Break = 'para' }) }
            $table = Get-WtMarkdownTableView $element
            if ($table -and $table.Document) { Add-WtMemoReadPieces $table.Document $Out }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
}

function Get-WtMemoReadMatches($Ed, [string]$Query) {
    if ($Ed.Find.Regex.IsChecked) { return , (Get-WtMemoReadRegexMatches $Ed $Query) }
    $out = [Collections.Generic.List[object]]::new()
    $pieces = [Collections.Generic.List[object]]::new()
    Add-WtMemoReadPieces $Ed.View.Document $pieces
    foreach ($piece in $pieces) {
        if ($piece.Break) { continue }
        foreach ($hit in (Get-WtMemoMatches $piece.Text $Query -CaseSensitive:($Ed.Find.Case.IsChecked -eq $true) -RegexMode:($Ed.Find.Regex.IsChecked -eq $true))) {
            $out.Add(@{ Start = $piece.Start.GetPositionAtOffset($hit.Index); End = $piece.Start.GetPositionAtOffset($hit.Index + $hit.Length) })
        }
    }
    , $out
}

function Get-WtMemoReadRegexMatches($Ed, [string]$Query) {
    $text = [Text.StringBuilder]::new()
    $segments = [Collections.Generic.List[object]]::new()
    $pieces = [Collections.Generic.List[object]]::new()
    Add-WtMemoReadPieces $Ed.View.Document $pieces
    foreach ($piece in $pieces) {
        if ($piece.Break -eq 'line' -or ($piece.Break -eq 'para' -and $text.Length -gt 0)) { [void]$text.Append("`n"); continue }
        if ($piece.Break) { continue }
        $segments.Add(@{ Offset = $text.Length; Length = $piece.Text.Length; Start = $piece.Start })
        [void]$text.Append($piece.Text)
    }
    $out = [Collections.Generic.List[object]]::new()
    foreach ($hit in (Get-WtMemoMatches $text.ToString() $Query -RegexMode -CaseSensitive:($Ed.Find.Case.IsChecked -eq $true))) {
        $out.Add(@{ Start = (Get-WtMemoReadPointer $segments $hit.Index $Ed.View.Document.ContentStart)
            End = (Get-WtMemoReadPointer $segments ($hit.Index + $hit.Length) $Ed.View.Document.ContentEnd) })
    }
    , $out
}

function Get-WtMemoReadPointer($Segments, [int]$Offset, $Fallback) {
    if (-not $Segments.Count) { return $Fallback }
    $low = 0; $high = $Segments.Count - 1
    while ($low -lt $high) {
        $mid = [int][Math]::Ceiling(($low + $high) / 2.0)
        if ($Segments[$mid].Offset -le $Offset) { $low = $mid } else { $high = $mid - 1 }
    }
    $part = $Segments[$low]
    $part.Start.GetPositionAtOffset([Math]::Max(0, [Math]::Min($part.Length, $Offset - $part.Offset)))
}

function Invoke-WtMemoFindRead($Ed, [string]$Query, [switch]$Back, [switch]$Here) {
    $f = $Ed.Find
    $hits = Get-WtMemoFindHits $Ed -Read
    $f.CountedText = (Get-WtMemoEditorText $Ed).Replace("`r`n", "`n")
    if ($f.Error) { return }
    if (-not $hits.Count) { $f.ReadIndex = -1; Update-WtMemoFindCount $Ed -1 0; return }
    $k = if ($Here) { [Math]::Max(0, $f.ReadIndex) } elseif ($Back) { $f.ReadIndex - 1 } else { $f.ReadIndex + 1 }
    if ($k -lt 0) { $k = $hits.Count - 1 }
    if ($k -ge $hits.Count) { $k = 0 }
    $f.ReadIndex = $k
    Select-WtMarkdownRange $Ed.View $hits[$k].Start $hits[$k].End
    Update-WtMemoFindCount $Ed $k $hits.Count
}

function Invoke-WtMemoReplace($Ed, [switch]$All) {
    $f = $Ed.Find
    $q = $f.Query.Text
    if (-not $q -or $Ed.Mode -eq 'read') { return }
    $rep = [string]$f.Replace.Text
    try {
        $text = (Get-WtMemoEditorText $Ed).Replace("`r`n", "`n")
        $hits = Get-WtMemoFindHits $Ed $text
        if ($f.Error) { return }
        if (-not $hits.Count) { Update-WtMemoFindCount $Ed -1 0; return }
        $regexMode = $f.Regex.IsChecked -eq $true
        if ($regexMode) { $rep = ConvertTo-WtRegexReplacement $rep }
        if ($All) {
            $n = $hits.Count
            $sb = [Text.StringBuilder]::new()
            $at = 0
            foreach ($hit in $hits) {
                [void]$sb.Append($text.Substring($at, $hit.Index - $at))
                [void]$sb.Append($(if ($regexMode) { $hit.Result($rep) } else { $rep }))
                $at = $hit.Index + $hit.Length
            }
            [void]$sb.Append($text.Substring($at))
            $new = $sb.ToString()
            if ($Ed.Mode -eq 'source') {
                $b = $Ed.Source
                if ($b.Text.Contains("`r`n")) { $new = $new.Replace("`n", "`r`n") }
                [void](Invoke-WtMemoBoxEdit $b @{ Start = 0; Length = $b.Text.Length; Insert = $new; SelStart = 0; SelLength = 0 })
            } else {
                Push-WtMemoUndo $Ed
                $Ed.Busy++
                try {
                    if ($Ed.Island) { Close-WtMemoIsland $Ed -NoRender }
                    $Ed.Loading = $true
                    try { Set-WtMemoLines $Ed $new } finally { $Ed.Loading = $false }
                    Update-WtMemoLive $Ed
                } finally { $Ed.Busy-- }
                Invoke-WtMemoEditorChanged $Ed
            }
            $f.LastMatch = $null
            $f.NextFrom = $null
            $after = (Get-WtMemoEditorText $Ed).Replace("`r`n", "`n")
            [void](Get-WtMemoFindHits $Ed $after)
            $f.CountedText = $after
            Update-WtMemoReplaceButtons $Ed
            $f.Count.Text = "${n}개 바꿈"
            return
        }
        $sel = Get-WtMemoSelectionOffsets $Ed $text
        $hit = $hits | Where-Object { $_.Index -eq $sel[0] -and $_.Length -eq $sel[1] - $sel[0] } | Select-Object -First 1
        $last = $f.LastMatch
        if (-not $hit -and $Ed.Mode -eq 'live' -and -not $Ed.Island -and $last -and $last.Text -ceq $text -and $last.Query -ceq $q -and
            $last.Case -eq $f.Case.IsChecked -and $last.Regex -eq $f.Regex.IsChecked) {
            $hit = $hits | Where-Object { $_.Index -eq $last.Index -and $_.Length -eq $last.Length } | Select-Object -First 1
        }
        if ($hit) {
            $insert = if ($regexMode) { $hit.Result($rep) } else { $rep }
            Select-WtMemoTextRange $Ed $text $hit.Index $hit.Length -KeepFocus:($f.Bar.IsKeyboardFocusWithin)
            $box = if ($Ed.Mode -eq 'source') { $Ed.Source } else { $Ed.IslandBox }
            if ($box.Text.Contains("`r`n")) { $insert = $insert.Replace("`n", "`r`n") }
            $start = $box.SelectionStart + (Get-WtMemoBoxShift $box)
            [void](Invoke-WtMemoBoxEdit $box @{ Start = $start; Length = $box.SelectionLength; Insert = $insert; SelStart = $start + $insert.Length; SelLength = 0 })
            $f.NextFrom = $hit.Index + $insert.Replace("`r`n", "`n").Length + [int]($hit.Length -eq 0)
        }
        Invoke-WtMemoFind $Ed
    } catch { Show-WtError $_ '바꾸기' }
}

function Invoke-WtMemoEditorKey($S, $E) {
    if ($E.Handled) { return }
    $ed = $S.Tag
    $key = if ($E.Key -eq 'System') { $E.SystemKey } else { $E.Key }
    if ($key -notin 'Tab','F3','Escape','F','H' -and -not $ed.FindBar.Bar.IsKeyboardFocusWithin) { return }
    $mods = Get-WtMemoEditorModifiers
    $ctrl = ($mods -band 'Control') -ne 0
    $shift = ($mods -band 'Shift') -ne 0
    $alt = ($mods -band 'Alt') -ne 0
    try {
        if ($key -eq 'Tab' -and -not $ctrl -and -not $alt -and $ed.FindBar.Bar.IsKeyboardFocusWithin) { $ed.Find.KeepFocus = $false }
        if (Invoke-WtMemoFindOptionKey $ed $key $mods) { $E.Handled = $true; return }
        if ($ctrl -and -not $alt -and -not $shift -and $key -eq 'F') { Open-WtMemoFind $ed; $E.Handled = $true; return }
        if ($ctrl -and -not $alt -and -not $shift -and $key -eq 'H') { Open-WtMemoFind $ed -Replace; $E.Handled = $true; return }
        if ($key -eq 'F3' -and -not $ctrl -and -not $alt) {
            if ($ed.Find.Query.Text) { Invoke-WtMemoFind $ed -Back:$shift } else { Open-WtMemoFind $ed }
            $E.Handled = $true
            return
        }
        if ($key -eq 'Escape' -and $ed.FindBar.Bar.Visibility -eq 'Visible' -and -not ($ed.Suggest -and $ed.Suggest.Popup.IsOpen)) {
            Close-WtMemoFind $ed
            $E.Handled = $true
        }
    } catch { Show-WtError $_ '찾기' }
}

function Get-WtMemoEditorModifiers { [Windows.Input.Keyboard]::Modifiers }

function Invoke-WtMemoFindOptionKey($Ed, $Key, $Mods) { $Ed.FindBar -and (Invoke-WtFindOptionKey $Ed.FindBar $Key $Mods) }

Register-WtSettingHandler {
    param($key, $value)
    if ($key -notin 'memo.find.case', 'memo.find.regex') { return }
    foreach ($w in @($script:editors)) {
        $ed = $w.Target
        if (-not $ed.FindBar) { continue }
        $button = if ($key -ceq 'memo.find.case') { $ed.Find.Case } else { $ed.Find.Regex }
        if ($button.IsChecked -ne [bool]$value) {
            $button.Tag.Syncing = $true
            try { $button.IsChecked = [bool]$value } finally { $button.Tag.Syncing = $false }
        }
        $ed.Find.LastMatch = $null; $ed.Find.ReadIndex = -1; $ed.Find.NextFrom = $null
        if ([Windows.PresentationSource]::FromVisual($ed.Root) -and $ed.FindBar.Bar.Visibility -eq 'Visible') {
            if ($ed.FindBar.Bar.IsKeyboardFocusWithin) { Invoke-WtMemoFind $ed -Here } else { Update-WtMemoFindCount $ed }
        }
    }
}

Register-WtSettingHandler {
    param($key, $value)
    if ($key -notin 'ui.fontScale','ui.bodyLine','ui.paragraphGap','memo.numberStyle') { return }
    foreach ($w in @($script:editors)) {
        $ed = $w.Target
        if (-not $ed) { continue }
        Set-WtMemoBodyStyle $ed
        $ed.ReadText = $null
        $ed.Cache.Clear()
        if ($ed.Mode -eq 'read') {
            $offset = $ed.View.VerticalOffset
            Update-WtMemoRead $ed
            $ed.View.ScrollToVerticalOffset($offset)
            continue
        }
        if ($ed.Mode -ne 'live') { continue }
        $caret = $null
        if ($ed.Island) {
            $caret = if ($ed.IslandBox.IsKeyboardFocused) { Get-WtMemoIslandCaret $ed } else { $null }
            $ed.Busy++
            try { Close-WtMemoIsland $ed -NoRender } finally { $ed.Busy-- }
        }
        Update-WtMemoLive $ed
        if ($caret) { Open-WtMemoIslandAt $ed $caret.Line $caret.Col }
    }
}

Export-ModuleMember -Function New-WtMemoEditor, Invoke-WtMemoImagePaste, Set-WtMemoEditorText, Get-WtMemoEditorText, Set-WtMemoEditorMode,
    Set-WtMemoEditorEnabled, Set-WtMemoEditorFocus, Get-WtMemoEditorState, Set-WtMemoEditorState, Set-WtMemoEditorSide, Show-WtMemoEditorLine, Open-WtMemoFind, Close-WtMemoFind
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\memo\MemoEditor.psm1 끝 ----

# ---- addons\memo\MemoPrint.psm1 ----
New-Module -Name 'WorkTool.addon.memo.MemoPrint' -ScriptBlock {
# 메모 인쇄 · PDF 저장 엔진 및 미리보기 모달 창.
# Windows 기본 WPF 인쇄(ReachFramework · System.Printing)만 사용한다. 외부 패키지 · 인라인 C# · P/Invoke 없음.
# 설정 키: memo.print (프린터 · 방향 · 용지 · 여백 · 배율 · 옵션 기억. 페이지 범위와 매수는 열 때마다 초기화)
# 이벤트 처리기는 $script:printModal 과 $s.Tag 만 쓴다(지역 변수 캡처 금지).

$ErrorActionPreference = 'Stop'

Register-WtSettingDefault 'memo.print' $null

$script:printModal = $null
$script:printShow = { param($Window) [void]$Window.ShowDialog() }
$script:printClose = { param($Window) $Window.Close() }
$script:printQueueProvider = $null    # 검사가 가짜 프린터 목록을 넣는 자리
$script:printWriter = $null           # 검사가 가짜 인쇄 출력기를 넣는 자리
$script:printSystemDialog = $null     # 검사가 가짜 시스템 인쇄 대화상자를 넣는 자리
$script:printNow = { Get-Date }
$script:printPdfQueueName = 'Microsoft Print to PDF'
$script:printPdfId = '__pdf__'
$script:printZoomSteps = @(50, 67, 75, 85, 100, 115, 125, 150, 175, 200)
$script:printInv = [Globalization.CultureInfo]::InvariantCulture

function Initialize-WtPrintAssemblies {
    if (-not ('System.Windows.Xps.Packaging.XpsDocument' -as [type])) {
        Add-Type -AssemblyName ReachFramework
    }
    if (-not ('System.Printing.LocalPrintServer' -as [type])) {
        Add-Type -AssemblyName System.Printing
    }
}

# ---- 순수 계산 도우미 (프린터 · 화면 없이 단위 검사 가능)
<#
페이지 범위 문자열('1-3, 5', '2, 1-2', '3')을 1부터 시작하는 정렬 · 중복 제거 정수 배열로 바꾼다.
결과: @{ Valid = [bool]; Pages = [int[]]; Error = [string] }
#>
function ConvertFrom-WtPrintPageSpec {
    param(
        [AllowEmptyString()][string]$Spec,
        [int]$TotalPages
    )
    if ($TotalPages -lt 1) {
        return @{ Valid = $false; Pages = [int[]]@(); Error = '인쇄할 페이지가 없습니다.' }
    }
    $trimmed = ([string]$Spec).Trim()
    $sampleEnd = [Math]::Min($TotalPages, 2)
    $rangeHint = if ($TotalPages -eq 1) { '페이지 범위는 1만 입력할 수 있습니다.' } else { "페이지 범위는 1~$TotalPages 사이로 입력하세요. 예: 1-$sampleEnd$(if ($TotalPages -ge 4) { ', 4' })" }
    if (-not $trimmed) {
        return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
    }
    $set = [Collections.Generic.SortedSet[int]]::new()
    $parts = $trimmed.Split(',')
    foreach ($part in $parts) {
        $seg = $part.Trim()
        if (-not $seg) {
            return @{ Valid = $false; Pages = [int[]]@(); Error = "페이지 범위 형식이 올바르지 않습니다. 예: 1-$sampleEnd$(if ($TotalPages -ge 4) { ', 4' })" }
        }
        if ($seg -cmatch '^\d+$') {
            $num = 0
            if (-not [int]::TryParse($seg, [ref]$num) -or $num -lt 1 -or $num -gt $TotalPages) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
            }
            [void]$set.Add($num)
        } elseif ($seg -cmatch '^(\d+)\s*-\s*(\d+)$') {
            $first = 0; $last = 0
            if (-not [int]::TryParse($Matches[1], [ref]$first) -or -not [int]::TryParse($Matches[2], [ref]$last)) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
            }
            if ($first -lt 1 -or $last -lt 1 -or $first -gt $TotalPages -or $last -gt $TotalPages) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
            }
            if ($first -gt $last) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = "시작 페이지가 끝 페이지보다 큽니다. 예: 1-$TotalPages" }
            }
            for ($pg = $first; $pg -le $last; $pg++) { [void]$set.Add($pg) }
        } else {
            return @{ Valid = $false; Pages = [int[]]@(); Error = "페이지 범위 형식이 올바르지 않습니다. 예: 1-$sampleEnd$(if ($TotalPages -ge 4) { ', 4' })" }
        }
    }
    if (-not $set.Count) {
        return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
    }
    $arr = [int[]]::new($set.Count)
    $set.CopyTo($arr)
    @{ Valid = $true; Pages = $arr; Error = '' }
}

function Get-WtPrintPaperSize {
    param(
        [string]$Paper = 'A4',
        [string]$Orientation = 'portrait'
    )
    $table = @{
        A4     = @{ Key = 'A4'; WidthMm = 210.0; HeightMm = 297.0; MediaName = 'ISOA4' }
        Letter = @{ Key = 'Letter'; WidthMm = 215.9; HeightMm = 279.4; MediaName = 'NorthAmericaLetter' }
        B5     = @{ Key = 'B5'; WidthMm = 182.0; HeightMm = 257.0; MediaName = 'JISB5' }
    }
    $info = $table[$Paper]
    if (-not $info) { $info = $table['A4'] }
    $orient = if ($Orientation -ieq 'landscape') { 'landscape' } else { 'portrait' }
    $wMm = [double]$info.WidthMm
    $hMm = [double]$info.HeightMm
    if ($orient -ceq 'landscape') {
        $tmp = $wMm; $wMm = $hMm; $hMm = $tmp
    }
    @{
        Paper       = $info.Key
        Orientation = $orient
        WidthMm     = $wMm
        HeightMm    = $hMm
        WidthDip    = [Math]::Round($wMm * 96.0 / 25.4, 2)
        HeightDip   = [Math]::Round($hMm * 96.0 / 25.4, 2)
        MediaName   = $info.MediaName
    }
}

function Get-WtPrintMarginDip {
    param([string]$Margin = 'normal')
    $mm = switch ($Margin) {
        'narrow' { 12.0 }
        'wide'   { 28.0 }
        default  { 20.0 }
    }
    [Math]::Round($mm * 96.0 / 25.4, 2)
}

function Get-WtPrintSafeJobName {
    param(
        [string]$Title = '',
        [datetime]$At = (& $script:printNow)
    )
    $base = ([string]$Title).Trim()
    if (-not $base) { $base = '제목 없음' }
    $clean = ([regex]::Replace($base, '[\\/:*?"<>|\x00-\x1F]+', '_')).Trim(' ', '.')
    if (-not $clean) { $clean = '메모' }
    if ($clean.Length -gt 80) { $clean = $clean.Substring(0, 80).TrimEnd(' ', '.') }
    "${clean}_$($At.ToString('yyyyMMdd', $script:printInv))"
}

function Get-WtPrintField($Obj, [string]$Key, $Default) {
    if ($null -eq $Obj) { return $Default }
    if ($Obj -is [Collections.IDictionary]) {
        if ($Obj.Contains($Key)) { return $Obj[$Key] }
        return $Default
    }
    $prop = $Obj.PSObject.Properties[$Key]
    if ($prop) { return $prop.Value }
    $Default
}

function Get-WtMemoPrintPreferences {
    $raw = Get-WtSetting 'memo.print'
    $orient = [string](Get-WtPrintField $raw 'orientation' 'portrait')
    if ($orient -cnotin 'portrait', 'landscape') { $orient = 'portrait' }
    $paper = [string](Get-WtPrintField $raw 'paper' 'A4')
    if ($paper -cnotin 'A4', 'Letter', 'B5') { $paper = 'A4' }
    $margin = [string](Get-WtPrintField $raw 'margin' 'normal')
    if ($margin -cnotin 'narrow', 'normal', 'wide') { $margin = 'normal' }
    $scaleVal = 1.0
    [void][double]::TryParse([string](Get-WtPrintField $raw 'scale' 1.0), [Globalization.NumberStyles]::Float, $script:printInv, [ref]$scaleVal)
    if ($scaleVal -notin @(0.8, 0.9, 1.0, 1.1, 1.25)) { $scaleVal = 1.0 }
    @{
        printer      = [string](Get-WtPrintField $raw 'printer' '')
        orientation  = $orient
        paper        = $paper
        margin       = $margin
        scale        = $scaleVal
        includeMeta  = [bool](Get-WtPrintField $raw 'includeMeta' $true)
        headerFooter = [bool](Get-WtPrintField $raw 'headerFooter' $true)
        shading      = [bool](Get-WtPrintField $raw 'shading' $true)
        rawMarkdown  = [bool](Get-WtPrintField $raw 'rawMarkdown' $false)
    }
}

function Save-WtMemoPrintPreferences([hashtable]$Prefs) {
    $data = [ordered]@{
        printer      = [string]$Prefs.printer
        orientation  = [string]$Prefs.orientation
        paper        = [string]$Prefs.paper
        margin       = [string]$Prefs.margin
        scale        = [double]$Prefs.scale
        includeMeta  = [bool]$Prefs.includeMeta
        headerFooter = [bool]$Prefs.headerFooter
        shading      = [bool]$Prefs.shading
        rawMarkdown  = [bool]$Prefs.rawMarkdown
    }
    Set-WtSetting 'memo.print' $data
}

# ---- 프린터 목록 조회
function Get-WtSystemPrintQueues {
    $result = @{ Default = ''; Queues = @(); Error = '' }
    try {
        Initialize-WtPrintAssemblies
        $server = [Printing.LocalPrintServer]::new()
        try {
            $defQ = $null
            try {
                $defQ = $server.DefaultPrintQueue
                if ($defQ -and $defQ.Name) { $result.Default = [string]$defQ.Name }
            } catch { }
            finally {
                if ($defQ) { try { $defQ.Dispose() } catch { } }
            }
            $list = [Collections.Generic.List[object]]::new()
            $qColl = $server.GetPrintQueues()
            try {
                foreach ($pq in $qColl) {
                    try {
                        $qName = [string]$pq.Name
                        $offline = $false
                        try { $offline = [bool]$pq.IsOffline } catch { }
                        if ($qName) {
                            $list.Add(@{ Name = $qName; IsOffline = $offline; Queue = $null })
                        }
                    } finally {
                        if ($pq) { try { $pq.Dispose() } catch { } }
                    }
                }
            } finally {
                if ($qColl -is [IDisposable]) { try { $qColl.Dispose() } catch { } }
            }
            $result.Queues = $list.ToArray()
        } finally { $server.Dispose() }
    } catch {
        $result.Error = $_.Exception.Message
    }
    $result
}

function Get-WtPrintDestinations {
    $raw = if ($script:printQueueProvider) { & $script:printQueueProvider } else { Get-WtSystemPrintQueues }
    $defaultName = [string](Get-WtPrintField $raw 'Default' '')
    $spoolError = [string](Get-WtPrintField $raw 'Error' '')
    $queues = @(Get-WtPrintField $raw 'Queues' @())

    $pdfQueue = $null
    $others = [Collections.Generic.List[object]]::new()
    foreach ($item in $queues) {
        $qName = [string](Get-WtPrintField $item 'Name' '')
        if (-not $qName) { continue }
        if ($qName -ieq $script:printPdfQueueName) {
            if (-not $pdfQueue) { $pdfQueue = $item }
            continue
        }
        $others.Add($item)
    }

    $dests = [Collections.Generic.List[object]]::new()
    $pdfAvailable = $null -ne $pdfQueue
    $pdfReason = if ($pdfAvailable) { '' }
        elseif ($spoolError) { "인쇄 서비스(Print Spooler)에 연결할 수 없습니다. ($spoolError)" }
        else { 'Windows에 Microsoft Print to PDF 프린터가 설치되어 있지 않습니다.' }
    $dests.Add([pscustomobject]@{
        Id                = $script:printPdfId
        Name              = 'PDF로 저장'
        Label             = if ($pdfAvailable) { 'PDF로 저장' } else { 'PDF로 저장 (사용 불가)' }
        QueueName         = $script:printPdfQueueName
        IsPdf             = $true
        IsDefault         = ($pdfAvailable -and $defaultName -ieq $script:printPdfQueueName)
        Available         = $pdfAvailable
        UnavailableReason = $pdfReason
        IconText          = [string][char]0xE8A5
        Queue             = if ($pdfQueue) { Get-WtPrintField $pdfQueue 'Queue' $null } else { $null }
    })

    foreach ($qItem in $others) {
        $qName = [string](Get-WtPrintField $qItem 'Name' '')
        $dests.Add([pscustomobject]@{
            Id                = $qName
            Name              = $qName
            Label             = $qName
            QueueName         = $qName
            IsPdf             = $false
            IsDefault         = ($defaultName -and $qName -ieq $defaultName)
            Available         = $true
            UnavailableReason = ''
            IconText          = [string][char]0xE749
            Queue             = Get-WtPrintField $qItem 'Queue' $null
        })
    }
    $dests.ToArray()
}

# ---- XPS 페이지 나누기 · 머리글/바닥글 합성
function Add-WtPrintHeaderFooter {
    param(
        [Parameter(Mandatory)][Windows.Documents.FixedPage]$Page,
        [hashtable]$PaperSize,
        [double]$MarginDip,
        [string]$Title,
        [int]$PageNum,
        [int]$TotalPages,
        [datetime]$PrintDate,
        [bool]$Shading
    )
    $uiFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'UI'))
    $inkBrush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString('#526172'))
    $inkBrush.Freeze()
    $lineHex = if ($Shading) { '#E6EDF4' } else { '#C6CCD4' }
    $lineBrush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($lineHex))
    $lineBrush.Freeze()

    $contentW = [Math]::Max(80.0, $PaperSize.WidthDip - 2.0 * $MarginDip)
    $hdrTop = [Math]::Max(18.0, [Math]::Round($MarginDip * 0.42, 1))
    $hdrLineY = $hdrTop + 18.0

    $dateStr = $PrintDate.ToString('yyyy-MM-dd', $script:printInv)
    $dateTb = [Windows.Controls.TextBlock]::new()
    $dateTb.Text = $dateStr
    $dateTb.FontFamily = $uiFont
    $dateTb.FontSize = 10
    $dateTb.Foreground = $inkBrush
    $dateTb.Width = 84
    $dateTb.TextAlignment = 'Right'
    [Windows.Documents.FixedPage]::SetLeft($dateTb, $PaperSize.WidthDip - $MarginDip - 84)
    [Windows.Documents.FixedPage]::SetTop($dateTb, $hdrTop)
    [void]$Page.Children.Add($dateTb)

    $hdrTitle = if ($Title) { $Title } else { '제목 없음' }
    $titleTb = [Windows.Controls.TextBlock]::new()
    $titleTb.Text = $hdrTitle
    $titleTb.FontFamily = $uiFont
    $titleTb.FontSize = 10
    $titleTb.Foreground = $inkBrush
    $titleTb.TextWrapping = 'NoWrap'
    $titleTb.TextTrimming = 'CharacterEllipsis'
    $titleTb.Width = [Math]::Max(40.0, $contentW - 96)
    [Windows.Documents.FixedPage]::SetLeft($titleTb, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($titleTb, $hdrTop)
    [void]$Page.Children.Add($titleTb)

    $topRule = [Windows.Shapes.Rectangle]::new()
    $topRule.Width = $contentW
    $topRule.Height = 1
    $topRule.Fill = $lineBrush
    [Windows.Documents.FixedPage]::SetLeft($topRule, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($topRule, $hdrLineY)
    [void]$Page.Children.Add($topRule)

    $ftrLineY = $PaperSize.HeightDip - [Math]::Max(34.0, [Math]::Round($MarginDip * 0.55, 1))
    $botRule = [Windows.Shapes.Rectangle]::new()
    $botRule.Width = $contentW
    $botRule.Height = 1
    $botRule.Fill = $lineBrush
    [Windows.Documents.FixedPage]::SetLeft($botRule, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($botRule, $ftrLineY)
    [void]$Page.Children.Add($botRule)

    $numTb = [Windows.Controls.TextBlock]::new()
    $numTb.Text = "$PageNum / $TotalPages"
    $numTb.FontFamily = $uiFont
    $numTb.FontSize = 10.5
    $numTb.Foreground = $inkBrush
    $numTb.Width = $contentW
    $numTb.TextAlignment = 'Center'
    [Windows.Documents.FixedPage]::SetLeft($numTb, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($numTb, $ftrLineY + 7)
    [void]$Page.Children.Add($numTb)
}

function Close-WtMemoPrintDocument {
    param($Handle)
    if ($null -eq $Handle -or $Handle.Disposed) { return }
    $Handle.Disposed = $true
    try { if ($Handle.Xps) { $Handle.Xps.Close() } } catch { }
    try { if ($Handle.Uri) { [IO.Packaging.PackageStore]::RemovePackage($Handle.Uri) } } catch { }
    try { if ($Handle.Package) { $Handle.Package.Close() } } catch { }
    try { if ($Handle.Stream) { $Handle.Stream.Dispose() } } catch { }
    $Handle.Xps = $null
    $Handle.Package = $null
    $Handle.Stream = $null
}

<#
FlowDocument를 메모리 XPS로 페이지 분할한 뒤 FixedDocument와 각 FixedPage를 돌려준다.
사용이 끝나면 반드시 & $handle.Cleanup 또는 Close-WtMemoPrintDocument $handle 을 호출해 PackageStore를 정리한다.
#>
function New-WtMemoPrintFixedDocument {
    param(
        [AllowEmptyString()][string]$Text = '',
        [string]$Title = '',
        [string[]]$Tags = @(),
        [string]$Meta = '',
        [string]$Paper = 'A4',
        [string]$Orientation = 'portrait',
        [string]$Margin = 'normal',
        [double]$FontScale = 1.0,
        [bool]$IncludeMeta = $true,
        [bool]$HeaderFooter = $true,
        [bool]$Shading = $true,
        [bool]$RawMarkdown = $false,
        [string]$BaseDir = '',
        [bool]$Outline = $false,
        [int[]]$PageNumbers = @(),
        [datetime]$PrintDate = (& $script:printNow)
    )
    Initialize-WtPrintAssemblies
    $paperSize = Get-WtPrintPaperSize -Paper $Paper -Orientation $Orientation
    $marginDip = Get-WtPrintMarginDip -Margin $Margin
    if ($HeaderFooter) {
        $hdrTop = [Math]::Max(18.0, [Math]::Round($marginDip * 0.42, 1))
        $hdrLineY = $hdrTop + 18.0
        $padTop = [Math]::Max($marginDip, $hdrLineY + 14.0)
        $ftrLineY = $paperSize.HeightDip - [Math]::Max(34.0, [Math]::Round($marginDip * 0.55, 1))
        $padBottom = [Math]::Max($marginDip, ($paperSize.HeightDip - $ftrLineY) + 14.0)
        $pagePad = [Windows.Thickness]::new($marginDip, $padTop, $marginDip, $padBottom)
    } else {
        $pagePad = [Windows.Thickness]::new($marginDip)
    }

    $flowDoc = New-WtMarkdownPrintDocument `
        -Text $Text -Title $Title -Tags $Tags -Meta $Meta `
        -IncludeMeta $IncludeMeta -Shading $Shading -RawMarkdown $RawMarkdown `
        -FontScale $FontScale -PageWidth $paperSize.WidthDip -PageHeight $paperSize.HeightDip `
        -PagePadding $pagePad -BaseDir $BaseDir -Outline $Outline

    $ms = [IO.MemoryStream]::new()
    $pkg = $null; $xps = $null; $uri = $null
    try {
        $pkg = [IO.Packaging.Package]::Open($ms, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite)
        $uri = [uri]::new("memorystream://wt-memo-print-$([guid]::NewGuid().ToString('N')).xps")
        [IO.Packaging.PackageStore]::AddPackage($uri, $pkg)
        $xps = [Windows.Xps.Packaging.XpsDocument]::new($pkg, [IO.Packaging.CompressionOption]::NotCompressed, $uri.AbsoluteUri)
        $xpsWriter = [Windows.Xps.Packaging.XpsDocument]::CreateXpsDocumentWriter($xps)
        $xpsWriter.Write(([Windows.Documents.IDocumentPaginatorSource]$flowDoc).DocumentPaginator)

        $seq = $xps.GetFixedDocumentSequence()
        $pag = $seq.DocumentPaginator
        $pag.ComputePageCount()
        $total = [Math]::Max(1, [int]$pag.PageCount)

        $wanted = if ($PageNumbers -and $PageNumbers.Count) {
            @($PageNumbers | Where-Object { $_ -ge 1 -and $_ -le $total })
        } else {
            @(1..$total)
        }
        if (-not $wanted.Count) { throw '선택한 페이지 범위에 출력할 쪽이 없습니다.' }

        $fixedDoc = [Windows.Documents.FixedDocument]::new()
        $pageSize = [Windows.Size]::new($paperSize.WidthDip, $paperSize.HeightDip)
        $fixedDoc.DocumentPaginator.PageSize = $pageSize
        $whiteBrush = [Windows.Media.Brushes]::White
        $builtPages = [Collections.Generic.List[Windows.Documents.FixedPage]]::new()

        foreach ($pNum in $wanted) {
            $srcPage = $pag.GetPage($pNum - 1)
            $srcVis = $srcPage.Visual
            $fp = [Windows.Documents.FixedPage]::new()
            $fp.Width = $paperSize.WidthDip
            $fp.Height = $paperSize.HeightDip
            $fp.Background = $whiteBrush
            if ($srcVis -is [Windows.Documents.FixedPage]) {
                foreach ($child in @($srcVis.Children)) {
                    $srcVis.Children.Remove($child)
                    [void]$fp.Children.Add($child)
                }
            }
            if ($HeaderFooter) {
                Add-WtPrintHeaderFooter -Page $fp -PaperSize $paperSize -MarginDip $marginDip `
                    -Title $Title -PageNum $pNum -TotalPages $total -PrintDate $PrintDate -Shading $Shading
            }
            $fp.Measure($pageSize)
            $fp.Arrange([Windows.Rect]::new(0, 0, $paperSize.WidthDip, $paperSize.HeightDip))
            $fp.UpdateLayout()

            $pc = [Windows.Documents.PageContent]::new()
            ([Windows.Markup.IAddChild]$pc).AddChild($fp)
            [void]$fixedDoc.Pages.Add($pc)
            $builtPages.Add($fp)
        }

        $handle = @{
            FixedDoc    = $fixedDoc
            Pages       = $builtPages.ToArray()
            TotalPages  = $total
            PageNumbers = [int[]]$wanted
            PaperSize   = $paperSize
            Uri         = $uri
            Xps         = $xps
            Package     = $pkg
            Stream      = $ms
            Disposed    = $false
            Cleanup     = $null
        }
        $handle.Cleanup = { Close-WtMemoPrintDocument $handle }.GetNewClosure()
        return $handle
    } catch {
        try { if ($xps) { $xps.Close() } } catch { }
        try { if ($uri) { [IO.Packaging.PackageStore]::RemovePackage($uri) } } catch { }
        try { if ($pkg) { $pkg.Close() } } catch { }
        try { if ($ms) { $ms.Dispose() } } catch { }
        throw
    }
}

# ---- 실제 인쇄 / PDF 저장 실행
function Test-WtPrintCanceledException([Exception]$Ex) {
    $cur = $Ex
    while ($cur) {
        if ($cur.GetType().FullName -ceq 'System.Printing.PrintingCanceledException') { return $true }
        if ($cur -is [ComponentModel.Win32Exception] -and $cur.NativeErrorCode -eq 1223) { return $true }
        if ($cur.HResult -eq -2147023673) { return $true }   # 0x800704C7 ERROR_CANCELLED
        $cur = $cur.InnerException
    }
    $false
}

function New-WtPrintTicketForJob {
    param(
        $Destination,
        $Queue = $null,
        [string]$Paper = 'A4',
        [string]$Orientation = 'portrait',
        [int]$Copies = 1
    )
    Initialize-WtPrintAssemblies
    $ticket = $null
    $srcQueue = if ($Queue) { $Queue } elseif ($Destination -and $Destination.Queue) { $Destination.Queue } else { $null }
    if ($srcQueue) {
        try {
            $def = $srcQueue.DefaultPrintTicket
            if ($def) { $ticket = $def.Clone() }
        } catch { }
    } elseif ($Destination -and $Destination.QueueName -and -not $script:printQueueProvider) {
        $ownedServer = $null
        $ownedQueue = $null
        try {
            $ownedServer = [Printing.LocalPrintServer]::new()
            $ownedQueue = $ownedServer.GetPrintQueue($Destination.QueueName)
            $def = $ownedQueue.DefaultPrintTicket
            if ($def) { $ticket = $def.Clone() }
        } catch { }
        finally {
            if ($ownedQueue) { try { $ownedQueue.Dispose() } catch { } }
            if ($ownedServer) { try { $ownedServer.Dispose() } catch { } }
        }
    }
    if (-not $ticket) { $ticket = [Printing.PrintTicket]::new() }
    $basePaper = Get-WtPrintPaperSize -Paper $Paper -Orientation 'portrait'
    $ticket.PageMediaSize = [Printing.PageMediaSize]::new([Printing.PageMediaSizeName]$basePaper.MediaName, $basePaper.WidthDip, $basePaper.HeightDip)
    $ticket.PageOrientation = if ($Orientation -ieq 'landscape') { [Printing.PageOrientation]::Landscape } else { [Printing.PageOrientation]::Portrait }
    $ticket.CopyCount = if ($Destination -and $Destination.IsPdf) { 1 } else { [Math]::Clamp($Copies, 1, 99) }
    $ticket
}

function Invoke-WtMemoPrintJob {
    param(
        [Parameter(Mandatory)]$Destination,
        [Parameter(Mandatory)][hashtable]$Payload,
        [hashtable]$Options = @{}
    )
    if (-not $Destination.Available) {
        $why = if ($Destination.UnavailableReason) { $Destination.UnavailableReason } else { '선택한 대상을 사용할 수 없습니다.' }
        return @{ Success = $false; Canceled = $false; Error = $why; Job = $null }
    }
    $paper = [string](Get-WtPrintField $Options 'Paper' 'A4')
    $orient = [string](Get-WtPrintField $Options 'Orientation' 'portrait')
    $margin = [string](Get-WtPrintField $Options 'Margin' 'normal')
    $scale = [double](Get-WtPrintField $Options 'Scale' 1.0)
    $incMeta = [bool](Get-WtPrintField $Options 'IncludeMeta' $true)
    $hdrFtr = [bool](Get-WtPrintField $Options 'HeaderFooter' $true)
    $shade = [bool](Get-WtPrintField $Options 'Shading' $true)
    $rawMd = [bool](Get-WtPrintField $Options 'RawMarkdown' $false)
    $copies = [int](Get-WtPrintField $Options 'Copies' 1)
    $pageNums = [int[]]@(Get-WtPrintField $Options 'PageNumbers' @())

    $jobHandle = $null
    try {
        $jobHandle = New-WtMemoPrintFixedDocument `
            -Text ([string]$Payload.Body) -Title ([string]$Payload.Title) -Tags @($Payload.Tags) -Meta ([string]$Payload.Meta) `
            -Paper $paper -Orientation $orient -Margin $margin -FontScale $scale `
            -IncludeMeta $incMeta -HeaderFooter $hdrFtr -Shading $shade -RawMarkdown $rawMd `
            -BaseDir ([string]$Payload.BaseDir) -Outline ([bool]$Payload.Outline) -PageNumbers $pageNums

        $jobName = Get-WtPrintSafeJobName -Title ([string]$Payload.Title)
        $jobInfo=@{
            Destination=$Destination; JobName=$jobName; PageCount=$jobHandle.Pages.Count
            TotalPages=$jobHandle.TotalPages; PageNumbers=$jobHandle.PageNumbers
            Paper=$paper; Orientation=$orient; Margin=$margin; Scale=$scale
        }

        if ($script:printWriter) {
            $ticket = New-WtPrintTicketForJob -Destination $Destination -Paper $paper -Orientation $orient -Copies $copies
            $jobInfo.Copies=[int]$ticket.CopyCount
            & $script:printWriter $Destination $jobHandle.FixedDoc $ticket $jobName $jobInfo
            return @{ Success = $true; Canceled = $false; Error = ''; Job = $jobInfo }
        }

        Initialize-WtPrintAssemblies
        $queue = $Destination.Queue
        $ownedServer = $null
        $ownedQueue = $null
        try {
            if (-not $queue) {
                $ownedServer = [Printing.LocalPrintServer]::new()
                $ownedQueue = $ownedServer.GetPrintQueue($Destination.QueueName)
                $queue = $ownedQueue
            }
            $ticket = New-WtPrintTicketForJob -Destination $Destination -Queue $queue -Paper $paper -Orientation $orient -Copies $copies
            $jobInfo.Copies=[int]$ticket.CopyCount
            try {
                if ($jobName -and $queue.CurrentJobSettings) {
                    $queue.CurrentJobSettings.Description = $jobName
                }
            } catch { }
            $writer = [Printing.PrintQueue]::CreateXpsDocumentWriter($queue)
            $writer.Write($jobHandle.FixedDoc, $ticket)
            return @{ Success = $true; Canceled = $false; Error = ''; Job = $jobInfo }
        } finally {
            if ($ownedQueue) { try { $ownedQueue.Dispose() } catch { } }
            if ($ownedServer) { try { $ownedServer.Dispose() } catch { } }
        }
    } catch {
        if (Test-WtPrintCanceledException $_.Exception) {
            return @{ Success = $false; Canceled = $true; Error = '인쇄를 취소했습니다.'; Job = $null }
        }
        return @{ Success = $false; Canceled = $false; Error = "인쇄하지 못했습니다. $($_.Exception.Message)"; Job = $null }
    } finally {
        if ($jobHandle) { & $jobHandle.Cleanup }
    }
}

# ---- 인쇄 미리보기 · 설정 모달 창
function Set-WtPrintAutomation([Windows.DependencyObject]$El, [string]$Id, [string]$Name = '') {
    if ($Id) { [Windows.Automation.AutomationProperties]::SetAutomationId($El, $Id) }
    if ($Name) { [Windows.Automation.AutomationProperties]::SetName($El, $Name) }
}

function Add-WtPrintChoice($Panel,[string]$Id,[string]$Title,$Options,[string]$Selected) {
    [void](Add-WtChild $Panel (New-WtText $Title 'Print.Label'))
    $combo=[Windows.Controls.ComboBox]::new()
    Set-WtStyle $combo 'Print.Combo'
    foreach ($key in $Options.Keys) { [void]$combo.Items.Add((New-WtPrintComboItem $key $Options[$key])) }
    [void](Select-WtPrintComboByTag $combo $Selected)
    Set-WtPrintAutomation $combo "MemoPrint-$Id" $Title
    Add-WtChild $Panel $combo
}

function Add-WtPrintOption($Panel,[string]$Id,[string]$Title,[bool]$Checked) {
    $box=[Windows.Controls.CheckBox]::new()
    Set-WtStyle $box 'Print.Check'
    $box.Content=$Title; $box.IsChecked=$Checked
    Set-WtPrintAutomation $box "MemoPrint-Opt$Id" $Title
    Add-WtChild $Panel $box
}

function New-WtPrintComboItem([string]$Key, [string]$Label) {
    $ci = [Windows.Controls.ComboBoxItem]::new()
    $ci.Content = $Label
    $ci.Tag = $Key
    $ci
}

function Select-WtPrintComboByTag($Combo, [string]$Key) {
    for ($idx = 0; $idx -lt $Combo.Items.Count; $idx++) {
        $it = $Combo.Items[$idx]
        $k = if ($it -is [Windows.Controls.ComboBoxItem]) { [string]$it.Tag } else { [string]$it.Id }
        if ($k -ceq $Key) { $Combo.SelectedIndex = $idx; return $true }
    }
    $false
}

function Get-WtPrintSelectedDestination($M) {
    $sel = $M.Destination.SelectedItem
    if ($sel) { return $sel }
    if ($M.Destinations.Count) { return $M.Destinations[0] }
    $null
}

function Get-WtPrintFitScale($M) {
    if (-not $M.Handle) { return 0.6 }
    $ps = $M.Handle.PaperSize
    $vw = [double]$M.PreviewScroll.ViewportWidth
    $vh = [double]$M.PreviewScroll.ViewportHeight
    if ($vw -lt 80 -or $vh -lt 80) {
        $vw = [Math]::Max(320.0, [double]$M.PreviewCanvas.ActualWidth - 36.0)
        $vh = [Math]::Max(320.0, [double]$M.PreviewCanvas.ActualHeight - 36.0)
    } else {
        $vw = [Math]::Max(120.0, $vw - 36.0)
        $vh = [Math]::Max(120.0, $vh - 36.0)
    }
    if ($vw -lt 80 -or $vh -lt 80) { $vw = 500.0; $vh = 600.0 }
    $fit = [Math]::Min($vw / $ps.WidthDip, $vh / $ps.HeightDip)
    [Math]::Clamp($fit, 0.25, 2.0)
}

function Update-WtMemoPrintPreviewVisual {
    $m = $script:printModal
    if (-not $m -or -not $m.Handle) { return }
    $total = $m.Handle.TotalPages
    $m.CurrentPage = [Math]::Clamp($m.CurrentPage, 1, $total)
    $pageVis = $m.Handle.Pages[$m.CurrentPage - 1]
    $ps = $m.Handle.PaperSize

    $factor = if ($m.FitMode) { Get-WtPrintFitScale $m } else { [double]$m.ZoomPercent / 100.0 }
    $pct = [int][Math]::Round($factor * 100.0)

    $rect = [Windows.Shapes.Rectangle]::new()
    $rect.Width = [Math]::Round($ps.WidthDip * $factor, 1)
    $rect.Height = [Math]::Round($ps.HeightDip * $factor, 1)
    $vb = [Windows.Media.VisualBrush]::new($pageVis)
    $vb.Stretch = 'Uniform'
    $vb.TileMode = 'None'
    $rect.Fill = $vb
    [Windows.Media.RenderOptions]::SetBitmapScalingMode($rect, 'HighQuality')
    $m.PaperHost.Child = $rect

    $m.PageInfo.Text = "$($m.CurrentPage) / $total 쪽"
    $m.PrevPage.IsEnabled = ($m.CurrentPage -gt 1)
    $m.PrevPage.ToolTip = if ($m.PrevPage.IsEnabled) { '이전 쪽' } else { '첫 쪽입니다.' }
    $m.NextPage.IsEnabled = ($m.CurrentPage -lt $total)
    $m.NextPage.ToolTip = if ($m.NextPage.IsEnabled) { '다음 쪽' } else { '마지막 쪽입니다.' }

    $m.ZoomText.Text = "$pct%"
    $minZ = $script:printZoomSteps[0]
    $maxZ = $script:printZoomSteps[$script:printZoomSteps.Count - 1]
    $m.ZoomOut.IsEnabled = if ($m.FitMode) { $pct -gt $minZ } else { $m.ZoomPercent -gt $minZ }
    $m.ZoomOut.ToolTip = if ($m.ZoomOut.IsEnabled) { '축소' } else { '가장 작은 배율입니다.' }
    $m.ZoomIn.IsEnabled = if ($m.FitMode) { $pct -lt $maxZ } else { $m.ZoomPercent -lt $maxZ }
    $m.ZoomIn.ToolTip = if ($m.ZoomIn.IsEnabled) { '확대' } else { '가장 큰 배율입니다.' }

    $m.PageModeAll.Content = "전체 (${total}쪽)"
    $m.PageModeCurrent.Content = "현재 페이지 ($($m.CurrentPage)쪽)"
}

function Step-WtMemoPrintZoom([int]$Delta) {
    $m = $script:printModal
    if (-not $m) { return }
    $wasFit = $m.FitMode
    $cur = if ($wasFit) { [int][Math]::Round((Get-WtPrintFitScale $m) * 100.0) } else { [int]$m.ZoomPercent }
    $gap = if ($wasFit) { 5 } else { 1 }
    $m.FitMode = $false
    if ($Delta -gt 0) {
        $next = @($script:printZoomSteps | Where-Object { $_ -ge ($cur + $gap) } | Select-Object -First 1)
        $m.ZoomPercent = if ($next.Count) { [int]$next[0] } else { [int]$script:printZoomSteps[-1] }
    } else {
        $prev = @($script:printZoomSteps | Where-Object { $_ -le ($cur - $gap) } | Select-Object -Last 1)
        $m.ZoomPercent = if ($prev.Count) { [int]$prev[0] } else { [int]$script:printZoomSteps[0] }
    }
    Update-WtMemoPrintPreviewVisual
}

function Get-WtMemoPrintOptionsFromUi($M) {
    $dest = Get-WtPrintSelectedDestination $M
    $paperKey = if ($M.Paper.SelectedItem) { [string]$M.Paper.SelectedItem.Tag } else { 'A4' }
    $marginKey = if ($M.Margin.SelectedItem) { [string]$M.Margin.SelectedItem.Tag } else { 'normal' }
    $scaleNum = 1.0
    if ($M.Scale.SelectedItem) {
        [void][double]::TryParse([string]$M.Scale.SelectedItem.Tag, [Globalization.NumberStyles]::Float, $script:printInv, [ref]$scaleNum)
    }
    @{
        printer      = if ($dest) { [string]$dest.Id } else { '' }
        orientation  = [string]$M.OrientationValue
        paper        = $paperKey
        margin       = $marginKey
        scale        = $scaleNum
        includeMeta  = [bool]$M.OptMeta.IsChecked
        headerFooter = [bool]$M.OptHeaderFooter.IsChecked
        shading      = [bool]$M.OptShading.IsChecked
        rawMarkdown  = [bool]$M.OptRaw.IsChecked
    }
}

function Update-WtMemoPrintValidation([string]$StatusError = '') {
    $m = $script:printModal
    if (-not $m) { return @{ Valid = $false } }
    $dest = Get-WtPrintSelectedDestination $m
    $isPdf = ($null -ne $dest -and $dest.IsPdf)
    $total = if ($m.Handle) { [int]$m.Handle.TotalPages } else { 1 }

    $m.Copies.IsEnabled = (-not $isPdf)
    $m.Copies.ToolTip = if ($isPdf) { 'PDF로 저장할 때는 매수를 지정하지 않습니다.' } else { '인쇄할 매수 (1~99)' }
    $m.Confirm.Content = if ($isPdf) { 'PDF로 저장' } else { '인쇄' }
    [Windows.Automation.AutomationProperties]::SetName($m.Confirm, [string]$m.Confirm.Content)

    $modeKey = if ($m.PageMode.SelectedItem) { [string]$m.PageMode.SelectedItem.Tag } else { 'all' }
    $m.PageRangeWrap.Visibility = if ($modeKey -ceq 'custom') { 'Visible' } else { 'Collapsed' }
    $m.PageRangeHint.Visibility = if (-not $m.PageRange.Text) { 'Visible' } else { 'Collapsed' }

    $rangeErr = ''
    $selectedPages = @(1..$total)
    if ($modeKey -ceq 'current') {
        $selectedPages = @($m.CurrentPage)
    } elseif ($modeKey -ceq 'custom') {
        $parsed = ConvertFrom-WtPrintPageSpec -Spec $m.PageRange.Text -TotalPages $total
        if ($parsed.Valid) {
            $selectedPages = $parsed.Pages
        } else {
            $rangeErr = $parsed.Error
            $selectedPages = @()
        }
    }
    Set-WtInputError $m.PageRange $rangeErr
    $m.PageRangeError.Text = $rangeErr
    $m.PageRangeError.Visibility = if ($rangeErr) { 'Visible' } else { 'Collapsed' }

    $copiesErr = ''
    $copiesVal = 1
    if (-not $isPdf) {
        $rawCopies = ([string]$m.Copies.Text).Trim()
        if ($rawCopies -cnotmatch '^\d+$' -or -not [int]::TryParse($rawCopies, [ref]$copiesVal) -or $copiesVal -lt 1 -or $copiesVal -gt 99) {
            $copiesErr = '매수는 1~99 사이의 정수로 입력하세요.'
        }
    }
    Set-WtInputError $m.Copies $copiesErr
    $m.CopiesError.Text = $copiesErr
    $m.CopiesError.Visibility = if ($copiesErr) { 'Visible' } else { 'Collapsed' }

    $destErr = if (-not $dest) { '사용할 수 있는 인쇄 대상이 없습니다.' }
        elseif (-not $dest.Available) { $dest.UnavailableReason }
        else { '' }

    $blockReason = if ($destErr) { $destErr } elseif ($rangeErr) { $rangeErr } elseif ($copiesErr) { $copiesErr } else { '' }
    $m.Confirm.IsEnabled = (-not $blockReason -and $null -ne $m.Handle)
    $m.Confirm.ToolTip = if ($blockReason) { $blockReason } else { $null }

    if ($StatusError) {
        Set-WtStyle $m.Status 'EditModal.Status.Error'
        $m.Status.Text = $StatusError
        $m.Status.ToolTip = $StatusError
    } elseif ($destErr) {
        Set-WtStyle $m.Status 'EditModal.Status.Error'
        $m.Status.Text = $destErr
        $m.Status.ToolTip = $destErr
    } else {
        Set-WtStyle $m.Status 'EditModal.Status'
        $opts = Get-WtMemoPrintOptionsFromUi $m
        $orientTxt = if ($opts.orientation -ceq 'landscape') { '가로' } else { '세로' }
        $summary = "$($opts.paper) $orientTxt · ${total}쪽 · 마지막 인쇄 설정을 기억합니다."
        $m.Status.Text = $summary
        $m.Status.ToolTip = $summary
    }

    @{
        Valid         = (-not $blockReason -and $null -ne $m.Handle)
        Destination   = $dest
        PageNumbers   = [int[]]$selectedPages
        Copies        = $copiesVal
        Error         = $blockReason
    }
}

function Update-WtMemoPrintPreview([switch]$Repaginate, [switch]$SavePrefs) {
    $m = $script:printModal
    if (-not $m -or $m.Syncing) { return }
    $opts = Get-WtMemoPrintOptionsFromUi $m
    if ($Repaginate) {
        $oldHandle = $m.Handle
        try {
            $newHandle = New-WtMemoPrintFixedDocument `
                -Text ([string]$m.Payload.Body) -Title ([string]$m.Payload.Title) -Tags @($m.Payload.Tags) -Meta ([string]$m.Payload.Meta) `
                -Paper $opts.paper -Orientation $opts.orientation -Margin $opts.margin -FontScale $opts.scale `
                -IncludeMeta $opts.includeMeta -HeaderFooter $opts.headerFooter -Shading $opts.shading -RawMarkdown $opts.rawMarkdown `
                -BaseDir ([string]$m.Payload.BaseDir) -Outline ([bool]$m.Payload.Outline)
            $m.Handle = $newHandle
            if ($oldHandle) { & $oldHandle.Cleanup }
        } catch {
            [void](Update-WtMemoPrintValidation "미리보기를 만들지 못했습니다. $($_.Exception.Message)")
            return
        }
    }
    Update-WtMemoPrintPreviewVisual
    [void](Update-WtMemoPrintValidation)
    if ($SavePrefs) {
        try { Save-WtMemoPrintPreferences $opts } catch { }
    }
}

function Invoke-WtMemoPrintConfirm {
    $m = $script:printModal
    if (-not $m) { return }
    $check = Update-WtMemoPrintValidation
    if (-not $check.Valid) { return }
    $opts = Get-WtMemoPrintOptionsFromUi $m
    $jobOpts = @{
        Paper        = $opts.paper
        Orientation  = $opts.orientation
        Margin       = $opts.margin
        Scale        = $opts.scale
        IncludeMeta  = $opts.includeMeta
        HeaderFooter = $opts.headerFooter
        Shading      = $opts.shading
        RawMarkdown  = $opts.rawMarkdown
        PageNumbers  = $check.PageNumbers
        Copies       = $check.Copies
    }
    $res = Invoke-WtMemoPrintJob -Destination $check.Destination -Payload $m.Payload -Options $jobOpts
    $m.LastResult = $res
    if ($res.Success) {
        try { Save-WtMemoPrintPreferences $opts } catch { }
        $m.Confirmed = $true
        try { & $script:printClose $m.Window } catch { }
    } elseif ($res.Canceled) {
        [void](Update-WtMemoPrintValidation)
        $m.Status.Text = $res.Error
    } else {
        [void](Update-WtMemoPrintValidation $res.Error)
    }
}

function Invoke-WtMemoSystemPrintDialog {
    $m = $script:printModal
    if (-not $m) { return }
    $opts = Get-WtMemoPrintOptionsFromUi $m
    $total = if ($m.Handle) { [int]$m.Handle.TotalPages } else { 1 }
    if ($script:printSystemDialog) {
        $res = & $script:printSystemDialog $m.Payload $opts $total
        $m.LastResult = $res
        if ($res -and $res.Success) {
            try { Save-WtMemoPrintPreferences $opts } catch { }
            $m.Confirmed = $true
            try { & $script:printClose $m.Window } catch { }
        }
        return
    }
    $ownedServer = $null
    $ownedQueue = $null
    try {
        Initialize-WtPrintAssemblies
        $dlg = [Windows.Controls.PrintDialog]::new()
        $dlg.UserPageRangeEnabled = $true
        $dlg.MinPage = 1
        $dlg.MaxPage = [uint32]$total
        $dest = Get-WtPrintSelectedDestination $m
        $queue = $null
        if ($dest -and $dest.Available) {
            if ($dest.Queue) {
                $queue = $dest.Queue
            } elseif ($dest.QueueName) {
                try {
                    $ownedServer = [Printing.LocalPrintServer]::new()
                    $ownedQueue = $ownedServer.GetPrintQueue($dest.QueueName)
                    $queue = $ownedQueue
                } catch { }
            }
        }
        if ($queue) {
            try { $dlg.PrintQueue = $queue } catch { }
        }
        try {
            $dlg.PrintTicket = New-WtPrintTicketForJob -Destination $dest -Queue $queue -Paper $opts.paper -Orientation $opts.orientation -Copies 1
        } catch { }
        $ok = $dlg.ShowDialog()
        if ($ok -ne $true) { return }

        $selPages = @(1..$total)
        if ($dlg.PageRangeSelection -eq [Windows.Controls.PageRangeSelection]::UserPages) {
            $from = [Math]::Max(1, [int]$dlg.PageRange.PageFrom)
            $to = [Math]::Min($total, [int]$dlg.PageRange.PageTo)
            if ($from -le $to) { $selPages = @($from..$to) }
        }
        $dlgOrient = if ($dlg.PrintTicket -and $dlg.PrintTicket.PageOrientation -eq [Printing.PageOrientation]::Landscape) { 'landscape' } else { $opts.orientation }
        $jobHandle = New-WtMemoPrintFixedDocument `
            -Text ([string]$m.Payload.Body) -Title ([string]$m.Payload.Title) -Tags @($m.Payload.Tags) -Meta ([string]$m.Payload.Meta) `
            -Paper $opts.paper -Orientation $dlgOrient -Margin $opts.margin -FontScale $opts.scale `
            -IncludeMeta $opts.includeMeta -HeaderFooter $opts.headerFooter -Shading $opts.shading -RawMarkdown $opts.rawMarkdown `
            -BaseDir ([string]$m.Payload.BaseDir) -Outline ([bool]$m.Payload.Outline) -PageNumbers $selPages
        try {
            $jobName = Get-WtPrintSafeJobName -Title ([string]$m.Payload.Title)
            $dlg.PrintDocument($jobHandle.FixedDoc.DocumentPaginator, $jobName)
        } finally {
            & $jobHandle.Cleanup
        }
        try { Save-WtMemoPrintPreferences $opts } catch { }
        $m.Confirmed = $true
        $m.LastResult = @{ Success = $true; Canceled = $false; Error = ''; SystemDialog = $true }
        try { & $script:printClose $m.Window } catch { }
    } catch {
        if (Test-WtPrintCanceledException $_.Exception) {
            $m.Status.Text = '인쇄를 취소했습니다.'
        } else {
            [void](Update-WtMemoPrintValidation "인쇄하지 못했습니다. $($_.Exception.Message)")
        }
    } finally {
        if ($ownedQueue) { try { $ownedQueue.Dispose() } catch { } }
        if ($ownedServer) { try { $ownedServer.Dispose() } catch { } }
    }
}

function Complete-WtMemoPrintModal {
    $m = $script:printModal
    if (-not $m) { return }
    if ($m.Handle) { & $m.Handle.Cleanup; $m.Handle = $null }
    if ($m.PaperHost) { $m.PaperHost.Child = $null }
    $script:printModal = $null
}

function Invoke-WtMemoPrintKey($KeyArgs) {
    $m = $script:printModal
    if (-not $m -or $KeyArgs.Handled) { return }
    $key = $KeyArgs.Key
    if ($key -eq [Windows.Input.Key]::Escape) {
        $KeyArgs.Handled = $true
        if (Close-WtOpenTransient $m.Frame) { return }
        try { & $script:printClose $m.Window } catch { }
        return
    }
    $src = $KeyArgs.OriginalSource
    if ($src -is [Windows.Controls.TextBox] -or $src -is [Windows.Controls.ComboBox] -or $src -is [Windows.Controls.ComboBoxItem]) { return }
    if ($key -eq [Windows.Input.Key]::PageUp -and $m.Handle -and $m.CurrentPage -gt 1) {
        $KeyArgs.Handled = $true
        $m.CurrentPage--
        Update-WtMemoPrintPreviewVisual
        [void](Update-WtMemoPrintValidation)
    } elseif ($key -eq [Windows.Input.Key]::PageDown -and $m.Handle -and $m.CurrentPage -lt $m.Handle.TotalPages) {
        $KeyArgs.Handled = $true
        $m.CurrentPage++
        Update-WtMemoPrintPreviewVisual
        [void](Update-WtMemoPrintValidation)
    }
}

<#
인쇄 미리보기 모달 창을 만들고 상태 해시테이블을 돌려준다(ShowDialog는 부르지 않음 — 숨김 호스트 검사용).
#>
function Open-WtMemoPrintModal {
    param(
        [Parameter(Mandatory)][hashtable]$Payload,
        $Owner = $null
    )
    Complete-WtMemoPrintModal

    $titleDisplay = ([string]$Payload.Title).Trim()
    if (-not $titleDisplay) { $titleDisplay = '제목 없음' }
    $parts = New-WtPrintModal -Title "WorkTool · 인쇄 — $titleDisplay" -Width 920 -Height 760 -Owner $Owner
    $dests = @(Get-WtPrintDestinations)
    $prefs = Get-WtMemoPrintPreferences

    Set-WtPrintAutomation $parts.PrevPage 'MemoPrint-PrevPage' '이전 쪽'
    Set-WtPrintAutomation $parts.PageInfo 'MemoPrint-PageInfo'
    Set-WtPrintAutomation $parts.NextPage 'MemoPrint-NextPage' '다음 쪽'
    Set-WtPrintAutomation $parts.ZoomOut 'MemoPrint-ZoomOut' '축소'
    Set-WtPrintAutomation $parts.ZoomText 'MemoPrint-ZoomText'
    Set-WtPrintAutomation $parts.ZoomIn 'MemoPrint-ZoomIn' '확대'
    Set-WtPrintAutomation $parts.ZoomFit 'MemoPrint-ZoomFit' '쪽 맞춤'
    Set-WtPrintAutomation $parts.Status 'MemoPrint-Status'

    $panel = $parts.SettingsBody
    $heading = New-WtText '인쇄 설정' 'T.Dialog'
    [void](Add-WtChild $panel $heading)

    [void](Add-WtChild $panel (New-WtText '대상' 'Print.Label'))
    $destCombo = [Windows.Controls.ComboBox]::new()
    Set-WtStyle $destCombo 'Print.Combo'
    $destCombo.ItemTemplate = (Get-WtStyleDictionary Editor)['Print.DestItem']
    $destCombo.ItemsSource = $dests
    Set-WtPrintAutomation $destCombo 'MemoPrint-Destination' '대상'
    [void](Add-WtChild $panel $destCombo)

    $pickDest = $null
    if ($prefs.printer) {
        $pickDest = @($dests | Where-Object { $_.Id -ceq $prefs.printer -and $_.Available })[0]
    }
    if (-not $pickDest) { $pickDest = @($dests | Where-Object { $_.IsDefault -and $_.Available })[0] }
    if (-not $pickDest) { $pickDest = @($dests | Where-Object { $_.Available })[0] }
    if (-not $pickDest -and $dests.Count) { $pickDest = $dests[0] }
    if ($pickDest) { $destCombo.SelectedItem = $pickDest }

    [void](Add-WtChild $panel (New-WtText '페이지' 'Print.Label'))
    $pageCombo = [Windows.Controls.ComboBox]::new()
    Set-WtStyle $pageCombo 'Print.Combo'
    $pmAll = New-WtPrintComboItem 'all' '전체 (1쪽)'
    $pmCur = New-WtPrintComboItem 'current' '현재 페이지 (1쪽)'
    $pmCus = New-WtPrintComboItem 'custom' '직접 지정'
    [void]$pageCombo.Items.Add($pmAll)
    [void]$pageCombo.Items.Add($pmCur)
    [void]$pageCombo.Items.Add($pmCus)
    $pageCombo.SelectedIndex = 0
    Set-WtPrintAutomation $pageCombo 'MemoPrint-PageMode' '페이지'
    [void](Add-WtChild $panel $pageCombo)

    $rangeWrap = New-WtStack Vertical 4
    $rangeWrap.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $rangeWrap.Visibility = 'Collapsed'
    $rangeGrid = [Windows.Controls.Grid]::new()
    $rangeBox = [Windows.Controls.TextBox]::new()
    Set-WtStyle $rangeBox 'Input'
    $rangeBox.ToolTip = '예: 1-2, 4'
    Set-WtPrintAutomation $rangeBox 'MemoPrint-PageRange' '페이지 범위 직접 지정'
    $rangeHint = New-WtText '예: 1-2, 4' 'Input.Hint'
    [void]$rangeGrid.Children.Add($rangeBox)
    [void]$rangeGrid.Children.Add($rangeHint)
    $rangeErr = New-WtText '' 'T.Error'
    $rangeErr.Visibility = 'Collapsed'
    Set-WtPrintAutomation $rangeErr 'MemoPrint-PageRangeError' '페이지 범위 오류'
    [void](Add-WtChild $rangeWrap $rangeGrid)
    [void](Add-WtChild $rangeWrap $rangeErr)
    [void](Add-WtChild $panel $rangeWrap)

    $copiesOrientGrid = [Windows.Controls.Grid]::new()
    $c0 = [Windows.Controls.ColumnDefinition]::new(); $c0.Width = [Windows.GridLength]::new(84)
    $cGap = [Windows.Controls.ColumnDefinition]::new(); $cGap.Width = [Windows.GridLength]::new(10)
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(1, [Windows.GridUnitType]::Star)
    $copiesOrientGrid.ColumnDefinitions.Add($c0)
    $copiesOrientGrid.ColumnDefinitions.Add($cGap)
    $copiesOrientGrid.ColumnDefinitions.Add($c1)
    $rLab = [Windows.Controls.RowDefinition]::new(); $rLab.Height = [Windows.GridLength]::Auto
    $rCtl = [Windows.Controls.RowDefinition]::new(); $rCtl.Height = [Windows.GridLength]::Auto
    $copiesOrientGrid.RowDefinitions.Add($rLab)
    $copiesOrientGrid.RowDefinitions.Add($rCtl)

    $copiesLabel = New-WtText '매수' 'Print.Label'
    [Windows.Controls.Grid]::SetRow($copiesLabel, 0); [Windows.Controls.Grid]::SetColumn($copiesLabel, 0)
    [void]$copiesOrientGrid.Children.Add($copiesLabel)

    $copiesBox = [Windows.Controls.TextBox]::new()
    Set-WtStyle $copiesBox 'Input'
    $copiesBox.HorizontalAlignment = 'Stretch'
    $copiesBox.Text = '1'
    Set-WtPrintAutomation $copiesBox 'MemoPrint-Copies' '매수'
    [Windows.Controls.Grid]::SetRow($copiesBox, 1); [Windows.Controls.Grid]::SetColumn($copiesBox, 0)
    [void]$copiesOrientGrid.Children.Add($copiesBox)

    $orientLabel = New-WtText '방향' 'Print.Label'
    [Windows.Controls.Grid]::SetRow($orientLabel, 0); [Windows.Controls.Grid]::SetColumn($orientLabel, 2)
    [void]$copiesOrientGrid.Children.Add($orientLabel)

    $orientBox = [Windows.Controls.Border]::new()
    Set-WtStyle $orientBox 'Print.SegBox'
    Set-WtPrintAutomation $orientBox 'MemoPrint-Orientation' '방향'
    $orientGrid = [Windows.Controls.Primitives.UniformGrid]::new()
    $orientGrid.Columns = 2
    $orientGroup = "WtPrintOrient_$([guid]::NewGuid().ToString('N'))"
    $rbPortrait = [Windows.Controls.RadioButton]::new()
    Set-WtStyle $rbPortrait 'Print.Seg'
    $rbPortrait.GroupName = $orientGroup; $rbPortrait.Content = '세로'; $rbPortrait.Tag = 'portrait'
    $rbPortrait.IsChecked = ($prefs.orientation -ceq 'portrait')
    Set-WtPrintAutomation $rbPortrait 'MemoPrint-OrientPortrait' '세로'
    $rbLandscape = [Windows.Controls.RadioButton]::new()
    Set-WtStyle $rbLandscape 'Print.Seg'
    $rbLandscape.GroupName = $orientGroup; $rbLandscape.Content = '가로'; $rbLandscape.Tag = 'landscape'
    $rbLandscape.IsChecked = ($prefs.orientation -ceq 'landscape')
    Set-WtPrintAutomation $rbLandscape 'MemoPrint-OrientLandscape' '가로'
    [void]$orientGrid.Children.Add($rbPortrait)
    [void]$orientGrid.Children.Add($rbLandscape)
    $orientBox.Child = $orientGrid
    [Windows.Controls.Grid]::SetRow($orientBox, 1); [Windows.Controls.Grid]::SetColumn($orientBox, 2)
    [void]$copiesOrientGrid.Children.Add($orientBox)

    [void](Add-WtChild $panel $copiesOrientGrid)

    $copiesErr = New-WtText '' 'T.Error'
    $copiesErr.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    $copiesErr.Visibility = 'Collapsed'
    Set-WtPrintAutomation $copiesErr 'MemoPrint-CopiesError' '매수 오류'
    [void](Add-WtChild $panel $copiesErr)

    $paperCombo=Add-WtPrintChoice $panel Paper '용지 크기' ([ordered]@{
        A4='A4 (210 × 297 mm)'; Letter='Letter (216 × 279 mm)'; B5='B5 (182 × 257 mm)'
    }) $prefs.paper
    $marginCombo=Add-WtPrintChoice $panel Margin '여백' ([ordered]@{
        normal='보통 (20 mm)'; narrow='좁게 (12 mm)'; wide='넓게 (28 mm)'
    }) $prefs.margin
    $scaleCombo=Add-WtPrintChoice $panel Scale '글자 배율' ([ordered]@{
        '0.8'='80%'; '0.9'='90%'; '1'='100% (기본)'; '1.1'='110%'; '1.25'='125%'
    }) $prefs.scale.ToString('G',$script:printInv)
    if ($scaleCombo.SelectedIndex -lt 0) { $scaleCombo.SelectedIndex=2 }

    $div1 = [Windows.Controls.Border]::new(); Set-WtStyle $div1 'Print.Div'
    [void](Add-WtChild $panel $div1)
    $optLabel = New-WtText '옵션' 'Print.Label'
    $optLabel.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    [void](Add-WtChild $panel $optLabel)

    $optMeta=Add-WtPrintOption $panel Meta '제목 · 태그 · 수정일 포함' $prefs.includeMeta
    $optHf=Add-WtPrintOption $panel HeaderFooter '머리글 · 바닥글 (쪽 번호)' $prefs.headerFooter
    $optShading=Add-WtPrintOption $panel Shading '배경색 · 코드 음영 인쇄' $prefs.shading
    $optRaw=Add-WtPrintOption $panel Raw '원문 마크다운으로 인쇄' $prefs.rawMarkdown

    $div2 = [Windows.Controls.Border]::new(); Set-WtStyle $div2 'Print.Div'
    $div2.Margin = [Windows.Thickness]::new(0, 8, 0, 6)
    [void](Add-WtChild $panel $div2)
    $sysBtn = New-WtButton '시스템 인쇄 대화상자에서 인쇄…' -Kind Link
    Set-WtStyle $sysBtn 'Print.Link'
    Set-WtPrintAutomation $sysBtn 'MemoPrint-SystemDialog' '시스템 인쇄 대화상자에서 인쇄'
    [void](Add-WtChild $panel $sysBtn)
    $sysCap = New-WtText '양면 인쇄 · 흑백 등 프린터 고유 설정' 'T.CaptionMuted'
    [void](Add-WtChild $panel $sysCap)

    $confirmBtn = New-WtButton '인쇄' -Kind Primary
    $confirmBtn.MinWidth = 76
    Set-WtPrintAutomation $confirmBtn 'MemoPrint-Confirm' '인쇄'
    $cancelBtn = New-WtButton '취소'
    $cancelBtn.MinWidth = 60
    $cancelBtn.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    Set-WtPrintAutomation $cancelBtn 'MemoPrint-Cancel' '취소'
    [void](Add-WtChild $parts.Buttons $confirmBtn)
    [void](Add-WtChild $parts.Buttons $cancelBtn)

    $script:printModal = @{
        Window           = $parts.Window
        Frame            = $parts.Frame
        Title            = $parts.Title
        Close            = $parts.Close
        PreviewCanvas    = $parts.PreviewCanvas
        PreviewScroll    = $parts.PreviewScroll
        PaperHost        = $parts.PaperHost
        PrevPage         = $parts.PrevPage
        PageInfo         = $parts.PageInfo
        NextPage         = $parts.NextPage
        ZoomOut          = $parts.ZoomOut
        ZoomText         = $parts.ZoomText
        ZoomIn           = $parts.ZoomIn
        ZoomFit          = $parts.ZoomFit
        SettingsBody     = $parts.SettingsBody
        Status           = $parts.Status
        Destination      = $destCombo
        Destinations     = $dests
        PageMode         = $pageCombo
        PageModeAll      = $pmAll
        PageModeCurrent  = $pmCur
        PageModeCustom   = $pmCus
        PageRangeWrap    = $rangeWrap
        PageRange        = $rangeBox
        PageRangeHint    = $rangeHint
        PageRangeError   = $rangeErr
        Copies           = $copiesBox
        CopiesError      = $copiesErr
        Orientation      = $orientBox
        OrientationPortrait  = $rbPortrait
        OrientationLandscape = $rbLandscape
        OrientationValue = $prefs.orientation
        Paper            = $paperCombo
        Margin           = $marginCombo
        Scale            = $scaleCombo
        OptMeta          = $optMeta
        OptHeaderFooter  = $optHf
        OptShading       = $optShading
        OptRaw           = $optRaw
        SystemDialog     = $sysBtn
        Confirm          = $confirmBtn
        Cancel           = $cancelBtn
        Payload          = $Payload
        Handle           = $null
        CurrentPage      = 1
        FitMode          = $true
        ZoomPercent      = 100
        Syncing          = $false
        Confirmed        = $false
        LastResult       = $null
    }

    $parts.PrevPage.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or $mm.CurrentPage -le 1) { return }
            $mm.CurrentPage--
            Update-WtMemoPrintPreviewVisual
            [void](Update-WtMemoPrintValidation)
        })
    $parts.NextPage.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or -not $mm.Handle -or $mm.CurrentPage -ge $mm.Handle.TotalPages) { return }
            $mm.CurrentPage++
            Update-WtMemoPrintPreviewVisual
            [void](Update-WtMemoPrintValidation)
        })
    $parts.ZoomOut.Add_Click({ param($s, $e) Step-WtMemoPrintZoom -1 })
    $parts.ZoomIn.Add_Click({ param($s, $e) Step-WtMemoPrintZoom 1 })
    $parts.ZoomFit.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm) { return }
            $mm.FitMode = $true
            Update-WtMemoPrintPreviewVisual
        })
    $parts.PreviewScroll.Add_SizeChanged({
            param($s, $e)
            $mm = $script:printModal
            if ($mm -and $mm.FitMode -and $mm.Handle) { Update-WtMemoPrintPreviewVisual }
        })

    $destCombo.Add_SelectionChanged({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or $mm.Syncing) { return }
            [void](Update-WtMemoPrintValidation)
            try { Save-WtMemoPrintPreferences (Get-WtMemoPrintOptionsFromUi $mm) } catch { }
        })
    $pageCombo.Add_SelectionChanged({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or $mm.Syncing) { return }
            [void](Update-WtMemoPrintValidation)
            if ($mm.PageRangeWrap.Visibility -eq 'Visible') { [void]$mm.PageRange.Focus() }
        })
    $rangeBox.Add_TextChanged({ param($s, $e) [void](Update-WtMemoPrintValidation) })
    $copiesBox.Add_TextChanged({ param($s, $e) [void](Update-WtMemoPrintValidation) })

    $onOrient = {
        param($s, $e)
        $mm = $script:printModal
        if (-not $mm -or $mm.Syncing) { return }
        $val = [string]$s.Tag
        if ($mm.OrientationValue -cne $val) {
            $mm.OrientationValue = $val
            Update-WtMemoPrintPreview -Repaginate -SavePrefs
        }
    }
    $rbPortrait.Add_Checked($onOrient)
    $rbLandscape.Add_Checked($onOrient)

    $onLayoutChanged={ Update-WtMemoPrintPreview -Repaginate -SavePrefs }
    foreach ($choice in $paperCombo,$marginCombo,$scaleCombo) { $choice.Add_SelectionChanged($onLayoutChanged) }
    foreach ($chk in $optMeta,$optHf,$optShading,$optRaw) {
        $chk.Add_Checked($onLayoutChanged)
        $chk.Add_Unchecked($onLayoutChanged)
    }

    $sysBtn.Add_Click({ param($s, $e) Invoke-WtMemoSystemPrintDialog })
    $confirmBtn.Add_Click({ param($s, $e) Invoke-WtMemoPrintConfirm })
    $cancelBtn.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if ($mm) { try { & $script:printClose $mm.Window } catch { } }
        })
    $parts.Frame.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoPrintKey $e })
    $parts.Window.Add_Closed({ param($s, $e) Complete-WtMemoPrintModal })

    Update-WtMemoPrintPreview -Repaginate
    $script:printModal
}

function Show-WtMemoPrintModal {
    param(
        [Parameter(Mandatory)][hashtable]$Payload,
        $Owner = $null
    )
    $modal = Open-WtMemoPrintModal -Payload $Payload -Owner $Owner
    try {
        & $script:printShow $modal.Window
    } finally {
        Complete-WtMemoPrintModal
    }
}

function Open-WtMemoPrint {
    param(
        [Parameter(Mandatory)][hashtable]$Payload,
        $Owner = $null
    )
    Show-WtMemoPrintModal -Payload $Payload -Owner $Owner
}

Export-ModuleMember -Function ConvertFrom-WtPrintPageSpec, Get-WtPrintPaperSize, Get-WtPrintMarginDip,
    Get-WtPrintSafeJobName, Get-WtPrintDestinations, Get-WtMemoPrintPreferences, Save-WtMemoPrintPreferences,
    New-WtMemoPrintFixedDocument, Close-WtMemoPrintDocument, Invoke-WtMemoPrintJob,
    Open-WtMemoPrintModal, Show-WtMemoPrintModal, Open-WtMemoPrint, Complete-WtMemoPrintModal
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\memo\MemoPrint.psm1 끝 ----

# ---- addons\memo\MemoText.psm1 ----
New-Module -Name 'WorkTool.addon.memo.MemoText' -ScriptBlock {
# 메모 편집 명령: 키 하나로 마크다운 글을 고치는 순수 함수 (WPF 없음). 편집기(TextBox)가 부른다.
# 입력 $s = @{ Text; Start; Length } = 글 전체 · 선택(문자 위치). 줄바꿈은 `r`n · `n 모두 받는다.
#   새로 넣는 줄바꿈은 글에서 쓰는 것을 따른다(`r`n이 있으면 `r`n, `n만 있으면 `n, 없으면 `r`n).
# 출력: 할 일이 없으면 $null(편집기 기본 동작). 고치면 편집 하나
#   @{ Start; Length; Insert; SelStart; SelLength } = 원래 글 [Start, Start+Length)를 Insert로 바꾸고, 바뀐 글 기준으로 선택.
#   여러 곳을 고쳐도 그것들을 덮는 범위 하나로 돌려준다(실행 취소 한 단위). Insert가 ''이고 Length가 0이면 커서만 옮긴다.
#   Suggest = 'wiki'가 있으면 [[ ]] 안이므로 메모 제목 자동 완성을 연다.
# 단축키: Ctrl+B 굵게 · Ctrl+I 기울임 · Alt+Shift+5 취소선 · Ctrl+Shift+` 코드 (Get-WtMemoWrapEdit)
#         글자 입력 ` [ ] (Get-WtMemoTypeEdit) · Enter (Get-WtMemoEnterEdit) · Tab / Shift+Tab (Get-WtMemoIndentEdit)
#         Ctrl+L 할 일 (Get-WtMemoTaskEdit) · Ctrl+K 링크 (Get-WtMemoLinkEdit) · Alt+↑/↓ 줄 옮기기 (Get-WtMemoMoveLinesEdit)
#         붙여넣기 (Get-WtMemoPasteEdit) · 탐색기에서 끌어 놓기 (Get-WtMemoDropEdit)

$ErrorActionPreference = 'Stop'

$script:mtList = [regex]'^((?:[ \t]*>[ \t]?)*)([ \t]*)([-*+]|\d{1,9}[.)])([ \t]+)(\[[ xX]\](?:[ \t]+|$))?(.*)$'
$script:mtQuote = [regex]'^((?:[ \t]*>[ \t]?)+)(.*)$'
$script:mtLead = [regex]'^((?:[ \t]*>[ \t]?)*)([ \t]*)'
$script:mtContent = [regex]'^(?:[ \t]*>[ \t]?)*[ \t]*(?:#{1,6}(?:[ \t]+|$)|(?:[-*+]|\d{1,9}[.)])[ \t]+(?:\[[ xX]\](?:[ \t]+|$))?)?'
$script:mtFence = [regex]'(?m)^[ \t]{0,3}(?:```|~~~)'
$script:mtUrl = [regex]'^(?:(?:https?|mailto|file):\S+|www\.\S+)$'
$script:mtPath = [regex]'^(?:[A-Za-z]:\\|[A-Za-z]:$|\\\\[^\\]+\\[^\\]+)'

# ---- 공통
function Get-WtMemoTextNewline([string]$Text) {
    if ($Text.Contains("`r`n")) { return "`r`n" }
    if ($Text.Contains("`n")) { return "`n" }
    "`r`n"
}

function Get-WtMemoTextLine([string]$Text, [int]$Pos) {
    $start = if ($Pos -le 0) { 0 } else { $Text.LastIndexOf([char]10, $Pos - 1) + 1 }
    $nx = $Text.IndexOf([char]10, $Pos)
    if ($nx -lt 0) { $end = $Text.Length; $next = -1 }
    else {
        $end = $nx; $next = $nx + 1
        if ($end -gt $start -and $Text[$end - 1] -eq [char]13) { $end-- }
    }
    @{ Start = $start; End = $end; Next = $next; Text = $Text.Substring($start, $end - $start) }
}

function Get-WtMemoTextPrevLine([string]$Text, $Line) {
    if ($Line.Start -le 0) { return $null }
    Get-WtMemoTextLine $Text ($Line.Start - 1)
}

function Get-WtMemoTextNextLine([string]$Text, $Line) {
    if ($Line.Next -lt 0) { return $null }
    Get-WtMemoTextLine $Text $Line.Next
}

function Get-WtMemoTextSelLines([string]$Text, [int]$Start, [int]$Length) {
    $end = $Start + $Length
    $lines = [Collections.Generic.List[object]]::new()
    $line = Get-WtMemoTextLine $Text $Start
    $lines.Add($line)
    while ($line.End -lt $end -and $line.Next -ge 0) {
        $s = $line.Next
        $nx = $Text.IndexOf([char]10, $s)
        if ($nx -lt 0) { $e = $Text.Length; $next = -1 }
        else { $e = $nx; $next = $nx + 1; if ($e -gt $s -and $Text[$e - 1] -eq [char]13) { $e-- } }
        $line = @{ Start = $s; End = $e; Next = $next; Text = $Text.Substring($s, $e - $s) }
        $lines.Add($line)
    }
    if ($Length -gt 0 -and $lines.Count -gt 1 -and $end -eq $lines[$lines.Count - 1].Start) { $lines.RemoveAt($lines.Count - 1) }
    , $lines.ToArray()
}

function Get-WtMemoTextWidth([string]$Ws) {
    $w = 0
    foreach ($c in $Ws.ToCharArray()) { if ($c -eq "`t") { $w += 4 - ($w % 4) } else { $w++ } }
    $w
}

function Get-WtMemoTextLineInfo([string]$Text) {
    $m = $script:mtList.Match($Text)
    if ($m.Success) {
        $sp = $m.Groups[4].Value
        $spW = if ($sp.Length -gt 4) { 1 } else { $sp.Length }   # 공백 5칸 이상이면 내용은 표지+1칸 (CommonMark)
        return @{
            List = $true; Blank = $false; Q = $m.Groups[1].Value; Ind = $m.Groups[2].Value; W = (Get-WtMemoTextWidth $m.Groups[2].Value)
            Mk = $m.Groups[3].Value; Sp = $sp; Cb = $m.Groups[5].Value; Body = $m.Groups[6].Value; MW = $m.Groups[3].Value.Length + $spW
        }
    }
    $m = $script:mtLead.Match($Text)
    @{
        List = $false; Q = $m.Groups[1].Value; Ind = $m.Groups[2].Value; W = (Get-WtMemoTextWidth $m.Groups[2].Value)
        Blank = ($Text.Substring($m.Length).Trim() -eq '')
    }
}

function Test-WtMemoTextInFence([string]$Text, $Line) {
    if ($script:mtFence.Match($Line.Text).Success) { return $false }
    ($script:mtFence.Matches($Text.Substring(0, $Line.Start)).Count % 2) -eq 1
}

function New-WtMemoTextResult([int]$Start, [int]$Length, [string]$Insert, [int]$SelStart, [int]$SelLength = 0) {
    @{ Start = $Start; Length = $Length; Insert = $Insert; SelStart = $SelStart; SelLength = $SelLength }
}

function Get-WtMemoTextMapPos([object[]]$Ops, [int]$P, [bool]$Right) {
    $shift = 0
    foreach ($op in $Ops) {
        if ($P -lt $op.Pos) { break }
        $end = $op.Pos + $op.Del
        if ($P -lt $end -or ($P -eq $op.Pos -and $op.Del -eq 0)) {
            return $op.Pos + $shift + $(if ($Right) { $op.Ins.Length } else { 0 })
        }
        $shift += $op.Ins.Length - $op.Del
    }
    $P + $shift
}

function New-WtMemoTextOpsEdit([string]$Text, [object[]]$Ops, [int]$SelA, [int]$SelB) {
    $Ops = @($Ops | Where-Object { $_ } | Sort-Object { $_.Pos }, { $_.Del })
    if (-not $Ops.Count) { return $null }
    $first = $Ops[0].Pos; $last = $Ops[-1].Pos + $Ops[-1].Del
    $sb = [Text.StringBuilder]::new()
    $at = $first
    foreach ($op in $Ops) {
        [void]$sb.Append($Text.Substring($at, $op.Pos - $at)).Append($op.Ins)   # Append(string, int, int)는 긴 글에서 느리다
        $at = $op.Pos + $op.Del
    }
    $a = Get-WtMemoTextMapPos $Ops $SelA $true
    $b = if ($SelB -eq $SelA) { $a } else { Get-WtMemoTextMapPos $Ops $SelB $false }
    if ($b -lt $a) { $b = $a }
    New-WtMemoTextResult $first ($last - $first) $sb.ToString() $a ($b - $a)
}

function New-WtMemoTextOp([int]$Pos, [int]$Del, [string]$Ins = '') { @{ Pos = $Pos; Del = $Del; Ins = $Ins } }

function Get-WtMemoTextRunAfter([string]$Text, [int]$I, [char]$C, [int]$Stop = -1) {
    if ($Stop -lt 0) { $Stop = $Text.Length }
    $n = 0
    while ($I + $n -lt $Stop -and $Text[$I + $n] -eq $C) { $n++ }
    $n
}

function Get-WtMemoTextRunBefore([string]$Text, [int]$I, [char]$C, [int]$Stop = 0) {
    $n = 0
    while ($I - $n - 1 -ge $Stop -and $Text[$I - $n - 1] -eq $C) { $n++ }
    $n
}

function Test-WtMemoTextRun([string]$Marker, [int]$Run) {
    if ($Run -le 0) { return $false }
    if ($Marker -eq '*' -or $Marker -eq '_') { return $Run -eq 1 -or $Run -eq 3 }
    if ($Marker -eq '**' -or $Marker -eq '__') { return $Run -eq 2 -or $Run -eq 3 }
    $Run -eq $Marker.Length
}

function Test-WtMemoTextWordChar([char]$C) {
    if ([char]::IsLetterOrDigit($C) -or $C -eq '_') { return $true }
    $cat = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($C)
    $cat -eq 'NonSpacingMark' -or $cat -eq 'SpacingCombiningMark'
}

function Get-WtMemoTextCodeFence([string]$Core) {
    if (-not $Core.Contains('`')) { return @('`', '`') }
    $max = 0
    foreach ($m in [regex]::Matches($Core, '`+')) { if ($m.Length -gt $max) { $max = $m.Length } }
    $f = '`' * ($max + 1)
    @("$f ", " $f")
}

function Get-WtMemoTextWrapState([string]$Text, [int]$A, [int]$B, [string]$Marker) {
    $len = $B - $A
    if ($Marker -eq '`') { return Get-WtMemoTextCodeState $Text $A $B }
    $m = $Marker.Length; $c = $Marker[0]
    if ($Text[$A] -ne $c -and ($A -eq 0 -or $Text[$A - 1] -ne $c)) { return @{ Wrapped = $false } }   # 빠른 길: 왼쪽에 표지 글자가 없음
    $inL =Get-WtMemoTextRunAfter $Text $A $c $B
    $inR = Get-WtMemoTextRunBefore $Text $B $c $A
    $left = $null; $right = $null
    if ((Test-WtMemoTextRun $Marker $inL) -and $inL -lt $len) { $left = @{ Pos = $A; In = $true } }
    elseif (Test-WtMemoTextRun $Marker (Get-WtMemoTextRunBefore $Text $A $c)) { $left = @{ Pos = $A - $m; In = $false } }
    if ((Test-WtMemoTextRun $Marker $inR) -and $inR -lt $len) { $right = @{ Pos = $B - $m; In = $true } }
    elseif (Test-WtMemoTextRun $Marker (Get-WtMemoTextRunAfter $Text $B $c)) { $right = @{ Pos = $B; In = $false } }
    if (-not $left -or -not $right -or ($left.In -and $right.In -and $len -le 2 * $m)) { return @{ Wrapped = $false } }
    @{
        Wrapped = $true
        Ops = @((New-WtMemoTextOp $left.Pos $m), (New-WtMemoTextOp $right.Pos $m))
        InA = $(if ($left.In) { $A + $m } else { $A }); InB = $(if ($right.In) { $B - $m } else { $B })
    }
}

function Get-WtMemoTextCodeState([string]$Text, [int]$A, [int]$B) {
    $len = $B - $A
    $inL = Get-WtMemoTextRunAfter $Text $A '`' $B
    $inR = Get-WtMemoTextRunBefore $Text $B '`' $A
    $left = $null; $right = $null
    if ($inL -gt 0 -and $inL -lt $len) { $left = @{ N = $inL; In = $true; Pad = ($A + $inL -lt $B -and $Text[$A + $inL] -eq ' ') } }
    else {
        $n = Get-WtMemoTextRunBefore $Text $A '`'
        if ($n -gt 0) { $left = @{ N = $n; In = $false; Pad = $false } }
        elseif ($A -ge 1 -and $Text[$A - 1] -eq ' ') {
            $n = Get-WtMemoTextRunBefore $Text ($A - 1) '`'
            if ($n -ge 2) { $left = @{ N = $n; In = $false; Pad = $true } }
        }
    }
    if ($inR -gt 0 -and $inR -lt $len) { $right = @{ N = $inR; In = $true; Pad = ($B - $inR - 1 -ge $A -and $Text[$B - $inR - 1] -eq ' ') } }
    else {
        $n = Get-WtMemoTextRunAfter $Text $B '`'
        if ($n -gt 0) { $right = @{ N = $n; In = $false; Pad = $false } }
        elseif ($B -lt $Text.Length -and $Text[$B] -eq ' ') {
            $n = Get-WtMemoTextRunAfter $Text ($B + 1) '`'
            if ($n -ge 2) { $right = @{ N = $n; In = $false; Pad = $true } }
        }
    }
    if (-not $left -or -not $right -or $left.N -ne $right.N -or ($left.In -and $right.In -and $len -le $inL + $inR)) { return @{ Wrapped = $false } }
    $pad = [int]($left.Pad -and $right.Pad)
    $n = $left.N
    if ($left.In) { $lOp = New-WtMemoTextOp $A ($n + $pad); $inA = $A + $n + $pad }
    elseif ($left.Pad) { $lOp = New-WtMemoTextOp ($A - 1 - $n) ($n + $pad); $inA = $A }
    else { $lOp = New-WtMemoTextOp ($A - $n) $n; $inA = $A }
    if ($right.In) { $rOp = New-WtMemoTextOp ($B - $n - $pad) ($n + $pad); $inB = $B - $n - $pad }
    elseif ($right.Pad) { $rOp = New-WtMemoTextOp ($B + 1 - $pad) ($n + $pad); $inB = $B }
    else { $rOp = New-WtMemoTextOp $B $n; $inB = $B }
    @{ Wrapped = $true; Ops = @($lOp, $rOp); InA = $inA; InB = $inB }
}

function Get-WtMemoTextWrapOps([string]$Text, [int]$A, [int]$B, [string]$Marker) {
    $pair = if ($Marker -eq '`') { Get-WtMemoTextCodeFence $Text.Substring($A, $B - $A) } else { @($Marker, $Marker) }
    @((New-WtMemoTextOp $A 0 $pair[0]), (New-WtMemoTextOp $B 0 $pair[1]))
}

function Get-WtMemoTextSegments([string]$Text, [int]$Start, [int]$Length) {
    $end = $Start + $Length
    foreach ($line in (Get-WtMemoTextSelLines $Text $Start $Length)) {
        $a = [Math]::Max($line.Start, $Start); $b = [Math]::Min($line.End, $end)
        $a = [Math]::Max($a, $line.Start + $script:mtContent.Match($line.Text).Length)
        while ($a -lt $b -and ($Text[$a] -eq ' ' -or $Text[$a] -eq "`t")) { $a++ }
        while ($b -gt $a -and ($Text[$b - 1] -eq ' ' -or $Text[$b - 1] -eq "`t")) { $b-- }
        if ($a -lt $b) { @{ A = $a; B = $b } }
    }
}

# ---- 감싸기 (굵게 · 기울임 · 취소선 · 코드)
function Get-WtMemoWrapEdit($s, [string]$Marker) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    if (-not $Marker) { return $null }
    if ($n -gt 0) {
        $segs = @(Get-WtMemoTextSegments $t $pos $n)
        if (-not $segs.Count) { return $null }
        $states = @(foreach ($g in $segs) { Get-WtMemoTextWrapState $t $g.A $g.B $Marker })
        $all = -not @($states | Where-Object { -not $_.Wrapped }).Count
        $ops = [Collections.Generic.List[object]]::new()
        $inA = $segs[0].A; $inB = $segs[-1].B
        for ($i = 0; $i -lt $segs.Count; $i++) {
            if ($all) {
                $ops.AddRange([object[]]$states[$i].Ops)
                if ($i -eq 0) { $inA = $states[$i].InA }
                if ($i -eq $segs.Count - 1) { $inB = $states[$i].InB }
            } elseif (-not $states[$i].Wrapped) {
                $ops.AddRange([object[]](Get-WtMemoTextWrapOps $t $segs[$i].A $segs[$i].B $Marker))
            }
        }
        return New-WtMemoTextOpsEdit $t $ops.ToArray() $inA $inB
    }

    $c = $Marker[0]
    $before = Get-WtMemoTextRunBefore $t $pos $c; $after = Get-WtMemoTextRunAfter $t $pos $c
    if ($Marker -eq '`') {
        if ($before -gt 0 -and $before -eq $after) { return New-WtMemoTextResult ($pos - $before) (2 * $before) '' ($pos - $before) }
    } elseif ((Test-WtMemoTextRun $Marker $before) -and (Test-WtMemoTextRun $Marker $after)) {
        $m = $Marker.Length
        return New-WtMemoTextResult ($pos - $m) (2 * $m) '' ($pos - $m)
    }
    if ($pos -gt 0 -and (Test-WtMemoTextWordChar $t[$pos - 1])) {
        $wa = $pos; $wb = $pos
        while ($wa -gt 0 -and (Test-WtMemoTextWordChar $t[$wa - 1])) { $wa-- }
        while ($wb -lt $t.Length -and (Test-WtMemoTextWordChar $t[$wb])) { $wb++ }
        $state = Get-WtMemoTextWrapState $t $wa $wb $Marker
        $ops = if ($state.Wrapped) { $state.Ops } else { Get-WtMemoTextWrapOps $t $wa $wb $Marker }
        $e = New-WtMemoTextOpsEdit $t $ops $pos $pos
        $e.SelStart = Get-WtMemoTextMapPos @($ops) $pos ($pos -lt $wb)   # 낱말 끝 커서는 닫는 표지 앞(안쪽)에
        return $e
    }
    New-WtMemoTextResult $pos 0 ($Marker + $Marker) ($pos + $Marker.Length)
}

# ---- 글자 입력 ( ` [ ] )
function Get-WtMemoTypeEdit($s, [string]$Char) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    switch -CaseSensitive ($Char) {
        '`' {
            if ($n -gt 0) {
                $sel = $t.Substring($pos, $n)
                if (-not $sel.Contains("`n")) {
                    $a = $pos; $b = $pos + $n
                    while ($a -lt $b -and $t[$a] -eq ' ') { $a++ }
                    while ($b -gt $a -and $t[$b - 1] -eq ' ') { $b-- }
                    if ($a -ge $b) { return $null }
                    return New-WtMemoTextOpsEdit $t (Get-WtMemoTextWrapOps $t $a $b '`') $a $b
                }
                $lines = Get-WtMemoTextSelLines $t $pos $n
                $first = $lines[0]; $last = $lines[-1]
                $body = $t.Substring($first.Start, $last.End - $first.Start)
                $nl = Get-WtMemoTextNewline $t
                $max = 2
                foreach ($m in [regex]::Matches($body, '(?m)^[ \t]*(`{3,})')) { if ($m.Groups[1].Length -gt $max) { $max = $m.Groups[1].Length } }
                $fence = '`' * ($max + 1)
                $ind = $null
                foreach ($l in $lines) {
                    if (-not $l.Text.Trim()) { continue }
                    $w = $script:mtLead.Match($l.Text).Groups[2].Value
                    $q = $script:mtLead.Match($l.Text).Groups[1].Value
                    $lead = $q + $w
                    if ($null -eq $ind) { $ind = $lead } else {
                        $k = 0
                        while ($k -lt $ind.Length -and $k -lt $lead.Length -and $ind[$k] -eq $lead[$k]) { $k++ }
                        $ind = $ind.Substring(0, $k)
                    }
                }
                if ($null -eq $ind) { $ind = '' }
                $open = "$ind$fence$nl"
                return New-WtMemoTextResult $first.Start $body.Length "$open$body$nl$ind$fence" ($first.Start + $open.Length) $body.Length
            }
            if ($pos -lt $t.Length -and $t[$pos] -eq '`') { return New-WtMemoTextResult $pos 0 '' ($pos + 1) }
            if ($pos -ge 2 -and $t[$pos - 1] -eq '`' -and $t[$pos - 2] -eq '`') {
                $line = Get-WtMemoTextLine $t $pos
                $head = $t.Substring($line.Start, $pos - $line.Start) + '`'
                if ($head -match '^[ \t]{0,3}```$' -and -not $t.Substring($pos, $line.End - $pos).Trim()) {
                    $above = $script:mtFence.Matches($t.Substring(0, $line.Start)).Count
                    $below = if ($line.Next -ge 0) { $script:mtFence.Matches($t.Substring($line.Next)).Count } else { 0 }
                    if (-not ($above % 2) -and -not ($below % 2)) {
                        $ind = [regex]::Match($line.Text, '^[ \t]*').Value
                        return New-WtMemoTextResult $pos ($line.End - $pos) ('`' + (Get-WtMemoTextNewline $t) + $ind + '```') ($pos + 1)
                    }
                }
                return New-WtMemoTextResult $pos 0 '`' ($pos + 1)
            }
            return New-WtMemoTextResult $pos 0 '``' ($pos + 1)
        }
        '[' {
            if ($n -gt 0 -or $pos -lt 1 -or $t[$pos - 1] -ne '[') { return $null }
            if ($pos -ge 2 -and $t[$pos - 2] -eq '[') { return $null }
            if ($pos -lt $t.Length -and $t[$pos] -eq ']') { return $null }
            $e = New-WtMemoTextResult $pos 0 '[]]' ($pos + 1)
            $e.Suggest = 'wiki'
            return $e
        }
        ' ' {
            if ($n -gt 0) { return $null }
            $line = Get-WtMemoTextLine $t $pos
            $info = Get-WtMemoTextLineInfo $line.Text
            if (-not $info.List) { return $null }
            $cs = $line.Text.Length - $info.Body.Length
            $col = $pos - $line.Start
            if ($col -le $cs -or $line.Text.Substring($col).Trim()) { return $null }
            $typed = $line.Text.Substring($cs, $col - $cs)
            if ($info.W -gt 0 -and -not $info.Cb -and $info.Mk -match '^\d' -and $typed -match '^[-*+]$' -and
                -not (Test-WtMemoTextInFence $t $line)) {
                $from = $line.Start + $info.Q.Length + $info.Ind.Length
                return New-WtMemoTextResult $from ($pos - $from) "$typed " ($from + 2)
            }
            $kind = if ($info.Mk -match '^\d') { '^\d{1,9}' + [regex]::Escape($info.Mk.Substring($info.Mk.Length - 1)) + '$' } else { '^[-*+]$' }
            if ($typed -notmatch $kind -and -not ($info.Cb -and $typed -match '^\[[ xX]\]$')) { return $null }
            return New-WtMemoTextResult ($line.Start + $cs) $typed.Length '' ($line.Start + $cs)
        }
        ']' {
            if ($n -gt 0 -or $pos -ge $t.Length -or $t[$pos] -ne ']') { return $null }
            $line = Get-WtMemoTextLine $t $pos
            $head = $t.Substring($line.Start, $pos - $line.Start)
            $k = $head.LastIndexOf('[[')
            if ($k -lt 0 -or $head.IndexOf(']]', $k) -ge 0) { return $null }
            return New-WtMemoTextResult $pos 0 '' ($pos + 1)
        }
    }
    $null
}

function Get-WtMemoBackspaceEdit($s) {
    $pos = [int]$s.Start; $t = [string]$s.Text
    if ($s.Length -or $pos -lt 1 -or $pos -ge $t.Length -or $t.Substring($pos - 1, 2) -cne '``') { return $null }
    New-WtMemoTextResult ($pos - 1) 2 '' ($pos - 1)
}

# ---- Enter
function Get-WtMemoTextNextMarker([string]$Mk) {
    if ($Mk -match '^(\d+)([.)])$') { return "$([int64]$Matches[1] + 1)$($Matches[2])" }
    $Mk
}

function Get-WtMemoEnterEdit($s) {
    $t = [string]$s.Text; $pos = [int]$s.Start
    if ([int]$s.Length -gt 0) { return $null }
    $line = Get-WtMemoTextLine $t $pos
    $col = $pos - $line.Start
    $nl = Get-WtMemoTextNewline $t
    $gap = 0
    while ($pos + $gap -lt $line.End -and ($t[$pos + $gap] -eq ' ' -or $t[$pos + $gap] -eq "`t")) { $gap++ }

    if (Test-WtMemoTextInFence $t $line) {
        $ws = [regex]::Match($line.Text, '^[ \t]*').Value
        if ($ws.Length -gt $col) { $ws = $ws.Substring(0, $col) }
        return New-WtMemoTextResult $pos 0 "$nl$ws" ($pos + $nl.Length + $ws.Length)
    }

    $info = Get-WtMemoTextLineInfo $line.Text
    if ($info.List) {
        $cs = $line.Text.Length - $info.Body.Length
        if ($col -lt $cs) { return $null }
        if ($info.Body.Trim()) {
            $ins = $nl + $info.Q + $info.Ind + (Get-WtMemoTextNextMarker $info.Mk) + $info.Sp + $(if ($info.Cb) { '[ ] ' } else { '' })
            return New-WtMemoTextResult $pos $gap $ins ($pos + $ins.Length)
        }
        $from = $line.Start + $info.Q.Length
        if (-not $info.Ind) {
            $prev = Get-WtMemoTextPrevLine $t $line
            if ($prev -and $prev.Text.StartsWith($info.Q, [StringComparison]::Ordinal) -and $prev.Text.Substring($info.Q.Length).Trim()) {
                $ins = $nl + $info.Q
                return New-WtMemoTextResult $from ($line.End - $from) $ins ($from + $ins.Length)
            }
            return New-WtMemoTextResult $from ($line.End - $from) '' $from
        }
        $ind = ' ' * [Math]::Max(0, $info.W - 4); $mk = $info.Mk; $sp = $info.Sp
        $p = Get-WtMemoTextPrevLine $t $line
        while ($p) {
            $pi = Get-WtMemoTextLineInfo $p.Text
            if (-not $pi.Blank -and $pi.W -lt $info.W) {
                if ($pi.List) {
                    $ind = $pi.Ind; $sp = $pi.Sp
                    $mk = if ($pi.Mk -match '^\d') { Get-WtMemoTextNextMarker $pi.Mk } else { $pi.Mk }
                }
                break
            }
            $p = Get-WtMemoTextPrevLine $t $p
        }
        $new = $ind + $mk + $sp + $(if ($info.Cb) { '[ ] ' } else { '' })
        return New-WtMemoTextResult $from ($line.End - $from) $new ($from + $new.Length)
    }

    $m = $script:mtQuote.Match($line.Text)
    if ($m.Success) {
        $q = $m.Groups[1].Value
        if ($col -lt $q.Length) { return $null }
        if ($m.Groups[2].Value.Trim()) { return New-WtMemoTextResult $pos $gap "$nl$q" ($pos + $nl.Length + $q.Length) }
        $prev = Get-WtMemoTextPrevLine $t $line
        $pm = if ($prev) { $script:mtQuote.Match($prev.Text) } else { $null }
        if ($pm -and $pm.Success -and $pm.Groups[2].Value.Trim()) { return New-WtMemoTextResult $line.Start $line.Text.Length $nl ($line.Start + $nl.Length) }
        return New-WtMemoTextResult $line.Start $line.Text.Length '' $line.Start
    }
    $null
}

# ---- Tab / Shift+Tab
function Get-WtMemoTextIndentOp($Line, $Info, [int]$Delta) {
    $at = $Line.Start + $Info.Q.Length
    if ($Delta -gt 0) {
        if ($Info.Ind.Contains("`t")) { return New-WtMemoTextOp $at $Info.Ind.Length (' ' * ($Info.W + $Delta)) }
        return New-WtMemoTextOp $at 0 (' ' * $Delta)
    }
    $d = [Math]::Min(-$Delta, $Info.W)
    if ($d -le 0) { return $null }
    if ($Info.Ind.Contains("`t")) { return New-WtMemoTextOp $at $Info.Ind.Length (' ' * ($Info.W - $d)) }
    New-WtMemoTextOp $at $d
}

function Get-WtMemoIndentEdit($s, [switch]$Outdent) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    $lines = Get-WtMemoTextSelLines $t $pos $n
    $group = $lines
    $head = $null; $headLine = $null
    foreach ($l in $lines) { $i = Get-WtMemoTextLineInfo $l.Text; if (-not $i.Blank) { $head = $i; $headLine = $l; break } }
    if (-not $head) { return $null }
    $isList = $head.List -and -not (Test-WtMemoTextInFence $t $headLine)

    if ($lines.Count -eq 1) {
        if ($isList) {
            if ($Outdent -and $head.W -eq 0) { return $null }
            $list = [Collections.Generic.List[object]]::new(); $list.Add($headLine)
            $nx = Get-WtMemoTextNextLine $t $headLine
            while ($nx) {
                $ni = Get-WtMemoTextLineInfo $nx.Text
                if ($ni.Blank -or $ni.W -le $head.W) { break }
                $list.Add($nx); $nx = Get-WtMemoTextNextLine $t $nx
            }
            $group = $list.ToArray()
        } else {
            if (-not $Outdent -and $n -eq 0) { return $null }
            if ($Outdent -and $head.W -eq 0) { return $null }
        }
    }

    $parent = $null
    if ($isList) {
        $p = Get-WtMemoTextPrevLine $t $headLine
        if (-not $Outdent) {
            $delta = 0
            while ($p) {
                $pi = Get-WtMemoTextLineInfo $p.Text
                if (-not $pi.Blank -and $pi.W -le $head.W) {
                    if ($pi.W -eq $head.W -and $pi.List) { $delta = $pi.MW }
                    break
                }
                $p = Get-WtMemoTextPrevLine $t $p
            }
            if ($delta -le 0) { return $null }
        } else {
            $to = [Math]::Max(0, $head.W - 4)
            while ($p) {
                $pi = Get-WtMemoTextLineInfo $p.Text
                if (-not $pi.Blank -and $pi.W -lt $head.W) {
                    if ($pi.List -and $pi.Q -ceq $head.Q) { $to = $pi.W; $parent = $pi }
                    break
                }
                $p = Get-WtMemoTextPrevLine $t $p
            }
            $delta = - ($head.W - $to)
            if ($delta -eq 0) { $delta = -4 }
        }
    } else {
        $delta = if ($Outdent) { -4 } else { 4 }
    }

    $renumber = $null
    if ($isList -and -not $Outdent -and $head.Mk -match '^\d+[.)]$') {
        $next = [int64]1
        $q = Get-WtMemoTextPrevLine $t $headLine
        while ($q) {
            $qi = Get-WtMemoTextLineInfo $q.Text
            if (-not $qi.Blank) {
                if ($qi.W -le $head.W) { break }
                if ($qi.List -and $qi.W -eq $head.W + $delta) {
                    if ($qi.Mk -match '^(\d+)[.)]$') { $next = [int64]$Matches[1] + 1 }
                    break
                }
            }
            $q = Get-WtMemoTextPrevLine $t $q
        }
        $renumber = @{ W = $head.W; Next = $next }
    } elseif ($parent -and $parent.Mk -match '^(\d+)([.)])$' -and ($head.Mk -match '^\d' -or -not $head.Body.Trim())) {
        $renumber = @{ W = $head.W; Next = [int64]$parent.Mk.Substring(0, $parent.Mk.Length - 1) + 1
            Suffix = $parent.Mk.Substring($parent.Mk.Length - 1) }
    }

    $childDelta = $delta
    $ops = @(foreach ($l in $group) {
            $i = Get-WtMemoTextLineInfo $l.Text
            if ($i.Blank) { continue }
            if ($i.W -le $head.W) { $childDelta = $delta }
            if ($renumber -and $i.List -and $i.W -eq $renumber.W -and $i.Q -ceq $head.Q -and
                ($i.Mk -match '^\d+[.)]$' -or ($Outdent -and -not $i.Body.Trim()))) {
                $suffix = if ($renumber.Suffix) { $renumber.Suffix } else { $i.Mk.Substring($i.Mk.Length - 1) }
                $mk = "$($renumber.Next)$suffix"
                $renumber.Next++
                $childDelta += $mk.Length - $i.Mk.Length
                if ($mk -cne $i.Mk) { New-WtMemoTextOp ($l.Start + $i.Q.Length + $i.Ind.Length) $i.Mk.Length $mk }
            }
            Get-WtMemoTextIndentOp $l $i $(if ($i.W -gt $head.W) { $childDelta } else { $delta })
        })
    if (-not $ops.Count) { return $null }
    New-WtMemoTextOpsEdit $t $ops $pos ($pos + $n)
}

# ---- 목록 항목 글 맨 앞에서 Backspace
function Get-WtMemoItemBackspaceEdit($s) {
    $t = [string]$s.Text; $pos = [int]$s.Start
    if ([int]$s.Length -gt 0) { return $null }
    $line = Get-WtMemoTextLine $t $pos
    $info = Get-WtMemoTextLineInfo $line.Text
    if (-not $info.List -or (Test-WtMemoTextInFence $t $line)) { return $null }
    $cs = $line.Text.Length - $info.Body.Length
    if ($pos - $line.Start -ne $cs) { return $null }
    if ($info.W -gt 0) { return Get-WtMemoIndentEdit $s -Outdent }
    $from = $line.Start + $info.Q.Length
    $prev = Get-WtMemoTextPrevLine $t $line
    if ($prev -and $prev.Text.StartsWith($info.Q, [StringComparison]::Ordinal) -and $prev.Text.Substring($info.Q.Length).Trim()) {
        $ins = (Get-WtMemoTextNewline $t) + $info.Q
        return New-WtMemoTextResult $from ($line.Start + $cs - $from) $ins ($from + $ins.Length)
    }
    New-WtMemoTextResult $from ($line.Start + $cs - $from) '' $from
}

# ---- Ctrl+L 할 일
function Get-WtMemoTaskEdit($s) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    $ops = @(foreach ($l in (Get-WtMemoTextSelLines $t $pos $n)) {
            $m = $script:mtList.Match($l.Text)
            if ($m.Success) {
                $at = $l.Start + $m.Groups[1].Length + $m.Groups[2].Length + $m.Groups[3].Length + $m.Groups[4].Length
                if ($m.Groups[5].Success) {
                    $mark = if ($t[$at + 1] -eq ' ') { 'x' } else { ' ' }
                    New-WtMemoTextOp ($at + 1) 1 $mark
                } else { New-WtMemoTextOp $at 0 '[ ] ' }
            } else {
                New-WtMemoTextOp ($l.Start + $script:mtLead.Match($l.Text).Length) 0 '- [ ] '
            }
        })
    New-WtMemoTextOpsEdit $t $ops $pos ($pos + $n)
}

# ---- Ctrl+K 링크
function Test-WtMemoTextUrl([string]$Text) { $script:mtUrl.IsMatch($Text.Trim()) }

function Get-WtMemoLinkEdit($s) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    $sel = $t.Substring($pos, $n)
    if ($sel.Contains("`n") -or $sel.Contains("`r")) { return $null }
    if (-not $n) { return New-WtMemoTextResult $pos 0 '[]()' ($pos + 1) }
    if (Test-WtMemoTextUrl $sel) { return New-WtMemoTextResult $pos $n "[]($sel)" ($pos + 1) }
    New-WtMemoTextResult $pos $n "[$sel]()" ($pos + $n + 3)
}

# ---- Alt+↑/↓ 줄 옮기기
function Get-WtMemoMoveLinesEdit($s, [switch]$Up) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    $block = Get-WtMemoTextSelLines $t $pos $n
    if ($Up) {
        $nb = Get-WtMemoTextPrevLine $t $block[0]
        if (-not $nb) { return $null }
        $old = @($nb) + $block
        $order = @(1..$block.Count) + 0
    } else {
        $nb = Get-WtMemoTextNextLine $t $block[-1]
        if (-not $nb) { return $null }
        $old = $block + @($nb)
        $order = @($block.Count) + @(0..($block.Count - 1))
    }
    $k = $old.Count
    $breaks = @(for ($i = 0; $i -lt $k - 1; $i++) { $t.Substring($old[$i].End, $old[$i].Next - $old[$i].End) })
    $regionStart = $old[0].Start; $regionEnd = $old[-1].End
    $newIndex = @{}
    $sb = [Text.StringBuilder]::new()
    $starts = @()
    for ($j = 0; $j -lt $k; $j++) {
        $newIndex[$order[$j]] = $j
        $starts += $regionStart + $sb.Length
        [void]$sb.Append($old[$order[$j]].Text)
        if ($j -lt $k - 1) { [void]$sb.Append($breaks[$j]) }
    }
    $blockIdx = @(for ($i = 0; $i -lt $block.Count; $i++) { if ($Up) { $i + 1 } else { $i } })
    $after = { param($j) if ($j -lt $k - 1) { $starts[$j + 1] } else { $old[-1].Next } }
    $map = {
        param($p)
        foreach ($i in $blockIdx) {
            if ($p -ge $old[$i].Start -and $p -le $old[$i].End) { return $starts[$newIndex[$i]] + ($p - $old[$i].Start) }
        }
        & $after $newIndex[$blockIdx[-1]]
    }
    $a = & $map $pos
    $b = if ($n) { & $map ($pos + $n) } else { $a }
    New-WtMemoTextResult $regionStart ($regionEnd - $regionStart) $sb.ToString() $a ($b - $a)
}

# ---- 붙여넣기 · 끌어 놓기
function ConvertTo-WtMemoPathLink([string]$Path, [string]$Label = '') {
    $p = $Path.Trim().Trim('"').Trim()
    $target = $p.Replace('\', '/')
    if ($target -match '^[A-Za-z]:$') { $target += '/' }
    while ($target.Length -gt 1 -and $target.EndsWith('/') -and $target -notmatch '^[A-Za-z]:/$') { $target = $target.Substring(0, $target.Length - 1) }
    if (-not $Label) {
        $parts = @($target.Split('/') | Where-Object { $_ })
        $Label = if ($target -match '^[A-Za-z]:/$') { $target.Substring(0, 2) } elseif ($parts.Count) { $parts[-1] } else { $p }
    }
    $Label = [regex]::Replace($Label, '([\\\[\]`])', '\$1')
    $target = [regex]::Replace($target, '%(?=[0-9A-Fa-f]{2})', '%25')
    "[$Label](<$target>)"
}

function Get-WtMemoPasteEdit($s, [string]$Clip) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    if (-not $Clip -or -not $Clip.Trim()) { return $null }
    $sel = $t.Substring($pos, $n)
    $oneLine = $n -gt 0 -and $sel.Trim() -and -not $sel.Contains("`n") -and -not $sel.Contains("`r")
    if ($oneLine -and (Test-WtMemoTextUrl $Clip) -and -not (Test-WtMemoTextUrl $sel)) {
        $ins = "[$sel]($($Clip.Trim()))"
        return New-WtMemoTextResult $pos $n $ins ($pos + $ins.Length)
    }
    $paths = @($Clip -split "`r?`n" | ForEach-Object { $_.Trim().Trim('"').Trim() } | Where-Object { $_ })
    if (-not $paths.Count -or @($paths | Where-Object { -not $script:mtPath.IsMatch($_) }).Count) { return $null }
    $label = if ($paths.Count -eq 1 -and $oneLine) { $sel.Trim() } else { '' }
    $ins = (@($paths | ForEach-Object { ConvertTo-WtMemoPathLink $_ $label }) -join (Get-WtMemoTextNewline $t))
    New-WtMemoTextResult $pos $n $ins ($pos + $ins.Length)
}

function Get-WtMemoDropEdit($s, [string[]]$Paths) {
    $t = [string]$s.Text; $pos = [int]$s.Start; $n = [int]$s.Length
    $list = @($Paths | Where-Object { $_ -and $_.Trim() })
    if (-not $list.Count) { return $null }
    $nl = Get-WtMemoTextNewline $t
    $ins = (@($list | ForEach-Object { ConvertTo-WtMemoPathLink $_ }) -join $nl)
    if ($list.Count -gt 1 -and $pos -gt (Get-WtMemoTextLine $t $pos).Start) { $ins = $nl + $ins }
    New-WtMemoTextResult $pos $n $ins ($pos + $ins.Length)
}
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\memo\MemoText.psm1 끝 ----

Export-ModuleMember -Function @()
