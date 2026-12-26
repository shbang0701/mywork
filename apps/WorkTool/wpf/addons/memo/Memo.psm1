# @wt-addon {"id":"memo","needs":["markdown"],"title":"메모","icon":59147,"group":"작업","order":40,"quickCapture":true,"captureName":"빠른 메모","captureKey":"Ctrl + Alt + M","related":{"name":"메모","templates":[{"id":"blank","name":"빈 메모"},{"id":"call","name":"통화 메모"}]},"hooks":["ShortcutExists","ShortcutTitle","SettingRows","ImportLegacy"],"styles":["Editor"]}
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
function Get-WtMemoSorted([object[]]$Items) { (Get-WtMemoUpdatedOrder $Items) }

# 메모의 수정일 글(목록 · 편집기 · 찾기 · 메모 고르기 · 빠른 메모가 같이 쓴다). 모양은 코어 Format-WtDate가 정한다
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

# 태그가 없으면 모델을 만들지 않는다. HTML 문자 참조로도 #이 생길 수 있다.
function Get-WtMemoTagModel([string]$Body) {
    if ($Body.Contains('#') -or $Body.Contains('&')) { ConvertTo-WtMarkdownModel $Body }
}

# 본문의 #태그 (중복 없이, 처음 나온 순서)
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

# 메모 하나의 제목 · 본문을 바꾼다. 제목이 비면 저장 시각을 제목으로 쓴다 (예전 WorkTool과 같음).
# 본문도 비었으면 시각을 채우지 않고 빈 메모로 둔다: 빈 메모는 닫힐 때 지운다(Remove-WtMemoIfEmpty)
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

# 칸의 지금 탭에 편집기 커서 · 스크롤을 기억해 둔다 (탭을 바꾸기 전)
function Save-WtMemoPaneState($Pane) {
    if ($Pane.Current -and (Get-WtMemoById $Pane.Current.Id)) { $Pane.Current.State = @(Get-WtMemoEditorState $Pane.Editor)[-1] }
}

# 열린 탭 · 칸 · 지금 탭 · 나눔 비율을 설정에 남긴다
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

# 저장 상태 표시 (칸마다): saved · dirty · writing · error · ''(숨김)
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

# 태그 · 수정일 · 폴더 경로 배지. 칸이 좁으면 …로 줄이고, 생성일은 툴팁에 둔다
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

# 칸 폭에 맞춰 글 좌우 여백을 정한다. 글은 가운데 최대 680, 좁으면 44, 두 칸으로 아주 좁으면 20
function Update-WtMemoPaneSide($Pane, [double]$Width) {
    $side = if ($Width -lt 480) { 20 } else { [Math]::Floor([Math]::Max(44, ($Width - 680) / 2)) }
    $Pane.Head.Margin = [Windows.Thickness]::new($side, 16, $side, 8)
    $null = Set-WtMemoEditorSide $Pane.Editor $side
}

# ---- 탭 줄
# 본문 탭과 빠른 메모는 같은 제목·닫기 틀을 쓴다. 닫기 기호는 공통 템플릿이 그린다.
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
    # 우클릭 메뉴: 닫기 · 다른 탭 닫기 · 오른쪽에 나눠 열기(나눴으면 다른 칸으로 옮기기)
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
        # 제목이 상한보다 긴 탭은 모두 상한 폭(말줄임), 나머지는 글자 폭대로 둔다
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
        $x = $t.Button.TransformToAncestor($Pane.Strip).Transform([Windows.Point]::new(0, 0)).X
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
    $b = [Windows.Controls.Button]::new()
    Set-WtStyle $b $(if ($Step -lt 0) { 'Memo.TabScroll' } else { 'Memo.TabScroll.End' })
    $b.Content = [string][char]$(if ($Step -lt 0) { 0xE76B } else { 0xE76C })
    $b.Tag = @{ Pane = $Pane; Step = $Step }
    $b.Visibility = 'Collapsed'
    [Windows.Automation.AutomationProperties]::SetName($b, $(if ($Step -lt 0) { '왼쪽 탭 보기' } else { '오른쪽 탭 보기' }))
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

# ---- 칸 만들기 · 나누기
function New-WtMemoPane {
    $pane = @{ Tabs = [Collections.Generic.List[hashtable]]::new(); Current = $null; Dirty = $false; Loading = $false }
    $card = [Windows.Controls.Border]::new()
    Set-WtStyle $card 'Memo.Pane'
    $card.Tag = $pane
    $card.Add_PreviewMouseDown({ param($s, $e) Set-WtMemoActivePane $s.Tag })
    $card.Add_GotKeyboardFocus({ param($s, $e) Set-WtMemoActivePane $s.Tag })
    # 셸은 화면을 붙이기 전에 새로 고친다. 그때 다시 만든 탭은 모양을 못 받아 폭을 못 재므로, 붙은 뒤 탭 줄을 다시 맞춘다
    $card.Add_Loaded({ param($s, $e) Update-WtMemoTabFit $s.Tag })
    $dock = [Windows.Controls.DockPanel]::new()

    # 탭 줄: ‹ · 탭(넘치면 가로 스크롤, 마우스 휠로도) · › · 보기 · More. 폭 맞추기는 Update-WtMemoTabFit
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
    # 탭을 열고 닫거나 제목 · 글자 크기 설정이 바뀌어 탭 줄 크기가 바뀌면 다시 맞춘다 (모양을 받은 뒤라 글자 폭을 잴 수 있다)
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

    # 아래: 실행 취소 자리. 지운 뒤에만 보인다
    $undoHost = [Windows.Controls.ContentControl]::new()
    $undoHost.Focusable = $false
    $undoHost.Margin = [Windows.Thickness]::new(20, 8, 20, 8)
    [Windows.Controls.DockPanel]::SetDock($undoHost, 'Bottom')
    [void]$dock.Children.Add($undoHost)

    # 머리: 폴더 경로 배지 · 제목(편집이면 입력칸, 읽기면 글자) · 태그 · 수정일 · 저장 상태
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
    # 제목에서 Enter · Tab은 본문 첫 줄로 간다. 포커스가 나가며 제목을 저장한다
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

    # 본문: 편집기 + 탭이 없을 때 안내. 머리와 함께 칸 폭을 따라 여백을 맞춘다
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

# 칸을 하나 더한다 (오른쪽). 더한 칸은 $script:panes의 마지막
function Add-WtMemoPane {
    $pane = @(New-WtMemoPane | Where-Object { $_ -is [hashtable] })[-1]
    $script:panes.Add($pane)
    [void]$script:ui.PaneGrid.Children.Add($pane.Root)
    $null = Update-WtMemoSplit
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

# 다른 칸. 나누지 않았으면 -Create일 때 오른쪽 칸을 만든다
function Get-WtMemoOtherPane($Pane, [switch]$Create) {
    if ($script:panes.Count -lt 2) {
        if (-not $Create) { return $null }
        Add-WtMemoPane
        return Get-WtMemoLastPane
    }
    if ([object]::ReferenceEquals($script:panes[0], $Pane)) { $script:panes[1] } else { $script:panes[0] }
}

# ---- 탭 열기 · 닫기 · 옮기기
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
    # 같은 탭에서 다른 메모를 열면 앞 메모는 닫힌 것이다. 빈 메모면 지운다(목록 고르기 중일 수 있어 목록은 그 뒤에 다시 그린다)
    if ($replaced -and $replaced -cne $Id -and (Remove-WtMemoIfEmpty $replaced)) { Request-WtMemoListUpdate }
    $true
}

# 제목 · 본문이 모두 비었는가(공백 · 빈 줄만 있는 것도 빈 것). 이런 메모는 닫힐 때 지운다(11-22 사용자 결정)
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

# 고친 칸을 모두 바로 저장한다. 자동 저장은 같은 타이머가 한 번 더 돌 때 해석과 화면 갱신을 한다.
# 그 전에 다시 치면 마지막 글로 한 번만, 탭을 옮기거나 끝낼 때는 그 자리에서 마친다.
# 쓰는 중이거나 쓰지 못해도 저장 통로가 이 내용을 가지고 있으므로 $true다 (표시: 「저장하는 중」 → 「저장됨」, 또는 「저장하지 못했습니다」).
# -Retry(Ctrl+S): 고친 칸이 없어도, 늦게 실패해 앱이 가지고 있는 메모 내용이 있으면 다시 써 본다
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
    # 같은 메모를 두 칸에서 고쳤으면 포커스가 있는 칸의 글을 마지막에 써서 그 글이 남게 한다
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
        # 편집은 추가 · 삭제가 없다. 원자료에서 고친 자리만 바꾸고 저장 통로에는 별도 사본을 준다.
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
    # 맨 위 메모의 본문만 이어 쓰면 순서 · 폴더 묶음 · 제목 색인이 그대로다. 그 줄만 새로 놓는다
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
    # 같은 메모를 연 다른 칸은 글을 다시 불러온다 (그 칸은 포커스가 없어 고치는 중이 아님)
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

# 새 메모를 만들어 연다. -Edit: 새 메모 버튼 · Ctrl+N (읽기 모드면 편집으로 바꾸고 제목칸으로)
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

# ---- 링크 · 빠른 이동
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

# ---- 목록
function New-WtMemoListItem($Memo) {
    (New-WtMemoViewRows -Items @($Memo) -Getters $script:rowGetters -Cache $script:rowCache)[0]
}

# 목록 선택은 포커스가 있는 칸의 지금 탭 메모(또는 트리에서 선택한 폴더)를 따라간다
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

# 목록에서 메모 하나를 고른다(클릭과 같음: 지금 탭에서 연다). 조건에 걸러져 안 보이면 조건을 지운다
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
        $script:indexTimer = [Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::Background)
        $script:indexTimer.Interval = [TimeSpan]::Zero
        $script:indexTimer.Tag = (Get-WtUiWorkBudget).Items
        # 간격이 0이라 실패한 채 돌면 화면 스레드를 계속 깨운다. 실패하면 멈추고, 찾을 때 Get-WtMemoIndex가 다시 만든다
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

# 받는 연결 수와 연결 조건에 쓰는 해석. 메모마다 마크다운을 읽으므로 화면이 쉴 때만 조금씩 한다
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

# 찾을 때는 남은 색인을 바로 끝낸다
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

# 최근 열기 보기 · 정렬에 쓴다. 열람 기록은 화면이 한가할 때 남긴다 (수정일은 바꾸지 않는다)
function Add-WtMemoOpened([string]$Id) {
    $now = [datetime]::UtcNow
    if ($script:openedAt.ContainsKey($Id) -and ($now - $script:openedAt[$Id]).TotalSeconds -lt 60) { return }
    $script:openedAt[$Id] = $now
    $script:openedPending = $Id
    $target = $script:ui.List
    if (-not $target) { return }
    [void]$target.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, [Action] {
            try {
                # 메모를 쓰지 못하는 동안에는 열람 기록을 더하지 않는다. 다음에 열 때 남는다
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

# Enter: 검색창의 조건(#태그 · folder: · updated: 등)을 칩으로 옮긴다. 낱말과 괄호 묶음 밖의 것은 그대로 둔다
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

# 메모 하나를 정리하는 메뉴: 고정(목록 위 · 홈) ─ 인쇄 ─ 정리(보관 · 폴더) ─ 삭제. 칸의 ⋯ 단추와 목록 우클릭이 같이 쓴다.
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

# 목록 우클릭: 열기 묶음 + 정리 메뉴(Set-WtMemoActionItems)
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
    # 정리의 id는 ordinal이다. 화면 열기의 대소문자 무시 조회로 바꾸면 A/a 중 다른 행을 덮을 수 있다.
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
        # 찾기 결과는 앞 $script:listPage줄만 들고 있다. 스크롤로 더 만든 뒤 다시 그릴 때는 그만큼 새로 만든다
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

# 앞/뒤 한 페이지의 짧은 수정일만 완성한다. 본문 요약은 툴팁을 열 때 getter가 한 번 만든다.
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

# 보기 조건이 같으면 달라진 줄만 빼고 넣고 옮긴다. 조건이 바뀌었거나 줄 수가 많이 다르면 통째로 바꾼다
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
            # 폴더 줄은 매번 새로 만들어진다. 보이는 값이 같으면 그대로 둔다
            if ($row.RowKind -cne 'folder' -or ($list[$i].PSObject.Properties.Value -join '|') -cne ($row.PSObject.Properties.Value -join '|')) { $list[$i] = $row }
        }
    } finally { $script:listUpdating = $false }
}

# 목록을 다시 그린다. 열린 메모는 다시 채우지 않는다 (편집 중 글자 위치 유지). 편집 중인 메모가 조건에서 빠져도 편집기는 그대로 둔다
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
    $take = [Math]::Max($script:listPage, $(if ($script:listRows -and -not ($script:listRows.Count -and $script:listRows[0].PSObject.Properties['RowKind'] -and $script:listRows[0].RowKind -ceq 'folder')) { $script:listRows.Count } else { 0 }))
    $rows = @(Get-WtMemoListPage $result 0 $take)
    Sync-WtMemoRows $rows
    $script:ui.ListEmpty.Visibility = if ($result.Count) { 'Collapsed' } elseif (Test-WtMemoFiltered) { 'Visible' } else { 'Collapsed' }
    Sync-WtMemoListSelection
}

# 스크롤이 끝에 가까워지면 다음 줄을 만든다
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
# 메모 화면의 단축키. 처리했으면 $true. 편집기 단축키(Ctrl+B · I · K · L · F, Alt+↑↓ 등)와 겹치지 않는다
function Invoke-WtMemoKey([Windows.Input.Key]$Key, [Windows.Input.ModifierKeys]$Mods) {
    $ctrl = ($Mods -band [Windows.Input.ModifierKeys]::Control) -ne 0
    $shift = ($Mods -band [Windows.Input.ModifierKeys]::Shift) -ne 0
    $alt = ($Mods -band [Windows.Input.ModifierKeys]::Alt) -ne 0
    # 같은 값에 이름이 여럿인 키(Enter = Return, \ = Oem5 = OemPipe …)는 이름 하나로 맞춘다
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

# 메모 화면이 떠 있는데 키보드 포커스가 화면 밖(왼쪽 메뉴 · 제목 줄 · 창 자체)에 있을 때 셸이 넘기는 키 (등록 -PageKey).
# 메뉴로 메모를 연 직후 · 창을 다시 켜며 포커스를 되돌리지 못했을 때도 메모 단축키와 찾기 막대 Esc가 먹게 한다(11-22 실사용 5)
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
# 삭제 알림은 오른쪽의 단추와 접미사를 먼저 배치해 제목만 줄인다.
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

# 빠른 이동과 빠른 메모의 검색창은 같은 배치와 선택 경로를 쓴다.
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

    # 왼쪽: 검색 줄 → 조건 칩 → 보기 고르기 → 목록
    if (-not $script:searchTimer) {
        # 입력이 멈춘 뒤에 찾는다. 마지막 글만 찾으므로 빠르게 쳐도 입력이 멈칫하지 않는다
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
    # 툴팁 이벤트는 Direct이므로 가상화로 만든 행 자신에게 연결한다. 표시 내용은 아직 만들지 않는다.
    $rowStyle.Setters.Add([Windows.EventSetter]::new([Windows.Controls.ToolTipService]::ToolTipOpeningEvent,
        [Windows.Controls.ToolTipEventHandler]{ param($s, $e) Open-WtMemoRowToolTip $s }))
    $rowStyle.Setters.Add([Windows.EventSetter]::new([Windows.Controls.ToolTipService]::ToolTipClosingEvent,
        [Windows.Controls.ToolTipEventHandler]{ param($s, $e) $s.ToolTip = '' }))
    $list.ItemContainerStyle = $rowStyle
    $list.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler] {
            param($s, $e)
            if ($e.ExtentHeight -gt 0 -and $e.VerticalOffset + $e.ViewportHeight -ge $e.ExtentHeight - 8) { Add-WtMemoListPage }
        })
    # 클릭 · 방향키: 폴더면 활성 폴더 선택, 메모면 지금 탭에서 연다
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
    # Ctrl+클릭 · 가운데 클릭: 새 탭. 우클릭: 대상 줄을 먼저 고르고 메뉴를 연다. 왼쪽 클릭: 드래그 시작 기록 · 폴더 토글 준비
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

    # 오른쪽: 칸 1~2개 + 사이 경계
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

    # 오른쪽: 목차. 제목을 누르면 그 자리로 간다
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

    # 빠른 이동 밖을 누르면 닫는다
    $page.Root.Add_PreviewMouseDown({ if ($script:quickOpen -and -not $script:ui.Quick.Host.IsMouseOver) { Close-WtMemoQuick } })
    # 메모 화면 안 단축키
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
        # if 결과로 받으면 항목 하나짜리 배열이 풀리므로 분기 안에서 목록을 대입한다.
        if ($script:preparedMemo) { $script:items = @($script:preparedMemo.Items) }
        else { $script:items = @(Get-WtMemoSorted $loaded) }
        Start-WtMemoIndexBuild
        $script:viewStamp = $stamp
        if ($script:restored) {
            $present = @{}
            foreach ($item in $script:items) { $present[$item.id] = $true }
            # 밖에서 바뀌었다 (예전 데이터 다시 가져오기 등): 없어진 메모의 탭을 닫고 열린 칸을 다시 채운다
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

# 바로 가기의 메모가 남아 있는지. 홈을 그릴 때 줄마다 불리므로 memo.json이 바뀌었을 때만 다시 읽고,
# 메모 화면이 같은 내용을 들고 있으면 파일을 읽지 않는다.
# 다시 읽을 때는 저장 핸들도 함께 바꾼다. id 확인에는 편집용 항목 사본이 필요하지 않다.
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

# 바로 가기에 쓸 지금 제목. 연 뒤 이름을 바꿨으면 바뀐 이름, 제목이 빈 메모는 탭 · 목록처럼 「제목 없음」. 없는 메모는 $null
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

# 빠진 키만 모아 원자료를 한 번 훑는다. 같은 키는 첫 번째 비어 있지 않은 제목을 쓴다.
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

# Find: 키마다 @{ Key; Title; Sub; Missing; Detail; Checklist; FolderPath }. Detail은 고르기 창의 아랫줄(수정 시각 · 본문에서 글이 있는 첫 줄)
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

# Pick: 메모 고르기 창(모달). 이미 붙은 메모(Exclude)는 흐리게 두고 고를 수 없다.
# Options.ChecklistOnly = $true이면 체크리스트(- [ ])가 있는 메모만 추리고, 폴더 경로에 '체크리스트'가 포함된 메모를 위에 우선 정렬한다.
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
            # 선택 때 원본의 최신 표식을 한 번 확인한다. 호출자는 같은 결과를 사본으로 가져간다.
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
        # 쓰다 만 식은 앞 목록을 그대로 두고 이유만 보인다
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

# WPF는 Closing 안에서는 Hide를 허용하지 않는다. 닫기를 취소하고 현재 이벤트를 마친 뒤 숨긴다.
function Hide-WtMemoDialogOnClose($Window,$Event) {
    $Event.Cancel=$true
    [void]$Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal,
        [Action]{ if ($Window.IsVisible) { $Window.Hide() } }.GetNewClosure())
}

# ---- 메모 모달 창 (다른 탭이 메모 하나를 그 자리에서 보고 고친다. -Related의 Edit, 디자인 8절 메모 「메모 모달 창」)
# 앱 창 가운데에 뜨는 모달(core\Ui.psm1 New-WtEditModal)이라 닫을 때까지 앱 창을 막는다. 부른 탭(일정)의 화면은 그대로 남는다.
#   카드 안: 머리 줄(뒤로 · 제목 칸 · 보기 | 편집 · 메모 탭에서 열기) + 편집기(메모 탭과 같은 MemoEditor). 아래 줄: 저장 상태 · [닫기].
#   보기 = 읽기 보기, 편집 = 메모 탭에서 마지막으로 쓴 편집 보기(편집 · 원문). 있던 메모는 메모 탭의 지금 보기 설정대로, 방금 만든 메모는 편집으로 연다.
#   글은 저절로 저장한다(메모 저장 통로): 800ms 쉬면 · 편집기 · 제목 칸을 떠날 때 · 보기를 바꿀 때 · 닫을 때 · Ctrl+S.
#   메모 화면이 떠 있으면 그쪽에서 고치던 것을 먼저 저장하고, 저장한 뒤 목록 · 색인 · 같은 메모를 연 칸 · 빠른 메모 탭을 새 글로 맞춘다.
#   닫기(Esc · [닫기] · 제목 줄 X)는 저장하고 닫는다. 저장하지 못하면 닫지 않고 묻는다(다시 저장 · 저장 안 함 · 취소).
#   본문의 [[메모 링크]]는 이 창 안에서 그 메모로 바꿔 열고(없으면 그 제목으로 만든다) 「뒤로」가 생긴다. #태그는 저장하고 닫은 뒤 메모 탭에서 그 태그로 찾는다.
# 설정: memo.modal = @{ width; height } (바꾼 창 크기. 자리는 늘 앱 창 가운데)
# 이벤트 처리기는 $script:memoModal만 쓴다

# 떠 있는 메모 모달 @{ Window; Id; New; Items; Editor; TitleBox; Status; Seg; Back; Open; CloseButton; Timer; Mode(read | edit); EditMode(live | source);
#                      Dirty; Error; Loading; Closing; After(닫은 뒤 메모 탭에서 열 것); History(뒤로 갈 메모 id) }
$script:memoModal = $null
$script:memoModalShow = { param($Window) [void]$Window.ShowDialog() }   # 검사가 바꿔 끼운다(창을 띄우지 않게)
$script:memoModalClose = { param($Window) $Window.Hide() }
$script:memoModalAsk = { param($Text) Read-WtSaveChoice $Text }
$script:memoModalOpenPage = { param($OpenArgs) Open-WtPage -Id 'memo' -Args $OpenArgs; $main = Get-WtWindow; if ($main) { [void]$main.Activate() } }
Register-WtSettingDefault 'memo.modal' $null

# Edit: 메모를 모달 창으로 열고 닫힐 때까지 기다린다. 지운 메모면 던진다. $New: 방금 만든 메모(편집 보기 · 커서는 본문 끝)
function Show-WtMemoModal([string]$Id, [bool]$New) {
    $m = Open-WtMemoModal $Id $New
    try { & $script:memoModalShow $m.Window }
    finally { $after = Complete-WtMemoModal }
    if ($after) { & $script:memoModalOpenPage $after }
}

# 모달을 만들고 메모를 채운다(띄우지는 않는다). 검사는 이것으로 본다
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

# 창이 닫힌 뒤: 타이머를 멈추고 상태를 비운다. 닫은 뒤 메모 탭에서 열 것(@{ Key } 또는 @{ Search })이 있으면 돌려준다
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

    # 머리 줄: [뒤로] 제목 칸 … [보기 | 편집] [메모 탭에서 열기]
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
    # 제목에서 Enter · Tab은 본문 첫 줄로(메모 탭과 같음)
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
    # 글 좌우 여백은 메모 탭의 칸과 같은 규칙(글 폭 최대 680 · 최소 44 · 480보다 좁으면 20). 제목 칸의 글자도 같은 자리에서 시작한다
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

    # 키는 창 안 전체(Frame)에서 받는다(검사는 이 Frame을 숨김 호스트에 옮겨 같은 길로 본다)
    $parts.Frame.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoModalKey $e })
    # Esc: 편집기(찾기 막대 · [[ 자동 완성)가 먼저 쓰고 남은 것만 여기로 온다
    $parts.Frame.Add_KeyDown({
            param($s, $e)
            if ($e.Key -eq [Windows.Input.Key]::Escape -and (Get-WtMemoModifiers) -eq [Windows.Input.ModifierKeys]::None) { $e.Handled = $true; [void](Close-WtMemoModal) }
        })
    # 제목 줄 X · Alt+F4: 저장하고 닫는다. 저장하지 못하고 사용자가 남기로 하면 닫지 않는다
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

# 열자마자 둘 포커스: 방금 만든 메모는 본문 끝(바로 쓴다), 있던 메모는 보기 면(누른 자리부터 고친다)
function Set-WtMemoModalFocus {
    $m = $script:memoModal
    if (-not $m) { return }
    $ed = $m.Editor
    if ($m.New -and $m.Mode -cne 'read') { $null = Set-WtMemoEditorFocus $ed -End; return }
    switch ($ed.Mode) { 'source' { [void]$ed.Source.Focus() } 'live' { [void]$ed.Live.Focus() } 'read' { [void]$ed.View.Focus() } }
}

# 지금 메모 목록에서 id → 메모 · 제목 → 메모 · 제목 목록(Get-WtMemoLookupData). 목록이 바뀔 때만 다시 만든다
function Get-WtMemoModalLookup {
    $m = $script:memoModal
    if (-not $m.Lookup -or -not [object]::ReferenceEquals($m.LookupFor, $m.Items)) { $m.Lookup = Get-WtMemoLookupData $m.Items; $m.LookupFor = $m.Items }
    , $m.Lookup
}
function Get-WtMemoModalTitles { if ($script:memoModal) { (Get-WtMemoModalLookup)[2] } }

# 모달에 메모를 채운다. 고친 표시 · 오류는 지운다(부르기 전에 저장한다)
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

# 보기(read) · 편집(edit)을 화면에 맞춘다: 편집기 보기 · 제목 칸 읽기 전용 · 나눔 버튼
function Update-WtMemoModalMode {
    $m = $script:memoModal
    if (-not $m) { return }
    $null = Set-WtMemoEditorMode $m.Editor $(if ($m.Mode -ceq 'read') { 'read' } else { $m.EditMode })
    $m.TitleBox.IsReadOnly = $m.Mode -ceq 'read'
    $m.SegSync = $true
    try { foreach ($rb in @($m.Seg.Child.Children)) { $on = [string]$rb.Tag.Value -ceq $m.Mode; if ($rb.IsChecked -ne $on) { $rb.IsChecked = $on } } }
    finally { $m.SegSync = $false }
}

# 보기를 바꾼다(나눔 버튼 · Ctrl+E). 바꾸기 전에 저장하고, 저장하지 못하면 바꾸지 않는다
function Set-WtMemoModalMode([string]$Mode) {
    $m = $script:memoModal
    if (-not $m -or $m.SegSync -or $Mode -cnotin 'read', 'edit') { return }
    if ($Mode -cne $m.Mode) {
        if (-not (Save-WtMemoModal)) { Update-WtMemoModalMode; return }
        $m.Mode = $Mode
    }
    Update-WtMemoModalMode
}

# Ctrl+E. 한글 조합 중이면 포커스를 편집기 밖으로 먼저 옮겨 글자를 맺게 하고, 그 뒤(Background)에 보기를 바꾼다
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

# 저장 상태(아래 줄 왼쪽): 고쳤거나 쓰는 중이면 「저장 중…」, 쓰였으면 「저장됨」, 실패면 「저장하지 못했습니다」(이유는 툴팁)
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

# 모달의 글을 저장한다. 저장 통로가 글을 받아들였으면 $true(쓰는 중 · 늦은 실패도 통로가 가지고 있다). 못 하면 $false(글은 창에 남는다).
# -Retry(Ctrl+S): 고친 것이 없어도, 늦게 실패해 앱이 가지고 있는 내용이 있으면 다시 써 본다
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
            # 비운 제목은 저장 시각으로 찬다. 제목 칸을 쓰는 중이 아니면 그 제목을 보인다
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

# 창 크기를 바꿨으면 설정에 남긴다. 못 남겨도 닫기는 막지 않는다
function Save-WtMemoModalSetting {
    $m = $script:memoModal
    if (-not $m) { return }
    $size = "$([int]$m.Width)x$([int]$m.Height)"
    if ($size -ceq $m.SavedSize) { return }
    $m.SavedSize = $size
    try { $null = Set-WtSetting -UiState -Deferred 'memo.modal' ([ordered]@{ width = [int]$m.Width; height = [int]$m.Height }) } catch { }
}

# 닫아도 되는지: 조합 중인 글자를 맺고(포커스를 단추로) 저장한다. 저장하지 못하면 묻는다 — 저장(다시) · 저장 안 함(고친 글을 버리고 닫음) · 취소(남음)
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

# 저장하고 창을 닫는다([닫기] · Esc · 메모 탭에서 열기 · #태그). $After: 닫은 뒤 메모 탭에서 열 것. 닫지 못하면 $false
function Close-WtMemoModal([hashtable]$After) {
    $m = $script:memoModal
    if (-not $m -or $m.Closing) { return $true }
    if (-not (Confirm-WtMemoModalClose)) { return $false }
    $m.After = $After; $m.Closing = $true; $m.Timer.Stop()
    try { & $script:memoModalClose $m.Window } catch { }
    $true
}

# 이 창 안에서 다른 메모로 바꿔 연다([[링크]] · 뒤로). 먼저 지금 글을 저장하고, 못 하면 그대로 둔다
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

# 뒤로(Alt+← · 머리 줄 단추): 앞에 보던 메모로. 그사이 지워진 메모는 건너뛴다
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

# 본문의 링크를 눌렀을 때. 처리했으면 $true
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

# Ctrl+E 보기 바꾸기 · Ctrl+S 저장 · Ctrl+P 인쇄 · Alt+← 뒤로. 한글 조합 중 누른 Ctrl 조합은 입력기가 가져간 키(ImeProcessed)로 온다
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

# 다른 탭이 메모 탭을 열 때(Open-WtPage memo @{ Key; Edit } 또는 @{ Search }). Edit면 읽기 보기를 편집 보기로 바꾸고 제목 칸으로, Search면 그 글로 목록을 찾는다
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
$script:captureArea = { [Windows.SystemParameters]::WorkArea }
$script:captureOpenPage = { param($Id) Show-WtMainWindow; Open-WtPage -Id 'memo' -Args @{ Key = $Id; Edit = $true } }
# 창을 띄운 뒤로 미루는 일(열어 둔 탭 불러오기: 창이 먼저 뜨게). 검사는 바로 부르게 바꿔 끼운다
$script:captureLater = { param($Window, [scriptblock]$Action) [void]$Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]$Action) }
$script:captureFolder = 'quick'          # 폴더 id. 이름은 「빠른 메모」
$script:captureFolderName = '빠른 메모'
$script:captureTitle = [regex]::new('\A[0-9]{8}-[0-9]{6}-빠른메모\z')
# 탭 글자에서 떼는 줄 앞 표지: 제목 # · 인용 > · 목록 - * + · 할 일 [ ] · 번호 1. (겹쳐 있어도)
$script:captureMarks = [regex]::new('\A(?:\s*(?:#{1,6}\s+|>\s?|[-*+]\s+\[[ xX]\]\s+|[-*+]\s+|[0-9]{1,9}[.)]\s+))+')
$script:captureBare = [regex]::new('\A(?:[-*_=#>`~\s]*|(?:```|~~~).*)\z')   # 글 없이 기호뿐인 줄(---) · 코드 블록을 여닫는 줄(```powershell)
$script:captureBreaks = [char[]]"`r`n"
$script:captureZooms = 80, 90, 100, 110, 125, 150, 175, 200   # 글자 크기 단계(%)
Register-WtSettingDefault 'memo.quick' $null

# ---- 빠른 메모: 화면 없이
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
    $null=Invoke-WtReadAction { Get-WtMemoRelatedMap }
    try { Assert-WtStoreCurrent $script:memoStore } catch {
        $script:relatedMap=$null
        $null=Invoke-WtReadAction { Get-WtMemoRelatedMap }
    }
    , $script:relatedItems
}

# 탭이 닫혀 있으면 선택창이 보유한 색인의 한 칸만 바꾼다. 파생 자료 오류가 저장 성공을 뒤집지 않는다.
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

# 아직 메모가 아니고 글도 없는 탭
function Test-WtMemoCaptureTabEmpty($Tab) { -not $Tab.Id -and -not (Get-WtMemoCaptureTabText $Tab).Trim() }

# 탭의 글 칸. 처음 고를 때 만든다(불러온 탭마다 만들어 두지 않는다)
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
    # Ctrl+휠: 글자 크기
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

# 탭 글자 · 툴팁. 글이 없으면 「새 메모」. 글자가 바뀌었을 때만 탭 줄을 다시 맞춘다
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

# 탭 하나(메모 탭 줄과 같은 모양). 누르면 고르고, X · 가운데 클릭은 탭만 닫는다(메모는 남는다). 우클릭: 메모 탭에서 열기 ─ 닫기 ─ 삭제
function New-WtMemoCaptureTabButton($Tab) {
    $b=New-WtMemoTabControl $Tab $Tab
    $b.Add_Click({ param($s, $e) Select-WtMemoCaptureTab $s.Tag })
    $b.ContextMenu = New-WtHomePinContextMenu
    $b.Add_ContextMenuOpening({ param($s, $e) Set-WtMemoCaptureTabMenu $s.ContextMenu $s.Tag })
    Set-WtMemoCaptureTabLabel $Tab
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
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
        $pair[0].ToolTip = if ($has) { $null } else { $pair[1] }
    }
    [void]$Menu.Items.Add($open)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add($close)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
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
    Set-WtMemoTabFit $q $room $min $max -Capture
}

# 지금 탭의 글 칸에 커서를 둔다(찾아 열기 목록이 떠 있으면 그 찾기 칸)
function Set-WtMemoCaptureFocus {
    $q = $script:capture
    if (-not $q -or -not $q.Current) { return }
    if ($q.QuickOpen) { [void]$q.Quick.Box.Focus(); return }
    $box = Get-WtMemoCaptureBox $q.Current
    [Windows.Input.FocusManager]::SetFocusedElement($q.Window, $box)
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

# ---- 빠른 메모: 저장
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
        # 홈 바로 가기(최근 쓴 것)에 바로 보이게 쓴 기록을 남긴다(Add-WtMemoUse와 같음. 메모 화면이 없을 때도 제목을 안다)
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
    try { $null = Set-WtSetting -UiState 'memo.quick' $value -Deferred } catch { }   # 설정을 못 남겨도 메모 쓰기는 막지 않는다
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
        $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($m in $items) { $byId[[string]$m.id] = $m }
        $have = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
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
        Set-WtMemoCaptureTabBody $t ([string]$m.body)
    }
    Update-WtMemoCaptureStatus
}

# 탭의 글을 다른 곳에서 저장한 글로 바꾼다(같으면 그대로)
function Set-WtMemoCaptureTabBody($Tab, [string]$Body) {
    $q = $script:capture
    if ($Body -ceq $Tab.Saved) { return }
    $Tab.Saved = $Body; $Tab.HasText = [bool]$Body.Trim()
    if ($Tab.Box) { $q.Loading = $true; try { $Tab.Box.Text = $Body } finally { $q.Loading = $false } }
    Update-WtMemoCaptureTabLabel $Tab $Body
}

# 메모 모달이 저장한 글을 빠른 메모 창의 같은 메모 탭에 가져온다(이 창에서 고치는 중인 탭은 그대로). 메모 화면이 없어도 된다
function Set-WtMemoCaptureBody([string]$Id, [string]$Body) {
    $q = $script:capture
    if (-not $q) { return }
    foreach ($t in @($q.Tabs)) { if ([string]$t.Id -ceq $Id -and -not $t.Dirty -and -not $t.Error) { Set-WtMemoCaptureTabBody $t $Body } }
    Update-WtMemoCaptureStatus
}

# ---- 빠른 메모: 삭제 · 실행 취소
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

# ---- 빠른 메모: 글자 크기 (Ctrl + + · - · 0 · 휠)
# 글 칸의 글자 크기 · 줄 높이를 창의 배율로 맞춘다. 100%면 모양(앱 글자 크기 설정) 그대로, 아니면 그 값에 곱한다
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

# ---- 빠른 메모: 창
# 단축키로 부른다. 창이 없으면 띄우고, 있으면 앞으로 가져온다. 어느 쪽이든 빈 새 탭에 커서를 둔다(빈 탭이 이미 있으면 그 탭)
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

    # 기억한 창 크기(최소 크기 이상, 작업 영역 안)
    $area = & $script:captureArea
    foreach ($side in @(@('Width', 'width', $w.MinWidth, $area.Width), @('Height', 'height', $w.MinHeight, $area.Height))) {
        $value = Get-WtField $saved $side[1]
        if ($value -is [ValueType] -and [double]$value -ge $side[2]) { $w.($side[0]) = [Math]::Max($side[2], [Math]::Min([double]$value, $side[3] - 32)); $q[$side[0]] = $w.($side[0]) }
    }

    $root = [Windows.Controls.Grid]::new()
    $dock = [Windows.Controls.DockPanel]::new()

    # 탭 줄: ‹ · 탭(넘치면 가로 스크롤, 마우스 휠로도) · › · 새 탭 … 상태 글 · 메모 탭에서 열기. 폭 맞추기는 Update-WtMemoCaptureTabFit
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

    # 글 칸 자리: 탭마다 칸이 하나씩 겹쳐 있고 지금 탭의 칸만 보인다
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
    [Windows.Input.FocusManager]::SetFocusedElement($w, $first.Box)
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

# Esc · Ctrl+Enter = 저장하고 창 닫기, Ctrl+S = 저장, Ctrl+P = 인쇄, Ctrl+N 새 탭 · Ctrl+W 탭 닫기 · Ctrl+Tab 탭 옮기기 · Ctrl+O 찾아 열기 · Ctrl + + - 0 글자 크기.
# 한글 조합 중 누른 Ctrl 조합은 입력기가 가져간 키(ImeProcessedKey)로 온다. 보조 키 없이 온 것(조합 글자 · 조합을 취소하는 Esc)은 건드리지 않는다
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

# memo.json의 저장 상태가 바뀌면(쓰임 · 실패로 남음) 칸의 표시만 고친다. 다시 저장하지 않는다 (내용은 저장 통로가 가지고 있다)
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
        # 셋째 값은 도움말 → 단축키에서 이 탭 안의 주제(소제목). 많아서 주제별로 나눈다(11-24 사용자)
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
