# 작업계획서 문서: 계획서를 docx와 같은 표로 그리고, 누른 칸만 고치는 칸으로 바꾼다.
# 저장 · 실행 취소 · 확인 · 목록은 Workplan.psm1이 한다. 여기는 화면에 보이는 문서 하나만 맡고 계획서를 고치지 않는다(바뀐 값을 On으로 알린다).
#
# 쓰는 법 (Workplan.psm1)
#   $root = New-WtPlanDocument -On @{ ... }        화면 요소
#   Set-WtPlanDocument $plan [-ReadOnly]           다른 계획서를 보인다 (첫 화면만 바로 그리고 나머지 단계는 한가할 때 나눠 그린다)
#   Update-WtPlanDocument $plan [-Only $keys]      같은 계획서가 바뀌었다. 보이는 글이 달라진 칸만 다시 그린다
#   Set-WtPlanDocIssues $issues                    오류 바탕을 칠할 자리
#   Open-WtPlanCell $key [-At …]                   칸을 고치는 칸으로. Close-WtPlanCell로 닫는다
#   Get-WtPlanDraft                                열린 칸에서 앞서 넣은 뒤로 바뀐 것 @{ Key; Value(바뀐 조각만); Last } (칸 · 커서 · 조합을 건드리지 않는다).
#                                                  작업 일자는 닫을 때 넣는다(치다 만 날짜가 저장되지 않게). 창이 뒤로 갔을 때만 Use-WtPlanDateBehind가 다 친 날짜를 준다
#   Set-WtPlanDocPlan $plan                        열린 칸의 초안을 저장했다 (아무것도 다시 그리지 않는다)
#   Sync-WtPlanSession $old $new                   바깥에서 바뀐 것을 합쳤다: Esc · 실행 취소가 되돌릴 값을 바깥 값으로 (열린 글은 건드리지 않는다)
#
# On (모두 선택): Commit { param($Key, $Value, $Opened, $Last) } 칸을 닫았고 값이 바뀌었다 · Draft { } 열린 칸의 글이 바뀌었다
#   Cancel { param($Key, $Opened, $Value, $Last, $Base) } Esc($Value: 버린 글)
#   $Base 처음 글의 값 · $Opened 되돌릴 값(합치기 전에는 $Base와 같다) · $Last 계획서에 마지막으로 넣은 값
#   Closed { } 칸을 닫았다 · Save { param($ByUser) } 저장(Ctrl+S면 $true) · Act { param($What, $Arg) } 단계 다루기 등 · Step { param($Id) } 지금 단계가 바뀌었다
#   DateText { param($Text) } 못 읽은 작업 일자 글을 남긴다(빈 글이면 지운다)
#
# 칸의 이름(키): 표지의 칸은 저장 칸 이름(title · date · time …), 단계는 <단계 id>/time · /body · /who. body는 단계 이름(첫 줄) + 줄들이다.
# 값: 글 하나. body만 @{ Title; Lines }다.
#
# 고치는 칸
#   - TextBox 하나다. 한글 입력 · 고르기 · 붙여넣기는 TextBox 그대로이고, 칸 안에 진짜 칩(InlineUIContainer)을 넣지 않는다.
#   - 자리표는 {작업일8} · {1단계} · {현장} 글자로 보이고, 글 뒤 캔버스에 옅은 바탕을 그린다. 글자 자리를 재지 못하면 지운다.
#   - 한글 조합 중에는 글 · 커서를 건드리지 않는다. 조합 중에 온 키의 일은 확정된 뒤(Background)에 한다.
#   - {1단계}의 번호는 열 때의 단계 순서(Ids)로 읽는다. 합치기로 순서가 바뀌면 글의 번호와 Ids를 함께 바꾼다(조합 중이면 끝난 뒤).
#   - 단계 상세의 명령 표시는 줄마다 들고(Objects) 글을 고치는 대로 따라 옮긴다.
#
# 이벤트 처리기는 나중에 불리므로 보낸 요소($s)의 Tag와 $script: 변수만 쓴다.

$ErrorActionPreference = 'Stop'

$script:doc = $null
$script:firstRows = 8          # 첫 화면에 바로 그리는 단계 수. 나머지는 한가할 때 나눠 그린다
$script:textInset = 2          # 글 상자(TextBox) 안 글자가 안쪽 여백에서 더 들어가는 폭(WPF 기본)
$script:imePending = $null     # 조합 중에 온 키의 뒤처리 @{ Session; Kind }
$script:phases = @('사전', '작업', '사후')
$script:kinds = @('정기', '긴급', '기타')
$script:stepRef = [regex]::new('\{단계:([a-z0-9]{4,12})\}')
$script:styles = $null         # 공통 스타일 사전. 칸 안의 글 조각은 많아서 이름(자원)으로 찾지 않고 바로 건다
$script:commands = [System.Collections.Generic.Dictionary[string, bool]]::new([StringComparer]::Ordinal)   # 줄의 글 → 명령인지 (자동 판정)
$script:suggestQuery = [regex]::new('(?<![\p{L}\p{Nd}])@([^@{}\r\n]{0,30})\z')   # 바로 앞이 글자 · 숫자면 메일 주소 · 명령의 @(user@host)다. cfg_@ · before-@는 파일 이름에 날짜를 넣는 자리다

# 표지의 칸. Kind: one(한 줄) · many(여러 줄) · date. Tokens: 자리표를 쓰는 칸. Inline: 줄 안에 이어 놓는 칸
$script:specs = [ordered]@{
    title = @{ Label = '작업 제목'; Kind = 'one'; Tokens = $false }
    author = @{ Label = '작성자'; Kind = 'one'; Tokens = $true }
    date = @{ Label = '작업 일자'; Kind = 'date'; Tokens = $false; Hint = '예: 2026-12-04' }
    owner = @{ Label = '작업 담당'; Kind = 'one'; Tokens = $true }
    time = @{ Label = '작업 시간'; Kind = 'one'; Tokens = $true; Hint = '예: 18:00 시작' }
    vendor = @{ Label = '협력업체'; Kind = 'one'; Tokens = $true }
    target = @{ Label = '대상 장비'; Kind = 'many'; Tokens = $true }
    dept = @{ Label = '요청 부서'; Kind = 'one'; Tokens = $true }
    kindText = @{ Label = '기타 내용'; Kind = 'one'; Tokens = $true; Inline = $true }
    number = @{ Label = '작업 번호'; Kind = 'one'; Tokens = $true; Inline = $true }
    version = @{ Label = '계획 판'; Kind = 'one'; Tokens = $true; Inline = $true }
    reason = @{ Label = '작업 이유'; Kind = 'one'; Tokens = $true }
    impact = @{ Label = '서비스 영향'; Kind = 'many'; Tokens = $true }
    prepare = @{ Label = '사전 준비'; Kind = 'many'; Tokens = $true }
    criteria = @{ Label = '판단 기준'; Kind = 'many'; Tokens = $true }
    procedure = @{ Label = '복구 절차'; Kind = 'many'; Tokens = $true }
    notify = @{ Label = '협조 및 통보'; Kind = 'many'; Tokens = $true }
    deadline = @{ Label = '결정 시한'; Kind = 'one'; Tokens = $true }
}
$script:infoRows = @(@('title', 'author'), @('date', 'owner'), @('time', 'vendor'), @('target', 'dept'))
$script:onlyBlank = [regex]::new('\A\[ +\]\z')   # 빈칸 하나뿐인 글
$script:headFields = @('title', 'author', 'date', 'owner', 'time', 'vendor', 'target', 'dept', 'kindText', 'number', 'version', 'reason', 'impact', 'prepare')
$script:tailFields = @('criteria', 'procedure', 'notify', 'deadline')
$script:stepParts = @{
    time = @{ Label = '예정 구간'; Kind = 'many'; Tokens = $true; Center = $true; Hint = '예: 18:00, 10분' }
    body = @{ Label = '상세 작업'; Kind = 'body'; Tokens = $true }
    who = @{ Label = '담당'; Kind = 'many'; Tokens = $false; Center = $true }
}

function Get-WtPlanFieldLabel([string]$Field) { $script:specs[$Field].Label }
function Get-WtPlanDocument { $script:doc }

# 오늘. 검사가 바꿔 끼운다
function Get-WtPlanDocToday { [datetime]::Today }

# Popup은 따로 뜨는 창이라 한 곳에서만 연다(검사는 창을 띄우지 않게 이 함수를 바꿔 끼운다)
function Set-WtPlanPopup($Popup, [bool]$Open) { if ($Popup.IsOpen -ne $Open) { $Popup.IsOpen = $Open } }

function Invoke-WtPlanOn([string]$Name, [object[]]$Arguments = @()) {
    $handler = $script:doc.On[$Name]
    if ($handler) { & $handler @Arguments }
}

# ---- 만들기 ------------------------------------------------------------------------------------

function New-WtPlanDocument([hashtable]$On) {
    $root = [System.Windows.Controls.Grid]::new()
    $scroll = [System.Windows.Controls.ScrollViewer]::new()
    $scroll.Focusable = $false; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $paper = [System.Windows.Controls.Grid]::new(); Set-WtStyle $paper 'Plan.Paper'
    $flow = [System.Windows.Controls.StackPanel]::new(); Set-WtStyle $flow 'Plan.Flow'
    $over = [System.Windows.Controls.Canvas]::new(); Set-WtStyle $over 'Plan.Over'
    $grip = [System.Windows.Controls.Primitives.Thumb]::new(); Set-WtStyle $grip 'Plan.Grip'; $grip.ToolTip = '끌어서 단계 옮기기'
    $plus = [System.Windows.Controls.Button]::new(); Set-WtStyle $plus 'Plan.Plus'; $plus.ToolTip = '여기에 단계 추가'
    [System.Windows.Automation.AutomationProperties]::SetName($plus, '여기에 단계 추가')
    $line = [System.Windows.Controls.Border]::new(); Set-WtStyle $line 'Plan.InsertLine'
    foreach ($x in $line, $grip, $plus) { $x.Visibility = 'Collapsed'; [void]$over.Children.Add($x) }
    [void]$paper.Children.Add($flow); [void]$paper.Children.Add($over)
    $scroll.Content = $paper
    $spareHost = [System.Windows.Controls.Canvas]::new(); Set-WtStyle $spareHost 'Plan.Spare'
    [void]$root.Children.Add($spareHost)
    [void]$root.Children.Add($scroll)

    $script:styles = Get-WtStyleDictionary
    $script:doc = @{
        Root = $root; Scroll = $scroll; Paper = $paper; Flow = $flow; Over = $over; Grip = $grip; Plus = $plus; Line = $line
        On = $(if ($On) { $On } else { @{} }); Plan = $null; Numbers = $null; ReadOnly = $false; DateText = ''
        Cells = [System.Collections.Specialized.OrderedDictionary]::new([StringComparer]::Ordinal); Rows = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        Steps = $null; Kinds = @(); Bad = @{}; Edit = $null; Building = $false; Built = 0; Tail = $null; ShownDate = ''; ShownNumbers = $null; PlusAt = $null; Draws = 0; Drag = $null; DragTimer = $null; Current = ''; Room = 8; At = $null; Left = $null; Quiet = $false; SpareHost = $spareHost; Spare = $null; SpareAsked = $false; Found = @{}; FoundWait = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal); FoundAsked = $false
    }
    Set-WtPlanColumns $root
    if (-not $script:scaleHandler) {
        $script:scaleHandler = $true
        Register-WtSettingHandler { param($key, $value) if ($key -eq 'ui.fontScale' -and $script:doc) { Set-WtPlanColumns $script:doc.Root } }
    }
    $paper.Add_MouseMove({ param($s, $e) $p = $e.GetPosition($script:doc.Over); Update-WtPlanHandles $p.X $p.Y })
    $paper.Add_MouseLeave({ if (-not $script:doc.Drag) { Hide-WtPlanHandles } })
    $scroll.Add_ScrollChanged({ param($s, $e) if ($e.VerticalChange -and $script:doc.Edit) { Move-WtPlanSuggest $script:doc.Edit } })
    # 칸 밖의 빈 자리를 눌러도 열린 칸을 닫는다 (포커스를 받지 않는 자리라 포커스 이동이 오지 않는다). 스크롤 막대는 칸을 연 채 쓴다
    $root.Add_PreviewMouseDown({ param($s, $e) if ($script:doc.Edit -and -not (Test-WtPlanInside $e.OriginalSource $script:doc.Edit) -and -not (Test-WtPlanScrollBar $e.OriginalSource)) { Close-WtPlanCell -Focus } })
    $plus.Add_Click({ Invoke-WtPlanOn 'Act' 'insert', $script:doc.PlusAt })
    $plus.Add_MouseEnter({ Set-WtPlanLine ([int]$script:doc.Plus.Tag) })
    $plus.Add_MouseLeave({ if (-not $script:doc.Drag) { $script:doc.Line.Visibility = 'Collapsed' } })
    $grip.Add_DragStarted({ param($s, $e) Start-WtPlanDrag ([string]$s.Tag) })
    $grip.Add_DragDelta({ Move-WtPlanDrag ([System.Windows.Input.Mouse]::GetPosition($script:doc.Over).Y) })
    $grip.Add_DragCompleted({ param($s, $e) Stop-WtPlanDrag -Cancel:$e.Canceled })
    $root.Add_PreviewKeyDown({ param($s, $e) if ($script:doc.Drag -and $e.Key -eq 'Escape') { $script:doc.Grip.CancelDrag(); $e.Handled = $true } })
    $root.Add_KeyDown({ param($s, $e) if (Invoke-WtPlanDocKey $e.Key $e.SystemKey (Get-WtKeyModifiers) $e.OriginalSource) { $e.Handled = $true } })
    $root.Add_GotKeyboardFocus({
            param($s, $e)
            Set-WtPlanCurrent (Find-WtPlanStepId $e.NewFocus)
            Show-WtPlanFocus $e.NewFocus
            # Tab · Shift+Tab으로 칸에 들어오면 바로 고치는 칸이 된다(보는 칸에 머물면 친 글이 버려진다)
            $cell = Get-WtPlanButtonCell $e.NewFocus
            if ($cell -and -not $script:doc.ReadOnly -and -not $script:doc.Edit -and -not $script:doc.Quiet -and (Test-WtPlanTabbed)) { [void](Open-WtPlanCell $cell.Key -At 'all') }
        })
    # 칸마다 처리기를 달지 않고 한 곳에서 받는다 (60단계면 칸이 200개다)
    $flow.Add_PreviewMouseLeftButtonDown({ param($s, $e) Invoke-WtPlanPress $e })
    $flow.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler]{ param($s, $e) Invoke-WtPlanClick $e.OriginalSource })
    $paper.ContextMenu = New-WtHomePinContextMenu
    $paper.Add_ContextMenuOpening({
            param($s, $e)
            $byMouse = $e.CursorLeft -ge 0
            # 고치는 칸에서는 그 칸의 메뉴가 열린다(막지 않는다). 다른 곳을 마우스로 열면 고치던 칸을 닫는다
            $edit = $script:doc.Edit
            $isVisual = $e.OriginalSource -is [System.Windows.Media.Visual]
            if ($edit -and $isVisual -and $edit.Box.IsAncestorOf($e.OriginalSource)) { return }
            if ($edit -and $byMouse -and -not ($isVisual -and $edit.Root.IsAncestorOf($e.OriginalSource))) { Close-WtPlanCell; $s.UpdateLayout() }
            $phase = Find-WtPlanPhase $e.OriginalSource
            if ($phase -and $phase.ContextMenu) { Update-WtPlanPhaseMenu $phase; return }   # 그 단추의 메뉴가 열린다
            Update-WtPlanMenu $s.ContextMenu $e.OriginalSource $byMouse
            if (-not $s.ContextMenu.Items.Count) { $e.Handled = $true; return }
            # 키보드로 열면 고른 칸 아래에 연다 (문서는 길어서 가운데가 화면 밖일 수 있다)
            $place = [System.Windows.Rect]::Empty
            if (-not $byMouse -and $e.OriginalSource -is [System.Windows.UIElement]) { try { $place = [System.Windows.Rect]::new($e.OriginalSource.TranslatePoint([System.Windows.Point]::new(0, 0), $s), $e.OriginalSource.RenderSize) } catch { } }
            [System.Windows.Controls.ContextMenuService]::SetPlacementRectangle($s, $place)
            if ($byMouse) { $s.ClearValue([System.Windows.Controls.ContextMenuService]::PlacementProperty) } else { [System.Windows.Controls.ContextMenuService]::SetPlacement($s, 'Bottom') }
        })
    $root
}

# 칸 하나. Slot(Border) 안에 보는 단추(View) 또는 고치는 칸이 들어간다
function New-WtPlanCell([string]$Key, $Spec, $Slot, [string]$StepId, [string]$Label) {
    $cell = @{ Key = $Key; Kind = $Spec.Kind; Tokens = [bool]$Spec.Tokens; Inline = [bool]$Spec.Inline; Center = [bool]$Spec.Center; Hint = [string]$Spec.Hint; Label = $Label; Step = $StepId; Slot = $Slot; View = $null; Button = $null; Sign = $null; HasRef = $false; HasDate = $false; Live = @(); Date = $null }
    if ($Spec.Kind -eq 'date') {
        $cell.View = (Get-WtStyleDictionary)['Plan.DateView'].LoadContent()
        $cell.Date = @{}
        foreach ($name in 'View', 'Text', 'Frame', 'Side', 'Error') { $cell.Date[$name] = $cell.View.FindName($name) }
        $cell.Button = $cell.Date.View
    } else {
        $cell.Button = [System.Windows.Controls.Button]::new()
        $cell.View = $cell.Button
    }
    $name = if ($script:doc.ReadOnly) { if ($cell.Inline) { 'Plan.CellInlineLocked' } else { 'Plan.CellLocked' } } elseif ($cell.Inline) { 'Plan.CellInline' } else { 'Plan.Cell' }
    Set-WtStyle $cell.Button $name
    $cell.Button.Tag = $cell
    [System.Windows.Automation.AutomationProperties]::SetName($cell.Button, $Label)
    $Slot.Child = $cell.View
    $script:doc.Cells[$Key] = $cell
    Set-WtPlanCellView $cell
    $cell
}

function Test-WtPlanScrollBar($Element) {
    $node = $Element
    while ($node -is [System.Windows.Media.Visual]) {
        if ($node -is [System.Windows.Controls.Primitives.ScrollBar]) { return $true }
        $node = [System.Windows.Media.VisualTreeHelper]::GetParent($node)
    }
    $false
}

# 요소가 든 칸. 보는 단추의 Tag가 칸이다
function Find-WtPlanCell($Element) {
    $node = $Element
    while ($node) {
        if ($node -is [System.Windows.Controls.Button] -and $node.Tag -is [hashtable] -and $node.Tag.ContainsKey('Slot')) { return $node.Tag }
        $parent = $null
        if ($node -is [System.Windows.Media.Visual]) { $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($node) }
        if (-not $parent -and $node -is [System.Windows.DependencyObject]) { $parent = [System.Windows.LogicalTreeHelper]::GetParent($node) }
        $node = $parent
    }
}
# 칸을 마우스로 누르면 누른 글자 자리에 커서를 두고 바로 연다 (단추의 누름 → 뗌을 거치면 칸이 바뀌는 사이에 잃는다)
function Invoke-WtPlanPress($MouseArgs) {
    if ($script:doc.ReadOnly) { return }
    $cell = Find-WtPlanCell $MouseArgs.OriginalSource
    if (-not $cell) { return }
    $MouseArgs.Handled = $true
    [void](Open-WtPlanCell $cell.Key -At (Get-WtPlanHit $cell ($MouseArgs.GetPosition($cell.Button))))
}
# 단추: 칸(키보드의 Enter · Space, 화면 읽기의 누르기) · 단계 번호(고르기) · 구간(고르는 메뉴) · 작업 구분
function Invoke-WtPlanClick($Button) {
    if ($script:doc.ReadOnly) { return }
    if ($Button.Tag -is [hashtable] -and $Button.Tag.ContainsKey('Slot')) { [void](Open-WtPlanCell $Button.Tag.Key); return }
    switch -Regex ($Button.Name) {
        '^No$' { [void]$Button.Focus() }
        '^Phase$' { Open-WtPlanPhaseMenu $Button }
        '^K\d$' {
            $want = if ([string]$script:doc.Plan.fields.kind -ceq $Button.Tag) { '' } else { [string]$Button.Tag }
            Close-WtPlanCell
            Invoke-WtPlanOn 'Act' 'kind', $want
        }
    }
}

# 다른 계획서를 보인다. 열린 칸은 부르는 쪽이 먼저 닫는다(닫지 않은 글은 버린다). $Plan이 없으면 비운다
function Set-WtPlanDocument($Plan, [switch]$ReadOnly, [string]$DateText = '') {
    $doc = $script:doc
    if ($doc.Edit) { $doc.Edit.Closed = $true; Hide-WtPlanSuggest $doc.Edit; $doc.Edit = $null }
    Hide-WtPlanHandles
    $doc.Flow.Children.Clear(); $doc.Cells.Clear(); $doc.Rows.Clear()
    $doc.Plan = $Plan; $doc.ReadOnly = [bool]$ReadOnly; $doc.DateText = $DateText; $doc.Bad = @{}; $doc.Found = @{}; $doc.FoundWait.Clear(); $doc.Building = $false; $doc.Built = 0; $doc.Tail = $null; $doc.Steps = $null; $doc.Current = ''
    $doc.Scroll.ScrollToTop()
    if ($null -eq $Plan) { return }
    if (-not $doc.ReadOnly) { Request-WtPlanEditor }
    $doc.Numbers = Get-WtWorkplanNumbers $Plan
    $doc.ShownDate = [string]$Plan.date; $doc.ShownNumbers = $doc.Numbers
    $styles = Get-WtStyleDictionary
    [void]$doc.Flow.Children.Add($styles['Plan.SignTable'].LoadContent())

    $info = New-WtPlanFrame
    foreach ($pair in $script:infoRows) {
        $row = $styles['Plan.Row4'].LoadContent()
        if (-not $info.Rows.Children.Count) { $row.BorderThickness = [System.Windows.Thickness]::new(0) }
        for ($i = 0; $i -lt 2; $i++) {
            $field = $pair[$i]
            $row.FindName("L$($i + 1)").Text = $script:specs[$field].Label
            [void](New-WtPlanCell $field $script:specs[$field] $row.FindName("S$($i + 1)") '' $script:specs[$field].Label)
        }
        [void]$info.Rows.Children.Add($row)
    }
    $more = New-WtPlanFrame
    $kindRow = $styles['Plan.Row2'].LoadContent()
    $kindRow.BorderThickness = [System.Windows.Thickness]::new(0)
    $kindRow.FindName('L1').Text = '작업 구분'
    $kindRow.FindName('S1').Child = New-WtPlanKindRow
    [void]$more.Rows.Children.Add($kindRow)
    foreach ($field in 'reason', 'impact', 'prepare') { Add-WtPlanFieldRow $more.Rows $field }

    [void]$doc.Flow.Children.Add((New-WtText '작업 계획' 'Plan.SectionTitle'))
    $steps = New-WtPlanFrame
    $doc.Steps = $steps.Rows
    [void]$steps.Rows.Children.Add($styles['Plan.StepHeadRow'].LoadContent())
    $doc.Building = $true
    for ($i = 0; $i -lt [Math]::Min($script:firstRows, $Plan.steps.Count); $i++) { Add-WtPlanNextRow }
    if ($doc.Built -ge $Plan.steps.Count) { Complete-WtPlanBuild } else { Request-WtPlanBuild }
}

function New-WtPlanFrame {
    $frame = [System.Windows.Controls.Border]::new(); Set-WtStyle $frame 'Plan.Frame'
    $rows = [System.Windows.Controls.StackPanel]::new()
    $frame.Child = $rows
    [void]$script:doc.Flow.Children.Add($frame)
    @{ Frame = $frame; Rows = $rows }
}

function Add-WtPlanFieldRow($Rows, [string]$Field) {
    $row = (Get-WtStyleDictionary)['Plan.Row2'].LoadContent()
    if (-not $Rows.Children.Count) { $row.BorderThickness = [System.Windows.Thickness]::new(0) }
    $row.FindName('L1').Text = $script:specs[$Field].Label
    [void](New-WtPlanCell $Field $script:specs[$Field] $row.FindName('S1') '' $script:specs[$Field].Label)
    [void]$Rows.Children.Add($row)
}

# 작업 구분 줄: 정기 · 긴급 · 기타(고르면 내용 칸) / 작업 번호 / 계획 판
function New-WtPlanKindRow {
    $doc = $script:doc
    $row = (Get-WtStyleDictionary)['Plan.KindRow'].LoadContent()
    $doc.Kinds = @(for ($i = 0; $i -lt 3; $i++) {
            $button = $row.FindName("K$($i + 1)")
            $button.Tag = $script:kinds[$i]
            $face = New-WtStack Horizontal
            $glyph = New-WtText '' 'Plan.KindGlyph'
            foreach ($x in $glyph, (New-WtText $script:kinds[$i] 'Plan.KindText')) { [void]$face.Children.Add($x) }
            $button.Content = $face
            $button.IsEnabled = -not $doc.ReadOnly
            [System.Windows.Automation.AutomationProperties]::SetName($button, $script:kinds[$i])
            $button
        })
    foreach ($pair in @('kindText', 'KindSlot'), @('number', 'NumberSlot'), @('version', 'VersionSlot')) {
        [void](New-WtPlanCell $pair[0] $script:specs[$pair[0]] $row.FindName($pair[1]) '' $script:specs[$pair[0]].Label)
    }
    Update-WtPlanKinds
    $row
}

function Update-WtPlanKinds {
    $kind = [string]$script:doc.Plan.fields.kind
    foreach ($button in $script:doc.Kinds) {
        $on = $kind -ceq $button.Tag
        $button.IsChecked = $on
        $button.Content.Children[0].Text = [string][char]$(if ($on) { 0xE73A } else { 0xE739 })
    }
    $script:doc.Cells['kindText'].Slot.Visibility = if ($kind -ceq '기타') { 'Visible' } else { 'Collapsed' }
}

# ---- 단계 줄 -----------------------------------------------------------------------------------

function New-WtPlanRow($Step) {
    $root = (Get-WtStyleDictionary)['Plan.StepRow'].LoadContent()
    $row = @{ Id = $Step.id; Root = $root; No = $root.FindName('No'); Mark = $root.FindName('Mark'); Number = $root.FindName('Number'); Phase = $root.FindName('Phase'); Text = ''; Step = $Step }
    $root.Tag = $row
    $row.No.Tag = $Step.id; $row.Phase.Tag = $Step.id
    if ($script:doc.ReadOnly) { Set-WtStyle $row.No 'Plan.StepNoLocked'; Set-WtStyle $row.Phase 'Plan.PhaseLocked' }
    $script:doc.Rows[$Step.id] = $row
    foreach ($part in 'time', 'body', 'who') {
        $spec = $script:stepParts[$part]
        [void](New-WtPlanCell "$($Step.id)/$part" $spec $root.FindName([string][char]::ToUpperInvariant($part[0]) + $part.Substring(1)) $Step.id $spec.Label)
    }
    $row
}

# 번호 · 구간을 쓴다. 바뀐 줄만 손댄다
function Set-WtPlanRowHead($Row, $Step, [int]$Number) {
    $text = "$Number $($Step.phase)"
    if ($Row.Text -ceq $text) { return }
    $Row.Text = $text
    $Row.Number.Text = [string]$Number
    $Row.Phase.Content = $Step.phase
    [System.Windows.Automation.AutomationProperties]::SetName($Row.No, "${Number}단계")
    [System.Windows.Automation.AutomationProperties]::SetName($Row.Phase, "${Number}단계 구간 $($Step.phase)")
    foreach ($part in 'time', 'body', 'who') {
        $cell = $script:doc.Cells["$($Step.id)/$part"]
        [System.Windows.Automation.AutomationProperties]::SetName($cell.Button, "${Number}단계 $($cell.Label)")
    }
}

function Add-WtPlanNextRow {
    $doc = $script:doc
    $step = $doc.Plan.steps[$doc.Built]
    $row = New-WtPlanRow $step
    $doc.Built++
    Set-WtPlanRowHead $row $step $doc.Built
    [void]$doc.Steps.Children.Add($row.Root)
}

# 남은 단계는 한가할 때 나눠 그린다. 늘 맨 아래에 붙이므로 보던 자리(스크롤 위치)는 그대로다
function Request-WtPlanBuild { [void]$script:doc.Root.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanBuild }) }
function Step-WtPlanBuild {
    $doc = $script:doc
    if (-not $doc.Building -or $null -eq $doc.Plan) { return }
    $budget = Get-WtUiWorkBudget
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    do {
        if ($doc.Built -ge $doc.Plan.steps.Count) { Complete-WtPlanBuild; return }
        Add-WtPlanNextRow
    } while ($watch.ElapsedMilliseconds -lt $budget.Milliseconds)
    Request-WtPlanBuild
}
# 남은 것을 모두 그린다 (그 단계로 가야 할 때 · 순서가 바뀔 때). 중단 및 원복 계획은 단계를 다 그린 뒤에 붙인다
function Complete-WtPlanBuild {
    $doc = $script:doc
    if (-not $doc.Building) { return }
    while ($doc.Built -lt $doc.Plan.steps.Count) { Add-WtPlanNextRow }
    $doc.Building = $false
    Update-WtPlanNoSteps
    $title = New-WtText '중단 및 원복 계획' 'Plan.SectionTitle'
    [void]$doc.Flow.Children.Add($title)
    $tail = New-WtPlanFrame
    foreach ($field in $script:tailFields) { Add-WtPlanFieldRow $tail.Rows $field }
    $doc.Tail = $tail.Frame
}

function Update-WtPlanNoSteps {
    $doc = $script:doc
    $note = @($doc.Steps.Children | Where-Object { $_.Tag -ceq 'empty' })[0]
    if ($doc.Plan.steps.Count) { if ($note) { $doc.Steps.Children.Remove($note) } return }
    if ($note) { return }
    $box = [System.Windows.Controls.Border]::new(); Set-WtStyle $box 'Plan.RowLine'; $box.Tag = 'empty'
    $box.Child = New-WtText '단계가 없습니다.' 'Plan.NoSteps'
    [void]$doc.Steps.Children.Add($box)
}

# ---- 칸 그리기 ----------------------------------------------------------------------------------

# 칸의 저장한 글(줄 목록). body는 첫 줄이 단계 이름이다
function Get-WtPlanCellLines($Cell) {
    $plan = $script:doc.Plan
    if (-not $Cell.Step) {
        $text = if ($Cell.Key -ceq 'title') { [string]$plan.title } else { [string]$plan.fields.($Cell.Key) }
        return , $text.Split("`n")
    }
    $step = $plan.steps[$script:doc.Numbers[$Cell.Step] - 1]
    if ($Cell.Kind -eq 'body') { return , (@([string]$step.title) + @(foreach ($line in $step.lines) { [string]$line.text })) }
    , ([string]$step.($Cell.Key.Substring($Cell.Key.IndexOf('/') + 1))).Split("`n")
}

function Get-WtPlanCellStep($Cell) { if ($Cell.Step) { $script:doc.Plan.steps[$script:doc.Numbers[$Cell.Step] - 1] } }

# 보이는 글이 바뀌었는지 가려내는 표식: 저장한 글 + (자리표가 있으면) 작업 일자 · 가리키는 단계의 번호 + 명령 표시 + 오류 자리
function Get-WtPlanCellSign($Cell, [string]$Text) {
    $doc = $script:doc
    $extra = ''
    if ($Cell.Tokens -and $Text.Contains('{')) {
        $extra = [string]$doc.Plan.date
        foreach ($match in $script:stepRef.Matches($Text)) { $id = $match.Groups[1].Value; $extra += ",$(if ($doc.Numbers.ContainsKey($id)) { $doc.Numbers[$id] } else { '-' })" }
    }
    if ($Cell.Kind -eq 'body') { foreach ($line in (Get-WtPlanCellStep $Cell).lines) { if ($line.command -is [bool]) { $extra += "|$($line.text.Length)$($line.command)" } } }
    $bad = $doc.Bad[$Cell.Key]
    if ($bad) { $extra += '!'; foreach ($range in $bad) { $extra += "$($range[0]):$($range[1]):$($range[2])," } }
    $found = $doc.Found[$Cell.Key]
    if ($found) { $extra += '?'; foreach ($range in $found) { $extra += "$($range[0]):$($range[1]):$($range[2]):$($range[3])," } }
    "$Text`n$extra"
}

function Set-WtPlanCellView($Cell, [switch]$IfChanged) {
    $doc = $script:doc
    if ($Cell.Kind -eq 'date') {
        $state = Get-WtPlanDateState
        $sign = "$($state.Text)|$($state.Error)"
        if ($IfChanged -and $Cell.Sign -ceq $sign) { return }
        $Cell.Sign = $sign
        $doc.Draws++
        Set-WtPlanDateView $Cell $state
        return
    }
    $lines = Get-WtPlanCellLines $Cell
    $text = $lines -join "`n"
    $sign = Get-WtPlanCellSign $Cell $text
    if ($IfChanged -and $Cell.Sign -ceq $sign) { return }
    $Cell.Sign = $sign
    $Cell.Live = [System.Collections.Generic.List[object]]::new()   # 값이 바뀌는 조각 @(Run, 저장한 글)
    # 번호 · 작업 일자가 바뀌었을 때 다시 볼 칸인지
    $Cell.HasRef = $Cell.Tokens -and $text.Contains('{단계:')
    $Cell.HasDate = $Cell.Tokens -and ($text.Contains('{작업') -or $text.Contains('{요일'))
    $doc.Draws++
    $styles = $script:styles
    $hasTokens = $Cell.Tokens -and ($text.Contains('{') -or $text.Contains('['))
    $hasBad = $doc.Bad.ContainsKey($Cell.Key) -or $doc.Found.ContainsKey($Cell.Key)
    $body = $Cell.Kind -eq 'body'
    $steps = if ($body) { (Get-WtPlanCellStep $Cell).lines } else { $null }
    $panel = if ($body) { [System.Windows.Controls.StackPanel]::new() } else { $null }
    $block = $null; $style = ''
    for ($i = 0; $i -lt $lines.Length; $i++) {
        $raw = $lines[$i]
        if ($body) {
            if (-not $i -and -not $raw.Length) { continue }   # 이름이 빈 단계
            $want = if (-not $i) { 'Plan.StepName' } elseif (Test-WtPlanCommandLine $steps[$i - 1] $raw) { 'Plan.Code' } else { 'Plan.Text' }
        } else { $want = if ($Cell.Inline) { 'Plan.KindText' } else { 'Plan.Text' } }
        if ($want -cne $style) {
            $style = $want
            $block = [System.Windows.Controls.TextBlock]::new()
            $block.Style = $styles[$want]
            if ($Cell.Center) { $block.TextAlignment = 'Center' }
            if ($body) { [void]$panel.Children.Add($block) }
        } else { [void]$block.Inlines.Add([System.Windows.Documents.LineBreak]::new()) }
        if ($hasBad -or ($hasTokens -and ($raw.Contains('{') -or $raw.Contains('[')))) { Add-WtPlanRuns $block $raw $Cell $i; continue }
        $run = [System.Windows.Documents.Run]::new($raw)
        $run.Tag = @($i, 0, $raw.Length, 'text')
        [void]$block.Inlines.Add($run)
    }
    $Cell.Button.Content = if ($body) { $panel } else { $block }
}

# 명령 줄인지. 같은 글은 앞서 본 것을 쓴다
function Test-WtPlanCommandLine($Line, [string]$Text) {
    if ($Line.command -is [bool]) { return $Line.command }
    $known = $false
    if ($script:commands.TryGetValue($Text, [ref]$known)) { return $known }
    if ($script:commands.Count -gt 5000) { $script:commands.Clear() }
    $known = [bool](Test-WtWorkplanCommand $Text)
    $script:commands[$Text] = $known
    $known
}

# 한 줄의 글 조각을 넣는다. 조각(Run)의 Tag = 줄 · 저장한 글에서의 시작 · 길이 · 종류 (누른 자리를 커서로, 우클릭을 빈칸으로 잇는 데 쓴다)
function Add-WtPlanRuns($Block, [string]$Raw, $Cell, [int]$Line) {
    $doc = $script:doc
    $marks = @(foreach ($range in $doc.Bad[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), 'Plan.Run.Bad') } })
    # 찾은 자리가 오류 자리와 겹치면 찾은 자리로 보인다
    $found = @(foreach ($range in $doc.Found[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), $(if ($range[3]) { 'Plan.Run.FoundNow' } else { 'Plan.Run.Found' })) } })
    $pieces = if ($Cell.Tokens -and ($Raw.Contains('{') -or $Raw.Contains('['))) { Split-WtWorkplanText $Raw $doc.Plan $doc.Numbers } else { [pscustomobject]@{ Kind = 'text'; Text = $Raw; Raw = $Raw } }
    $at = 0
    foreach ($piece in $pieces) {
        $end = $at + $piece.Raw.Length
        if ($piece.Kind -ceq 'blank' -and -not $found.Count) { [void](Add-WtPlanRun $Block $piece.Text 'Plan.Run.Blank' @($Line, $at, $piece.Raw.Length, 'blank')) }
        elseif ($piece.Kind -cne 'text' -and $piece.Kind -cne 'blank') {
            $name = switch ($piece.Kind) { 'site' { 'Plan.Run.Site' } 'missing' { 'Plan.Run.Bad' } default { 'Plan.Run.Chip' } }
            $run = Add-WtPlanRun $Block $piece.Text $name @($Line, $at, $piece.Raw.Length, $piece.Kind)
            if ($piece.Kind -ne 'site') { $Cell.Live.Add(@($run, $piece.Raw)) }
        } else {
            $blank = $piece.Kind -ceq 'blank'
            $ranges = $found
            if (-not $blank) { $ranges = $marks + $found }
            $from = $at
            if (-not $Raw.Length) { [void](Add-WtPlanRun $Block '' '' @($Line, 0, 0, 'text')) }
            while ($from -lt $end) {
                # 다음 경계까지가 한 조각이다. 뒤의 것이 앞의 것을 덮는다(오류 → 찾은 자리)
                $to = $end; $style = if ($blank) { 'Plan.Run.Blank' } else { '' }
                foreach ($range in $ranges) {
                    if ($range[1] -le $from -or $range[0] -ge $end) { continue }
                    if ($range[0] -gt $from) { $to = [Math]::Min($to, $range[0]); continue }
                    $style = $range[2]; $to = [Math]::Min($to, $range[1])
                }
                # 빈칸의 조각은 빈칸 전체의 자리를 든다(우클릭 · 누른 자리가 빈칸을 안다). 함수를 부르지 않고 바로 만든다(줄마다 여럿이다)
                $run = [System.Windows.Documents.Run]::new($Raw.Substring($from, $to - $from))
                if ($style) { $run.Style = $script:styles[$style] }
                if ($blank) { $run.Tag = @($Line, $at, $piece.Raw.Length, 'blank') } else { $run.Tag = @($Line, $from, ($to - $from), 'text') }
                [void]$Block.Inlines.Add($run)
                $from = $to
            }
        }
        $at = $end
    }
}
function Add-WtPlanRun($Block, [string]$Text, [string]$Style, [object[]]$Tag) {
    $run = [System.Windows.Documents.Run]::new($Text)
    if ($Style) { $run.Style = $script:styles[$Style] }
    $run.Tag = $Tag
    [void]$Block.Inlines.Add($run)
    $run
}

# 글은 그대로이고 단계 번호 · 작업 일자만 바뀐 칸: 그 조각의 글만 바꾼다
function Update-WtPlanCellLive($Cell) {
    $doc = $script:doc
    foreach ($pair in $Cell.Live) {
        $piece = @(Split-WtWorkplanText $pair[1] $doc.Plan $doc.Numbers)[0]
        $run = $pair[0]
        if ($run.Text -cne $piece.Text) { $run.Text = $piece.Text }
        if ($run.Tag[3] -cne $piece.Kind) { $run.Style = $script:styles[$(if ($piece.Kind -eq 'missing') { 'Plan.Run.Bad' } else { 'Plan.Run.Chip' })]; $run.Tag = @($run.Tag[0], $run.Tag[1], $run.Tag[2], $piece.Kind) }
    }
    $Cell.Sign = Get-WtPlanCellSign $Cell ((Get-WtPlanCellLines $Cell) -join "`n")
}

# ---- 작업 일자 칸 -------------------------------------------------------------------------------

# 칸에 보일 글과 오류. 못 읽은 글이 남아 있으면 그 글을 보인다(저장한 날짜는 그대로다)
function Get-WtPlanDateState([string]$Draft = $script:doc.DateText) {
    $plan = $script:doc.Plan
    if ($Draft) { return @{ Text = $Draft; Error = (Get-WtPlanDateProblem $Draft); Date = $null } }
    $date = ConvertFrom-WtDateText $plan.date
    if ($null -eq $date) { return @{ Text = ''; Error = ''; Date = $null } }
    $today = (Get-WtPlanDocToday).Date
    $late = $date -lt $today -and (Get-WtWorkplanGroup $plan $today) -ne 'past'
    @{ Text = "$($plan.date) ($(Format-WtDate $date 'ddd'))"; Error = $(if ($late) { "$(($today - $date).Days)일 지난 날짜입니다." } else { '' }); Date = $date }
}

# 읽지 못한 작업 일자 글의 이유. 칸의 오른쪽에 같이 보이므로 짧게
function Get-WtPlanDateProblem([string]$Text) { if ((ConvertFrom-WtWorkplanDateInput $Text (Get-WtPlanDocToday)).Shaped) { '없는 날짜입니다.' } else { '날짜가 아닙니다.' } }

function Set-WtPlanDateView($Cell, $State) {
    $Cell.Date.Text.Text = $State.Text
    $Cell.Date.Error.Text = $State.Error
    $shown = if ($State.Error) { 'Visible' } else { 'Collapsed' }
    $Cell.Date.Frame.Visibility = $shown; $Cell.Date.Side.Visibility = $shown
}

# 고치는 동안: 읽은 날짜면 요일과 지난 날짜 오류를 바로 보인다. 못 읽는 글은 닫을 때 알린다(-Strict).
# 해 없는 날짜는 칠 때의 오늘(Session.Today)로 읽는다: 자정을 넘겨 닫아도 보던 날짜다. 지난 날짜인지는 지금의 오늘로 본다
function Update-WtPlanDateEdit($Session, [switch]$Strict) {
    $today = (Get-WtPlanDocToday).Date
    $read = ConvertFrom-WtWorkplanDateInput $Session.Box.Text $Session.Today
    $message = ''
    if ($null -ne $read.Date) {
        $past = $read.Date -lt $today -and -not ($script:doc.Plan.builds.Count -gt 0)
        if ($past) { $message = "$(($today - $read.Date).Days)일 지난 날짜입니다." }
        $Session.Weekday.Text = "($(Format-WtDate $read.Date 'ddd'))"
    } else {
        $Session.Weekday.Text = ''
        if ($Strict -and -not $read.Empty) { $message = Get-WtPlanDateProblem $Session.Box.Text }
    }
    $Session.Error.Text = $message
    $Session.Side.Visibility = if ($message) { 'Visible' } else { 'Collapsed' }
    Set-WtStyle $Session.Frame $(if ($message) { 'Plan.EditFrame.Error' } else { 'Plan.EditFrame' })
    $read
}

# ---- 문서 갱신 ----------------------------------------------------------------------------------

function Set-WtPlanDocPlan($Plan) { $script:doc.Plan = $Plan; $script:doc.Numbers = Get-WtWorkplanNumbers $Plan }

# 같은 계획서가 바뀌었다. -Only: 그 칸들만 본다(칸 하나를 고쳤을 때). 아니면 모든 칸의 보이는 글을 견준다.
# 열린 칸은 손대지 않는다(닫을 때 다시 그린다)
function Update-WtPlanDocument($Plan, [string[]]$Only) {
    $doc = $script:doc
    if ($doc.Building -and -not $Only) { Complete-WtPlanBuild }
    # 바깥에서 없앤 단계의 칸이 열려 있다. 친 글이 있으면 부르는 쪽이 단계를 남기므로 여기 온 것은 열어만 둔 칸이다
    if (-not $Only -and $doc.Edit -and $doc.Edit.Cell.Step -and -not @($Plan.steps | Where-Object id -CEQ $doc.Edit.Cell.Step).Count) { Close-WtPlanCell -Silent }
    $doc.Plan = $Plan
    $doc.Numbers = Get-WtWorkplanNumbers $Plan
    if ($Only) {
        foreach ($key in $Only) {
            $cell = $doc.Cells[$key]
            if (-not $cell) { continue }
            Set-WtPlanCellView $cell -IfChanged
            if ($cell.Step) { $doc.Rows[$cell.Step].Step = Get-WtPlanCellStep $cell }
            elseif ($key -ceq 'date' -and $doc.Edit -and $doc.Edit.Cell.Kind -eq 'date') { [void](Update-WtPlanDateEdit $doc.Edit) }   # 날이 바뀌었다
        }
        if ($Only -ccontains 'kindText') { Update-WtPlanKinds }
        return
    }
    # 없어진 단계의 줄을 빼고, 새 단계 · 옮긴 단계의 줄만 제자리에 넣는다
    foreach ($id in @($doc.Rows.Keys)) {
        if ($doc.Numbers.ContainsKey($id)) { continue }
        $doc.Steps.Children.Remove($doc.Rows[$id].Root)
        [void]$doc.Rows.Remove($id)
        foreach ($part in 'time', 'body', 'who') { $doc.Cells.Remove("$id/$part") }
    }
    Update-WtPlanNoSteps
    if (-not $doc.Drag) { Hide-WtPlanHandles }   # 줄 자리가 바뀔 수 있다. 마우스가 움직이면 다시 놓는다
    for ($i = 0; $i -lt $Plan.steps.Count; $i++) {
        $step = $Plan.steps[$i]
        $row = $null
        if (-not $doc.Rows.TryGetValue($step.id, [ref]$row)) { $row = New-WtPlanRow $step }
        $place = $i + 1   # 0은 머리 줄
        $now = $doc.Steps.Children.IndexOf($row.Root)
        if ($now -gt $place -and $doc.Edit -and $doc.Edit.Cell.Step -ceq $step.id) {
            # 열린 칸의 줄은 떼지 않는다(떼면 포커스 · 조합을 잃는다). 앞의 줄을 빼 두면 제 차례에 다시 들어간다
            while (-not [object]::ReferenceEquals($doc.Steps.Children[$place], $row.Root)) { $doc.Steps.Children.RemoveAt($place) }
        } elseif ($now -ne $place) {
            if ($now -ge 0) { $doc.Steps.Children.RemoveAt($now) }
            $doc.Steps.Children.Insert($place, $row.Root)
        }
        Set-WtPlanRowHead $row $step $place
    }
    $doc.Built = $Plan.steps.Count
    # 계획서 객체는 바뀐 단계만 새것이다. 같은 단계 객체의 칸은 번호 · 작업 일자를 쓰는 칸만 다시 본다.
    # 앞 계획서가 아니라 화면에 그린 것과 견준다(초안이 계획서를 먼저 바꿨어도 그리지 않은 것을 놓치지 않게)
    $dateMoved = $doc.ShownDate -cne [string]$Plan.date
    $oldNumbers = $doc.ShownNumbers
    $numbersMoved = $oldNumbers.Count -ne $doc.Numbers.Count
    if (-not $numbersMoved) { foreach ($id in $doc.Numbers.Keys) { if (-not $oldNumbers.ContainsKey($id) -or $oldNumbers[$id] -ne $doc.Numbers[$id]) { $numbersMoved = $true; break } } }
    foreach ($cell in $doc.Cells.Values) {
        if ($cell.Step) {
            $same = [object]::ReferenceEquals($doc.Rows[$cell.Step].Step, $Plan.steps[$doc.Numbers[$cell.Step] - 1])
            if ($same) {
                if (($numbersMoved -and $cell.HasRef) -or ($dateMoved -and $cell.HasDate)) { Update-WtPlanCellLive $cell }
                continue
            }
        }
        Set-WtPlanCellView $cell -IfChanged
    }
    foreach ($step in $Plan.steps) { $doc.Rows[$step.id].Step = $step }
    $doc.ShownDate = [string]$Plan.date; $doc.ShownNumbers = $doc.Numbers
    if ($doc.Current -and -not $doc.Numbers.ContainsKey($doc.Current)) { Set-WtPlanCurrent '' }
    Update-WtPlanKinds
    if ($doc.Edit) { if ($doc.Edit.Cell.Slot.Visibility -eq 'Visible') { Update-WtPlanSessionNumbers $doc.Edit } else { Close-WtPlanCell } }
}

function Get-WtPlanIssueKey($Issue) {
    if (-not $Issue.Step) { return [string]$Issue.Field }
    "$($Issue.Step)/$(if ($Issue.Field -cin 'title', 'lines') { 'body' } else { $Issue.Field })"
}
function Get-WtPlanIssueLine($Issue) { if ($Issue.Field -ceq 'lines' -and $Issue.Step) { [int]$Issue.Line + 1 } else { [int]$Issue.Line } }

# 오류인 자리(지난 계획서 날짜 · 없는 단계 · 틀린 요일)를 오류 바탕으로 칠한다. 달라진 칸만 다시 그린다
function Set-WtPlanDocIssues([object[]]$Issues) {
    $doc = $script:doc
    $bad = @{}
    foreach ($issue in $Issues) {
        if ($issue.Level -cne 'error' -or $null -eq $issue.Start -or $issue.Length -le 0) { continue }
        $key = Get-WtPlanIssueKey $issue
        if (-not $bad.ContainsKey($key)) { $bad[$key] = [System.Collections.Generic.List[object]]::new() }
        $bad[$key].Add(@((Get-WtPlanIssueLine $issue), [int]$issue.Start, [int]$issue.Length))
    }
    foreach ($key in @($bad.Keys)) { $bad[$key] = @($bad[$key] | Sort-Object { $_[0] }, { $_[1] }) }
    $old = $doc.Bad
    $doc.Bad = $bad
    foreach ($key in @(@($old.Keys) + @($bad.Keys) | Sort-Object -Unique)) { $cell = $doc.Cells[$key]; if ($cell) { Set-WtPlanCellView $cell -IfChanged } }
    if ($doc.Cells.Contains('date')) { Set-WtPlanCellView $doc.Cells['date'] -IfChanged }
}

# 찾은 자리(WorkplanData의 Find-WtWorkplanText, 화면 순서)를 칠한다. $At: 지금 자리(-1이면 없음).
# 칸 하나를 다시 그리는 데 10~20ms라, 바뀐 칸 가운데 보이는 칸은 바로 · 나머지는 한가할 때 나눠 칠한다. -Later: 보이는 칸도 나중에(곧 다시 그릴 때)
function Set-WtPlanDocFound([object[]]$Hits, [int]$At, [switch]$Later) {
    $doc = $script:doc
    $found = @{}
    for ($i = 0; $i -lt $Hits.Count; $i++) {
        $hit = $Hits[$i]
        if (-not $found.ContainsKey($hit.Key)) { $found[$hit.Key] = [System.Collections.Generic.List[object]]::new() }
        $list = $found[$hit.Key]
        $last = $null
        if ($list.Count) { $last = $list[$list.Count - 1] }
        # 맞붙은 자리는 하나로 칠한다(글자 하나씩 찾으면 조각이 너무 많다)
        if ($i -ne $At -and $last -and -not $last[3] -and $last[0] -eq $hit.Line -and $last[1] + $last[2] -eq $hit.Start) { $last[2] += $hit.Length; continue }
        $list.Add(@($hit.Line, $hit.Start, $hit.Length, ($i -eq $At)))
    }
    foreach ($map in $doc.Found, $found) { foreach ($key in $map.Keys) { [void]$doc.FoundWait.Add($key) } }
    $doc.Found = $found
    if (-not $Later) {
        foreach ($key in @($doc.FoundWait)) {
            $cell = $doc.Cells[$key]
            if ($cell -and -not (Test-WtPlanCellShown $cell)) { continue }
            [void]$doc.FoundWait.Remove($key)
            if ($cell) { Set-WtPlanCellView $cell -IfChanged }
        }
    }
    Request-WtPlanFoundCells
}
function Request-WtPlanFoundCells {
    $doc = $script:doc
    if ($doc.FoundAsked -or -not $doc.FoundWait.Count) { return }
    $doc.FoundAsked = $true
    [void]$doc.Root.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
            $doc = $script:doc
            $doc.FoundAsked = $false
            $budget = (Get-WtUiWorkBudget).Milliseconds
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            foreach ($key in @($doc.FoundWait)) {
                [void]$doc.FoundWait.Remove($key)
                $cell = $doc.Cells[$key]
                if ($cell) { Set-WtPlanCellView $cell -IfChanged }
                if ($watch.ElapsedMilliseconds -ge $budget) { break }
            }
            Request-WtPlanFoundCells
        })
}
# 칸이 지금 보기 안에 걸쳐 있는지
function Test-WtPlanCellShown($Cell) {
    $scroll = $script:doc.Scroll
    if (-not $Cell.Slot.IsVisible -or $Cell.Slot.Visibility -ne 'Visible') { return $false }
    $top = $Cell.Slot.TranslatePoint([System.Windows.Point]::new(0, 0), $scroll).Y
    $top -lt $scroll.ViewportHeight -and $top + $Cell.Slot.ActualHeight -gt 0
}

# 지금 자리(칠한 조각)가 보이게 스크롤한다. 칸은 열지 않는다
function Show-WtPlanFound($Hit) {
    $doc = $script:doc
    if (-not $doc.Cells.Contains($Hit.Key)) { Complete-WtPlanBuild }
    $cell = $doc.Cells[$Hit.Key]
    if (-not $cell -or $cell.Slot.Visibility -ne 'Visible') { return }
    if ($cell.Step) { Set-WtPlanCurrent $cell.Step }
    [void]$doc.FoundWait.Remove($Hit.Key)
    Set-WtPlanCellView $cell -IfChanged
    $doc.Root.UpdateLayout()
    foreach ($block in @(if ($cell.Button.Content -is [System.Windows.Controls.TextBlock]) { $cell.Button.Content } else { $cell.Button.Content.Children })) {
        foreach ($run in $block.Inlines) {
            if ($run -isnot [System.Windows.Documents.Run] -or -not $run.Tag -or $run.Tag[0] -ne $Hit.Line -or $run.Style -ne $script:styles['Plan.Run.FoundNow']) { continue }
            $rect = $run.ContentStart.GetCharacterRect('Forward')
            if ($rect.IsEmpty) { continue }
            $y = $block.TranslatePoint([System.Windows.Point]::new(0, $rect.Y), $doc.Scroll).Y
            $room = $doc.Scroll.ViewportHeight - $doc.Room
            if ($y -lt 8) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $y - 48) }
            elseif ($y + $rect.Height -gt $room) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $y + $rect.Height - $room + 48) }
            return
        }
    }
}
# 포커스가 있는 칸의 키(보는 칸 · 단계의 번호 · 구간). 없으면 빈 글
function Get-WtPlanFocusKey {
    $focus = [System.Windows.Input.Keyboard]::FocusedElement
    $cell = Get-WtPlanButtonCell $focus
    if ($cell) { return $cell.Key }
    $id = Find-WtPlanStepId $focus
    if ($id) { "$id/time" } else { '' }
}

# 그 칸(없으면 제목)의 보는 단추에 포커스를 둔다
function Set-WtPlanCellFocus([string]$Key) {
    $doc = $script:doc
    if (-not $doc.Plan) { return }
    if ($Key -and -not $doc.Cells.Contains($Key)) { Complete-WtPlanBuild }
    $cell = if ($Key -and $doc.Cells.Contains($Key) -and $doc.Cells[$Key].Slot.Visibility -eq 'Visible') { $doc.Cells[$Key] } else { $doc.Cells['title'] }
    $doc.Quiet = $true
    try { [void]$cell.Button.Focus() } finally { $doc.Quiet = $false }
}

# ---- 누른 자리 ----------------------------------------------------------------------------------

# 보는 칸에서 누른 자리 → @{ Line; Offset(저장한 글에서의 자리); Kind · Start · Length(누른 조각) }. 글이 없으면 $null
function Get-WtPlanHit($Cell, [System.Windows.Point]$Point) {
    $blocks = @(if ($Cell.Button.Content -is [System.Windows.Controls.TextBlock]) { $Cell.Button.Content } elseif ($Cell.Button.Content -is [System.Windows.Controls.Panel]) { $Cell.Button.Content.Children })
    if (-not $blocks.Count -or $Cell.Kind -eq 'date') { return }
    $best = $null; $bestGap = [double]::PositiveInfinity
    foreach ($block in $blocks) {
        try { $at = $Cell.Button.TranslatePoint($Point, $block) } catch { return }
        $gap = if ($at.Y -lt 0) { - $at.Y } elseif ($at.Y -gt $block.ActualHeight) { $at.Y - $block.ActualHeight } else { 0 }
        if ($gap -lt $bestGap) { $best = @{ Block = $block; Point = $at }; $bestGap = $gap }
    }
    try { $pointer = $best.Block.GetPositionFromPoint($best.Point, $true) } catch { return }
    if ($null -eq $pointer) { return }
    $run = $pointer.Parent -as [System.Windows.Documents.Run]
    $inRun = 0
    if ($run) { $inRun = $run.ContentStart.GetOffsetToPosition($pointer) }
    else {
        $run = $pointer.GetAdjacentElement('Backward') -as [System.Windows.Documents.Run]
        if ($run) { $inRun = $run.Text.Length } else { $run = $pointer.GetAdjacentElement('Forward') -as [System.Windows.Documents.Run] }
    }
    if (-not $run -or -not $run.Tag) { return }
    $line, $start, $length, $kind = $run.Tag
    $offset = if ($kind -eq 'text') { $start + [Math]::Min($inRun, $length) } elseif ($inRun * 2 -gt $run.Text.Length) { $start + $length } else { $start }
    # Over: 글자 바로 위를 눌렀다(글 오른쪽 빈 자리면 가장 가까운 글자일 뿐이다)
    @{ Line = $line; Offset = $offset; Kind = $kind; Start = $start; Length = $length; Over = $null -ne $best.Block.GetPositionFromPoint($best.Point, $false) }
}

# 보는 칸(단추)이면 그 칸
function Get-WtPlanButtonCell($Element) { if ($Element -is [System.Windows.Controls.Button] -and $Element.Tag -is [hashtable] -and $Element.Tag.ContainsKey('Slot')) { $Element.Tag } }

# 지금 포커스 이동이 Tab(Shift+Tab)으로 온 것인지. 검사가 바꿔 끼운다
function Test-WtPlanTabbed { [System.Windows.Input.Keyboard]::IsKeyDown([System.Windows.Input.Key]::Tab) -and -not ([int](Get-WtKeyModifiers) -band -bnot [int][System.Windows.Input.ModifierKeys]::Shift) }

# 요소가 고치는 칸(과 그 칸의 메뉴 · 달력 · 자동 완성) 안인지
function Test-WtPlanInside($Element, $Session) {
    $node = $Element
    while ($node) {
        if ([object]::ReferenceEquals($node, $Session.Root) -or [object]::ReferenceEquals($node, $Session.Menu)) { return $true }
        if ($Session.Suggest -and [object]::ReferenceEquals($node, $Session.Suggest.Popup.Child)) { return $true }
        if ($Session.Picker -and [object]::ReferenceEquals($node, $Session.Picker.Popup.Child)) { return $true }
        $parent = $null
        if ($node -is [System.Windows.Media.Visual]) { $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($node) }
        if (-not $parent -and $node -is [System.Windows.DependencyObject]) { $parent = [System.Windows.LogicalTreeHelper]::GetParent($node) }
        $node = $parent
    }
    $false
}

# 요소가 든 단계의 id. 단계 밖이면 ''
function Find-WtPlanStepId($Element) {
    $node = $Element
    while ($node) {
        if ($node -is [System.Windows.FrameworkElement] -and $node.Tag -is [hashtable] -and $node.Tag.ContainsKey('Phase') -and $node.Tag.Id) { return [string]$node.Tag.Id }
        $parent = $null
        if ($node -is [System.Windows.Media.Visual]) { $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($node) }
        if (-not $parent -and $node -is [System.Windows.DependencyObject]) { $parent = [System.Windows.LogicalTreeHelper]::GetParent($node) }
        $node = $parent
    }
    ''
}
function Set-WtPlanCurrent([string]$Id) {
    if ($script:doc.Current -ceq $Id) { return }
    foreach ($pair in @($script:doc.Current, 'Collapsed'), @($Id, 'Visible')) { if ($pair[0] -and $script:doc.Rows.ContainsKey($pair[0])) { $script:doc.Rows[$pair[0]].Mark.Visibility = $pair[1] } }
    $script:doc.Current = $Id
    Invoke-WtPlanOn 'Step' $Id
}

# ---- 칸 열기 · 닫기 -----------------------------------------------------------------------------

# Tab으로 옮겨 다니는 차례. 'kind:n'은 작업 구분 단추다
function Get-WtPlanOrder {
    foreach ($field in $script:headFields) {
        if ($field -ceq 'kindText') { 0..2 | ForEach-Object { "kind:$_" } }
        if ($field -cne 'kindText' -or [string]$script:doc.Plan.fields.kind -ceq '기타') { $field }
    }
    foreach ($step in $script:doc.Plan.steps) { foreach ($part in 'time', 'body', 'who') { "$($step.id)/$part" } }
    $script:tailFields
}

<#
칸을 고치는 칸으로 바꾼다. 열려 있던 칸은 먼저 닫는다. 열었으면 $true
  -At: @{ Line; Offset } 저장한 글에서의 자리에 커서, @{ Line; Offset; Length } 그만큼 고름, 'all' 모두 고름, 없으면 글 끝
#>
function Open-WtPlanCell([string]$Key, $At, [switch]$NoFocus) {
    $doc = $script:doc
    if ($doc.ReadOnly -or $null -eq $doc.Plan) { return $false }
    if ($doc.Edit) {
        # 이미 열려 있으면 그대로 두고, 커서를 둘 자리를 주었을 때만 닫고 다시 연다
        if ($doc.Edit.Cell.Key -ceq $Key -and $null -eq $At) { if (-not $NoFocus) { [void]$doc.Edit.Box.Focus() }; return $true }
        Close-WtPlanCell
    }
    if (-not $doc.Cells.Contains($Key)) { Complete-WtPlanBuild }
    $cell = $doc.Cells[$Key]
    if (-not $cell -or $cell.Slot.Visibility -ne 'Visible') { return $false }   # 기타가 아닐 때의 기타 내용
    Set-WtPlanCurrent $cell.Step
    $isDate = $cell.Kind -eq 'date'
    $root = if ($isDate) { (Get-WtStyleDictionary)['Plan.DateEditor'].LoadContent() } else { Get-WtPlanEditor }
    $session = @{ Cell = $cell; Root = $root; Box = $root.FindName('Box'); Frame = $root.FindName('Frame'); Marks = $root.FindName('Marks'); Title = $null; Text = $null
        Base = $null; Opened = $null; Last = $null; OpenedText = ''; Objects = $null; Before = ''; Composing = $false; Refilter = $false; Renumber = $false; Renumbering = $false; Canceled = $false; Picking = $false; Today = (Get-WtPlanDocToday).Date; TypedAt = 0L
        Closing = $false; Closed = $false; Final = $null; Suggest = $null; Dismissed = -1; Menu = $null; Insert = $null; Picker = $null; MarksQueued = $false; Touched = $false }
    $box = $session.Box
    $many = $cell.Kind -in 'many', 'body'
    if (-not $isDate) { Set-WtStyle $box $(if ($cell.Inline) { 'Plan.BoxInline' } elseif ($many) { 'Plan.Box' } else { 'Plan.BoxOne' }) }
    if ($cell.Center) { $box.TextAlignment = 'Center' }
    if ($cell.Hint) {
        $hint = $root.FindName('Hint')
        $hint.Text = $cell.Hint
        if ($cell.Center) { $hint.HorizontalAlignment = 'Center'; $hint.TextAlignment = 'Center'; $hint.TextWrapping = 'Wrap' }   # 좁은 칸은 두 줄로
        [System.Windows.Automation.AutomationProperties]::SetHelpText($box, $cell.Hint)
    }
    $box.Tag = $session
    $number = if ($cell.Step) { "$($doc.Numbers[$cell.Step])단계 " } else { '' }
    [System.Windows.Automation.AutomationProperties]::SetName($box, "$number$($cell.Label)")
    Initialize-WtPlanSession $session
    $doc.Edit = $session
    $box.MinWidth = if ($cell.Inline) { [Math]::Max(72, $cell.Button.ActualWidth + 8) } else { 0 }
    $cell.Slot.Child = $root
    Add-WtPlanBoxHandlers $session
    if ($isDate) {
        foreach ($name in 'Side', 'Error', 'Weekday', 'Pick') { $session[$name] = $root.FindName($name) }
        $session.Pick.Tag = $session
        $session.Pick.Add_Click({ param($s, $e) Open-WtPlanPicker $s.Tag })
        [void](Update-WtPlanDateEdit $session -Strict:([bool]$doc.DateText))
    }
    Set-WtPlanBoxCaret $session $At
    if (-not $NoFocus) {
        if (-not $box.IsVisible) { $doc.Root.UpdateLayout() }   # 문서가 막 보이게 된 때(첫 계획서)는 배치해야 포커스를 받는다
        [void]$box.Focus()
    }
    Request-WtPlanMarks $session
    Request-WtPlanCaret $session
    Request-WtPlanEditor
    $true
}

# 다음에 열 글 칸을 미리 만들어 둔다. 입력기는 글 칸이 배치된 뒤에야 붙어서, 연 때 만들면 Tab 뒤 바로 친 한글의 첫 글자가 빠진다
function Request-WtPlanEditor {
    $doc = $script:doc
    if ($doc.Spare -or $doc.SpareAsked) { return }
    $doc.SpareAsked = $true
    [void]$doc.Root.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ContextIdle, [Action]{
            $doc = $script:doc
            $doc.SpareAsked = $false
            if ($doc.Spare) { return }
            $doc.Spare = (Get-WtStyleDictionary)['Plan.Editor'].LoadContent()
            [void]$doc.SpareHost.Children.Add($doc.Spare)
        })
}
function Get-WtPlanEditor {
    $doc = $script:doc
    $spare = $doc.Spare
    if (-not $spare) { return (Get-WtStyleDictionary)['Plan.Editor'].LoadContent() }
    $doc.Spare = $null
    $doc.SpareHost.Children.Clear()
    $spare
}

# 열린 칸의 글을 정하고, 닫을 때 되돌릴 짝(번호 ↔ 단계 id, 줄의 명령 표시)을 든다
function Initialize-WtPlanSession($Session) {
    $doc = $script:doc
    $cell = $Session.Cell
    $lines = if ($cell.Kind -eq 'date') { @() } else { Get-WtPlanCellLines $cell }
    $text = switch ($cell.Kind) {
        'date' { if ($doc.DateText) { $doc.DateText } else { [string]$doc.Plan.date } }
        'body' {
            $step = Get-WtPlanCellStep $cell
            $Session.Title = ConvertTo-WtWorkplanEdit -Plan $doc.Plan -Text ([string]$step.title)
            $Session.Text = ConvertTo-WtWorkplanEdit -Plan $doc.Plan -Lines @($step.lines)
            $Session.Objects = [object[]](@($null) + @($Session.Text.Lines))   # 0은 단계 이름 줄
            if ($step.lines.Count) { "$($Session.Title.Text)`n$($Session.Text.Text)" } else { $Session.Title.Text }
        }
        default {
            $stored = $lines -join "`n"
            if ($cell.Tokens) { $Session.Text = ConvertTo-WtWorkplanEdit -Plan $doc.Plan -Text $stored; $Session.Text.Text } else { $stored }
        }
    }
    $Session.OpenedText = [string]$text
    # 미리 둔 글 칸은 화면에 있어서 글을 넣는 것도 실행 취소에 남는다(Ctrl+Z로 칸이 비게 된다). 넣는 동안 끈다
    $Session.Box.IsUndoEnabled = $false
    $Session.Box.Text = $Session.OpenedText.Replace("`n", "`r`n")
    $Session.Box.IsUndoEnabled = $true
    $Session.Before = $Session.Box.Text
    $Session.Base = Get-WtPlanCellValue $cell
    $Session.Opened = $Session.Base; $Session.Last = $Session.Base
}

# 계획서에 저장된 칸의 값: 글, body는 @{ Title; Lines }. 없는 단계면 $null
function Get-WtPlanValueAt($Plan, [string]$Key) {
    if ($Key -ceq 'title') { return [string]$Plan.title }
    if ($Key -ceq 'date') { return [string]$Plan.date }
    $cut = $Key.IndexOf('/')
    if ($cut -lt 0) { return [string]$Plan.fields.$Key }
    $id = $Key.Substring(0, $cut); $part = $Key.Substring($cut + 1)
    foreach ($step in $Plan.steps) {
        if ($step.id -cne $id) { continue }
        if ($part -ceq 'body') { return @{ Title = [string]$step.title; Lines = @($step.lines) } }
        return [string]$step.$part
    }
}
function Get-WtPlanCellValue($Cell) { Get-WtPlanValueAt $script:doc.Plan $Cell.Key }
function Get-WtPlanValueKey($Value) {
    if ($Value -is [hashtable]) { return "$($Value.Title)`n$(ConvertTo-Json -InputObject @($Value.Lines) -Depth 8 -Compress)" }
    [string]$Value
}
# $From에서 $To로 달라진 조각만: body는 @{ Title · Lines } 중 달라진 것, 나머지는 글. 같으면 $null.
# 단계 상세는 이름과 줄을 따로 본다(바깥에서 이름만, 여기서 줄만 고쳤으면 둘 다 남게)
function Get-WtPlanChange($From, $To) {
    if ($To -isnot [hashtable]) { if ([string]$From -cne [string]$To) { return [string]$To }; return }
    $part = @{}
    if ([string]$From.Title -cne [string]$To.Title) { $part.Title = $To.Title }
    if ((Get-WtPlanValueKey @{ Title = ''; Lines = $From.Lines }) -cne (Get-WtPlanValueKey @{ Title = ''; Lines = $To.Lines })) { $part.Lines = @($To.Lines) }
    if ($part.Count) { $part }
}

# 고치는 칸의 글 → 저장할 값. 작업 일자는 읽지 못하면 $null이다
function ConvertFrom-WtPlanBox($Session, [string]$BoxText) {
    $text = $BoxText.Replace("`r`n", "`n").Replace("`r", "`n")
    switch ($Session.Cell.Kind) {
        'date' {
            $read = ConvertFrom-WtWorkplanDateInput $text $Session.Today
            if ($read.Empty) { return '' }
            if ($null -eq $read.Date) { return $null }
            return ConvertTo-WtDateText $read.Date
        }
        'body' {
            $cut = $text.IndexOf("`n")
            $head = if ($cut -lt 0) { $text } else { $text.Substring(0, $cut) }
            $rest = if ($cut -lt 0) { '' } else { $text.Substring($cut + 1) }
            $objects = [object[]]::new([Math]::Max(0, $Session.Objects.Count - 1))
            if ($objects.Count) { [Array]::Copy($Session.Objects, 1, $objects, 0, $objects.Count) }
            # 이름 아래 빈 줄 하나도 줄이다
            $lines = if ($cut -lt 0) { @() } elseif ($rest.Length) { ConvertFrom-WtWorkplanEdit $Session.Text $rest $objects }
            else {
                $blank = if ($objects.Count -and $null -ne $objects[0]) { Copy-WtItem $objects[0] } else { [pscustomobject]@{ text = '' } }
                if ([string]$blank.text) { Set-WtField $blank 'text' '' }
                if ($blank.command -is [bool] -and $blank.command -eq (Test-WtWorkplanCommand '')) { $blank.PSObject.Properties.Remove('command') }
                $blank
            }
            return @{ Title = (ConvertFrom-WtWorkplanEdit $Session.Title $head); Lines = @($lines) }
        }
        default {
            if ($Session.Cell.Kind -eq 'one' -and -not $Session.OpenedText.Contains("`n")) { $text = $text.Replace("`n", ' ') }   # 저장된 글이 여러 줄이면 그대로 둔다
            if ($Session.Cell.Tokens) { return ConvertFrom-WtWorkplanEdit $Session.Text $text }
            return $text
        }
    }
}

# 열린 칸에서 앞서 넣은 뒤로 바뀐 것. 칸 · 커서 · 조합을 건드리지 않는다. 없으면 $null.
# 작업 일자는 주지 않는다: 치다 만 날짜(2026-12-3)가 저장되지 않게 닫을 때만 넣는다
function Get-WtPlanDraft {
    $session = $script:doc.Edit
    if (-not $session -or $session.Closing -or -not $session.Touched -or $session.Cell.Kind -eq 'date') { return }
    $value = ConvertFrom-WtPlanBox $session $session.Box.Text
    $change = Get-WtPlanChange $session.Last $value
    if ($null -eq $change) { return }
    $last = $session.Last
    $session.Last = $value
    @{ Key = $session.Cell.Key; Value = $change; Last = $last }
}

function Test-WtPlanDateOpen { [bool]($script:doc.Edit -and $script:doc.Edit.Cell.Kind -eq 'date') }
# 작업 일자 칸에 아직 넣지 않은 글이 있다(못 읽는 글 포함)
function Test-WtPlanDateTyping {
    $session = $script:doc.Edit
    if (-not $session -or $session.Cell.Kind -ne 'date' -or $session.Box.Text -ceq $session.OpenedText) { return $false }
    $value = ConvertFrom-WtPlanBox $session $session.Box.Text
    $null -eq $value -or $value -cne $session.Last
}

<#
창이 뒤로 갔다(포커스가 아무 데도 없음): 작업 일자 칸은 열어 둔 채, 다 친 날짜면 닫은 것처럼 넣을 것 @{ Value; Opened; Last }을 준다.
  다 친 날짜: 더 이어 칠 수 없고(2026-12-3 · 12/1은 치는 중일 수 있다) 마지막으로 친 지 1초가 지난 것. 아직 1초 전이면 @{ Wait = $true }
  준 뒤에는 그 날짜에서 새로 연 것으로 본다: Esc는 그 날짜로, 실행 취소 한 번이 그 앞 날짜로 돌아간다
#>
function Use-WtPlanDateBehind {
    $session = $script:doc.Edit
    if ($null -ne [System.Windows.Input.Keyboard]::FocusedElement -or -not (Test-WtPlanDateTyping)) { return }
    if (-not (Test-WtWorkplanDateWhole $session.Box.Text $session.Today)) { return }
    if ([Environment]::TickCount64 - $session.TypedAt -lt 1000) { return @{ Wait = $true } }
    $done = @{ Wait = $false; Value = (ConvertFrom-WtPlanBox $session $session.Box.Text); Opened = $session.Opened; Last = $session.Last }
    $session.Base = $done.Value; $session.Opened = $done.Value; $session.Last = $done.Value
    $session.OpenedText = $session.Box.Text
    $done
}

# 열린 칸 @{ Key; Step; Base(처음 글의 값); Touched(친 글이 있다) }. 없으면 $null
function Get-WtPlanOpenCell {
    $session = $script:doc.Edit
    if (-not $session) { return }
    $touched = if ($session.Composing) { $true }
    elseif ($session.Cell.Kind -eq 'date') { Test-WtPlanDateTyping }
    else { $null -ne (Get-WtPlanChange $session.Base (ConvertFrom-WtPlanBox $session $session.Box.Text)) }
    @{ Key = $session.Cell.Key; Step = $session.Cell.Step; Kind = $session.Cell.Kind; Base = $session.Base; Touched = $touched }
}

# 바깥에서 바뀐 것을 합쳤다($Old → $New: 파일에 있던 것 → 지금 파일의 것). 열린 글은 그대로 두고, Esc · 실행 취소가 되돌릴 값만 바깥 값으로 맞춘다
function Sync-WtPlanSession($Old, $New) {
    $session = $script:doc.Edit
    if (-not $session) { return }
    $was = Get-WtPlanValueAt $Old $session.Cell.Key; $now = Get-WtPlanValueAt $New $session.Cell.Key
    if ($null -eq $was -or $null -eq $now) { return }
    $theirs = Get-WtPlanChange $was $now
    if ($null -eq $theirs) { return }
    if ($theirs -is [hashtable]) {
        $next = @{ Title = $session.Opened.Title; Lines = $session.Opened.Lines }
        foreach ($name in $theirs.Keys) { $next[$name] = $theirs[$name] }
        $session.Opened = $next
    } else { $session.Opened = $theirs }
}

# 단계 순서가 바뀌었다(합치기): 열린 글의 {n단계}를 같은 단계의 새 번호로 다시 쓴다. 조합 중이면 끝난 뒤에 한다.
# 번호를 쓰지 않는 글이어도 되돌리기(Ctrl+Z)로 옛 번호가 돌아오면 다른 단계를 가리키므로 칸 안의 되돌리기를 비운다
function Update-WtPlanSessionNumbers($Session) {
    if ($Session.Closed) { return }
    $doc = $script:doc
    $cell = $Session.Cell
    if ($cell.Step -and $doc.Numbers.ContainsKey($cell.Step)) { [System.Windows.Automation.AutomationProperties]::SetName($Session.Box, "$($doc.Numbers[$cell.Step])단계 $($cell.Label)") }
    $edits = @(foreach ($edit in $Session.Title, $Session.Text) { if ($edit) { $edit } })
    if (-not $edits.Count) { return }
    $ids = @(foreach ($step in $doc.Plan.steps) { $step.id })
    if (($edits[0].Ids -join ' ') -ceq ($ids -join ' ')) { $Session.Renumber = $false; return }
    if ($Session.Composing) { $Session.Renumber = $true; return }
    $Session.Renumber = $false
    $box = $Session.Box
    $moves = @(Get-WtWorkplanEditMoves $edits[0] $box.Text $doc.Plan)
    foreach ($edit in $edits) { $edit.Ids = $ids }
    if ($moves.Count) {
        # 커서 · 고른 글은 같은 글자에 둔다
        $spots = @(foreach ($at in $box.SelectionStart, ($box.SelectionStart + $box.SelectionLength)) {
                $shift = 0
                foreach ($move in $moves) {
                    if ($at -ge $move.Start + $move.Length) { $shift += $move.Text.Length - $move.Length }
                    elseif ($at -gt $move.Start) { $shift += $move.Start + $move.Text.Length - $at }
                }
                $at + $shift
            })
        $Session.Renumbering = $true
        $box.BeginChange()
        try {
            for ($i = $moves.Count - 1; $i -ge 0; $i--) { $box.Select($moves[$i].Start, $moves[$i].Length); $box.SelectedText = $moves[$i].Text }
            $box.Select($spots[0], $spots[1] - $spots[0])
        } finally { $box.EndChange(); $Session.Renumbering = $false }
    }
    $box.IsUndoEnabled = $false; $box.IsUndoEnabled = $true
    if ($Session.Suggest -and $Session.Suggest.Open) { Update-WtPlanSuggest $Session }
    Request-WtPlanMarks $Session
}

<#
열린 칸을 닫는다. 값이 바뀌었으면 On.Commit, Esc(-Cancel)면 On.Cancel로 열 때의 값과 버린 값을 알린다.
  -Focus: 닫은 뒤 그 칸(보는 단추)에 포커스. 글을 읽기 전에 포커스를 먼저 옮겨 한글 조합을 끝낸다
  -Silent: 값을 알리지 않는다(바깥에서 없앤 단계의 열어만 둔 칸)
#>
function Close-WtPlanCell([switch]$Cancel, [switch]$Focus, [switch]$Silent) {
    $doc = $script:doc
    $session = $doc.Edit
    if (-not $session -or $session.Closing) { return }
    $session.Closing = $true
    $cell = $session.Cell
    Hide-WtPlanSuggest $session
    if ($session.Picker) { Set-WtPlanPopup $session.Picker.Popup $false }
    $hadFocus = $session.Box.IsKeyboardFocusWithin
    if ($hadFocus) { [System.Windows.Input.Keyboard]::ClearFocus() }
    $text = $session.Box.Text
    $session.Final = $text
    $session.Canceled = [bool]($Cancel -or $Silent)
    $doc.Edit = $null
    $session.Closed = $true
    $value = ConvertFrom-WtPlanBox $session $text
    if ($cell.Kind -eq 'date' -and -not $Silent) { $doc.DateText = if ($null -eq $value -and -not $Cancel) { $text.Trim() } else { '' }; Invoke-WtPlanOn 'DateText' $doc.DateText }
    if ([object]::ReferenceEquals($cell.Slot.Child, $session.Root)) { $cell.Slot.Child = $cell.View }
    try {
        if (-not $Silent -and ($Cancel -or $null -ne $value)) {
            $last = $session.Last
            # 글을 쳤거나(처음과 다름) 앞서 넣은 초안과 다르면 알린다(쳤다가 도로 지운 글이 초안으로 남지 않게)
            $typed = $null -ne $value -and $null -ne (Get-WtPlanChange $session.Base $value)
            if ($Cancel) { if ($typed -or $null -ne (Get-WtPlanChange $last $session.Opened)) { Invoke-WtPlanOn 'Cancel' $cell.Key, $session.Opened, $value, $last, $session.Base } }
            elseif ($typed -or $null -ne (Get-WtPlanChange $last $value)) { $session.Last = $value; Invoke-WtPlanOn 'Commit' $cell.Key, $value, $session.Opened, $last }
        }
        if ($doc.Cells.Contains($cell.Key)) { Set-WtPlanCellView $cell -IfChanged }
        # 포커스가 아무 데도 없으면 단축키가 화면에 오지 않는다. 갈 곳을 정하지 않은 닫기는 그 칸에 둔다
        if (($Focus -or ($hadFocus -and $null -eq [System.Windows.Input.Keyboard]::FocusedElement)) -and $cell.Button.IsVisible -and $doc.Cells.Contains($cell.Key)) {
            $doc.Quiet = $true   # Tab으로 닫는 중이어도 다시 열지 않는다
            try { [void]$cell.Button.Focus() } finally { $doc.Quiet = $false }
        }
    } finally { Invoke-WtPlanOn 'Closed' }
}

# 닫은 뒤에 글이 더 들어왔다(조합이 늦게 확정됨). 버리지 않고 그 칸에 다시 넣는다. Esc로 버린 칸에는 넣지 않는다
function Complete-WtPlanLateText($Session) {
    $doc = $script:doc
    $cell = $Session.Cell
    if (-not $Session.Closed -or $Session.Canceled -or $Session.Box.Text -ceq $Session.Final -or -not $doc.Cells.Contains($cell.Key) -or -not [object]::ReferenceEquals($doc.Cells[$cell.Key], $cell)) { return }
    if ($doc.Edit -and $doc.Edit.Cell.Key -ceq $cell.Key) { return }
    $before = Get-WtPlanValueKey (ConvertFrom-WtPlanBox $Session $Session.Final)
    $Session.Final = $Session.Box.Text
    $value = ConvertFrom-WtPlanBox $Session $Session.Final
    if ($null -eq $value -or (Get-WtPlanValueKey (Get-WtPlanCellValue $cell)) -cne $before) { return }
    $last = $Session.Last
    $Session.Last = $value
    Invoke-WtPlanOn 'Commit' $cell.Key, $value, $Session.Opened, $last
    Set-WtPlanCellView $cell -IfChanged
}

# 다음(앞) 칸을 연다. 끝이면 이 칸만 닫는다
function Move-WtPlanCell([int]$Step) {
    $doc = $script:doc
    if (-not $doc.Edit) { return }
    $cell = $doc.Edit.Cell
    # 맨 뒤 단계의 담당에서 Tab이면 새 단계를 더한다(Word 표처럼). 그 단계가 비어 있으면 다음 표로 간다
    if ($Step -gt 0 -and $cell.Step -and $cell.Key -ceq "$($cell.Step)/who" -and $doc.Plan.steps[$doc.Plan.steps.Count - 1].id -ceq $cell.Step) {
        Close-WtPlanCell -Focus
        $last = Get-WtPlanCellStep $cell
        if ($last -and -not (Test-WtPlanEmptyStep $last)) { Invoke-WtPlanOn 'Act' 'insert', @{ After = $cell.Step; Cell = 'time' }; return }
    }
    $order = @(Get-WtPlanOrder)
    $at = [array]::IndexOf($order, $cell.Key) + $Step
    if ($at -lt 0 -or $at -ge $order.Count) {
        # 처음 · 끝 칸에서는 문서 밖으로 나간다(칸에 두면 다음 Tab이 그 칸을 다시 연다)
        Close-WtPlanCell -Focus
        [void]$cell.Button.MoveFocus([System.Windows.Input.TraversalRequest]::new($(if ($Step -gt 0) { 'Next' } else { 'Previous' })))
        return
    }
    if ($order[$at].StartsWith('kind:')) { Close-WtPlanCell; [void]$doc.Kinds[[int]$order[$at].Substring(5)].Focus(); return }
    [void](Open-WtPlanCell $order[$at] -At 'all')
}
# 담당(바로 위에서 이어받음)과 구간 말고는 아무것도 없는 단계인지
function Test-WtPlanEmptyStep($Step) { [string]::IsNullOrWhiteSpace("$($Step.title)$($Step.time)$(@($Step.lines | ForEach-Object { [string]$_.text }) -join '')") }

# 커서를 둔다. 저장한 글에서의 자리를 고치는 글의 자리로 바꾼다
function Set-WtPlanBoxCaret($Session, $At) {
    $box = $Session.Box
    # 빈칸뿐인 칸은 어느 길로 열어도 모두 고른다(바로 치면 바뀐다). 글 사이의 빈칸은 그 위를 눌러 연 때만 고른다
    if ($script:onlyBlank.IsMatch($box.Text)) { $box.SelectAll(); return }
    if ($At -is [hashtable] -and $At.Kind -ceq 'blank' -and $At.Over) { $At = @{ Line = $At.Line; Offset = $At.Start; Select = $At.Length } }
    if ($At -is [string] -and $At -ceq 'all') {
        if ($Session.Cell.Kind -in 'one', 'date') { $box.SelectAll() } else { $box.CaretIndex = $box.Text.Length }
        return
    }
    if ($At -isnot [hashtable] -or $Session.Cell.Kind -eq 'date') { $box.CaretIndex = $box.Text.Length; return }
    $start = Get-WtPlanBoxIndex $Session $At.Line $At.Offset
    if ($At.ContainsKey('Select')) { $end = Get-WtPlanBoxIndex $Session $At.Line ($At.Offset + $At.Select) -After; $box.Select($start, [Math]::Max(0, $end - $start)) } else { $box.Select($start, 0) }
}
function Get-WtPlanBoxIndex($Session, [int]$Line, [int]$Offset, [switch]$After) {
    $stored = Get-WtPlanCellLines $Session.Cell
    $shown = $Session.Box.Text -split "`r`n"
    $row = [Math]::Max(0, [Math]::Min($Line, $shown.Count - 1))
    $index = 0
    for ($i = 0; $i -lt $row; $i++) { $index += $shown[$i].Length + 2 }
    $inLine = if ($row -lt $stored.Length -and $Session.Cell.Tokens) { ConvertTo-WtWorkplanEditOffset $stored[$row] $Offset $script:doc.Numbers -After:$After } else { $Offset }
    $index + [Math]::Max(0, [Math]::Min($inLine, $shown[$row].Length))
}

# ---- 고치는 칸의 입력 ---------------------------------------------------------------------------

function Add-WtPlanBoxHandlers($Session) {
    $box = $Session.Box
    $box.Add_PreviewKeyDown({ param($s, $e) Invoke-WtPlanBoxKey $s.Tag $e })
    $box.Add_TextChanged({ param($s, $e) Invoke-WtPlanBoxChanged $s.Tag $e })
    $box.Add_SelectionChanged({ param($s, $e) if ($s.Tag.Suggest -and $s.Tag.Suggest.Open -and -not $s.Tag.Composing) { Update-WtPlanSuggest $s.Tag } })
    # 보통 글자에도 시작 이벤트가 온다(시작 → 입력). 조합 중에는 입력(확정)이 오거나 조합 글자가 비워질(취소) 때까지 참이다
    [System.Windows.Input.TextCompositionManager]::AddPreviewTextInputStartHandler($box, [System.Windows.Input.TextCompositionEventHandler]{ param($s, $e) $s.Tag.Composing = $true })
    [System.Windows.Input.TextCompositionManager]::AddPreviewTextInputUpdateHandler($box, [System.Windows.Input.TextCompositionEventHandler]{ param($s, $e) if ($e.TextComposition.CompositionText.Length) { $s.Tag.Composing = $true } else { Stop-WtPlanComposing $s.Tag } })
    $box.AddHandler([System.Windows.Input.TextCompositionManager]::PreviewTextInputEvent, [System.Windows.Input.TextCompositionEventHandler]{ param($s, $e) Stop-WtPlanComposing $s.Tag }, $true)
    $box.Add_LostKeyboardFocus({ param($s, $e) $s.Tag.Composing = $false; Invoke-WtPlanBoxLeave $s.Tag $e.NewFocus })
    $box.Add_PreviewMouseWheel({ param($s, $e) $e.Handled = $true; $script:doc.Scroll.ScrollToVerticalOffset($script:doc.Scroll.VerticalOffset - $e.Delta / 120 * 48) })
    # 포커스를 받을 때 칸 전체를 보이려고 스크롤하면 긴 칸에서 보던 자리가 튄다. 커서가 있는 줄만 보이게 한다
    $box.Add_RequestBringIntoView({ param($s, $e) if ([object]::ReferenceEquals($e.OriginalSource, $s)) { if (-not $s.Tag.CaretCall) { $e.Handled = $true } } else { $e.Handled = $true; Request-WtPlanCaret $s.Tag } })
    $box.Add_SizeChanged({ param($s, $e) Request-WtPlanMarks $s.Tag })
    if ($Session.Cell.Kind -in 'one', 'date') {
        # 한 줄 칸에 여러 줄을 붙여 넣으면 첫 줄 뒤를 버리지 않고 한 줄로 잇는다
        [System.Windows.DataObject]::AddPastingHandler($box, [System.Windows.DataObjectPastingEventHandler]{
                param($s, $e)
                $clip = $e.DataObject.GetData([System.Windows.DataFormats]::UnicodeText) -as [string]
                if (-not $clip -or $clip -notmatch '[\r\n]') { return }
                $e.CancelCommand()
                $s.SelectedText = ($clip.Trim("`r", "`n") -replace '\r\n|\r|\n', ' ')
                $s.Select($s.SelectionStart + $s.SelectionLength, 0)
            })
    }
    Add-WtPlanBoxMenu $Session
}

# 조합이 끝났다(확정 또는 취소). 글은 바로 뒤에 들어오므로 남은 일은 그 뒤에 한다
function Stop-WtPlanComposing($Session) {
    $Session.Composing = $false
    $Session.Refilter = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanComposition })
}

# 단계 상세: 줄마다 든 저장한 줄을 바뀐 글을 따라 옮긴다
function Update-WtPlanBoxObjects($Session, $Change) {
    $before = $Session.Before; $after = $Session.Box.Text
    $Session.Before = $after
    if ($null -eq $Session.Objects -or $Session.Renumbering) { return }   # 번호만 다시 쓰면 줄은 그대로다
    $one = if ($Change.Changes.Count -eq 1) { @($Change.Changes)[0] }
    if ($one -and $before.Length - $one.RemovedLength + $one.AddedLength -eq $after.Length -and $one.Offset + $one.RemovedLength -le $before.Length) { $offset = $one.Offset; $removed = $one.RemovedLength; $added = $one.AddedLength }
    else {
        # 여러 자리가 한꺼번에 바뀌면 처음부터 끝까지 다른 범위를 하나로 본다
        $offset = 0; $max = [Math]::Min($before.Length, $after.Length)
        while ($offset -lt $max -and $before[$offset] -eq $after[$offset]) { $offset++ }
        if ($offset -and $before[$offset - 1] -eq "`r") { $offset-- }
        $tail = 0
        while ($tail -lt $max - $offset -and $before[$before.Length - 1 - $tail] -eq $after[$after.Length - 1 - $tail]) { $tail++ }
        if ($tail -and $before[$before.Length - $tail] -eq "`n") { $tail-- }
        $removed = $before.Length - $offset - $tail; $added = $after.Length - $offset - $tail
    }
    $Session.Objects = Move-WtWorkplanEditObjects $Session.Objects $before $after $offset $removed $added
}

function Invoke-WtPlanBoxChanged($Session, $Change) {
    Update-WtPlanBoxObjects $Session $Change
    if ($Session.Closed) { Complete-WtPlanLateText $Session; return }
    # 넘긴 @ 앞의 글이 늘거나 줄면 그 자리도 같이 옮긴다
    if ($Session.Dismissed -ge 0) { foreach ($c in $Change.Changes) { if ($c.Offset -le $Session.Dismissed) { $Session.Dismissed += $c.AddedLength - $c.RemovedLength } } }
    if ($Session.Renumbering) { return }   # 번호만 다시 쓴 것은 고친 것이 아니다
    $Session.Touched = $true
    if ($Session.Cell.Kind -eq 'date') { $Session.Today = (Get-WtPlanDocToday).Date; $Session.TypedAt = [Environment]::TickCount64; [void](Update-WtPlanDateEdit $Session) }
    else {
        Request-WtPlanMarks $Session
        Request-WtPlanCaret $Session
        $added = @($Change.Changes | ForEach-Object AddedLength | Measure-Object -Maximum).Maximum
        if (-not $Session.Composing -and $Session.Cell.Tokens) { Update-WtPlanSuggest $Session -Typed:($added -le 2) }
    }
    Invoke-WtPlanOn 'Draft'
}

# 조합이 끝난 뒤: 미뤄 둔 번호 다시 쓰기 · 자리표 바탕 · @ 메뉴를 확정된 글로 맞춘다
function Complete-WtPlanComposition {
    $session = $script:doc.Edit
    if (-not $session -or $session.Composing) { return }
    $session.Refilter = $false
    if ($session.Cell.Kind -eq 'date') { return }
    if ($session.Renumber) { Update-WtPlanSessionNumbers $session }
    Request-WtPlanMarks $session
    if ($session.Cell.Tokens) { Update-WtPlanSuggest $session -Typed }
}

# 칸 밖으로 포커스가 나갔다. 창이 뒤로 갔을 뿐이면(새 포커스 없음) 열어 둔 채 저장만 한다
function Invoke-WtPlanBoxLeave($Session, $NewFocus) {
    if ($Session.Closing -or $Session.Closed -or $Session.Picking -or -not [object]::ReferenceEquals($script:doc.Edit, $Session)) { return }
    if ($null -eq $NewFocus -or ($Session.Menu -and $Session.Menu.IsOpen) -or (Test-WtPlanInside $NewFocus $Session)) { if ($Session.Renumber) { Update-WtPlanSessionNumbers $Session }; Invoke-WtPlanOn 'Save' $false; return }
    # 왼쪽 메뉴를 눌러 다른 화면으로 가면 포커스가 먼저 떠나 칸이 닫힌다. 돌아올 자리를 남긴다(Save-WtPlanPlace)
    $script:doc.Left = @{ Plan = [string]$script:doc.Plan.id; Key = $Session.Cell.Key; Caret = $Session.Box.CaretIndex; Tick = [Environment]::TickCount64 }
    Close-WtPlanCell
}

# 조합 중에 온 키: 입력기가 글자를 확정한 뒤에 할 일을 한다. 그사이 같은 키가 실제로 따로 오면 그쪽이 하고 여기서는 하지 않는다
function Add-WtPlanImePending($Session, [string]$Kind, $Key) {
    $script:imePending = @{ Session = $Session; Kind = $Kind; Key = $Key; Text = $Session.Box.Text }
    [void]$Session.Box.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanImePending })
}
function Complete-WtPlanImePending {
    $p = $script:imePending
    $script:imePending = $null
    if (-not $p -or -not [object]::ReferenceEquals($script:doc.Edit, $p.Session)) { return }
    $session = $p.Session
    switch ($p.Kind) {
        'close' { if (Test-WtPlanDateReady $session) { Close-WtPlanCell -Focus } }
        'next' { if (Test-WtPlanDateReady $session) { Move-WtPlanCell 1 } }
        'prev' { if (Test-WtPlanDateReady $session) { Move-WtPlanCell -1 } }
        'save' { Save-WtPlanCell $session }
        { $_ -in 'Up', 'Down' } { Complete-WtPlanComposition; if ($session.Suggest -and $session.Suggest.Open) { [void](Invoke-WtPlanSuggestKey $session $p.Key $false $false $false) } }
        'suggest' {
            # 확정된 글로 거른다. 고를 것이 있으면 입력기가 이어 넣은 줄바꿈 · 탭을 빼고 넣고, 없으면 글을 그대로 둔다(줄바꿈도)
            $box = $session.Box
            $i = $box.CaretIndex
            $cut = if ($box.Text.Length -le $p.Text.Length) { 0 } elseif ($i -ge 2 -and $box.Text.Substring($i - 2, 2) -ceq "`r`n") { 2 } elseif ($i -ge 1 -and $box.Text[$i - 1] -eq "`t") { 1 } else { 0 }
            $context = Get-WtPlanSuggestContext $session ($i - $cut)
            $items = if ($cut -and $context -and $context.Start -ne $session.Dismissed) { Get-WtPlanSuggestItems $session $context.Query }
            if ($items) { $box.Select($i - $cut, $cut); $box.SelectedText = ''; $box.Select($i - $cut, 0) }
            Complete-WtPlanComposition
            if ($session.Suggest -and $session.Suggest.Open) { Complete-WtPlanSuggest $session $session.Suggest.List.SelectedItem }
        }
    }
}

# Ctrl+S: 칸을 연 채 저장. 작업 일자는 닫을 때만 넣으므로 Enter처럼 닫는다(못 읽으면 칸에 남는다)
function Save-WtPlanCell($Session) {
    if ($Session.Cell.Kind -ne 'date') { Invoke-WtPlanOn 'Save' $true; return }
    if (Test-WtPlanDateReady $Session) { Close-WtPlanCell -Focus; Invoke-WtPlanOn 'Save' $true }
}

$script:modifierKeys = @('LeftShift', 'RightShift', 'LeftCtrl', 'RightCtrl', 'LeftAlt', 'RightAlt', 'LWin', 'RWin', 'CapsLock', 'HangulMode', 'HanjaMode', 'ImeConvert', 'ImeNonConvert', 'ImeModeChange')

function Invoke-WtPlanBoxKey($Session, $KeyArgs) {
    if ($KeyArgs.Handled -or $Session.Closed) { return }
    $mods = Get-WtKeyModifiers
    $ctrl = [bool]($mods -band [System.Windows.Input.ModifierKeys]::Control)
    $shift = [bool]($mods -band [System.Windows.Input.ModifierKeys]::Shift)
    $alt = [bool]($mods -band [System.Windows.Input.ModifierKeys]::Alt)
    $one = $Session.Cell.Kind -in 'one', 'date'
    if ($KeyArgs.Key -eq 'ImeProcessed') {
        $open = $Session.Suggest -and $Session.Suggest.Open
        $imeKey = $KeyArgs.ImeProcessedKey
        switch ($imeKey) {
            'Return' {
                if ($alt) { }
                elseif ($open -and -not $ctrl -and -not $shift) { Add-WtPlanImePending $Session 'suggest' $imeKey }
                elseif ($ctrl -or ($one -and -not $shift)) { Add-WtPlanImePending $Session 'close' $imeKey }
            }
            'Tab' { if (-not $ctrl -and -not $alt) { Add-WtPlanImePending $Session $(if ($open -and -not $shift) { 'suggest' } elseif ($shift) { 'prev' } else { 'next' }) $imeKey } }
            { $_ -in 'Up', 'Down' } { if ($open -and -not $ctrl -and -not $alt -and -not $shift) { Add-WtPlanImePending $Session ([string]$imeKey) $imeKey } }
            'S' { if ($ctrl -and -not $alt) { Add-WtPlanImePending $Session 'save' $imeKey } }
        }
        return
    }
    $key = if ($KeyArgs.Key -eq 'System') { $KeyArgs.SystemKey } else { $KeyArgs.Key }
    if ([string]$key -cnotin $script:modifierKeys) {
        # 입력기가 가져가지 않은 키가 왔으면 조합은 끝났다(취소를 알리지 않는 입력기). 거르기를 미뤄 뒀으면 키보다 먼저 한다
        if ($Session.Composing -and -not $ctrl -and -not $alt) { $Session.Composing = $false; $Session.Refilter = $true }
        if ($Session.Refilter) { Complete-WtPlanComposition }
        if ($script:imePending -and [object]::ReferenceEquals($script:imePending.Session, $Session) -and $script:imePending.Key -eq $key) { $script:imePending = $null }
    }
    $open = $Session.Suggest -and $Session.Suggest.Open
    if ($open -and (Invoke-WtPlanSuggestKey $Session $KeyArgs.Key $ctrl $shift $alt)) { $KeyArgs.Handled = $true; return }
    if ($Session.Cell.Kind -eq 'date' -and -not $ctrl -and -not $shift -and (($key -eq 'Down' -and $alt) -or ($key -eq 'F4' -and -not $alt))) { $KeyArgs.Handled = $true; Open-WtPlanPicker $Session; return }
    switch ($KeyArgs.Key) {
        'Escape' { if (-not $ctrl -and -not $alt) { $KeyArgs.Handled = $true; Close-WtPlanCell -Cancel -Focus } }
        'Return' {
            if ($alt -or (-not $ctrl -and (-not $one -or $shift))) { return }
            $KeyArgs.Handled = $true
            if (Test-WtPlanDateReady $Session) { Close-WtPlanCell -Focus }
        }
        'Tab' {
            if ($ctrl -or $alt) { return }
            $KeyArgs.Handled = $true
            if (Test-WtPlanDateReady $Session) { Move-WtPlanCell $(if ($shift) { -1 } else { 1 }) }
        }
        'S' { if ($ctrl -and -not $shift -and -not $alt) { $KeyArgs.Handled = $true; Save-WtPlanCell $Session } }
    }
}

# 작업 일자가 읽히면(또는 다른 칸이면) $true. 못 읽으면 칸에 오류를 보이고 글을 골라 다시 치게 한다
function Test-WtPlanDateReady($Session) {
    if ($Session.Cell.Kind -ne 'date') { return $true }
    $read = Update-WtPlanDateEdit $Session -Strict
    if ($read.Empty -or $null -ne $read.Date) { return $true }
    $Session.Box.SelectAll()
    $false
}

function Open-WtPlanPicker($Session) {
    if (-not $Session.Picker) {
        $Session.Picker = New-WtDayPicker $Session.Root.FindName('Picker') {
            param($date)
            $session = $script:doc.Edit
            if (-not $session -or $session.Cell.Kind -ne 'date') { return }
            $session.Box.Text = ConvertTo-WtDateText $date
            Close-WtPlanCell -Focus
        }
        $Session.Picker.Popup.PlacementTarget = $Session.Root
        $Session.Picker.Popup.Tag = $Session
        $Session.Picker.Popup.Add_Closed({ param($s, $e) if (-not $s.Tag.Closed -and -not $s.Tag.Closing) { [void]$s.Tag.Box.Focus() } })
    }
    $read = ConvertFrom-WtWorkplanDateInput $Session.Box.Text $Session.Today
    Open-WtDayPicker $Session.Picker $read.Date (Get-WtPlanDocToday)
}

# ---- 자리표 바탕 · 커서 자리 ---------------------------------------------------------------------

# 글이 바뀐 뒤 같은 그리기에서 맞춘다. 조합 중에는 배치를 재촉하지 않고 배치가 끝난 뒤에 잰다
function Request-WtPlanMarks($Session) {
    if ($Session.MarksQueued -or -not $Session.Marks -or $Session.Closed) { return }
    $Session.MarksQueued = $true
    $priority = if ($Session.Composing) { [System.Windows.Threading.DispatcherPriority]::Loaded } else { [System.Windows.Threading.DispatcherPriority]::DataBind }
    [void]$Session.Box.Dispatcher.BeginInvoke($priority, [Action]{ if ($script:doc.Edit -and $script:doc.Edit.MarksQueued) { Update-WtPlanMarks $script:doc.Edit } })
}
function Update-WtPlanMarks($Session) {
    $Session.MarksQueued = $false
    $canvas = $Session.Marks
    $box = $Session.Box
    if (-not $canvas) { return }
    $text = $box.Text
    if (-not $Session.Cell.Tokens -or $Session.Closed -or -not ($text.Contains('{') -or $text.Contains('['))) { $canvas.Children.Clear(); return }
    $used = 0
    $edit = if ($Session.Cell.Kind -eq 'body') { $Session.Title } else { $Session.Text }
    try {
        if (-not $Session.Composing) { $box.UpdateLayout() }
        foreach ($token in (Find-WtWorkplanEditTokens $edit $text)) {
            $style = switch ($token.Kind) { 'blank' { 'Plan.Mark.Blank' } 'site' { 'Plan.Mark.Site' } 'missing' { 'Plan.Mark.Bad' } default { 'Plan.Mark.Chip' } }
            # 자리표가 줄 끝에서 나뉘면 나뉜 줄마다 하나씩 그린다
            $from = $token.Start; $end = $token.Start + $token.Length
            while ($from -lt $end) {
                $rowLine = $box.GetLineIndexFromCharacterIndex($from)
                $stop = [Math]::Min($end, $box.GetCharacterIndexFromLineIndex($rowLine) + $box.GetLineLength($rowLine))
                if ($stop -le $from) { break }
                $left = $box.GetRectFromCharacterIndex($from)
                $right = $box.GetRectFromCharacterIndex($stop - 1, $true)
                if ($left.IsEmpty -or $right.IsEmpty) { $canvas.Children.Clear(); return }
                $mark = if ($used -lt $canvas.Children.Count) { $canvas.Children[$used] } else { $fresh = [System.Windows.Controls.Border]::new(); [void]$canvas.Children.Add($fresh); $fresh }
                $used++
                $mark.Style = $script:styles[$style]
                # 옆으로 밀린 한 줄 칸에서는 칸 밖으로 나간 만큼 그리지 않는다
                $x = [Math]::Max(0, $left.X - 1)
                $mark.Width = [Math]::Max(0, [Math]::Min($box.ActualWidth, $right.X + 1) - $x); $mark.Height = $left.Height
                [System.Windows.Controls.Canvas]::SetLeft($mark, $x); [System.Windows.Controls.Canvas]::SetTop($mark, $left.Y)
                $from = $stop
            }
        }
        if ($used -lt $canvas.Children.Count) { $canvas.Children.RemoveRange($used, $canvas.Children.Count - $used) }
    } catch { $canvas.Children.Clear() }
}

# 커서가 있는 줄을 보이게 한다 (배치가 끝난 뒤에)
function Request-WtPlanCaret($Session) {
    if ($Session.CaretQueued -or $Session.Closed) { return }
    $Session.CaretQueued = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Loaded, [Action]{ if ($script:doc.Edit -and $script:doc.Edit.CaretQueued) { Show-WtPlanCaret $script:doc.Edit } })
}
function Show-WtPlanCaret($Session) {
    $Session.CaretQueued = $false
    $Session.CaretCall = $true
    try {
        $rect = $Session.Box.GetRectFromCharacterIndex($Session.Box.CaretIndex)
        # 아래는 알림 줄(36)에 가리지 않을 만큼 더 보인다
        if (-not $rect.IsEmpty) { $Session.Box.BringIntoView([System.Windows.Rect]::new($rect.X, $rect.Y - 8, [Math]::Max(1, $rect.Width), $rect.Height + 8 + $script:doc.Room)) }
    } catch { } finally { $Session.CaretCall = $false }
}

# ---- @ 메뉴 ------------------------------------------------------------------------------------

# 커서 앞이 같은 줄의 @로 시작하는 글이면 @{ Start(@ 자리); Query }
function Get-WtPlanSuggestContext($Session, [int]$Caret = $Session.Box.CaretIndex) {
    $box = $Session.Box
    if ($box.SelectionLength) { return }
    $from = if ($Caret -gt 0) { $box.Text.LastIndexOf("`n", $Caret - 1) + 1 } else { 0 }
    $match = $script:suggestQuery.Match($box.Text.Substring($from, $Caret - $from))
    if ($match.Success) { @{ Start = $from + $match.Index; Query = $match.Groups[1].Value } }
}

# 고를 것: 자기를 뺀 단계 → 작업 일자 세 가지 → 현장 빈칸. 글을 더 치면 낱말이 모두 든 것만 남긴다
function Get-WtPlanSuggestItems($Session, [string]$Query) { , (Get-WtPlanInsertItems $Session.Text.Ids ([string]$Session.Cell.Step) $Query) }
function Get-WtPlanInsertItems([object[]]$Ids, [string]$Own, [string]$Query = '') {
    $doc = $script:doc
    $date = ConvertFrom-WtDateText $doc.Plan.date
    $show = { param($raw) @(Split-WtWorkplanText $raw $doc.Plan $doc.Numbers | ForEach-Object Text) -join '' }
    # 번호는 열린 글이 쓰는 순서(Ids)로 보인다. 합치기로 순서가 바뀌어도 글 · 메뉴 · 저장이 한 순서를 쓴다
    $byId = @{}
    foreach ($step in $doc.Plan.steps) { $byId[$step.id] = $step }
    $items = @(
        for ($i = 0; $i -lt $Ids.Count; $i++) {
            $step = $byId[$Ids[$i]]
            if (-not $step -or $step.id -ceq $Own) { continue }
            $name = if ([string]$step.title) { & $show ([string]$step.title) } else { '이름 없음' }
            [pscustomobject]@{ Label = $name; Note = "$($i + 1)단계"; Id = $step.id; Insert = ''; Line = $false; Fixed = $false }
        }
        foreach ($spec in @('작업 일자', '{작업일} ({요일})'), @('작업 일자, 파일 이름용', '{작업일8}'), @('작업 일자, 문장용', '{작업월일} ({요일})')) {
            [pscustomobject]@{ Label = $spec[0]; Note = $(if ($null -eq $date) { '작업 일자 없음' } else { & $show $spec[1] }); Id = ''; Insert = $spec[1]; Line = $false; Fixed = $true }
        }
        [pscustomobject]@{ Label = '현장에서 적을 빈칸'; Note = (& $show '{현장}'); Id = ''; Insert = '{현장}'; Line = $false; Fixed = $true }
    )
    $words = @($Query.Split(' ', [StringSplitOptions]::RemoveEmptyEntries))
    $items = @(foreach ($item in $items) {
            $hay = "$($item.Label) $($item.Note)"
            if (-not @($words | Where-Object { $hay.IndexOf($_, [StringComparison]::OrdinalIgnoreCase) -lt 0 }).Count) { $item }
        })
    for ($i = 1; $i -lt $items.Count; $i++) { if ($items[$i].Fixed -and -not $items[$i - 1].Fixed) { $items[$i].Line = $true } }
    , $items
}

# -Typed: 쳐서 바뀐 글(붙여 넣은 긴 글에서는 열지 않는다). 이미 열려 있으면 늘 다시 거른다
function Update-WtPlanSuggest($Session, [switch]$Typed) {
    $isOpen = $Session.Suggest -and $Session.Suggest.Open
    if (-not $isOpen -and (-not $Typed -or -not $Session.Box.Text.Contains('@'))) { return }
    $context = Get-WtPlanSuggestContext $Session
    if (-not $context -or $context.Start -eq $Session.Dismissed) { Hide-WtPlanSuggest $Session; return }
    $items = Get-WtPlanSuggestItems $Session $context.Query
    if (-not $items.Count) { Hide-WtPlanSuggest $Session; return }
    $ui = Get-WtPlanSuggestUi $Session
    # 걸러진 것이 그대로면 고른 줄을 지킨다
    $sign = @($items | ForEach-Object { "$($_.Id)$($_.Label)=$($_.Note)" }) -join "`n"
    if (-not $isOpen -or $ui.Sign -cne $sign) {
        $ui.Sign = $sign
        $ui.List.ItemsSource = $items
        $ui.List.SelectedIndex = 0
        $ui.List.ScrollIntoView($items[0])
    }
    # @ 글자 아래 4에 연다. 화면 아래가 모자라면 위로 뒤집혀 고치는 줄을 가리지 않는다
    $rect = $Session.Box.GetRectFromCharacterIndex($context.Start)
    $ui.Popup.PlacementRectangle = if ($rect.IsEmpty) { [System.Windows.Rect]::Empty } else { [System.Windows.Rect]::new($rect.X, $rect.Y - 4, 1, $rect.Height + 8) }
    $ui.Open = $true
    Set-WtPlanPopup $ui.Popup $true
}
function Hide-WtPlanSuggest($Session) {
    if (-not $Session.Suggest -or -not $Session.Suggest.Open) { return }
    $Session.Suggest.Open = $false
    Set-WtPlanPopup $Session.Suggest.Popup $false
}

# 문서가 스크롤됐다(커서 줄을 보이려는 것 · 휠). @ 줄이 보이면 메뉴를 따라 옮기고, 화면 밖으로 나가면 닫는다
function Move-WtPlanSuggest($Session) {
    if (-not $Session.Suggest -or -not $Session.Suggest.Open) { return }
    $scroll = $script:doc.Scroll
    $context = Get-WtPlanSuggestContext $Session
    if ($context) {
        $rect = $Session.Box.GetRectFromCharacterIndex($context.Start)
        try { $top = $Session.Box.TranslatePoint([System.Windows.Point]::new(0, $rect.Y), $scroll).Y } catch { $top = -1000 }
        if (-not $rect.IsEmpty -and $top + $rect.Height -gt 0 -and $top -lt $scroll.ViewportHeight) {
            # 팝업은 기준 요소가 움직여도 제자리라, 어긋남 값을 건드려 자리를 다시 잡게 한다
            $popup = $Session.Suggest.Popup
            $popup.HorizontalOffset += 0.5; $popup.HorizontalOffset -= 0.5
            return
        }
    }
    Hide-WtPlanSuggest $Session
}

# 포커스는 고치는 칸에 두고(목록은 포커스를 받지 않음) 위아래 · Enter · Tab · Esc는 칸이 받아 넘긴다
function Get-WtPlanSuggestUi($Session) {
    if ($Session.Suggest) { return $Session.Suggest }
    $popup = [System.Windows.Controls.Primitives.Popup]::new()
    $popup.StaysOpen = $true; $popup.AllowsTransparency = $true; $popup.Placement = 'Bottom'; $popup.HorizontalOffset = -12; $popup.PlacementTarget = $Session.Box
    $border = [System.Windows.Controls.Border]::new(); Set-WtStyle $border 'Plan.Suggest'
    $list = [System.Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.SuggestList'
    $list.Focusable = $false; $list.Tag = $Session
    [System.Windows.Automation.AutomationProperties]::SetName($list, '넣을 것 고르기')
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $item = [System.Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if ($item) { $e.Handled = $true; Select-WtPlanSuggest $s.Tag $item.DataContext }
        })
    $border.Child = $list
    $popup.Child = $border
    [void]$Session.Root.Children.Add($popup)   # 칸 안에 두어야 테마 자원을 찾는다
    $Session.Suggest = @{ Popup = $popup; List = $list; Open = $false; Sign = '' }
    $Session.Suggest
}

# 마우스로 골랐다. 목록은 포커스를 받지 않아 조합이 이어지므로, 포커스를 잠깐 떼어 조합을 끝낸 뒤 @ 글 전체를 바꾼다
function Select-WtPlanSuggest($Session, $Item) {
    if ($Session.Composing) {
        $Session.Picking = $true   # 포커스를 떼는 동안 중간 글(@패)을 저장하지 않는다
        try { [System.Windows.Input.Keyboard]::ClearFocus(); [void]$Session.Box.Focus() } finally { $Session.Picking = $false }
        $Session.Composing = $false
        if ($Session.Renumber) { Update-WtPlanSessionNumbers $Session }
    }
    Complete-WtPlanSuggest $Session $Item
}
function Complete-WtPlanSuggest($Session, $Item) {
    Hide-WtPlanSuggest $Session
    if (-not $Item -or $Session.Closed) { return }
    $context = Get-WtPlanSuggestContext $Session
    if (-not $context) { return }
    Set-WtPlanInserted $Session $Item $context.Start ($Session.Box.CaretIndex - $context.Start)
}
# 고른 것을 그 자리(길이만큼은 갈아 끼움)에 넣는다
function Set-WtPlanInserted($Session, $Item, [int]$Start, [int]$Length) {
    $insert = $Item.Insert
    if ($Item.Id) { $number = [array]::IndexOf([object[]]$Session.Text.Ids, $Item.Id) + 1; if (-not $number) { return }; $insert = "{${number}단계}" }
    $box = $Session.Box
    $box.BeginChange()
    try {
        $box.Select($Start, $Length)
        $box.SelectedText = $insert
        $box.Select($Start + $insert.Length, 0)
    } finally { $box.EndChange() }
    [void]$box.Focus()
}
# 우클릭 「넣기」: 커서 자리에(고른 글이 있으면 그 글 대신, 커서가 빈칸 · 자리표 안이면 그것 대신 — 쪼개지 않는다)
function Add-WtPlanInsert($Session, $Item) {
    if ($Session.Closed -or -not [object]::ReferenceEquals($script:doc.Edit, $Session)) { return }
    Hide-WtPlanSuggest $Session
    $start = $Session.Box.SelectionStart; $end = $start + $Session.Box.SelectionLength
    $token = Get-WtPlanBoxToken $Session
    if ($token -and ($end -gt $start -or ($start -gt $token.Start -and $end -lt $token.Start + $token.Length))) { $start = $token.Start; $end = $start + $token.Length }
    Set-WtPlanInserted $Session $Item $start ($end - $start)
}
# 「넣기」의 하위 항목(@ 메뉴와 같다). $Value는 누른 항목과 함께 $Action에 간다
function New-WtPlanInsertEntries([object[]]$Items, [scriptblock]$Action, [hashtable]$Value) {
    foreach ($one in $Items) {
        if ($one.Line) { [System.Windows.Controls.Separator]::new() }
        $entry = New-WtMenuItem $one.Label $Action ($Value + @{ Item = $one })
        $entry.InputGestureText = $one.Note
        $entry
    }
}

function Invoke-WtPlanSuggestKey($Session, $Key, [bool]$Ctrl, [bool]$Shift, [bool]$Alt) {
    if ($Ctrl -or $Alt) { return $false }
    $list = $Session.Suggest.List
    $count = $list.Items.Count
    switch ($Key) {
        'Down' { $list.SelectedIndex = ($list.SelectedIndex + 1) % $count; $list.ScrollIntoView($list.SelectedItem); return $true }
        'Up' { $list.SelectedIndex = ($list.SelectedIndex - 1 + $count) % $count; $list.ScrollIntoView($list.SelectedItem); return $true }
        'Escape' {
            $context = Get-WtPlanSuggestContext $Session
            $Session.Dismissed = if ($context) { $context.Start } else { -1 }
            Hide-WtPlanSuggest $Session
            return $true
        }
    }
    if ($Key -in 'Return', 'Tab' -and -not $Shift) { Complete-WtPlanSuggest $Session $list.SelectedItem; return $true }
    $false
}

# ---- 고치는 칸의 우클릭 --------------------------------------------------------------------------

function Add-WtPlanBoxMenu($Session) {
    $menu = New-WtHomePinContextMenu
    $menu.Tag = $Session
    $Session.Menu = $menu
    $Session.Box.ContextMenu = $menu
    $Session.Box.Add_ContextMenuOpening({ param($s, $e) Hide-WtPlanSuggest $s.Tag; Update-WtPlanBoxMenu $s.Tag })
    $menu.Add_Closed({ param($s, $e) if (-not $s.Tag.Closed) { [void]$s.Tag.Box.Focus() } })
}
function Initialize-WtPlanBoxMenu($Session) {
    $specs = [System.Collections.Generic.List[object]]::new()
    if ($Session.Cell.Kind -eq 'body') { $specs.Add(@('command', '명령으로', '')); $specs.Add(@('text', '글로', '')) }
    if ($Session.Cell.Tokens) {
        $Session.Insert = New-WtSubmenuItem '넣기' -Fill { param($s) New-WtPlanInsertEntries (Get-WtPlanSuggestItems $s '') { param($v) Add-WtPlanInsert $v.Session $v.Item } @{ Session = $s } } -Value $Session
        [void]$Session.Menu.Items.Add($Session.Insert); [void]$Session.Menu.Items.Add([System.Windows.Controls.Separator]::new())
        $specs.Add(@('site', '현장 빈칸으로', '')); $specs.Add(@('blank', '빈칸으로', ''))
    }
    if ($specs.Count) { $specs.Add($null) }
    foreach ($spec in @('Cut', '잘라내기', 'Ctrl+X'), @('Copy', '복사', 'Ctrl+C'), @('Paste', '붙여넣기', 'Ctrl+V'), $null, @('SelectAll', '모두 선택', 'Ctrl+A')) { $specs.Add($spec) }
    foreach ($spec in $specs) {
        if ($null -eq $spec) { [void]$Session.Menu.Items.Add([System.Windows.Controls.Separator]::new()); continue }
        $item = New-WtMenuItem $spec[1] { param($v) Invoke-WtPlanBoxAction $v.Session $v.Action } @{ Session = $Session; Action = $spec[0] }
        $item.InputGestureText = $spec[2]
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        [void]$Session.Menu.Items.Add($item)
    }
}

function Update-WtPlanBoxMenu($Session) {
    if (-not $Session.Menu.Items.Count) { Initialize-WtPlanBoxMenu $Session }
    $box = $Session.Box
    $line = Get-WtPlanBoxCommandLine $Session
    $token = Get-WtPlanBoxToken $Session
    $clip = $false
    try { $clip = [System.Windows.Clipboard]::ContainsText() } catch { }
    foreach ($item in $Session.Menu.Items) {
        if ($item -isnot [System.Windows.Controls.MenuItem] -or [object]::ReferenceEquals($item, $Session.Insert)) { continue }
        $why = switch ($item.Tag.Value.Action) {
            'command' { if ($null -eq $line) { '단계 이름 아래의 줄에서 쓸 수 있습니다.' } elseif ($line.Command) { '이미 명령입니다.' } }
            'text' { if ($null -eq $line) { '단계 이름 아래의 줄에서 쓸 수 있습니다.' } elseif (-not $line.Command) { '이미 글입니다.' } }
            'site' { if (-not $token -or $token.Kind -ne 'blank') { '빈칸에 커서를 두세요.' } }
            'blank' { if (-not $token -or $token.Kind -ne 'site') { '현장 빈칸에 커서를 두세요.' } }
            { $_ -in 'Cut', 'Copy' } { if (-not $box.SelectionLength) { '글을 먼저 선택하세요' } }
            'Paste' { if (-not $clip) { '붙여넣을 글이 없습니다' } }
            'SelectAll' { if (-not $box.Text.Length) { '선택할 글이 없습니다' } }
        }
        $item.IsEnabled = -not $why
        $item.ToolTip = if ($why) { $why } else { $null }
    }
}

# 커서가 있는 줄(단계 이름 아래)이면 @{ Index(줄 목록에서의 차례); Command }
function Get-WtPlanBoxCommandLine($Session) {
    if ($Session.Cell.Kind -ne 'body') { return }
    $text = $Session.Box.Text
    $row = $text.Substring(0, [Math]::Min($Session.Box.CaretIndex, $text.Length)).Split("`n").Length - 1
    if ($row -lt 1) { return }
    $lines = (ConvertFrom-WtPlanBox $Session $text).Lines
    if ($row - 1 -ge $lines.Count) { return }
    @{ Index = $row - 1; Command = [bool](Test-WtWorkplanCommand $lines[$row - 1]) }
}
function Get-WtPlanBoxToken($Session) {
    if (-not $Session.Cell.Tokens) { return }
    $edit = if ($Session.Cell.Kind -eq 'body') { $Session.Title } else { $Session.Text }
    $from = $Session.Box.SelectionStart; $to = $from + $Session.Box.SelectionLength
    foreach ($token in (Find-WtWorkplanEditTokens $edit $Session.Box.Text)) { if ($from -ge $token.Start -and $to -le $token.Start + $token.Length) { return $token } }
}

function Invoke-WtPlanBoxAction($Session, [string]$Action) {
    if ($Session.Closed) { return }
    $box = $Session.Box
    switch ($Action) {
        'Cut' { $box.Cut() }
        'Copy' { $box.Copy() }
        'Paste' { $box.Paste() }
        'SelectAll' { $box.SelectAll() }
        { $_ -in 'command', 'text' } {
            $line = Get-WtPlanBoxCommandLine $Session
            if (-not $line) { return }
            # 열린 글은 그대로 두고 그 줄이 든 것에만 표시를 남긴다. 자동과 같은지는 닫을 때의 글로 가린다
            $marked = Copy-WtItem (ConvertFrom-WtPlanBox $Session $box.Text).Lines[$line.Index]
            Set-WtField $marked 'command' ($Action -eq 'command')
            # 이 줄이 이어받던 원본은 이제 없는 것이다(같은 글을 새로 친 줄에 옛 표시가 붙지 않게)
            $source = $Session.Objects[$line.Index + 1]
            if ($null -ne $source) { $Session.Text.Lines = @($Session.Text.Lines | Where-Object { -not [object]::ReferenceEquals($_, $source) }) }
            $Session.Objects[$line.Index + 1] = $marked
            $Session.Touched = $true
            Invoke-WtPlanOn 'Draft'
        }
        { $_ -in 'site', 'blank' } {
            $token = Get-WtPlanBoxToken $Session
            if (-not $token) { return }
            $box.BeginChange()
            try { $box.Select($token.Start, $token.Length); $box.SelectedText = if ($Action -eq 'site') { '{현장}' } else { '[   ]' }; $box.Select($box.SelectionStart + $box.SelectionLength, 0) } finally { $box.EndChange() }
        }
    }
}

# 명령 표시: 자동과 같아지면 칸을 지운다(저장 형식의 규칙). 줄 객체를 고친다
function Set-WtPlanLineCommand($Line, [bool]$Command) {
    if ((Test-WtWorkplanCommand ([string]$Line.text)) -eq $Command) { $Line.PSObject.Properties.Remove('command') } else { Set-WtField $Line 'command' $Command }
}

# ---- 칸 밖의 키 · 메뉴 --------------------------------------------------------------------------

# 칸 밖에서: 단계를 고른 상태(번호 칸 · 그 줄의 칸)에서 Alt+위 · Alt+아래, 번호 칸에서 Delete, 칸에서 F2. 처리했으면 $true
function Invoke-WtPlanDocKey($Key, $SystemKey, $Modifiers, $Source) {
    $doc = $script:doc
    if ($doc.Edit -or $doc.ReadOnly -or $null -eq $doc.Plan) { return $false }
    if ($Key -eq 'System') { $Key = $SystemKey }
    $id = Find-WtPlanStepId $Source
    if ($Modifiers -eq [System.Windows.Input.ModifierKeys]::Alt -and $Key -in 'Up', 'Down' -and $id) { Invoke-WtPlanOn 'Act' 'shift', @($id, $(if ($Key -eq 'Up') { -1 } else { 1 })); return $true }
    if ($Modifiers -ne [System.Windows.Input.ModifierKeys]::None) { return $false }
    if ($Key -eq 'Delete' -and $id -and [object]::ReferenceEquals($Source, $doc.Rows[$id].No)) { Invoke-WtPlanOn 'Act' 'remove', $id; return $true }
    if ($Key -eq 'F2' -and (Get-WtPlanButtonCell $Source)) { [void](Open-WtPlanCell $Source.Tag.Key); return $true }
    $false
}

function Open-WtPlanPhaseMenu($Button) {
    if ($script:doc.ReadOnly) { return }
    $Button.ContextMenu = New-WtHomePinContextMenu
    $Button.ContextMenu.Tag = $Button
    $Button.ContextMenu.Add_Closed({ param($s, $e) if ([object]::ReferenceEquals($s.Tag.ContextMenu, $s)) { $s.Tag.ContextMenu = $null } })   # 남겨 두면 다음 우클릭이 옛 메뉴를 연다
    Update-WtPlanPhaseMenu $Button
    Open-WtButtonMenu $Button
}
function Update-WtPlanPhaseMenu($Button) {
    $id = [string]$Button.Tag
    $Button.ContextMenu.Items.Clear()
    if (-not $script:doc.Numbers.ContainsKey($id)) { return }
    $step = $script:doc.Plan.steps[$script:doc.Numbers[$id] - 1]
    foreach ($phase in $script:phases) { [void]$Button.ContextMenu.Items.Add((New-WtMenuItem $phase { param($v) Invoke-WtPlanOn 'Act' 'phase', @($v.Id, $v.Phase) } @{ Id = $id; Phase = $phase } -Checked:($step.phase -ceq $phase))) }
}
function Find-WtPlanPhase($Element) {
    $node = $Element
    while ($node -is [System.Windows.Media.Visual]) {
        if ($node -is [System.Windows.Controls.Button] -and $node.Name -ceq 'Phase') { return $node }
        $node = [System.Windows.Media.VisualTreeHelper]::GetParent($node)
    }
}

# 문서의 우클릭: 누른 줄(명령 · 글) · 누른 빈칸 · 단계 다루기. 할 것이 없으면 빈 메뉴(열지 않는다)
function Update-WtPlanMenu($Menu, $Source, [bool]$ByMouse) {
    $doc = $script:doc
    $Menu.Items.Clear()
    if ($doc.ReadOnly -or $null -eq $doc.Plan -or $doc.Edit) { return }
    $cell = Find-WtPlanCell $Source
    $hit = if ($cell -and $ByMouse) { Get-WtPlanHit $cell ([System.Windows.Input.Mouse]::GetPosition($cell.Button)) }
    Add-WtPlanMenuItems $Menu $cell $hit (Find-WtPlanStepId $Source)
}
function Add-WtPlanMenuItems($Menu, $Cell, $Hit, [string]$Id) {
    $doc = $script:doc
    $groups = [System.Collections.Generic.List[object]]::new()
    $act = { param($v) Invoke-WtPlanOn 'Act' $v.What, $v.Arg }
    $line = @()
    if ($Cell -and $Cell.Kind -eq 'body' -and $Hit -and $Hit.Line -ge 1) {
        $isCommand = Test-WtWorkplanCommand (Get-WtPlanCellStep $Cell).lines[$Hit.Line - 1]
        $line += New-WtMenuItem $(if ($isCommand) { '글로' } else { '명령으로' }) $act @{ What = 'command'; Arg = @{ Key = $Cell.Key; Line = $Hit.Line - 1; Command = -not $isCommand; Text = (Get-WtPlanCellLines $Cell)[$Hit.Line] } }
    }
    if ($Cell -and $Hit -and $Hit.Kind -in 'blank', 'site') {
        $line += New-WtMenuItem $(if ($Hit.Kind -eq 'blank') { '현장 빈칸으로' } else { '빈칸으로' }) $act @{ What = 'blank'; Arg = @{ Key = $Cell.Key; Line = $Hit.Line; Start = $Hit.Start; Length = $Hit.Length; Text = (Get-WtPlanCellLines $Cell)[$Hit.Line]; To = $(if ($Hit.Kind -eq 'blank') { '{현장}' } else { '[   ]' }) } }
    }
    if ($line.Count) { $groups.Add($line) }
    if ($Id) {
        $index = $doc.Numbers[$Id] - 1
        $groups.Add(@((New-WtMenuItem '위에 단계 추가' $act @{ What = 'insert'; Arg = @{ Before = $Id } }), (New-WtMenuItem '아래에 단계 추가' $act @{ What = 'insert'; Arg = @{ After = $Id } })))
        $up = New-WtMenuItem '위로' $act @{ What = 'shift'; Arg = @($Id, -1) }; $up.InputGestureText = 'Alt+↑'
        $down = New-WtMenuItem '아래로' $act @{ What = 'shift'; Arg = @($Id, 1) }; $down.InputGestureText = 'Alt+↓'
        foreach ($pair in @($up, ($index -gt 0), '맨 위 단계입니다.'), @($down, ($index -lt $doc.Plan.steps.Count - 1), '맨 아래 단계입니다.')) {
            $pair[0].IsEnabled = $pair[1]
            [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
            if (-not $pair[1]) { $pair[0].ToolTip = $pair[2] }
        }
        $phase = New-WtSubmenuItem '구간'
        foreach ($name in $script:phases) { [void]$phase.Items.Add((New-WtMenuItem $name $act @{ What = 'phase'; Arg = @($Id, $name) } -Checked:($doc.Plan.steps[$index].phase -ceq $name))) }
        $groups.Add(@($up, $down, $phase))
    }
    if ($Cell -and $Cell.Tokens) {
        # 단계를 잇달아 넣는 ↓ ↓ Enter가 밀리지 않게 뒤에 둔다. 칸을 누른 자리에서 열고 넣는다(빈칸뿐인 칸이면 그 빈칸 대신)
        $groups.Add(@(New-WtSubmenuItem '넣기' -Value @{ Key = $Cell.Key; Step = [string]$Cell.Step; At = $Hit } -Fill {
            param($v)
            New-WtPlanInsertEntries (Get-WtPlanInsertItems @($script:doc.Plan.steps | ForEach-Object id) $v.Step) { param($v) if (Open-WtPlanCell $v.Key $v.At) { Add-WtPlanInsert $script:doc.Edit $v.Item } } $v
        }))
    }
    if ($Id) {
        $remove = New-WtMenuItem '삭제' $act @{ What = 'remove'; Arg = $Id } -Danger; $remove.InputGestureText = 'Delete'
        $groups.Add(@($remove))
    }
    for ($i = 0; $i -lt $groups.Count; $i++) {
        if ($i) { [void]$Menu.Items.Add([System.Windows.Controls.Separator]::new()) }
        foreach ($item in $groups[$i]) { [void]$Menu.Items.Add($item) }
    }
}

# ---- 단계 손잡이 · 끼우기 · 끌어 옮기기 -----------------------------------------------------------

# 줄마다 위 · 아래 자리(Over 좌표). Edges[0] = 첫 줄 위, Edges[n] = 마지막 줄 아래
function Get-WtPlanEdges {
    $doc = $script:doc
    if (-not $doc.Steps -or -not $doc.Plan.steps.Count) { return }
    $edges = [System.Collections.Generic.List[double]]::new()
    $y = $doc.Steps.TranslatePoint([System.Windows.Point]::new(0, 0), $doc.Over).Y
    $count = [Math]::Min($doc.Built, $doc.Plan.steps.Count)
    for ($i = 0; $i -le $count; $i++) { $y += $doc.Steps.Children[$i].ActualHeight; $edges.Add($y) }
    , $edges.ToArray()
}

# 마우스 자리(Over 좌표)에 맞춰 손잡이와 +를 놓는다. +는 왼쪽(여백 · 단계 칸)에 올렸을 때만 가까운 줄 사이에 보인다
function Update-WtPlanHandles([double]$X, [double]$Y) {
    $doc = $script:doc
    if ($doc.ReadOnly -or $doc.Drag -or $null -eq $doc.Plan) { return }
    $edges = Get-WtPlanEdges
    if (-not $edges -or $Y -lt $edges[0] - 12 -or $Y -gt $edges[-1] + 12) { Hide-WtPlanHandles; return }
    $row = 0
    while ($row -lt $edges.Count - 2 -and $Y -ge $edges[$row + 1]) { $row++ }
    $doc.Grip.Tag = $doc.Plan.steps[$row].id
    $edge = if ($Y - $edges[$row] -lt $edges[$row + 1] - $Y) { $row } else { $row + 1 }
    $near = $X -le 52
    # +가 이 줄의 위에 있으면 손잡이를 그 아래로 내린다 (겹치지 않게)
    [System.Windows.Controls.Canvas]::SetLeft($doc.Grip, -22); [System.Windows.Controls.Canvas]::SetTop($doc.Grip, $edges[$row] + $(if ($near -and $edge -eq $row) { 14 } else { 4 }))
    $doc.Grip.Visibility = 'Visible'
    if (-not $near) { $doc.Plus.Visibility = 'Collapsed'; $doc.Line.Visibility = 'Collapsed'; return }
    $doc.Plus.Tag = $edge
    $doc.PlusAt = if ($edge -lt $doc.Plan.steps.Count) { @{ Before = $doc.Plan.steps[$edge].id } } else { @{ After = $doc.Plan.steps[$doc.Plan.steps.Count - 1].id } }   # 누르기 전에 순서가 바뀌어도 그 단계 옆
    [System.Windows.Controls.Canvas]::SetLeft($doc.Plus, -24); [System.Windows.Controls.Canvas]::SetTop($doc.Plus, $edges[$edge] - 12)
    $doc.Plus.Visibility = 'Visible'
}
function Hide-WtPlanHandles { foreach ($x in $script:doc.Grip, $script:doc.Plus, $script:doc.Line) { $x.Visibility = 'Collapsed' } }
function Set-WtPlanLine([int]$Edge) {
    $doc = $script:doc
    $edges = Get-WtPlanEdges
    if (-not $edges -or $Edge -ge $edges.Count) { return }
    [System.Windows.Controls.Canvas]::SetLeft($doc.Line, -12); [System.Windows.Controls.Canvas]::SetTop($doc.Line, $edges[$Edge] - 1)
    $doc.Line.Width = $doc.Steps.ActualWidth + 12
    $doc.Line.Visibility = 'Visible'
}

# 놓을 자리(줄 사이, 0 ~ n): 줄의 가운데보다 위면 그 줄 위
function Get-WtPlanDropEdge([double]$Y) {
    $edges = Get-WtPlanEdges
    for ($i = 0; $i -lt $edges.Count - 1; $i++) { if ($Y -lt ($edges[$i] + $edges[$i + 1]) / 2) { return $i } }
    $edges.Count - 1
}
function Start-WtPlanDrag([string]$Id) {
    $doc = $script:doc
    Close-WtPlanCell
    Complete-WtPlanBuild
    $doc.Drag = @{ Id = $Id; Edge = -1 }
    $doc.Plus.Visibility = 'Collapsed'
    # 화면 끝에 대고 있으면 천천히 스크롤한다
    if (-not $doc.DragTimer) {
        $doc.DragTimer = [System.Windows.Threading.DispatcherTimer]::new()
        $doc.DragTimer.Interval = [TimeSpan]::FromMilliseconds(40)
        $doc.DragTimer.Add_Tick({
                if (-not $script:doc.Drag) { $script:doc.DragTimer.Stop(); return }
                $at = [System.Windows.Input.Mouse]::GetPosition($script:doc.Scroll).Y
                $by = if ($at -lt 24) { -12 } elseif ($at -gt $script:doc.Scroll.ViewportHeight - 24) { 12 } else { 0 }
                if ($by) { $script:doc.Scroll.ScrollToVerticalOffset($script:doc.Scroll.VerticalOffset + $by); Move-WtPlanDrag ([System.Windows.Input.Mouse]::GetPosition($script:doc.Over).Y) }
            })
    }
    $doc.DragTimer.Start()
}
function Move-WtPlanDrag([double]$Y) {
    $doc = $script:doc
    if (-not $doc.Drag) { return }
    $doc.Drag.Edge = Get-WtPlanDropEdge $Y
    $doc.Drag.Before = if ($doc.Drag.Edge -lt $doc.Plan.steps.Count) { $doc.Plan.steps[$doc.Drag.Edge].id } else { '' }   # 놓기 전에 순서가 바뀌어도 그 단계 앞
    Set-WtPlanLine $doc.Drag.Edge
}
function Stop-WtPlanDrag([switch]$Cancel) {
    $doc = $script:doc
    $drag = $doc.Drag
    $doc.Drag = $null
    if ($doc.DragTimer) { $doc.DragTimer.Stop() }
    Hide-WtPlanHandles
    if (-not $drag -or $Cancel -or $drag.Edge -lt 0) { return }
    Invoke-WtPlanOn 'Act' 'moveBefore', @($drag.Id, $drag.Before)
}

# 키보드로 옮긴 포커스가 문서 아래 알림 줄에 가리면 그만큼 더 올린다
function Show-WtPlanFocus($Element) {
    $doc = $script:doc
    if ($doc.Room -le 8 -or $doc.Edit -or $Element -isnot [System.Windows.Controls.Button] -or [System.Windows.Input.InputManager]::Current.MostRecentInputDevice -isnot [System.Windows.Input.KeyboardDevice]) { return }
    $doc.Scroll.UpdateLayout()
    try { $bottom = $Element.TranslatePoint([System.Windows.Point]::new(0, [Math]::Min($Element.ActualHeight, 60)), $doc.Scroll).Y } catch { return }
    if ($bottom -gt $doc.Scroll.ViewportHeight - $doc.Room) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $bottom - $doc.Scroll.ViewportHeight + $doc.Room) }
}
# 포커스가 있던 요소가 없어졌는지(빠졌거나 숨음). 그러면 단축키 · 화살표가 화면에 오지 않는다
function Test-WtPlanFocusLost {
    $element = [System.Windows.Input.Keyboard]::FocusedElement
    if ($null -eq $element -or $element -is [System.Windows.Window]) { return $true }
    if ($element -isnot [System.Windows.UIElement]) { return $false }
    $source = [System.Windows.PresentationSource]::FromVisual($element)
    -not $element.IsVisible -or -not $source -or [object]::ReferenceEquals($source.RootVisual, $element)
}
# 화면이 숨기 전에: 고치던 칸(포커스가 떠나며 막 닫힌 칸 포함)과 커서를 기억한다
function Save-WtPlanPlace {
    $doc = $script:doc
    $session = $doc.Edit
    if ($session) { $doc.At = @{ Plan = [string]$doc.Plan.id; Key = $session.Cell.Key; Caret = $session.Box.CaretIndex }; return }
    if ($doc.Left -and $doc.Plan -and $doc.Left.Plan -ceq $doc.Plan.id -and [Environment]::TickCount64 - $doc.Left.Tick -lt 1500) { $doc.At = $doc.Left } else { $doc.At = $null }
}
# 다시 보이면: 고치던 칸을 다시 열어 그 커서에 둔다. 그사이 다른 계획서를 열었거나 다른 글 칸에 포커스가 있으면 두지 않는다
function Restore-WtPlanPlace {
    $doc = $script:doc
    $at = $doc.At; $doc.At = $null
    if (-not $at -or -not $doc.Plan -or $doc.Plan.id -cne $at.Plan -or $doc.ReadOnly -or -not $doc.Root.IsVisible) { return }
    $focus = [System.Windows.Input.Keyboard]::FocusedElement
    if ($focus -is [System.Windows.Controls.Primitives.TextBoxBase] -and $focus.IsVisible) { return }
    if ($doc.Edit) { if ($doc.Edit.Cell.Key -ceq $at.Key) { [void]$doc.Edit.Box.Focus() }; return }
    if (Open-WtPlanCell $at.Key) { $doc.Edit.Box.Select([Math]::Min($at.Caret, $doc.Edit.Box.Text.Length), 0) }
}

# 포커스가 있던 요소가 없어졌으면(단계가 빠짐) 그 칸, 없으면 제목 칸에 둔다
function Restore-WtPlanFocus([string]$Key) {
    $doc = $script:doc
    if (-not (Test-WtPlanFocusLost) -or $doc.Edit -or -not $doc.Root.IsVisible) { return }
    $cell = if ($Key -and $doc.Cells.Contains($Key) -and $doc.Cells[$Key].Slot.Visibility -eq 'Visible') { $doc.Cells[$Key] } else { $doc.Cells['title'] }
    if ($cell) { [void]$cell.Button.Focus() }
}

# ---- 보이기 ------------------------------------------------------------------------------------

# 그 칸이 보이게 스크롤한다. -Room: 그 아래를 더 보인다(새 단계는 글이 들어갈 자리까지)
function Show-WtPlanCell([string]$Key, [double]$Room = 0) {
    $doc = $script:doc
    if (-not $doc.Cells.Contains($Key)) { Complete-WtPlanBuild }
    $cell = $doc.Cells[$Key]
    if (-not $cell) { return }
    $cell.Slot.UpdateLayout()
    $cell.Slot.BringIntoView([System.Windows.Rect]::new(0, -8, [Math]::Max(1, $cell.Slot.ActualWidth), [Math]::Min($cell.Slot.ActualHeight, 240) + 8 + $script:doc.Room + $Room))
}
# 단계의 첫 줄이 보기 맨 위 가까이 오게 스크롤하고 번호 칸에 포커스를 둔다(-NoFocus면 포커스는 그대로)
function Show-WtPlanStep([string]$Id, [switch]$NoFocus) {
    $doc = $script:doc
    if (-not $doc.Rows.ContainsKey($Id)) { Complete-WtPlanBuild }
    if (-not $doc.Rows.ContainsKey($Id)) { return }
    $row = $doc.Rows[$Id]
    $row.Root.UpdateLayout()
    $top = $row.Root.TranslatePoint([System.Windows.Point]::new(0, 0), $doc.Scroll).Y
    if ($top -lt 0 -or $top + [Math]::Min($row.Root.ActualHeight, 120) -gt $doc.Scroll.ViewportHeight) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $top - 24) }
    Set-WtPlanCurrent $Id
    if (-not $NoFocus) { [void]$row.No.Focus() }
}

Export-ModuleMember -Function New-WtPlanDocument, Set-WtPlanDocument, Set-WtPlanDocPlan, Update-WtPlanDocument, Set-WtPlanDocIssues, Set-WtPlanDocFound, Show-WtPlanFound, Set-WtPlanCellFocus, Get-WtPlanFocusKey, Open-WtPlanCell, Close-WtPlanCell,
    Get-WtPlanDraft, Get-WtPlanOpenCell, Test-WtPlanDateOpen, Test-WtPlanDateTyping, Use-WtPlanDateBehind, Sync-WtPlanSession, Get-WtPlanValueKey, Get-WtPlanValueAt, Get-WtPlanChange, Test-WtPlanFocusLost, Get-WtPlanDocument, Get-WtPlanFieldLabel, Get-WtPlanIssueKey, Get-WtPlanIssueLine, Set-WtPlanLineCommand, Show-WtPlanCell, Show-WtPlanStep, Restore-WtPlanFocus, Save-WtPlanPlace, Restore-WtPlanPlace, Complete-WtPlanBuild
