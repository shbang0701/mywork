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
# Pane과 모달 모두 비활성 모드는 첫 접근까지 만들지 않는다. 준비 여부만 볼 때는 뒤의 실제 필드를 쓴다.
function Initialize-WtMemoSource($ed) {
    # 원문 모드 칸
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
    # 읽기 모드 보기 (문서 전체를 한 번에 그림)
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
    # 편집기 = 위 찾기 막대(숨김) + 본문(원문 칸 · 실시간 보기 · 읽기 보기 중 하나만 보임)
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
    # 찾기 선택을 보여 주며 섬을 붙일 때 WPF가 예약한 본문 포커스는 받지 않는다.
    # 본문 클릭 · 끌어 놓기 · Tab 이동은 사용자의 명시적인 입력 대상 변경이다.
    $body.Add_PreviewGotKeyboardFocus({
        param($s, $e)
        $f = $s.Tag.FindBar
        if ($f.KeepFocus -and $f.Bar.Visibility -eq 'Visible' -and $f.Bar.IsKeyboardFocusWithin) { $e.Handled = $true }
    })
    # 본문을 누르면 커서를 옮긴 것이다. 막대가 마지막으로 찾은 곳은 더 이상 「지금 찾은 것」이 아니다(바꾸기는 커서부터 다시 찾는다)
    $body.Add_PreviewMouseDown({ param($s, $e) $s.Tag.FocusPending = $null; if ($s.Tag.FindBar) { $s.Tag.FindBar.KeepFocus = $false; $s.Tag.FindBar.LastMatch = $null } })
    $body.Add_PreviewDrop({ param($s, $e) $s.Tag.FocusPending = $null; if ($s.Tag.FindBar) { $s.Tag.FindBar.KeepFocus = $false } })
    [void]$root.Children.Add($body)
    $ed.Body = $body

    # 실시간 모드 보기 (단위별로 그린 문서 + 섬)
    $dataRoot = Get-WtDataRoot
    $live = New-WtMarkdownView -Scroll -BaseDir $dataRoot -OnLink { param($link, $st) Invoke-WtMemoEditorLink $link $st } -OnTask { param($line, $el) Invoke-WtMemoTaskClick $line $el }
    Set-WtStyle $live 'Memo.View'   # 문서 면: 바깥 포커스 네모 없음
    $live.Tag.Editor = $ed
    $live.Tag.TableFocus = $false   # 누름은 이 보기가 받아 섬을 연다. 표 칸 안 상자가 포커스를 가져가면 치는 글이 갈 곳을 잃는다
    $live.Tag.TableKey = { param($holder) Get-WtMemoTableKey $holder }   # 섬을 열고 닫거나 다시 그려도 표마다 가로 위치를 기억한다
    # 문서에서 블록을 빼고 넣을 때 RichTextBox가 실행 취소용으로 뺀 요소를 XAML로 저장하려 한다.
    # 섬(Tag에 편집기 상태)을 저장하다 끝없이 파고들어 멈추므로 끈다. 실행 취소는 편집기가 따로 든다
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

    # 섬: 실시간 모드에서 고치는 단위 자리에 들어가는 원문 입력칸 (하나를 옮겨 가며 쓴다)
    $island = [Windows.Controls.TextBox]::new()
    Set-WtStyle $island 'Memo.Island'
    $island.Tag = $ed
    $island.IsUndoEnabled = $false
    $island.IsInactiveSelectionHighlightEnabled = $true
    # IsReadOnly는 부모에서 물려받는 속성이다. 섬은 읽기 전용 RichTextBox 안에 들어가므로 직접 끈다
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
    # 섬 판: 섬 상자를 늘 이 판에 담아 문서에 넣는다(섬 자리 블록의 Child). 목록 항목 하나를 고칠 때(항목 섬)는 표지 보기를 보이고
    # 입력칸을 글 자리까지 밀어, 표지 · 들여쓰기는 그린 그대로 두고 글만 고친다. 그 밖에는 표지 보기를 숨겨 입력칸만 보인다.
    # 입력칸은 판에서 떼지 않는다: 항목 섬 ↔ 원문 섬을 오가도 포커스 · 입력기가 끊기지 않는다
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
    # 빈 본문의 예시 글자(값 문서 8절 메모). 첫 줄 글자 자리에 겹쳐 두고 누름 · 입력은 아래 본문이 받는다
    $hint = New-WtText '내용을 입력하세요' 'Memo.BodyHint'
    [void]$body.Children.Add($hint)
    $ed.Hint = $hint
    $root.Add_LostKeyboardFocus({
            param($s, $e)
            Request-WtMemoEditorLeave $s.Tag $e.NewFocus -OldFocus $e.OldFocus
        })
    # 글을 고치는 칸(원문 · 섬)에서는 Ctrl+B가 굵게다. 읽기 모드 등 나머지 자리에서는 셸의 메뉴 접기 그대로
    Register-WtKeyOwner $island 'Ctrl+B'
    for ($i = $script:editors.Count - 1; $i -ge 0; $i--) { if (-not $script:editors[$i].IsAlive) { $script:editors.RemoveAt($i) } }
    $script:editors.Add([WeakReference]::new($ed))
    Update-WtMemoEditorMode $ed
    $ed
}

# 메뉴는 별도 팝업에 있어도 같은 편집기의 일부다.
function Test-WtMemoEditorHasFocus($Ed, $Focus) {
    if ($Ed.Root.IsKeyboardFocusWithin) { return $true }
    $owner = $Focus
    while ($owner -and $owner -isnot [Windows.Controls.ContextMenu]) { $owner = [Windows.LogicalTreeHelper]::GetParent($owner) }
    if ($owner -and [object]::ReferenceEquals($owner.Tag, $Ed)) { return $true }
    $Ed.IslandBox.ContextMenu.IsOpen -or $Ed.Live.ContextMenu.IsOpen -or $Ed.SourceBox.ContextMenu.IsOpen
}

# 입력기가 포커스를 넘기는 도중에는 입력칸을 문서에서 떼지 않는다. 메뉴를 닫을 때도
# WPF가 포커스를 복원한 뒤에 판정한다. 그 사이 글을 불러오거나 섬을 바꾸면 옛 요청은 끝난다.
function Request-WtMemoEditorLeave($Ed, $NewFocus, [switch]$MenuClosed, $OldFocus) {
    if ($Ed.Busy) { return }
    if (-not $MenuClosed) {
        if (Test-WtMemoEditorHasFocus $Ed $NewFocus) { return }
        # 재배치 중 잠시 비는 포커스는 Loaded에서 복원한다. 지정된 다른 대상에는 양보한다.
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
        # 창 전환이면 입력칸을 그대로 두고 마지막 조합까지 저장한다. 같은 창의 다른 칸으로 옮긴 경우만 닫는다.
        $window = Get-WtMemoEditorWindow $ed
        if ($ed.Island -and $leave.FromBox -and $window -and -not $window.IsActive -and $ed.Root.IsVisible) {
            Request-WtMemoWindowReturn $ed $window
        } elseif ($ed.Island) { Close-WtMemoIsland $ed }
        if ($ed.OnLeave) { & $ed.OnLeave $ed }
    }, [Windows.Threading.DispatcherPriority]::Background, [object[]]@($request))
}

function Get-WtMemoEditorWindow($Ed) { [Windows.Window]::GetWindow($Ed.Root) }

# 한 번만 기다린다. WPF가 포커스를 복원하거나 사용자가 다른 칸을 누른 뒤에는 그 선택을 우선한다.
function Request-WtMemoWindowReturn($Ed, $Window) {
    $pending = @{ Editor = $Ed; Island = $Ed.Island; Window = $Window }
    $resume = [Action[object]] {
        param($request)
        $editor = $request.Editor
        if (-not [object]::ReferenceEquals($editor.Island, $request.Island) -or $editor.Busy -or
            -not $editor.Root.IsVisible -or -not $editor.Root.IsEnabled -or -not $request.Window.IsActive -or
            -not [object]::ReferenceEquals((Get-WtMemoEditorWindow $editor), $request.Window)) { return }
        $focus = [Windows.Input.Keyboard]::FocusedElement
        # 읽기 전용 본문에만 돌아온 경우에도 열린 입력칸이 키를 받아야 한다.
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

# 원문 칸 · 섬 공통: 편집 단축키 · 글자 입력 · 붙여넣기 · 끌어 놓기 · [[ 자동 완성.
# 키는 자동 완성 → (섬이면) 섬 이동 → 편집 명령 차례로 받는다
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
    # 시작 이벤트는 보통 글자에도 온다. 조합 표시는 섬 나누기와 입력기가 받은 키의 뒤처리만 미룬다.
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputStartHandler($Box, [Windows.Input.TextCompositionEventHandler] {
        param($s, $e)
        $ed = $s.Tag
        # 원문은 쉬었다 치는 첫 글자가 앞 기록에 합쳐지기 전에 그 기록만 닫는다.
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

# 본문 메뉴 항목 하나. 값(Tag.Value)의 Action이 할 일이고, 비활성 · 툴팁은 Update-WtMemoContextMenu가 정한다
function New-WtMemoContextItem($Ed, [string]$Text, [string]$Action, [string]$Keys, [int]$Icon) {
    $item = New-WtMenuItem $Text { param($v) Invoke-WtMemoContextAction $v.Ed $v.Action } @{ Ed = $Ed; Action = $Action } -Icon $Icon
    $item.InputGestureText = $Keys
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
    $item
}

# 본문 공통 메뉴(디자인 3판 8절 메모): 고치기 ─ 서식 › ─ 모두 선택. 그린 보기에서도 편집 명령은 현재 섬(없으면 커서의 블록)에 보낸다.
function Add-WtMemoContextMenu($Target, $Ed) {
    $menu = New-WtHomePinContextMenu
    $menu.Tag = $Ed
    foreach ($spec in @(@('잘라내기', 'Cut', 'Ctrl+X', 0xE8C6), @('복사', 'Copy', 'Ctrl+C', 0xE8C8), @('붙여넣기', 'Paste', 'Ctrl+V', 0xE77F),
            @('서식 없이 붙여넣기', 'PastePlain', 'Ctrl+Shift+V', 0xF0E3))) {
        [void]$menu.Items.Add((New-WtMemoContextItem $Ed @spec))
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    # 서식은 단축키와 같은 편집 명령(Get-WtMemoFormatEdit)을 부른다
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

# 쓸 수 없는 항목은 숨기지 않고 비활성 + 이유 툴팁. 서식 안 항목은 머리(서식 ›)가 대신 막는다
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

# 본문 메뉴 「서식 ›」의 편집. 단축키(Invoke-WtMemoBoxKey)와 같은 MemoText.psm1 명령이다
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

# 마크다운 보기의 링크 처리기. 보기 상태(Tag)의 Editor가 그 편집기다
function Invoke-WtMemoEditorLink($Link, $St) {
    $ed = if ($St -is [hashtable] -and $St.Editor) { $St.Editor } else { Find-WtMemoEditorFrom ([Windows.Input.Mouse]::DirectlyOver) }
    if (-not $ed -or -not $ed.OnLink) { return $false }
    $mods = [Windows.Input.Keyboard]::Modifiers
    $how = if (($mods -band 'Control') -and ($mods -band 'Alt')) { 'side' } elseif ($mods -band 'Control') { 'tab' } else { 'here' }
    $r = & $ed.OnLink $ed $Link $how | Select-Object -Last 1
    $r -eq $true
}

# 할 일 체크 표시를 눌렀을 때: 그 줄의 [ ] ↔ [x]. 실시간 모드는 그려 둔 Section을 다시 쓰므로
# 그릴 때의 줄 번호($Line)를 단위가 옮겨 간 만큼(Start - Base) 옮겨 쓴다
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
            # 섬을 거쳐 바꾸면 그 둘레만 다시 그린다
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
            # 읽기 보기는 문서를 통째로 다시 그리므로 스크롤 자리를 지킨다
            $sv = Get-WtMemoScroller $ed.View
            $y = if ($sv) { $sv.VerticalOffset } else { 0 }
            $ed.Lines[$target] = $next
            $ed.ReadText = $null
            Update-WtMemoRead $ed
            if ($sv) { $ed.View.UpdateLayout(); $sv.ScrollToVerticalOffset($y) }
            # 누른 체크 표시(링크)가 포커스를 가진 채 문서와 함께 버려진다. 보기에 포커스를 돌려 놓아야 메모 단축키 · 스크롤 키가 먹는다(11-22 실사용 5)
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
    # 고치던 칸에 포커스가 있었으면(탭을 바꾸는 단축키 등) 불러온 뒤에도 편집기 안에 둔다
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
            # 실시간은 보기에 포커스를 두고, 다음 키 입력 때 커서 자리에 섬을 연다 (Set-WtMemoEditorState가 커서를 옮길 수 있게)
            switch ($Ed.Mode) { 'source' { [void]$Ed.Source.Focus() } 'live' { [void]$Ed.Live.Focus() } 'read' { [void]$Ed.View.Focus() } }
        }
    } finally { $Ed.Loading = $false; $Ed.Busy-- }
    Update-WtMemoBodyHint $Ed
    # 열린 찾기 막대는 새 글로 다시 센다. 앞 메모의 「5개 바꿈」 · 켜진 바꾸기 단추가 남지 않게(11-22 실사용 7)
    if ($Ed.FindBar.Bar.Visibility -eq 'Visible') { Update-WtMemoFindCount $Ed }
}

# 줄 나누기는 마크다운 블록 나누기(Get-WtMarkdownUnits)와 같은 규칙: \r\n · \r · \n 모두 줄바꿈
function Set-WtMemoLines($Ed, [string]$Text) {
    $Ed.Lines.Clear()
    foreach ($l in ($Text -split "\r\n|\r|\n")) { $Ed.Lines.Add($l) }
}

function Get-WtMemoEditorText($Ed) {
    # 원문 칸은 Enter가 \r\n을 넣으므로 \n 글이면 줄바꿈이 섞인다. 글의 줄바꿈으로 맞춘다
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
        # 실시간을 떠날 때의 글. 원문 · 읽기에서 고치고 돌아오면 이 글을 실행 취소 기록에 넣는다(그 고친 것만 되돌리게)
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

# 상태 = @{ Line; Col; Scroll } (커서 줄 · 칸은 0부터, 모드와 상관없이 같은 뜻)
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
        # 긴 글은 나눠 그리는 중일 수 있다. 커서 단위까지, 그리고 스크롤할 높이가 생길 때까지 먼저 그린다
        Complete-WtMemoRender $Ed (Find-WtMemoUnitIndex $Ed $Ed.Caret.Line)
        $sv = Get-WtMemoScroller $target
        $target.UpdateLayout()
        while ($sv -and $Ed.Rendered -lt $Ed.Units.Count -and $sv.ExtentHeight -lt $scroll + $sv.ViewportHeight) {
            Complete-WtMemoRender $Ed ($Ed.Rendered + 20)
            $target.UpdateLayout()
        }
        # 포커스가 보기에 있으면(탭을 바꾸며 불러옴) 커서 자리에 섬을 다시 연다
        if ($Ed.Live.IsKeyboardFocused -and -not $Ed.Island) { Open-WtMemoIslandAt $Ed $Ed.Caret.Line $Ed.Caret.Col }
    } else {
        $target.UpdateLayout()
    }
    $sv = Get-WtMemoScroller $target
    if ($sv) { $sv.ScrollToVerticalOffset($scroll) }
}

# 글 좌우 여백. 보기는 Md.View의 -5를 더해 원문과 글 시작을 맞춘다.
# 찾기 막대 · 빈 본문 예시 글자도 같은 여백 안에 둔다(제목 · 본문 글과 왼쪽 끝을 맞춤, 11-22 실사용 18). 막대 아래 선은 칸 끝까지
function Set-WtMemoEditorSide($Ed, [double]$Side) {
    $Ed.Side=$Side
    $padding=[Windows.Thickness]::new($Side,0,$Side,0)
    if ($Ed.SourceBox) { $Ed.SourceBox.Padding=$padding }
    foreach ($view in $Ed.Live, $Ed.ReadView) { if ($view) { $view.Padding = [Windows.Thickness]::new($Side - 5, 0, $Side - 5, 0) } }
    if ($Ed.FindBar) { $Ed.FindBar.Rows.Margin=$padding }
    $inset = if ($Ed.Mode -eq 'source') { $script:textInset } else { 0 }
    $Ed.Hint.Margin = [Windows.Thickness]::new($Side + $inset, 0, $Side, 0)
}

# 빈 본문의 예시 글자: 편집 · 원문 보기에서 글이 하나도 없을 때만 보인다(읽기 · 메모 없음에서는 숨김)
function Update-WtMemoBodyHint($Ed) {
    $empty = if ($Ed.Mode -eq 'source') { -not $Ed.Source.Text } else {
        $Ed.Lines.Count -eq 1 -and -not $Ed.Lines[0] -and (-not $Ed.Island -or -not (Get-WtMemoIslandText $Ed))
    }
    $Ed.Hint.Visibility = if ($Ed.Enabled -and $Ed.Mode -ne 'read' -and $empty) { 'Visible' } else { 'Collapsed' }
    # 글자 세로 자리를 그 보기의 입력칸에 맞춘다: 섬은 줄 높이 안 가운데 쪽(BlockLineHeight), 원문 칸은 위
    $look = if ($Ed.Mode -eq 'source') { 'Memo.BodyHint.Source' } else { 'Memo.BodyHint' }
    if ($Ed.HintLook -cne $look) {
        Set-WtStyle $Ed.Hint $look
        $Ed.HintLook = $look
        Set-WtMemoEditorSide $Ed $Ed.Side
    }
    if ($empty -and $Ed.Mode -eq 'live') {
        # 누르기 전에도 첫 입력칸과 같은 기준선에 둔다.
        if (-not $Ed.IslandLift) { $Ed.IslandLift = [Windows.Media.TranslateTransform]::new() }
        $Ed.IslandLift.Y = - (Get-WtMemoBoxLift $Ed.Hint)
        $Ed.Hint.RenderTransform = $Ed.IslandLift
    } else { $Ed.Hint.ClearValue([Windows.UIElement]::RenderTransformProperty) }
}

# 줄($Line, 0부터)을 보기 맨 위로 옮긴다. 음수면 맨 위로. 커서도 그 줄 처음으로 옮긴다.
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
            # 맨 위로 올릴 만큼 아래 글도 그려 둔다.
            Complete-WtMemoRender $Ed ($unit + 20)
            $block = $Ed.Sections[$unit]
        } finally { $Ed.Busy-- }
    }
    if (-not $block) { return }
    $target.UpdateLayout()
    $rect = $block.ContentStart.GetCharacterRect([Windows.Documents.LogicalDirection]::Forward)
    if (-not $rect.IsEmpty) { $sv.ScrollToVerticalOffset($sv.VerticalOffset + $rect.Top) }
}

# 텍스트 상자 · 보기 안쪽의 ScrollViewer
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
# 문서의 약속: Blocks = Sections[0 .. Rendered-1] 차례. 단, 섬이 열려 있으면 섬이 덮은 단위(First..Last) 자리에 섬 하나.
# 긴 글은 앞쪽만 바로 그리고 나머지는 입력을 막지 않게 조금씩 뒤에 붙인다(Rendered가 Units.Count까지 자람).
$script:firstPaint = [TimeSpan]::FromMilliseconds(60)   # 처음에 바로 그릴 시간
$script:renderSlice = [TimeSpan]::FromMilliseconds(16)  # 뒤에 붙일 때 한 번에 쓸 시간

# 줄 목록 전체를 단위로 다시 나눠 문서를 새로 꾸린다 (불러오기 · 실행 취소 · 울타리가 어긋났을 때)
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
    # 전체를 다시 나눌 때도 이번 문서에 없는 원문과 그린 트리는 바로 놓는다.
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

# 목록 번호(ListId)를 새로 매긴다: 차례로 이어진 목록 항목 단위는 같은 목록. 마지막 항목만 아래 여백(Last).
# From..To를 매기고, To 뒤에도 같은 목록이 이어지면 그 끝까지 번호를 잇는다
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

# 같은 모양으로 그리는 단위인지 가르는 열쇠: 종류 · 깊이 · 여백(Last) · 원문
function Get-WtMemoUnitKey($Unit) { '{0}|{1}|{2}|{3}|{4}' -f $Unit.Kind, $Unit.Depth, $Unit.Last, $Unit.ParentNumber, $Unit.Text }

# 단위 하나의 Section. 원문 · 깊이 · 여백이 같은 Section이 쉬고 있으면 다시 쓴다.
# 다시 쓸 때는 그린 모델의 줄 번호 기준(Base)을 그릴 때 것으로 맞춘다 (할 일을 누를 때 줄을 찾는 데 쓴다)
function Get-WtMemoUnitSection($Ed, $Unit) {
    $key = Get-WtMemoUnitKey $Unit
    $sec = $null
    # 섬이 덮은 Section도 문서에서만 빠져 있을 뿐, 다른 자리에 다시 쓸 수 없다.
    if ($Ed.Cache.TryGetValue($key, [ref]$sec) -and -not $sec.Parent -and -not ($Ed.Island -and $Ed.Sections.Contains($sec))) {
        $Unit.Base = $sec.Tag.Base
        $sec.Tag = $Unit
        return $sec
    }
    $sec = New-WtMarkdownUnitSection $Ed.Live $Unit
    $sec.Resources['Memo.CacheKey'] = $key
    $Ed.Cache[$key] = $sec
    # 다이어그램 크기를 다시 재는 것은 편집기가 직접 한다 (보기 공통 처리기가 문서를 통째로 바꾸지 않게)
    $Ed.Live.Tag.Remeasure = $false
    $sec
}

# 이웃 목록의 Last는 다시 나누며 바뀌므로 그릴 때의 열쇠를 쓴다. 원문이 같은 다른 블록은 지우지 않는다.
function Remove-WtMemoCachedSection($Ed, $Section) {
    $key = $Section.Resources['Memo.CacheKey']
    $cached = $null
    if ($Ed.Cache.TryGetValue($key, [ref]$cached) -and [object]::ReferenceEquals($cached, $Section)) {
        [void]$Ed.Cache.Remove($key)
    }
}

# 아직 안 그린 다음 단위를 문서 끝에 붙인다
function Add-WtMemoNextSection($Ed) {
    $i = $Ed.Rendered
    $sec = Get-WtMemoUnitSection $Ed $Ed.Units[$i]
    $Ed.Sections[$i] = $sec
    $Ed.Live.Document.Blocks.Add($sec)
    $Ed.Rendered = $i + 1
    Update-WtMemoSpacing $Ed $i $i
}

# 원문 빈 줄은 편집 보기에서만 본문 줄 높이로 남긴다. Section의 Padding은 문단 Margin처럼 접히지 않는다.
# 섬이 빈 간격의 일부를 차지하면 그만큼 빼고, 섬 앞 간격은 Holder에 옮긴다. 바뀐 둘레만 갱신한다.
function Update-WtMemoSpacing($Ed, [int]$From, [int]$To) {
    $height = Get-WtFontSize 'BodyLine'
    $isl = $Ed.Island
    # 다음 블록이 여백의 겹치는 몫을 계산하기 전에 편집 중인 문단의 실제 여백을 정한다.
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
        # 마지막 문단 바로 뒤의 Enter는 한 줄이다. 빈 입력칸 앞에 문단 간격을 더하지 않는다.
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
            # 빈 섬이 두 블록의 Margin 접기를 끊으므로 겹쳤던 몫만 다음 블록에서 뺀다.
            $overlap = [Math]::Min($Ed.Sections[$i - 1].Blocks.LastBlock.Margin.Bottom, $firstBlock.Margin.Top)
            $m = $firstBlock.Margin
            $firstBlock.Margin = [Windows.Thickness]::new($m.Left, $m.Top - $overlap, $m.Right, $m.Bottom)
        } elseif ($padding -gt 0) {
            # Padding이 Margin 접기를 끊어 생기는 중복 여백은 추가 빈 줄 높이에서 제외한다.
            $padding = [Math]::Max(0, $padding - [Math]::Min($beforeMargin, $firstBlock.Margin.Top))
        }
        $sec.Padding = [Windows.Thickness]::new(0, $padding, 0, $bottom * $height)
    }
    if ($isl) {
        $prev = if ($isl.First) { $Ed.Units[$isl.First - 1].End } else { 0 }
        $gapStart = $prev + $(if ($isl.First) { 1 } else { 0 })
        $bottom = if ($isl.Last -eq $Ed.Units.Count - 1) { [Math]::Max(0, $Ed.Lines.Count - $isl.End) } else { 0 }
        $isl.Holder.Padding = [Windows.Thickness]::new(0, [Math]::Max(0, $isl.Start - $gapStart) * $height, 0, $bottom * $height)
        # 빈 줄은 TextBox 자체가 줄 높이를 차지한다. 문단 아래 여백까지 더하지 않는다.
        if ($isl.Last -lt $isl.First) {
            $isl.Holder.Margin = [Windows.Thickness]::new(0)
            $side = $Ed.IslandBox.Margin.Left
            $Ed.IslandBox.Margin = [Windows.Thickness]::new($side, 0, $side, 0)
            if ($isl.First -gt 0 -and $isl.First -lt $Ed.Units.Count -and $isl.Start -eq $prev -and -not $Ed.IslandBox.Text.Trim()) {
                # 구분 빈 줄 자체를 고칠 때도 첫 줄을 중복해 세지 않는다. 입력칸의 커서는 유지한다.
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

# 단위 번호 Index까지는 바로 그린다 (그 자리로 섬을 열 때)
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

# 줄 번호가 든 단위 번호. 없으면 바로 앞 단위(들어갈 자리), 맨 앞이면 -1.
# 단위는 Start 차례이고 겹치지 않으므로 둘로 나눠 찾는다 (긴 글에서 키마다 훑지 않게)
function Find-WtMemoUnitIndex($Ed, [int]$Line) { Get-WtMemoUnitBefore $Ed ($Line + 1) -Start }

# Start(-Start) 또는 End가 Line 이하인 마지막 단위 번호. 없으면 -1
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

# Start가 Line 이상인 첫 단위 번호. 없으면 Units.Count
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
# 항목 섬: 섬이 한 줄짜리 목록 항목 하나만 덮으면 그 줄의 앞머리(들여쓰기 · 표지 · 체크 상자)는 입력칸에 넣지 않고
# 섬이 따로 든다($isl.Prefix). 화면에는 표지 보기가 그린 그대로의 표지를 보이고 입력칸에는 글만 있다.
#   섬의 원문 = Prefix + 입력칸 글 (늘 이 약속. Get-WtMemoIslandText)
#   줄 · 칸 ↔ 입력칸 위치(Get-WtMemoIslandIndex · Get-WtMemoIslandCaret), 편집 명령의 글 · 위치(Get-WtMemoBoxState · Invoke-WtMemoBoxEdit)는 원문 기준이다.
# 여러 줄 · 여러 항목에 걸친 섬, 이어진 줄이 있는 항목, 내용이 또 목록 · 제목 · 인용 · 코드인 항목은 예전처럼 원문 섬(Prefix = '')이다.
$script:itemLead = [regex]'^([ \t]*)(?:[-*+]|\d{1,9}[.)])( {1,4})(\[[ xX]\][ \t]+)?'
# 항목 내용이 이것으로 시작하면 글이 아니라 또 다른 블록이다(원문 섬으로 둔다)
$script:itemBlock = [regex]'^(?:[-*+](?:[ \t]|$)|\d{1,9}[.)](?:[ \t]|$)|#{1,6}(?:[ \t]|$)|>|```|~~~|[ \t]|([-*_])(?:[ \t]*\1){2,}[ \t]*$)'
# 커서가 선 빈 목록 항목 줄을 나눌 때 붙이는 보이지 않는 글자(폭 없는 공백). 그 줄을 글이 있는 항목으로 읽게 한다(Split-WtMemoIsland)
$script:itemPad = [string][char]0x200B

# 줄의 목록 앞머리(정규식으로만 본 것). 목록 줄이 아니거나 내용이 또 블록이면 ''
function Get-WtMemoLineLead([string]$Line) {
    $m = $script:itemLead.Match($Line)
    if (-not $m.Success -or $script:itemBlock.IsMatch($Line.Substring($m.Length))) { return '' }
    $m.Value
}

# 섬이 단위 First 하나만 덮고 그것이 한 줄짜리 목록 항목(그린 것도 목록)이면 그 줄의 앞머리. 아니면 ''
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

# 섬의 원문(줄바꿈은 입력칸 그대로 \r\n)
function Get-WtMemoIslandText($Ed) { (Get-WtMemoIslandPrefix $Ed) + $Ed.IslandBox.Text }

# 입력칸에 없는 앞머리 길이: 항목 섬의 상자면 Prefix 길이, 그 밖(원문 칸 · 원문 섬)에는 0
function Get-WtMemoBoxShift($Box) {
    $ed = $Box.Tag
    if ($ed.Island -and [object]::ReferenceEquals($Box, $ed.IslandBox)) { return ([string]$ed.Island.Prefix).Length }
    0
}

# 입력칸 글자가 그린 문단 글자보다 아래로 내려앉는 높이. 입력칸은 줄 높이 안에서 글자를 아래쪽에 두고(BlockLineHeight),
# 문서의 문단은 위쪽에 둔다. 항목 섬에서는 표지 옆 글자가 그린 자리 그대로 있게 이만큼 올려 그린다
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

# 섬 판의 모양을 지금 섬에 맞춘다. 항목 섬이면 표지 보기를 그린 항목(Sections[First])에 맞춰 보이고 입력칸을 글 자리로 민다.
# 원문 섬이면 표지 보기를 숨긴다. 표지를 그릴 수 없으면(그린 것이 목록이 아님) $false: 부르는 쪽이 원문 섬으로 바꾼다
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
        # 끝낸 할 일은 그린 글처럼 흐린 글자색으로 고친다. 그 밖에는 섬 글꼴 그대로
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

# 항목 섬을 원문 섬으로 바꾼다: 입력칸에 앞머리까지 넣고 표지 보기를 숨긴다. 커서 · 선택은 같은 글자에 둔다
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

# 항목 섬(할 일)의 완료 표시를 바꾼다: 앞머리의 [ ] ↔ [x]. 입력칸 글 · 커서는 그대로 두고 표지 보기와 둘레만 다시 맞춘다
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

# 입력칸 글이 바뀐 뒤 커서가 있는 원문 줄만 본다. 항목 섬의 첫 줄은 입력칸 밖의 표지도 포함한다.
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

# 줄 · 칸 자리에 섬을 연다. 그 줄이 든 단위 전체(빈 줄이면 그 줄만)를 섬으로 바꾼다
function Open-WtMemoIslandAt($Ed, [int]$Line, [int]$Col, [int]$ToLine = -1, [int]$ToCol = -1, [switch]$NoFocus, [switch]$Raw) {
    # 줄 번호는 섬을 닫은 뒤 기준이다. 먼저 닫아야 단위 목록이 맞는다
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

# [from, to] 줄을 덮는 단위들의 줄 범위 [Start, End)
function Get-WtMemoUnitRange($Ed, [int]$From, [int]$To) {
    $units = $Ed.Units
    if (-not $units.Count) { return @(0, $Ed.Lines.Count) }
    $a = Find-WtMemoUnitIndex $Ed $From
    $b = Find-WtMemoUnitIndex $Ed $To
    # 끝 줄이 단위 안이면 그 단위 전체로 넓힌다. 빈 줄(어느 단위에도 없는 줄)이면 그 줄만 (앞 단위는 그린 그대로)
    $start = $From; $end = $To + 1
    if ($a -ge 0 -and $units[$a].End -gt $From) { $start = $units[$a].Start }
    if ($b -ge 0 -and $units[$b].End -gt $To) { $end = [Math]::Max($end, $units[$b].End) }
    @($start, [Math]::Min($end, $Ed.Lines.Count))
}

# -Raw: 한 줄짜리 목록 항목이어도 원문 섬으로 연다(앞머리 안의 글자를 고르거나 고칠 때). 닫을 때까지 원문 섬으로 남는다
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
        # 섬이 덮는 단위(First..Last)의 Section을 빼고 그 자리에 섬을 넣는다. 덮는 단위가 없으면 Last = First - 1
        $first = (Get-WtMemoUnitBefore $Ed $Start) + 1          # End가 Start 이하인 단위 다음
        $last = (Get-WtMemoUnitAfter $Ed $End) - 1              # Start가 End 이상인 단위 앞
        # 단위 일부만 덮으면 나머지 줄이 화면에서 사라지므로 덮는 단위 전체로 넓힌다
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
            # 첫 자연 배치에서 이전과 같은 문서 좌표를 비교한다. 줄바꿈과 블록 사이 여백 접기도 이 높이에 포함된다.
            $Ed.HeightHandler = [EventHandler]{
                if (-not $next.HasValidLayout -or -not $panel.IsArrangeValid -or $panel.ActualHeight -le 0) { return }
                $extra = (& $edge $nextSection $Ed.Live) + $Ed.Live.VerticalOffset - $documentTop - $targetHeight
                if ($extra -lt -0.5) { $panel.MinHeight = $panel.ActualHeight - $extra }
                elseif ($extra -gt 0.5) {
                    $bottom = $holder.Margin.Bottom
                    if ($bottom -gt 0) {
                        $holder.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Max(0, $bottom - $extra))
                        $Ed.Island.FittedMargin = $holder.Margin
                        # 다음 블록과 겹친 여백은 실제로 줄어든 높이에서 빠진다.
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
            # 거꾸로 고르기는 줄 이동 명령을 쓰므로 배치가 끝나 있어야 한다 (앞 → 뒤는 배치 없이 고른다)
            if ($to -lt $caret) { $Ed.Live.UpdateLayout() }
            Select-WtMemoIslandRange $box $caret $to
        } else {
            $box.Select($caret, 0)
        }
        if (-not $NoFocus) { [void]$box.Focus() }
        # 커서를 화면 안으로: 배치가 끝난 뒤에 한다 (여기서 배치를 강제하면 블록을 옮길 때마다 느리다)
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

# 선택을 anchor → active 방향으로 (이어서 Shift+화살표를 누르면 active 쪽이 움직이게).
# TextBox.Select는 늘 앞 → 뒤 방향이라, 거꾸로 고를 때는 anchor에 커서를 두고 선택 명령으로 넓힌다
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

# 섬 글꼴: 제목 하나면 그 단계 크기, 코드 블록 하나면 코드 글꼴, 그 밖에는 본문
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

# 줄 · 칸 → 섬 글자 위치 (섬 글은 \r\n)
function Get-WtMemoIslandIndex($Ed, [int]$Line, [int]$Col) {
    $isl = $Ed.Island
    $lines = @($Ed.IslandBox.Text -split "\r?\n")
    $rel = [Math]::Max(0, [Math]::Min($Line - $isl.Start, $lines.Count - 1))
    $idx = 0
    for ($i = 0; $i -lt $rel; $i++) { $idx += $lines[$i].Length + 2 }
    # 항목 섬: 첫 줄의 앞머리는 입력칸에 없다. 앞머리 안의 칸은 글 맨 앞으로
    if ($rel -eq 0) { $Col -= ([string]$isl.Prefix).Length }
    $idx + [Math]::Max(0, [Math]::Min($Col, $lines[$rel].Length))
}

# 섬 글자 위치 → 줄 · 칸 (글 전체 기준)
function Get-WtMemoIslandCaret($Ed, [int]$Index = -1) {
    $box = $Ed.IslandBox
    if ($Index -lt 0) { $Index = $box.CaretIndex }
    $before = $box.Text.Substring(0, [Math]::Min($Index, $box.Text.Length))
    $parts = @($before -split "\r?\n")
    $col = $parts[-1].Length
    if ($parts.Count -eq 1) { $col += ([string]$Ed.Island.Prefix).Length }
    @{ Line = $Ed.Island.Start + $parts.Count - 1; Col = $col }
}

# 섬을 닫는다: 안 고쳤으면 그려 둔 Section을 그 자리에 돌려놓고, 고쳤으면 줄을 되돌려 넣고 그 둘레만 다시 나눠 그린다
function Close-WtMemoIsland($Ed, [switch]$NoRender) {
    $isl = $Ed.Island
    if (-not $isl) { return }
    $box = $Ed.IslandBox
    $Ed.Busy++
    try {
        # 블록 이동 · 모드 전환에서도 입력기가 연결된 입력칸에서 포커스를 먼저 넘긴다.
        if ($box.IsKeyboardFocused) { [void]$Ed.Live.Focus() }
        $Ed.ImePending = $null; $Ed.LeavePending = $null; $Ed.SplitWanted = $null
        $Ed.Caret = Get-WtMemoIslandCaret $Ed
        $text = Get-WtMemoIslandText $Ed
        $doc = $Ed.Live.Document
        $Ed.Island = $null
        # 섬 다음 블록을 기억해 두고 섬을 뺀다 (그 앞에 다시 넣는다)
        $after = $isl.Holder.NextBlock
        [void]$doc.Blocks.Remove($isl.Holder)
        Reset-WtMemoIslandHeight $Ed
        $isl.Holder.Child = $null
        # 빈 목록 항목 줄을 글이 있는 항목으로 보고 나눠 둔 섬(Pad)은 안 고쳤어도 둘레를 다시 나눈다: 닫힌 뒤에는 마크다운 그대로 그린다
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
# 고친 것에 줄바꿈이 들거나 빠졌는가. 바뀐 곳(TextChange)만 본다 (긴 섬에서 키마다 글 전체를 훑지 않게)
function Test-WtMemoLineChange([string]$Prev, [string]$Text, $Changes) {
    $list = @($Changes)
    if ($list.Count -ne 1) { return ($Prev.Split("`n").Count -ne $Text.Split("`n").Count) }
    $c = $list[0]
    if ($c.AddedLength -and $c.Offset + $c.AddedLength -le $Text.Length -and $Text.IndexOf("`n", $c.Offset, $c.AddedLength) -ge 0) { return $true }
    if ($c.RemovedLength -and $c.Offset + $c.RemovedLength -le $Prev.Length -and $Prev.IndexOf("`n", $c.Offset, $c.RemovedLength) -ge 0) { return $true }
    $false
}

# 섬 나누기를 남긴다. 고치는 중(편집 명령이 글을 바꾸고 커서를 놓는 사이)에는 나누지 않도록 지금 하던 일이 끝난 뒤(Normal)에 한다.
# 한글 조합 중이면 확정 뒤에, 조합 중 키의 뒤처리(Add-WtMemoImePending)가 남았으면 그 뒤에 다시 부른다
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

# 흔한 코드 블록은 첫 줄의 울타리가 맨 끝 줄에서만 다시 나오면 안에서 몇 줄을 고쳐도 한 단위다.
# 들여쓰기 · 긴 울타리 · 복잡한 언어 이름 · 중간의 닫기 후보는 원래 파서로 확인한다.
function Test-WtMemoSingleFence([string]$Text) {
    if ($Text -notmatch '\A(```|~~~)[\w.+#-]*\r?\n') { return $false }
    $mark = $Matches[1]
    if (-not $Text.EndsWith("`n$mark", [StringComparison]::Ordinal)) { return $false }
    [regex]::Match($Text, '\n[ \t]*' + $mark).Index -eq $Text.Length - 4
}

# 섬 글을 다시 나눠, 커서(고른 곳)가 든 단위만 섬으로 남기고 나머지는 그린다. 빈 줄에 섰으면 그 빈 줄들만.
# 이미 그 단위만 덮고 있으면 섬은 그대로 두고 글꼴만 맞춘다(``` 를 치면 코드 글꼴).
# 섬 상자는 문서에서 빼지 않고 그 자리에 둔다(포커스 · 입력기가 끊기지 않고, 긴 글에서 배치가 덜 든다). 섬 앞 · 뒤로 나간 단위만 그려 넣는다.
# 아래 글 전체를 다시 나눠야 하면(울타리 · 주석 · 수식) 섬을 닫고 다시 연다
# 섬 모양(항목 섬 ↔ 원문 섬 · 표지)도 여기서 맞춘다: 나눈 뒤 섬이 한 줄짜리 목록 항목 하나면 항목 섬으로, 아니면 원문 섬으로.
# -Force: 섬 밖 줄(자식 항목의 들여쓰기 등)을 줄 목록에서 바로 고친 뒤 부른다. 섬이 그 단위만 덮고 있어도 둘레를 다시 나눠 그린다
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
    # 커서가 표지만 있는 빈 목록 항목 줄('  - ')에 서 있으면 그 줄을 글이 있는 항목으로 보고 나눈다(보이지 않는 글자를 붙여서).
    # 마크다운에서 빈 항목은 바로 위 글 줄을 끊지 못해 그 줄에 이어진 글(- 는 제목 밑줄)이 된다. 그대로 나누면 Enter → Tab으로 만든
    # 빈 하위 항목이 위 항목과 한 덩어리 원문으로 바뀌어 버린다. 글을 치면 진짜 항목이 되므로, 고치는 동안에는 항목으로 둔다
    $padLine = -1
    if (-not $hasSel -and -not $isl.Raw) {
        $cur = $lines[$a.Line - $isl.Start]
        if ($cur -and (Get-WtMemoLineLead $cur) -ceq $cur) { $padLine = $a.Line }
    }
    $parse = $lines
    if ($padLine -ge 0) { $parse = [string[]]$lines.Clone(); $parse[$padLine - $isl.Start] += $script:itemPad }
    # 섬 글만 나눈다(줄 번호는 글 전체 기준). 실제 범위는 섬을 열 때 글 전체의 단위로 다시 맞춘다
    $units = Get-WtMarkdownUnits ($parse -join "`n") -LineOffset $isl.Start
    if ($null -eq $units) { $units = @() }
    $from = $a.Line; $to = $z.Line + 1
    $mine = [Collections.Generic.List[object]]::new()
    foreach ($u in $units) {
        if ($u.End -gt $a.Line -and $u.Start -le $z.Line) { $mine.Add($u); $from = [Math]::Min($from, $u.Start); $to = [Math]::Max($to, $u.End) }
    }
    if (-not $mine.Count) {
        # 빈 줄: 섬 안에서 이어진 빈 줄까지
        while ($from -gt $isl.Start -and -not $lines[$from - 1 - $isl.Start].Trim()) { $from-- }
        while ($to -lt $islEnd -and -not $lines[$to - $isl.Start].Trim()) { $to++ }
    }
    # 섬 글만 보고 바라는 앞머리: 한 줄짜리 목록 줄이면 그 앞머리. 지금 섬의 것과 다르면(표지를 막 쳤다 · 지웠다 · 할 일로 바꿨다)
    # 둘레를 다시 나눠 섬 모양을 맞춘다. 문맥상 목록이 아니라고 이미 판정한 글(NoFit)은 다시 묻지 않는다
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
        # 단위가 하나도 없는 글(새 메모)은 「넓은 변화」로 보고 섬을 닫았다 다시 열어 왔다(섬 상자를 떼었다 붙여 포커스가 잠깐 끊긴다).
        # 섬 모양을 맞추려는 것이면(새 메모 첫 줄에 '* '를 막 침: 바로 이어서 글을 친다) 섬 자리를 그대로 두고 둘레를 나눈다.
        # 울타리 · 주석 · 수식 표시가 든 글은 예전 길 그대로
        $bare = -not $Ed.Units.Count -and $refit -and -not @($lines | Where-Object { $_ -match '^\s{0,3}(```|~~~)' }).Count -and
            (Get-WtMemoWideMarks ($lines -join "`n")) -ceq '0|0|0'
        if ((-not $bare -and (Test-WtMemoWideChange $Ed $isl $lines)) -or $isl.Last -ge $Ed.Rendered) {
            Close-WtMemoIsland $Ed
            if ($hasSel) { Open-WtMemoIsland $Ed $from $to $a.Line $a.Col $z.Line $z.Col -NoFocus:(-not $hadFocus) -Raw:$isl.Raw }
            else { Open-WtMemoIsland $Ed $from $to $a.Line $a.Col -NoFocus:(-not $hadFocus) -Raw:$isl.Raw }
            return
        }
        # 섬 글을 줄 목록에 넣고 둘레를 다시 나눈다. [from, to)에 걸친 단위는 섬이 계속 덮는다(그 Section은 만들어 두기만)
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
        # 글만 보면 목록 줄인데 문맥상 목록 항목이 아니면(앞 문단에 이어지는 줄 등) 그 앞머리로는 다시 묻지 않는다
        $noFit = if (-not $prefix -and $want -and $start -eq $isl.Start) { $want } else { '' }
        Reset-WtMemoIslandHeight $Ed
        $Ed.Island = @{ Start = $start; End = $end; Holder = $isl.Holder; Original = $text; First = $first; Last = $last; Style = $style; Prefix = $prefix; Raw = [bool]$isl.Raw; NoFit = $noFit; Pad = $padLine }
        $isl.Holder.ClearValue([Windows.Documents.Block]::MarginProperty)
        if (-not (Set-WtMemoIslandHost $Ed)) { $Ed.Island.Prefix = ''; $prefix = ''; [void](Set-WtMemoIslandHost $Ed) }
        $boxText = $text.Substring($prefix.Length)
        $Ed.IslandPrev = $boxText
        $Ed.SplitWanted = $null
        # 글 바꾸기와 커서 놓기를 한 묶음으로 (따로 하면 바꿀 때마다 입력기 쪽이 배치를 다시 재게 해서 긴 글에서 느리다)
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
        # 위쪽 블록 높이가 바뀌었을 수 있으니 배치 뒤에 커서를 화면 안으로 (Open-WtMemoIsland와 같게)
        Request-WtMemoIslandCaret $Ed
    } finally { $Ed.Busy-- }
}

# 섬에서 고친 것이 아래 글 전체의 뜻을 바꿀 수 있는가: 코드 울타리 줄(짝 · 길이 · 글자), HTML 주석 열고 닫기(<!-- -->), 수식 블록($$)
function Test-WtMemoWideChange($Ed, $Isl, [string[]]$NewLines) {
    if (-not $Ed.Units.Count) { return $true }
    $oldText = $Isl.Original -split "\r?\n"
    # YAML 속성은 문서 맨 앞에서만 열리고 빈 줄을 넘어 닫힌다.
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
    # 닫힌 코드 안의 HTML 주석과 수식 표시는 뒷문단에 영향을 주지 않는다.
    if ($Isl.Style -eq 'Memo.IslandCode' -and (Test-WtMemoSingleFence $Isl.Original) -and (Test-WtMemoSingleFence ($NewLines -join "`n"))) { return $false }
    (Get-WtMemoWideMarks ($oldText -join "`n")) -cne (Get-WtMemoWideMarks ($NewLines -join "`n"))
}

# 들여쓰기 없는 목록 표지 줄의 표지 종류: '-' · '*' · '+', 번호 목록은 구분 기호 '.' · ')'. 아니면 ''.
# 같은 종류의 표지 줄은 앞 항목 뒤에서 늘 새 형제 항목이다 (다른 종류면 앞 문단에 이어지는 글일 수 있다)
function Get-WtMemoTopMarker([string]$Line) {
    $m = [regex]::Match($Line, '^(?:([-*+])|\d{1,9}([.)]))(?:[ \t]|$)')
    if (-not $m.Success) { return '' }
    if ($m.Groups[1].Success) { return $m.Groups[1].Value }
    $m.Groups[2].Value
}

# 단위 번호 Index가 든 목록(이어진 목록 항목 단위들)이 빽빽한가: 항목 사이 · 항목 안에 빈 줄이 없다. 목록마다 한 번만 센다($Memo)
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

# 고친 섬 둘레만 다시 나눈다. 같이 다시 나누는 이웃(문맥에 따라 모양이 바뀔 수 있어서):
#   빈 줄 없이 붙은 단위, 같은 목록(ListId)의 항목, 들여 쓴 줄로 시작하는 쪽의 앞 단위
# 아래 글 전체의 뜻이 바뀔 수 있으면(Test-WtMemoWideChange) 전체를 다시 나눈다.
# $Hole(섬 나누기): @{ From; To; Holder } 줄 범위에 걸친 단위는 문서에 넣지 않고 섬이 계속 덮는다. 섬 상자(Holder)는 문서에 그대로 있고,
#   그 앞 단위는 Holder 앞에, 뒤 단위는 $After 앞에 넣는다. 덮는 단위 번호를 $Hole.First · Last에 적어 준다(없으면 Last = First - 1)
function Update-WtMemoRegion($Ed, $Isl, [int]$NewCount, $After, $Hole = $null) {
    $units = $Ed.Units
    $delta = $NewCount - ($Isl.End - $Isl.Start)
    $islText = @($Ed.Lines.GetRange($Isl.Start, $NewCount))
    # 섬을 남기는 경우($Hole)는 Split-WtMemoIsland가 이미 확인했다.
    if (-not $Hole -and (Test-WtMemoWideChange $Ed $Isl $islText)) {
        # 섬 다음 블록부터 끝까지 이미 문서에 있으니 전체를 새로 꾸린다
        Update-WtMemoLive $Ed
        return
    }
    $listy = '^\s*([-*+]|\d{1,9}[.)])(\s|$)'
    $hasList0 = ($islText -match $listy).Count -gt 0
    for ($i = $Isl.First; $i -le $Isl.Last; $i++) { if ($units[$i].Kind -eq 'list-item') { $hasList0 = $true } }
    # 빽빽한 목록에서 영역 끝과 이웃 항목이 들여쓰기 없는 같은 표지 줄(형제 항목)이면 목록 나머지는 같이 나누지 않는다 (긴 목록에서 Enter마다 목록 전체를 나누지 않게).
    # 느슨한 목록(항목 사이 · 안에 빈 줄)은 항목 하나만 바뀌어도 모든 항목 모양이 바뀐다. 섬 글에 빈 줄이 있으면 새로 느슨해질 수 있으니 그때도 예전처럼 목록 전체.
    # 나눈 뒤 영역 끝이 정말 맨 앞 목록 항목인지 보고(앞 문단에 이어지는 글이면 아님), 아니면 목록 전체로 다시 나눈다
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
                # 영역 첫 글 줄이 들여 써 있으면 앞 단위에 따라 뜻이 바뀐다(목록 이어 쓰기 · 코드)
                $firstText = $null
                for ($l = $rs; $l -lt $re; $l++) { if ($Ed.Lines[$l].Trim()) { $firstText = $Ed.Lines[$l]; break } }
                $indented = $firstText -and $firstText -match '^\s'
                # 목록 표지로 시작하면(빈 항목 '1. ' 등) 앞 글에 따라 목록 · 문단이 갈리므로 앞 단위를 하나 같이 본다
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
        # 바로 뒤 빈 줄까지 같이 나눈다. 닫히지 않은 울타리 · 들여 쓴 코드 · 빈 목록 항목은 뒤 빈 줄을 자기 것으로 잡는다 (빈 줄은 어느 단위의 시작도 아니다)
        $reParse = $re
        while ($reParse -lt $Ed.Lines.Count -and -not $Ed.Lines[$reParse].Trim()) { $reParse++ }
        $regionLines = [string[]]@($Ed.Lines.GetRange($rs, $reParse - $rs))
        # 섬 나누기가 정한 줄($Hole.Pad: 커서가 선 빈 목록 항목)은 글이 있는 항목으로 읽는다. 단위의 원문(Text)은 실제 줄 그대로 둔다
        $pad = if ($Hole -and $null -ne $Hole.Pad -and $Hole.Pad -ge $rs -and $Hole.Pad -lt $reParse) { [int]$Hole.Pad } else { -1 }
        if ($pad -ge 0) { $regionLines[$pad - $rs] += $script:itemPad }
        $region = $regionLines -join "`n"
        $fresh = Get-WtMarkdownUnits $region -LineOffset $rs   # 배열 하나로 돌려준다 (@()로 다시 감싸지 않는다)
        if ($null -eq $fresh) { $fresh = @() }
        if ($pad -ge 0) {
            foreach ($u in $fresh) { if ($u.Start -le $pad -and $u.End -gt $pad) { $u.Text = @($Ed.Lines.GetRange($u.Start, $u.End - $u.Start)) -join "`n" } }
        }
        if (-not ($upSib -or $downSib)) { break }
        # 형제 항목으로 보고 멈춘 끝: 영역 첫 단위가 맨 앞 줄에서 시작하는 깊이 0 항목, 마지막 단위가 끝 줄 하나짜리 깊이 0 항목이어야 한다
        $ok = $fresh.Count -gt 0
        if ($ok -and $upSib) { $f = $fresh[0]; $ok = $f.Kind -eq 'list-item' -and $f.Depth -eq 0 -and $f.Start -eq $rs }
        if ($ok -and $downSib) { $f = $fresh[$fresh.Count - 1]; $ok = $f.Kind -eq 'list-item' -and $f.Depth -eq 0 -and $f.Start -eq $re - 1 -and $f.End -eq $re }
        if ($ok) { break }
        $allowSibling = $false
    }

    $doc = $Ed.Live.Document
    $removed = $b - $a + 1
    $wasRendered = $b -lt $Ed.Rendered
    # 다시 나누기 전 영역의 단위 · Section (섬이 덮었던 First..Last의 Section은 이미 문서에서 빠져 있음)
    $oldUnits = @(for ($i = $a; $i -le $b; $i++) { $units[$i] })
    $oldSecs = @(for ($i = $a; $i -le $b; $i++) { $Ed.Sections[$i] })
    for ($i = $b + 1; $i -lt $units.Count; $i++) { $units[$i].Start += $delta; $units[$i].End += $delta }
    $units.RemoveRange($a, $removed)
    $Ed.Sections.RemoveRange($a, $removed)
    $units.InsertRange($a, [object[]]$fresh)
    $Ed.Sections.InsertRange($a, [object[]]::new($fresh.Count))
    if ($wasRendered) { $Ed.Rendered += $fresh.Count - $removed } else { $Ed.Rendered = [Math]::Min($Ed.Rendered, $a) }
    # 목록 번호 · 마지막 표시를 앞뒤 하나씩 넓혀 다시 매긴다. 이웃의 여백이 바뀌면 다시 그린다
    $from = [Math]::Max(0, $a - 1); $to = [Math]::Min($units.Count - 1, $a + $fresh.Count)
    $before = @(for ($i = $from; $i -le $to; $i++) { $units[$i].Last })
    Set-WtMemoListIds $Ed $units $from $to
    # 섬 앞 · 뒤에서 다시 나눠도 같은 단위(Get-WtMemoUnitKey의 종류 · 깊이 · 여백 · 원문이 같음)는 그린 Section을 그 자리에 둔다.
    # 긴 목록에서 Enter를 칠 때 목록 전체를 빼고 다시 넣지 않게. 앞은 섬 앞(First 앞), 뒤는 섬 뒤(Last 뒤)만 본다.
    # 단위가 많을 수 있어 열쇠 함수를 부르지 않고 칸을 바로 견준다. 자리(Start)도 같아야 한다(섬 뒤는 줄 수 차이만큼 옮긴 자리)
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
    # 섬 나누기: 섬이 계속 덮을 새 단위 [cover, coverEnd] (없으면 coverEnd = cover - 1, cover는 섬 뒤 첫 단위)
    $cover = $fresh.Count; $coverEnd = $fresh.Count - 1
    if ($Hole) {
        $cover = 0
        while ($cover -lt $fresh.Count -and $fresh[$cover].End -le $Hole.From) { $cover++ }
        $coverEnd = $cover - 1
        while ($coverEnd + 1 -lt $fresh.Count -and $fresh[$coverEnd + 1].Start -lt $Hole.To) { $coverEnd++ }
        $Hole.First = $a + $cover; $Hole.Last = $a + $coverEnd
    }
    # 나머지 Section은 뺀다
    for ($o = $keep; $o -lt $oldUnits.Count - $keepEnd; $o++) {
        $sec = $oldSecs[$o]
        if ($sec -and $sec.Parent) {
            if ($After -eq $sec) { $After = $sec.NextBlock }
            [void]$doc.Blocks.Remove($sec)
        }
    }
    if ($keepEnd) { $After = $oldSecs[$oldUnits.Count - $keepEnd] }
    # 둔 Section은 새 단위를 단다. 그린 모델의 줄 번호 기준(Base)은 그릴 때 것을 이어 쓴다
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
        # 섬이 덮는 단위의 Section은 만들어 두기만 한다 (섬을 안 고치고 닫으면 이것을 돌려놓는다). 넣은 것과 겹쳐 쓰지 않게 맨 나중에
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
    # 닫는 울타리 뒤 Enter처럼 바뀌지 않은 코드 블록은 위에서 다시 쓴다. 옛 단위에 남은 것만 놓는다.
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

# 섬 안의 휠: TextBox가 휠을 삼키므로 바깥 보기를 직접 굴린다
function Invoke-WtMemoIslandWheel($S, $E) {
    $ed = $S.Tag
    $sv = Get-WtMemoScroller $ed.Live
    if (-not $sv) { return }
    $E.Handled = $true
    $sv.ScrollToVerticalOffset($sv.VerticalOffset - $E.Delta / 120 * 48)
}

# [Start, End) 줄 범위의 앞(Up) · 뒤(Down) 단위. 없으면 $null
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

# 섬 바로 앞뒤 원문 줄로 옮긴다. 빈 줄도 멈추며 위아래 이동은 지금 칸을 지킨다.
function Move-WtMemoIsland($Ed, [ValidateSet('Up', 'Down', 'Left', 'Right', 'Home', 'End')][string]$Dir, [switch]$Extend) {
    $box = $Ed.IslandBox
    $isl = $Ed.Island
    $caret = Get-WtMemoIslandCaret $Ed
    $islLines = @($box.Text -split "\r?\n").Count
    $start = $isl.Start
    $end = $start + $islLines
    if ($Extend) {
        # 선택을 넓힌다: 섬을 옆 단위까지 키우고, 고정된 끝(anchor)에서 옆 단위의 같은 칸까지 고른다
        $selStart = $box.SelectionStart
        $selEnd = $selStart + $box.SelectionLength
        $anchor = Get-WtMemoIslandCaret $Ed $(if ($Dir -eq 'Up') { $selEnd } else { $selStart })
        $active = Get-WtMemoIslandCaret $Ed $(if ($Dir -eq 'Up') { $selStart } else { $selEnd })
        $Ed.Busy++
        try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
        $side = Get-WtMemoNeighbor $Ed $start $end $Dir
        if (-not $side) {
            # 더 갈 단위가 없으면 글 처음 · 끝까지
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
    # 위아래로 옮길 때 지키는 칸은 글 기준이다: 목록 줄이면 앞머리(들여쓰기 · 표지) 뒤부터 센다. 깊이가 다른 항목 사이를 오가도 글자 자리가 이어진다
    $fromLine = [string]@((Get-WtMemoIslandText $Ed) -split "\r?\n")[$caret.Line - $start]
    $textCol = [Math]::Max(0, $caret.Col - (Get-WtMemoLineLead $fromLine).Length)
    $Ed.Busy++
    try { Close-WtMemoIsland $Ed } finally { $Ed.Busy-- }
    # 빈 줄도 원문의 한 줄이다. 이웃 단위로 건너뛰기 전에 바로 옆 줄에 섬을 연다.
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

# 섬을 앞(또는 뒤) 단위까지 넓히고 커서는 그대로 둔다 (지우기로 블록을 이을 때)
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

# 경계의 빈 줄만 한 줄 지운다. 블록 안의 빈 줄은 원래 입력 처리에 맡긴다.
function Remove-WtMemoBoundaryBlank($Ed, [switch]$Next) {
    $isl = $Ed.Island
    $box = $Ed.IslandBox
    $blankIsland = $isl.Last -lt $isl.First -and -not $box.Text.Trim()
    $check = if ($blankIsland) { $isl.Start } elseif ($Next) { $isl.End } else { $isl.Start - 1 }
    if ($check -lt 0 -or $check -ge $Ed.Lines.Count -or $Ed.Lines[$check].Trim()) { return $false }
    $unit = Find-WtMemoUnitIndex $Ed $check
    if ($unit -ge 0 -and $Ed.Units[$unit].End -gt $check) { return $false }
    # 문단 앞의 빈 줄도 섬이 덮게 하면 지금 입력칸 그대로 잇는다. 닫았다가 같은 자리에 다시 열 필요가 없다.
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
# 글자 위치가 든 화면 줄(줄바꿈 포함 · 접힌 줄 기준). 섬을 막 열어 배치 전이면 -1이 나오므로 그때만 배치를 맞춘다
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
        # 한글 조합 중에 누른 ↑↓: 입력기가 글자를 확정한 뒤에, 커서가 그대로면(블록 끝이면) 옆 블록으로 간다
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
            # Key.PageUp · PageDown은 Prior · Next와 같은 값이라 글자로는 Prior · Next로 나온다
            { $_ -in 'Prior', 'PageUp' } { $E.Handled = Move-WtMemoIslandPage $ed -1 }
            { $_ -in 'Next', 'PageDown' } { $E.Handled = Move-WtMemoIslandPage $ed 1 }
            'Back' {
                # 항목 섬의 글 맨 앞: 표지 쪽을 지운다(안쪽 항목은 한 단계 밖으로, 맨 바깥은 표지를 지워 보통 줄로). 위 줄과 잇지 않는다
                if ($noSel -and $caret -eq 0 -and -not $ctrl -and -not $shift -and -not $alt -and $ed.Island.Prefix) { Invoke-WtMemoItemBackspace $ed; $E.Handled = $true; break }
                # 섬 안의 줄바꿈은 입력칸이 지운다. 글이 바뀐 뒤에는 이미 앞줄 끝이다.
                if ($noSel -and -not $ctrl -and -not $alt -and $caret -gt 0 -and $box.Text[$caret - 1] -eq "`n") { Push-WtMemoBackspaceUndo $ed }
                if ($noSel -and $caret -eq 0 -and -not $ctrl -and (Remove-WtMemoBoundaryBlank $ed)) { $E.Handled = $true; break }
                if ($noSel -and $caret -eq 0 -and -not $ctrl -and $ed.Island.Start -gt 0) {
                    Push-WtMemoBackspaceUndo $ed
                    Join-WtMemoIsland $ed
                    # 이은 자리에서 지우기를 한 번 한다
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
                # 섬 뒤에 줄이 남아 있을 때만 잇는다 (섬을 닫기 전 번호끼리 비교)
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
                    # 모두 선택: 섬을 글 전체로 넓힌다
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

# PageUp/PageDown: 바깥 보기를 한 화면 굴리고 그 자리 단위로 섬을 옮긴다
function Move-WtMemoIslandPage($Ed, [int]$Dir) {
    $sv = Get-WtMemoScroller $Ed.Live
    if (-not $sv) { return $false }
    $box = $Ed.IslandBox
    # 섬을 연 뒤 미뤄 둔 '커서를 화면 안으로'가 아직이면 먼저 한다 (스크롤 자리가 커서 기준이어야 한 화면씩 간다)
    if ($Ed.CaretPending) {
        $Ed.Live.UpdateLayout()
        Show-WtMemoIslandCaret $Ed
        $Ed.CaretPending = $false
        $Ed.Live.UpdateLayout()
    }
    $r = $box.GetRectFromCharacterIndex($box.CaretIndex)
    $pt = $box.TranslatePoint([Windows.Point]::new($r.X, $r.Y + $r.Height / 2), $Ed.Live)
    # 아래로 갈 때 아직 안 그린 단위가 있으면 한 화면 넘게 먼저 그린다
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
    # 마지막 글자가 보여도 문단 아래 여백이나 끝 빈 줄 때문에 스크롤은 덜 내려갈 수 있다.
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
# 블록 자체의 위 · 아래 좌표(바깥 Margin 제외). 코드 면 안쪽 여백은 클릭 간격에 섞지 않는다.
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

# 여백은 그대로 두고 누른 높이를 그 여백에 들어 있는 원문 빈 줄 하나에 대응시킨다.
function Find-WtMemoBlankHit($Ed, $Point, $Block) {
    $isl = $Ed.Island
    $delta = if ($isl) { @($Ed.IslandBox.Text -split '\r?\n').Count - ($isl.End - $isl.Start) } else { 0 }
    foreach ($next in @($Block, $Block.NextBlock)) {
        $prev = if ($next) { $next.PreviousBlock } else { $Block }
        $from = 0; $to = $Ed.Lines.Count + $delta
        # WPF 블록끼리 -eq로 견주면 형 변환 생성자가 부모를 바꿀 수 있으므로 참조로 견준다.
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
            # 첫 구분 줄은 블록 기본 여백이고, 그 뒤 빈 줄마다 본문 줄 높이다.
            $row = [Math]::Max(0, ($to - $from) - [Math]::Ceiling(($bottom - $Point.Y) / (Get-WtFontSize 'BodyLine')))
            $line = $from + [int]$row
            return @{ Line = $line; Col = 0; Unit = $null }
        }
    }
    $null
}

# 보기 좌표 → 원문 줄 · 칸. 그린 글자를 원문과 차례로 맞춰 본다 (기호 · 아이콘은 건너뜀).
# 표는 가로 스크롤 칸 안의 문서라서 그 안 자리를 찾고(옮긴 만큼 따라감), 그린 글은 표 블록 앞까지 + 표 문서 처음부터 그 자리까지다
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
    # 본문이 숫자로 시작해도 보이지 않는 번호 표지의 숫자와 맞추지 않는다.
    $lead = if ($u.Kind -eq 'list-item' -and $u.End -eq $u.Start + 1) { Get-WtMemoLineLead $u.Text } else { '' }
    $offset = $lead.Length + (Get-WtMemoSourceOffset $rendered $u.Text.Substring($lead.Length))
    $parts = @($u.Text.Substring(0, $offset) -split "`n")
    $line = $u.Start + $parts.Count - 1
    # 섬에서 줄 수가 바뀌었으면 섬 아래 단위의 줄 번호를 그만큼 옮긴다 (섬을 닫기 전 번호라서)
    $isl = $Ed.Island
    if ($isl -and $u.Start -ge $isl.End) { $line += @($Ed.IslandBox.Text -split "\r?\n").Count - ($isl.End - $isl.Start) }
    @{ Line = $line; Col = $parts[-1].Length; Unit = $u }
}

# 편집 보기의 표 가로 위치를 기억하는 열쇠(Markdown.psm1 TableKey): 그 표가 든 단위의 시작 줄 + 단위 안 자리.
# 섬을 열고 닫거나 다시 그려도 같은 표다. 섬에서 줄 수가 바뀌었으면 섬 아래 단위는 닫힌 뒤의 줄 번호로 맞춘다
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

# 그린 글의 [Start, End) 글자. TextRange.Text는 표 칸에 걸치면 칸 · 행 전체로 넓혀 버려서 직접 따라가며 모은다.
# 문단 · 줄바꿈 · 칸 경계는 공백 문자로 둔다 (원문과 맞출 때 건너뛴다)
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
    # 그린 글이 공백 · 줄바꿈으로 끝났으면(낱말 사이 · 표 칸 · 다음 줄) 원문의 공백 · 표 칸 기호를 건너 다음 글자 앞에 둔다
    if ($Rendered.Length -and [char]::IsWhiteSpace($Rendered[$Rendered.Length - 1])) {
        while ($j -lt $Source.Length -and $Source[$j] -in ' ', "`t", '|', "`n") { $j++ }
    }
    # 줄 맨 앞이면 제목 · 목록 · 할 일 · 인용 기호 뒤(글자 앞)에 둔다. 항목의 첫 내용이 또 목록 · 인용이면(- - 글 · 1. - 글 · - > 글) 그 기호까지
    if ($j -lt $Source.Length -and ($j -eq 0 -or $Source[$j - 1] -eq "`n")) {
        $m = [regex]::Match($Source.Substring($j), '^\s*(?:>\s?)*(?:#{1,6}\s+|(?:(?:[-*+]|\d{1,9}[.)])\s+(?:>\s?)*)+(?:\[[ xX]\]\s+)?)?')
        $j += $m.Length
    }
    $j
}

function Test-WtMemoClickThrough($El, $Stop) {
    # 문서 안 그림은 시각 트리의 UIElementIsland와 논리 트리의 Hyperlink에 함께 속한다.
    # 시각 부모만 택하면 링크를 잃으므로 이 판정에서만 두 부모 경로를 모두 확인한다.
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
        # 항목 섬의 표지 자리(입력칸 왼쪽)를 누르면 그 항목 글 맨 앞으로. 섬 판은 그린 단위가 아니라서 아래 자리 찾기로는 찾지 못한다
        if ($ed.Island -and $ed.Island.Prefix -and $ed.IslandPanel.IsArrangeValid) {
            $in = $E.GetPosition($ed.IslandPanel)
            if ($in.X -ge 0 -and $in.Y -ge 0 -and $in.X -le $ed.IslandPanel.ActualWidth -and $in.Y -le $ed.IslandPanel.ActualHeight) {
                $box = $ed.IslandBox
                [void]$box.Focus()
                $at = $E.GetPosition($box)
                # 입력칸의 위아래 가장자리(글자를 올려 그려 생긴 틈)면 그 가로 자리의 글자 앞뒤에 커서를 둔다.
                # 표지 자리면: 체크 상자 위는 완료 표시를 바꾸고(그린 체크 표시를 누를 때와 같다. 커서 · 고른 글은 그대로), 아니면 글 맨 앞으로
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
            # 글 아래 빈 곳: 끝으로
            $last = $ed.Lines.Count - 1
            $hit = @{ Line = $last; Col = $ed.Lines[$last].Length }
        }
        Open-WtMemoIslandAt $ed $hit.Line $hit.Col
        $ed.Drag = @{ Line = $hit.Line; Col = $hit.Col }
        [void]$S.CaptureMouse()
        $E.Handled = $true
    } catch { Show-WtError $_ '메모 편집' }
}

# 보기 자체에 포커스가 있을 때(섬 없음, 탭을 바꾼 직후 등) 키를 누르면 커서 자리에 섬을 연다.
# 글자 키는 섬이 포커스를 받은 뒤 입력된다. 화살표는 섬 경계 이동도 처리하고, 나머지 이동 키는 섬만 연다.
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
    # 막 옮긴 섬은 배치 전이라 글자 위치를 물으면 예외가 난다. 누르면서 마우스를 잡을 때(CaptureMouse) 이동이 바로 오므로
    # 이번 것은 건너뛴다. 다음 이동 전에는 배치가 끝나 있다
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
    # 섬 밖으로 끌면 그 단위까지 섬을 넓힌다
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
# $IslandText: 섬 글을 이것으로 보고 찍는다(고치기 전 글). 없으면 지금 글. [string]으로 받으면 $null이 ''가 되므로 형을 두지 않는다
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

# 명령(굵게 · 붙여넣기 · 블록 잇기 …) 전에 지금 상태를 남긴다
function Push-WtMemoUndo($Ed) {
    if ($Ed.Mode -ne 'live') { return }
    Add-WtMemoUndoEntry $Ed (Get-WtMemoSnapshot $Ed)
    $Ed.LastEdit = [datetime]::MinValue
}

# 마지막 글자 확정으로 같은 본문이 이미 기록됐어도 줄을 지우기 직전의 커서를 쓴다.
function Push-WtMemoBackspaceUndo($Ed) {
    Push-WtMemoUndo $Ed
    $caret = Get-WtMemoIslandCaret $Ed
    $Ed.Undo[-1].Line = $caret.Line; $Ed.Undo[-1].Col = $caret.Col
}

# 글자를 칠 때: 쉬었다 다시 치기 시작하면 고치기 전 상태를 남긴다
function Add-WtMemoTypingUndo($Ed) {
    $now = [datetime]::UtcNow
    if ($Ed.Redo.Count -and $Ed.Undo.Count) {
        # 되돌아온 원문은 이미 맨 위에 있다. 새로 치기 시작한 자리만 맞춘다.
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
    # 단위에 아직 반영하지 않은 입력만 취소하면 문서와 그려 둔 블록은 그대로 쓴다.
    $same = $Ed.Island -and $Ed.Island.Pad -lt 0 -and -not $Ed.Composing -and -not $Ed.ImePending -and
        [string]::Equals($snap.Text, [string]::Join("`n", $Ed.Lines), [StringComparison]::Ordinal)
    $Ed.Busy++
    try {
        $Ed.Loading = $true
        try {
            if ($Ed.Island) {
                $before = $Ed.IslandBox.Text
                if ($Ed.IslandBox.IsKeyboardFocused) { [void]$Ed.Live.Focus() }
                # 포커스를 넘기며 마지막 글자가 확정됐으면 다시 실행할 원문에도 넣는다.
                if ($before -cne $Ed.IslandBox.Text) { $current = Get-WtMemoSnapshot $Ed }
                if ($same) { $Ed.IslandBox.Text = $Ed.Island.Original.Substring(([string]$Ed.Island.Prefix).Length) }
                Close-WtMemoIsland $Ed -NoRender:(-not $same)
            }
            # 다시 실행할 기록이 있는 동안은 실행 취소 기록 맨 위가 지금 원문이다.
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
# 편집 명령에 줄 글 · 선택. 항목 섬이면 입력칸에 없는 앞머리까지 넣은 원문 기준이다(명령이 표지를 보고 목록을 잇는다)
function Get-WtMemoBoxState($Box) {
    $shift = Get-WtMemoBoxShift $Box
    if (-not $shift) { return @{ Text = $Box.Text; Start = $Box.SelectionStart; Length = $Box.SelectionLength } }
    @{ Text = ([string]$Box.Tag.Island.Prefix) + $Box.Text; Start = $Box.SelectionStart + $shift; Length = $Box.SelectionLength }
}

# MemoText.psm1의 편집 하나를 상자에 넣는다. 실행 취소 한 단위가 되게 한 번에 바꾼다.
# 편집의 위치는 Get-WtMemoBoxState의 글 기준(항목 섬이면 앞머리 포함)이다. 앞머리 안을 고치는 편집이면 먼저 원문 섬으로 바꾸고,
# 고친 뒤 섬 나누기가 섬 모양을 다시 맞춘다(할 일 표시 바꾸기 · 표지 지우기 등)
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

# 항목 섬에서 목록 줄을 고치는 명령(Tab · Shift+Tab · 빈 안쪽 항목의 Enter · 글 맨 앞 Backspace)을 섬을 넓히지 않고 한다.
# 명령은 옆 줄(부모 · 형제 · 자식)을 봐야 하므로 이 목록의 줄들을 글로 만들어 주고($GetEdit = { param($state) 편집 }),
# 줄 수가 그대로인 편집만 줄 목록에 바로 쓴다: 섬 밖 줄(같이 움직이는 자식 항목)은 줄 목록에, 섬 줄은 앞머리만 바꾼다.
# 입력칸 글 · 커서는 건드리지 않으므로(글이 그대로면) 포커스 · 선택이 그대로다. 그 뒤 둘레를 다시 나눠 그린다(Split-WtMemoIsland -Force).
# 돌려주는 것: 'done' 고침 · 'none' 할 일 없음(명령이 $null) · 'wide' 여기서 못 함(줄 수가 바뀜 · 목록 줄이 아니게 됨): 부르는 쪽이 섬을 넓혀서 한다
function Invoke-WtMemoItemEdit($Ed, [scriptblock]$GetEdit) {
    $isl = $Ed.Island
    $box = $Ed.IslandBox
    if (-not $isl -or -not $isl.Prefix -or $Ed.Busy -or $Ed.Drag -or $Ed.Composing -or $Ed.ImePending) { return 'wide' }
    if ($isl.End - $isl.Start -ne 1 -or $isl.Last -ne $isl.First -or $box.Text.IndexOf([char]10) -ge 0) { return 'wide' }
    $units = $Ed.Units
    $id = $units[$isl.First].ListId
    $a = $isl.First; while ($a -gt 0 -and $units[$a - 1].Kind -eq 'list-item' -and $units[$a - 1].ListId -eq $id) { $a-- }
    $b = $isl.First; while ($b + 1 -lt $units.Count -and $units[$b + 1].Kind -eq 'list-item' -and $units[$b + 1].ListId -eq $id) { $b++ }
    # 창: 목록 첫 줄의 한 줄 위(목록을 끝낼 때 보는 줄)부터 목록 끝까지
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

# 항목 섬의 글 맨 앞에서 Backspace: 안쪽 항목은 한 단계 밖으로, 맨 바깥 항목은 표지를 지워 보통 줄로(Get-WtMemoItemBackspaceEdit).
# 표지를 지우면 줄이 늘거나(위 항목과 사이에 빈 줄) 목록 줄이 아니게 되므로 위 단위까지 섬을 넓혀서 고치고 다시 나눈다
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

# 누른 키. Alt 조합은 SystemKey, 한글 조합 중이면(ImeProcessed) 입력기가 받은 원래 키
function Get-WtMemoKey($E) {
    if ($E.Key -eq 'System') { return $E.SystemKey }
    if ($E.Key -eq 'ImeProcessed') { return $E.ImeProcessedKey }
    $E.Key
}

# 커서 줄이 내용 없는 들여 쓴 목록 항목인지 (예: '  - ')
function Test-WtMemoEmptyItem($State, [switch]$Top) {
    if ($State.Length) { return $false }
    $t = $State.Text
    $i = $State.Start
    $ls = if ($i -gt 0) { $t.LastIndexOf("`n", $i - 1) + 1 } else { 0 }
    $le = $t.IndexOf("`n", $i)
    if ($le -lt 0) { $le = $t.Length }
    $line = $t.Substring($ls, $le - $ls).TrimEnd("`r")
    # -Top: 들여쓰기 없는 빈 항목, 없으면 들여쓴 빈 항목
    $line -match $(if ($Top) { '^([-*+]|\d{1,9}[.)])\s*(\[[ xX]\]\s*)?$' } else { '^\s+([-*+]|\d{1,9}[.)])\s*(\[[ xX]\]\s*)?$' })
}

# 한글 조합 중에 누른 키는 입력기가 먼저 처리한다. 확정이 끝난 뒤(Background)에 할 일을 남긴다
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
                # 입력기가 줄을 바꿨으면(커서 앞이 새 줄바꿈) 그 줄바꿈을 되돌리고 목록 이어 쓰기를 한다. 안 바꿨으면 그대로 둔다
                $i = $box.CaretIndex
                if ($box.SelectionLength -or $i -lt 2 -or $box.Text.Length -le $p.Text.Length -or $box.Text.Substring($i - 2, 2) -ne "`r`n") { return }
                # 편집 명령에는 원문 기준으로 준다(항목 섬이면 앞머리 포함: 표지를 보고 목록을 잇는다)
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
                # 입력기가 글자를 확정하며 탭 문자를 넣었으면(커서 앞이 새 탭) 그 탭을 빼고 들여쓰기를 한다. 들여쓸 자리가 아니면(목록 줄이 아님) 탭을 도로 넣는다.
                # 탭을 안 넣었으면(입력기가 키를 삼킴) 확정만 하고 그대로 둔다. Shift+Tab은 탭 문자를 넣지 않으므로 확정 뒤 바로 내어쓴다
                if ($box.SelectionLength -or ($box -eq $ed.IslandBox -and -not $ed.Island)) { return }
                # 입력기가 확정한 뒤 Tab 키를 보통 키로 다시 보냈으면 그때 이미 처리했다(두 번 옮기지 않는다)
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
                # 커서가 그대로 블록 끝에 있으면 옆 블록으로
                if (-not $ed.Island -or $box -ne $ed.IslandBox -or $box.CaretIndex -ne $p.Caret) { return }
                $line = Get-WtMemoBoxLine $box $box.CaretIndex
                if ($p.Kind -eq 'up' -and $line -le 0) { [void](Move-WtMemoIsland $ed Up) }
                if ($p.Kind -eq 'down' -and $line -ge $box.LineCount - 1) { [void](Move-WtMemoIsland $ed Down) }
            }
            'suggest' {
                # 입력기가 넣은 줄바꿈 · 탭을 빼고 고른 제목으로 완성
                $i = $box.CaretIndex
                $cut = 0
                if ($i -ge 2 -and $box.Text.Substring($i - 2, 2) -eq "`r`n") { $cut = 2 } elseif ($i -ge 1 -and $box.Text[$i - 1] -eq "`t") { $cut = 1 }
                if ($cut -and $box.Text.Length -gt $p.Text.Length) { $box.Select($i - $cut, $cut); $box.SelectedText = ''; $box.Select($i - $cut, 0) }
                Complete-WtMemoSuggest $ed ([string]$p.Extra) -Target $box
            }
        }
    } catch { Show-WtError $_ '메모 편집' }
    finally {
        # 뒤처리를 기다리던 섬 나누기 (입력기가 넣은 줄바꿈 등)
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
        # 공백은 조합 중에도 글자 입력 시작 알림 없이 들어올 수 있다.
        if ($key -eq 'Space' -and -not $ctrl -and -not $alt -and $S -eq $ed.SourceBox -and [datetime]::UtcNow -gt $ed.SourceUndoAt) { $S.LockCurrentUndoUnit() }
        # 한글 조합 중 Enter: 입력기가 글자를 확정하고 줄을 바꾼 뒤에 목록 이어 쓰기를 한다 (조합 중에는 글을 건드리지 않는다)
        if ($E.Key -eq 'ImeProcessed') {
            if ($key -eq 'Return' -and -not $ctrl -and -not $alt -and -not $shift) { Add-WtMemoImePending $S 'enter' }
            # 한글 조합 중 Tab: 입력기가 글자를 확정한 뒤에 들여쓰기를 한다([[ 자동 완성이 떠 있으면 그쪽이 Tab을 쓴다)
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
                        # 빈 안쪽 항목에서 Enter(내어쓰기)는 부모 표지를 봐야 한다. 항목 섬이면 섬을 넓히지 않고 줄 목록에서 바로 고치고,
                        # 그렇게 못 하면(원문 섬 등) 섬을 목록 전체로 넓힌다
                        if ((Test-WtMemoEmptyItem $st) -and $S -eq $ed.IslandBox -and (Invoke-WtMemoItemEdit $ed { param($s) Get-WtMemoEnterEdit $s }) -eq 'done') {
                            $E.Handled = $true
                            return
                        }
                        if (Test-WtMemoEmptyItem $st) { $S = Expand-WtMemoIslandFor $S 'List'; $st = Get-WtMemoBoxState $S; $narrow = $true }
                        # 들여쓰기 없는 빈 항목(목록 끝내기)은 위 줄이 글이면 빈 줄을 남긴다. 섬이 그 항목 하나면 위 줄이 안 보여
                        # 표지만 지웠으므로(11-22 재확인: 다음 줄이 앞 항목 안으로 들어감) 바로 위 단위까지 넓힌다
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
                    # TextBox는 스페이스를 KeyDown에서 바로 넣고 PreviewTextInput을 올리지 않는다(실제 타자, 11-24 노트북).
                    # 그래서 공백 입력 보조(Get-WtMemoTypeEdit ' ', 표지 겹침 막기)는 여기서 부른다. 한글 조합 중 스페이스는 위 ImeProcessed에서 끝난다
                    $edit = Get-WtMemoTypeEdit $st ' '
                    $handled = [bool]$edit
                }
            }
        }
        if ($handled) {
            $E.Handled = $true
            [void](Invoke-WtMemoBoxEdit $S $edit)
            # 옆 단위 · 목록 전체로 넓혔던 섬은 고친 뒤 커서(고른 줄)가 있는 단위만 남기고 다시 그린다(목록이 통째로 원문으로 남지 않게)
            if ($narrow -and $edit -and $ed.Island -and $S -eq $ed.IslandBox) { $ed.Island.Refit = $true; Request-WtMemoIslandSplit $ed }
            # 인용의 빈 접두어를 지우는 Enter는 줄 수가 그대로여도 블록 밖으로 나간다.
            if ($key -eq 'Return' -and $S -eq $ed.IslandBox -and $edit -and -not $edit.Insert -and $edit.Length -gt 0 -and
                $st.Text.Substring($edit.Start, $edit.Length) -match '^(?:[ \t]*>[ \t]?)+[ \t]*$') { Request-WtMemoIslandSplit $ed }
        }
    } catch { Show-WtError $_ '메모 편집' }
}

# Tab(들여쓰기) · Shift+Tab(내어쓰기, $Outdent). 키를 삼켰으면 $true ($false면 상자가 탭 문자를 넣는다).
# 항목 섬: 섬을 넓히지 않고 그 자리에서 옮긴다(표지는 그린 그대로, 자식 항목도 같이). 옮길 수 없는 자리(위에 같은 깊이 형제가 없음 ·
#   맨 바깥에서 Shift+Tab)에서는 아무 일도 없고 탭 문자도 넣지 않는다.
# 그 밖(원문 섬 · 원문 칸): 섬을 목록 전체로 넓혀 고치고, 고친 뒤 커서가 있는 항목만 남기고 다시 그린다(목록이 통째로 원문으로 남지 않게)
function Invoke-WtMemoIndentKey($Box, [bool]$Outdent) {
    $ed = $Box.Tag
    $island = [bool]$ed.Island -and $Box -eq $ed.IslandBox
    if ($island -and $ed.Island.Prefix) {
        $get = if ($Outdent) { { param($s) Get-WtMemoIndentEdit $s -Outdent } } else { { param($s) Get-WtMemoIndentEdit $s } }
        if ((Invoke-WtMemoItemEdit $ed $get) -ne 'wide') { return $true }
    }
    # 커서가 목록 항목 줄에 있는가(섬을 열 때의 단위로 본다). 목록 줄에서는 못 들여도 탭 문자를 넣지 않는다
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

# 실시간 모드에서 목록 들여쓰기 · 줄 옮기기는 옆 줄이 필요하다. 섬을 그 목록(또는 옆 단위)까지 넓히고 섬 상자를 돌려준다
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
    # 「조합 중」 표시는 보지 않는다. 보통 글자도 PreviewTextInputStart → PreviewTextInput 순서로 와서, 보면 실제 타자에서 입력 보조가 모두 꺼진다(11-17 실제 화면).
    # 한글 확정 글은 입력 보조가 반응하는 기호가 아니라 따로 막지 않아도 된다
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

# 그림 파일 하나는 원본에 연결한다. 파일을 열어 보지 않는다.
function Get-WtMemoImageFile($Data) {
    if (-not $Data -or -not $Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { return }
    $paths = $Data.GetData([Windows.DataFormats]::FileDrop)
    if ($paths.Count -eq 1 -and $paths[0] -match '\.(?:png|jpe?g|gif|bmp|tiff?|ico|webp)$') { $paths[0] }
}

# 붙여넣기 한 번에 같은 자료만 읽는다. 글과 그림을 함께 주는 표는 기존 글 붙여넣기를 쓴다.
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

# 파일을 쓴 뒤에만 글을 바꾼다. 키 · 메뉴 · 빠른 메모 모두 같은 편집 한 번으로 되돌릴 수 있다.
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
        # 편집 보기에서 빈 칸에 붙이면 그림을 바로 그리고 아래에 계속 쓸 수 있게 한다.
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

# Ctrl+Shift+V: 바꾸지 않고 글 그대로 붙여넣기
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

# 탐색기에서 끌어 놓은 파일 · 폴더 → 링크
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

# 커서 앞이 같은 줄의 닫히지 않은 [[ 이면 @{ Start = 찾는 글 시작; Query; Closed = 커서 뒤가 ]] }
function Get-WtMemoSuggestContext($Box) {
    if ($Box.SelectionLength) { return $null }
    $text = $Box.Text
    $i = $Box.CaretIndex
    if ($i -lt 2) { return $null }
    $at = $text.LastIndexOfAny([char[]]"[]|#`r`n", $i - 1)
    if ($at -lt 1 -or $text[$at] -ne '[' -or $text[$at - 1] -ne '[') { return $null }
    @{ Start = $at + 1; Query = $text.Substring($at + 1, $i - $at - 1); Closed = $i + 1 -lt $text.Length -and $text[$i] -eq ']' -and $text[$i + 1] -eq ']' }
}

# 앞이 맞는 제목부터 내보낸다. 포함만 하는 제목은 남는 자리 수까지만 보관한다.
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

# 자동 완성 팝업. 포커스는 입력칸에 두고(목록은 포커스를 받지 않음) ↑↓ · Enter · Tab · Esc는 입력칸이 받아 넘긴다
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
    # 팝업도 편집기 안에 두어야 테마 리소스(색 · 글꼴)를 찾는다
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
    # 한글 조합 중 Enter · Tab: 입력기가 글자를 확정한 뒤에 고른 제목으로 완성한다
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

# 글 전체(줄바꿈 \n)에서 찾은 위치와 길이. 정규식 Match는 그룹 바꾸기에도 그대로 쓴다.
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

# 식 오류와 시간 초과는 막대 안에서 표시한다. 실패한 찾기는 본문을 건드리지 않는다.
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

# 줄바꿈 \n 글의 위치 ↔ 줄 · 칸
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

# 지금 고른 곳(또는 커서)의 시작 · 끝 위치 (줄바꿈 \n 글 기준)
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
            # 같은 섬 안의 일치는 선택만 옮긴다. 매번 떼었다 붙이면 WPF의 늦은 포커스 복원이 생긴다.
            $isl = $Ed.Island
            # 찾은 곳이 항목 섬의 앞머리(표지 · 들여쓰기)에 걸치면 그 글자를 보여 줄 수 있게 원문 섬으로 연다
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

# 글을 고친 뒤 찾기 개수를 다시 센다. 한가할 때 한 번만 센다(빠르게 칠 때 키마다 글 전체를 훑지 않게).
# 그사이 찾기 · 바꾸기가 같은 글로 이미 셌으면 건너뛴다(「2/5」 · 「5개 바꿈」을 덮지 않게)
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

# 다음(-Back이면 이전) 찾기. -Here: 고른 곳 시작부터 다시 찾기(찾는 글을 칠 때)
function Invoke-WtMemoFind($Ed, [switch]$Back, [switch]$Here) {
    $f = $Ed.Find
    $q = $f.Query.Text
    if (-not $q) { Update-WtMemoFindCount $Ed; return }
    # 본문의 일치 범위는 입력 중에도 고르되, 찾기 칸의 포커스와 한글 조합은 그대로 둔다.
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

# 읽기 보기의 글 조각을 문서 차례로 모은다: @{ Start; Text }(Run 하나) · @{ Break = 'line' | 'para' }(줄바꿈 · 문단 시작).
# 표는 가로 스크롤 칸 안의 문서라서 그 블록 자리에서 안 문서로 들어간다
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

# 읽기 모드: 그린 글(Run)에서 찾는다. 여러 Run에 걸친 글은 찾지 않는다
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

# 정규식의 ^/$는 Run(굵게 등)의 경계가 아닌 보이는 줄 경계를 따른다.
# 그린 문서는 바꾸지 않고 텍스트 조각의 위치만 모아 결과를 TextPointer로 되돌린다.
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
    # 표 안이면 그 표 칸에서 고르고 찾은 곳이 보이게 표를 가로로 옮긴다
    Select-WtMarkdownRange $Ed.View $hits[$k].Start $hits[$k].End
    Update-WtMemoFindCount $Ed $k $hits.Count
}

# 바꾸기: 고른 곳이 찾는 글이면 바꾸고 다음을 찾는다. -All: 모두 바꾸기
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
            # 남은 일치로 바꾸기 단추를 맞춘다(보통 0개 → 꺼짐). 개수 자리에는 이번 결과 「n개 바꿈」을 둔다(11-22 실사용 7)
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
            # 고치는 칸(섬)이 닫혀 선택이 사라졌다(창 전환으로 포커스가 나감 등). 막대가 마지막으로 찾아 보여 준 곳이
            # 지금 글 · 식 그대로면 그곳이 「지금 찾은 것」이다. 바로 바꾸고 다음으로 간다(11-22 실사용 6)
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

# 편집기 전체 단축키: 찾기 · 바꾸기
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
            # 설정 통지로 다른 칸을 맞출 때 Checked 이벤트가 같은 값을 다시 저장하지 않게 한다.
            $button.Tag.Syncing = $true
            try { $button.IsChecked = [bool]$value } finally { $button.Tag.Syncing = $false }
        }
        $ed.Find.LastMatch = $null; $ed.Find.ReadIndex = -1; $ed.Find.NextFrom = $null
        if ([Windows.PresentationSource]::FromVisual($ed.Root) -and $ed.FindBar.Bar.Visibility -eq 'Visible') {
            if ($ed.FindBar.Bar.IsKeyboardFocusWithin) { Invoke-WtMemoFind $ed -Here } else { Update-WtMemoFindCount $ed }
        }
    }
}

# 글자 크기를 바꾸면 그려 둔 Section(다이어그램 크기 등)을 버리고 다시 그린다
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
        # 섬이 열려 있으면 닫고 전체를 다시 그린 뒤 같은 자리에 다시 연다 (안 고친 섬을 닫으면 예전 Section을 돌려놓기 때문)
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
