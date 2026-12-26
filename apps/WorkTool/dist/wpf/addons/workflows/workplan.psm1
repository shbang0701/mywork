# @wt-part {"id":"workplan","title":"작업계획서","icon":59557,"order":10,"keyPrefix":["plan:"],"styles":["Document"],"settings":true}
# WorkTool 새 버전(WPF) — workflows/workplan 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\workflows\workplan\Workplan.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.Workplan' -ScriptBlock {
# 업무 탭의 작업계획서 모듈: 계획서를 문서 위에서 바로 고친다. 설계는 docs/plans/workplan-design.md
# 왼쪽 카드 · 모듈 줄은 업무 탭의 틀(Workflows.psm1)이 그리고, 이 모듈은 목록(New-WtPlanList)과 화면(New-WtPlanView)을 준다.
# - 여기: 목록 · 문서 머리 · 저장 · 실행 취소 · 확인 돌리기 · 알림 줄. 문서는 WorkplanDoc.psm1, 찾아 바꾸기 막대는 WorkplanFind.psm1, 오른쪽 카드는 WorkplanSide.psm1, 계산은 WorkplanData.psm1.
# - 계획서 객체는 고치지 않고 바꿀 때마다 새로 만든다(바뀐 부분만 새 객체, 나머지는 같이 쓴다). 그래서 실행 취소는 앞 객체를 들고 있으면 된다.
# - 저장: 칸을 닫을 때 · 구조를 바꿀 때 바로, 칸을 연 채 1초 쉬어도(칸을 닫지 않고 그 칸의 지금 글을 넣어서). 저장소 핸들만 쓰고 화면은 쓰기를 기다리지 않는다.
#   작업 일자만은 닫을 때 넣는다(치다 쉰 중간 날짜가 저장되지 않게). 그래서 열린 칸의 글(초안)이 먼저 들어가도 화면의 번호 · 날짜는 그린 것과 견줘 갱신한다.
#   저장하기 전에 파일이 바깥에서 바뀌었으면 다시 읽어 칸마다 합친다(같은 칸이면 내 글을 지키고 알린다). 열린 칸의 글 · 포커스 · 조합은 건드리지 않는다.
#   저장하지 못하면 글은 화면 · 기억에 남고(다른 계획서로 옮겨도 목록에 보이고 열 수 있다), 끝내기 전에 셸이 그 제목으로 묻는다.
#   저장할 자리가 없어진 글(바깥에서 지워 되살릴 수 없음 · 고칠 수 없게 바뀜)은 새 계획서로 저장한다.
# - docx: 조금씩 만들어(WorkplanDocx) 화면 밖에서 새 파일로 쓰고(Storage Start-WtOutputFile), 만든 파일을 계획서의 builds에 적는다. Word를 켜지 않고 저절로 열지도 않는다.
# - 확인: 바뀐 뒤 300ms 쉬면 돈다. 치는 동안은 고치는 단계(또는 표지)만 다시 본다.
# 저장소 workplans.json. 설정 workplan.badChars(쓰지 않는 기호) · workplan.last(마지막으로 연 계획서) · workplan.sideCollapsed(오른쪽 카드 접힘) ·
# workplan.outFolder(docx 저장 폴더, 빈 글이면 문서\작업계획서)
# 단축키(이 모듈이 골라져 있을 때): Ctrl+N 빈 계획서 · Ctrl+S 저장 · Ctrl+Z · Ctrl+Y(칸 밖). 단계는 WorkplanDoc의 머리 주석

$ErrorActionPreference = 'Stop'

$script:listUi = @{}
$script:ui = @{}
$script:undoLimit = 100

$script:loaded = $false
$script:loading = $false
$script:loadError = ''
$script:store = $null          # 저장소 핸들
$script:stamp = ''             # 그 핸들로 읽은(쓴) 파일의 표식
$script:entries = @()          # 지운 것을 뺀 항목 @{ Id; Item; State; Problem }
$script:peek = $null           # 화면을 열기 전 홈 바로 가기가 물을 때 읽은 것 @{ Stamp; Items }
$script:shownDay = [datetime]::MinValue

$script:planId = ''
$script:plan = $null           # 지금 계획서 (저장하지 않은 것까지)
$script:base = $null           # 마지막으로 읽거나 저장한 것 (합칠 때 견준다)
$script:readOnly = $false
$script:problem = ''           # 읽기 전용 · 깨진 이유
$script:dirty = $false         # 저장하지 않은 것이 있다
$script:typing = $false        # 열린 칸에 아직 넣지 않은 글이 있다(작업 일자는 따로 본다)
$script:saveError = ''
$script:undo = [Collections.Generic.List[object]]::new()
$script:redo = [Collections.Generic.List[object]]::new()
$script:issues = @()
$script:counts = @{}           # 곳('' 표지 · 단계 id) → 자리표 수
$script:checkAll = $false      # 다음 확인은 계획서 전체
$script:checkScopes = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # 다시 볼 곳 ('' 표지 · 단계 id)
$script:held = @{}             # 저장하지 못한 채 떠난 계획서 id → @{ Plan; Base }
$script:dateTexts = @{}        # 날짜로 읽지 못한 작업 일자 글 id → 글 (저장하지 않는다)
$script:notice = $null         # 알림 줄의 실행 취소 @{ Kind; Before; After; Step; Id }
$script:filling = $false
$script:rows = $null
$script:timers = @{}
$script:making = $null         # docx를 만드는 중 @{ Id; Plan; Build; Work }
$script:builtLast = $null      # 방금 적은 만든 파일 @{ Name; Path }. 계획서 쓰기가 나중에 실패하면 그 이름을 알린다
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다

Register-WtSettingDefault 'workplan.badChars' '·→…–—'
Register-WtSettingDefault 'workplan.last' ''
Register-WtSettingDefault 'workplan.outFolder' ''

function Get-WtPlanToday { [datetime]::Today }

# ---- 읽기
function Read-WtPlanStore {
    $stamp, $read = Invoke-WtReadAction {
        Get-WtStoreStamp 'workplans'
        Get-WtWorkplanStore
    }
    $script:loadError = [string]$read.Error
    $script:store = $read.Store
    if ($read.Error) { return $false }
    $script:entries = @($read.Entries | Where-Object { $_.State -ne 'deleted' })
    $script:stamp = $stamp
    $true
}

function Find-WtPlanEntry([string]$Id) {
    if (-not $Id) { return }
    foreach ($entry in $script:entries) { if ($entry.Id -ceq $Id) { return $entry } }
}
function Get-WtPlanEntries {
    $script:entries
    foreach ($id in $script:held.Keys) { if (-not (Find-WtPlanEntry $id)) { [pscustomobject]@{ Id = $id; Item = $script:held[$id].Plan; State = 'ok'; Problem = '' } } }
    if ($script:plan -and -not $script:readOnly -and -not $script:held.ContainsKey($script:planId) -and -not (Find-WtPlanEntry $script:planId)) { [pscustomobject]@{ Id = $script:planId; Item = $script:plan; State = 'ok'; Problem = '' } }
}
function Get-WtPlanEntry([string]$Id) {
    if (-not $Id) { return }
    foreach ($entry in (Get-WtPlanEntries)) { if ($entry.Id -ceq $Id) { return $entry } }
}

function Set-WtPlanEntry([string]$Id, $Item) {
    $entry = Find-WtPlanEntry $Id
    if ($entry) { $entry.Item = $Item; $entry.State = 'ok'; $entry.Problem = ''; return }
    $script:entries = @($script:entries) + [pscustomobject]@{ Id = $Id; Item = $Item; State = 'ok'; Problem = '' }
}
function Find-WtPlanItem([string]$Id) { foreach ($item in $script:store.Items) { if ($null -ne $item -and $item.id -is [string] -and $item.id -ceq $Id) { return $item } } }

function Get-WtPlanShown($Entry) {
    if (-not $Entry) { return }
    if ($Entry.Id -and $Entry.State -eq 'ok') {
        if ($script:plan -and $Entry.Id -ceq $script:planId -and -not $script:readOnly) { return $script:plan }
        if ($script:held.ContainsKey($Entry.Id)) { return $script:held[$Entry.Id].Plan }
    }
    $Entry.Item
}

function Get-WtPlanJson($Value) { ConvertTo-Json -InputObject $Value -Depth 20 -Compress }

function Start-WtPlanLoad {
    if ($script:loaded -or $script:loading) { return }
    $script:loading = $true
    Show-WtPlanState
    [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ if ($script:loading) { Complete-WtPlanLoad } })
}
function Complete-WtPlanLoad {
    if ($script:loaded) { return }
    $script:loading = $false
    if (-not (Read-WtPlanStore)) { Update-WtPlanList; Show-WtPlanState; return }
    $script:loaded = $true
    $script:shownDay = (Get-WtPlanToday).Date
    Update-WtPlanList
    $last = [string](Get-WtSetting 'workplan.last')
    $first = if (Get-WtPlanEntry $last) { $last } else { $row = @($script:rows | Where-Object { -not $_.IsHead })[0]; if ($row) { $row.Id } else { '' } }
    if ($first) { Open-WtPlanItem $first -Auto } else { Show-WtPlanState }
}

# ---- 바깥에서 바뀐 파일
<#
파일을 다시 읽고 지금 계획서와 합친다. 읽지 못하면 예외(글은 그대로 둔다).
  저장하지 않은 것이 없으면 파일의 것을 보이고, 있으면 칸마다 합친다. 같은 칸을 다르게 고쳤으면 내 글을 지키고 알린다.
  다른 곳에서 지운 계획서에 저장하지 않은 글이 있으면 되살린다.
#>
function Sync-WtPlanStore {
    if (-not (Read-WtPlanStore)) { throw $script:loadError }
    $script:loaded = $true
    if ($script:plan -and -not $script:readOnly) { Merge-WtPlanCurrent }
    elseif ($script:planId) { $id = $script:planId; $script:planId = ''; if (Get-WtPlanEntry $id) { Open-WtPlanItem $id -Auto } else { Clear-WtPlanCurrent } }
    Update-WtPlanList
    if ($script:dirty -and $script:timers.Save) { $script:timers.Save.Stop(); $script:timers.Save.Start() }
}
function Merge-WtPlanCurrent {
    [void](Use-WtPlanDraft)   # 열린 칸의 글부터 넣고 합친다
    $id = $script:planId
    $open = Get-WtPlanOpenCell
    $typed = $open -and $open.Touched
    $entry = Find-WtPlanEntry $id
    if (-not $entry) {
        if (-not $script:dirty -and -not $typed) { Clear-WtPlanCurrent; Show-WtPlanNotice '다른 곳에서 삭제한 계획서입니다.'; return }
        $plan = Restore-WtPlanMissing $script:plan
        if ($plan.id -ceq $id) { $item = Find-WtPlanItem $id; if ($item) { $script:base = $item } } else { Set-WtPlanAsNew $plan; $item = $null }
        $script:dirty = $true
        Show-WtPlanNotice $(if ($item) { '다른 곳에서 삭제한 계획서라 되살려 저장했습니다.' } else { '다른 곳에서 없앤 계획서라 새로 저장했습니다.' })
        return
    }
    if ($entry.State -ne 'ok') {
        if ($script:dirty -or $typed) { Set-WtPlanAsNew (Copy-WtPlanAsNew $script:plan); Show-WtPlanNotice '다른 곳에서 고칠 수 없게 바뀐 계획서라 여기 글을 새 계획서로 저장했습니다.'; return }
        Close-WtPlanCell -Silent
        $script:planId = ''; Open-WtPlanItem $id -Auto
        return
    }
    if ((Get-WtPlanJson $entry.Item) -ceq (Get-WtPlanJson $script:base)) { $script:base = $entry.Item; return }
    $before = $script:plan; $base = $script:base
    if ($script:notice -and $script:notice.Kind -eq 'plan') { Hide-WtPlanNotice }   # 실행 취소와 같이 비운다
    if ($script:dirty -or $typed) {
        $from = $base; $names = @()
        if ($typed) {
            if ($open.Step -and -not @($entry.Item.steps | Where-Object id -CEQ $open.Step).Count) {
                $from = $base.PSObject.Copy(); Set-WtField $from 'steps' @($base.steps | Where-Object id -CNE $open.Step)
                $names = @($open.Step)
            } else { $from = Set-WtPlanCellValue $base $open.Key $open.Base }
            $script:dirty = $true
        }
        $merged = Merge-WtWorkplan $from $before $entry.Item
        $script:plan = $merged.Plan
        $names = @($merged.Conflicts | ForEach-Object { Get-WtPlanPlaceName $script:plan $_.Step $_.Field }) + @($names | ForEach-Object { Get-WtPlanPlaceName $script:plan $_ '' })
        if ($names.Count) { Show-WtPlanNotice "다른 곳에서도 고친 칸이라 여기 글로 저장했습니다: $(@($names | Select-Object -Unique) -join ', ')" }
    } else { $script:plan = $entry.Item }
    $script:base = $entry.Item
    $script:undo.Clear(); $script:redo.Clear()
    Sync-WtPlanSession $base $entry.Item
    $inside = (Get-WtPlanDocument).Root.IsKeyboardFocusWithin
    if (-not [object]::ReferenceEquals($before, $script:plan)) { try { Update-WtPlanScreen -All } catch { Show-WtError $_ '작업계획서 화면' } }
    if ($inside) { Restore-WtPlanFocus '' }   # 포커스가 있던 단계를 바깥에서 지웠으면
}
function Copy-WtPlanAsNew($Plan) { $copy = $Plan.PSObject.Copy(); Set-WtField $copy 'id' (New-WtId); $copy }
function Set-WtPlanAsNew($Plan) {
    $script:plan = $Plan; $script:base = $Plan; $script:planId = [string]$Plan.id; $script:dirty = $true
    $script:undo.Clear(); $script:redo.Clear()
    Set-WtPlanDocPlan $Plan
}
function Restore-WtPlanMissing($Plan) {
    $id = [string]$Plan.id
    if (-not (Find-WtPlanItem $id)) { return $Plan }
    try {
        $script:store = Restore-WtWorkplan -Store $script:store -Id $id -At (Get-WtStamp) -Background
        $script:stamp = Get-WtStoreStamp 'workplans'
        Set-WtPlanEntry $id (Find-WtPlanItem $id)
        return $Plan
    } catch { }
    Copy-WtPlanAsNew $Plan
}
function Get-WtPlanPlaceName($Plan, $Step, [string]$Field) {
    if ($Step) {
        $numbers = Get-WtWorkplanNumbers $Plan
        if ($numbers.ContainsKey($Step)) { return "$($numbers[$Step])단계" }
        return '단계'
    }
    switch -CaseSensitive ($Field) { 'steps' { return '단계 순서' } 'kind' { return '작업 구분' } }
    $label = Get-WtPlanFieldLabel $Field
    if ($label) { $label } else { $Field }
}

function Show-WtPlanOverwrite([string]$Key, $Write, $Last) {
    $theirs = Get-WtPlanChange $Last (Get-WtPlanValueAt $script:plan $Key)
    if ($null -eq $theirs) { return }
    if ($Write -is [hashtable]) { if (-not @($theirs.Keys | Where-Object { $Write.ContainsKey($_) -and (Get-WtPlanValueKey @{ Title = ''; Lines = @($Write[$_]) }) -cne (Get-WtPlanValueKey @{ Title = ''; Lines = @($theirs[$_]) }) }).Count) { return } }
    elseif ($theirs -ceq $Write) { return }
    $cut = $Key.IndexOf('/')
    $name = if ($cut -lt 0) { Get-WtPlanPlaceName $script:plan $null $Key } else { Get-WtPlanPlaceName $script:plan $Key.Substring(0, $cut) '' }
    Show-WtPlanNotice "다른 곳에서도 고친 칸이라 여기 글로 저장했습니다: $name"
}

# ---- 저장
function Save-WtPlanNow {
    if (-not $script:dirty) { Update-WtPlanStatus; return $true }
    try {
        if ($script:readOnly) { throw $script:problem }
        if ((Get-WtStoreStamp 'workplans') -cne $script:stamp -or $script:store.State -notin 'ok', 'missing') { Sync-WtPlanStore }
        $script:store = Save-WtWorkplan -Store $script:store -Plan $script:plan -At (Get-WtStamp) -Background -Owned
        $script:stamp = Get-WtStoreStamp 'workplans'
        $script:base = Find-WtPlanItem $script:planId
        Set-WtPlanEntry $script:planId $script:base
        $script:dirty = $false
        $script:saveError = ''
        [void]$script:held.Remove($script:planId)
    } catch { $script:saveError = $_.Exception.Message }
    Update-WtPlanStatus
    Update-WtPlanList
    -not $script:saveError
}

function Use-WtPlanDraft {
    $draft = Get-WtPlanDraft
    $script:typing = $false
    if (-not $draft) { return $false }
    Show-WtPlanOverwrite $draft.Key $draft.Value $draft.Last
    $next = Set-WtPlanCellValue $script:plan $draft.Key $draft.Value
    if ([object]::ReferenceEquals($next, $script:plan)) { return $false }
    $script:plan = $next
    Set-WtPlanDocPlan $script:plan
    $script:dirty = $true
    Add-WtPlanCheck $draft.Key
    if ($draft.Key -ceq 'title') { Update-WtPlanHead } elseif ($draft.Key.EndsWith('/body')) { Update-WtPlanOutline $script:plan (Get-WtPlanDocument).Current }
    $true
}

function Save-WtPlanDraft {
    if (-not $script:plan) { return }
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    [void](Use-WtPlanDraft)
    if ($script:dirty) { [void](Save-WtPlanNow) } else { Update-WtPlanStatus }
    $date = Use-WtPlanDateBehind
    if (-not $date) { return }
    if (-not $date.Wait) { Complete-WtPlanCell 'date' $date.Value $date.Opened $date.Last }
    elseif ($script:timers.Save) { $script:timers.Save.Start() }
}

function Save-WtPlanHidden {
    Save-WtPlanPlace
    $open = Get-WtPlanOpenCell
    if ($open -and $open.Kind -eq 'date') { Close-WtPlanCell }
    Save-WtPlanDraft
}

function Save-WtPlanAll {
    if (-not $script:ui.Count) { return $true }
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    $left = @(if (-not (Save-WtPlanNow)) { Get-WtPlanTitle $script:plan }
        foreach ($id in @($script:held.Keys)) { $title = Get-WtPlanTitle $script:held[$id].Plan; if (-not (Save-WtPlanHeld $id)) { $title } })
    if (-not $left.Count) { return $true }
    @{ Saved = $false; Title = "작업계획서 「$($left[0])」$(if ($left.Count -gt 1) { " 외 $($left.Count - 1)개" })" }
}

function Save-WtPlanHeld([string]$Id) {
    $kept = $script:held[$Id]
    try {
        if ((Get-WtStoreStamp 'workplans') -cne $script:stamp -or $script:store.State -notin 'ok', 'missing') { Sync-WtPlanStore }
        $entry = Find-WtPlanEntry $Id
        if (-not $entry) { $kept.Plan = Restore-WtPlanMissing $kept.Plan }
        elseif ($entry.State -ne 'ok') { $kept.Plan = Copy-WtPlanAsNew $kept.Plan; Show-WtPlanNotice '다른 곳에서 고칠 수 없게 바뀐 계획서라 여기 글을 새 계획서로 저장했습니다.' }
        $now = [string]$kept.Plan.id
        if ($now -cne $Id) { $script:held.Remove($Id); $script:held[$now] = $kept }
        $entry = Find-WtPlanEntry $now
        $next = if ($entry) { (Merge-WtWorkplan $kept.Base $kept.Plan $entry.Item).Plan } else { $kept.Plan }
        $script:store = Save-WtWorkplan -Store $script:store -Plan $next -At (Get-WtStamp) -Background
        $script:stamp = Get-WtStoreStamp 'workplans'
        Set-WtPlanEntry $now (Find-WtPlanItem $now)
        $script:held.Remove($now)
        Update-WtPlanList
        $true
    } catch { $kept.Error = $_.Exception.Message; $false }
}

function Save-WtPlanByUser {
    Save-WtPlanDraft
    foreach ($id in @($script:held.Keys)) { [void](Save-WtPlanHeld $id) }
    if ($script:loaded -and (Get-WtDataWriteStatus (Get-WtStorePath 'workplans')).State -eq 'failed') { Resume-WtDataWrites (Get-WtStorePath 'workplans') }
    Update-WtPlanStatus
}

function Update-WtPlanStatus {
    if (-not $script:ui.Count) { return }
    $icon = ''; $text = ''; $tip = $null; $style = 'Plan.StateIcon.Success'
    if ($script:plan) {
        $written = if ($script:loaded) { Get-WtDataWriteStatus (Get-WtStorePath 'workplans') } else { $null }
        if ($script:readOnly) { $text = '읽기 전용'; $tip = $script:problem }
        elseif ($script:saveError -or ($written -and $written.State -eq 'failed')) {
            $icon = [string][char]0xEB90; $style = 'Plan.StateIcon'; $text = '저장하지 못했습니다'
            $why = if ($script:saveError) { $script:saveError } else { $written.Message }
            $tip = "$why Ctrl+S로 다시 저장합니다."
        } elseif ($script:typing -or $script:dirty -or ($written -and $written.State -eq 'writing')) { $text = '저장 중…' }
        elseif (Test-WtPlanDateTyping) { $text = '저장 안 됨' }   # 작업 일자는 칸을 닫을 때 저장한다
        else { $icon = [string][char]0xE73E; $text = '저장됨' }
    }
    $ui = $script:ui
    $key = "$text|$icon|$tip"
    if ($ui.StatusKey -ceq $key) { return }
    $ui.StatusKey = $key
    if ($ui.StatusText.Text -cne $text) { $ui.StatusText.Text = $text }
    if ($ui.StatusIcon.Text -cne $icon) { $ui.StatusIcon.Text = $icon; $ui.StatusIcon.Visibility = if ($icon) { 'Visible' } else { 'Collapsed' } }
    Set-WtStyle $ui.StatusIcon $style
    Set-WtResource $ui.StatusText Foreground $(if ($style -ceq 'Plan.StateIcon') { 'B.Status.Error.Text' } else { 'B.Text.Tertiary' })
    $ui.Status.ToolTip = $tip
}

# ---- 바꾸기 · 실행 취소
function Set-WtPlanCellValue($Plan, [string]$Key, $Value) {
    $next = $Plan.PSObject.Copy()
    if ($Key -ceq 'title') { Set-WtField $next 'title' $Value; return $next }
    if ($Key -ceq 'date') { Set-WtField $next 'date' $(if ($Value) { $Value } else { $null }); return $next }
    $cut = $Key.IndexOf('/')
    if ($cut -lt 0) { $fields = $Plan.fields.PSObject.Copy(); Set-WtField $fields $Key $Value; Set-WtField $next 'fields' $fields; return $next }
    $id = $Key.Substring(0, $cut); $part = $Key.Substring($cut + 1)
    for ($i = 0; $i -lt $Plan.steps.Count; $i++) {
        if ($Plan.steps[$i].id -cne $id) { continue }
        $step = $Plan.steps[$i].PSObject.Copy()
        if ($part -ceq 'body') { if ($Value.ContainsKey('Title')) { Set-WtField $step 'title' $Value.Title }; if ($Value.ContainsKey('Lines')) { Set-WtField $step 'lines' @($Value.Lines) } } else { Set-WtField $step $part $Value }
        $steps = $Plan.steps.Clone()
        $steps[$i] = $step
        Set-WtField $next 'steps' $steps
        return $next
    }
    $Plan
}

function Add-WtPlanUndo($Plan) {
    $script:undo.Add($Plan)
    if ($script:undo.Count -gt $script:undoLimit) { $script:undo.RemoveAt(0) }
    $script:redo.Clear()
}

function Set-WtPlan($Plan, $Before, [string[]]$Keys) {
    if ($null -ne $Before) { Add-WtPlanUndo $Before }
    if ([string]$Plan.date -cne [string]$script:plan.date) { $script:dateTexts.Remove($script:planId); (Get-WtPlanDocument).DateText = '' }
    $script:plan = $Plan
    $script:dirty = $true
    $script:typing = $false
    try { Update-WtPlanKeys $Keys } finally { [void](Save-WtPlanNow) }
}
function Update-WtPlanKeys([string[]]$Keys) { if ($Keys -and 'date' -cnotin $Keys) { Update-WtPlanScreen -Keys $Keys } else { Update-WtPlanScreen -All } }

function Update-WtPlanScreen([string[]]$Keys, [switch]$All) {
    if (-not $script:ui.Count -or -not $script:plan) { return }
    Request-WtPlanFind
    if ($All) { Update-WtPlanDocument $script:plan; Add-WtPlanCheck -All } else { Update-WtPlanDocument $script:plan -Only $Keys; foreach ($key in $Keys) { Add-WtPlanCheck $key } }
    if ($All -or $Keys -ccontains 'title') { Update-WtPlanHead }
    if ($All -or @($Keys | Where-Object { $_.EndsWith('/body') }).Count) { Update-WtPlanOutline $script:plan (Get-WtPlanDocument).Current }
}

function Complete-WtPlanCell([string]$Key, $Value, $Opened, $Last) {
    $write = Get-WtPlanChange $Last $Value
    $next = $script:plan
    if ($null -ne $write) { Show-WtPlanOverwrite $Key $write $Last; $next = Set-WtPlanCellValue $script:plan $Key $write }
    $back = Get-WtPlanChange $Value $Opened
    $before = if ($null -ne $back) { Set-WtPlanCellValue $next $Key $back } else { $null }
    if (-not [object]::ReferenceEquals($next, $script:plan)) { Set-WtPlan $next $before @($Key); return }
    if ($null -ne $before) { Add-WtPlanUndo $before }
    Update-WtPlanKeys @($Key)
}
function Undo-WtPlanCell([string]$Key, $Opened, $Value, $Last, $Base) {
    $back = Get-WtPlanChange $Last $Opened
    $next = if ($null -ne $back) { Set-WtPlanCellValue $script:plan $Key $back } else { $script:plan }
    $typed = if ($null -ne $Value) { Get-WtPlanChange $Base $Value }
    $before = if ($null -ne $typed) { Set-WtPlanCellValue $next $Key $typed } else { $null }
    if (Find-WtPlanDifference $script:plan $next) { Set-WtPlan $next $before @($Key) } elseif ($before -and -not [object]::ReferenceEquals($before, $script:plan)) { Add-WtPlanUndo $before }
}

function Invoke-WtPlanUndo($From, $To) {
    if (-not $script:plan -or $script:readOnly -or (Get-WtPlanDocument).Edit -or -not $From.Count) { return $false }
    $target = $From[$From.Count - 1]
    $From.RemoveAt($From.Count - 1)
    $now = $script:plan
    $To.Add($now)
    $next = $target.PSObject.Copy()
    Set-WtField $next 'builds' $now.builds
    $place = Find-WtPlanDifference $now $next
    Hide-WtPlanNotice
    Set-WtPlan $next $null $null
    if ($place) { Show-WtPlanCell $place }
    Restore-WtPlanFocus $place
    $true
}

function Find-WtPlanDifference($Old, $New) {
    foreach ($name in 'title', 'date') { if ([string]$Old.$name -cne [string]$New.$name) { return $name } }
    foreach ($p in $New.fields.PSObject.Properties) { if ([string]$Old.fields.($p.Name) -cne [string]$p.Value -and $p.Name -cne 'kind') { return $p.Name } }
    $byId = @{}
    foreach ($step in $Old.steps) { $byId[$step.id] = $step }
    for ($i = 0; $i -lt $New.steps.Count; $i++) {
        $step = $New.steps[$i]; $old2 = $byId[$step.id]
        if ($old2 -and [object]::ReferenceEquals($old2, $step)) { continue }
        if (-not $old2 -or (Get-WtPlanJson $old2) -cne (Get-WtPlanJson $step)) { return "$($step.id)/body" }
    }
}

# ---- 단계 · 문서의 명령
function Invoke-WtPlanAct([string]$What, $Arg) {
    if (-not $script:plan -or $script:readOnly) { return }
    Close-WtPlanCell
    $before = $script:plan
    $numbers = Get-WtWorkplanNumbers $before
    $target = switch ($What) { { $_ -in 'shift', 'move', 'moveBefore', 'phase' } { [string]$Arg[0] } 'remove' { [string]$Arg } { $_ -in 'command', 'blank' } { [string]$Arg.Key.Split('/')[0] } }
    if ($target -and -not $numbers.ContainsKey($target) -and ($What -notin 'command', 'blank' -or $Arg.Key.Contains('/'))) { return }
    switch ($What) {
        'insert' {
            $at = $Arg
            if ($Arg -is [hashtable]) {
                $anchor = [string]$(if ($Arg.Before) { $Arg.Before } else { $Arg.After })
                if (-not $numbers.ContainsKey($anchor)) { return }
                $at = $numbers[$anchor] - $(if ($Arg.Before) { 1 } else { 0 })
            }
            $result = Add-WtWorkplanStep $before ([int]$at)
            $id = [string]$result.Plan.steps[[int]$at].id
            $next = Join-WtPlanSteps $before $result.Plan
            Set-WtPlan $next $before $null
            Show-WtPlanNotice "$([int]$at + 1)단계를 넣었습니다.$(Format-WtPlanShift $result '뒤 ')" @{ Kind = 'plan'; Before = $before; After = $next; Step = $id }
            $cell = if ($Arg -is [hashtable] -and $Arg.Cell) { [string]$Arg.Cell } else { 'body' }
            Show-WtPlanCell "$id/body" 96
            [void](Open-WtPlanCell "$id/$cell")
        }
        'shift' {
            $at = $numbers[$Arg[0]] - 1 + $Arg[1]
            if ($at -lt 0 -or $at -ge $before.steps.Count) { return }
            Move-WtPlanStepTo $before $Arg[0] $at
            Show-WtPlanStep $Arg[0]
        }
        'moveBefore' {
            if ($Arg[1] -and -not $numbers.ContainsKey($Arg[1])) { return }
            $from = $numbers[$Arg[0]] - 1
            $edge = if ($Arg[1]) { $numbers[$Arg[1]] - 1 } else { $before.steps.Count }
            $to = if ($edge -gt $from) { $edge - 1 } else { $edge }
            if ($to -ne $from) { Move-WtPlanStepTo $before $Arg[0] $to; Show-WtPlanStep $Arg[0] -NoFocus }
        }
        'move' { Move-WtPlanStepTo $before $Arg[0] ([int]$Arg[1]); Show-WtPlanStep $Arg[0] -NoFocus }
        'remove' {
            $number = $numbers[$target]
            $cut = Get-WtWorkplanReferences $before ([string]$Arg)
            $result = Remove-WtWorkplanStep $before ([string]$Arg)
            $next = Join-WtPlanSteps $before $result.Plan
            Set-WtPlan $next $before $null
            $lost = if ($cut) { " 이 단계를 가리키던 참조 ${cut}곳이 끊겼습니다." } else { '' }
            Show-WtPlanNotice "${number}단계를 삭제했습니다.$(Format-WtPlanShift $result '뒤 ')$lost" @{ Kind = 'plan'; Before = $before; After = $next; Step = '' }
            if ($next.steps.Count) { Show-WtPlanStep $next.steps[[Math]::Min($number - 1, $next.steps.Count - 1)].id } else { Restore-WtPlanFocus '' }
        }
        'phase' {
            if ($before.steps[$numbers[$target] - 1].phase -ceq $Arg[1]) { return }
            Set-WtPlan (Set-WtPlanCellValue $before "$($Arg[0])/phase" $Arg[1]) $before $null
        }
        'kind' { Set-WtPlan (Set-WtPlanCellValue $before 'kind' ([string]$Arg)) $before @('kindText') }
        'command' {
            if (-not (Test-WtPlanLine $before $Arg)) { return }
            $step = $before.steps[$numbers[$target] - 1]
            $lines = @(Copy-WtItem @($step.lines))
            Set-WtPlanLineCommand $lines[$Arg.Line] $Arg.Command
            Set-WtPlan (Set-WtPlanCellValue $before $Arg.Key @{ Title = [string]$step.title; Lines = $lines }) $before @($Arg.Key)
        }
        'blank' {
            if (-not (Test-WtPlanLine $before $Arg)) { return }
            $next = Set-WtPlanLineText $before $Arg.Key $Arg.Line { param($text) if ($Arg.Start + $Arg.Length -le $text.Length) { $text.Remove($Arg.Start, $Arg.Length).Insert($Arg.Start, $Arg.To) } else { $text } }
            Set-WtPlan $next $before @($Arg.Key)
        }
    }
}

function Test-WtPlanLine($Plan, $Arg) {
    if ($null -eq $Arg.Text) { return $true }
    $value = Get-WtPlanValueAt $Plan $Arg.Key
    if ($null -eq $value) { return $false }
    $lines = if ($value -is [hashtable]) { @($value.Title) + @($value.Lines | ForEach-Object { [string]$_.text }) } else { $value.Split("`n") }
    $at = if ($Arg.ContainsKey('Command')) { $Arg.Line + 1 } else { $Arg.Line }
    $at -lt $lines.Count -and $lines[$at] -ceq $Arg.Text
}

function Add-WtPlanStepHere {
    if (-not $script:plan) { return }
    $id = (Get-WtPlanDocument).Current
    Invoke-WtPlanAct 'insert' $(if ($id -and (Get-WtWorkplanNumbers $script:plan).ContainsKey($id)) { @{ After = $id } } else { $script:plan.steps.Count })
}
function Update-WtPlanAddStepTip {
    if (-not $script:ui.Count) { return }
    $script:ui.AddStep.ToolTip = if ($script:readOnly) { '읽기 전용 계획서입니다.' } elseif ((Get-WtPlanDocument).Current) { '고른 단계 아래에 단계 추가' } else { '맨 뒤에 단계 추가' }
}

function Move-WtPlanStepTo($Before, [string]$Id, [int]$Index) {
    $from = (Get-WtWorkplanNumbers $Before)[$Id]
    $result = Move-WtWorkplanStep $Before -Id $Id -Index $Index
    $next = Join-WtPlanSteps $Before $result.Plan
    Set-WtPlan $next $Before $null
    Show-WtPlanNotice "${from}단계를 $($Index + 1)단계로 옮겼습니다.$(Format-WtPlanShift $result '')" @{ Kind = 'plan'; Before = $Before; After = $next; Step = '' }
}

function Join-WtPlanSteps($Before, $After) {
    $byId = @{}
    foreach ($step in $Before.steps) { $byId[$step.id] = $step }
    $next = $Before.PSObject.Copy()
    Set-WtField $next 'steps' @(foreach ($step in $After.steps) { if ($byId.ContainsKey($step.id)) { $byId[$step.id] } else { $step } })
    $next
}

function Format-WtPlanShift($Result, [string]$Lead) {
    if (-not $Result.Shifted) { return '' }
    " ${Lead}단계 $($Result.Shifted)개$(if ($Result.Refs) { "와 참조 $($Result.Refs)곳" })의 번호가 바뀌었습니다."
}

function Set-WtPlanLineText($Plan, [string]$Key, [int]$Line, [scriptblock]$Change) {
    $cut = $Key.IndexOf('/')
    if ($cut -lt 0) {
        $lines = ([string]$(if ($Key -ceq 'title') { $Plan.title } else { $Plan.fields.$Key })).Split("`n")
        $lines[$Line] = & $Change $lines[$Line]
        return Set-WtPlanCellValue $Plan $Key ($lines -join "`n")
    }
    $step = $Plan.steps[(Get-WtWorkplanNumbers $Plan)[$Key.Substring(0, $cut)] - 1]
    $part = $Key.Substring($cut + 1)
    if ($part -cne 'body') {
        $lines = ([string]$step.$part).Split("`n")
        $lines[$Line] = & $Change $lines[$Line]
        return Set-WtPlanCellValue $Plan $Key ($lines -join "`n")
    }
    if ($Line -eq 0) { return Set-WtPlanCellValue $Plan $Key @{ Title = (& $Change ([string]$step.title)); Lines = @($step.lines) } }
    $copy = @(Copy-WtItem @($step.lines))
    Set-WtField $copy[$Line - 1] 'text' (& $Change ([string]$copy[$Line - 1].text))
    if ($copy[$Line - 1].command -is [bool]) { Set-WtPlanLineCommand $copy[$Line - 1] $copy[$Line - 1].command }
    Set-WtPlanCellValue $Plan $Key @{ Title = [string]$step.title; Lines = $copy }
}

# ---- 확인
function Add-WtPlanCheck([string]$Key, [switch]$All) {
    if ($All -or $Key -ceq 'date') { $script:checkAll = $true } else { $cut = $Key.IndexOf('/'); [void]$script:checkScopes.Add($(if ($cut -lt 0) { '' } else { $Key.Substring(0, $cut) })) }
    if ($script:timers.Check) { $script:timers.Check.Stop(); $script:timers.Check.Start() }
}

function Invoke-WtPlanCheck {
    if ($script:timers.Check) { $script:timers.Check.Stop() }
    if (-not $script:plan) { $script:issues = @(); Update-WtPlanChecks $null @() $null (Get-WtPlanToday) $false; return }
    if (-not $script:readOnly) { [void](Use-WtPlanDraft); if ($script:timers.Check) { $script:timers.Check.Stop() } }
    $today = (Get-WtPlanToday).Date
    $off = { param($date) try { (Get-WtHolidayDates $date $date).Contains((ConvertTo-WtDateText $date)) } catch { $false } }
    $bad = [string](Get-WtSetting 'workplan.badChars')
    try {
        if ($script:checkAll) { $script:issues = @(Find-WtWorkplanIssues $script:plan -Today $today -IsDayOff $off -BadChars $bad) }
        elseif ($script:checkScopes.Count) {
            $fresh = @(foreach ($scope in $script:checkScopes) { Find-WtWorkplanIssues $script:plan -Today $today -IsDayOff $off -BadChars $bad -Scope $scope })
            $kept = @($script:issues | Where-Object { -not $script:checkScopes.Contains([string]$_.Step) })
            $order = @{}; $i = 0
            foreach ($check in (Get-WtWorkplanChecks)) { $order[$check.Name] = $i++ }
            $numbers = Get-WtWorkplanNumbers $script:plan
            $script:issues = @(@($kept) + @($fresh) | Sort-Object -Stable -Property { $order[$_.Check] }, { if ($_.Step) { if ($numbers.ContainsKey($_.Step)) { $numbers[$_.Step] } else { [int]::MaxValue } } else { 0 } })
        }
        if ($script:checkAll) { $script:counts.Clear() }
        $scopes = if ($script:checkAll) { @('') + @($script:plan.steps | ForEach-Object id) } else { @($script:checkScopes) }
        foreach ($scope in $scopes) { $script:counts[$scope] = Get-WtWorkplanCounts $script:plan $scope }
        $counts = [pscustomobject]@{ Dates = 0; Refs = 0; Sites = 0 }
        foreach ($one in $script:counts.Values) { $counts.Dates += $one.Dates; $counts.Refs += $one.Refs; $counts.Sites += $one.Sites }
    } catch { if ($script:readOnly) { $script:issues = @(); $counts = [pscustomobject]@{ Dates = 0; Refs = 0; Sites = 0 } } else { throw } }
    $script:checkAll = $false
    $script:checkScopes.Clear()
    Set-WtPlanDocIssues $script:issues
    Update-WtPlanChecks $script:plan $script:issues $counts $today $script:readOnly
    Update-WtPlanDocx
}

<#
오른쪽 줄이 든 확인 결과 → 고치던 칸을 닫고 다시 본 지금의 같은 것. 이미 고쳤으면 $null.
  같은 자리 · 같은 글이 여럿이면, 수가 그대로일 때는 차례로 짝짓고 달라졌으면 줄 전체가 같은 것만 본다(다른 줄을 넘기거나 고르지 않게)
#>
function Resolve-WtPlanIssue($Issue) {
    $same = { @($script:issues | Where-Object { $_.Check -ceq $Issue.Check -and $_.Step -ceq $Issue.Step -and $_.Field -ceq $Issue.Field -and $_.Match -ceq $Issue.Match }) }
    $old = @(& $same)
    Close-WtPlanCell
    if ($script:checkAll -or $script:checkScopes.Count) { Invoke-WtPlanCheck }
    $now = @(& $same)
    $at = -1
    for ($i = 0; $i -lt $old.Count; $i++) { if ([object]::ReferenceEquals($old[$i], $Issue) -or ($old[$i].Line -eq $Issue.Line -and $old[$i].Start -eq $Issue.Start)) { $at = $i; break } }
    if ($at -ge 0 -and $old.Count -eq $now.Count) { return $now[$at] }
    $exact = @($now | Where-Object { $_.Text -ceq $Issue.Text })
    if ($exact.Count) { $exact[0] }
}

function Open-WtPlanIssue($Issue) {
    if (-not $script:plan) { return }
    Hide-WtPlanSideOverlay
    if ($null -ne $Issue.Start -and -not $script:readOnly) { $Issue = Resolve-WtPlanIssue $Issue; if (-not $Issue) { return } }
    $key = if ($null -eq $Issue.Start) { 'date' } else { Get-WtPlanIssueKey $Issue }
    Show-WtPlanCell $key
    if ($script:readOnly) { return }
    $at = if ($null -eq $Issue.Start) { 'all' } else { @{ Line = (Get-WtPlanIssueLine $Issue); Offset = [int]$Issue.Start; Select = [int]$Issue.Length } }
    [void](Open-WtPlanCell $key -At $at)
}

function Set-WtPlanAllow([object[]]$Issues) {
    if (-not $script:plan -or $script:readOnly) { return }
    $now = @(foreach ($old in $Issues) { $found = Resolve-WtPlanIssue $old; if ($found) { $found } })
    if (-not $now.Count) { return }
    $before = $script:plan
    $next = Set-WtWorkplanAllowed $before $now
    if ($next.allowed.Count -eq $before.allowed.Count) { return }
    Set-WtPlan $next $before $null
    Invoke-WtPlanCheck
    Show-WtPlanNotice '괜찮음으로 넘겼습니다.' @{ Kind = 'plan'; Before = $before; After = $next; Step = '' }
}

function Convert-WtPlanCheck([string]$Check) {
    if (-not $script:plan -or $script:readOnly) { return }
    Close-WtPlanCell
    $script:checkAll = $true
    Invoke-WtPlanCheck
    $before = $script:plan
    $result = Convert-WtWorkplanIssue $before @($script:issues | Where-Object { $_.Check -ceq $Check })
    if (-not $result.Changed) { return }
    Set-WtPlan $result.Plan $before $null
    Invoke-WtPlanCheck
    $text = if ($Check -ceq '글로 적은 단계 번호') { "$($result.Changed)곳을 단계에 이었습니다." } else { "$($result.Changed)곳을 작업 일자로 바꿨습니다." }
    Show-WtPlanNotice $text @{ Kind = 'plan'; Before = $before; After = $result.Plan; Step = '' }
}

function Set-WtPlanReplaced($Result, [string]$Text) {
    $before = $script:plan
    if ($Result.Keys.Count) {
        Set-WtPlan $Result.Plan $before $Result.Keys
        Invoke-WtPlanCheck
    }
    if ($Text) { Show-WtPlanNotice $Text $(if ($Result.Keys.Count) { @{ Kind = 'plan'; Before = $before; After = $Result.Plan; Step = '' } }) }
}

# ---- 알림 줄
function Show-WtPlanNotice([string]$Text, $Undo, [switch]$Stay) {
    $script:notice = $Undo
    if (-not $script:ui.Count) { return }
    $script:ui.NoticeText.Text = $Text
    $script:ui.NoticeText.ToolTip = $Text
    $file = $Undo -and $Undo.Kind -ceq 'file'
    $script:ui.NoticeUndo.Visibility = if ($Undo -and -not $file) { 'Visible' } else { 'Collapsed' }
    foreach ($button in $script:ui.NoticeOpen, $script:ui.NoticeReveal) { $button.Visibility = if ($file) { 'Visible' } else { 'Collapsed' } }
    $script:ui.Notice.Visibility = 'Visible'
    $script:ui.Notice.UpdateLayout()
    (Get-WtPlanDocument).Room = [Math]::Max(44, $script:ui.Notice.ActualHeight + 8)   # 커서 줄이 알림 줄에 가리지 않게
    if ($script:timers.Notice) { $script:timers.Notice.Stop(); if (-not $Stay) { $script:timers.Notice.Start() } }
}
function Hide-WtPlanNotice {
    $script:notice = $null
    if ($script:timers.Notice) { $script:timers.Notice.Stop() }
    if ($script:ui.Count) { $script:ui.Notice.Visibility = 'Collapsed'; (Get-WtPlanDocument).Room = 8 }
}

function Undo-WtPlanNotice {
    $notice = $script:notice
    if (-not $notice -or $notice.Kind -ceq 'file') { return }
    if ($notice.Kind -eq 'delete') { Hide-WtPlanNotice; Restore-WtPlanItem $notice.Id; if (Test-WtPlanFocusLost) { Set-WtPlanListFocus }; return }
    Close-WtPlanCell
    Hide-WtPlanNotice
    if (-not $script:plan -or $script:plan.id -cne $notice.After.id) { return }
    $before = $script:plan
    $next = (Merge-WtWorkplan $notice.After $before $notice.Before).Plan
    if ($notice.Step -and (Get-WtWorkplanNumbers $next).ContainsKey($notice.Step)) { $next = (Remove-WtWorkplanStep $next $notice.Step).Plan }
    Set-WtField $next 'builds' $before.builds
    $place = Find-WtPlanDifference $before $next
    Set-WtPlan $next $before $null
    if ($place) { Show-WtPlanCell $place }
    Restore-WtPlanFocus $place
}

# ---- docx 만들기
function Get-WtPlanOutFolder {
    $folder = ([string](Get-WtSetting 'workplan.outFolder')).Trim()
    if ($folder) { $folder } else { [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), '작업계획서') }
}

function Get-WtPlanDocxBlock {
    if (-not $script:plan) { return '열린 계획서가 없습니다.' }
    if ($script:readOnly) { return "고칠 수 없는 계획서라 만들지 않습니다. ($($script:problem))" }
    if ($script:dateTexts[$script:planId]) { return '작업 일자를 날짜로 읽지 못했습니다.' }
    if ($null -eq (ConvertFrom-WtDateText $script:plan.date)) { return '작업 일자를 적으면 만들 수 있습니다.' }
    $lost = @($script:issues | Where-Object Check -CEQ '단계 참조').Count
    if ($lost) { return "없는 단계를 가리키는 곳이 ${lost}곳 있습니다." }
    ''
}
function Update-WtPlanDocx {
    if (-not $script:ui.Count) { return }
    $why = Get-WtPlanDocxBlock
    $script:ui.Docx.IsEnabled = -not $why
    $script:ui.Docx.ToolTip = if ($why) { $why } else { "저장 폴더: $(Get-WtPlanOutFolder)" }
}

function Invoke-WtPlanDocx {
    if ($script:making -or -not $script:plan) { return }
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    if (-not (Save-WtPlanNow) -or ($script:loaded -and (Get-WtDataWriteStatus (Get-WtStorePath 'workplans')).State -eq 'failed')) { Show-WtPlanNotice '계획서를 저장하지 못해 docx를 만들지 않았습니다.' -Stay; return }
    Update-WtPlanDay
    if ($script:checkAll -or $script:checkScopes.Count) { Invoke-WtPlanCheck }
    $why = Get-WtPlanDocxBlock
    if ($why) { Update-WtPlanDocx; Show-WtPlanNotice "docx를 만들지 않았습니다. $why"; Restore-WtPlanFocus $(if ($script:dateTexts[$script:planId]) { 'date' } else { '' }); return }
    $ask = Get-WtPlanDocxAsk
    if ($ask) {
        $id = $script:planId
        switch (Read-WtPlanDocxChoice $ask.Title $ask.Lines) {
            'fix' { if ($script:planId -ceq $id) { Open-WtPlanIssue $ask.First }; return }
            'make' { if ($script:planId -cne $id) { return } }
            default { [void]$script:ui.Docx.Focus(); return }
        }
    }
    $script:making = @{ Id = $script:planId; Plan = $script:plan; Build = (New-WtWorkplanDocxBuild $script:plan); Work = $null }
    Show-WtPlanNotice 'docx를 만드는 중…' -Stay
    Step-WtPlanDocx
}

function Get-WtPlanDocxAsk {
    $today = (Get-WtPlanToday).Date
    $date = ConvertFrom-WtDateText $script:plan.date
    $past = ($today - $date).Days
    $errors = @($script:issues | Where-Object Level -CEQ 'error')
    if ($past -le 0 -and -not $errors.Count) { return }
    $lines = @(if ($past -gt 0) { "작업 일자 $(Format-WtDate $date -Kind text -Year auto -Today $today), 오늘 $(Format-WtDate $today -Kind text)" }
        foreach ($check in (Get-WtWorkplanChecks)) { $count = @($errors | Where-Object Check -CEQ $check.Name).Count; if ($count -and $check.Name -cne '작업 일자') { "$($check.Name) ${count}건" } })
    $title = if ($past -gt 0) { "작업 일자가 ${past}일 지났습니다. 이대로 만들까요?" } else { "오류가 $($errors.Count)건 있습니다. 이대로 만들까요?" }
    @{ Title = $title; Lines = $lines; First = $(if ($past -gt 0) { [pscustomobject]@{ Start = $null } } else { $errors[0] }) }
}
function New-WtPlanDocxDialog([string]$Title, [string[]]$Lines) {
    $dialog = New-WtModal $Title
    foreach ($text in $Lines) { $line = New-WtText $text; $line.TextWrapping = 'Wrap'; [void](Add-WtChild $dialog.Body $line) }
    $fix = New-WtButton '고치기' -Kind Primary; $fix.IsDefault = $true
    $make = New-WtButton '이대로 만들기'
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Choice = 'cancel'; Focus = $fix }
    foreach ($pair in @($fix, 'fix'), @($make, 'make')) {
        $pair[0].Tag = @{ Window = $dialog.Window; Choice = $pair[1] }
        $pair[0].Add_Click({ param($s, $e) $s.Tag.Window.Tag.Choice = $s.Tag.Choice; $s.Tag.Window.DialogResult = $true })
    }
    foreach ($button in $fix, $make, $cancel) { [void](Add-WtChild $dialog.Buttons $button) }
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    $dialog
}
function Read-WtPlanDocxChoice([string]$Title, [string[]]$Lines) {
    $dialog = New-WtPlanDocxDialog $Title $Lines
    [void]$dialog.Window.ShowDialog()
    [string]$dialog.Window.Tag.Choice
}

function Step-WtPlanDocx {
    $making = $script:making
    if (-not $making -or $making.Work) { return }
    try {
        if (Step-WtWorkplanDocxBuild $making.Build 15) { [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanDocx }); return }
        $bytes = Complete-WtWorkplanDocxBuild $making.Build
        $name = Get-WtWorkplanFileName $making.Plan @()
        $making.Build = $null
        $making.Work = Start-WtOutputFile -Folder (Get-WtPlanOutFolder) -Stem $name.Stem -Extension '.docx' -After $name.After -Bytes $bytes -Context $making -OnDone { param($result) Complete-WtPlanDocx $result }
    } catch { $script:making = $null; Show-WtPlanNotice "docx를 만들지 못했습니다. $($_.Exception.Message)" -Stay }
}

function Complete-WtPlanDocx($Result) {
    $making = $Result.Context
    $script:making = $null
    if ($Result.Error) { Show-WtPlanNotice "docx를 만들지 못했습니다. $($Result.Error)$(if ($Result.Late) { ' 늦게 저장될 수 있으니 폴더를 확인하세요.' })" -Stay; return }
    $name = [IO.Path]::GetFileName($Result.Path)
    $text = "v$($Result.Number)$(if ("$($Result.Number)"[-1] -cin '2', '4', '5', '9') { '를' } else { '을' }) 저장했습니다."
    if ($script:planId -cne $making.Id) { $text = "「$(Get-WtPlanTitle $making.Plan)」 $text" }
    $why = Add-WtPlanBuild $making.Id ([pscustomobject]@{ at = (Get-WtStamp); path = $Result.Path; n = $Result.Number })
    if ($why) { $text = "파일은 저장했지만 계획서에 적지 못했습니다: $name" }
    else { $script:builtLast = @{ Name = $name; Path = $Result.Path } }
    Show-WtPlanNotice $text @{ Kind = 'file'; Path = $Result.Path } -Stay:([bool]$why)
}

function Add-WtPlanBuild([string]$Id, $Build) {
    $with = { param($plan) $next = $plan.PSObject.Copy(); Set-WtField $next 'builds' @(@($plan.builds) + $Build); $next }
    try {
        if ($script:planId -ceq $Id -and $script:plan -and -not $script:readOnly) {
            $script:plan = & $with $script:plan
            Set-WtPlanDocPlan $script:plan
            $script:dirty = $true
            [void](Save-WtPlanNow)
            Add-WtPlanCheck -All   # 만든 파일 줄 · 지난 작업의 작업 일자
            Invoke-WtPlanCheck
            return $script:saveError
        }
        $kept = $script:held[$Id]
        if ($kept) { $kept.Plan = & $with $kept.Plan }
        else {
            $entry = Find-WtPlanEntry $Id
            if (-not $entry -or $entry.State -ne 'ok') { return '계획서가 없습니다.' }
            $kept = $script:held[$Id] = @{ Plan = (& $with $entry.Item); Base = $entry.Item; Error = '' }
        }
        if (Save-WtPlanHeld $Id) { '' } else { Update-WtPlanList; [string]$kept.Error }
    } catch { $_.Exception.Message }
}

function Invoke-WtPlanFile([string]$What, [string]$Path) {
    $lost = "찾을 수 없습니다. 옮기거나 지웠습니다.`n$Path"
    switch ($What) {
        'open' { Open-WtPath $Path -NotFound $lost }
        'reveal' { Open-WtPath $Path -Reveal -NotFound $lost }
        'copy' {
            try { & $script:setClipboard $Path } catch { Show-WtMessage '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' 'WorkTool' 'Warning'; return }
            Show-WtPlanNotice '경로를 복사했습니다.'
        }
    }
}

# ---- 목록
function Get-WtPlanTitle($Item) { $title = if ($Item.title -is [string]) { $Item.title.Trim() } else { '' }; if ($title) { $title } else { '제목 없음' } }

function Get-WtPlanRows {
    $today = (Get-WtPlanToday).Date
    $bad = [string][char]0xEB90
    $upcoming = [Collections.Generic.List[object]]::new(); $past = [Collections.Generic.List[object]]::new()
    foreach ($entry in (Get-WtPlanEntries)) {
        $item = Get-WtPlanShown $entry   # 저장 전이라도 고치는 것 · 들고 있는 것을 보인다
        $title = Get-WtPlanTitle $item
        $row = [pscustomobject]@{ Id = $entry.Id; Title = $title; Sub = ''; Icon = ''; Name = ''; Tip = $null; IsHead = $false; Faint = $title -ceq '제목 없음'; Entry = $entry; Rank = 2; Key = 0L }
        if ($entry.State -ne 'ok') {
            $row.Sub = if ($entry.State -eq 'readonly') { '읽기 전용' } else { '읽지 못한 항목' }
            $row.Icon = if ($entry.State -eq 'readonly') { '' } else { $bad }
            $row.Tip = [string]$entry.Problem; $row.Rank = 3
            $upcoming.Add($row)
        } else {
            $date = ConvertFrom-WtDateText $item.date
            if ($null -eq $date) {
                $row.Sub = '작업 일자 없음'; $row.Icon = $bad; $row.Rank = 0
                $at = ConvertFrom-WtStamp $item.updated
                $row.Key = if ($null -ne $at) { - $at.UtcTicks } else { 0L }
                $upcoming.Add($row)
            } elseif ((Get-WtWorkplanGroup $item $today) -eq 'past') {
                $version = 0L
                foreach ($build in $item.builds) { if ([long]$build.n -gt $version) { $version = [long]$build.n } }
                $row.Sub = "$(Format-WtDate $date -Kind table -Today $today) · v$version"; $row.Key = - $date.Ticks
                $past.Add($row)
            } else {
                $row.Sub = "$(Format-WtDate $date -Kind table -Today $today) · $(Format-WtPlanGap $date $today)"
                $row.Key = $date.Ticks
                if ($date -lt $today) { $row.Icon = $bad; $row.Rank = 1; $row.Key = - $date.Ticks }
                $upcoming.Add($row)
            }
        }
        if ($entry.State -eq 'ok' -and $entry.Id -cne $script:planId -and $script:held.ContainsKey($entry.Id)) { $row.Sub = '저장하지 못했습니다'; $row.Icon = $bad; $row.Tip = "$($script:held[$entry.Id].Error) Ctrl+S로 다시 저장합니다." }
        $row.Name = "$($row.Title), $($row.Sub)"
    }
    foreach ($group in @('예정', $upcoming), @('지난 작업', $past)) {
        if (-not $group[1].Count) { continue }
        [pscustomobject]@{ Id = ''; Title = $group[0]; Sub = ''; Icon = ''; Name = $group[0]; Tip = $null; IsHead = $true; Faint = $false; Entry = $null; Rank = 0; Key = 0L }
        $group[1] | Sort-Object -Stable -Property Rank, Key
    }
}

function Update-WtPlanList {
    if (-not $script:listUi.Count) { return }
    $rows = @(Get-WtPlanRows)
    $count = 0
    foreach ($row in $rows) { if (-not $row.IsHead) { $count++ } }
    $script:listUi.Head.Count.Text = if ($count) { "  $count" } else { '' }
    $script:filling = $true
    try {
        if (-not $script:rows) {
            $script:rows = [Collections.ObjectModel.ObservableCollection[object]]::new([object[]]$rows)
            $script:listUi.List.ItemsSource = $script:rows
        } else {
            $old = @{}
            $keep = [Collections.Generic.HashSet[object]]::new([Collections.Generic.ReferenceEqualityComparer]::Instance)
            foreach ($row in $script:rows) { $old["$($row.IsHead)/$(if ($row.IsHead) { $row.Title } else { $row.Id })"] = $row }
            $want = @(foreach ($row in $rows) {
                    $same = $old["$($row.IsHead)/$(if ($row.IsHead) { $row.Title } else { $row.Id })"]
                    if ($same -and $same.Name -ceq $row.Name -and $same.Icon -ceq $row.Icon -and $same.Tip -ceq $row.Tip -and $same.Faint -eq $row.Faint) {
                        $same.Entry = $row.Entry
                        [void]$keep.Add($same)
                        $same
                    } else { $row }
                })
            for ($i = $script:rows.Count - 1; $i -ge 0; $i--) { if (-not $keep.Contains($script:rows[$i])) { $script:rows.RemoveAt($i) } }
            for ($i = 0; $i -lt $want.Count; $i++) {
                if ($i -lt $script:rows.Count -and [object]::ReferenceEquals($script:rows[$i], $want[$i])) { continue }
                $at = $script:rows.IndexOf($want[$i])
                if ($at -ge 0) { $script:rows.Move($at, $i) } else { $script:rows.Insert($i, $want[$i]) }
            }
        }
        Select-WtPlanRow
    } finally { $script:filling = $false }
}
function Select-WtPlanRow {
    $found = $null
    foreach ($row in $script:rows) { if (-not $row.IsHead -and $script:planId -and $row.Id -ceq $script:planId) { $found = $row; break } }
    if (-not [object]::ReferenceEquals($script:listUi.List.SelectedItem, $found)) { $script:listUi.List.SelectedItem = $found; if ($found) { $script:listUi.List.ScrollIntoView($found) } }
}

function Set-WtPlanListFocus {
    if (-not $script:listUi.Count) { return }
    $list = $script:listUi.List
    $list.UpdateLayout()
    $box = if ($list.SelectedItem) { $list.ItemContainerGenerator.ContainerFromItem($list.SelectedItem) }
    if ($box) { [void]$box.Focus(); return }
    if ($script:ui.Count -and $script:ui.StateButton) { $script:ui.Root.UpdateLayout(); [void]$script:ui.StateButton.Focus() }
}

function Set-WtPlanButtonMenu($Button, [scriptblock]$Fill, [switch]$Right) {
    $Button.ContextMenu = New-WtHomePinContextMenu
    $Button.Tag = @{ Fill = $Fill; Right = [bool]$Right }
    $Button.Add_Click({ param($s, $e) & $s.Tag.Fill $s.ContextMenu; if ($s.ContextMenu.Items.Count) { Open-WtButtonMenu $s -Right:$s.Tag.Right } })
    $Button.Add_ContextMenuOpening({
            param($s, $e)
            & $s.Tag.Fill $s.ContextMenu
            if (-not $s.ContextMenu.Items.Count) { $e.Handled = $true; return }
            if ($e.CursorLeft -lt 0) { $e.Handled = $true; Open-WtButtonMenu $s -Right:$s.Tag.Right }
        })
}

function New-WtPlanList {
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '새로 만들기 (Ctrl+N)'
    [Windows.Automation.AutomationProperties]::SetName($add, '새 작업계획서')
    Set-WtPlanButtonMenu $add { param($menu) Update-WtPlanAddMenu $menu }
    $head = New-WtPartListHead '작업계획서' @($add)
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.List'
    [Windows.Automation.AutomationProperties]::SetName($list, '작업계획서 목록')
    $list.Add_SelectionChanged({ param($s, $e) if (-not $script:filling -and $s.SelectedItem -and -not $s.SelectedItem.IsHead) { Open-WtPlanItem $s.SelectedItem.Id } })
    $list.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Delete' -and (Get-WtKeyModifiers) -eq [Windows.Input.ModifierKeys]::None -and $s.SelectedItem -and -not $s.SelectedItem.IsHead) { $e.Handled = $true; Remove-WtPlanItem $s.SelectedItem.Id; Set-WtPlanListFocus } })
    $list.ContextMenu = New-WtHomePinContextMenu
    $list.Add_ContextMenuOpening({
            param($s, $e)
            $box = $null
            try { $box = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource) } catch { }
            $row = if ($box) { $box.DataContext } elseif ($e.CursorLeft -lt 0) { $s.SelectedItem }
            if (-not $row -or $row.IsHead) { $e.Handled = $true; return }
            Update-WtPlanListMenu $s.ContextMenu $row
        })
    $root = [Windows.Controls.DockPanel]::new()
    [Windows.Controls.DockPanel]::SetDock($head.Root, 'Top')
    foreach ($x in $head.Root, $list) { [void]$root.Children.Add($x) }
    $script:listUi = @{ Root = $root; Head = $head; List = $list; Add = $add }
    $script:rows = $null
    $root
}

function Update-WtPlanAddMenu($Menu) {
    $Menu.Items.Clear()
    [void]$Menu.Items.Add((New-WtMenuItem '빈 계획서' { New-WtPlanItem }))
    $copy = New-WtMenuItem '지금 계획서 복사' { Copy-WtPlanItem $script:planId }
    if ($script:plan -and -not $script:readOnly) { [void]$Menu.Items.Add($copy) }
    $gone = @(Get-WtPlanDeleted)
    if (-not $gone.Count) { return }
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $head = New-WtSubmenuItem '지운 계획서'
    foreach ($item in $gone) {
        $when = Format-WtDate (ConvertFrom-WtStamp $item.deleted).LocalDateTime -Kind table -Today (Get-WtPlanToday)
        $entry = New-WtMenuItem (Get-WtPlanTitle $item) { param($v) Restore-WtPlanItem $v } ([string]$item.id)
        $entry.InputGestureText = $when
        [void]$head.Items.Add($entry)
    }
    [void]$Menu.Items.Add($head)
}
function Get-WtPlanDeleted {
    if (-not $script:loaded -or -not $script:store) { return }
    $found = foreach ($item in $script:store.Items) {
        if ($null -eq $item -or $item.id -isnot [string] -or -not (Test-WtDeleted $item)) { continue }
        $at = ConvertFrom-WtStamp $item.deleted
        if ($null -ne $at -and $item.PSObject.Properties['title'] -and $item.PSObject.Properties['steps']) { [pscustomobject]@{ At = $at; Item = $item } }
    }
    @($found | Sort-Object At -Descending | Select-Object -First 10 | ForEach-Object Item)
}

function Update-WtPlanListMenu($Menu, $Row) {
    $Menu.Items.Clear()
    $entry = $Row.Entry
    $ok = $entry -and $entry.State -eq 'ok'
    $why = if ($ok) { '' } else { "고칠 수 없는 계획서입니다. ($($entry.Problem))" }
    [void]$Menu.Items.Add((New-WtMenuItem '열기' { param($v) Open-WtPlanItem $v } $Row.Id -Icon 0xE8A5))
    $copy = New-WtMenuItem '복사해서 만들기' { param($v) Copy-WtPlanItem $v } $Row.Id -Icon 0xE8C8
    [void]$Menu.Items.Add($copy)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $pin = New-WtHomePinMenuItem (Get-WtPlanShortcut $Row.Id $Row.Title)
    $pin.Icon = New-WtMenuIcon 0xE80F
    [void]$Menu.Items.Add($pin)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $remove = New-WtMenuItem '삭제' { param($v) Remove-WtPlanItem $v } $Row.Id -Icon 0xE74D -Danger; $remove.InputGestureText = 'Delete'
    [void]$Menu.Items.Add($remove)
    foreach ($item in $copy, $pin, $remove) {
        $item.IsEnabled = [bool]$ok
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        if ($why) { $item.ToolTip = $why }
    }
}
function Update-WtPlanMoreMenu($Menu) {
    $row = @($script:rows | Where-Object { -not $_.IsHead -and $_.Id -ceq $script:planId })[0]
    $Menu.Items.Clear()
    if (-not $row) { return }
    Update-WtPlanListMenu $Menu $row
    $Menu.Items.RemoveAt(0)   # 이미 연 것이라 열기는 뺀다
    $redoItem = New-WtMenuItem '다시 실행' { [void](Invoke-WtPlanUndo $script:redo $script:undo) } -Icon 0xE7A6; $redoItem.InputGestureText = 'Ctrl+Y'
    $undoItem = New-WtMenuItem '실행 취소' { [void](Invoke-WtPlanUndo $script:undo $script:redo) } -Icon 0xE7A7; $undoItem.InputGestureText = 'Ctrl+Z'
    $undoItem.IsEnabled = -not $script:readOnly -and $script:undo.Count -gt 0
    $redoItem.IsEnabled = -not $script:readOnly -and $script:redo.Count -gt 0
    foreach ($pair in @($undoItem, '되돌릴 것이 없습니다.'), @($redoItem, '다시 할 것이 없습니다.')) {
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
        if (-not $pair[0].IsEnabled) { $pair[0].ToolTip = $pair[1] }
    }
    $findItem = New-WtMenuItem '찾아 바꾸기' { [void](Open-WtPlanFind -Replace) } -Icon 0xE721; $findItem.InputGestureText = 'Ctrl+H'
    $Menu.Items.Insert(0, [Windows.Controls.Separator]::new())
    $Menu.Items.Insert(0, $findItem)
    $Menu.Items.Insert(0, [Windows.Controls.Separator]::new())
    $Menu.Items.Insert(0, $redoItem)
    $Menu.Items.Insert(0, $undoItem)
}

function Get-WtPlanShortcut([string]$Id, [string]$Title) { [pscustomobject]@{ Page = 'workflows'; Key = "plan:$Id"; Title = $Title; Sub = '작업계획서'; Icon = 0xE8A5 } }

# ---- 열기 · 만들기 · 삭제
function Open-WtPlanItem([string]$Id, [switch]$Auto) {
    if ($script:planId -ceq $Id -and $script:plan) { return }
    if (-not (Get-WtPlanEntry $Id)) { Select-WtPlanRowAgain; return }
    if ($script:plan) { Suspend-WtPlanCurrent }
    $entry = Get-WtPlanEntry $Id
    if (-not $entry) { Clear-WtPlanCurrent; Update-WtPlanList; return }
    if ($entry.State -ne 'ok' -and $script:held.ContainsKey($Id)) {
        $kept = $script:held[$Id]; $script:held.Remove($Id)
        $kept.Plan = Copy-WtPlanAsNew $kept.Plan; $Id = [string]$kept.Plan.id
        $script:held[$Id] = $kept
        $entry = Get-WtPlanEntry $Id
    }
    Hide-WtPlanNotice
    $script:planId = $Id
    $script:undo.Clear(); $script:redo.Clear()
    $script:saveError = ''; $script:typing = $false; $script:dirty = $false
    $script:readOnly = $entry.State -ne 'ok'
    $script:problem = [string]$entry.Problem
    $script:plan = $entry.Item; $script:base = $entry.Item
    if ($script:held.ContainsKey($Id) -and -not $script:readOnly) {
        $kept = $script:held[$Id]
        $script:plan = $kept.Plan; $script:base = $kept.Base; $script:dirty = $true; $script:saveError = [string]$kept.Error
        $script:held.Remove($Id)
        if ((Find-WtPlanEntry $Id) -and (Get-WtPlanJson $entry.Item) -cne (Get-WtPlanJson $script:base)) { $script:plan = (Merge-WtWorkplan $kept.Base $kept.Plan $entry.Item).Plan; $script:base = $entry.Item }
    }
    if ($entry.State -eq 'broken') { $script:plan = $null }
    $script:issues = @()
    try { Set-WtPlanDocument $script:plan -ReadOnly:$script:readOnly -DateText ([string]$script:dateTexts[$Id]) }
    catch { if (-not $script:readOnly) { throw }; $script:plan = $null; Set-WtPlanDocument $null }
    Reset-WtPlanFind
    if ((Get-WtSetting 'workplan.last') -cne $Id) { Set-WtSetting 'workplan.last' $Id -UiState -Deferred }
    if (-not $Auto -and $entry.State -eq 'ok') { $short = Get-WtPlanShortcut $Id (Get-WtPlanTitle $script:plan); Add-WtUse -Page $short.Page -Key $short.Key -Title $short.Title -Sub $short.Sub -Icon $short.Icon }
    Update-WtPlanList
    Update-WtPlanHead
    Update-WtPlanOutline $script:plan ''
    Show-WtPlanState
    Update-WtPlanStatus
    $script:checkAll = $true
    Update-WtPlanChecks $null @() $null (Get-WtPlanToday) $false
    [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ if ($script:checkAll) { Invoke-WtPlanCheck } })
}
function Select-WtPlanRowAgain { $script:filling = $true; try { Select-WtPlanRow } finally { $script:filling = $false } }

function Suspend-WtPlanCurrent {
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    if ($script:dirty -and -not (Save-WtPlanNow)) { $script:held[$script:planId] = @{ Plan = $script:plan; Base = $script:base; Error = $script:saveError } }
}

function Clear-WtPlanCurrent {
    $script:planId = ''; $script:plan = $null; $script:base = $null; $script:dirty = $false; $script:typing = $false; $script:saveError = ''; $script:readOnly = $false; $script:problem = ''
    $script:undo.Clear(); $script:redo.Clear()
    if (-not $script:ui.Count) { return }
    Set-WtPlanDocument $null
    Reset-WtPlanFind
    Invoke-WtPlanCheck
    Update-WtPlanHead; Update-WtPlanOutline $null ''; Update-WtPlanStatus; Show-WtPlanState
}

function Get-WtPlanPeople {
    $best = $null; $bestAt = [DateTimeOffset]::MinValue
    foreach ($entry in $script:entries) {
        if ($entry.State -ne 'ok') { continue }
        $at = ConvertFrom-WtStamp $entry.Item.updated
        if ($null -ne $at -and $at -ge $bestAt) { $best = Get-WtPlanShown $entry; $bestAt = $at }
    }
    if ($best) { @{ Author = [string]$best.fields.author; Owner = [string]$best.fields.owner } } else { @{ Author = ''; Owner = '' } }
}

function New-WtPlanItem {
    Complete-WtPlanLoad
    Suspend-WtPlanCurrent
    $people = Get-WtPlanPeople
    Add-WtPlanItem (New-WtWorkplan -Author $people.Author -Owner $people.Owner -At (Get-WtStamp)) 'title'
}
function Copy-WtPlanItem([string]$Id) {
    Complete-WtPlanLoad
    Suspend-WtPlanCurrent
    $source = Get-WtPlanShown (Get-WtPlanEntry $Id)
    if ($source) { Add-WtPlanItem (Copy-WtWorkplan $source -At (Get-WtStamp)) 'date' }
}
function Add-WtPlanItem($Plan, [string]$Cell) {
    if (-not $script:ui.Count) { return }
    try {
        if ((Get-WtStoreStamp 'workplans') -cne $script:stamp -or $script:store.State -notin 'ok', 'missing') { Sync-WtPlanStore }
        $script:store = Save-WtWorkplan -Store $script:store -Plan $Plan -At (Get-WtStamp) -Background
        $script:stamp = Get-WtStoreStamp 'workplans'
    } catch { Show-WtError $_ '작업계획서 만들기'; return }
    Set-WtPlanEntry $Plan.id (Find-WtPlanItem $Plan.id)
    Open-WtPlanItem $Plan.id
    [void](Open-WtPlanCell $Cell)
}

function Remove-WtPlanItem([string]$Id) {
    $entry = Get-WtPlanEntry $Id
    if (-not $entry -or $entry.State -ne 'ok') { return }
    $current = $Id -ceq $script:planId
    if ($current) { Close-WtPlanCell; if ($script:timers.Save) { $script:timers.Save.Stop() } }
    $saved = if ($current) { Save-WtPlanNow } else { [void](Save-WtPlanNow); -not $script:held.ContainsKey($Id) -or (Save-WtPlanHeld $Id) }
    if (-not $saved) { Show-WtMessage "저장하지 못한 내용이 있어 삭제하지 않았습니다.`n$(if ($current) { $script:saveError } else { $script:held[$Id].Error })" '작업계획서 삭제' 'Warning'; return }
    $entry = Get-WtPlanEntry $Id   # 저장하면서 합쳤으면 새것이다
    if (-not $entry) { return }
    $title = Get-WtPlanTitle (Get-WtPlanShown $entry)
    try {
        if ((Get-WtStoreStamp 'workplans') -cne $script:stamp -or $script:store.State -notin 'ok', 'missing') { Sync-WtPlanStore }
        $script:store = Remove-WtWorkplan -Store $script:store -Id $Id -At (Get-WtStamp) -Background
        $script:stamp = Get-WtStoreStamp 'workplans'
    } catch { Show-WtError $_ '작업계획서 삭제'; return }
    $script:dateTexts.Remove($Id)
    $order = @($script:rows | Where-Object { -not $_.IsHead } | ForEach-Object Id)
    $script:entries = @($script:entries | Where-Object { $_.Id -cne $Id })
    if ($Id -ceq $script:planId) {
        $at = [array]::IndexOf($order, $Id)
        $left = @($order | Where-Object { $_ -cne $Id })
        Clear-WtPlanCurrent
        if ($left.Count) { Open-WtPlanItem $left[[Math]::Min([Math]::Max(0, $at), $left.Count - 1)] -Auto }
    }
    Update-WtPlanList
    Show-WtPlanState
    Show-WtPlanNotice "'$title' 삭제함" @{ Kind = 'delete'; Id = $Id; Plan = $script:plan }
    if ($script:ui.Count) { [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ if (Test-WtPlanFocusLost) { Set-WtPlanListFocus } }) }
}
function Restore-WtPlanItem([string]$Id) {
    try {
        if ((Get-WtStoreStamp 'workplans') -cne $script:stamp -or $script:store.State -notin 'ok', 'missing') { Sync-WtPlanStore }
        $script:store = Restore-WtWorkplan -Store $script:store -Id $Id -At (Get-WtStamp) -Background
        $script:stamp = Get-WtStoreStamp 'workplans'
    } catch { Show-WtError $_ '삭제 실행 취소'; return }
    Set-WtPlanEntry $Id (Find-WtPlanItem $Id)
    Open-WtPlanItem $Id -Auto
}

# ---- 화면
function Update-WtPlanHead {
    if (-not $script:ui.Count) { return }
    $ui = $script:ui
    $title = if ($script:plan) { Get-WtPlanTitle $script:plan } else { '' }
    if ($ui.Title.Text -cne $title) { $ui.Title.Text = $title; $ui.Title.ToolTip = $title }
    Set-WtResource $ui.Title Foreground $(if ($title -ceq '제목 없음') { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
    $ui.AddStep.IsEnabled = $null -ne $script:plan -and -not $script:readOnly
    Update-WtPlanAddStepTip
    Update-WtPlanDocx
}

function Show-WtPlanState {
    if (-not $script:ui.Count) { return }
    $ui = $script:ui
    $text = ''; $buttons = @()
    if ($script:loading) { $text = '불러오는 중…' }
    elseif ($script:loadError) {
        $text = "작업계획서를 읽지 못했습니다. $($script:loadError)"
        $again = New-WtButton '다시 시도' -Icon 0xE72C
        $again.Add_Click({ $script:loaded = $false; $script:loadError = ''; Start-WtPlanLoad })
        $buttons = @($again)
    } elseif (-not $script:plan -and $script:planId) { $text = "읽지 못한 계획서입니다. $($script:problem)" }
    elseif (-not $script:plan -and $script:loaded) {
        $text = '작업계획서가 없습니다.'
        $add = New-WtButton '빈 계획서' -Icon 0xE710
        $add.Add_Click({ New-WtPlanItem })
        $buttons = @($add)
    }
    $ui.State.Content = $null
    $ui.StateButton = if ($buttons.Count) { $buttons[0] } else { $null }
    if ($text) { $state = New-WtEmptyState $text $buttons; $state.Text.TextWrapping = 'Wrap'; $state.Text.TextAlignment = 'Center'; $ui.State.Content = $state.Root }
    $ui.State.Visibility = if ($text) { 'Visible' } else { 'Collapsed' }
    $ui.Doc.Visibility = if ($text -or -not $script:plan) { 'Collapsed' } else { 'Visible' }
    $ui.Head.Visibility = $ui.Doc.Visibility
    $ui.Side.Visibility = $ui.Doc.Visibility
}

function New-WtPlanView {
    foreach ($timer in $script:timers.Values) { $timer.Stop() }
    $script:loaded = $false; $script:loading = $false; $script:loadError = ''; $script:store = $null; $script:stamp = ''; $script:entries = @(); $script:notice = $null
    $script:planId = ''; $script:plan = $null; $script:base = $null; $script:dirty = $false; $script:typing = $false; $script:saveError = ''; $script:readOnly = $false; $script:problem = ''
    $script:undo.Clear(); $script:redo.Clear(); $script:issues = @(); $script:held = @{}; $script:dateTexts = @{}; $script:checkAll = $false; $script:checkScopes.Clear(); $script:making = $null; $script:builtLast = $null
    $script:timers = @{}
    foreach ($spec in @('Save', 1000, { $script:timers.Save.Stop(); Save-WtPlanDraft }), @('Check', 300, { Invoke-WtPlanCheck }), @('Notice', 10000, { Hide-WtPlanNotice }), @('Day', 60000, { Update-WtPlanDay })) {
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromMilliseconds($spec[1])
        $timer.Add_Tick($spec[2])
        $script:timers[$spec[0]] = $timer
    }

    $grid = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(1, 'Star'); $c1.MinWidth = 360
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::Auto
    foreach ($c in $c1, $c2) { $grid.ColumnDefinitions.Add($c) }

    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Plan.Head'
    $buttons = New-WtStack Horizontal 8; Set-WtStyle $buttons 'Plan.HeadButtons'
    $addStep = New-WtButton '단계 추가' -Icon 0xE710
    $addStep.Add_Click({ Add-WtPlanStepHere })
    $docx = New-WtButton 'docx 만들기' -Kind Primary -Icon 0xE74E
    $docx.IsEnabled = $false
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($docx, $true)
    $docx.Add_Click({ Invoke-WtPlanDocx })
    $more = New-WtButton '' -Kind Icon -Icon 0xE712 -ToolTip '더 보기'
    [Windows.Automation.AutomationProperties]::SetName($more, '더 보기')
    Set-WtPlanButtonMenu $more { param($menu) Close-WtPlanCell; Update-WtPlanMoreMenu $menu } -Right
    foreach ($x in $addStep, $docx, $more) { $x.VerticalAlignment = 'Center'; [void](Add-WtChild $buttons $x) }
    [Windows.Controls.DockPanel]::SetDock($buttons, 'Right')
    [void]$head.Children.Add($buttons)
    $name = [Windows.Controls.DockPanel]::new(); $name.HorizontalAlignment = 'Left'
    $status = [Windows.Controls.StackPanel]::new(); Set-WtStyle $status 'Plan.HeadStatus'
    $status.Background = [Windows.Media.Brushes]::Transparent   # 툴팁이 글 사이에서도 뜨게
    $statusIcon = New-WtIcon 0xE73E; Set-WtStyle $statusIcon 'Plan.StateIcon.Success'; $statusIcon.Margin = [Windows.Thickness]::new(0, 0, 4, 0)
    $statusText = New-WtText '' 'T.CaptionMuted'; $statusText.VerticalAlignment = 'Center'; $statusText.TextWrapping = 'NoWrap'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($statusText, 'Polite')
    foreach ($x in $statusIcon, $statusText) { [void]$status.Children.Add($x) }
    [Windows.Controls.DockPanel]::SetDock($status, 'Right')
    $title = New-WtText '' 'Plan.HeadTitle'
    foreach ($x in $status, $title) { [void]$name.Children.Add($x) }
    [void]$head.Children.Add($name)

    $doc = New-WtPlanDocument -On @{
        Commit = { param($Key, $Value, $Opened, $Last) Complete-WtPlanCell $Key $Value $Opened $Last }
        Cancel = { param($Key, $Opened, $Value, $Last, $Base) Undo-WtPlanCell $Key $Opened $Value $Last $Base }
        Draft = { $script:typing = -not (Test-WtPlanDateOpen); Update-WtPlanStatus; foreach ($name in 'Save', 'Check') { $script:timers[$name].Stop(); $script:timers[$name].Start() } }
        Closed = { $script:typing = $false; $script:timers.Save.Stop(); if ($script:dirty -and -not $script:saveError) { [void](Save-WtPlanNow) } else { Update-WtPlanStatus } }
        Save = { param($ByUser) if ($ByUser) { Save-WtPlanByUser } else { Save-WtPlanDraft } }
        Act = { param($What, $Arg) Invoke-WtPlanAct $What $Arg }
        Step = { param($Id) Set-WtPlanOutlineCurrent $Id; Update-WtPlanAddStepTip }
        DateText = { param($Text) if ($Text) { $script:dateTexts[$script:planId] = $Text } else { $script:dateTexts.Remove($script:planId) }; Update-WtPlanDocx }
    }
    $find = New-WtPlanFind -On @{
        Plan = { $script:plan }
        Blocked = { if ($script:readOnly) { '고칠 수 없는 계획서입니다.' } }
        Close = { Close-WtPlanCell }
        Apply = { param($Result, $Text) Set-WtPlanReplaced $Result $Text }
    }
    $body = [Windows.Controls.DockPanel]::new()
    foreach ($x in $head, $find) { [Windows.Controls.DockPanel]::SetDock($x, 'Top') }
    foreach ($x in $head, $find, $doc) { [void]$body.Children.Add($x) }

    $notice = [Windows.Controls.Border]::new(); Set-WtStyle $notice 'Plan.Notice'; $notice.Visibility = 'Collapsed'
    $line = [Windows.Controls.DockPanel]::new(); $line.HorizontalAlignment = 'Left'
    $undo = New-WtButton '실행 취소' -Kind Link; Set-WtStyle $undo 'Plan.NoticeUndo'
    $undo.Add_Click({ Undo-WtPlanNotice })
    $open = New-WtButton '열기' -Kind Link; $reveal = New-WtButton '폴더에서 보기' -Kind Link
    $open.Add_Click({ if ($script:notice) { Invoke-WtPlanFile 'open' $script:notice.Path } })
    $reveal.Add_Click({ if ($script:notice) { Invoke-WtPlanFile 'reveal' $script:notice.Path } })
    foreach ($x in $open, $reveal) { Set-WtStyle $x 'Plan.NoticeUndo'; $x.Visibility = 'Collapsed' }
    $noticeText = New-WtText '' 'Plan.NoticeText'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($noticeText, 'Polite')
    foreach ($x in $undo, $reveal, $open) { [Windows.Controls.DockPanel]::SetDock($x, 'Right') }   # 오른쪽부터 놓는다: 글 · 열기 · 폴더에서 보기
    foreach ($x in $undo, $reveal, $open, $noticeText) { [void]$line.Children.Add($x) }
    $notice.Child = $line
    $state = [Windows.Controls.ContentControl]::new(); $state.Focusable = $false; $state.Visibility = 'Collapsed'; $state.Margin = [Windows.Thickness]::new(24)
    $layers = [Windows.Controls.Grid]::new()
    foreach ($x in $body, $state, $notice) { [void]$layers.Children.Add($x) }
    $card = [Windows.Controls.Border]::new(); Set-WtStyle $card 'Panel.Surface'
    $card.Child = $layers
    [void]$grid.Children.Add($card)

    $side = New-WtPlanSide -On @{
        Issue = { param($Issue) Open-WtPlanIssue $Issue }
        Allow = { param($Issue) Set-WtPlanAllow @($Issue) }
        Convert = { param($Check) Convert-WtPlanCheck $Check }
        Again = { Invoke-WtPlanCheck }
        Go = { param($Id) Close-WtPlanCell; Hide-WtPlanSideOverlay; Show-WtPlanStep $Id }
        Act = { param($What, $Arg) Invoke-WtPlanAct $What $Arg }
        File = { param($What, $Path) Invoke-WtPlanFile $What $Path }
    }
    [Windows.Controls.Grid]::SetColumn($side, 1)
    [void]$grid.Children.Add($side)
    $grid.Add_IsVisibleChanged({ param($s, $e) if (-not $s.IsVisible) { try { Save-WtPlanHidden } catch { Show-WtError $_ '작업계획서 저장' } } else { Update-WtPlanDay; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{ Restore-WtPlanPlace }) } })

    $script:ui = @{ Root = $grid; Card = $card; Head = $head; Title = $title; StatusKey = $null; Status = $status; StatusIcon = $statusIcon; StatusText = $statusText; AddStep = $addStep; Docx = $docx; More = $more; StateButton = $null
        Doc = $doc; State = $state; Notice = $notice; NoticeText = $noticeText; NoticeUndo = $undo; NoticeOpen = $open; NoticeReveal = $reveal; Side = $side }
    if (-not $script:writeHandler) {
        $script:writeHandler = $true
        Register-WtDataWriteHandler {
            param($path, $state)
            if (-not $script:ui.Count -or $path -ine (Get-WtStorePath 'workplans')) { return }
            Update-WtPlanStatus
            if ($script:builtLast) {
                if ($state -eq 'failed') { Show-WtPlanNotice "파일은 저장했지만 계획서를 저장하지 못했습니다: $($script:builtLast.Name)" @{ Kind = 'file'; Path = $script:builtLast.Path } -Stay }
                if ($state -ne 'writing') { $script:builtLast = $null }
            }
        }
    }
    Update-WtPlanHead
    Update-WtPlanStatus
    Show-WtPlanState
    $grid
}

function Update-WtPlanView {
    $script:timers.Day.Start()
    if (-not $script:loaded) { if (-not $script:loadError) { Start-WtPlanLoad }; return }
    [void](Use-WtPlanDraft)
    if ($script:dirty) { [void](Save-WtPlanNow) }
    else {
        try {
            if ((Get-WtStoreStamp 'workplans') -cne $script:stamp) { Sync-WtPlanStore }
            $script:saveError = ''
            if ($script:dirty) { [void](Save-WtPlanNow) }   # 합치면서 남긴 글
        } catch { $script:saveError = $_.Exception.Message }
    }
    Update-WtPlanStatus
    Update-WtPlanDay
    Test-WtPlanBuilds -Again
    if (-not $script:saveError) { foreach ($id in @($script:held.Keys)) { [void](Save-WtPlanHeld $id) } }
}

function Update-WtPlanDay {
    $today = (Get-WtPlanToday).Date
    if (-not $script:loaded -or $script:shownDay -eq $today) { return }
    $script:shownDay = $today
    Update-WtPlanList
    if ($script:plan) { Update-WtPlanDocument $script:plan -Only @('date'); Add-WtPlanCheck -All; Invoke-WtPlanCheck }
}

function Invoke-WtPlanKey($Key, $Modifiers) {
    $edit = (Get-WtPlanDocument).Edit
    if ($Key -in 'F', 'H', 'F3', 'Escape') {
        $picked = if ($edit -and $edit.Box.SelectedText -and $edit.Box.SelectedText -notmatch '[\r\n{]') { $edit.Box.SelectedText } else { '' }
        if (Invoke-WtPlanFindKey $Key $Modifiers $picked $(if ($edit) { $edit.Cell.Key } else { Get-WtPlanFocusKey })) { return $true }
    }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::Control) { return $false }
    switch ($Key) {
        'Z' {
            if ($script:notice -and $script:notice.Kind -ceq 'delete' -and [object]::ReferenceEquals($script:plan, $script:notice.Plan)) { Undo-WtPlanNotice; return $true }
            return Invoke-WtPlanUndo $script:undo $script:redo
        }
        'Y' { return Invoke-WtPlanUndo $script:redo $script:undo }
        'S' { Save-WtPlanByUser; return $true }
        'N' { New-WtPlanItem; return $true }
    }
    $false
}

# ---- 항목 열기 · 끝내기
function Get-WtPlanPeek([string]$Key) {
    Get-WtReadValue "plan:peek:$Key" {
        $id = $Key.Substring('plan:'.Length)
        if ($script:loaded) { return Get-WtPlanShown (Get-WtPlanEntry $id) }
        $stamp = Get-WtStoreStamp 'workplans'
        if (-not $script:peek -or $script:peek.Stamp -cne $stamp) { $script:peek = @{ Stamp = $stamp; Items = @(Get-WtStoreItems -Name 'workplans') } }
        foreach ($item in $script:peek.Items) { if ($item.id -is [string] -and $item.id -ceq $id -and -not (Test-WtDeleted $item)) { return $item } }
    }
}
function Open-WtPlanArgs($OpenArgs) {
    Complete-WtPlanLoad
    Open-WtPlanItem ([string]$OpenArgs.Key).Substring('plan:'.Length)
}

function Test-WtPlanDateStuck {
    if (@($script:dateTexts.Keys | Where-Object { Get-WtPlanEntry $_ }).Count) { return $true }   # 없어진 계획서의 것은 묻지 않는다
    $session = if ($script:ui.Count) { (Get-WtPlanDocument).Edit }
    if (-not $session -or $session.Cell.Kind -ne 'date') { return $false }
    $read = ConvertFrom-WtWorkplanDateInput $session.Box.Text (Get-WtPlanToday)
    -not $read.Empty -and $null -eq $read.Date
}
function Confirm-WtPlanExit {
    Close-WtPlanCell
    foreach ($id in @($script:dateTexts.Keys)) {
        $entry = Get-WtPlanEntry $id
        if (-not $entry) { $script:dateTexts.Remove($id); continue }
        Open-WtPlanItem $id -Auto
        if ((Read-WtPlanDateChoice (Get-WtPlanTitle $script:plan) $script:dateTexts[$id]) -ne 'drop') { [void](Open-WtPlanCell 'date' -At 'all'); return $false }
        $script:dateTexts.Remove($id)
        (Get-WtPlanDocument).DateText = ''
        Update-WtPlanDocument $script:plan -Only @('date')
    }
    $true
}
function Read-WtPlanDateChoice([string]$Title, [string]$Text) {
    $dialog = New-WtModal '읽지 못한 작업 일자를 버리고 끝낼까요?'
    $line = New-WtText "「$Title」의 작업 일자에 쓴 「$Text」를 날짜로 읽지 못했습니다."; $line.TextWrapping = 'Wrap'
    [void](Add-WtChild $dialog.Body $line)
    $fix = New-WtButton '고치기' -Kind Primary; $fix.IsDefault = $true; $fix.IsCancel = $true
    $drop = New-WtButton '버리고 끝내기' -Kind Danger
    $dialog.Window.Tag = @{ Choice = 'fix'; Focus = $fix }
    $drop.Tag = $dialog.Window
    $drop.Add_Click({ param($s, $e) $s.Tag.Tag.Choice = 'drop'; $s.Tag.DialogResult = $true })
    foreach ($button in $fix, $drop) { [void](Add-WtChild $dialog.Buttons $button) }
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    [void]$dialog.Window.ShowDialog()
    [string]$dialog.Window.Tag.Choice
}

function Stop-WtPlan {
    foreach ($timer in $script:timers.Values) { $timer.Stop() }
    if ($script:making -and -not $script:making.Work) { while (Step-WtWorkplanDocxBuild $script:making.Build 1000) { }; Step-WtPlanDocx }
    if ($script:making -and $script:making.Work) { [void](Wait-WtWork $script:making.Work -Milliseconds 3000) }
    if ($script:ui.Count -and $script:dirty) { [void](Save-WtPlanNow) }
}

function New-WtPlanSettingRows {
    $folder = New-WtFolderSetting (Get-WtPlanOutFolder) '작업계획서 저장 폴더' { param($picked) Set-WtSetting 'workplan.outFolder' $picked }
    $bad = [Windows.Controls.TextBox]::new(); Set-WtStyle $bad 'Input'; $bad.Width = 160
    Set-WtResource $bad 'FontFamily' 'Font.Mono'
    $bad.Text = @(([string](Get-WtSetting 'workplan.badChars')).EnumerateRunes() | ForEach-Object { $_.ToString() }) -join ' '
    [Windows.Automation.AutomationProperties]::SetName($bad, '쓰지 않을 기호')
    $bad.Add_LostKeyboardFocus({ param($s, $e) Save-WtPlanBadChars $s })
    $bad.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Save-WtPlanBadChars $s; $e.Handled = $true } })
    @(
        @{ Group = '작업계획서'; Label = '저장 폴더'; Control = $folder; Note = 'docx를 이 폴더에 새 파일로 저장합니다.' }
        @{ Group = '작업계획서'; Label = '쓰지 않을 기호'; Control = $bad; Note = '문서에 이 기호가 있으면 확인 탭에서 알려 줍니다. 비우면 확인하지 않습니다.' }
    )
}
function Save-WtPlanBadChars($Box) {
    $chars = @($Box.Text.EnumerateRunes() | Where-Object { -not [Text.Rune]::IsWhiteSpace($_) } | ForEach-Object { $_.ToString() } | Select-Object -Unique)
    $Box.Text = $chars -join ' '
    $value = -join $chars
    if ($value -ceq [string](Get-WtSetting 'workplan.badChars')) { return }
    Set-WtSetting 'workplan.badChars' $value
    Add-WtPlanCheck '' -All   # 열려 있는 계획서의 확인도 새 기호로 다시 본다
}
Register-WtPart -Parent 'workflows' -Id 'workplan' -Title '작업계획서' -Icon 0xE8A5 -Order 10 `
    -NewList { New-WtPlanList } `
    -NewView { New-WtPlanView } `
    -Refresh { Update-WtPlanView } `
    -KeyPrefix 'plan:' `
    -OnOpen { param($OpenArgs) Open-WtPlanArgs $OpenArgs } `
    -ShortcutExists { param($Key) $null -ne (Get-WtPlanPeek $Key) } `
    -ShortcutTitle { param($Key) $item = Get-WtPlanPeek $Key; if ($item) { Get-WtPlanTitle $item } } `
    -PageKey { param($Key, $Modifiers) Invoke-WtPlanKey $Key $Modifiers } `
    -SavePending { Save-WtPlanAll } `
    -ConfirmExit @{ Pending = { Test-WtPlanDateStuck }; Confirm = { Confirm-WtPlanExit } } `
    -OnExit { Stop-WtPlan } `
    -SettingRows { New-WtPlanSettingRows } `
    -Help @('작업계획서를 문서 위에서 바로 고칩니다. 단계를 끼우거나 옮기면 번호와 참조가 따라 바뀝니다.', '틀린 날짜 · 끊긴 참조 · 빈칸을 오른쪽 확인에 모아 보입니다.', 'Ctrl+F · Ctrl+H로 계획서 안에서 찾고 바꿉니다. 자리표는 건드리지 않고, 모두 바꾸기는 한 번에 되돌립니다.', 'docx 만들기는 문서\작업계획서 폴더에 새 파일로 저장합니다. Word를 켜지 않고, 있는 파일을 덮어쓰지 않습니다.') `
    -Shortcuts @(
        @('Ctrl + N', '빈 계획서 만들기'), @('Ctrl + S', '저장'), @('Ctrl + Z / Ctrl + Y', '칸 밖에서 계획서 실행 취소 / 다시 실행'),
        @('Ctrl + F / Ctrl + H / F3', '계획서에서 찾기 / 바꾸기 / 다음 찾기'), @('Alt + C / Alt + R', '찾기 막대에서 대소문자 구분 / 정규식'), @('Enter / F2', '고른 칸 고치기'), @('Tab / Shift + Tab', '칸 안에서 다음 / 앞 칸'), @('Ctrl + Enter', '칸 닫기'), @('Esc', '칸을 열 때로 되돌리고 닫기'),
        @('@', '칸 안에서 단계 · 작업 일자 · 현장 빈칸 넣기'), @('Alt + 아래 / F4', '작업 일자 칸에서 달력 열기'), @('Alt + 위 / 아래', '고른 단계 옮기기'), @('Delete', '고른 단계 · 계획서 삭제')
    )

Export-ModuleMember -Function @()
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\Workplan.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanData.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanData' -ScriptBlock {
<#
.SYNOPSIS
    작업계획서의 저장 · 단계 번호 · 자리표 · 확인을 계산한다.

.DESCRIPTION
    저장소 workplans, schema 1. 계획서는 JSON과 같은 객체로 주고받는다.
    core의 Records · Storage를 먼저 불러온다. 오늘과 앱 시각은 호출자가 준다.
    New(-Author -Owner), Copy(-Plan), Save(-Store -Plan), Remove · Restore(-Store -Id)는
    공통 형식의 시각 글 yyyy-MM-ddTHH:mm:sszzz를 -At으로 받는다.
    Get-WtWorkplanStore는 Store · Items · Entries(Id · Item · State · Problem) · Error,
    Save-WtWorkplan과 Remove-WtWorkplan은 다음 저장에 쓸 핸들을 돌려준다.
    Save의 Plan은 읽은 원본을 복사해 바꾼 전체 객체 또는 새 계획서다.

    Add-WtWorkplanStep -Plan [-Index]: 0부터 세는 삽입 자리(기본은 맨 뒤).
    Move-WtWorkplanStep -Plan -Id -Index: 옮긴 뒤의 0부터 세는 자리.
    Remove-WtWorkplanStep -Plan -Id: 단계 id로 지운다. 세 함수는 Plan · Shifted · Refs를 돌려준다.
    Shifted와 Refs는 남은 단계와 참조 중 번호가 바뀐 수다. 번호가 사라진 참조는 확인에서 찾는다.
    참조를 편집하는 칸은 번호를 바꾸기 전에 닫는다.

    Test-WtWorkplanCommand -Line은 글 또는 { text, command } 줄을 받는다.
    ConvertTo-WtWorkplanEdit -Plan -Text 또는 -Lines: 편집 상태를 돌려준다.
    ConvertFrom-WtWorkplanEdit -Edit -Text: 글 칸은 문자열, 줄 목록은 배열로 돌려준다.
    Find-WtWorkplanIssues의 Check는 설계 표 이름, Level은 error · warning이다.
    Text는 저장한 줄 전체, Match는 그 안에서 걸린 글이다. 작업 일자 줄에는 사유를 담는다.
    -IsDayOff는 평일 날짜를 받아 참·거짓을 답하는 함수이고, -BadChars는 기호를 이은 글이다.
    Set-WtWorkplanAllowed -Plan -Issue: 허용할 확인 결과들을 받아 복사본에 적는다.
    Convert-WtWorkplanIssue -Plan -Issue: 확인 결과들을 받아 Plan · Changed를 돌려준다.
    Get-WtWorkplanFileName -Plan -Existing: 기존 파일 이름 목록을 받아 Name · N을 돌려준다.
    Stem은 번호 앞의 이름, After는 이미 쓴 가장 큰 번호다(Storage의 Start-WtOutputFile에 준다).

    화면이 쓰는 것: Find-WtWorkplanEditTokens(고치는 글의 자리표 자리) · ConvertTo-WtWorkplanEditOffset(저장한 글 자리 → 고치는 글 자리) ·
    Get-WtWorkplanEditMoves(열린 글의 번호를 새 순서로) · Move-WtWorkplanEditObjects(줄마다 든 명령 표시를 글을 따라 옮김) · Test-WtWorkplanConvert(한꺼번에 바꿀 것이 있는지) ·
    ConvertFrom-WtWorkplanDateInput(작업 일자 칸의 글) · Test-WtWorkplanDateWhole(더 이어 칠 수 없는 날짜 글인지) · Merge-WtWorkplan(두 곳에서 고친 것 합치기) · Get-WtWorkplanChecks · Get-WtWorkplanCounts ·
    Get-WtWorkplanReferences · Find-WtWorkplanText(찾기) · Set-WtWorkplanText(바꾸기). 저장 · 지우기 · 되살리기의 -Background는 화면이 기다리지 않는 쓰기(Storage)다.

.EXAMPLE
    $plan = New-WtWorkplan -Author '홍길동' -Owner '' -At '2026-11-29T09:00:00+09:00'
    Find-WtWorkplanIssues -Plan $plan -Today ([datetime]::new(2026, 11, 29))
#>
#Requires -Version 7.0

$ErrorActionPreference = 'Stop'

$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:phases = @('사전', '작업', '사후')
$script:fieldDefaults = [ordered]@{
    time = ''; target = ''; author = ''; owner = ''; vendor = ''; dept = '[   ]'; kind = ''; kindText = ''
    number = '[   ]'; version = 'v1.0'; reason = '[   ]'; impact = '[   ]'; prepare = '[   ]'
    criteria = '[   ]'; procedure = '[   ]'; notify = '[   ]'; deadline = '[   ]'
}
$script:weekdays = @('일', '월', '화', '수', '목', '금', '토')
$script:checkedSteps = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()   # 모양을 본 단계
$script:savedItems = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()   # 저장할 때 모양을 본 항목
$script:checkNames = @('작업 일자', '요일', '글로 적은 작업 일자', '지난 계획서 날짜', '다른 날짜',
    '단계 참조', '글로 적은 단계 번호', '빈칸', '쓰지 않는 기호')
$script:allowable = @('글로 적은 작업 일자', '지난 계획서 날짜', '다른 날짜', '글로 적은 단계 번호', '쓰지 않는 기호')

$script:findHead = @('title', 'author', 'owner', 'time', 'vendor', 'target', 'dept', 'kindText', 'number', 'version', 'reason', 'impact', 'prepare')
$script:maskedLines = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
$script:lineBreaks = [char[]]"`r`n"
$script:findTail = @('criteria', 'procedure', 'notify', 'deadline')

$script:stepId = [regex]::new('\A[a-z0-9]{4,12}\z')
$brace = '(?<!\$)(?!(?<=\{)\{[^{}]*\}\})\{'
$token = "${brace}(?:(?<dateToken>작업일8?|작업년|작업월일|요일)|단계:(?<stepId>[a-z0-9]{4,12})|(?<site>현장))\}"
$draft = "${brace}(?:(?<draftNumber>[0-9]+)단계|없는 단계:(?<draftId>[a-z0-9]{4,12}))\}"
$blank = '(?<blank>\[[^\S\r\n]+\])'
$weekday = ' ?(?<weekdaySuffix>\((?<weekday>[일월화수목금토])(?:요일)?\))'
$gap = '[^\S\r\n]*'
$literal = @(
    '(?<compact>(?<!\p{Nd})(?!(?<=[a-fA-F])[0-9]{8}[a-fA-F])(?<year>20[0-9]{2})(?<month>[0-9]{2})(?<day>[0-9]{2})(?!\p{Nd}))'
    '(?<separated>(?<!\p{Nd})(?:(?<year>20[0-9]{2})(?<separator>[-/])(?<month>[0-9]{1,2})\k<separator>(?<day>[0-9]{1,2})(?!\p{Nd})|(?<!\p{Nd}\.)(?<year>20[0-9]{2})\.(?<month>[0-9]{1,2})\.(?<day>[0-9]{1,2})(?!\p{Nd})(?!\.\p{Nd})))'
    "(?<koreanYear>(?<!\p{Nd})(?<year>[0-9]{4}|[0-9]{2})년$gap(?<month>[0-9]{1,2})월$gap(?<day>[0-9]{1,2})일)"
    "(?<koreanMonth>(?<!\p{Nd})(?<month>[0-9]{1,2})월$gap(?<day>[0-9]{1,2})일)"
    "(?<shortSlash>(?<![\p{Nd}/])(?<!\p{Nd}\.)(?<month>[0-9]{1,2})/(?<day>[0-9]{1,2})(?=$weekday))"
) -join '|'
$script:tokens = [regex]::new($token)
$script:pieces = [regex]::new("$token|$blank")
$script:stepTokens = [regex]::new("${brace}단계:([a-z0-9]{4,12})\}")
$script:editTokens = [regex]::new($draft)
$script:anyTokens = [regex]::new("$token|$draft")
$script:editPieces = [regex]::new("${brace}(?:(?<dateToken>작업일8?|작업년|작업월일|요일)|(?<site>현장)|(?<draftNumber>[0-9]+)단계|없는 단계:(?<draftId>[a-z0-9]{4,12}))\}|$blank")
$script:dateInput = [regex]::new('\A(?:(?<year>[0-9]{4})(?:(?<month>[0-9]{2})(?<day>[0-9]{2})|(?<sep>[-/.])(?<month>[0-9]{1,2})\k<sep>(?<day>[0-9]{1,2}))|(?<month>[0-9]{1,2})[-/.](?<day>[0-9]{1,2})|(?<month>[0-9]{2})(?<day>[0-9]{2}))\z')
$script:commandContent = [regex]::new('\S')
$script:hangul = [regex]::new('[\u1100-\u11FF\u3130-\u318F\uA960-\uA97F\uAC00-\uD7FF\uFFA0-\uFFDC]')
$script:scan = [regex]::new(
    "$token(?=$weekday)?|$draft|(?<literal>$literal)(?=$weekday)?|(?<!\p{Nd})(?<number>[0-9]{1,3})단계|$blank",
    [Text.RegularExpressions.RegexOptions]::Compiled)
$script:invalidFileChar = [regex]::new('[<>:"/\\|?*\x00-\x1F\s]')
$script:fileVersion = [regex]::new('\A([0-9]+)\.docx\z', [Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant')

# ---- 자료와 저장
function Assert-WtWorkplanStamp([string]$At) {
    $stamp = ConvertFrom-WtStamp $At
    if ($null -eq $stamp) { throw '앱 시각은 시간대를 포함한 공통 형식으로 주어야 합니다.' }
    $stamp
}

function New-WtWorkplan([string]$Author = '', [string]$Owner = '', [Parameter(Mandatory)][string]$At) {
    $null = Assert-WtWorkplanStamp $At
    $fields = [ordered]@{}
    foreach ($key in $script:fieldDefaults.Keys) { $fields[$key] = $script:fieldDefaults[$key] }
    $fields.author = $Author
    $fields.owner = $Owner
    [pscustomobject][ordered]@{
        id = New-WtId; created = $At; updated = $At; rev = 0; deleted = $null
        title = ''; date = $null; fields = [pscustomobject]$fields; steps = @()
        copiedFrom = $null; allowed = @(); builds = @()
    }
}

function Copy-WtWorkplan($Plan, [Parameter(Mandatory)][string]$At) {
    $null = Assert-WtWorkplanStamp $At
    $copy = Copy-WtItem $Plan
    $dates = [Collections.Generic.List[string]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($text in (@($Plan.date) + @($Plan.copiedFrom.dates))) {
        if ($text -and $seen.Add($text)) { $dates.Add($text) }
    }
    Set-WtField $copy 'copiedFrom' ([pscustomobject]@{ id = $Plan.id; dates = $dates.ToArray() })
    Set-WtField $copy 'id' (New-WtId)
    Set-WtField $copy 'created' $At
    Set-WtField $copy 'updated' $At
    Set-WtField $copy 'rev' 0
    Set-WtField $copy 'deleted' $null
    Set-WtField $copy 'date' $null
    Set-WtField $copy.fields 'number' '[   ]'
    Set-WtField $copy 'allowed' @()
    Set-WtField $copy 'builds' @()
    $copy
}

function Test-WtWorkplanTextValue($Value) { $null -eq $Value -or $Value -is [string] }

function Get-WtWorkplanProblem($Item) {
    if ($Item.id -isnot [string] -or [string]::IsNullOrWhiteSpace($Item.id)) { return 'id가 없습니다' }
    $problem = Get-WtRecordProblem $Item
    if ($problem) { return $problem }
    if ((Get-WtItemRevision $Item) -lt 0) { return 'rev는 0 이상 정수여야 합니다' }
    foreach ($name in 'created', 'updated') {
        $at = Get-WtField $Item $name
        if ($at -isnot [string] -or $null -eq (ConvertFrom-WtStamp $at)) { return "$name 시각을 읽지 못했습니다" }
    }
    if ($null -ne $Item.date -and ($Item.date -isnot [string] -or $null -eq (ConvertFrom-WtDateText $Item.date))) {
        return '작업 일자를 읽지 못했습니다'
    }
    if (-not (Test-WtWorkplanTextValue $Item.title) -or -not (Test-WtRecordObject $Item.fields)) { return '제목 또는 기본 칸 모양이 틀렸습니다' }
    foreach ($key in $script:fieldDefaults.Keys) {
        if (-not (Test-WtWorkplanTextValue $Item.fields.$key)) { return "기본 칸 '$key'에는 글을 넣어야 합니다" }
    }
    if ($Item.steps -isnot [array] -or $Item.allowed -isnot [array] -or $Item.builds -isnot [array]) { return '단계 · 괜찮음 · 만든 문서는 목록이어야 합니다' }

    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $known = $null
    foreach ($step in $Item.steps) {
        if ($null -ne $step -and $script:checkedSteps.TryGetValue($step, [ref]$known)) {
            if (-not $seen.Add($step.id)) { return '단계의 id 모양이 틀렸거나 겹칩니다' }
            continue
        }
        if ($null -eq $step -or $step -is [string] -or $step -is [ValueType] -or $step -is [array] -or
            $step.id -isnot [string] -or -not $script:stepId.IsMatch($step.id) -or -not $seen.Add($step.id)) {
            return '단계의 id 모양이 틀렸거나 겹칩니다'
        }
        $lines = $step.lines
        if ($step.phase -isnot [string] -or $lines -isnot [array]) { return '단계 구간 또는 줄 목록 모양이 틀렸습니다' }
        foreach ($key in 'time', 'title', 'who') {
            $value = $step.$key
            if ($null -ne $value -and $value -isnot [string]) { return "단계의 '$key' 칸에는 글을 넣어야 합니다" }
        }
        foreach ($line in $lines) {
            if ($null -eq $line -or $line -is [string] -or $line -is [ValueType] -or $line -is [array]) { return '단계 줄의 모양이 틀렸습니다' }
            $value = $line.text
            if ($null -ne $value -and $value -isnot [string]) { return '단계 줄의 모양이 틀렸습니다' }
            $value = $line.command
            if ($value -is [bool]) { continue }
            $hasCommand = if ($line -is [Collections.IDictionary]) { $line.Contains('command') } else { $null -ne $line.PSObject.Properties['command'] }
            if ($hasCommand) { return '줄의 명령 표시는 참 또는 거짓이어야 합니다' }
        }
        if ($step -is [Management.Automation.PSCustomObject]) { $script:checkedSteps.AddOrUpdate($step, $true) }
    }
    $source = $Item.copiedFrom
    if ($null -ne $source) {
        if (-not (Test-WtRecordObject $source) -or $source.id -isnot [string] -or -not $source.id -or $source.dates -isnot [array]) {
            return '복사한 계획서 정보의 모양이 틀렸습니다'
        }
        foreach ($text in $source.dates) {
            if ($text -isnot [string] -or $null -eq (ConvertFrom-WtDateText $text)) { return '복사한 계획서 날짜를 읽지 못했습니다' }
        }
    }
    foreach ($allowed in $Item.allowed) {
        if (-not (Test-WtRecordObject $allowed) -or $allowed.check -isnot [string] -or
            -not (Test-WtWorkplanTextValue $allowed.step) -or $allowed.field -isnot [string] -or
            $allowed.text -isnot [string] -or $allowed.match -isnot [string]) { return '괜찮음 기록의 모양이 틀렸습니다' }
    }
    foreach ($build in $Item.builds) {
        if (-not (Test-WtRecordObject $build) -or $build.path -isnot [string] -or
            $build.at -isnot [string] -or $null -eq (ConvertFrom-WtStamp $build.at) -or
            $null -eq (ConvertFrom-WtWhole $build.n 1 ([long]::MaxValue))) { return '만든 문서 기록의 모양이 틀렸습니다' }
    }
    ''
}

function Read-WtWorkplanItem($Item) {
    $entry = [pscustomobject]@{ Id = ''; Item = $Item; State = 'broken'; Problem = '항목 모양이 틀렸습니다' }
    if (-not (Test-WtRecordObject $Item)) { return $entry }
    if ($Item.id -is [string]) { $entry.Id = $Item.id }
    if (Test-WtDeleted $Item) { $entry.State = 'deleted'; $entry.Problem = ''; return $entry }

    $kind = $Item.fields.kind
    if ($kind -is [string] -and $kind -cnotin '', '정기', '긴급', '기타') {
        $entry.State = 'readonly'; $entry.Problem = "새 버전의 작업 구분입니다: '$kind'"; return $entry
    }
    if ($Item.steps -is [array]) {
        foreach ($step in $Item.steps) {
            if ($step.phase -is [string] -and $step.phase -cnotin $script:phases) {
                $entry.State = 'readonly'; $entry.Problem = "새 버전의 단계 구간입니다: '$($step.phase)'"; return $entry
            }
        }
    }
    $entry.Problem = Get-WtWorkplanProblem $Item
    if (-not $entry.Problem) { $entry.State = 'ok' }
    $entry
}

function Get-WtWorkplanStore {
    $store = Open-WtStore -Name 'workplans' -Schema 1
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $entries = @(foreach ($item in $store.Items) {
        $entry = Read-WtWorkplanItem $item
        if ($entry.Id -and -not $seen.Add($entry.Id) -and $entry.State -ne 'deleted') {
            $entry.State = 'broken'
            $entry.Problem = "id가 앞 항목과 겹칩니다: '$($entry.Id)'"
        }
        $entry
    })
    [pscustomobject]@{ Store = $store; Items = $store.Items; Entries = $entries; Error = $store.Error }
}

function Get-WtWorkplanStoreIndex($Store, [string]$Id) {
    if ($Store.Name -cne 'workplans' -or $Store.Schema -ne 1) { throw '작업계획서 저장소 핸들이 아닙니다.' }
    if ($Store.State -notin 'ok', 'missing') { throw "workplans.json은 읽지 못해서 저장하지 않습니다. ($($Store.Error))" }
    if ([string]::IsNullOrWhiteSpace($Id)) { throw '계획서 id가 없습니다.' }
    for ($i = 0; $i -lt $Store.Items.Count; $i++) {
        $item = $Store.Items[$i]
        if ((Test-WtRecordObject $item) -and $item.id -is [string] -and [string]::Equals($item.id, $Id, [StringComparison]::Ordinal)) { return $i }
    }
    -1
}

function Save-WtWorkplan($Store, $Plan, [Parameter(Mandatory)][string]$At, [switch]$Background, [switch]$Owned) {
    $now = Assert-WtWorkplanStamp $At
    $index = Get-WtWorkplanStoreIndex $Store $Plan.id
    $items = $Store.Items.Clone()
    $copy = if ($Owned) { $Plan.PSObject.Copy() } else { Copy-WtItem $Plan }
    if ($index -ge 0) {
        $seen = $null
        $old = if ($null -ne $items[$index] -and $script:savedItems.TryGetValue($items[$index], [ref]$seen)) { [pscustomobject]@{ State = 'ok'; Item = $items[$index] } } else { Read-WtWorkplanItem $items[$index] }
        if ($old.State -ne 'ok') { throw '읽기 전용 · 깨진 · 지운 계획서는 저장할 수 없습니다.' }
        Set-WtField $copy 'created' $old.Item.created
        Set-WtField $copy 'rev' (Get-WtItemRevision $old.Item)
        Set-WtItemEdited $copy $At
        $items[$index] = $copy
    } else {
        Set-WtField $copy 'rev' 0
        Set-WtField $copy 'updated' $At
        $items += , $copy
    }
    $entry = Read-WtWorkplanItem $copy
    if ($entry.State -ne 'ok') { throw "저장할 계획서를 확인하세요. $($entry.Problem)" }
    $script:savedItems.AddOrUpdate($copy, $true)
    Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems $items -Now $now) -Background:$Background
}

function Remove-WtWorkplan($Store, [string]$Id, [Parameter(Mandatory)][string]$At, [switch]$Background) {
    $now = Assert-WtWorkplanStamp $At
    $index = Get-WtWorkplanStoreIndex $Store $Id
    if ($index -lt 0) { throw '지울 계획서가 없습니다.' }
    $items = $Store.Items.Clone()
    $entry = Read-WtWorkplanItem $items[$index]
    if ($entry.State -ne 'ok') { throw '읽기 전용 · 깨진 · 지운 계획서는 지울 수 없습니다.' }
    $copy = Copy-WtItem $entry.Item
    $reason = Set-WtRecordDeleted $copy $true $At
    if ($reason) { throw $reason }
    $items[$index] = $copy
    Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems $items -Now $now) -Background:$Background
}

function Restore-WtWorkplan($Store, [string]$Id, [Parameter(Mandatory)][string]$At, [switch]$Background) {
    $now = Assert-WtWorkplanStamp $At
    $index = Get-WtWorkplanStoreIndex $Store $Id
    if ($index -lt 0 -or -not (Test-WtDeleted $Store.Items[$index])) { throw '되살릴 계획서가 없습니다.' }
    $items = $Store.Items.Clone()
    $copy = Copy-WtItem $items[$index]
    $reason = Set-WtRecordDeleted $copy $false $At
    if ($reason) { throw $reason }
    $entry = Read-WtWorkplanItem $copy
    if ($entry.State -ne 'ok') { throw "되살릴 수 없는 계획서입니다. $($entry.Problem)" }
    $items[$index] = $copy
    Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems $items -Now $now) -Background:$Background
}

function Get-WtWorkplanGroup($Plan, [Parameter(Mandatory)][datetime]$Today) {
    $date = ConvertFrom-WtDateText $Plan.date
    if ($null -ne $date -and $date -lt $Today.Date -and $Plan.builds.Count -gt 0) { 'past' } else { 'upcoming' }
}

# ---- 단계와 자리표
function Get-WtWorkplanNumbers($Plan) {
    $numbers = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    for ($i = 0; $i -lt $Plan.steps.Count; $i++) { $numbers.Add($Plan.steps[$i].id, $i + 1) }
    $numbers
}

function Get-WtWorkplanStepIndex($Plan, [string]$Id) {
    for ($i = 0; $i -lt $Plan.steps.Count; $i++) {
        if ($Plan.steps[$i].id -ceq $Id) { return $i }
    }
    -1
}

function Get-WtWorkplanLines($Plan, [string]$Scope = '*') {
    $cover = $Scope -ceq '*' -or $Scope -ceq ''
    $text = [string]$Plan.title
    if ($cover -and $text.Length) {
        $lines = $text.Split("`n")
        for ($i = 0; $i -lt $lines.Length; $i++) { @{ Step = $null; Field = 'title'; Line = $i; Text = $lines[$i] } }
    }
    if ($cover) {
        foreach ($field in $script:fieldDefaults.Keys) {
            $text = [string]$Plan.fields.$field
            if (-not $text.Length -or ($field -ceq 'kindText' -and [string]$Plan.fields.kind -cne '기타')) { continue }   # 기타가 아니면 기타 내용은 문서에 나오지 않는다
            $lines = $text.Split("`n")
            for ($i = 0; $i -lt $lines.Length; $i++) { @{ Step = $null; Field = $field; Line = $i; Text = $lines[$i] } }
        }
    }
    if ($Scope -ceq '') { return }
    foreach ($step in $Plan.steps) {
        if ($Scope -cne '*' -and $step.id -cne $Scope) { continue }
        foreach ($field in 'time', 'title', 'lines', 'who') {
            if ($field -eq 'lines') {
                for ($i = 0; $i -lt $step.lines.Count; $i++) {
                    @{ Step = $step.id; Field = $field; Line = $i; Text = [string]$step.lines[$i].text }
                }
                continue
            }
            $text = [string]$step.$field
            if (-not $text.Length) { continue }
            $lines = $text.Split("`n")
            for ($i = 0; $i -lt $lines.Length; $i++) { @{ Step = $step.id; Field = $field; Line = $i; Text = $lines[$i] } }
        }
    }
}

function Get-WtWorkplanStepResult($Before, $After) {
    $old = Get-WtWorkplanNumbers $Before
    $new = Get-WtWorkplanNumbers $After
    $shifted = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($id in $new.Keys) {
        if ($old.ContainsKey($id) -and $old[$id] -ne $new[$id]) { [void]$shifted.Add($id) }
    }
    $refs = 0
    if ($shifted.Count) {
        foreach ($row in (Get-WtWorkplanLines $After)) {
            if (($null -eq $row.Step -and $row.Field -eq 'title') -or $row.Field -eq 'who') { continue }
            foreach ($match in $script:stepTokens.Matches($row.Text)) {
                if ($shifted.Contains($match.Groups[1].Value)) { $refs++ }
            }
        }
    }
    [pscustomobject]@{ Plan = $After; Shifted = $shifted.Count; Refs = $refs }
}

function Add-WtWorkplanStep($Plan, [int]$Index = $Plan.steps.Count) {
    $count = $Plan.steps.Count
    if ($Index -lt 0 -or $Index -gt $count) { throw '단계를 넣을 자리가 범위 밖입니다.' }
    $copy = Copy-WtItem $Plan
    $numbers = Get-WtWorkplanNumbers $Plan
    do { $id = (New-WtId).Substring(0, 6) } while ($numbers.ContainsKey($id))
    $phase = if ($count -eq 0) { '작업' } else { $Plan.steps[[Math]::Max(0, $Index - 1)].phase }
    $who = if ($Index -gt 0) { [string]$Plan.steps[$Index - 1].who } else { '' }
    $steps = [Collections.Generic.List[object]]::new([object[]]$copy.steps)
    $steps.Insert($Index, [pscustomobject][ordered]@{ id = $id; phase = $phase; time = ''; title = ''; lines = @(); who = $who })
    $copy.steps = $steps.ToArray()
    Get-WtWorkplanStepResult $Plan $copy
}

function Move-WtWorkplanStep($Plan, [string]$Id, [Parameter(Mandatory)][int]$Index) {
    $from = Get-WtWorkplanStepIndex $Plan $Id
    if ($from -lt 0 -or $Index -lt 0 -or $Index -ge $Plan.steps.Count) { throw '옮길 단계 또는 옮길 자리가 없습니다.' }
    $copy = Copy-WtItem $Plan
    $steps = [Collections.Generic.List[object]]::new([object[]]$copy.steps)
    $step = $steps[$from]
    $steps.RemoveAt($from)
    $steps.Insert($Index, $step)
    $copy.steps = $steps.ToArray()
    Get-WtWorkplanStepResult $Plan $copy
}

function Remove-WtWorkplanStep($Plan, [string]$Id) {
    $index = Get-WtWorkplanStepIndex $Plan $Id
    if ($index -lt 0) { throw '지울 단계가 없습니다.' }
    $copy = Copy-WtItem $Plan
    $steps = [Collections.Generic.List[object]]::new([object[]]$copy.steps)
    $steps.RemoveAt($index)
    $copy.steps = $steps.ToArray()
    Get-WtWorkplanStepResult $Plan $copy
}

function Split-WtWorkplanText([string]$Text, $Plan, $Numbers) {
    $found = $script:pieces.Matches($Text)
    if (-not $found.Count) {
        if ($Text.Length) { [pscustomobject]@{ Kind = 'text'; Text = $Text; Raw = $Text } }
        return
    }
    if ($null -eq $Numbers) { $Numbers = Get-WtWorkplanNumbers $Plan }   # 여러 줄을 나눌 때는 한 번 만든 것을 받는다
    $date = ConvertFrom-WtDateText $Plan.date
    $at = 0
    foreach ($match in $found) {
        if ($match.Index -gt $at) {
            $plain = $Text.Substring($at, $match.Index - $at)
            [pscustomobject]@{ Kind = 'text'; Text = $plain; Raw = $plain }
        }
        $raw = $match.Value
        $kind, $visible = if ($match.Groups['blank'].Success) { 'blank', $raw }
        elseif ($match.Groups['site'].Success) { 'site', '[      ]' }
        elseif ($match.Groups['stepId'].Success) {
            $id = $match.Groups['stepId'].Value
            if ($Numbers.ContainsKey($id)) { 'step', "$($Numbers[$id])단계" } else { 'missing', '[없는 단계]' }
        } elseif ($null -eq $date) { 'missing', '[작업 일자]' }
        else {
            'date'
            switch ($match.Groups['dateToken'].Value) {
                '작업일' { $date.ToString('yyyy-MM-dd', $script:inv) }
                '작업일8' { $date.ToString('yyyyMMdd', $script:inv) }
                '작업년' { $date.ToString('yyyy', $script:inv) }
                '작업월일' { $date.ToString('M월 d일', $script:inv) }
                '요일' { $script:weekdays[[int]$date.DayOfWeek] }
            }
        }
        [pscustomobject]@{ Kind = $kind; Text = $visible; Raw = $raw }
        $at = $match.Index + $match.Length
    }
    if ($at -lt $Text.Length) {
        $plain = $Text.Substring($at)
        [pscustomobject]@{ Kind = 'text'; Text = $plain; Raw = $plain }
    }
}

function Test-WtWorkplanCommand($Line) {
    if ($Line.command -is [bool]) { return $Line.command }
    $text = if ($Line -is [string]) { $Line } else { [string]$Line.text }
    $rest = $script:pieces.Replace($text, ' ')
    $script:commandContent.IsMatch($rest) -and -not $script:hangul.IsMatch($rest)
}

function Remove-WtWorkplanRedundantCommand($Line) {
    if ($Line.command -is [bool] -and $Line.command -eq (Test-WtWorkplanCommand ([string]$Line.text))) {
        $Line.PSObject.Properties.Remove('command')
    }
}

# ---- 편집 칸
function ConvertTo-WtWorkplanEdit {
    [CmdletBinding(DefaultParameterSetName = 'Text')]
    param(
        [Parameter(Position = 0)]$Plan,
        [Parameter(ParameterSetName = 'Text', Position = 1)][string]$Text,
        [Parameter(Mandatory, ParameterSetName = 'Lines')][AllowEmptyCollection()][object[]]$Lines
    )
    $isLines = $PSCmdlet.ParameterSetName -eq 'Lines'
    $original = @()
    if ($isLines) {
        $original = @(Copy-WtItem $Lines)
        $Text = @(foreach ($line in $original) { [string]$line.text }) -join "`n"
    }
    $numbers = Get-WtWorkplanNumbers $Plan
    $visible = $script:stepTokens.Replace($Text, {
        param($match)
        $id = $match.Groups[1].Value
        if ($numbers.ContainsKey($id)) { "{$($numbers[$id])단계}" } else { "{없는 단계:$id}" }
    })
    $ids = @(foreach ($step in $Plan.steps) { $step.id })
    [pscustomobject]@{ Text = $visible; Ids = $ids; Lines = $original; IsLines = $isLines }
}

function ConvertFrom-WtWorkplanEdit($Edit, [string]$Text, [object[]]$Objects) {
    $Text = $Text.Replace("`r`n", "`n").Replace("`r", "`n")   # WPF 입력 칸은 줄을 CR LF로 나눈다
    $saved = $script:editTokens.Replace($Text, {
        param($match)
        if ($match.Groups['draftId'].Success) { return "{단계:$($match.Groups['draftId'].Value)}" }
        $number = 0
        if ([int]::TryParse($match.Groups['draftNumber'].Value, [ref]$number) -and $number -gt 0 -and $number -le $Edit.Ids.Count) {
            return "{단계:$($Edit.Ids[$number - 1])}"
        }
        $match.Value
    })
    if (-not $Edit.IsLines) { return $saved }
    if (-not $saved.Length -and ($Edit.Text.Length -or -not $Edit.Lines.Count)) { return , @() }   # 다 지웠거나 처음부터 없음

    $byText = [Collections.Generic.Dictionary[string, Collections.Generic.Queue[object]]]::new([StringComparer]::Ordinal)
    foreach ($source in $Edit.Lines) {
        if ($Objects -and $Objects.Contains($source)) { continue }   # 이미 다른 줄이 이어받았다
        $key = [string]$source.text
        if (-not $byText.ContainsKey($key)) { $byText.Add($key, [Collections.Generic.Queue[object]]::new()) }
        $byText[$key].Enqueue($source)
    }
    $row = -1
    $result = @(foreach ($textLine in $saved.Split("`n")) {
        $row++
        $source = if ($Objects -and $row -lt $Objects.Count -and $null -ne $Objects[$row]) { $Objects[$row] }
        elseif ($byText.ContainsKey($textLine) -and $byText[$textLine].Count) { $byText[$textLine].Dequeue() }
        $names = if ($null -ne $source) { @($source.PSObject.Properties.Name) }
        if (-not $names -or ($names.Count -eq 1 -and $names[0] -ceq 'text')) { [pscustomobject]@{ text = $textLine }; continue }
        $line = Copy-WtItem $source
        if ([string]$line.text -cne $textLine) { Set-WtField $line 'text' $textLine }
        Remove-WtWorkplanRedundantCommand $line
        $line
    })
    , $result
}

<#
줄 목록 칸의 글이 바뀌었다: 줄마다 든 저장한 줄(Objects)을 글을 따라 옮긴다. 줄은 고쳐도 그 줄의 것이고, 새 줄은 $null이다.
  Offset · Removed · Added: 바뀐 자리(앞 글에서의 시작, 지운 글자 수, 넣은 글자 수). 줄 나눔은 LF로 센다(CR LF도 됨)
#>
function Move-WtWorkplanEditObjects([object[]]$Objects, [string]$Before, [string]$After, [int]$Offset, [int]$Removed, [int]$Added) {
    $cut = $Before.Substring($Offset, $Removed); $put = $After.Substring($Offset, $Added)
    $first = $Before.Substring(0, $Offset).Split("`n").Length - 1
    $gone = $cut.Split("`n").Length - 1; $new = $put.Split("`n").Length - 1
    $one = { param($i) if ($i -lt $Objects.Count) { $Objects[$i] } }
    $atStart = $Offset -eq 0 -or $Before[$Offset - 1] -eq "`n"
    $end = $Offset + $Removed
    $atEnd = $end -ge $Before.Length -or $Before[$end] -eq "`r" -or $Before[$end] -eq "`n"
    $next = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $first; $i++) { $next.Add((& $one $i)) }
    if (-not $new) {
        $next.Add($(if ($atStart -and -not $atEnd) { & $one ($first + $gone) } else { & $one $first }))
    } else {
        $next.Add($(if (-not $atStart) { & $one $first }))
        for ($i = 1; $i -lt $new; $i++) { $next.Add($null) }
        $next.Add($(if (-not $atEnd -and ($atStart -or $gone)) { & $one ($first + $gone) }))
    }
    for ($i = $first + $gone + 1; $i -lt $Objects.Count; $i++) { $next.Add($Objects[$i]) }
    , $next.ToArray()
}

function Get-WtWorkplanEditMoves($Edit, [string]$Text, $Plan) {
    $numbers = Get-WtWorkplanNumbers $Plan
    foreach ($match in $script:editTokens.Matches($Text)) {
        $id = if ($match.Groups['draftId'].Success) { $match.Groups['draftId'].Value } else {
            $number = 0
            if ([int]::TryParse($match.Groups['draftNumber'].Value, [ref]$number) -and $number -gt 0 -and $number -le $Edit.Ids.Count) { $Edit.Ids[$number - 1] }
        }
        if (-not $id) { continue }   # 없는 번호는 글 그대로 둔다
        $want = if ($numbers.ContainsKey($id)) { "{$($numbers[$id])단계}" } else { "{없는 단계:$id}" }
        if ($want -cne $match.Value) { [pscustomobject]@{ Start = $match.Index; Length = $match.Length; Text = $want } }
    }
}

function Find-WtWorkplanEditTokens($Edit, [string]$Text) {
    foreach ($match in $script:editPieces.Matches($Text)) {
        $groups = $match.Groups
        $number = 0
        $kind = if ($groups['blank'].Success) { 'blank' } elseif ($groups['site'].Success) { 'site' }
        elseif ($groups['dateToken'].Success) { 'date' }
        elseif ($groups['draftNumber'].Success -and [int]::TryParse($groups['draftNumber'].Value, [ref]$number) -and $number -gt 0 -and $number -le $Edit.Ids.Count) { 'step' }
        else { 'missing' }
        [pscustomobject]@{ Kind = $kind; Start = $match.Index; Length = $match.Length }
    }
}

function ConvertTo-WtWorkplanEditOffset([string]$Text, [int]$Offset, $Numbers, [switch]$After) {
    $shift = 0
    foreach ($match in $script:stepTokens.Matches($Text)) {
        if ($match.Index -ge $Offset) { break }
        $id = $match.Groups[1].Value
        $visible = if ($Numbers.ContainsKey($id)) { "{$($Numbers[$id])단계}".Length } else { "{없는 단계:$id}".Length }
        if ($match.Index + $match.Length -gt $Offset) { return $match.Index + $shift + $(if ($After) { $visible } else { 0 }) }
        $shift += $visible - $match.Length
    }
    [Math]::Max(0, [Math]::Min($Offset, $Text.Length)) + $shift
}

function ConvertFrom-WtWorkplanDateInput([string]$Text, [Parameter(Mandatory)][datetime]$Today) {
    $clean = $Text.Trim()
    $result = [pscustomobject]@{ Empty = -not $clean.Length; Date = $null; Shaped = $false }   # Shaped: 꼴은 날짜다(없는 날이면 Date가 없다)
    $match = $script:dateInput.Match($clean)
    if (-not $match.Success) { return $result }
    $result.Shaped = $true
    $on = { param($year) ConvertFrom-WtDateText ('{0:0000}-{1:00}-{2:00}' -f $year, [int]$match.Groups['month'].Value, [int]$match.Groups['day'].Value) }
    if ($match.Groups['year'].Success) { $result.Date = & $on ([int]$match.Groups['year'].Value); return $result }
    $result.Date = & $on $Today.Year
    if ($null -eq $result.Date -or $result.Date -lt $Today.Date) {
        $next = & $on ($Today.Year + 1)
        if ($null -ne $next -and ($next - $Today.Date).Days -le 90) { $result.Date = $next }
    }
    $result
}

function Test-WtWorkplanDateWhole([string]$Text, [Parameter(Mandatory)][datetime]$Today) {
    $clean = $Text.Trim()
    if ($null -eq (ConvertFrom-WtWorkplanDateInput $clean $Today).Date) { return $false }
    foreach ($digit in 0..9) { if ($null -ne (ConvertFrom-WtWorkplanDateInput "$clean$digit" $Today).Date) { return $false } }
    $true
}

# ---- 합치기
function Test-WtWorkplanEqual($A, $B, [int]$Depth = 0) {
    if ([object]::ReferenceEquals($A, $B)) { return $true }
    if ($null -eq $A -or $null -eq $B) { return $false }
    if ($A -is [string] -and $B -is [string]) { return $A -ceq $B }
    if ($A -is [bool] -or $B -is [bool]) { return $A -is [bool] -and $B -is [bool] -and $A -eq $B }
    $numA = ($A.GetType().IsPrimitive -and $A -isnot [char]) -or $A -is [decimal]
    $numB = ($B.GetType().IsPrimitive -and $B -isnot [char]) -or $B -is [decimal]
    if ($numA -and $numB) { return $A -eq $B }
    $scalarA = $A -is [string] -or $A -is [char] -or $numA
    $scalarB = $B -is [string] -or $B -is [char] -or $numB
    if ($scalarA -and $scalarB) { return $A.Equals($B) }
    if ($Depth -le 20) {
        if ($A -is [Collections.IList] -and $B -is [Collections.IList]) {
            if ($A.Count -ne $B.Count) { return $false }
            for ($i = 0; $i -lt $A.Count; $i++) {
                if (-not (Test-WtWorkplanEqual $A[$i] $B[$i] ($Depth + 1))) { return $false }
            }
            return $true
        }
        $dictA = $A -is [Collections.IDictionary]
        $dictB = $B -is [Collections.IDictionary]
        $objectA = $dictA -or $A.PSObject.BaseObject -is [Management.Automation.PSCustomObject]
        $objectB = $dictB -or $B.PSObject.BaseObject -is [Management.Automation.PSCustomObject]
        if ($objectA -and $objectB) {
            $fields = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
            if ($dictB) { foreach ($key in $B.psbase.Keys) { $fields[[string]$key] = $B[$key] } }
            else { foreach ($p in $B.PSObject.Properties) { $fields[$p.Name] = $p.Value } }
            $count = 0
            if ($dictA) { $members = $A.psbase.Keys } else { $members = $A.PSObject.Properties }
            foreach ($member in $members) {
                if ($dictA) { $name = [string]$member; $value = $A[$member] }
                else { $name = $member.Name; $value = $member.Value }
                $other = $null
                if (-not $fields.TryGetValue($name, [ref]$other) -or -not (Test-WtWorkplanEqual $value $other ($Depth + 1))) { return $false }
                $count++
            }
            return $count -eq $fields.Count
        }
        if (($scalarA -or $objectA -or $A -is [Collections.IList]) -and ($scalarB -or $objectB -or $B -is [Collections.IList])) { return $false }
    }
    $left = ConvertTo-Json -InputObject $A -Depth 20 -Compress
    $right = ConvertTo-Json -InputObject $B -Depth 20 -Compress
    return $left -ceq $right
}

<#
같은 계획서를 두 곳에서 고쳤을 때 칸마다 합친다. Base = 둘이 같이 읽은 것, Mine = 내가 고친 것, Theirs = 지금 파일의 것.
한쪽만 고친 칸은 고친 쪽, 둘 다 다르게 고친 칸은 내 것이다(Conflicts에 자리를 적는다). 단계는 id로 잇는다:
한쪽이 지운 단계를 다른 쪽이 고쳤으면 남긴다. 순서는 나만 바꾼 것이 아니면 파일의 순서에 내 새 단계를 끼운다.
만든 파일(builds) · 괜찮음(allowed)은 양쪽이 더한 것을 모두 남기고 한쪽이 뺀 것은 뺀다(부딪침 없음).
Plan · Changed(내 것과 달라졌는지) · Conflicts(@{ Step; Field } 목록)를 돌려준다. 받은 것은 고치지 않는다.
#>
function Merge-WtWorkplan($Base, $Mine, $Theirs) {
    $conflicts = [Collections.Generic.List[object]]::new()
    $pick = {
        param($base, $mine, $theirs, $step, $field)
        if (Test-WtWorkplanEqual $mine $base) { return @{ Value = $theirs } }
        if (-not (Test-WtWorkplanEqual $theirs $base) -and -not (Test-WtWorkplanEqual $theirs $mine)) { $conflicts.Add([pscustomobject]@{ Step = $step; Field = $field }) }
        @{ Value = $mine }
    }
    $mergeFields = {
        param($base, $mine, $theirs, $step, [string[]]$skip)
        $copy = Copy-WtItem $theirs
        $names = [Collections.Generic.List[string]]::new()
        foreach ($source in $mine, $theirs) { foreach ($p in $source.PSObject.Properties) { if ($p.Name -cnotin $skip -and -not $names.Contains($p.Name)) { $names.Add($p.Name) } } }
        foreach ($name in $names) {
            $value = (& $pick (Get-WtField $base $name) (Get-WtField $mine $name) (Get-WtField $theirs $name) $step $name).Value
            if ($null -eq $value -and $null -eq $mine.PSObject.Properties[$name] -and $null -ne $theirs.PSObject.Properties[$name]) { $copy.PSObject.Properties.Remove($name); continue }
            if ($value -is [Collections.IList]) { $value = @(Copy-WtItem $value) } elseif (Test-WtRecordObject $value) { $value = Copy-WtItem $value }
            Set-WtField $copy $name $value
        }
        $copy
    }
    $plan = & $mergeFields $Base $Mine $Theirs $null @('id', 'created', 'updated', 'rev', 'deleted', 'fields', 'steps', 'builds', 'allowed')
    foreach ($name in 'builds', 'allowed') {
        $key = { param($one) if ($name -ceq 'builds') { "$($one.n)|$($one.path)" } else { "$($one.check)|$($one.step)|$($one.field)|$($one.text)|$($one.match)" } }
        $sets = foreach ($source in $Base, $Mine, $Theirs) { $set = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal); foreach ($one in $source.$name) { [void]$set.Add((& $key $one)) }; , $set }
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        Set-WtField $plan $name @(foreach ($one in @($Theirs.$name) + @($Mine.$name)) {
                if ($null -eq $one) { continue }
                $id = & $key $one
                $both = $sets[1].Contains($id) -and $sets[2].Contains($id)
                if (($both -or -not $sets[0].Contains($id)) -and $seen.Add($id)) { Copy-WtItem $one }
            })
    }
    $plan.fields = & $mergeFields $Base.fields $Mine.fields $Theirs.fields $null @()

    $index = {
        param($list)
        $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($step in $list) { $byId[$step.id] = $step }
        , $byId
    }
    $b = & $index $Base.steps; $m = & $index $Mine.steps; $t = & $index $Theirs.steps
    $baseOrder = @($Base.steps | ForEach-Object id); $mineOrder = @($Mine.steps | ForEach-Object id); $theirOrder = @($Theirs.steps | ForEach-Object id)
    $kept = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($id in @($theirOrder) + @($mineOrder)) {
        if ($kept.ContainsKey($id)) { continue }
        if ($m.ContainsKey($id) -and $t.ContainsKey($id)) {
            $from = if ($b.ContainsKey($id)) { $b[$id] } else { $t[$id] }
            $kept[$id] = & $mergeFields $from $m[$id] $t[$id] $id @('id')
            continue
        }
        $one = if ($m.ContainsKey($id)) { $m[$id] } else { $t[$id] }
        if (-not $b.ContainsKey($id)) { $kept[$id] = Copy-WtItem $one; continue }        # 한쪽이 새로 넣은 단계
        if (Test-WtWorkplanEqual $one $b[$id]) { continue }                          # 다른 쪽이 지웠고 이쪽은 고치지 않았다
        $kept[$id] = Copy-WtItem $one
        $conflicts.Add([pscustomobject]@{ Step = $id; Field = '' })
    }
    $moved = { param($from, $to) ((@($from | Where-Object { $_ -cin $to }) -join ' ') -cne (@($to | Where-Object { $_ -cin $from }) -join ' ')) }
    $mineMoved = & $moved $baseOrder $mineOrder; $theirsMoved = & $moved $baseOrder $theirOrder
    $first, $second = if ($mineMoved) { $mineOrder, $theirOrder } else { $theirOrder, $mineOrder }
    if ($mineMoved -and $theirsMoved -and (& $moved $theirOrder $mineOrder)) { $conflicts.Add([pscustomobject]@{ Step = $null; Field = 'steps' }) }
    $order = [Collections.Generic.List[string]]::new()
    foreach ($id in $first) { if ($kept.ContainsKey($id)) { $order.Add($id) } }
    for ($i = 0; $i -lt $second.Count; $i++) {
        $id = $second[$i]
        if (-not $kept.ContainsKey($id) -or $order.Contains($id)) { continue }
        $at = 0
        for ($k = $i - 1; $k -ge 0; $k--) { $found = $order.IndexOf($second[$k]); if ($found -ge 0) { $at = $found + 1; break } }
        $order.Insert($at, $id)
    }
    $plan.steps = @(foreach ($id in $order) { $kept[$id] })
    [pscustomobject]@{ Plan = $plan; Changed = -not (Test-WtWorkplanEqual $plan $Mine); Conflicts = $conflicts.ToArray() }
}

# ---- 확인
function Get-WtWorkplanAllowedKeys($Plan) {
    $keys = [Collections.Generic.HashSet[ValueTuple[string, string, string, string, string]]]::new()
    foreach ($allowed in $Plan.allowed) {
        [void]$keys.Add([ValueTuple[string, string, string, string, string]]::new(
            $allowed.check, $allowed.step, $allowed.field, $allowed.text, $allowed.match))
    }
    , $keys
}

function Find-WtWorkplanIssues($Plan, [Parameter(Mandatory)][datetime]$Today, [scriptblock]$IsDayOff, [string]$BadChars = '·→…–—', [string]$Scope = '*') {
    $buckets = @(foreach ($name in $script:checkNames) { , [Collections.Generic.List[object]]::new() })
    $date = ConvertFrom-WtDateText $Plan.date
    $todayDate = $Today.Date
    $messages = @(
        if ($Scope -cne '*' -and $Scope -cne '') { }
        elseif ($null -eq $date) {
            @{ Level = 'error'; Text = '작업 일자가 없습니다.' }
        } else {
            $days = ($date - $todayDate).Days
            if ($days -lt 0 -and -not $Plan.builds.Count) { @{ Level = 'error'; Text = "작업 일자가 $(-$days)일 지났습니다." } }
            if ($date.DayOfWeek -in 'Saturday', 'Sunday' -or ($IsDayOff -and (& $IsDayOff $date))) {
                @{ Level = 'warning'; Text = '작업 일자가 쉬는 날입니다.' }
            }
            if ($days -gt 90) { @{ Level = 'warning'; Text = "작업 일자가 ${days}일 뒤입니다." } }
        }
    )
    foreach ($message in $messages) {
        $buckets[0].Add([pscustomobject]@{ Check = $script:checkNames[0]; Level = $message.Level; Step = $null; Field = 'date'
            Line = $null; Start = $null; Length = 0; Match = [string]$Plan.date; Text = $message.Text })
    }

    $history = [Collections.Generic.HashSet[datetime]]::new()
    $historyDays = [Collections.Generic.HashSet[int]]::new()
    foreach ($old in $Plan.copiedFrom.dates) {
        $oldDate = ConvertFrom-WtDateText $old
        if ($null -eq $oldDate) { continue }
        [void]$history.Add($oldDate)
        [void]$historyDays.Add($oldDate.Month * 100 + $oldDate.Day)
    }
    $allowedKeys = Get-WtWorkplanAllowedKeys $Plan
    $numbers = Get-WtWorkplanNumbers $Plan
    $chars = [Collections.Generic.List[char]]::new()
    $pairs = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    for ($i = 0; $i -lt $BadChars.Length; $i++) {
        $chars.Add($BadChars[$i])
        if ([char]::IsSurrogatePair($BadChars, $i)) { [void]$pairs.Add($BadChars.Substring($i, 2)); $i++ }
    }
    $symbols = $chars.ToArray()

    foreach ($row in (Get-WtWorkplanLines $Plan $Scope)) {
        $text = $row.Text
        if (-not $text.Length) { continue }
        $plain = ($null -eq $row.Step -and $row.Field -ceq 'title') -or $row.Field -ceq 'who'   # 자리표를 쓰지 않는 칸
        foreach ($match in $script:scan.Matches($text)) {
            $groups = $match.Groups
            if ($plain -and ($groups['dateToken'].Success -or $groups['stepId'].Success -or $groups['site'].Success -or
                    $groups['draftNumber'].Success -or $groups['draftId'].Success)) { continue }
            $check = -1
            $length = $match.Length
            $start = $match.Index
            $weekday = $groups['weekday']
            $weekdayDate = $null
            if ($groups['dateToken'].Success) {
                $weekdayDate = $date
            } elseif ($groups['literal'].Success) {
                $hasYear = $groups['year'].Success
                $month = [int]$groups['month'].Value
                $day = [int]$groups['day'].Value
                $year = if (-not $hasYear) { 2000 } elseif ($groups['year'].Length -eq 2) { 2000 + [int]$groups['year'].Value } else { [int]$groups['year'].Value }
                if ($year -lt 1 -or $month -lt 1 -or $month -gt 12 -or $day -lt 1 -or $day -gt [datetime]::DaysInMonth($year, $month)) { continue }

                if ($hasYear) {
                    $literalDate = [datetime]::new($year, $month, $day)
                    $same = $null -ne $date -and $literalDate -eq $date
                    $wasCopied = $history.Contains($literalDate)
                    $weekdayDate = $literalDate
                } else {
                    $same = $null -ne $date -and $month -eq $date.Month -and $day -eq $date.Day
                    $wasCopied = $historyDays.Contains($month * 100 + $day)
                    if (-not $wasCopied -and $null -ne $date -and $day -gt [datetime]::DaysInMonth($date.Year, $month)) { continue }
                    if ($weekday.Success -and $null -ne $date -and $day -le [datetime]::DaysInMonth($date.Year, $month)) {
                        $weekdayDate = [datetime]::new($date.Year, $month, $day)
                    }
                }
                if ($same) { $check = 2 } elseif ($wasCopied) { $check = 3 } elseif ($null -ne $date) { $check = 4 }
                if ($weekday.Success) { $length = $groups['weekdaySuffix'].Index + $groups['weekdaySuffix'].Length - $start }
            } elseif ($groups['stepId'].Success) {
                if (-not $numbers.ContainsKey($groups['stepId'].Value)) { $check = 5 }
            } elseif ($groups['draftNumber'].Success -or $groups['draftId'].Success) {
                $check = 5   # 저장한 글에서는 {단계:id}만 이어진 참조다
            } elseif ($groups['number'].Success) { $check = 6 }
            elseif ($groups['blank'].Success) { $check = 7 }

            if ($weekday.Success -and $null -ne $weekdayDate -and $weekday.Value -cne $script:weekdays[[int]$weekdayDate.DayOfWeek]) {
                $suffix = $groups['weekdaySuffix']
                $buckets[1].Add([pscustomobject]@{ Check = $script:checkNames[1]; Level = 'error'; Step = $row.Step; Field = $row.Field
                    Line = $row.Line; Start = $suffix.Index; Length = $suffix.Length; Match = $suffix.Value; Text = $text })
            }
            if ($check -lt 0) { continue }
            $raw = $text.Substring($start, $length)
            $name = $script:checkNames[$check]
            if ($allowedKeys.Count -and $name -cin $script:allowable -and
                $allowedKeys.Contains([ValueTuple[string, string, string, string, string]]::new($name, $row.Step, $row.Field, $text, $raw))) { continue }
            $level = if ($check -eq 3 -or $check -eq 5) { 'error' } else { 'warning' }
            $buckets[$check].Add([pscustomobject]@{ Check = $name; Level = $level; Step = $row.Step; Field = $row.Field
                Line = $row.Line; Start = $start; Length = $length; Match = $raw; Text = $text })
        }

        if (-not $symbols.Length) { continue }
        $start = $text.IndexOfAny($symbols)
        if ($start -lt 0) { continue }
        $tokens = if ($plain) { @() } else { $script:tokens.Matches($text) }
        $tokenIndex = 0
        while ($start -ge 0) {
            while ($tokenIndex -lt $tokens.Count -and $tokens[$tokenIndex].Index + $tokens[$tokenIndex].Length -le $start) { $tokenIndex++ }
            if ($tokenIndex -lt $tokens.Count -and $tokens[$tokenIndex].Index -le $start) {
                $start = $text.IndexOfAny($symbols, $tokens[$tokenIndex].Index + $tokens[$tokenIndex].Length)
                continue
            }
            $length = 1
            if ([char]::IsSurrogatePair($text, $start)) { $length = 2 }
            $raw = $text.Substring($start, $length)
            if (($length -eq 1 -and -not [char]::IsSurrogate($text[$start])) -or ($length -eq 2 -and $pairs.Contains($raw))) {
                $name = $script:checkNames[8]
                if (-not $allowedKeys.Count -or -not $allowedKeys.Contains([ValueTuple[string, string, string, string, string]]::new(
                    $name, $row.Step, $row.Field, $text, $raw))) {
                    $buckets[8].Add([pscustomobject]@{ Check = $name; Level = 'warning'; Step = $row.Step; Field = $row.Field
                        Line = $row.Line; Start = $start; Length = $length; Match = $raw; Text = $text })
                }
            }
            $start = $text.IndexOfAny($symbols, $start + $length)
        }
    }
    foreach ($bucket in $buckets) { foreach ($issue in $bucket) { $issue } }
}

function Get-WtWorkplanChecks {
    foreach ($name in $script:checkNames) {
        [pscustomobject]@{ Name = $name; Allow = $name -cin $script:allowable
            Convert = if ($name -cin '글로 적은 작업 일자', '지난 계획서 날짜') { 'date' } elseif ($name -ceq '글로 적은 단계 번호') { 'step' } else { '' } }
    }
}

function Get-WtWorkplanCounts($Plan, [string]$Scope = '*') {
    $dates = 0; $refs = 0; $sites = 0
    $numbers = Get-WtWorkplanNumbers $Plan
    foreach ($row in (Get-WtWorkplanLines $Plan $Scope)) {
        if (-not $row.Text.Contains('{') -or ($null -eq $row.Step -and $row.Field -ceq 'title') -or $row.Field -ceq 'who') { continue }
        foreach ($match in $script:tokens.Matches($row.Text)) {
            $groups = $match.Groups
            if ($groups['dateToken'].Success) { $dates++ } elseif ($groups['site'].Success) { $sites++ } elseif ($numbers.ContainsKey($groups['stepId'].Value)) { $refs++ }
        }
    }
    [pscustomobject]@{ Dates = $dates; Refs = $refs; Sites = $sites }
}

function Get-WtWorkplanReferences($Plan, [string]$Id) {
    $count = 0
    foreach ($row in (Get-WtWorkplanLines $Plan)) {
        if ($row.Step -ceq $Id -or ($null -eq $row.Step -and $row.Field -ceq 'title') -or $row.Field -ceq 'who') { continue }
        foreach ($match in $script:stepTokens.Matches($row.Text)) { if ($match.Groups[1].Value -ceq $Id) { $count++ } }
    }
    $count
}

function Set-WtWorkplanAllowed($Plan, [object[]]$Issue) {
    $copy = Copy-WtItem $Plan
    $keys = Get-WtWorkplanAllowedKeys $copy
    $new = @(foreach ($one in $Issue) {
        if ($one.Check -cnotin $script:allowable) { continue }
        if ($keys.Add([ValueTuple[string, string, string, string, string]]::new($one.Check, $one.Step, $one.Field, $one.Text, $one.Match))) {
            [pscustomobject][ordered]@{ check = $one.Check; step = $one.Step; field = $one.Field; text = $one.Text; match = $one.Match }
        }
    })
    $copy.allowed += $new
    $copy
}

function Get-WtWorkplanReplacement($Issue, [string[]]$Ids) {
    $raw = [string]$Issue.Match
    $match = $script:scan.Match($raw)
    if (-not $match.Success -or $match.Index -ne 0) { return }
    $groups = $match.Groups
    if ($Issue.Check -ceq '글로 적은 단계 번호') {
        if ($groups['number'].Success -and $match.Length -eq $raw.Length) {
            $number = [int]$groups['number'].Value
            if ($number -gt 0 -and $number -le $Ids.Count) { "{단계:$($Ids[$number - 1])}" }
        }
        return
    }
    if (-not $groups['literal'].Success) { return }
    $suffix = $groups['weekdaySuffix']
    $end = if ($suffix.Success) { $suffix.Index + $suffix.Length } else { $match.Length }
    if ($end -ne $raw.Length) { return }
    $replacement = if ($groups['compact'].Success) { '{작업일8}' }
    elseif ($groups['separated'].Success) { '{작업일}' }
    elseif ($groups['koreanYear'].Success) { '{작업년}년 {작업월일}' }
    else { '{작업월일}' }
    if ($suffix.Success) {
        if ($groups['shortSlash'].Success -or $suffix.Index -gt $match.Length) { $replacement += ' ' }
        $replacement += '({요일})'
    }
    $replacement
}

function Get-WtWorkplanConverted([string]$Line, $One, [string[]]$Ids, $Alive) {
    $start = $One.Start; $length = $One.Length
    if ($null -eq $start -or $start -lt 0 -or $length -le 0 -or $start + $length -gt $Line.Length -or
        -not [string]::Equals($Line.Substring($start, $length), $One.Match, [StringComparison]::Ordinal)) { return }
    $replacement = Get-WtWorkplanReplacement $One $Ids
    if (-not $replacement -or -not $Alive.Contains("$start+$length")) { return }
    $next = $Line.Remove($start, $length).Insert($start, $replacement)
    $real = @($script:tokens.Matches($next) | Where-Object { $_.Index -ge $start -and $_.Index -lt $start + $replacement.Length }).Count
    if ($real -eq $script:tokens.Matches($replacement).Count) { $next }
}
function Get-WtWorkplanAlive([string]$Line) {
    $alive = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($match in $script:scan.Matches($Line)) {
        $suffix = $match.Groups['weekdaySuffix']
        $end = if ($suffix.Success) { $suffix.Index + $suffix.Length } else { $match.Index + $match.Length }
        [void]$alive.Add("$($match.Index)+$($end - $match.Index)")
    }
    , $alive
}

function Test-WtWorkplanConvert($Plan, [object[]]$Issue) {
    $ids = @(foreach ($step in $Plan.steps) { $step.id })
    foreach ($one in $Issue) {
        if ($one.Check -cnotin '글로 적은 작업 일자', '지난 계획서 날짜', '글로 적은 단계 번호' -or $null -eq $one.Line) { continue }
        if ($one.Step) { if ($one.Field -cnotin 'time', 'title', 'lines') { continue } } elseif (-not $script:fieldDefaults.Contains($one.Field)) { continue }
        if ($null -ne (Get-WtWorkplanConverted $one.Text $one $ids (Get-WtWorkplanAlive $one.Text))) { return $true }
    }
    $false
}

function Convert-WtWorkplanIssue($Plan, [object[]]$Issue) {
    $copy = Copy-WtItem $Plan
    $steps = Get-WtWorkplanNumbers $copy
    $ids = @(foreach ($step in $copy.steps) { $step.id })
    $changed = 0
    $grouped = $Issue | Where-Object {
        $_.Check -cin '글로 적은 작업 일자', '지난 계획서 날짜', '글로 적은 단계 번호'
    } | Group-Object -CaseSensitive -Property { "$($_.Step)/$($_.Field)/$($_.Line)" }
    foreach ($group in $grouped) {
        $first = $group.Group[0]
        $field = $first.Field
        $lineIndex = $first.Line
        if ($null -eq $lineIndex -or $lineIndex -lt 0) { continue }
        if ($first.Step) {
            if (-not $steps.ContainsKey($first.Step) -or $field -cnotin 'time', 'title', 'lines') { continue }
            $cell = $copy.steps[$steps[$first.Step] - 1]
        } else {
            if (-not $script:fieldDefaults.Contains($field)) { continue }
            $cell = $copy.fields
        }
        if ($field -ceq 'lines') {
            if ($lineIndex -ge $cell.lines.Count) { continue }
            $cell = $cell.lines[$lineIndex]
            $field = 'text'
            $line = [string]$cell.text
        } else {
            $textLines = ([string]$cell.$field).Split("`n")
            if ($lineIndex -ge $textLines.Length) { continue }
            $line = $textLines[$lineIndex]
        }
        $before = $changed
        $alive = Get-WtWorkplanAlive $line
        foreach ($one in ($group.Group | Sort-Object -Property Start -Descending -Stable)) {
            $next = Get-WtWorkplanConverted $line $one $ids $alive
            if ($null -eq $next) { continue }
            $line = $next
            $changed++
        }
        if ($changed -eq $before) { continue }
        if ($field -ceq 'text') {
            Set-WtField $cell $field $line
            Remove-WtWorkplanRedundantCommand $cell
        } else {
            $textLines[$lineIndex] = $line
            Set-WtField $cell $field ($textLines -join "`n")
        }
    }
    [pscustomobject]@{ Plan = $copy; Changed = $changed }
}

# ---- 찾아 바꾸기 (계획서 하나 안)
function Get-WtWorkplanFindKeys($Plan) {
    foreach ($field in $script:findHead) { if ($field -cne 'kindText' -or [string]$Plan.fields.kind -ceq '기타') { $field } }
    foreach ($step in $Plan.steps) { foreach ($part in 'time', 'body', 'who') { "$($step.id)/$part" } }
    $script:findTail
}

function Get-WtWorkplanFindLines($Plan) {
    $rows = [Collections.Generic.List[object]]::new()
    $cover = {
        param([string[]]$Fields)
        foreach ($field in $Fields) {
            if ($field -ceq 'kindText' -and [string]$Plan.fields.kind -cne '기타') { continue }
            $i = 0
            foreach ($text in $(if ($field -ceq 'title') { [string]$Plan.title } else { [string]$Plan.fields.$field }).Split("`n")) { if ($text.Length) { $rows.Add(@($field, $i, $text, ($field -cne 'title'))) }; $i++ }
        }
    }
    & $cover $script:findHead
    foreach ($step in $Plan.steps) {
        $i = 0
        foreach ($text in ([string]$step.time).Split("`n")) { if ($text.Length) { $rows.Add(@("$($step.id)/time", $i, $text, $true)) }; $i++ }
        $key = "$($step.id)/body"
        if ($step.title) { $rows.Add(@($key, 0, [string]$step.title, $true)) }
        $i = 1
        foreach ($line in $step.lines) { $text = [string]$line.text; if ($text.Length) { $rows.Add(@($key, $i, $text, $true)) }; $i++ }
        $i = 0
        foreach ($text in ([string]$step.who).Split("`n")) { if ($text.Length) { $rows.Add(@("$($step.id)/who", $i, $text, $false)) }; $i++ }
    }
    & $cover $script:findTail
    , $rows
}

function Get-WtWorkplanMasked([string]$Text) {
    $masked = $null
    if ($script:maskedLines.TryGetValue($Text, [ref]$masked)) { return $masked }
    if ($script:maskedLines.Count -gt 5000) { $script:maskedLines.Clear() }
    $masked = $Text
    foreach ($token in $script:tokens.Matches($Text)) { $masked = $masked.Remove($token.Index, $token.Length).Insert($token.Index, "`n" * $token.Length) }
    $script:maskedLines[$Text] = $masked
    $masked
}

function Find-WtWorkplanText($Plan, [string]$Query, [switch]$CaseSensitive, [switch]$RegexMode, [int]$Milliseconds = 500) {
    $hits = [Collections.Generic.List[object]]::new()
    if (-not $Query.Length) { return , $hits }
    $regex = $null
    if ($RegexMode) {
        $options = if ($CaseSensitive) { [Text.RegularExpressions.RegexOptions]::None } else { [Text.RegularExpressions.RegexOptions]::IgnoreCase }
        $regex = [regex]::new($Query, $options, [timespan]::FromMilliseconds($Milliseconds))
    }
    $comparison = if ($CaseSensitive) { [StringComparison]::Ordinal } else { [StringComparison]::OrdinalIgnoreCase }
    $rows = Get-WtWorkplanFindLines $Plan
    $watch = [Diagnostics.Stopwatch]::StartNew()
    foreach ($row in $rows) {
        $text = $row[2]
        if ($regex) {
            if ($row[3] -and $text.Contains('{')) { $text = Get-WtWorkplanMasked $text }
            $match = $regex.Match($text)
            while ($match.Success) {
                if ($match.Length -and -not $match.Value.Contains("`n")) { $hits.Add(@{ Key = $row[0]; Line = $row[1]; Start = $match.Index; Length = $match.Length; Match = $match }) }
                if ($watch.ElapsedMilliseconds -ge $Milliseconds) { throw [Text.RegularExpressions.RegexMatchTimeoutException]::new($text, $Query, $regex.MatchTimeout) }
                $match = $match.NextMatch()
            }
            if ($watch.ElapsedMilliseconds -ge $Milliseconds) { throw [Text.RegularExpressions.RegexMatchTimeoutException]::new($text, $Query, $regex.MatchTimeout) }
            continue
        }
        $at = $text.IndexOf($Query, $comparison)
        if ($at -lt 0) { continue }
        if ($row[3] -and $text.Contains('{')) { $text = Get-WtWorkplanMasked $text; $at = $text.IndexOf($Query, $comparison) }
        while ($at -ge 0) {
            $hits.Add(@{ Key = $row[0]; Line = $row[1]; Start = $at; Length = $Query.Length; Match = $null })
            $at = $text.IndexOf($Query, $at + $Query.Length, $comparison)
        }
    }
    , $hits
}

function Get-WtWorkplanTokenSign([string]$Text) {
    if (-not $Text.Contains('{')) { return '' }
    $sign = ''
    foreach ($token in $script:anyTokens.Matches($Text)) { $sign += $token.Value }
    $sign
}

function Join-WtWorkplanReplaced([string]$Text, $List) {
    $sb = [Text.StringBuilder]::new(); $from = 0
    foreach ($one in $List) { [void]$sb.Append($Text, $from, $one.Start - $from).Append($one.Text); $from = $one.Start + $one.Length }
    $sb.Append($Text, $from, $Text.Length - $from).ToString()
}

function Set-WtWorkplanText($Plan, [object[]]$Hits, [AllowEmptyString()][string]$Text, [switch]$RegexMode) {
    $lines = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)   # 칸 → 줄 번호 → 자리들
    foreach ($hit in $Hits) {
        if (-not $lines.ContainsKey($hit.Key)) { $lines[$hit.Key] = [Collections.Generic.SortedDictionary[int, object]]::new() }
        if (-not $lines[$hit.Key].ContainsKey($hit.Line)) { $lines[$hit.Key][$hit.Line] = [Collections.Generic.List[object]]::new() }
        $insert = [string]$(if ($RegexMode) { $hit.Match.Result($Text) } else { $Text })
        if ($insert.IndexOfAny($script:lineBreaks) -ge 0) { $insert = $insert.Replace("`r`n", ' ').Replace("`r", ' ').Replace("`n", ' ') }
        $lines[$hit.Key][$hit.Line].Add(@{ Start = $hit.Start; Length = $hit.Length; Text = $insert })
    }
    $numbers = Get-WtWorkplanNumbers $Plan
    $result = [pscustomobject]@{ Plan = $Plan; Keys = @(); Changed = 0; Skipped = 0 }
    $next = $null; $steps = $null; $fields = $null
    foreach ($key in $lines.Keys) {
        $cut = $key.IndexOf('/')
        $part = if ($cut -ge 0) { $key.Substring($cut + 1) } else { $key }
        $step = if ($cut -ge 0) { if (-not $numbers.ContainsKey($key.Substring(0, $cut))) { continue }; $(if ($steps) { $steps } else { $Plan.steps })[$numbers[$key.Substring(0, $cut)] - 1] }
        [string[]]$target = if ($part -ceq 'body') { [string]$step.title; foreach ($line in $step.lines) { [string]$line.text } }
        elseif ($step) { ([string]$step.$part).Split("`n") } elseif ($key -ceq 'title') { ([string]$Plan.title).Split("`n") } else { ([string]$Plan.fields.$key).Split("`n") }
        $touched = [Collections.Generic.List[int]]::new()
        foreach ($at in $lines[$key].Keys) {
            if ($at -ge $target.Length) { continue }
            $old = $target[$at]
            $tokens = $part -cne 'who' -and $key -cne 'title'
            $list = [Collections.Generic.List[object]]::new()
            foreach ($one in $lines[$key][$at]) { if ($one.Start + $one.Length -le $old.Length) { $list.Add($one) } }
            $new = Join-WtWorkplanReplaced $old $list
            if ($tokens -and ($old.Contains('{') -or $new.Contains('{'))) {
                $sign = Get-WtWorkplanTokenSign $old
                if ((Get-WtWorkplanTokenSign $new) -cne $sign) {
                    $kept = [Collections.Generic.List[object]]::new()
                    foreach ($one in $list) {
                        $kept.Add($one)
                        if ((Get-WtWorkplanTokenSign (Join-WtWorkplanReplaced $old $kept)) -cne $sign) { [void]$kept.Remove($one); $result.Skipped++ }
                    }
                    $list = $kept; $new = Join-WtWorkplanReplaced $old $kept
                }
            }
            foreach ($one in $list) { if ($old.Substring($one.Start, $one.Length) -cne $one.Text) { $result.Changed++ } }
            if ($new -ceq $old) { continue }
            $target[$at] = $new
            $touched.Add($at)
        }
        if (-not $touched.Count) { continue }
        $result.Keys += $key
        if (-not $next) { $next = $Plan.PSObject.Copy() }
        if ($key -ceq 'title') { Set-WtField $next 'title' ($target -join "`n"); continue }
        if (-not $step) {
            if (-not $fields) { $fields = $Plan.fields.PSObject.Copy(); Set-WtField $next 'fields' $fields }
            Set-WtField $fields $key ($target -join "`n")
            continue
        }
        if (-not $steps) { $steps = $Plan.steps.Clone(); Set-WtField $next 'steps' $steps }
        $copy = $step.PSObject.Copy()
        if ($part -ceq 'body') {
            $written = @($step.lines)
            foreach ($at in $touched) {
                if (-not $at) { Set-WtField $copy 'title' $target[0]; continue }
                $line = $step.lines[$at - 1].PSObject.Copy()
                Set-WtField $line 'text' $target[$at]
                $written[$at - 1] = $line
            }
            Set-WtField $copy 'lines' $written
        } else { Set-WtField $copy $part ($target -join "`n") }
        $steps[$numbers[$key.Substring(0, $cut)] - 1] = $copy
    }
    if ($next) { $result.Plan = $next }
    $result
}

function Get-WtWorkplanFileName($Plan, [string[]]$Existing) {
    $date = ConvertFrom-WtDateText $Plan.date
    if ($null -eq $date) { throw '파일 이름을 만들려면 작업 일자가 필요합니다.' }
    $title = if ([string]::IsNullOrWhiteSpace($Plan.title)) { '제목없음' } else { $script:invalidFileChar.Replace($Plan.title, '_') }
    if ($title.Length -gt 60) { $title = $title.Substring(0, $(if ([char]::IsHighSurrogate($title[59])) { 59 } else { 60 })) }
    $prefix = "작업계획서_${title}_$($date.ToString('yyyyMMdd', $script:inv))_v"
    $max = 0L
    foreach ($build in $Plan.builds) {
        $n = ConvertFrom-WtWhole $build.n 1 ([long]::MaxValue)
        if ($null -ne $n -and $n -gt $max) { $max = $n }
    }
    foreach ($name in $Existing) {
        if (-not $name -or -not $name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }
        $match = $script:fileVersion.Match($name.Substring($prefix.Length))
        $n = 0L
        if ($match.Success -and [long]::TryParse($match.Groups[1].Value, [ref]$n) -and $n -gt $max) { $max = $n }
    }
    if ($max -eq [long]::MaxValue) { throw '다음 파일 판 번호를 만들 수 없습니다.' }
    $n = $max + 1L
    [pscustomobject]@{ Name = "$prefix$($n.ToString($script:inv)).docx"; N = $n; Stem = $prefix; After = $max }
}

Export-ModuleMember -Function New-WtWorkplan, Copy-WtWorkplan, Get-WtWorkplanStore, Save-WtWorkplan, Remove-WtWorkplan, Restore-WtWorkplan,
    Get-WtWorkplanGroup, Get-WtWorkplanNumbers, Add-WtWorkplanStep, Move-WtWorkplanStep, Remove-WtWorkplanStep,
    Split-WtWorkplanText, Test-WtWorkplanCommand, ConvertTo-WtWorkplanEdit, ConvertFrom-WtWorkplanEdit, Find-WtWorkplanEditTokens,
    ConvertTo-WtWorkplanEditOffset, Get-WtWorkplanEditMoves, Move-WtWorkplanEditObjects, ConvertFrom-WtWorkplanDateInput, Test-WtWorkplanDateWhole, Merge-WtWorkplan, Find-WtWorkplanIssues,
    Get-WtWorkplanChecks, Get-WtWorkplanCounts, Get-WtWorkplanReferences,
    Set-WtWorkplanAllowed, Test-WtWorkplanConvert, Convert-WtWorkplanIssue, Get-WtWorkplanFileName, Get-WtWorkplanFindKeys, Find-WtWorkplanText, Set-WtWorkplanText
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanData.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanDoc.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanDoc' -ScriptBlock {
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
$script:imePending = $null     # 조합 중에 온 키의 뒤처리 @{ Session; Kind }
$script:phases = @('사전', '작업', '사후')
$script:kinds = @('정기', '긴급', '기타')
$script:stepRef = [regex]::new('\{단계:([a-z0-9]{4,12})\}')
$script:styles = $null         # 공통 스타일 사전. 칸 안의 글 조각은 많아서 이름(자원)으로 찾지 않고 바로 건다
$script:commands = [Collections.Generic.Dictionary[string, bool]]::new([StringComparer]::Ordinal)   # 줄의 글 → 명령인지 (자동 판정)
$script:suggestQuery = [regex]::new('(?<![\p{L}\p{Nd}])@([^@{}\r\n]{0,30})\z')   # 바로 앞이 글자 · 숫자면 메일 주소 · 명령의 @(user@host)다. cfg_@ · before-@는 파일 이름에 날짜를 넣는 자리다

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

function Get-WtPlanDocToday { [datetime]::Today }

function Set-WtPlanPopup($Popup, [bool]$Open) { if ($Popup.IsOpen -ne $Open) { $Popup.IsOpen = $Open } }

function Invoke-WtPlanOn([string]$Name, [object[]]$Arguments = @()) {
    $handler = $script:doc.On[$Name]
    if ($handler) { & $handler @Arguments }
}

# ---- 만들기
function New-WtPlanDocument([hashtable]$On) {
    $root = [Windows.Controls.Grid]::new()
    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.Focusable = $false; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $paper = [Windows.Controls.Grid]::new(); Set-WtStyle $paper 'Plan.Paper'
    $flow = [Windows.Controls.StackPanel]::new(); Set-WtStyle $flow 'Plan.Flow'
    $over = [Windows.Controls.Canvas]::new(); Set-WtStyle $over 'Plan.Over'
    $grip = [Windows.Controls.Primitives.Thumb]::new(); Set-WtStyle $grip 'Plan.Grip'; $grip.ToolTip = '끌어서 단계 옮기기'
    $plus = [Windows.Controls.Button]::new(); Set-WtStyle $plus 'Plan.Plus'; $plus.ToolTip = '여기에 단계 추가'
    [Windows.Automation.AutomationProperties]::SetName($plus, '여기에 단계 추가')
    $line = [Windows.Controls.Border]::new(); Set-WtStyle $line 'Plan.InsertLine'
    foreach ($x in $line, $grip, $plus) { $x.Visibility = 'Collapsed'; [void]$over.Children.Add($x) }
    [void]$paper.Children.Add($flow); [void]$paper.Children.Add($over)
    $scroll.Content = $paper
    $spareHost = [Windows.Controls.Canvas]::new(); Set-WtStyle $spareHost 'Plan.Spare'
    [void]$root.Children.Add($spareHost)
    [void]$root.Children.Add($scroll)

    $script:styles = Get-WtStyleDictionary Document
    $script:doc = @{
        Root = $root; Scroll = $scroll; Paper = $paper; Flow = $flow; Over = $over; Grip = $grip; Plus = $plus; Line = $line
        On = $(if ($On) { $On } else { @{} }); Plan = $null; Numbers = $null; ReadOnly = $false; DateText = ''
        Cells = [Collections.Specialized.OrderedDictionary]::new([StringComparer]::Ordinal); Rows = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        Steps = $null; Kinds = @(); Bad = @{}; Edit = $null; Building = $false; Built = 0; Tail = $null; ShownDate = ''; ShownNumbers = $null; PlusAt = $null; Draws = 0; Drag = $null; DragTimer = $null; Current = ''; Room = 8; At = $null; Left = $null; Quiet = $false; SpareHost = $spareHost; Spare = $null; SpareAsked = $false; Found = @{}; FoundWait = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal); FoundAsked = $false
    }
    Set-WtPlanColumns $root
    if (-not $script:scaleHandler) {
        $script:scaleHandler = $true
        Register-WtSettingHandler { param($key, $value) if ($key -eq 'ui.fontScale' -and $script:doc) { Set-WtPlanColumns $script:doc.Root } }
    }
    $paper.Add_MouseMove({ param($s, $e) $p = $e.GetPosition($script:doc.Over); Update-WtPlanHandles $p.X $p.Y })
    $paper.Add_MouseLeave({ if (-not $script:doc.Drag) { Hide-WtPlanHandles } })
    $scroll.Add_ScrollChanged({ param($s, $e) if ($e.VerticalChange -and $script:doc.Edit) { Move-WtPlanSuggest $script:doc.Edit } })
    $root.Add_PreviewMouseDown({ param($s, $e) if ($script:doc.Edit -and -not (Test-WtPlanInside $e.OriginalSource $script:doc.Edit) -and -not (Test-WtPlanScrollBar $e.OriginalSource)) { Close-WtPlanCell -Focus } })
    $plus.Add_Click({ Invoke-WtPlanOn 'Act' 'insert', $script:doc.PlusAt })
    $plus.Add_MouseEnter({ Set-WtPlanLine ([int]$script:doc.Plus.Tag) })
    $plus.Add_MouseLeave({ if (-not $script:doc.Drag) { $script:doc.Line.Visibility = 'Collapsed' } })
    $grip.Add_DragStarted({ param($s, $e) Start-WtPlanDrag ([string]$s.Tag) })
    $grip.Add_DragDelta({ Move-WtPlanDrag ([Windows.Input.Mouse]::GetPosition($script:doc.Over).Y) })
    $grip.Add_DragCompleted({ param($s, $e) Stop-WtPlanDrag -Cancel:$e.Canceled })
    $root.Add_PreviewKeyDown({ param($s, $e) if ($script:doc.Drag -and $e.Key -eq 'Escape') { $script:doc.Grip.CancelDrag(); $e.Handled = $true } })
    $root.Add_KeyDown({ param($s, $e) if (Invoke-WtPlanDocKey $e.Key $e.SystemKey (Get-WtKeyModifiers) $e.OriginalSource) { $e.Handled = $true } })
    $root.Add_GotKeyboardFocus({
            param($s, $e)
            Set-WtPlanCurrent (Find-WtPlanStepId $e.NewFocus)
            Show-WtPlanFocus $e.NewFocus
            $cell = Get-WtPlanButtonCell $e.NewFocus
            if ($cell -and -not $script:doc.ReadOnly -and -not $script:doc.Edit -and -not $script:doc.Quiet -and (Test-WtPlanTabbed)) { [void](Open-WtPlanCell $cell.Key -At 'all') }
        })
    $flow.Add_PreviewMouseLeftButtonDown({ param($s, $e) Invoke-WtPlanPress $e })
    $flow.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) Invoke-WtPlanClick $e.OriginalSource })
    $paper.ContextMenu = New-WtHomePinContextMenu
    $paper.Add_ContextMenuOpening({
            param($s, $e)
            $byMouse = $e.CursorLeft -ge 0
            $edit = $script:doc.Edit
            $isVisual = $e.OriginalSource -is [Windows.Media.Visual]
            if ($edit -and $isVisual -and $edit.Box.IsAncestorOf($e.OriginalSource)) { return }
            if ($edit -and $byMouse -and -not ($isVisual -and $edit.Root.IsAncestorOf($e.OriginalSource))) { Close-WtPlanCell; $s.UpdateLayout() }
            $phase = Find-WtPlanPhase $e.OriginalSource
            if ($phase -and $phase.ContextMenu) { Update-WtPlanPhaseMenu $phase; return }   # 그 단추의 메뉴가 열린다
            Update-WtPlanMenu $s.ContextMenu $e.OriginalSource $byMouse
            if (-not $s.ContextMenu.Items.Count) { $e.Handled = $true; return }
            $place = [Windows.Rect]::Empty
            if (-not $byMouse -and $e.OriginalSource -is [Windows.UIElement]) { try { $place = [Windows.Rect]::new($e.OriginalSource.TranslatePoint([Windows.Point]::new(0, 0), $s), $e.OriginalSource.RenderSize) } catch { } }
            [Windows.Controls.ContextMenuService]::SetPlacementRectangle($s, $place)
            if ($byMouse) { $s.ClearValue([Windows.Controls.ContextMenuService]::PlacementProperty) } else { [Windows.Controls.ContextMenuService]::SetPlacement($s, 'Bottom') }
        })
    $root
}

function New-WtPlanCell([string]$Key, $Spec, $Slot, [string]$StepId, [string]$Label) {
    $cell = @{ Key = $Key; Kind = $Spec.Kind; Tokens = [bool]$Spec.Tokens; Inline = [bool]$Spec.Inline; Center = [bool]$Spec.Center; Hint = [string]$Spec.Hint; Label = $Label; Step = $StepId; Slot = $Slot; View = $null; Button = $null; Sign = $null; HasRef = $false; HasDate = $false; Live = @(); Date = $null }
    if ($Spec.Kind -eq 'date') {
        $cell.View = (Get-WtStyleDictionary Document)['Plan.DateView'].LoadContent()
        $cell.Date = @{}
        foreach ($name in 'View', 'Text', 'Frame', 'Side', 'Error') { $cell.Date[$name] = $cell.View.FindName($name) }
        $cell.Button = $cell.Date.View
    } else {
        $cell.Button = [Windows.Controls.Button]::new()
        $cell.View = $cell.Button
    }
    $name = if ($script:doc.ReadOnly) { if ($cell.Inline) { 'Plan.CellInlineLocked' } else { 'Plan.CellLocked' } } elseif ($cell.Inline) { 'Plan.CellInline' } else { 'Plan.Cell' }
    Set-WtStyle $cell.Button $name
    $cell.Button.Tag = $cell
    [Windows.Automation.AutomationProperties]::SetName($cell.Button, $Label)
    $Slot.Child = $cell.View
    $script:doc.Cells[$Key] = $cell
    Set-WtPlanCellView $cell
    $cell
}

function Test-WtPlanScrollBar($Element) {
    $node = $Element
    while ($node -is [Windows.Media.Visual]) {
        if ($node -is [Windows.Controls.Primitives.ScrollBar]) { return $true }
        $node = [Windows.Media.VisualTreeHelper]::GetParent($node)
    }
    $false
}

function Find-WtPlanCell($Element) {
    $node = $Element
    while ($node) {
        if ($node -is [Windows.Controls.Button] -and $node.Tag -is [hashtable] -and $node.Tag.ContainsKey('Slot')) { return $node.Tag }
        $parent = $null
        if ($node -is [Windows.Media.Visual]) { $parent = [Windows.Media.VisualTreeHelper]::GetParent($node) }
        if (-not $parent -and $node -is [Windows.DependencyObject]) { $parent = [Windows.LogicalTreeHelper]::GetParent($node) }
        $node = $parent
    }
}
function Invoke-WtPlanPress($MouseArgs) {
    if ($script:doc.ReadOnly) { return }
    $cell = Find-WtPlanCell $MouseArgs.OriginalSource
    if (-not $cell) { return }
    $MouseArgs.Handled = $true
    [void](Open-WtPlanCell $cell.Key -At (Get-WtPlanHit $cell ($MouseArgs.GetPosition($cell.Button))))
}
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
    $styles = Get-WtStyleDictionary Document
    [void]$doc.Flow.Children.Add($styles['Plan.SignTable'].LoadContent())

    $info = New-WtPlanFrame
    foreach ($pair in $script:infoRows) {
        $row = $styles['Plan.Row4'].LoadContent()
        if (-not $info.Rows.Children.Count) { $row.BorderThickness = [Windows.Thickness]::new(0) }
        for ($i = 0; $i -lt 2; $i++) {
            $field = $pair[$i]
            $row.FindName("L$($i + 1)").Text = $script:specs[$field].Label
            [void](New-WtPlanCell $field $script:specs[$field] $row.FindName("S$($i + 1)") '' $script:specs[$field].Label)
        }
        [void]$info.Rows.Children.Add($row)
    }
    $more = New-WtPlanFrame
    $kindRow = $styles['Plan.Row2'].LoadContent()
    $kindRow.BorderThickness = [Windows.Thickness]::new(0)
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
    $frame = [Windows.Controls.Border]::new(); Set-WtStyle $frame 'Plan.Frame'
    $rows = [Windows.Controls.StackPanel]::new()
    $frame.Child = $rows
    [void]$script:doc.Flow.Children.Add($frame)
    @{ Frame = $frame; Rows = $rows }
}

function Add-WtPlanFieldRow($Rows, [string]$Field) {
    $row = (Get-WtStyleDictionary Document)['Plan.Row2'].LoadContent()
    if (-not $Rows.Children.Count) { $row.BorderThickness = [Windows.Thickness]::new(0) }
    $row.FindName('L1').Text = $script:specs[$Field].Label
    [void](New-WtPlanCell $Field $script:specs[$Field] $row.FindName('S1') '' $script:specs[$Field].Label)
    [void]$Rows.Children.Add($row)
}

function New-WtPlanKindRow {
    $doc = $script:doc
    $row = (Get-WtStyleDictionary Document)['Plan.KindRow'].LoadContent()
    $doc.Kinds = @(for ($i = 0; $i -lt 3; $i++) {
            $button = $row.FindName("K$($i + 1)")
            $button.Tag = $script:kinds[$i]
            $face = New-WtStack Horizontal
            $glyph = New-WtText '' 'Plan.KindGlyph'
            foreach ($x in $glyph, (New-WtText $script:kinds[$i] 'Plan.KindText')) { [void]$face.Children.Add($x) }
            $button.Content = $face
            $button.IsEnabled = -not $doc.ReadOnly
            [Windows.Automation.AutomationProperties]::SetName($button, $script:kinds[$i])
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

# ---- 단계 줄
function New-WtPlanRow($Step) {
    $root = (Get-WtStyleDictionary Document)['Plan.StepRow'].LoadContent()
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

function Set-WtPlanRowHead($Row, $Step, [int]$Number) {
    $text = "$Number $($Step.phase)"
    if ($Row.Text -ceq $text) { return }
    $Row.Text = $text
    $Row.Number.Text = [string]$Number
    $Row.Phase.Content = $Step.phase
    [Windows.Automation.AutomationProperties]::SetName($Row.No, "${Number}단계")
    [Windows.Automation.AutomationProperties]::SetName($Row.Phase, "${Number}단계 구간 $($Step.phase)")
    foreach ($part in 'time', 'body', 'who') {
        $cell = $script:doc.Cells["$($Step.id)/$part"]
        [Windows.Automation.AutomationProperties]::SetName($cell.Button, "${Number}단계 $($cell.Label)")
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

function Request-WtPlanBuild { [void]$script:doc.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanBuild }) }
function Step-WtPlanBuild {
    $doc = $script:doc
    if (-not $doc.Building -or $null -eq $doc.Plan) { return }
    $budget = Get-WtUiWorkBudget
    $watch = [Diagnostics.Stopwatch]::StartNew()
    do {
        if ($doc.Built -ge $doc.Plan.steps.Count) { Complete-WtPlanBuild; return }
        Add-WtPlanNextRow
    } while ($watch.ElapsedMilliseconds -lt $budget.Milliseconds)
    Request-WtPlanBuild
}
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
    $box = [Windows.Controls.Border]::new(); Set-WtStyle $box 'Plan.RowLine'; $box.Tag = 'empty'
    $box.Child = New-WtText '단계가 없습니다.' 'Plan.NoSteps'
    [void]$doc.Steps.Children.Add($box)
}

# ---- 칸 그리기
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
    $Cell.Live = [Collections.Generic.List[object]]::new()   # 값이 바뀌는 조각 @(Run, 저장한 글)
    $Cell.HasRef = $Cell.Tokens -and $text.Contains('{단계:')
    $Cell.HasDate = $Cell.Tokens -and ($text.Contains('{작업') -or $text.Contains('{요일'))
    $doc.Draws++
    $styles = $script:styles
    $hasTokens = $Cell.Tokens -and ($text.Contains('{') -or $text.Contains('['))
    $hasBad = $doc.Bad.ContainsKey($Cell.Key) -or $doc.Found.ContainsKey($Cell.Key)
    $body = $Cell.Kind -eq 'body'
    $steps = if ($body) { (Get-WtPlanCellStep $Cell).lines } else { $null }
    $panel = if ($body) { [Windows.Controls.StackPanel]::new() } else { $null }
    $block = $null; $style = ''
    for ($i = 0; $i -lt $lines.Length; $i++) {
        $raw = $lines[$i]
        if ($body) {
            if (-not $i -and -not $raw.Length) { continue }   # 이름이 빈 단계
            $want = if (-not $i) { 'Plan.StepName' } elseif (Test-WtPlanCommandLine $steps[$i - 1] $raw) { 'Plan.Code' } else { 'Plan.Text' }
        } else { $want = if ($Cell.Inline) { 'Plan.KindText' } else { 'Plan.Text' } }
        if ($want -cne $style) {
            $style = $want
            $block = [Windows.Controls.TextBlock]::new()
            $block.Style = $styles[$want]
            if ($Cell.Center) { $block.TextAlignment = 'Center' }
            if ($body) { [void]$panel.Children.Add($block) }
        } else { [void]$block.Inlines.Add([Windows.Documents.LineBreak]::new()) }
        if ($hasBad -or ($hasTokens -and ($raw.Contains('{') -or $raw.Contains('[')))) { Add-WtPlanRuns $block $raw $Cell $i; continue }
        $run = [Windows.Documents.Run]::new($raw)
        $run.Tag = @($i, 0, $raw.Length, 'text')
        [void]$block.Inlines.Add($run)
    }
    $Cell.Button.Content = if ($body) { $panel } else { $block }
}

function Test-WtPlanCommandLine($Line, [string]$Text) {
    if ($Line.command -is [bool]) { return $Line.command }
    $known = $false
    if ($script:commands.TryGetValue($Text, [ref]$known)) { return $known }
    if ($script:commands.Count -gt 5000) { $script:commands.Clear() }
    $known = [bool](Test-WtWorkplanCommand $Text)
    $script:commands[$Text] = $known
    $known
}

function Add-WtPlanRuns($Block, [string]$Raw, $Cell, [int]$Line) {
    $doc = $script:doc
    $marks = @(foreach ($range in $doc.Bad[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), 'Plan.Run.Bad') } })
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
                $to = $end; $style = if ($blank) { 'Plan.Run.Blank' } else { '' }
                foreach ($range in $ranges) {
                    if ($range[1] -le $from -or $range[0] -ge $end) { continue }
                    if ($range[0] -gt $from) { $to = [Math]::Min($to, $range[0]); continue }
                    $style = $range[2]; $to = [Math]::Min($to, $range[1])
                }
                $run = [Windows.Documents.Run]::new($Raw.Substring($from, $to - $from))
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
    $run = [Windows.Documents.Run]::new($Text)
    if ($Style) { $run.Style = $script:styles[$Style] }
    $run.Tag = $Tag
    [void]$Block.Inlines.Add($run)
    $run
}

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

# ---- 작업 일자 칸
function Get-WtPlanDateState([string]$Draft = $script:doc.DateText) {
    $plan = $script:doc.Plan
    if ($Draft) { return @{ Text = $Draft; Error = (Get-WtPlanDateProblem $Draft); Date = $null } }
    $date = ConvertFrom-WtDateText $plan.date
    if ($null -eq $date) { return @{ Text = ''; Error = ''; Date = $null } }
    $today = (Get-WtPlanDocToday).Date
    $late = $date -lt $today -and (Get-WtWorkplanGroup $plan $today) -ne 'past'
    @{ Text = "$($plan.date) ($(Format-WtDate $date 'ddd'))"; Error = $(if ($late) { "$(($today - $date).Days)일 지난 날짜입니다." } else { '' }); Date = $date }
}

function Get-WtPlanDateProblem([string]$Text) { if ((ConvertFrom-WtWorkplanDateInput $Text (Get-WtPlanDocToday)).Shaped) { '없는 날짜입니다.' } else { '날짜가 아닙니다.' } }

function Set-WtPlanDateView($Cell, $State) {
    $Cell.Date.Text.Text = $State.Text
    $Cell.Date.Error.Text = $State.Error
    $shown = if ($State.Error) { 'Visible' } else { 'Collapsed' }
    $Cell.Date.Frame.Visibility = $shown; $Cell.Date.Side.Visibility = $shown
}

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

# ---- 문서 갱신
function Set-WtPlanDocPlan($Plan) { $script:doc.Plan = $Plan; $script:doc.Numbers = Get-WtWorkplanNumbers $Plan }

function Update-WtPlanDocument($Plan, [string[]]$Only) {
    $doc = $script:doc
    if ($doc.Building -and -not $Only) { Complete-WtPlanBuild }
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
            while (-not [object]::ReferenceEquals($doc.Steps.Children[$place], $row.Root)) { $doc.Steps.Children.RemoveAt($place) }
        } elseif ($now -ne $place) {
            if ($now -ge 0) { $doc.Steps.Children.RemoveAt($now) }
            $doc.Steps.Children.Insert($place, $row.Root)
        }
        Set-WtPlanRowHead $row $step $place
    }
    $doc.Built = $Plan.steps.Count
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

function Set-WtPlanDocIssues([object[]]$Issues) {
    $doc = $script:doc
    $bad = @{}
    foreach ($issue in $Issues) {
        if ($issue.Level -cne 'error' -or $null -eq $issue.Start -or $issue.Length -le 0) { continue }
        $key = Get-WtPlanIssueKey $issue
        if (-not $bad.ContainsKey($key)) { $bad[$key] = [Collections.Generic.List[object]]::new() }
        $bad[$key].Add(@((Get-WtPlanIssueLine $issue), [int]$issue.Start, [int]$issue.Length))
    }
    foreach ($key in @($bad.Keys)) { $bad[$key] = @($bad[$key] | Sort-Object { $_[0] }, { $_[1] }) }
    $old = $doc.Bad
    $doc.Bad = $bad
    foreach ($key in @(@($old.Keys) + @($bad.Keys) | Sort-Object -Unique)) { $cell = $doc.Cells[$key]; if ($cell) { Set-WtPlanCellView $cell -IfChanged } }
    if ($doc.Cells.Contains('date')) { Set-WtPlanCellView $doc.Cells['date'] -IfChanged }
}

function Set-WtPlanDocFound([object[]]$Hits, [int]$At, [switch]$Later) {
    $doc = $script:doc
    $found = @{}
    for ($i = 0; $i -lt $Hits.Count; $i++) {
        $hit = $Hits[$i]
        if (-not $found.ContainsKey($hit.Key)) { $found[$hit.Key] = [Collections.Generic.List[object]]::new() }
        $list = $found[$hit.Key]
        $last = $null
        if ($list.Count) { $last = $list[$list.Count - 1] }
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
    [void]$doc.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{
            $doc = $script:doc
            $doc.FoundAsked = $false
            $budget = (Get-WtUiWorkBudget).Milliseconds
            $watch = [Diagnostics.Stopwatch]::StartNew()
            foreach ($key in @($doc.FoundWait)) {
                [void]$doc.FoundWait.Remove($key)
                $cell = $doc.Cells[$key]
                if ($cell) { Set-WtPlanCellView $cell -IfChanged }
                if ($watch.ElapsedMilliseconds -ge $budget) { break }
            }
            Request-WtPlanFoundCells
        })
}
function Test-WtPlanCellShown($Cell) {
    $scroll = $script:doc.Scroll
    if (-not $Cell.Slot.IsVisible -or $Cell.Slot.Visibility -ne 'Visible') { return $false }
    $top = $Cell.Slot.TranslatePoint([Windows.Point]::new(0, 0), $scroll).Y
    $top -lt $scroll.ViewportHeight -and $top + $Cell.Slot.ActualHeight -gt 0
}

function Show-WtPlanFound($Hit) {
    $doc = $script:doc
    if (-not $doc.Cells.Contains($Hit.Key)) { Complete-WtPlanBuild }
    $cell = $doc.Cells[$Hit.Key]
    if (-not $cell -or $cell.Slot.Visibility -ne 'Visible') { return }
    if ($cell.Step) { Set-WtPlanCurrent $cell.Step }
    [void]$doc.FoundWait.Remove($Hit.Key)
    Set-WtPlanCellView $cell -IfChanged
    $doc.Root.UpdateLayout()
    foreach ($block in @(if ($cell.Button.Content -is [Windows.Controls.TextBlock]) { $cell.Button.Content } else { $cell.Button.Content.Children })) {
        foreach ($run in $block.Inlines) {
            if ($run -isnot [Windows.Documents.Run] -or -not $run.Tag -or $run.Tag[0] -ne $Hit.Line -or $run.Style -ne $script:styles['Plan.Run.FoundNow']) { continue }
            $rect = $run.ContentStart.GetCharacterRect('Forward')
            if ($rect.IsEmpty) { continue }
            $y = $block.TranslatePoint([Windows.Point]::new(0, $rect.Y), $doc.Scroll).Y
            $room = $doc.Scroll.ViewportHeight - $doc.Room
            if ($y -lt 8) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $y - 48) }
            elseif ($y + $rect.Height -gt $room) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $y + $rect.Height - $room + 48) }
            return
        }
    }
}
function Get-WtPlanFocusKey {
    $focus = [Windows.Input.Keyboard]::FocusedElement
    $cell = Get-WtPlanButtonCell $focus
    if ($cell) { return $cell.Key }
    $id = Find-WtPlanStepId $focus
    if ($id) { "$id/time" } else { '' }
}

function Set-WtPlanCellFocus([string]$Key) {
    $doc = $script:doc
    if (-not $doc.Plan) { return }
    if ($Key -and -not $doc.Cells.Contains($Key)) { Complete-WtPlanBuild }
    $cell = if ($Key -and $doc.Cells.Contains($Key) -and $doc.Cells[$Key].Slot.Visibility -eq 'Visible') { $doc.Cells[$Key] } else { $doc.Cells['title'] }
    $doc.Quiet = $true
    try { [void]$cell.Button.Focus() } finally { $doc.Quiet = $false }
}

# ---- 누른 자리
function Get-WtPlanHit($Cell, [Windows.Point]$Point) {
    $blocks = @(if ($Cell.Button.Content -is [Windows.Controls.TextBlock]) { $Cell.Button.Content } elseif ($Cell.Button.Content -is [Windows.Controls.Panel]) { $Cell.Button.Content.Children })
    if (-not $blocks.Count -or $Cell.Kind -eq 'date') { return }
    $best = $null; $bestGap = [double]::PositiveInfinity
    foreach ($block in $blocks) {
        try { $at = $Cell.Button.TranslatePoint($Point, $block) } catch { return }
        $gap = if ($at.Y -lt 0) { - $at.Y } elseif ($at.Y -gt $block.ActualHeight) { $at.Y - $block.ActualHeight } else { 0 }
        if ($gap -lt $bestGap) { $best = @{ Block = $block; Point = $at }; $bestGap = $gap }
    }
    try { $pointer = $best.Block.GetPositionFromPoint($best.Point, $true) } catch { return }
    if ($null -eq $pointer) { return }
    $run = $pointer.Parent -as [Windows.Documents.Run]
    $inRun = 0
    if ($run) { $inRun = $run.ContentStart.GetOffsetToPosition($pointer) }
    else {
        $run = $pointer.GetAdjacentElement('Backward') -as [Windows.Documents.Run]
        if ($run) { $inRun = $run.Text.Length } else { $run = $pointer.GetAdjacentElement('Forward') -as [Windows.Documents.Run] }
    }
    if (-not $run -or -not $run.Tag) { return }
    $line, $start, $length, $kind = $run.Tag
    $offset = if ($kind -eq 'text') { $start + [Math]::Min($inRun, $length) } elseif ($inRun * 2 -gt $run.Text.Length) { $start + $length } else { $start }
    @{ Line = $line; Offset = $offset; Kind = $kind; Start = $start; Length = $length; Over = $null -ne $best.Block.GetPositionFromPoint($best.Point, $false) }
}

function Get-WtPlanButtonCell($Element) { if ($Element -is [Windows.Controls.Button] -and $Element.Tag -is [hashtable] -and $Element.Tag.ContainsKey('Slot')) { $Element.Tag } }

function Test-WtPlanTabbed { [Windows.Input.Keyboard]::IsKeyDown([Windows.Input.Key]::Tab) -and -not ([int](Get-WtKeyModifiers) -band -bnot [int][Windows.Input.ModifierKeys]::Shift) }

function Test-WtPlanInside($Element, $Session) {
    $node = $Element
    while ($node) {
        if ([object]::ReferenceEquals($node, $Session.Root) -or [object]::ReferenceEquals($node, $Session.Menu)) { return $true }
        if ($Session.Suggest -and [object]::ReferenceEquals($node, $Session.Suggest.Popup.Child)) { return $true }
        if ($Session.Picker -and [object]::ReferenceEquals($node, $Session.Picker.Popup.Child)) { return $true }
        $parent = $null
        if ($node -is [Windows.Media.Visual]) { $parent = [Windows.Media.VisualTreeHelper]::GetParent($node) }
        if (-not $parent -and $node -is [Windows.DependencyObject]) { $parent = [Windows.LogicalTreeHelper]::GetParent($node) }
        $node = $parent
    }
    $false
}

function Find-WtPlanStepId($Element) {
    $node = $Element
    while ($node) {
        if ($node -is [Windows.FrameworkElement] -and $node.Tag -is [hashtable] -and $node.Tag.ContainsKey('Phase') -and $node.Tag.Id) { return [string]$node.Tag.Id }
        $parent = $null
        if ($node -is [Windows.Media.Visual]) { $parent = [Windows.Media.VisualTreeHelper]::GetParent($node) }
        if (-not $parent -and $node -is [Windows.DependencyObject]) { $parent = [Windows.LogicalTreeHelper]::GetParent($node) }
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

# ---- 칸 열기 · 닫기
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
        if ($doc.Edit.Cell.Key -ceq $Key -and $null -eq $At) { if (-not $NoFocus) { [void]$doc.Edit.Box.Focus() }; return $true }
        Close-WtPlanCell
    }
    if (-not $doc.Cells.Contains($Key)) { Complete-WtPlanBuild }
    $cell = $doc.Cells[$Key]
    if (-not $cell -or $cell.Slot.Visibility -ne 'Visible') { return $false }   # 기타가 아닐 때의 기타 내용
    Set-WtPlanCurrent $cell.Step
    $isDate = $cell.Kind -eq 'date'
    $root = if ($isDate) { (Get-WtStyleDictionary Document)['Plan.DateEditor'].LoadContent() } else { Get-WtPlanEditor }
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
        [Windows.Automation.AutomationProperties]::SetHelpText($box, $cell.Hint)
    }
    $box.Tag = $session
    $number = if ($cell.Step) { "$($doc.Numbers[$cell.Step])단계 " } else { '' }
    [Windows.Automation.AutomationProperties]::SetName($box, "$number$($cell.Label)")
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

function Request-WtPlanEditor {
    $doc = $script:doc
    if ($doc.Spare -or $doc.SpareAsked) { return }
    $doc.SpareAsked = $true
    [void]$doc.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ContextIdle, [Action]{
            $doc = $script:doc
            $doc.SpareAsked = $false
            if ($doc.Spare) { return }
            $doc.Spare = (Get-WtStyleDictionary Document)['Plan.Editor'].LoadContent()
            [void]$doc.SpareHost.Children.Add($doc.Spare)
        })
}
function Get-WtPlanEditor {
    $doc = $script:doc
    $spare = $doc.Spare
    if (-not $spare) { return (Get-WtStyleDictionary Document)['Plan.Editor'].LoadContent() }
    $doc.Spare = $null
    $doc.SpareHost.Children.Clear()
    $spare
}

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
    $Session.Box.IsUndoEnabled = $false
    $Session.Box.Text = $Session.OpenedText.Replace("`n", "`r`n")
    $Session.Box.IsUndoEnabled = $true
    $Session.Before = $Session.Box.Text
    $Session.Base = Get-WtPlanCellValue $cell
    $Session.Opened = $Session.Base; $Session.Last = $Session.Base
}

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
function Get-WtPlanChange($From, $To) {
    if ($To -isnot [hashtable]) { if ([string]$From -cne [string]$To) { return [string]$To }; return }
    $part = @{}
    if ([string]$From.Title -cne [string]$To.Title) { $part.Title = $To.Title }
    if ((Get-WtPlanValueKey @{ Title = ''; Lines = $From.Lines }) -cne (Get-WtPlanValueKey @{ Title = ''; Lines = $To.Lines })) { $part.Lines = @($To.Lines) }
    if ($part.Count) { $part }
}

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
    if ($null -ne [Windows.Input.Keyboard]::FocusedElement -or -not (Test-WtPlanDateTyping)) { return }
    if (-not (Test-WtWorkplanDateWhole $session.Box.Text $session.Today)) { return }
    if ([Environment]::TickCount64 - $session.TypedAt -lt 1000) { return @{ Wait = $true } }
    $done = @{ Wait = $false; Value = (ConvertFrom-WtPlanBox $session $session.Box.Text); Opened = $session.Opened; Last = $session.Last }
    $session.Base = $done.Value; $session.Opened = $done.Value; $session.Last = $done.Value
    $session.OpenedText = $session.Box.Text
    $done
}

function Get-WtPlanOpenCell {
    $session = $script:doc.Edit
    if (-not $session) { return }
    $touched = if ($session.Composing) { $true }
    elseif ($session.Cell.Kind -eq 'date') { Test-WtPlanDateTyping }
    else { $null -ne (Get-WtPlanChange $session.Base (ConvertFrom-WtPlanBox $session $session.Box.Text)) }
    @{ Key = $session.Cell.Key; Step = $session.Cell.Step; Kind = $session.Cell.Kind; Base = $session.Base; Touched = $touched }
}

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

function Update-WtPlanSessionNumbers($Session) {
    if ($Session.Closed) { return }
    $doc = $script:doc
    $cell = $Session.Cell
    if ($cell.Step -and $doc.Numbers.ContainsKey($cell.Step)) { [Windows.Automation.AutomationProperties]::SetName($Session.Box, "$($doc.Numbers[$cell.Step])단계 $($cell.Label)") }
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
    if ($hadFocus) { [Windows.Input.Keyboard]::ClearFocus() }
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
            $typed = $null -ne $value -and $null -ne (Get-WtPlanChange $session.Base $value)
            if ($Cancel) { if ($typed -or $null -ne (Get-WtPlanChange $last $session.Opened)) { Invoke-WtPlanOn 'Cancel' $cell.Key, $session.Opened, $value, $last, $session.Base } }
            elseif ($typed -or $null -ne (Get-WtPlanChange $last $value)) { $session.Last = $value; Invoke-WtPlanOn 'Commit' $cell.Key, $value, $session.Opened, $last }
        }
        if ($doc.Cells.Contains($cell.Key)) { Set-WtPlanCellView $cell -IfChanged }
        if (($Focus -or ($hadFocus -and $null -eq [Windows.Input.Keyboard]::FocusedElement)) -and $cell.Button.IsVisible -and $doc.Cells.Contains($cell.Key)) {
            $doc.Quiet = $true   # Tab으로 닫는 중이어도 다시 열지 않는다
            try { [void]$cell.Button.Focus() } finally { $doc.Quiet = $false }
        }
    } finally { Invoke-WtPlanOn 'Closed' }
}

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

function Move-WtPlanCell([int]$Step) {
    $doc = $script:doc
    if (-not $doc.Edit) { return }
    $cell = $doc.Edit.Cell
    if ($Step -gt 0 -and $cell.Step -and $cell.Key -ceq "$($cell.Step)/who" -and $doc.Plan.steps[$doc.Plan.steps.Count - 1].id -ceq $cell.Step) {
        Close-WtPlanCell -Focus
        $last = Get-WtPlanCellStep $cell
        if ($last -and -not (Test-WtPlanEmptyStep $last)) { Invoke-WtPlanOn 'Act' 'insert', @{ After = $cell.Step; Cell = 'time' }; return }
    }
    $order = @(Get-WtPlanOrder)
    $at = [array]::IndexOf($order, $cell.Key) + $Step
    if ($at -lt 0 -or $at -ge $order.Count) {
        Close-WtPlanCell -Focus
        [void]$cell.Button.MoveFocus([Windows.Input.TraversalRequest]::new($(if ($Step -gt 0) { 'Next' } else { 'Previous' })))
        return
    }
    if ($order[$at].StartsWith('kind:')) { Close-WtPlanCell; [void]$doc.Kinds[[int]$order[$at].Substring(5)].Focus(); return }
    [void](Open-WtPlanCell $order[$at] -At 'all')
}
function Test-WtPlanEmptyStep($Step) { [string]::IsNullOrWhiteSpace("$($Step.title)$($Step.time)$(@($Step.lines | ForEach-Object { [string]$_.text }) -join '')") }

function Set-WtPlanBoxCaret($Session, $At) {
    $box = $Session.Box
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

# ---- 고치는 칸의 입력
function Add-WtPlanBoxHandlers($Session) {
    $box = $Session.Box
    $box.Add_PreviewKeyDown({ param($s, $e) Invoke-WtPlanBoxKey $s.Tag $e })
    $box.Add_TextChanged({ param($s, $e) Invoke-WtPlanBoxChanged $s.Tag $e })
    $box.Add_SelectionChanged({ param($s, $e) if ($s.Tag.Suggest -and $s.Tag.Suggest.Open -and -not $s.Tag.Composing) { Update-WtPlanSuggest $s.Tag } })
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputStartHandler($box, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $s.Tag.Composing = $true })
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputUpdateHandler($box, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) if ($e.TextComposition.CompositionText.Length) { $s.Tag.Composing = $true } else { Stop-WtPlanComposing $s.Tag } })
    $box.AddHandler([Windows.Input.TextCompositionManager]::PreviewTextInputEvent, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) Stop-WtPlanComposing $s.Tag }, $true)
    $box.Add_LostKeyboardFocus({ param($s, $e) $s.Tag.Composing = $false; Invoke-WtPlanBoxLeave $s.Tag $e.NewFocus })
    $box.Add_PreviewMouseWheel({ param($s, $e) $e.Handled = $true; $script:doc.Scroll.ScrollToVerticalOffset($script:doc.Scroll.VerticalOffset - $e.Delta / 120 * 48) })
    $box.Add_RequestBringIntoView({ param($s, $e) if ([object]::ReferenceEquals($e.OriginalSource, $s)) { if (-not $s.Tag.CaretCall) { $e.Handled = $true } } else { $e.Handled = $true; Request-WtPlanCaret $s.Tag } })
    $box.Add_SizeChanged({ param($s, $e) Request-WtPlanMarks $s.Tag })
    if ($Session.Cell.Kind -in 'one', 'date') {
        [Windows.DataObject]::AddPastingHandler($box, [Windows.DataObjectPastingEventHandler]{
                param($s, $e)
                $clip = $e.DataObject.GetData([Windows.DataFormats]::UnicodeText) -as [string]
                if (-not $clip -or $clip -notmatch '[\r\n]') { return }
                $e.CancelCommand()
                $s.SelectedText = ($clip.Trim("`r", "`n") -replace '\r\n|\r|\n', ' ')
                $s.Select($s.SelectionStart + $s.SelectionLength, 0)
            })
    }
    Add-WtPlanBoxMenu $Session
}

function Stop-WtPlanComposing($Session) {
    $Session.Composing = $false
    $Session.Refilter = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanComposition })
}

function Update-WtPlanBoxObjects($Session, $Change) {
    $before = $Session.Before; $after = $Session.Box.Text
    $Session.Before = $after
    if ($null -eq $Session.Objects -or $Session.Renumbering) { return }   # 번호만 다시 쓰면 줄은 그대로다
    $one = if ($Change.Changes.Count -eq 1) { @($Change.Changes)[0] }
    if ($one -and $before.Length - $one.RemovedLength + $one.AddedLength -eq $after.Length -and $one.Offset + $one.RemovedLength -le $before.Length) { $offset = $one.Offset; $removed = $one.RemovedLength; $added = $one.AddedLength }
    else {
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

function Complete-WtPlanComposition {
    $session = $script:doc.Edit
    if (-not $session -or $session.Composing) { return }
    $session.Refilter = $false
    if ($session.Cell.Kind -eq 'date') { return }
    if ($session.Renumber) { Update-WtPlanSessionNumbers $session }
    Request-WtPlanMarks $session
    if ($session.Cell.Tokens) { Update-WtPlanSuggest $session -Typed }
}

function Invoke-WtPlanBoxLeave($Session, $NewFocus) {
    if ($Session.Closing -or $Session.Closed -or $Session.Picking -or -not [object]::ReferenceEquals($script:doc.Edit, $Session)) { return }
    if ($null -eq $NewFocus -or ($Session.Menu -and $Session.Menu.IsOpen) -or (Test-WtPlanInside $NewFocus $Session)) { if ($Session.Renumber) { Update-WtPlanSessionNumbers $Session }; Invoke-WtPlanOn 'Save' $false; return }
    $script:doc.Left = @{ Plan = [string]$script:doc.Plan.id; Key = $Session.Cell.Key; Caret = $Session.Box.CaretIndex; Tick = [Environment]::TickCount64 }
    Close-WtPlanCell
}

function Add-WtPlanImePending($Session, [string]$Kind, $Key) {
    $script:imePending = @{ Session = $Session; Kind = $Kind; Key = $Key; Text = $Session.Box.Text }
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanImePending })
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

function Save-WtPlanCell($Session) {
    if ($Session.Cell.Kind -ne 'date') { Invoke-WtPlanOn 'Save' $true; return }
    if (Test-WtPlanDateReady $Session) { Close-WtPlanCell -Focus; Invoke-WtPlanOn 'Save' $true }
}

$script:modifierKeys = @('LeftShift', 'RightShift', 'LeftCtrl', 'RightCtrl', 'LeftAlt', 'RightAlt', 'LWin', 'RWin', 'CapsLock', 'HangulMode', 'HanjaMode', 'ImeConvert', 'ImeNonConvert', 'ImeModeChange')

function Invoke-WtPlanBoxKey($Session, $KeyArgs) {
    if ($KeyArgs.Handled -or $Session.Closed) { return }
    $mods = Get-WtKeyModifiers
    $ctrl = [bool]($mods -band [Windows.Input.ModifierKeys]::Control)
    $shift = [bool]($mods -band [Windows.Input.ModifierKeys]::Shift)
    $alt = [bool]($mods -band [Windows.Input.ModifierKeys]::Alt)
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

# ---- 자리표 바탕 · 커서 자리
function Request-WtPlanMarks($Session) {
    if ($Session.MarksQueued -or -not $Session.Marks -or $Session.Closed) { return }
    $Session.MarksQueued = $true
    $priority = if ($Session.Composing) { [Windows.Threading.DispatcherPriority]::Loaded } else { [Windows.Threading.DispatcherPriority]::DataBind }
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
            $from = $token.Start; $end = $token.Start + $token.Length
            while ($from -lt $end) {
                $rowLine = $box.GetLineIndexFromCharacterIndex($from)
                $stop = [Math]::Min($end, $box.GetCharacterIndexFromLineIndex($rowLine) + $box.GetLineLength($rowLine))
                if ($stop -le $from) { break }
                $left = $box.GetRectFromCharacterIndex($from)
                $right = $box.GetRectFromCharacterIndex($stop - 1, $true)
                if ($left.IsEmpty -or $right.IsEmpty) { $canvas.Children.Clear(); return }
                $mark = if ($used -lt $canvas.Children.Count) { $canvas.Children[$used] } else { $fresh = [Windows.Controls.Border]::new(); [void]$canvas.Children.Add($fresh); $fresh }
                $used++
                $mark.Style = $script:styles[$style]
                $x = [Math]::Max(0, $left.X - 1)
                $mark.Width = [Math]::Max(0, [Math]::Min($box.ActualWidth, $right.X + 1) - $x); $mark.Height = $left.Height
                [Windows.Controls.Canvas]::SetLeft($mark, $x); [Windows.Controls.Canvas]::SetTop($mark, $left.Y)
                $from = $stop
            }
        }
        if ($used -lt $canvas.Children.Count) { $canvas.Children.RemoveRange($used, $canvas.Children.Count - $used) }
    } catch { $canvas.Children.Clear() }
}

function Request-WtPlanCaret($Session) {
    if ($Session.CaretQueued -or $Session.Closed) { return }
    $Session.CaretQueued = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{ if ($script:doc.Edit -and $script:doc.Edit.CaretQueued) { Show-WtPlanCaret $script:doc.Edit } })
}
function Show-WtPlanCaret($Session) {
    $Session.CaretQueued = $false
    $Session.CaretCall = $true
    try {
        $rect = $Session.Box.GetRectFromCharacterIndex($Session.Box.CaretIndex)
        if (-not $rect.IsEmpty) { $Session.Box.BringIntoView([Windows.Rect]::new($rect.X, $rect.Y - 8, [Math]::Max(1, $rect.Width), $rect.Height + 8 + $script:doc.Room)) }
    } catch { } finally { $Session.CaretCall = $false }
}

# ---- @ 메뉴
function Get-WtPlanSuggestContext($Session, [int]$Caret = $Session.Box.CaretIndex) {
    $box = $Session.Box
    if ($box.SelectionLength) { return }
    $from = if ($Caret -gt 0) { $box.Text.LastIndexOf("`n", $Caret - 1) + 1 } else { 0 }
    $match = $script:suggestQuery.Match($box.Text.Substring($from, $Caret - $from))
    if ($match.Success) { @{ Start = $from + $match.Index; Query = $match.Groups[1].Value } }
}

function Get-WtPlanSuggestItems($Session, [string]$Query) { , (Get-WtPlanInsertItems $Session.Text.Ids ([string]$Session.Cell.Step) $Query) }
function Get-WtPlanInsertItems([object[]]$Ids, [string]$Own, [string]$Query = '') {
    $doc = $script:doc
    $date = ConvertFrom-WtDateText $doc.Plan.date
    $show = { param($raw) @(Split-WtWorkplanText $raw $doc.Plan $doc.Numbers | ForEach-Object Text) -join '' }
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

function Update-WtPlanSuggest($Session, [switch]$Typed) {
    $isOpen = $Session.Suggest -and $Session.Suggest.Open
    if (-not $isOpen -and (-not $Typed -or -not $Session.Box.Text.Contains('@'))) { return }
    $context = Get-WtPlanSuggestContext $Session
    if (-not $context -or $context.Start -eq $Session.Dismissed) { Hide-WtPlanSuggest $Session; return }
    $items = Get-WtPlanSuggestItems $Session $context.Query
    if (-not $items.Count) { Hide-WtPlanSuggest $Session; return }
    $ui = Get-WtPlanSuggestUi $Session
    $sign = @($items | ForEach-Object { "$($_.Id)$($_.Label)=$($_.Note)" }) -join "`n"
    if (-not $isOpen -or $ui.Sign -cne $sign) {
        $ui.Sign = $sign
        $ui.List.ItemsSource = $items
        $ui.List.SelectedIndex = 0
        $ui.List.ScrollIntoView($items[0])
    }
    # @ 글자 아래 4에 연다. 화면 아래가 모자라면 위로 뒤집혀 고치는 줄을 가리지 않는다
    $rect = $Session.Box.GetRectFromCharacterIndex($context.Start)
    $ui.Popup.PlacementRectangle = if ($rect.IsEmpty) { [Windows.Rect]::Empty } else { [Windows.Rect]::new($rect.X, $rect.Y - 4, 1, $rect.Height + 8) }
    $ui.Open = $true
    Set-WtPlanPopup $ui.Popup $true
}
function Hide-WtPlanSuggest($Session) {
    if (-not $Session.Suggest -or -not $Session.Suggest.Open) { return }
    $Session.Suggest.Open = $false
    Set-WtPlanPopup $Session.Suggest.Popup $false
}

function Move-WtPlanSuggest($Session) {
    if (-not $Session.Suggest -or -not $Session.Suggest.Open) { return }
    $scroll = $script:doc.Scroll
    $context = Get-WtPlanSuggestContext $Session
    if ($context) {
        $rect = $Session.Box.GetRectFromCharacterIndex($context.Start)
        try { $top = $Session.Box.TranslatePoint([Windows.Point]::new(0, $rect.Y), $scroll).Y } catch { $top = -1000 }
        if (-not $rect.IsEmpty -and $top + $rect.Height -gt 0 -and $top -lt $scroll.ViewportHeight) {
            $popup = $Session.Suggest.Popup
            $popup.HorizontalOffset += 0.5; $popup.HorizontalOffset -= 0.5
            return
        }
    }
    Hide-WtPlanSuggest $Session
}

function Get-WtPlanSuggestUi($Session) {
    if ($Session.Suggest) { return $Session.Suggest }
    $popup = [Windows.Controls.Primitives.Popup]::new()
    $popup.StaysOpen = $true; $popup.AllowsTransparency = $true; $popup.Placement = 'Bottom'; $popup.HorizontalOffset = -12; $popup.PlacementTarget = $Session.Box
    $border = [Windows.Controls.Border]::new(); Set-WtStyle $border 'Plan.Suggest'
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.SuggestList'
    $list.Focusable = $false; $list.Tag = $Session
    [Windows.Automation.AutomationProperties]::SetName($list, '넣을 것 고르기')
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $item = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if ($item) { $e.Handled = $true; Select-WtPlanSuggest $s.Tag $item.DataContext }
        })
    $border.Child = $list
    $popup.Child = $border
    [void]$Session.Root.Children.Add($popup)   # 칸 안에 두어야 테마 자원을 찾는다
    $Session.Suggest = @{ Popup = $popup; List = $list; Open = $false; Sign = '' }
    $Session.Suggest
}

function Select-WtPlanSuggest($Session, $Item) {
    if ($Session.Composing) {
        $Session.Picking = $true   # 포커스를 떼는 동안 중간 글(@패)을 저장하지 않는다
        try { [Windows.Input.Keyboard]::ClearFocus(); [void]$Session.Box.Focus() } finally { $Session.Picking = $false }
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
function Add-WtPlanInsert($Session, $Item) {
    if ($Session.Closed -or -not [object]::ReferenceEquals($script:doc.Edit, $Session)) { return }
    Hide-WtPlanSuggest $Session
    $start = $Session.Box.SelectionStart; $end = $start + $Session.Box.SelectionLength
    $token = Get-WtPlanBoxToken $Session
    if ($token -and ($end -gt $start -or ($start -gt $token.Start -and $end -lt $token.Start + $token.Length))) { $start = $token.Start; $end = $start + $token.Length }
    Set-WtPlanInserted $Session $Item $start ($end - $start)
}
function New-WtPlanInsertEntries([object[]]$Items, [scriptblock]$Action, [hashtable]$Value) {
    foreach ($one in $Items) {
        if ($one.Line) { [Windows.Controls.Separator]::new() }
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

# ---- 고치는 칸의 우클릭
function Add-WtPlanBoxMenu($Session) {
    $menu = New-WtHomePinContextMenu
    $menu.Tag = $Session
    $Session.Menu = $menu
    $Session.Box.ContextMenu = $menu
    $Session.Box.Add_ContextMenuOpening({ param($s, $e) Hide-WtPlanSuggest $s.Tag; Update-WtPlanBoxMenu $s.Tag })
    $menu.Add_Closed({ param($s, $e) if (-not $s.Tag.Closed) { [void]$s.Tag.Box.Focus() } })
}
function Initialize-WtPlanBoxMenu($Session) {
    $specs = [Collections.Generic.List[object]]::new()
    if ($Session.Cell.Kind -eq 'body') { $specs.Add(@('command', '명령으로', '')); $specs.Add(@('text', '글로', '')) }
    if ($Session.Cell.Tokens) {
        $Session.Insert = New-WtSubmenuItem '넣기' -Fill { param($s) New-WtPlanInsertEntries (Get-WtPlanSuggestItems $s '') { param($v) Add-WtPlanInsert $v.Session $v.Item } @{ Session = $s } } -Value $Session
        [void]$Session.Menu.Items.Add($Session.Insert); [void]$Session.Menu.Items.Add([Windows.Controls.Separator]::new())
        $specs.Add(@('site', '현장 빈칸으로', '')); $specs.Add(@('blank', '빈칸으로', ''))
    }
    if ($specs.Count) { $specs.Add($null) }
    foreach ($spec in @('Cut', '잘라내기', 'Ctrl+X'), @('Copy', '복사', 'Ctrl+C'), @('Paste', '붙여넣기', 'Ctrl+V'), $null, @('SelectAll', '모두 선택', 'Ctrl+A')) { $specs.Add($spec) }
    foreach ($spec in $specs) {
        if ($null -eq $spec) { [void]$Session.Menu.Items.Add([Windows.Controls.Separator]::new()); continue }
        $item = New-WtMenuItem $spec[1] { param($v) Invoke-WtPlanBoxAction $v.Session $v.Action } @{ Session = $Session; Action = $spec[0] }
        $item.InputGestureText = $spec[2]
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        [void]$Session.Menu.Items.Add($item)
    }
}

function Update-WtPlanBoxMenu($Session) {
    if (-not $Session.Menu.Items.Count) { Initialize-WtPlanBoxMenu $Session }
    $box = $Session.Box
    $line = Get-WtPlanBoxCommandLine $Session
    $token = Get-WtPlanBoxToken $Session
    $clip = $false
    try { $clip = [Windows.Clipboard]::ContainsText() } catch { }
    foreach ($item in $Session.Menu.Items) {
        if ($item -isnot [Windows.Controls.MenuItem] -or [object]::ReferenceEquals($item, $Session.Insert)) { continue }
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
            $marked = Copy-WtItem (ConvertFrom-WtPlanBox $Session $box.Text).Lines[$line.Index]
            Set-WtField $marked 'command' ($Action -eq 'command')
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

function Set-WtPlanLineCommand($Line, [bool]$Command) {
    if ((Test-WtWorkplanCommand ([string]$Line.text)) -eq $Command) { $Line.PSObject.Properties.Remove('command') } else { Set-WtField $Line 'command' $Command }
}

# ---- 칸 밖의 키 · 메뉴
function Invoke-WtPlanDocKey($Key, $SystemKey, $Modifiers, $Source) {
    $doc = $script:doc
    if ($doc.Edit -or $doc.ReadOnly -or $null -eq $doc.Plan) { return $false }
    if ($Key -eq 'System') { $Key = $SystemKey }
    $id = Find-WtPlanStepId $Source
    if ($Modifiers -eq [Windows.Input.ModifierKeys]::Alt -and $Key -in 'Up', 'Down' -and $id) { Invoke-WtPlanOn 'Act' 'shift', @($id, $(if ($Key -eq 'Up') { -1 } else { 1 })); return $true }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::None) { return $false }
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
    while ($node -is [Windows.Media.Visual]) {
        if ($node -is [Windows.Controls.Button] -and $node.Name -ceq 'Phase') { return $node }
        $node = [Windows.Media.VisualTreeHelper]::GetParent($node)
    }
}

function Update-WtPlanMenu($Menu, $Source, [bool]$ByMouse) {
    $doc = $script:doc
    $Menu.Items.Clear()
    if ($doc.ReadOnly -or $null -eq $doc.Plan -or $doc.Edit) { return }
    $cell = Find-WtPlanCell $Source
    $hit = if ($cell -and $ByMouse) { Get-WtPlanHit $cell ([Windows.Input.Mouse]::GetPosition($cell.Button)) }
    Add-WtPlanMenuItems $Menu $cell $hit (Find-WtPlanStepId $Source)
}
function Add-WtPlanMenuItems($Menu, $Cell, $Hit, [string]$Id) {
    $doc = $script:doc
    $groups = [Collections.Generic.List[object]]::new()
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
            [Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
            if (-not $pair[1]) { $pair[0].ToolTip = $pair[2] }
        }
        $phase = New-WtSubmenuItem '구간'
        foreach ($name in $script:phases) { [void]$phase.Items.Add((New-WtMenuItem $name $act @{ What = 'phase'; Arg = @($Id, $name) } -Checked:($doc.Plan.steps[$index].phase -ceq $name))) }
        $groups.Add(@($up, $down, $phase))
    }
    if ($Cell -and $Cell.Tokens) {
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
        if ($i) { [void]$Menu.Items.Add([Windows.Controls.Separator]::new()) }
        foreach ($item in $groups[$i]) { [void]$Menu.Items.Add($item) }
    }
}

# ---- 단계 손잡이 · 끼우기 · 끌어 옮기기
function Get-WtPlanEdges {
    $doc = $script:doc
    if (-not $doc.Steps -or -not $doc.Plan.steps.Count) { return }
    $edges = [Collections.Generic.List[double]]::new()
    $y = $doc.Steps.TranslatePoint([Windows.Point]::new(0, 0), $doc.Over).Y
    $count = [Math]::Min($doc.Built, $doc.Plan.steps.Count)
    for ($i = 0; $i -le $count; $i++) { $y += $doc.Steps.Children[$i].ActualHeight; $edges.Add($y) }
    , $edges.ToArray()
}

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
    [Windows.Controls.Canvas]::SetLeft($doc.Grip, -22); [Windows.Controls.Canvas]::SetTop($doc.Grip, $edges[$row] + $(if ($near -and $edge -eq $row) { 14 } else { 4 }))
    $doc.Grip.Visibility = 'Visible'
    if (-not $near) { $doc.Plus.Visibility = 'Collapsed'; $doc.Line.Visibility = 'Collapsed'; return }
    $doc.Plus.Tag = $edge
    $doc.PlusAt = if ($edge -lt $doc.Plan.steps.Count) { @{ Before = $doc.Plan.steps[$edge].id } } else { @{ After = $doc.Plan.steps[$doc.Plan.steps.Count - 1].id } }   # 누르기 전에 순서가 바뀌어도 그 단계 옆
    [Windows.Controls.Canvas]::SetLeft($doc.Plus, -24); [Windows.Controls.Canvas]::SetTop($doc.Plus, $edges[$edge] - 12)
    $doc.Plus.Visibility = 'Visible'
}
function Hide-WtPlanHandles { foreach ($x in $script:doc.Grip, $script:doc.Plus, $script:doc.Line) { $x.Visibility = 'Collapsed' } }
function Set-WtPlanLine([int]$Edge) {
    $doc = $script:doc
    $edges = Get-WtPlanEdges
    if (-not $edges -or $Edge -ge $edges.Count) { return }
    [Windows.Controls.Canvas]::SetLeft($doc.Line, -12); [Windows.Controls.Canvas]::SetTop($doc.Line, $edges[$Edge] - 1)
    $doc.Line.Width = $doc.Steps.ActualWidth + 12
    $doc.Line.Visibility = 'Visible'
}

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
    if (-not $doc.DragTimer) {
        $doc.DragTimer = [Windows.Threading.DispatcherTimer]::new()
        $doc.DragTimer.Interval = [TimeSpan]::FromMilliseconds(40)
        $doc.DragTimer.Add_Tick({
                if (-not $script:doc.Drag) { $script:doc.DragTimer.Stop(); return }
                $at = [Windows.Input.Mouse]::GetPosition($script:doc.Scroll).Y
                $by = if ($at -lt 24) { -12 } elseif ($at -gt $script:doc.Scroll.ViewportHeight - 24) { 12 } else { 0 }
                if ($by) { $script:doc.Scroll.ScrollToVerticalOffset($script:doc.Scroll.VerticalOffset + $by); Move-WtPlanDrag ([Windows.Input.Mouse]::GetPosition($script:doc.Over).Y) }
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

function Show-WtPlanFocus($Element) {
    $doc = $script:doc
    if ($doc.Room -le 8 -or $doc.Edit -or $Element -isnot [Windows.Controls.Button] -or [Windows.Input.InputManager]::Current.MostRecentInputDevice -isnot [Windows.Input.KeyboardDevice]) { return }
    $doc.Scroll.UpdateLayout()
    try { $bottom = $Element.TranslatePoint([Windows.Point]::new(0, [Math]::Min($Element.ActualHeight, 60)), $doc.Scroll).Y } catch { return }
    if ($bottom -gt $doc.Scroll.ViewportHeight - $doc.Room) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $bottom - $doc.Scroll.ViewportHeight + $doc.Room) }
}
function Test-WtPlanFocusLost {
    $element = [Windows.Input.Keyboard]::FocusedElement
    if ($null -eq $element -or $element -is [Windows.Window]) { return $true }
    if ($element -isnot [Windows.UIElement]) { return $false }
    $source = [Windows.PresentationSource]::FromVisual($element)
    -not $element.IsVisible -or -not $source -or [object]::ReferenceEquals($source.RootVisual, $element)
}
function Save-WtPlanPlace {
    $doc = $script:doc
    $session = $doc.Edit
    if ($session) { $doc.At = @{ Plan = [string]$doc.Plan.id; Key = $session.Cell.Key; Caret = $session.Box.CaretIndex }; return }
    if ($doc.Left -and $doc.Plan -and $doc.Left.Plan -ceq $doc.Plan.id -and [Environment]::TickCount64 - $doc.Left.Tick -lt 1500) { $doc.At = $doc.Left } else { $doc.At = $null }
}
function Restore-WtPlanPlace {
    $doc = $script:doc
    $at = $doc.At; $doc.At = $null
    if (-not $at -or -not $doc.Plan -or $doc.Plan.id -cne $at.Plan -or $doc.ReadOnly -or -not $doc.Root.IsVisible) { return }
    $focus = [Windows.Input.Keyboard]::FocusedElement
    if ($focus -is [Windows.Controls.Primitives.TextBoxBase] -and $focus.IsVisible) { return }
    if ($doc.Edit) { if ($doc.Edit.Cell.Key -ceq $at.Key) { [void]$doc.Edit.Box.Focus() }; return }
    if (Open-WtPlanCell $at.Key) { $doc.Edit.Box.Select([Math]::Min($at.Caret, $doc.Edit.Box.Text.Length), 0) }
}

function Restore-WtPlanFocus([string]$Key) {
    $doc = $script:doc
    if (-not (Test-WtPlanFocusLost) -or $doc.Edit -or -not $doc.Root.IsVisible) { return }
    $cell = if ($Key -and $doc.Cells.Contains($Key) -and $doc.Cells[$Key].Slot.Visibility -eq 'Visible') { $doc.Cells[$Key] } else { $doc.Cells['title'] }
    if ($cell) { [void]$cell.Button.Focus() }
}

# ---- 보이기
function Show-WtPlanCell([string]$Key, [double]$Room = 0) {
    $doc = $script:doc
    if (-not $doc.Cells.Contains($Key)) { Complete-WtPlanBuild }
    $cell = $doc.Cells[$Key]
    if (-not $cell) { return }
    $cell.Slot.UpdateLayout()
    $cell.Slot.BringIntoView([Windows.Rect]::new(0, -8, [Math]::Max(1, $cell.Slot.ActualWidth), [Math]::Min($cell.Slot.ActualHeight, 240) + 8 + $script:doc.Room + $Room))
}
function Show-WtPlanStep([string]$Id, [switch]$NoFocus) {
    $doc = $script:doc
    if (-not $doc.Rows.ContainsKey($Id)) { Complete-WtPlanBuild }
    if (-not $doc.Rows.ContainsKey($Id)) { return }
    $row = $doc.Rows[$Id]
    $row.Root.UpdateLayout()
    $top = $row.Root.TranslatePoint([Windows.Point]::new(0, 0), $doc.Scroll).Y
    if ($top -lt 0 -or $top + [Math]::Min($row.Root.ActualHeight, 120) -gt $doc.Scroll.ViewportHeight) { $doc.Scroll.ScrollToVerticalOffset($doc.Scroll.VerticalOffset + $top - 24) }
    Set-WtPlanCurrent $Id
    if (-not $NoFocus) { [void]$row.No.Focus() }
}

Export-ModuleMember -Function New-WtPlanDocument, Set-WtPlanDocument, Set-WtPlanDocPlan, Update-WtPlanDocument, Set-WtPlanDocIssues, Set-WtPlanDocFound, Show-WtPlanFound, Set-WtPlanCellFocus, Get-WtPlanFocusKey, Open-WtPlanCell, Close-WtPlanCell,
    Get-WtPlanDraft, Get-WtPlanOpenCell, Test-WtPlanDateOpen, Test-WtPlanDateTyping, Use-WtPlanDateBehind, Sync-WtPlanSession, Get-WtPlanValueKey, Get-WtPlanValueAt, Get-WtPlanChange, Test-WtPlanFocusLost, Get-WtPlanDocument, Get-WtPlanFieldLabel, Get-WtPlanIssueKey, Get-WtPlanIssueLine, Set-WtPlanLineCommand, Show-WtPlanCell, Show-WtPlanStep, Restore-WtPlanFocus, Save-WtPlanPlace, Restore-WtPlanPlace, Complete-WtPlanBuild
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanDoc.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanDocx.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanDocx' -ScriptBlock {
<#
.SYNOPSIS
    작업계획서를 docx(Word 문서)의 바이트로 만든다. 화면 · 파일 · 설정 · 시계를 보지 않는다.

.DESCRIPTION
    Word를 켜지 않고 .NET의 zip과 XML 글만 쓴다(업무 PC에서는 Word 자동화가 안 된다). 파일로 쓰는 것은 코어 Storage의 Start-WtOutputFile이다.
    - 같은 계획서면 같은 바이트다: zip의 시각을 고정하고 문서 속성에 시각을 넣지 않는다.
    - 문서 속성의 만든 이는 WorkTool이다. 컴퓨터 이름 · 계정 이름 · 경로는 넣지 않는다.
    - 글은 WorkplanData의 Split-WtWorkplanText가 나눈 조각 그대로다(화면과 같은 번호 · 날짜). 빈칸 · 현장 빈칸은 굵게, 명령 줄은 Consolas.
    - XML에 못 쓰는 글자는 뺀다(제어 문자). 짝 없는 서로게이트는 U+FFFD로 바꾼다.
    크기의 단위: 폭 · 여백 · 간격은 1/20pt, 글자 크기(sz)는 1/2pt, 선(sz)은 1/8pt. 값은 설계 「docx 서식」에 있다.

.EXAMPLE
    $bytes = ConvertTo-WtWorkplanDocx $plan
    한 번에 만든다. 화면은 나눠 만든다(New-WtWorkplanDocxBuild).
#>
#Requires -Version 7.0

$ErrorActionPreference = 'Stop'

$script:docxFont = '맑은 고딕'
$script:docxMono = 'Consolas'
$script:docxTime = [DateTimeOffset]::new(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)   # zip이 적을 수 있는 가장 이른 시각
$script:docxNs = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
$script:docxBad = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]')   # 고칠 것이 있을지 모르는 글
$script:docxBadControl = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]')
$script:docxBadPair = [regex]::new('[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:docxLines = [regex]::new('\r\n|\r|\n')
$script:docxDetail = '<w:p><w:pPr><w:spacing w:before="0" w:after="20" w:line="252" w:lineRule="auto"/></w:pPr>'   # 상세 칸의 문단 앞부분
$script:docxBreaks = [char[]]"`r`n"

# ---- 글
function ConvertTo-WtDocxText([string]$Text) {
    if ($script:docxBad.IsMatch($Text)) { $Text = $script:docxBadPair.Replace($script:docxBadControl.Replace($Text, ''), [string][char]0xFFFD) }
    [Security.SecurityElement]::Escape($Text)
}

$script:docxLooks = @{}
function Get-WtDocxLook([bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono) {
    $key = "$Bold|$Size|$Color|$Mono"
    $look = $script:docxLooks[$key]
    if ($null -ne $look) { return $look }
    $props = ''
    if ($Mono) { $props += "<w:rFonts w:ascii=`"$($script:docxMono)`" w:hAnsi=`"$($script:docxMono)`" w:cs=`"$($script:docxMono)`"/>" }
    if ($Bold) { $props += '<w:b/><w:bCs/>' }
    if ($Mono) { $props += '<w:noProof/>' }
    if ($Color) { $props += "<w:color w:val=`"$Color`"/>" }
    if ($Size) { $props += "<w:sz w:val=`"$Size`"/><w:szCs w:val=`"$Size`"/>" }
    $look = '<w:r>' + $(if ($props) { "<w:rPr>$props</w:rPr>" }) + '<w:t xml:space="preserve">'
    $script:docxLooks[$key] = $look
    $look
}

function New-WtDocxRun([string]$Text, [bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono) {
    if (-not $Text.Length) { return '' }
    $body = ConvertTo-WtDocxText $Text
    if ($body.Contains("`t")) { $body = $body.Replace("`t", '</w:t><w:tab/><w:t xml:space="preserve">') }
    (Get-WtDocxLook $Bold $Size $Color $Mono) + $body + '</w:t></w:r>'
}

function New-WtDocxRuns($Context, [string]$Text, [bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono, [bool]$Plain) {
    if (-not $Text.Length) { return '' }
    if ($Plain -or ($Text.IndexOf('{') -lt 0 -and $Text.IndexOf('[') -lt 0)) { return New-WtDocxRun $Text $Bold $Size $Color $Mono }   # 자리표 · 빈칸이 없는 줄이 대부분이다
    $out = [Text.StringBuilder]::new()
    foreach ($piece in (Split-WtWorkplanText $Text $Context.Plan $Context.Numbers)) {
        [void]$out.Append((New-WtDocxRun $piece.Text ($Bold -or $piece.Kind -ceq 'blank' -or $piece.Kind -ceq 'site') $Size $Color $Mono))
    }
    $out.ToString()
}

function New-WtDocxParagraph([string]$Runs, [string]$Align, [bool]$Detail) {
    if ($Detail) { return $script:docxDetail + $Runs + '</w:p>' }
    if ($Align) { return "<w:p><w:pPr><w:jc w:val=`"$Align`"/></w:pPr>$Runs</w:p>" }
    "<w:p>$Runs</w:p>"
}

function Split-WtDocxLines([string]$Text) { if ($Text.IndexOfAny($script:docxBreaks) -lt 0) { $Text } else { $script:docxLines.Split($Text) } }

function New-WtDocxLines($Context, [string]$Text, [string]$Align, [int]$Size, [bool]$Bold, [bool]$Plain) {
    $out = [Text.StringBuilder]::new()
    foreach ($line in (Split-WtDocxLines $Text)) { [void]$out.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $line $Bold $Size '' $false $Plain) $Align $false)) }
    $out.ToString()
}

function New-WtDocxGap([int]$Height) {
    "<w:p><w:pPr><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"$Height`" w:lineRule=`"exact`"/><w:rPr><w:sz w:val=`"2`"/><w:szCs w:val=`"2`"/></w:rPr></w:pPr></w:p>"
}

function New-WtDocxHeading([string]$Text) {
    "<w:p><w:pPr><w:pStyle w:val=`"Heading1`"/></w:pPr>$(New-WtDocxRun $Text $false 0 '' $false)</w:p>"
}

# ---- 표
function New-WtDocxCell([int]$Width, [string]$Content, [string]$Fill, [string]$Merge) {
    $props = "<w:tcW w:w=`"$Width`" w:type=`"dxa`"/>"
    if ($Merge -ceq 'restart') { $props += '<w:vMerge w:val="restart"/>' } elseif ($Merge) { $props += '<w:vMerge/>' }
    if ($Fill) { $props += "<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$Fill`"/>" }
    "<w:tc><w:tcPr>$props<w:vAlign w:val=`"center`"/></w:tcPr>$Content</w:tc>"
}

function New-WtDocxLabel([int]$Width, [string]$Text, [string]$Fill) {
    New-WtDocxCell $Width (New-WtDocxLines $null $Text 'center' 18 $true $true) $Fill ''
}

function New-WtDocxRow([string]$Cells, [int]$Height, [bool]$Head) {
    $props = $(if ($Head) { '<w:cantSplit/>' }) + $(if ($Height) { "<w:trHeight w:val=`"$Height`" w:hRule=`"atLeast`"/>" }) + $(if ($Head) { '<w:tblHeader/>' })
    "<w:tr>$(if ($props) { "<w:trPr>$props</w:trPr>" })$Cells</w:tr>"
}

function New-WtDocxTable([int[]]$Widths, [string]$Rows) {
    $total = 0; foreach ($width in $Widths) { $total += $width }
    $borders = (@('top', 'left', 'bottom', 'right') | ForEach-Object { "<w:$_ w:val=`"single`" w:sz=`"6`" w:space=`"0`" w:color=`"666666`"/>" }) -join ''
    $borders += (@('insideH', 'insideV') | ForEach-Object { "<w:$_ w:val=`"single`" w:sz=`"4`" w:space=`"0`" w:color=`"A6A6A6`"/>" }) -join ''
    $grid = (@($Widths | ForEach-Object { "<w:gridCol w:w=`"$_`"/>" })) -join ''
    "<w:tbl><w:tblPr><w:tblW w:w=`"$total`" w:type=`"dxa`"/><w:jc w:val=`"center`"/><w:tblBorders>$borders</w:tblBorders><w:tblLayout w:type=`"fixed`"/>" +
    '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
    "<w:tblGrid>$grid</w:tblGrid>$Rows</w:tbl>"
}

function New-WtDocxPairs([object[]]$Rows, [string]$Fill) {
    $out = [Text.StringBuilder]::new()
    foreach ($row in $Rows) {
        $label = if ($Fill) { New-WtDocxLabel 1304 $row[0] $Fill } else { New-WtDocxCell 1304 (New-WtDocxLines $null $row[0] 'center' 0 $false $true) '' '' }
        [void]$out.Append((New-WtDocxRow ($label + (New-WtDocxCell 8787 $row[1] '' '')) 0 $false))
    }
    New-WtDocxTable @(1304, 8787) $out.ToString()
}

# ---- 문서
function New-WtDocxTitle {
    $head = (New-WtDocxCell 6009 (New-WtDocxParagraph (New-WtDocxRun '작업계획서' $true 38 '' $false) '' $false) '' 'restart') + (New-WtDocxLabel 2041 '담당자' 'EEEEEE') + (New-WtDocxLabel 2041 'PM' 'EEEEEE')
    $sign = (New-WtDocxCell 6009 '<w:p/>' '' 'continue') + (New-WtDocxCell 2041 '<w:p/>' '' '') + (New-WtDocxCell 2041 '<w:p/>' '' '')
    New-WtDocxTable @(6009, 2041, 2041) ((New-WtDocxRow $head 0 $false) + (New-WtDocxRow $sign 454 $false))
}

function New-WtDocxInfo($Context) {
    $f = $Context.Plan.fields
    $date = ConvertFrom-WtDateText $Context.Plan.date
    $day = if ($null -ne $date) { "$($date.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) ($('일월화수목금토'[[int]$date.DayOfWeek]))" } else { '' }
    $out = [Text.StringBuilder]::new()
    foreach ($row in @('작업 제목', [string]$Context.Plan.title, $true, '작성자', [string]$f.author), @('작업 일자', $day, $true, '작업 담당', [string]$f.owner),
        @('작업 시간', [string]$f.time, $false, '협력업체', [string]$f.vendor), @('대상 장비', [string]$f.target, $false, '요청 부서', [string]$f.dept)) {
        [void]$out.Append((New-WtDocxRow ((New-WtDocxLabel 1304 $row[0] 'EEEEEE') + (New-WtDocxCell 4762 (New-WtDocxLines $Context $row[1] '' 0 $false $row[2]) '' '') +
                    (New-WtDocxLabel 1304 $row[3] 'EEEEEE') + (New-WtDocxCell 2721 (New-WtDocxLines $Context $row[4] '' 0 $false $false) '' '')) 0 $false))
    }
    New-WtDocxTable @(1304, 4762, 1304, 2721) $out.ToString()
}

function New-WtDocxKind($Context) {
    $f = $Context.Plan.fields
    $out = [Text.StringBuilder]::new()
    foreach ($kind in '정기', '긴급', '기타') {
        $on = [string]$f.kind -ceq $kind
        [void]$out.Append((New-WtDocxRun "$(if ($on) { '■' } else { '□' }) $kind" $false 0 '' $false))
        if ($kind -cne '기타') { [void]$out.Append((New-WtDocxRun '  ' $false 0 '' $false)) }
        elseif ($on -and [string]$f.kindText) { [void]$out.Append((New-WtDocxRun ': ' $false 0 '' $false)).Append((New-WtDocxRuns $Context ([string]$f.kindText) $false 0 '' $false $false)) }
    }
    foreach ($pair in @('작업 번호: ', [string]$f.number), @('계획 ', [string]$f.version)) {
        [void]$out.Append((New-WtDocxRun "   /   $($pair[0])" $false 0 '' $false)).Append((New-WtDocxRuns $Context $pair[1] $false 0 '' $false $false))
    }
    New-WtDocxParagraph $out.ToString() '' $false
}

$script:docxStepWidths = 907, 1531, 6293, 1361
$script:docxPlainMarks = [char[]]"{[`r`n`t"

function New-WtDocxStep($Context, $Step, [int]$Number) {
    $detail = [Text.StringBuilder]::new()
    if ([string]$Step.title) {
        foreach ($line in (Split-WtDocxLines ([string]$Step.title))) { [void]$detail.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $line $true 20 '6EADFF' $false $false) '' $true)) }
    }
    $looks = @{ $true = (Get-WtDocxLook $false 17 '' $true); $false = (Get-WtDocxLook $false 0 '' $false) }
    foreach ($line in $Step.lines) {
        $mono = Test-WtWorkplanCommand $line
        $text = [string]$line.text
        if ($text.Length -and $text.IndexOfAny($script:docxPlainMarks) -lt 0 -and -not $script:docxBad.IsMatch($text)) {
            [void]$detail.Append($script:docxDetail).Append($looks[$mono]).Append([Security.SecurityElement]::Escape($text)).Append('</w:t></w:r></w:p>')
            continue
        }
        foreach ($part in (Split-WtDocxLines $text)) { [void]$detail.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $part $false $(if ($mono) { 17 } else { 0 }) '' $mono $false) '' $true)) }
    }
    if (-not $detail.Length) { [void]$detail.Append((New-WtDocxParagraph '' '' $true)) }
    $widths = $script:docxStepWidths
    New-WtDocxRow ((New-WtDocxCell $widths[0] (New-WtDocxLines $Context "$Number`n$($Step.phase)" 'center' 0 $false $true) 'F2F2F2' '') +
        (New-WtDocxCell $widths[1] (New-WtDocxLines $Context ([string]$Step.time) 'center' 0 $false $false) '' '') +
        (New-WtDocxCell $widths[2] $detail.ToString() '' '') +
        (New-WtDocxCell $widths[3] (New-WtDocxLines $Context ([string]$Step.who) 'center' 0 $false $true) '' '')) 0 $false
}

function New-WtDocxFront($Context) {
    $f = $Context.Plan.fields
    (New-WtDocxTitle) + (New-WtDocxGap 80) + (New-WtDocxInfo $Context) + (New-WtDocxGap 80) +
    (New-WtDocxPairs @(@('작업 구분', (New-WtDocxKind $Context)), @('작업 이유', (New-WtDocxLines $Context ([string]$f.reason) '' 0 $false $false)), @('서비스 영향', (New-WtDocxLines $Context ([string]$f.impact) '' 0 $false $false))) '') + (New-WtDocxGap 80) +
    (New-WtDocxPairs @(, @('사전 준비', (New-WtDocxLines $Context ([string]$f.prepare) '' 0 $false $false))) 'EEEEEE') + (New-WtDocxGap 120) + (New-WtDocxHeading '작업 계획')
}

function New-WtDocxBack($Context) {
    $f = $Context.Plan.fields
    $rows = foreach ($pair in @('판단 기준', 'criteria'), @('결정 시한', 'deadline'), @('복구 절차', 'procedure'), @('협조 및 통보', 'notify')) { , @($pair[0], (New-WtDocxLines $Context ([string]$f.($pair[1])) '' 0 $false $false)) }
    (New-WtDocxGap 120) + (New-WtDocxHeading '중단 및 원복 계획') + (New-WtDocxPairs $rows 'EEEEEE') + (New-WtDocxGap 20)
}

function New-WtDocxParts([string]$Body) {
    $font = $script:docxFont
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $word = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
    $small = { param($text) New-WtDocxRun $text $false 16 '' $false }
    $field = { param($name) "<w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:fldChar w:fldCharType=`"begin`"/></w:r><w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:instrText xml:space=`"preserve`"> $name </w:instrText></w:r><w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:fldChar w:fldCharType=`"separate`"/></w:r>$(& $small '1')<w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:fldChar w:fldCharType=`"end`"/></w:r>" }
    [ordered]@{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        "<Override PartName=`"/word/document.xml`" ContentType=`"$word.document.main+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$word.styles+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$word.settings+xml`"/>" +
        "<Override PartName=`"/word/header1.xml`" ContentType=`"$word.header+xml`"/><Override PartName=`"/word/footer1.xml`" ContentType=`"$word.footer+xml`"/>" +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/><Relationship Id=`"rId2`" Type=`"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties`" Target=`"docProps/core.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/extended-properties`" Target=`"docProps/app.xml`"/></Relationships>"
        'word/document.xml' = "<w:document $($script:docxNs) xmlns:r=`"$rel`"><w:body>$Body<w:sectPr><w:headerReference w:type=`"default`" r:id=`"rId3`"/><w:footerReference w:type=`"default`" r:id=`"rId4`"/><w:pgSz w:w=`"11906`" w:h=`"16838`"/><w:pgMar w:top=`"850`" w:right=`"907`" w:bottom=`"850`" w:left=`"907`" w:header=`"397`" w:footer=`"397`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/header`" Target=`"header1.xml`"/><Relationship Id=`"rId4`" Type=`"$rel/footer`" Target=`"footer1.xml`"/></Relationships>"
        'word/styles.xml' = "<w:styles $($script:docxNs)><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"$font`" w:hAnsi=`"$font`" w:eastAsia=`"$font`" w:cs=`"$font`"/><w:color w:val=`"000000`"/><w:sz w:val=`"19`"/><w:szCs w:val=`"19`"/><w:lang w:val=`"en-US`" w:eastAsia=`"ko-KR`" w:bidi=`"ar-SA`"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:autoSpaceDE w:val=`"0`"/><w:autoSpaceDN w:val=`"0`"/><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"240`" w:lineRule=`"auto`"/></w:pPr></w:pPrDefault></w:docDefaults>" +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
        '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="40"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style></w:styles>'
        'word/settings.xml' = "<w:settings $($script:docxNs)><w:defaultTabStop w:val=`"800`"/><w:characterSpacingControl w:val=`"doNotCompress`"/><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat><w:themeFontLang w:val=`"en-US`" w:eastAsia=`"ko-KR`"/></w:settings>"
        'word/header1.xml' = "<w:hdr $($script:docxNs)>$(New-WtDocxParagraph (& $small '작업계획서') 'left' $false)</w:hdr>"
        'word/footer1.xml' = "<w:ftr $($script:docxNs)>$(New-WtDocxParagraph ((& $field 'PAGE') + (& $small ' / ') + (& $field 'NUMPAGES')) 'right' $false)</w:ftr>"
        'docProps/core.xml' = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>WorkTool</dc:creator><cp:lastModifiedBy>WorkTool</cp:lastModifiedBy></cp:coreProperties>'
        'docProps/app.xml' = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>WorkTool</Application></Properties>'
    }
}

<#
나눠 만들기. 60단계면 1초쯤 걸려서, 화면은 한 번에 정한 시간만큼씩 만든다(그사이 글을 쳐도 된다. 계획서 객체는 바뀌지 않는다).
  $build = New-WtWorkplanDocxBuild $plan; while (Step-WtWorkplanDocxBuild $build 15) { … }; $bytes = Complete-WtWorkplanDocxBuild $build
#>
function New-WtWorkplanDocxBuild([Parameter(Mandatory)]$Plan) {
    @{ Context = @{ Plan = $Plan; Numbers = (Get-WtWorkplanNumbers $Plan) }; Out = [Text.StringBuilder]::new(); Front = $false; Next = 0 }
}
function Step-WtWorkplanDocxBuild($Build, [int]$Milliseconds) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $steps = $Build.Context.Plan.steps
    if (-not $Build.Front) { $Build.Front = $true; [void]$Build.Out.Append((New-WtDocxFront $Build.Context)) }
    $rows = if ($Build.Rows) { $Build.Rows } else { $Build.Rows = [Text.StringBuilder]::new(); $Build.Rows }
    while ($Build.Next -lt $steps.Count) {
        if ($watch.ElapsedMilliseconds -ge $Milliseconds) { return $true }
        [void]$rows.Append((New-WtDocxStep $Build.Context $steps[$Build.Next] ($Build.Next + 1)))
        $Build.Next++
    }
    $false
}
function Complete-WtWorkplanDocxBuild($Build) {
    while (Step-WtWorkplanDocxBuild $Build 1000) { }
    $widths = $script:docxStepWidths
    $head = New-WtDocxRow ((New-WtDocxLabel $widths[0] '단계' 'E8E8E8') + (New-WtDocxLabel $widths[1] "예정 구간`n소요" 'E8E8E8') + (New-WtDocxLabel $widths[2] '상세 작업 내용 및 정상 확인' 'E8E8E8') + (New-WtDocxLabel $widths[3] '담당' 'E8E8E8')) 0 $true
    [void]$Build.Out.Append((New-WtDocxTable $widths ($head + $Build.Rows.ToString()))).Append((New-WtDocxBack $Build.Context))
    $memory = [IO.MemoryStream]::new()
    try {
        $archive = [IO.Compression.ZipArchive]::new($memory, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($part in (New-WtDocxParts $Build.Out.ToString()).GetEnumerator()) {
                $entry = $archive.CreateEntry($part.Key, [IO.Compression.CompressionLevel]::Optimal)
                $entry.LastWriteTime = $script:docxTime
                $bytes = [Text.UTF8Encoding]::new($false).GetBytes("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n$($part.Value)")
                $stream = $entry.Open()
                try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
            }
        } finally { $archive.Dispose() }
        , $memory.ToArray()
    } finally { $memory.Dispose() }
}

function ConvertTo-WtWorkplanDocx([Parameter(Mandatory)]$Plan) { Complete-WtWorkplanDocxBuild (New-WtWorkplanDocxBuild $Plan) }

Export-ModuleMember -Function ConvertTo-WtWorkplanDocx, New-WtWorkplanDocxBuild, Step-WtWorkplanDocxBuild, Complete-WtWorkplanDocxBuild
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanDocx.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanFind.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanFind' -ScriptBlock {
# 작업계획서의 찾아 바꾸기 막대: 지금 계획서의 모든 칸에서 찾고(작업 일자 빼고) 하나씩 · 모두 바꾼다.
# 찾기 · 바꾸기 계산은 WorkplanData.psm1(저장한 글 기준, 자리표 안은 건드리지 않는다), 찾은 자리를 칠하고 보이는 것은 WorkplanDoc.psm1,
# 계획서를 바꾸는 것은 Workplan.psm1이 한다(On). 막대의 모양은 메모와 같은 것(Ui.psm1의 New-WtFindBar)을 쓴다.
#   New-WtPlanFind -On @{ Plan { 지금 계획서 } · Blocked { 바꿀 수 없는 이유 } · Close { 열린 칸을 닫고 저장 } · Apply { param($Result, $Text) } }
#   Open-WtPlanFind [-Replace] [-Text] [-Key] · Close-WtPlanFind · Move-WtPlanFind [-Back] · Request-WtPlanFind · Invoke-WtPlanFindKey
# 칸은 열지 않고 보기만 한다. 열린 칸이 있으면 먼저 닫아 저장한다(찾은 자리는 저장한 글의 자리다).

$ErrorActionPreference = 'Stop'

Register-WtSettingDefault 'workplan.find.case' $false
Register-WtSettingDefault 'workplan.find.regex' $false

$script:find = $null
$script:waitMs = 120      # 이만큼 멈춘 뒤 마지막 글로 찾는다
$script:settingHandler = $false

function New-WtPlanFind([hashtable]$On) {
    if ($script:find) { $script:find.Timer.Stop() }
    $find = New-WtFindBar 'workplan.find' 'Plan-Find'
    Set-WtStyle $find.Rows 'Plan.FindRows'
    foreach ($pair in @($find.Query, '찾을 글'), @($find.Replace, '바꿀 글')) { [System.Windows.Automation.AutomationProperties]::SetName($pair[0], $pair[1]) }
    [System.Windows.Automation.AutomationProperties]::SetLiveSetting($find.Count, 'Polite')
    $find.On = $On
    $find.Hits = @(); $find.At = -1        # 찾은 자리 · 지금 자리(-1이면 없음)
    $find.Anchor = $null                   # 여기부터 찾는다: @{ Key; Line; Start }
    $find.Seen = $null                     # 마지막으로 찾은 계획서(바뀌었는지 가려낸다)
    $find.Asked = $false
    $script:find = $find
    $find.Timer = [System.Windows.Threading.DispatcherTimer]::new()
    $find.Timer.Interval = [TimeSpan]::FromMilliseconds($script:waitMs)
    $find.Timer.Add_Tick({ Complete-WtPlanFindTyping })
    $find.Close.Add_Click({ [void](Close-WtPlanFind) })
    $find.Next.Add_Click({ Move-WtPlanFind })
    $find.Prev.Add_Click({ Move-WtPlanFind -Back })
    $find.One.Add_Click({ Invoke-WtPlanReplace })
    $find.All.Add_Click({ Invoke-WtPlanReplace -All })
    $find.Query.Add_TextChanged({ $script:find.Timer.Stop(); $script:find.Timer.Start() })
    $find.Query.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Move-WtPlanFind -Back:([bool]((Get-WtKeyModifiers) -band [System.Windows.Input.ModifierKeys]::Shift)) } })
    $find.Replace.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Invoke-WtPlanReplace } })
    $find.Bar.Add_PreviewKeyDown({
            param($s, $e)
            $key = if ($e.Key -eq 'System') { $e.SystemKey } else { $e.Key }
            if (Invoke-WtFindOptionKey $script:find $key (Get-WtKeyModifiers)) { $e.Handled = $true }
        })
    if (-not $script:settingHandler) {
        $script:settingHandler = $true
        Register-WtSettingHandler {
            param($key, $value)
            if ($key -notin 'workplan.find.case', 'workplan.find.regex' -or -not $script:find) { return }
            $button = if ($key -ceq 'workplan.find.case') { $script:find.Case } else { $script:find.Regex }
            if ($button.IsChecked -ne [bool]$value) {
                $button.Tag.Syncing = $true
                try { $button.IsChecked = [bool]$value } finally { $button.Tag.Syncing = $false }
            }
            if (Test-WtPlanFindOpen) { Update-WtPlanFind -Here }
        }
    }
    $find.Bar
}

function Test-WtPlanFindOpen { [bool]($script:find -and $script:find.Bar.Visibility -eq 'Visible') }
function Invoke-WtPlanFindOn([string]$Name, [object[]]$Arguments) { & $script:find.On[$Name] @Arguments }

function Open-WtPlanFind([switch]$Replace, [string]$Text = '', [string]$Key = '') {
    $find = $script:find
    if (-not $find -or -not (Invoke-WtPlanFindOn 'Plan')) { return $false }
    Invoke-WtPlanFindOn 'Close'
    $opened = -not (Test-WtPlanFindOpen)
    $find.Bar.Visibility = 'Visible'
    $find.ReplaceRow.Visibility = if ($Replace) { 'Visible' } elseif ($opened) { 'Collapsed' } else { $find.ReplaceRow.Visibility }
    if ($Key) { $find.Anchor = @{ Key = $Key; Line = 0; Start = 0 } }
    if ($Text -and (-not $Replace -or -not $find.Query.Text)) { $find.Query.Text = $Text }
    $find.Timer.Stop()
    if ($find.Query.Text) { Update-WtPlanFind -Here } else { Update-WtPlanFind }
    [void]$find.Query.Focus()
    $find.Query.SelectAll()
    $true
}

function Close-WtPlanFind {
    $find = $script:find
    if (-not (Test-WtPlanFindOpen)) { return $false }
    $find.Timer.Stop()
    $had = $find.Bar.IsKeyboardFocusWithin
    $key = if ($find.At -ge 0) { $find.Hits[$find.At].Key } elseif ($find.Anchor) { $find.Anchor.Key } else { '' }
    $find.Bar.Visibility = 'Collapsed'
    $find.Hits = @(); $find.At = -1; $find.Seen = $null
    Set-WtPlanDocFound @() -1
    if ($had) { Set-WtPlanCellFocus $key }
    $true
}

function Reset-WtPlanFind {
    if (-not $script:find) { return }
    $script:find.Anchor = $null; $script:find.At = -1; $script:find.Hits = @()
    if (-not (Test-WtPlanFindOpen)) { return }
    if (Invoke-WtPlanFindOn 'Plan') { Update-WtPlanFind } else { [void](Close-WtPlanFind) }
}

function Request-WtPlanFind {
    $find = $script:find
    if (-not (Test-WtPlanFindOpen) -or $find.Asked) { return }
    $find.Asked = $true
    [void]$find.Bar.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
            $script:find.Asked = $false
            if (-not (Test-WtPlanFindOpen) -or [object]::ReferenceEquals((Invoke-WtPlanFindOn 'Plan'), $script:find.Seen)) { return }
            try { Update-WtPlanFind } catch { Show-WtError $_ '찾기' }
        })
}

function Complete-WtPlanFindTyping {
    if (-not $script:find.Timer.IsEnabled) { return }
    $script:find.Timer.Stop()
    try { Update-WtPlanFind -Here } catch { Show-WtError $_ '찾기' }
}

function Update-WtPlanFind([switch]$Here) {
    $find = $script:find
    $plan = Invoke-WtPlanFindOn 'Plan'
    $now = if ($find.At -ge 0 -and $find.At -lt $find.Hits.Count) { $find.Hits[$find.At] }
    if ($now) { $find.Anchor = @{ Key = $now.Key; Line = $now.Line; Start = $now.Start } }
    $find.Seen = $plan
    $find.At = -1
    $problem = ''
    try { $find.Hits = if ($plan) { Find-WtWorkplanText $plan $find.Query.Text -CaseSensitive:($find.Case.IsChecked -eq $true) -RegexMode:($find.Regex.IsChecked -eq $true) } else { @() } }
    catch {
        $problem = Get-WtFindProblem $_.Exception
        if (-not $problem) { throw }
        $find.Hits = @()
    }
    if ($find.Hits.Count -and $find.Anchor) {
        if ($Here) { $find.At = Get-WtPlanFindFrom $plan $find.Anchor }
        elseif ($now) { for ($i = 0; $i -lt $find.Hits.Count; $i++) { $hit = $find.Hits[$i]; if ($hit.Key -ceq $now.Key -and $hit.Line -eq $now.Line -and $hit.Start -eq $now.Start) { $find.At = $i; break } } }
    } elseif ($find.Hits.Count -and $Here) { $find.At = 0 }
    Show-WtPlanFind $problem -Scroll:$Here
}

function Get-WtPlanFindFrom($Plan, $Anchor) {
    $rank = @{}
    foreach ($key in (Get-WtWorkplanFindKeys $Plan)) { $rank[$key] = $rank.Count }
    $mine = if ($rank.ContainsKey($Anchor.Key)) { $rank[$Anchor.Key] } else { 0 }
    for ($i = 0; $i -lt $script:find.Hits.Count; $i++) {
        $hit = $script:find.Hits[$i]
        $other = $rank[$hit.Key]
        if ($other -gt $mine -or ($other -eq $mine -and ($hit.Line -gt $Anchor.Line -or ($hit.Line -eq $Anchor.Line -and $hit.Start -ge $Anchor.Start)))) { return $i }
    }
    0
}

function Show-WtPlanFind([string]$Problem = '', [string]$Text = '', [switch]$Scroll) {
    $find = $script:find
    $find.Total = $find.Hits.Count
    Set-WtFindBarError $find $Problem
    Update-WtFindBarButtons $find (Invoke-WtPlanFindOn 'Blocked')
    if (-not $Problem) {
        $find.Count.Text = if (-not $find.Query.Text) { '' } elseif ($Text) { $Text } elseif (-not $find.Total) { '0개' } elseif ($find.At -ge 0) { "$($find.At + 1)/$($find.Total)" } else { "$($find.Total)개" }
    }
    Set-WtPlanDocFound $find.Hits $find.At
    if ($Scroll -and $find.At -ge 0) { Show-WtPlanFound $find.Hits[$find.At] }
}

function Move-WtPlanFind([switch]$Back) {
    $find = $script:find
    if (-not (Test-WtPlanFindOpen)) { return }
    Invoke-WtPlanFindOn 'Close'
    $typing = $find.Timer.IsEnabled
    Complete-WtPlanFindTyping
    if (-not [object]::ReferenceEquals((Invoke-WtPlanFindOn 'Plan'), $find.Seen)) { Update-WtPlanFind }
    $n = $find.Hits.Count
    if (-not $n) { return }
    if ($find.At -lt 0) { $find.At = if ($find.Anchor) { Get-WtPlanFindFrom $find.Seen $find.Anchor } elseif ($Back) { $n - 1 } else { 0 } }
    elseif (-not $typing) { $find.At = ($find.At + $(if ($Back) { $n - 1 } else { 1 })) % $n }
    Show-WtPlanFind -Scroll
}

function Invoke-WtPlanReplace([switch]$All) {
    $find = $script:find
    try {
        if (-not (Test-WtPlanFindOpen)) { return }
        Invoke-WtPlanFindOn 'Close'
        Complete-WtPlanFindTyping
        $plan = Invoke-WtPlanFindOn 'Plan'
        if (-not [object]::ReferenceEquals($plan, $find.Seen)) { Update-WtPlanFind }
        if (-not $plan -or $find.Error -or (Invoke-WtPlanFindOn 'Blocked')) { return }
        if ($find.ReplaceRow.Visibility -ne 'Visible' -or -not $find.Hits.Count) { return }
        $regexMode = $find.Regex.IsChecked -eq $true
        $text = if ($regexMode) { ConvertTo-WtRegexReplacement $find.Replace.Text } else { $find.Replace.Text }
        if ($All) {
            $result = Set-WtWorkplanText $plan @($find.Hits) $text -RegexMode:$regexMode
            $notice = "$($result.Changed)곳을 바꿨습니다."
            if ($result.Skipped) { $notice += " 자리표가 되거나 깨지는 $($result.Skipped)곳은 그대로 두었습니다." }
            Set-WtPlanDocFound @() -1 -Later
            if ($result.Changed -or $result.Skipped) { Invoke-WtPlanFindOn 'Apply' $result, $notice }
            $find.At = -1; $find.Anchor = $null
            Update-WtPlanFind
            Show-WtPlanFind -Text "$($result.Changed)개 바꿈"
            return
        }
        if ($find.At -lt 0) { Move-WtPlanFind; return }
        $hit = $find.Hits[$find.At]
        $result = Set-WtWorkplanText $plan @($hit) $text -RegexMode:$regexMode
        $length = $hit.Length
        if ($result.Skipped) { Invoke-WtPlanFindOn 'Apply' $result, '바꾸면 자리표가 되거나 깨져서 그대로 두었습니다.' }
        else {
            $length = (Get-WtPlanFindInsert $hit $text $regexMode).Length
            if ($result.Changed) { Invoke-WtPlanFindOn 'Apply' $result, '' }
        }
        $find.At = -1
        $find.Anchor = @{ Key = $hit.Key; Line = $hit.Line; Start = $hit.Start + $length }
        Update-WtPlanFind -Here
    } catch { Show-WtError $_ '바꾸기' }
}
function Get-WtPlanFindInsert($Hit, [string]$Text, [bool]$RegexMode) { ($(if ($RegexMode) { $Hit.Match.Result($Text) } else { $Text })).Replace("`r`n", ' ') }

function Invoke-WtPlanFindKey($Key, $Modifiers, [string]$Text = '', [string]$CellKey = '') {
    $none = $Modifiers -eq [System.Windows.Input.ModifierKeys]::None
    $shift = $Modifiers -eq [System.Windows.Input.ModifierKeys]::Shift
    if ($Modifiers -eq [System.Windows.Input.ModifierKeys]::Control -and $Key -in 'F', 'H') { return Open-WtPlanFind -Replace:($Key -eq 'H') -Text $Text -Key $CellKey }
    if ($Key -eq 'F3' -and ($none -or $shift)) {
        if ((Test-WtPlanFindOpen) -and $script:find.Query.Text) { Move-WtPlanFind -Back:$shift; return $true }
        return Open-WtPlanFind -Text $Text -Key $CellKey
    }
    if ($Key -eq 'Escape' -and $none) { return Close-WtPlanFind }
    $false
}

Export-ModuleMember -Function New-WtPlanFind, Test-WtPlanFindOpen, Open-WtPlanFind, Close-WtPlanFind, Reset-WtPlanFind, Request-WtPlanFind, Move-WtPlanFind, Invoke-WtPlanFindKey
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanFind.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanSide.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanSide' -ScriptBlock {
# 작업계획서의 오른쪽 카드: 확인(내기 전에 찾은 잘못 · 빠진 것 · 만든 파일)과 단계(목차)를 오간다.
# 그리기만 한다. 누른 것은 On으로 알리고, 계획서를 고치는 일은 Workplan.psm1이 한다.
#   New-WtPlanSide -On @{ Issue { param($Issue) } · Allow { param($Issues) } · Convert { param($Check) } · Go { param($Id) } · Act { param($What, $Arg) } }
#   Update-WtPlanChecks · Update-WtPlanOutline · Set-WtPlanOutlineCurrent

$ErrorActionPreference = 'Stop'

$script:side = $null
$script:checkLimit = 30   # 확인 하나에 처음 보이는 줄 수. 더 있으면 「n건 더」

function New-WtPlanSide([hashtable]$On) {
    $checks = [Windows.Controls.StackPanel]::new(); Set-WtStyle $checks 'Plan.Checks'
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.Focusable = $false; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
    $scroll.Content = $checks
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.Outline'
    [Windows.Automation.AutomationProperties]::SetName($list, '단계 목차')
    $line = [Windows.Controls.Border]::new(); Set-WtStyle $line 'Plan.InsertLine'; $line.VerticalAlignment = 'Top'; $line.Visibility = 'Collapsed'
    $outline = [Windows.Controls.Grid]::new()
    foreach ($x in $list, $line) { [void]$outline.Children.Add($x) }
    $outline.Visibility = 'Collapsed'
    $body = [Windows.Controls.Grid]::new()
    foreach ($x in $scroll, $outline) { [void]$body.Children.Add($x) }
    $root = New-WtSidePanel -Content $body -Side Right -Key 'workplan.sideCollapsed' -Title '확인' -Width 288

    $head = $root.FindName('Header')
    $root.FindName('Title').Visibility = 'Collapsed'
    $tabs = [Windows.Controls.Border]::new(); Set-WtStyle $tabs 'Plan.SideTabs'
    $row = New-WtStack Horizontal
    $tabs.Child = $row
    $script:side = @{ Root = $root; Checks = $checks; Scroll = $scroll; List = $list; Outline = $outline; Line = $line; Tabs = @{}; Counts = @{}; On = $(if ($On) { $On } else { @{} })
        Sign = ''; More = [Collections.Generic.HashSet[string]]::new(); Rows = [Collections.Generic.List[object]]::new(); Builds = [Collections.Generic.List[object]]::new(); BuildKey = ''; BuildFound = @{}; Plan = $null; Numbers = $null; ReadOnly = $false; Items = @(); Press = $null; Drag = $null; Timer = $null; Filling = $false }
    foreach ($pair in @('checks', '확인'), @('steps', '단계')) {
        $tab = [Windows.Controls.RadioButton]::new(); Set-WtStyle $tab 'Plan.SideTab'
        $tab.GroupName = 'PlanSide'; $tab.Tag = $pair[0]
        $text = New-WtStack Horizontal
        $label = [Windows.Controls.TextBlock]::new(); $label.Text = $pair[1]; $label.VerticalAlignment = 'Center'
        $count = New-WtText '' 'Plan.SideTabCount'
        foreach ($x in $label, $count) { [void]$text.Children.Add($x) }
        $tab.Content = $text
        [Windows.Automation.AutomationProperties]::SetName($tab, $pair[1])
        $script:side.Tabs[$pair[0]] = $tab; $script:side.Counts[$pair[0]] = $count
        $tab.IsChecked = $pair[0] -eq 'checks'
        $tab.Add_Checked({ param($s, $e) Set-WtPlanSideTab ([string]$s.Tag) })
        [void]$row.Children.Add($tab)
    }
    [Windows.Controls.DockPanel]::SetDock($tabs, 'Left')
    $head.Children.Insert(1, $tabs)

    $list.Add_PreviewMouseLeftButtonDown({ param($s, $e) $script:side.Press = @{ Item = (Get-WtPlanOutlineItem $e.OriginalSource); At = $e.GetPosition($s) } })
    $list.Add_PreviewMouseMove({
            param($s, $e)
            $press = $script:side.Press
            if (-not $press -or $e.LeftButton -ne 'Pressed' -or -not $press.Item -or $script:side.ReadOnly) { return }
            $y = $e.GetPosition($s).Y
            if (-not $script:side.Drag) {
                if ([Math]::Abs($y - $press.At.Y) -lt 5) { return }
                Start-WtPlanOutlineDrag $press.Item.Id
                if (-not $script:side.Drag) { return }
            }
            Move-WtPlanOutlineDrag $y
            $e.Handled = $true
        })
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $press = $script:side.Press
            $script:side.Press = $null
            if ($script:side.Drag) { Stop-WtPlanOutlineDrag; $s.ReleaseMouseCapture(); $e.Handled = $true; return }
            if ($press -and $press.Item) { Invoke-WtPlanSideOn 'Go' $press.Item.Id }
        })
    $list.Add_LostMouseCapture({ $script:side.Drag = $null; $script:side.Line.Visibility = 'Collapsed'; if ($script:side.Timer) { $script:side.Timer.Stop() } })
    $list.Add_PreviewKeyDown({ param($s, $e) if (Invoke-WtPlanOutlineKey $e.Key $e.SystemKey (Get-WtKeyModifiers)) { $e.Handled = $true } })
    $root
}

function Invoke-WtPlanSideOn([string]$Name, [object[]]$Arguments = @()) { $handler = $script:side.On[$Name]; if ($handler) { & $handler @Arguments } }
function Set-WtPlanSideTab([string]$Name) {
    $script:side.Scroll.Visibility = if ($Name -eq 'checks') { 'Visible' } else { 'Collapsed' }
    $script:side.Outline.Visibility = if ($Name -eq 'checks') { 'Collapsed' } else { 'Visible' }
}

function Hide-WtPlanSideOverlay {
    $root = $script:side.Root
    $expanded = $root.FindName('Expanded')
    if ($expanded.Visibility -ne 'Visible' -or $root.ActualWidth -ge $expanded.ActualWidth -or -not $expanded.ActualWidth) { return }
    $was = Get-WtSetting 'workplan.sideCollapsed'
    $root.FindName('Collapse').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    Set-WtSetting 'workplan.sideCollapsed' $was -UiState -Deferred
}

# ---- 확인
function Format-WtPlanGap([datetime]$Date, [datetime]$Today) {
    $days = ($Date.Date - $Today.Date).Days
    if ($days -eq 0) { '오늘' } elseif ($days -gt 0) { "${days}일 뒤" } else { "$(-$days)일 지남" }
}

function Get-WtPlanIssueText($Issue) {
    $side = $script:side
    if (-not $Issue.Step -and $Issue.Check -ceq '빈칸') { return Get-WtPlanFieldLabel $Issue.Field }
    $raw = [string]$Issue.Text
    $plain = (-not $Issue.Step -and $Issue.Field -ceq 'title') -or $Issue.Field -ceq 'who'
    $show = { param($text) if ($plain) { $text } else { @(Split-WtWorkplanText $text $side.Plan $side.Numbers | ForEach-Object Text) -join '' } }
    $whole = & $show $raw
    if ($whole.Length -le 18 -or $null -eq $Issue.Start -or $Issue.Check -ceq '요일') { return $whole }
    $from = [int]$Issue.Start
    while ($from -gt 0 -and $raw[$from - 1] -notin ' ', '/', "`t") { $from-- }
    $tail = $raw.Substring($from)
    $end = $tail.IndexOf(' ')
    if ($end -gt 0 -and $Issue.Match.IndexOf(' ') -lt 0 -and $end -gt ($Issue.Start - $from) + $Issue.Length) { $tail = $tail.Substring(0, $end) }
    & $show $tail
}

function Add-WtPlanCheckHead([string]$Level, [string]$Title, [string]$Count, [string]$Tip) {
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Plan.CheckHead'
    $icon = New-WtIcon $(switch ($Level) { 'error' { 0xEB90 } 'warning' { 0xE814 } default { 0xEC61 } })
    Set-WtStyle $icon $(if ($Level -in 'error', 'warning') { "Plan.CheckIcon.$Level" } else { 'Plan.CheckIcon' })
    [Windows.Automation.AutomationProperties]::SetName($icon, $(switch ($Level) { 'error' { '오류' } 'warning' { '경고' } default { '정상' } }))
    $number = New-WtText $Count 'Plan.CheckCount'
    [Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [Windows.Controls.DockPanel]::SetDock($number, 'Right')
    foreach ($x in $icon, $number, (New-WtText $Title 'Plan.CheckTitle')) { [void]$head.Children.Add($x) }
    if ($Tip) { $head.ToolTip = $Tip }
    [void]$script:side.Checks.Children.Add($head)
}
function Add-WtPlanCheckLine { $line = [Windows.Controls.Border]::new(); Set-WtStyle $line 'Plan.CheckLine'; [void]$script:side.Checks.Children.Add($line) }

function Add-WtPlanCheckRow($Issue, [string]$Place, [string]$Text, [bool]$Allow) {
    $row = (Get-WtStyleDictionary Document)['Plan.CheckRowBody'].LoadContent()
    $button = $row.FindName('Row'); $allowButton = $row.FindName('Allow')
    $row.FindName('Place').Text = $Place
    $row.FindName('Text').Text = $Text
    $button.ToolTip = $Text
    [Windows.Automation.AutomationProperties]::SetName($button, "$Place $Text")
    $entry = @{ Issue = $Issue; Index = -1; Button = $button; Allow = $(if ($Allow) { $allowButton }) }
    $button.Tag = $entry
    $button.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'Issue' @(, $s.Tag.Issue) })
    if ($Allow) {
        $allowButton.Tag = $entry
        [Windows.Automation.AutomationProperties]::SetName($allowButton, "괜찮음 $Place $Text")
        $allowButton.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'Allow' @(, $s.Tag.Issue) })
        $button.ContextMenu = New-WtHomePinContextMenu
        [void]$button.ContextMenu.Items.Add((New-WtMenuItem '괜찮음' { param($v) Invoke-WtPlanSideOn 'Allow' @(, $v.Issue) } $entry))
    } else { $allowButton.Visibility = 'Collapsed' }
    [void]$script:side.Checks.Children.Add($row)
    $script:side.Rows.Add($entry)
}

<#
확인을 다시 그린다. 보일 것이 그대로면 손대지 않는다.
맨 위는 늘 작업 일자 줄, 그다음 걸린 확인(차례대로), 끝에 깨끗한 단계 참조 · 날짜와 만든 파일
#>
function Update-WtPlanChecks($Plan, [object[]]$Issues, $Counts, [datetime]$Today, [bool]$ReadOnly) {
    $side = $script:side
    $side.Plan = $Plan; $side.ReadOnly = $ReadOnly
    $side.Numbers = if ($Plan) { Get-WtWorkplanNumbers $Plan }
    $side.Counts['checks'].Text = if ($Plan) { [string]$Issues.Count } else { '' }
    $list = @(foreach ($issue in $Issues) { @{ Issue = $issue; Place = $(if ($issue.Step) { "$($side.Numbers[$issue.Step])단계" } else { '기본' }); Text = $(if ($null -eq $issue.Start) { [string]$issue.Text } else { Get-WtPlanIssueText $issue }) } })
    $convert = @{}
    if ($Plan -and -not $ReadOnly) { foreach ($check in (Get-WtWorkplanChecks)) { if ($check.Convert) { $convert[$check.Name] = Test-WtWorkplanConvert $Plan @($Issues | Where-Object Check -CEQ $check.Name) } } }
    $sign = if ($Plan) {
        "$(@($convert.Keys | Sort-Object | ForEach-Object { "$_$($convert[$_])" }) -join ',')|$($Plan.date)|$($Today.Ticks)|$ReadOnly|$($Counts.Dates),$($Counts.Refs),$($Counts.Sites)|$(@($Plan.builds | ForEach-Object { "$($_.n)@$($_.at)" }) -join ';')|$(@($side.More) -join ',')|" +
        (@($list | ForEach-Object { "$($_.Issue.Check)/$($_.Issue.Level)/$($_.Issue.Step)/$($_.Issue.Field)/$($_.Issue.Line)/$($_.Issue.Start)/$($_.Issue.Length)/$($_.Place)/$($_.Text)" }) -join "`n")
    } else { '' }
    if ($side.Sign -ceq $sign) {
        foreach ($row in $side.Rows) { $match = $list[$row.Index]; if ($match) { $row.Issue = $match.Issue } }
        return
    }
    $side.Sign = $sign
    $focusAt = -1
    for ($i = 0; $i -lt $side.Rows.Count; $i++) { if ($side.Rows[$i].Button.IsKeyboardFocused -or ($side.Rows[$i].Allow -and $side.Rows[$i].Allow.IsKeyboardFocused)) { $focusAt = $i } }
    $inside = $side.Checks.IsKeyboardFocusWithin
    $side.Checks.Children.Clear(); $side.Rows.Clear(); $side.Builds.Clear()
    if (-not $Plan) { return }

    $date = ConvertFrom-WtDateText $Plan.date
    $dateIssues = @($list | Where-Object { $_.Issue.Check -ceq '작업 일자' })
    $level = if (@($dateIssues | Where-Object { $_.Issue.Level -ceq 'error' }).Count) { 'error' } elseif ($dateIssues.Count) { 'warning' } else { '' }
    if ($null -eq $date) { Add-WtPlanCheckHead $level '작업 일자 없음' '' '' }
    else { Add-WtPlanCheckHead $level (Format-WtDate $date -Kind text) (Format-WtPlanGap $date $Today) (Format-WtDate $date 'yyyy-MM-dd (ddd)') }   # 툴팁은 문서의 작업 일자 칸과 같은 글
    foreach ($one in $dateIssues) { if ($one.Issue.Text -like '*쉬는 날*') { Add-WtPlanIndexedRow $list $one $false } }

    foreach ($check in (Get-WtWorkplanChecks)) {
        if ($check.Name -ceq '작업 일자') { continue }
        $found = @($list | Where-Object { $_.Issue.Check -ceq $check.Name })
        $sites = $check.Name -ceq '빈칸' -and $Counts.Sites
        if (-not $found.Count -and -not $sites) { continue }
        Add-WtPlanCheckLine
        if ($found.Count) {
            Add-WtPlanCheckHead $found[0].Issue.Level $check.Name ([string]$found.Count) ''
            $shown = if ($side.More.Contains($check.Name)) { $found.Count } else { [Math]::Min($script:checkLimit, $found.Count) }
            for ($i = 0; $i -lt $shown; $i++) { Add-WtPlanIndexedRow $list $found[$i] ($check.Allow -and -not $ReadOnly) }
            if ($shown -lt $found.Count) {
                $more = New-WtButton "$($found.Count - $shown)건 더" -Kind Link; Set-WtStyle $more 'Plan.CheckMore'; $more.Tag = $check.Name
                $more.Add_Click({ param($s, $e) [void]$script:side.More.Add([string]$s.Tag); Invoke-WtPlanSideOn 'Again' })
                [void]$side.Checks.Children.Add($more)
            }
            if ($convert[$check.Name]) {
                $all = New-WtButton $(if ($check.Convert -ceq 'date') { '모두 작업 일자로' } else { '모두 잇기' }); Set-WtStyle $all 'Plan.CheckAll'; $all.Tag = $check.Name
                $all.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'Convert' ([string]$s.Tag) })
                [void]$side.Checks.Children.Add($all)
            }
        }
        if ($sites) { [void]$side.Checks.Children.Add((New-WtText "현장에서 적을 빈칸 $($Counts.Sites)" 'Plan.CheckNote')) }
    }
    $broken = @($list | ForEach-Object { $_.Issue.Check })
    $clean = @(if ('단계 참조' -cnotin $broken) { , @('단계 참조', [string]$Counts.Refs) }
        if (-not @($broken | Where-Object { $_ -cin '요일', '글로 적은 작업 일자', '지난 계획서 날짜', '다른 날짜' }).Count) { , @('날짜', [string]$Counts.Dates) })
    if ($clean.Count) { Add-WtPlanCheckLine; foreach ($pair in $clean) { Add-WtPlanCheckHead '' $pair[0] $pair[1] '' } }
    if ($Plan.builds.Count) {
        Add-WtPlanCheckLine
        [void]$side.Checks.Children.Add((New-WtText '만든 파일' 'Plan.BuildTitle'))
        foreach ($build in @($Plan.builds | Sort-Object { [long]$_.n } -Descending)) { Add-WtPlanBuildRow $build $Today }
    }
    Test-WtPlanBuilds
    if ($focusAt -ge 0 -and $side.Rows.Count) { [void]$side.Rows[[Math]::Min($focusAt, $side.Rows.Count - 1)].Button.Focus() }
    elseif ($inside) { [void]$side.Tabs['checks'].Focus() }
}
function Add-WtPlanBuildRow($Build, [datetime]$Today) {
    $path = [string]$Build.path
    $at = (ConvertFrom-WtStamp $Build.at).LocalDateTime
    $when = if ($at.Date -eq $Today.Date) { "오늘 $($at.ToString('HH:mm'))" } else { Format-WtDate $at -Kind table -Time -Today $Today }
    $name = New-WtText "v$($Build.n)" 'T.Body'; $time = New-WtText $when 'T.CaptionMuted'
    $col = New-WtStack
    foreach ($x in $name, $time) { [void]$col.Children.Add($x) }
    $row = [Windows.Controls.Button]::new(); Set-WtStyle $row 'Plan.BuildRow'
    $row.Content = $col; $row.Tag = $path
    [Windows.Automation.AutomationProperties]::SetName($row, "$($name.Text) $($time.Text) 열기")
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($row, $true)
    $row.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'File' @('open', [string]$s.Tag) })
    $row.ContextMenu = New-WtHomePinContextMenu
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '폴더에서 보기' { param($v) Invoke-WtPlanSideOn 'File' @('reveal', $v) } $path -Icon 0xE838))
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '경로 복사' { param($v) Invoke-WtPlanSideOn 'File' @('copy', $v) } $path -Icon 0xE8C8))
    [void]$script:side.Checks.Children.Add($row)
    $script:side.Builds.Add(@{ Path = $path; Row = $row; Texts = @(@($name, 'B.Text.Primary'), @($time, 'B.Text.Tertiary')) })
}
function Test-WtPlanBuilds([switch]$Again) {
    $side = $script:side
    if (-not $side) { return }
    $paths = [string[]]@($side.Builds | ForEach-Object { $_.Path } | Select-Object -Unique)
    $key = $paths -join '|'
    Update-WtPlanBuildRows
    if (-not $paths.Count -or ($side.BuildKey -ceq $key -and -not $Again)) { return }
    $side.BuildKey = $key
    try {
        [void](Start-WtWork -Script { param($paths) $found = @{}; foreach ($path in $paths) { if ($WtCancel.Value) { break }; $found[$path] = [IO.File]::Exists($path) }; $found } -ArgumentList (, $paths) -TimeoutMs 5000 -Context $key -OnDone {
                param($w)
                if ($w.State -ne 'done' -or -not $w.Result -or $script:side.BuildKey -cne $w.Context) { return }
                foreach ($path in $w.Result.Keys) { $script:side.BuildFound[$path] = $w.Result[$path] }
                Update-WtPlanBuildRows
            })
    } catch { }   # 화면 밖 작업이 밀렸으면 누를 수 있게 둔다(열 때 알린다)
}
function Update-WtPlanBuildRows {
    foreach ($build in $script:side.Builds) {
        $gone = $script:side.BuildFound[$build.Path] -eq $false
        $build.Row.IsEnabled = -not $gone
        $build.Row.ToolTip = if ($gone) { "파일을 찾지 못했습니다. 옮기거나 지웠거나 연결되지 않은 폴더입니다.`n$($build.Path)" } else { $build.Path }
        foreach ($text in $build.Texts) { Set-WtResource $text[0] Foreground $(if ($gone) { 'B.Text.Disabled' } else { $text[1] }) }
    }
}
function Add-WtPlanIndexedRow($List, $One, [bool]$Allow) {
    Add-WtPlanCheckRow $One.Issue $One.Place $One.Text $Allow
    $script:side.Rows[$script:side.Rows.Count - 1].Index = [array]::IndexOf($List, $One)
}

# ---- 단계 목차
function Update-WtPlanOutline($Plan, [string]$Current) {
    $side = $script:side
    $side.Counts['steps'].Text = if ($Plan) { [string]$Plan.steps.Count } else { '' }
    $numbers = if ($Plan) { Get-WtWorkplanNumbers $Plan }
    $items = [Collections.Generic.List[object]]::new()
    $phase = $null
    $steps = if ($Plan) { $Plan.steps } else { @() }
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $step = $steps[$i]
        if ($step.phase -cne $phase) { $phase = $step.phase; $items.Add([pscustomobject]@{ Id = ''; Number = ''; Title = $phase; Name = $phase; IsHead = $true; Faint = $false }) }
        $name = [string]$step.title
        if ($name.Contains('{')) { $name = @(Split-WtWorkplanText $name $Plan $numbers | ForEach-Object Text) -join '' }
        $faint = -not $name.Trim().Length
        if ($faint) { $name = '이름 없음' }
        $items.Add([pscustomobject]@{ Id = $step.id; Number = [string]($i + 1); Title = $name; Name = "$($i + 1) $name"; IsHead = $false; Faint = $faint })
    }
    $side.Filling = $true
    try {
        $same = $side.List.ItemsSource -and $side.Items.Count -eq $items.Count
        if ($same) {
            for ($i = 0; $i -lt $items.Count; $i++) {
                $old = $side.Items[$i]; $new = $items[$i]
                if ($old.Id -cne $new.Id -or $old.Title -cne $new.Title -or $old.Number -cne $new.Number -or $old.Faint -ne $new.Faint) { $side.Items[$i] = $new }
            }
        } else {
            $side.Items = [Collections.ObjectModel.ObservableCollection[object]]::new([object[]]$items.ToArray())
            $side.List.ItemsSource = $side.Items
        }
    } finally { $side.Filling = $false }
    Set-WtPlanOutlineCurrent $Current
}
function Set-WtPlanOutlineCurrent([string]$Id) {
    $side = $script:side
    $found = $null
    foreach ($item in $side.Items) { if ($Id -and $item.Id -ceq $Id) { $found = $item; break } }
    if (-not [object]::ReferenceEquals($side.List.SelectedItem, $found)) { $side.List.SelectedItem = $found; if ($found) { $side.List.ScrollIntoView($found) } }
}
function Get-WtPlanOutlineItem($Source) {
    $container = $null
    try { $container = [Windows.Controls.ItemsControl]::ContainerFromElement($script:side.List, $Source) } catch { }
    if ($container -and -not $container.DataContext.IsHead) { $container.DataContext }
}
function Invoke-WtPlanOutlineKey($Key, $SystemKey, $Modifiers) {
    $side = $script:side
    if ($Key -eq 'System') { $Key = $SystemKey }
    if ($side.Drag -and $Key -eq 'Escape') { $side.Drag = $null; $side.Line.Visibility = 'Collapsed'; if ($side.Timer) { $side.Timer.Stop() }; $side.List.ReleaseMouseCapture(); return $true }
    $item = $side.List.SelectedItem
    if (-not $item -or $item.IsHead) { return $false }
    if ($Modifiers -eq [Windows.Input.ModifierKeys]::Alt -and $Key -in 'Up', 'Down') { if (-not $side.ReadOnly) { Invoke-WtPlanSideOn 'Act' 'shift', @($item.Id, $(if ($Key -eq 'Up') { -1 } else { 1 })); Set-WtPlanOutlineFocus $item.Id }; return $true }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::None) { return $false }
    if ($Key -eq 'Return') { Invoke-WtPlanSideOn 'Go' $item.Id; return $true }
    if ($Key -eq 'Delete') { if (-not $side.ReadOnly) { Invoke-WtPlanSideOn 'Act' 'remove', $item.Id }; return $true }
    $false
}
function Set-WtPlanOutlineFocus([string]$Id) {
    Set-WtPlanOutlineCurrent $Id
    $item = $script:side.List.SelectedItem
    if (-not $item) { return }
    $script:side.List.UpdateLayout()
    $container = $script:side.List.ItemContainerGenerator.ContainerFromItem($item)
    if ($container) { [void]$container.Focus() }
}

function Get-WtPlanOutlineEdge([double]$Y) {
    $side = $script:side
    $Y = [Math]::Max(0, [Math]::Min($Y, $side.List.ActualHeight - 1))   # 마우스를 잡은 채 목차 밖으로 나가도 보이는 끝까지
    $edge = 0; $top = 0.0; $seen = $false
    foreach ($item in $side.Items) {
        $box = $side.List.ItemContainerGenerator.ContainerFromItem($item)
        if ($seen -and -not $box) { break }
        if ($box) { $seen = $true }
        if ($item.IsHead) { continue }
        if ($box) {
            $at = $box.TranslatePoint([Windows.Point]::new(0, 0), $side.List).Y
            if ($Y -lt $at + $box.ActualHeight / 2) { return @{ Edge = $edge; Y = [Math]::Min($at, $side.List.ActualHeight - 1) } }
            $top = $at + $box.ActualHeight
        }
        $edge++
    }
    @{ Edge = $edge; Y = [Math]::Min($top, $side.List.ActualHeight - 1) }
}
function Get-WtPlanOutlineIds { @(foreach ($item in $script:side.Items) { if (-not $item.IsHead) { $item.Id } }) }
function Move-WtPlanOutlineDrag([double]$Y) {
    $side = $script:side
    if (-not $side.Drag) { return }
    $at = Get-WtPlanOutlineEdge $Y
    $side.Drag.Edge = $at.Edge
    $ids = @(Get-WtPlanOutlineIds)
    $side.Drag.Before = if ($at.Edge -lt $ids.Count) { $ids[$at.Edge] } else { '' }   # 놓기 전에 순서가 바뀌어도 그 단계 앞
    $side.Line.Margin = [Windows.Thickness]::new(8, [Math]::Max(0, $at.Y - 1), 8, 0)
    $side.Line.Visibility = 'Visible'
}
function Stop-WtPlanOutlineDrag {
    $side = $script:side
    $drag = $side.Drag
    $side.Drag = $null
    if ($side.Timer) { $side.Timer.Stop() }
    $side.Line.Visibility = 'Collapsed'
    if (-not $drag -or $drag.Edge -lt 0) { return }
    Invoke-WtPlanSideOn 'Act' 'moveBefore', @($drag.Id, $drag.Before)
}
function Start-WtPlanOutlineDrag([string]$Id) {
    if (-not (Set-WtPlanOutlineCapture)) { return }
    $script:side.Drag = @{ Id = $Id; Edge = -1; Before = '' }
    Start-WtPlanOutlineScroll
}
function Set-WtPlanOutlineCapture { $script:side.List.CaptureMouse() }
function Start-WtPlanOutlineScroll {
    $side = $script:side
    if (-not $side.Timer) {
        $side.Timer = [Windows.Threading.DispatcherTimer]::new()
        $side.Timer.Interval = [TimeSpan]::FromMilliseconds(80)
        $side.Timer.Add_Tick({ if ($script:side.Drag) { Step-WtPlanOutlineScroll ([Windows.Input.Mouse]::GetPosition($script:side.List).Y) } else { $script:side.Timer.Stop() } })
    }
    $side.Timer.Start()
}
function Step-WtPlanOutlineScroll([double]$Y) {
    $list = $script:side.List
    $down = if ($Y -lt 16) { $false } elseif ($Y -gt $list.ActualHeight - 16) { $true } else { return }
    $node = $list
    while ($node -and $node -isnot [Windows.Controls.ScrollViewer]) { $node = if ([Windows.Media.VisualTreeHelper]::GetChildrenCount($node)) { [Windows.Media.VisualTreeHelper]::GetChild($node, 0) } }
    if (-not $node) { return }
    if ($down) { $node.LineDown() } else { $node.LineUp() }
    $list.UpdateLayout()
    Move-WtPlanOutlineDrag $Y
}

Export-ModuleMember -Function New-WtPlanSide, Test-WtPlanBuilds, Update-WtPlanChecks, Update-WtPlanOutline, Set-WtPlanOutlineCurrent, Set-WtPlanOutlineFocus, Set-WtPlanSideTab, Hide-WtPlanSideOverlay, Format-WtPlanGap
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanSide.psm1 끝 ----

Export-ModuleMember -Function @()
