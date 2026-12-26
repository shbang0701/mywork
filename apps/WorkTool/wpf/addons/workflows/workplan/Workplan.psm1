# @wt-part {"id":"workplan","title":"작업계획서","icon":59557,"order":10,"keyPrefix":["plan:"],"styles":["Document"],"settings":true}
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

# 읽은 것
$script:loaded = $false
$script:loading = $false
$script:loadError = ''
$script:store = $null          # 저장소 핸들
$script:stamp = ''             # 그 핸들로 읽은(쓴) 파일의 표식
$script:entries = @()          # 지운 것을 뺀 항목 @{ Id; Item; State; Problem }
$script:peek = $null           # 화면을 열기 전 홈 바로 가기가 물을 때 읽은 것 @{ Stamp; Items }
$script:shownDay = [datetime]::MinValue

# 고른 계획서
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

# 오늘. 검사가 바꿔 끼운다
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

# 파일에 있는(지우지 않은) 항목
function Find-WtPlanEntry([string]$Id) {
    if (-not $Id) { return }
    foreach ($entry in $script:entries) { if ($entry.Id -ceq $Id) { return $entry } }
}
# 화면에 보이는 항목: 파일의 것 + 저장하지 못해 들고 있거나 고치는 중인데 파일에 없는 것(바깥에서 지웠다)
function Get-WtPlanEntries {
    $script:entries
    foreach ($id in $script:held.Keys) { if (-not (Find-WtPlanEntry $id)) { [pscustomobject]@{ Id = $id; Item = $script:held[$id].Plan; State = 'ok'; Problem = '' } } }
    if ($script:plan -and -not $script:readOnly -and -not $script:held.ContainsKey($script:planId) -and -not (Find-WtPlanEntry $script:planId)) { [pscustomobject]@{ Id = $script:planId; Item = $script:plan; State = 'ok'; Problem = '' } }
}
function Get-WtPlanEntry([string]$Id) {
    if (-not $Id) { return }
    foreach ($entry in (Get-WtPlanEntries)) { if ($entry.Id -ceq $Id) { return $entry } }
}

# 저장한 뒤 핸들의 항목으로 그 계획서만 바꾼다(다른 항목은 다시 보지 않는다)
function Set-WtPlanEntry([string]$Id, $Item) {
    $entry = Find-WtPlanEntry $Id
    if ($entry) { $entry.Item = $Item; $entry.State = 'ok'; $entry.Problem = ''; return }
    $script:entries = @($script:entries) + [pscustomobject]@{ Id = $Id; Item = $Item; State = 'ok'; Problem = '' }
}
function Find-WtPlanItem([string]$Id) { foreach ($item in $script:store.Items) { if ($null -ne $item -and $item.id -is [string] -and $item.id -ceq $Id) { return $item } } }

# 그 계획서의 지금 것: 고치는 중이면 고치는 것, 저장하지 못해 들고 있으면 그것, 아니면 파일의 것. 목록 · 복사 · 이름이 모두 이것을 쓴다
function Get-WtPlanShown($Entry) {
    if (-not $Entry) { return }
    if ($Entry.Id -and $Entry.State -eq 'ok') {
        if ($script:plan -and $Entry.Id -ceq $script:planId -and -not $script:readOnly) { return $script:plan }
        if ($script:held.ContainsKey($Entry.Id)) { return $script:held[$Entry.Id].Plan }
    }
    $Entry.Item
}

function Get-WtPlanJson($Value) { ConvertTo-Json -InputObject $Value -Depth 20 -Compress }

# 처음 들어올 때: 「불러오는 중…」을 먼저 보이고 화면이 쉴 때 읽는다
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
    # 다른 일을 하다 맞춘 것이면 남은 글은 곧 저장한다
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
            # 칸을 연 채 친 글은 이미 저장됐어도 내가 고친 것이다: 열 때의 값에서 고친 것으로 합친다. 그 단계를 바깥에서 지웠으면 새로 넣은 단계처럼 남긴다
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
    # 남의 고침까지 되돌리지 않게 실행 취소 기록은 비운다
    $script:undo.Clear(); $script:redo.Clear()
    Sync-WtPlanSession $base $entry.Item
    $inside = (Get-WtPlanDocument).Root.IsKeyboardFocusWithin
    # 화면을 그리다 실패해도 이어서 저장한다
    if (-not [object]::ReferenceEquals($before, $script:plan)) { try { Update-WtPlanScreen -All } catch { Show-WtError $_ '작업계획서 화면' } }
    if ($inside) { Restore-WtPlanFocus '' }   # 포커스가 있던 단계를 바깥에서 지웠으면
}
# 새 id의 사본. 저장할 자리가 없어진 글을 새 계획서로 남길 때
function Copy-WtPlanAsNew($Plan) { $copy = $Plan.PSObject.Copy(); Set-WtField $copy 'id' (New-WtId); $copy }
# 지금 계획서를 새 계획서로 바꾼다(글 · 열린 칸은 그대로)
function Set-WtPlanAsNew($Plan) {
    $script:plan = $Plan; $script:base = $Plan; $script:planId = [string]$Plan.id; $script:dirty = $true
    $script:undo.Clear(); $script:redo.Clear()
    Set-WtPlanDocPlan $Plan
}
# 다른 곳에서 삭제했거나 없앤 계획서를 저장할 수 있게 한다. 되살렸거나 파일에 아예 없으면 그대로, 지운 지 오래돼 되살릴 수 없으면 새 id로 바꾼 것을 준다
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

# 열린 칸의 글을 넣기 전에: 그 칸을 바깥에서 고친 것 위에 쓰게 되면 알린다($Write: 넣을 조각, $Last: 내가 마지막으로 본 값)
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
# 저장하지 않은 것을 저장한다. 저장했거나 할 것이 없으면 $true. 실패하면 이유를 남기고 글은 그대로 둔다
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

# 열린 칸의 지금 글을 계획서에 넣는다. 칸은 열어 둔 채이고 화면을 다시 그리지 않는다. 바뀐 것이 있으면 $true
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

# 칸을 연 채로 저장 (1초 쉼 · 창이 뒤로 감 · 트레이로 숨김 · Ctrl+S)
function Save-WtPlanDraft {
    if (-not $script:plan) { return }
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    [void](Use-WtPlanDraft)
    if ($script:dirty) { [void](Save-WtPlanNow) } else { Update-WtPlanStatus }
    # 창이 뒤로 갔으면 다 친 작업 일자도 넣는다(칸은 열어 둔 채). 친 지 1초가 안 됐으면 조금 뒤에 다시 본다
    $date = Use-WtPlanDateBehind
    if (-not $date) { return }
    if (-not $date.Wait) { Complete-WtPlanCell 'date' $date.Value $date.Opened $date.Last }
    elseif ($script:timers.Save) { $script:timers.Save.Start() }
}

# 화면이 숨는다(트레이 · 다른 탭 · 다른 모듈): 작업 일자 칸은 닫고(읽히면 저장, 못 읽으면 글을 남긴다) 다른 칸은 열어 둔 채 저장한다
function Save-WtPlanHidden {
    Save-WtPlanPlace
    $open = Get-WtPlanOpenCell
    if ($open -and $open.Kind -eq 'date') { Close-WtPlanCell }
    Save-WtPlanDraft
}

# 열린 칸을 닫고 모두 저장한다 (떠날 때 · 끝낼 때). 저장하지 못한 것이 남으면 물음에 보일 이름 @{ Saved; Title }
function Save-WtPlanAll {
    if (-not $script:ui.Count) { return $true }
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    $left = @(if (-not (Save-WtPlanNow)) { Get-WtPlanTitle $script:plan }
        foreach ($id in @($script:held.Keys)) { $title = Get-WtPlanTitle $script:held[$id].Plan; if (-not (Save-WtPlanHeld $id)) { $title } })
    if (-not $left.Count) { return $true }
    @{ Saved = $false; Title = "작업계획서 「$($left[0])」$(if ($left.Count -gt 1) { " 외 $($left.Count - 1)개" })" }
}

# 저장하지 못한 채 떠난 다른 계획서를 다시 저장해 본다. 그사이 바깥에서 지웠으면 되살리고, 고칠 수 없게 바뀌었으면 새 계획서로 저장한다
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

# Ctrl+S: 지금 계획서와 들고 있는 계획서를 모두 다시 저장해 본다
function Save-WtPlanByUser {
    Save-WtPlanDraft
    foreach ($id in @($script:held.Keys)) { [void](Save-WtPlanHeld $id) }
    if ($script:loaded -and (Get-WtDataWriteStatus (Get-WtStorePath 'workplans')).State -eq 'failed') { Resume-WtDataWrites (Get-WtStorePath 'workplans') }
    Update-WtPlanStatus
}

# 저장 표시. 시간이 아니라 저장 통로의 상태(받아들인 내용이 파일에 쓰였는지)로 정한다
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
# 칸 하나의 값을 바꾼 새 계획서. 없는 단계면 그대로. 단계 상세는 주어진 조각(Title · Lines)만 바꾼다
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

# 계획서를 바꾸고 화면 · 저장 · 확인을 잇는다. -Before: 실행 취소 한 단위로 남길 앞 계획서. -Keys: 그 칸들만 바뀌었다
function Set-WtPlan($Plan, $Before, [string[]]$Keys) {
    if ($null -ne $Before) { Add-WtPlanUndo $Before }
    # 작업 일자가 바뀌면 못 읽은 글은 지난 것이다
    if ([string]$Plan.date -cne [string]$script:plan.date) { $script:dateTexts.Remove($script:planId); (Get-WtPlanDocument).DateText = '' }
    $script:plan = $Plan
    $script:dirty = $true
    $script:typing = $false
    # 화면을 그리다 실패해도 저장은 한다
    try { Update-WtPlanKeys $Keys } finally { [void](Save-WtPlanNow) }
}
# 그 칸들만 바뀌었다. 작업 일자는 모든 단계의 글 · 확인이 걸린다
function Update-WtPlanKeys([string[]]$Keys) { if ($Keys -and 'date' -cnotin $Keys) { Update-WtPlanScreen -Keys $Keys } else { Update-WtPlanScreen -All } }

# 화면을 지금 계획서에 맞춘다
function Update-WtPlanScreen([string[]]$Keys, [switch]$All) {
    if (-not $script:ui.Count -or -not $script:plan) { return }
    Request-WtPlanFind
    if ($All) { Update-WtPlanDocument $script:plan; Add-WtPlanCheck -All } else { Update-WtPlanDocument $script:plan -Only $Keys; foreach ($key in $Keys) { Add-WtPlanCheck $key } }
    if ($All -or $Keys -ccontains 'title') { Update-WtPlanHead }
    if ($All -or @($Keys | Where-Object { $_.EndsWith('/body') }).Count) { Update-WtPlanOutline $script:plan (Get-WtPlanDocument).Current }
}

# 칸을 닫았다(Commit): 마지막으로 넣은 것($Last) 뒤로 바뀐 조각을 넣는다. 되돌릴 값($Opened)과 다르면 실행 취소 한 단위
function Complete-WtPlanCell([string]$Key, $Value, $Opened, $Last) {
    $write = Get-WtPlanChange $Last $Value
    $next = $script:plan
    if ($null -ne $write) { Show-WtPlanOverwrite $Key $write $Last; $next = Set-WtPlanCellValue $script:plan $Key $write }
    $back = Get-WtPlanChange $Value $Opened
    $before = if ($null -ne $back) { Set-WtPlanCellValue $next $Key $back } else { $null }
    if (-not [object]::ReferenceEquals($next, $script:plan)) { Set-WtPlan $next $before @($Key); return }
    # 초안으로 이미 넣은 글이다
    if ($null -ne $before) { Add-WtPlanUndo $before }
    Update-WtPlanKeys @($Key)
}
# Esc: 그 칸만 되돌릴 값으로. 친 글($Base와 다른 조각)은 실행 취소 한 단위로 남겨 잘못 누른 Esc를 Ctrl+Z로 되찾는다
function Undo-WtPlanCell([string]$Key, $Opened, $Value, $Last, $Base) {
    $back = Get-WtPlanChange $Last $Opened
    $next = if ($null -ne $back) { Set-WtPlanCellValue $script:plan $Key $back } else { $script:plan }
    $typed = if ($null -ne $Value) { Get-WtPlanChange $Base $Value }
    $before = if ($null -ne $typed) { Set-WtPlanCellValue $next $Key $typed } else { $null }
    if (Find-WtPlanDifference $script:plan $next) { Set-WtPlan $next $before @($Key) } elseif ($before -and -not [object]::ReferenceEquals($before, $script:plan)) { Add-WtPlanUndo $before }
}

# 실행 취소 · 다시 실행. 열린 칸이 있으면 칸 안의 것이라 하지 않는다. 만든 파일 기록(builds)은 되돌리지 않는다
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

# 두 계획서에서 처음 달라진 칸의 키 (실행 취소가 어디를 바꿨는지 보이려고)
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
# 문서와 목차가 알린 일. 번호를 바꾸는 일이라 열린 칸을 먼저 닫는다
function Invoke-WtPlanAct([string]$What, $Arg) {
    if (-not $script:plan -or $script:readOnly) { return }
    Close-WtPlanCell
    $before = $script:plan
    $numbers = Get-WtWorkplanNumbers $before
    # 메뉴를 연 사이(또는 칸을 닫으며 합치는 사이) 없어진 단계면 아무것도 하지 않는다
    $target = switch ($What) { { $_ -in 'shift', 'move', 'moveBefore', 'phase' } { [string]$Arg[0] } 'remove' { [string]$Arg } { $_ -in 'command', 'blank' } { [string]$Arg.Key.Split('/')[0] } }
    if ($target -and -not $numbers.ContainsKey($target) -and ($What -notin 'command', 'blank' -or $Arg.Key.Contains('/'))) { return }
    switch ($What) {
        'insert' {
            # 메뉴 · 단추는 자리 번호가 아니라 단계를 준다(메뉴를 연 사이 순서가 바뀌어도 그 단계의 위 · 아래)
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
        # 끌어 놓기: 그 단계의 앞으로(빈 글이면 맨 뒤). 끄는 사이 없어진 단계면 아무것도 하지 않는다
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

# 메뉴를 연 뒤 그 줄이 그대로인지(Arg.Text: 열 때의 줄). 바뀌었으면 엉뚱한 줄 · 글자를 바꾸게 되므로 하지 않는다
function Test-WtPlanLine($Plan, $Arg) {
    if ($null -eq $Arg.Text) { return $true }
    $value = Get-WtPlanValueAt $Plan $Arg.Key
    if ($null -eq $value) { return $false }
    $lines = if ($value -is [hashtable]) { @($value.Title) + @($value.Lines | ForEach-Object { [string]$_.text }) } else { $value.Split("`n") }
    $at = if ($Arg.ContainsKey('Command')) { $Arg.Line + 1 } else { $Arg.Line }
    $at -lt $lines.Count -and $lines[$at] -ceq $Arg.Text
}

# 단계 추가 단추: 고른 단계(열린 칸의 단계) 바로 아래, 없으면 맨 뒤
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

# 계산이 준 새 계획서(통째 복사본)에서 순서만 가져오고 바뀌지 않은 단계는 앞 객체를 그대로 쓴다 (문서가 그 단계를 다시 보지 않게)
function Join-WtPlanSteps($Before, $After) {
    $byId = @{}
    foreach ($step in $Before.steps) { $byId[$step.id] = $step }
    $next = $Before.PSObject.Copy()
    Set-WtField $next 'steps' @(foreach ($step in $After.steps) { if ($byId.ContainsKey($step.id)) { $byId[$step.id] } else { $step } })
    $next
}

# 뒤 단계 3개와 참조 1곳의 번호가 바뀌었습니다.
function Format-WtPlanShift($Result, [string]$Lead) {
    if (-not $Result.Shifted) { return '' }
    " ${Lead}단계 $($Result.Shifted)개$(if ($Result.Refs) { "와 참조 $($Result.Refs)곳" })의 번호가 바뀌었습니다."
}

# 칸의 줄 하나의 글을 바꾼다 (body는 0이 단계 이름)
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
# 다시 볼 곳을 적고 300ms 뒤에 돌린다 (그사이 또 바뀌면 다시 센다)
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
        # 자리표 수도 다시 볼 곳만 세고 나머지는 앞서 센 것을 쓴다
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

# 확인 줄을 눌렀다: 그 자리로 가서 칸을 열고 걸린 글을 고른다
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

# 모두 작업 일자로 · 모두 잇기: 지금 글로 다시 찾은 것을 바꾼다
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

# 찾아 바꾼 것을 한 번의 실행 취소로 넣는다. $Text가 있으면 알림 줄에 보인다
function Set-WtPlanReplaced($Result, [string]$Text) {
    $before = $script:plan
    if ($Result.Keys.Count) {
        Set-WtPlan $Result.Plan $before $Result.Keys
        Invoke-WtPlanCheck
    }
    if ($Text) { Show-WtPlanNotice $Text $(if ($Result.Keys.Count) { @{ Kind = 'plan'; Before = $before; After = $Result.Plan; Step = '' } }) }
}

# ---- 알림 줄
# 문서 아래 한 줄을 10초 보인다(-Stay면 다음 알림까지). -Undo가 있으면 실행 취소 단추를, 만든 파일(Kind file)이면 열기 · 폴더에서 보기를 둔다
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

# 알림의 실행 취소: 그 일만 되돌린다. 그 뒤에 고친 다른 칸은 그대로 둔다(합치기). 되돌린 것도 실행 취소 한 단위다
function Undo-WtPlanNotice {
    $notice = $script:notice
    if (-not $notice -or $notice.Kind -ceq 'file') { return }
    if ($notice.Kind -eq 'delete') { Hide-WtPlanNotice; Restore-WtPlanItem $notice.Id; if (Test-WtPlanFocusLost) { Set-WtPlanListFocus }; return }
    Close-WtPlanCell
    Hide-WtPlanNotice
    if (-not $script:plan -or $script:plan.id -cne $notice.After.id) { return }
    $before = $script:plan
    $next = (Merge-WtWorkplan $notice.After $before $notice.Before).Plan
    # 넣은 단계에 그사이 글을 썼어도 단계째 뺀다 (Ctrl+Z로 돌아온다)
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

# docx를 만들 수 없는 이유. 만들 수 있으면 빈 글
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

# 누름: 열린 칸을 닫고 저장한 뒤 다시 확인하고, 오류가 남았으면 묻는다
function Invoke-WtPlanDocx {
    if ($script:making -or -not $script:plan) { return }
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    # 저장하지 못한 글로 만들지 않는다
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

# 물을 것: 작업 일자가 지났거나(만든 파일이 있는 지난 작업도) 다른 오류가 남았다. 경고는 묻지 않는다. 없으면 $null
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

# 조금씩 만들고, 다 되면 화면 밖에서 쓴다. 만드는 동안 글을 쳐도 누를 때의 계획서로 만든다
function Step-WtPlanDocx {
    $making = $script:making
    if (-not $making -or $making.Work) { return }
    try {
        if (Step-WtWorkplanDocxBuild $making.Build 15) { [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanDocx }); return }
        $bytes = Complete-WtWorkplanDocxBuild $making.Build
        $name = Get-WtWorkplanFileName $making.Plan @()
        $making.Build = $null
        # 빠른 디스크에서도 같은 입력 처리 중에는 완료 콜백을 실행하지 않는다. 연속 클릭은 한 건이다.
        $making.Work = Start-WtOutputFile -Folder (Get-WtPlanOutFolder) -Stem $name.Stem -Extension '.docx' -After $name.After -Bytes $bytes -Context $making -OnDone { param($result) Complete-WtPlanDocx $result }
    } catch { $script:making = $null; Show-WtPlanNotice "docx를 만들지 못했습니다. $($_.Exception.Message)" -Stay }
}

# 썼다(또는 쓰지 못했다): 만든 파일을 계획서에 적고 알린다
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

# 만든 파일을 계획서에 적고 저장한다. 실행 취소로 돌아가지 않는다. 적지 못했으면 이유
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
        # 그사이 다른 계획서로 옮겼다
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

# 만든 파일: 열기 · 폴더에서 보기 · 경로 복사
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

# 목록 줄. 예정: 작업 일자가 없거나 지난 것 → 가까운 날짜부터 → 고칠 수 없는 것. 지난 작업: 최근 날짜부터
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

# 목록을 다시 채운다. 그대로인 줄은 같은 줄 객체를 두고 자리만 옮긴다: 스크롤 · 포커스가 그대로이고,
# 칸을 고치다 목록의 다른 줄을 눌렀을 때(누르는 순간 저장돼 순서가 바뀌어도) 누른 줄이 살아 있다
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

# 목록의 고른 줄에 포커스. 계획서가 없으면 빈 계획서 단추
function Set-WtPlanListFocus {
    if (-not $script:listUi.Count) { return }
    $list = $script:listUi.List
    $list.UpdateLayout()
    $box = if ($list.SelectedItem) { $list.ItemContainerGenerator.ContainerFromItem($list.SelectedItem) }
    if ($box) { [void]$box.Focus(); return }
    if ($script:ui.Count -and $script:ui.StateButton) { $script:ui.Root.UpdateLayout(); [void]$script:ui.StateButton.Focus() }
}

# 단추의 메뉴는 여는 길(누르기 · 우클릭 · Shift+F10)마다 열기 직전에 채운다. 지난번에 채운 것이 남아 다른 계획서를 가리키지 않게
function Set-WtPlanButtonMenu($Button, [scriptblock]$Fill, [switch]$Right) {
    $Button.ContextMenu = New-WtHomePinContextMenu
    $Button.Tag = @{ Fill = $Fill; Right = [bool]$Right }
    $Button.Add_Click({ param($s, $e) & $s.Tag.Fill $s.ContextMenu; if ($s.ContextMenu.Items.Count) { Open-WtButtonMenu $s -Right:$s.Tag.Right } })
    $Button.Add_ContextMenuOpening({
            param($s, $e)
            & $s.Tag.Fill $s.ContextMenu
            if (-not $s.ContextMenu.Items.Count) { $e.Handled = $true; return }
            # 키보드(Shift+F10)로 열면 WPF가 단추 가운데에 걸쳐 놓아 창 밖으로 나간다. 누를 때와 같은 자리에 연다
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
# 되살릴 수 있는 지운 계획서: 최근 지운 것부터 10개(지운 지 90일이 지난 것은 저장소가 뺀다)
function Get-WtPlanDeleted {
    if (-not $script:loaded -or -not $script:store) { return }
    $found = foreach ($item in $script:store.Items) {
        if ($null -eq $item -or $item.id -isnot [string] -or -not (Test-WtDeleted $item)) { continue }
        $at = ConvertFrom-WtStamp $item.deleted
        if ($null -ne $at -and $item.PSObject.Properties['title'] -and $item.PSObject.Properties['steps']) { [pscustomobject]@{ At = $at; Item = $item } }
    }
    @($found | Sort-Object At -Descending | Select-Object -First 10 | ForEach-Object Item)
}

# 목록 우클릭 · 머리의 더 보기. 순서: 열기 → 고정 → 위험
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
# 계획서를 연다. 앞 계획서의 열린 칸을 닫고 저장한 뒤다(저장하지 못하면 글을 들고 있는다). -Auto: 사용자가 고른 것이 아니다
function Open-WtPlanItem([string]$Id, [switch]$Auto) {
    if ($script:planId -ceq $Id -and $script:plan) { return }
    if (-not (Get-WtPlanEntry $Id)) { Select-WtPlanRowAgain; return }
    if ($script:plan) { Suspend-WtPlanCurrent }
    # 앞 계획서를 저장하며 맞췄으면 새것이다. 들고 있는 글이 있는데 고칠 수 없게 바뀌었으면 그 글을 새 계획서로 연다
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
        # 그사이 파일의 것이 바뀌었으면 지금 합친다(앞서 다른 계획서를 저장하며 맞춰 두어 다음 저장은 파일이 바뀐 줄 모른다)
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
    # 확인은 첫 화면을 그린 뒤에 돈다. 앞 계획서의 것을 남겨 두지 않는다
    $script:checkAll = $true
    Update-WtPlanChecks $null @() $null (Get-WtPlanToday) $false
    [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ if ($script:checkAll) { Invoke-WtPlanCheck } })
}
function Select-WtPlanRowAgain { $script:filling = $true; try { Select-WtPlanRow } finally { $script:filling = $false } }

# 지금 계획서에서 떠난다: 열린 칸을 닫고 저장하고, 저장하지 못한 것은 들고 있는다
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

# 새 계획서의 작성자 · 담당: 가장 최근에 고친 계획서의 것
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
# 새 계획서를 저장하고 열어 그 칸부터 고친다. 저장하지 못하면 만들지 않고 알린다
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

# 묻지 않고 바로 지우고 10초 동안 실행 취소를 둔다. 저장하지 못한 글이 있으면 다시 저장해 보고, 안 되면 지우지 않는다(글은 그대로 들고 있는다)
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
    # 메뉴로 지우면 닫힌 메뉴가 돌려줄 포커스 자리도 없다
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

# 불러오는 중 · 읽지 못함 · 비어 있음 · 고칠 수 없는 항목 · 문서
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
        # 닫을 때 바뀐 것이 없어 알리지 않았어도, 초안으로 넣어 둔 것이 남았으면 저장을 마친다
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

    # 알림 줄: 글이 길면 글만 말줄임하고 실행 취소는 늘 보인다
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
    # 트레이로 숨기거나 다른 화면으로 가면 열린 칸의 글을 바로 저장한다
    $grid.Add_IsVisibleChanged({ param($s, $e) if (-not $s.IsVisible) { try { Save-WtPlanHidden } catch { Show-WtError $_ '작업계획서 저장' } } else { Update-WtPlanDay; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{ Restore-WtPlanPlace }) } })

    $script:ui = @{ Root = $grid; Card = $card; Head = $head; Title = $title; StatusKey = $null; Status = $status; StatusIcon = $statusIcon; StatusText = $statusText; AddStep = $addStep; Docx = $docx; More = $more; StateButton = $null
        Doc = $doc; State = $state; Notice = $notice; NoticeText = $noticeText; NoticeUndo = $undo; NoticeOpen = $open; NoticeReveal = $reveal; Side = $side }
    if (-not $script:writeHandler) {
        $script:writeHandler = $true
        Register-WtDataWriteHandler {
            param($path, $state)
            if (-not $script:ui.Count -or $path -ine (Get-WtStorePath 'workplans')) { return }
            Update-WtPlanStatus
            # 만든 파일을 적은 저장이 나중에 실패했다: 파일 이름을 알린다(글은 저장 통로가 들고 있다)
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

# 탭에 들어올 때 · 모듈을 고를 때
function Update-WtPlanView {
    $script:timers.Day.Start()
    if (-not $script:loaded) { if (-not $script:loadError) { Start-WtPlanLoad }; return }
    # 열린 칸의 글부터 넣고 파일과 맞춘다. 저장은 한 번만 해 본다(응답 없는 공유 폴더에서 탭 진입이 여러 번 기다리지 않게)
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

# 날이 바뀌었으면 간격 · 지난 날짜를 다시 센다
function Update-WtPlanDay {
    $today = (Get-WtPlanToday).Date
    if (-not $script:loaded -or $script:shownDay -eq $today) { return }
    $script:shownDay = $today
    Update-WtPlanList
    if ($script:plan) { Update-WtPlanDocument $script:plan -Only @('date'); Add-WtPlanCheck -All; Invoke-WtPlanCheck }
}

# 이 모듈이 골라져 있을 때 누른 키 (틀이 부른다). 처리했으면 $true
function Invoke-WtPlanKey($Key, $Modifiers) {
    # 열린 칸에서 고른 글(한 줄)이 있으면 찾을 글이다. 찾기는 그 칸부터
    $edit = (Get-WtPlanDocument).Edit
    if ($Key -in 'F', 'H', 'F3', 'Escape') {
        $picked = if ($edit -and $edit.Box.SelectedText -and $edit.Box.SelectedText -notmatch '[\r\n{]') { $edit.Box.SelectedText } else { '' }
        if (Invoke-WtPlanFindKey $Key $Modifiers $picked $(if ($edit) { $edit.Cell.Key } else { Get-WtPlanFocusKey })) { return $true }
    }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::Control) { return $false }
    switch ($Key) {
        'Z' {
            # 방금 지운 계획서를 되살린다. 알림이 보이는 동안, 그 뒤로 고친 것이 없을 때만(지금 계획서의 실행 취소와 헷갈리지 않게)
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
# 홈 바로 가기가 남아 있는지 · 지금 이름. 화면을 열기 전이면 파일만 가볍게 읽는다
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

# 날짜로 읽지 못한 작업 일자 글이 남아 있으면 끝낼 때 사라지므로 묻는다 (다른 글은 모두 저장한다)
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
    # 쓰는 중인 docx는 잠깐 기다려 만든 파일을 적는다
    if ($script:making -and -not $script:making.Work) { while (Step-WtWorkplanDocxBuild $script:making.Build 1000) { }; Step-WtPlanDocx }
    if ($script:making -and $script:making.Work) { [void](Wait-WtWork $script:making.Work -Milliseconds 3000) }
    if ($script:ui.Count -and $script:dirty) { [void](Save-WtPlanNow) }
}

# 설정 → 기능 → 업무의 작업계획서 묶음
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
# 빈칸으로 나눠 보이고, 저장할 때는 겹친 것을 빼고 이어 붙인다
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
