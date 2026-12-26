# @wt-part {"id":"workplan","title":"작업계획서","icon":59557,"order":10,"keyPrefix":["plan:"],"styles":["Document"],"settings":true}
# 업무 탭의 작업계획서 모듈: 계획서를 3탭 입력 화면에서 쓰고, 고른 양식의 docx로 내보낸다. 저장소는 workplans(schema 2)
# 왼쪽 카드와 모듈 줄은 업무 탭의 틀(Workflows.psm1)이 그리고, 이 모듈은 목록(New-WtPlanList)과 화면(New-WtPlanView)을 준다.
# - 여기: 목록, 머리, 저장, 실행 취소, 확인 돌리기, 내보내기, 알림 줄. 입력 화면은 WorkplanForm.psm1, 찾아 바꾸기 막대는 WorkplanFind.psm1, 오른쪽 카드는 WorkplanSide.psm1,
#   계산과 저장 형식은 WorkplanData.psm1, 문서 만들기는 WorkplanDocx.psm1, 추가 양식은 WorkplanFormats.psm1.
# - 계획서 객체는 고치지 않고 바꿀 때마다 새로 만든다(바뀐 부분만 새 객체, 나머지는 같이 쓴다). 그래서 실행 취소는 앞 객체를 들고 있으면 된다.
# - 저장: 칸을 닫을 때와 구조를 바꿀 때 바로, 칸을 연 채 1초 쉬어도(칸을 닫지 않고 그 칸의 지금 글을 넣어서). 저장소 핸들만 쓰고 화면은 쓰기를 기다리지 않는다.
#   날짜와 시각은 닫을 때 넣는다(치다 쉰 중간 값이 저장되지 않게). 읽지 못한 글은 칸마다 원문으로 남기고(rawTexts), 그동안 내보내기를 막고 끝내기 전에 묻는다.
#   저장하기 전에 파일이 바깥에서 바뀌었으면 다시 읽어 칸마다 합친다(같은 칸이면 내 글을 지키고 알린다). 열린 칸의 글, 포커스, 조합은 건드리지 않는다.
#   저장하지 못하면 글은 화면과 기억에 남고(다른 계획서로 옮겨도 목록에 보이고 열 수 있다), 끝내기 전에 셸이 그 제목으로 묻는다.
#   저장할 자리가 없어진 글(바깥에서 지워 되살릴 수 없음, 고칠 수 없게 바뀜)은 새 계획서로 저장한다.
# - docx: 내장 「상세 작업계획서」는 조금씩 만들고(WorkplanDocx), 추가 양식은 그 모듈이 만든다. 화면 밖에서 새 파일로 쓰고(Storage Start-WtOutputFile), 만든 파일을 계획서의 builds에 적는다.
#   Word를 켜지 않고 저절로 열지도 않는다. 추가 양식이 실패해도 알림 줄에 이유만 보이고 앱은 그대로다.
# - 확인: 바뀐 뒤 300ms 쉬면 돈다. 치는 동안은 고치는 단계(또는 단계 밖)만 다시 본다.
# 설정 workplan.badChars(쓰지 않는 기호), workplan.last(마지막으로 연 계획서), workplan.sideCollapsed(오른쪽 카드 접힘), workplan.outFolder(docx 저장 폴더, 빈 글이면 문서\작업계획서)
# 단축키(이 모듈이 골라져 있을 때): Ctrl+N 빈 계획서, Ctrl+S 저장, Ctrl+Z와 Ctrl+Y(치던 글이 없을 때 계획서). 칸 안의 키는 WorkplanForm의 머리 주석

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
$script:problem = ''           # 읽기 전용이거나 깨진 이유
$script:dirty = $false         # 저장하지 않은 것이 있다
$script:typing = $false        # 열린 칸에 아직 넣지 않은 글이 있다(날짜와 시각은 따로 본다)
$script:saveError = ''
$script:undo = [Collections.Generic.List[object]]::new()
$script:redo = [Collections.Generic.List[object]]::new()
$script:issues = @()
$script:counts = @{}           # 곳('' 단계 밖, 단계 id) → 자리표 수
$script:checkAll = $false      # 다음 확인은 계획서 전체
$script:checkScopes = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)   # 다시 볼 곳 ('' 단계 밖, 단계 id)
$script:held = @{}             # 저장하지 못한 채 떠난 계획서 id → @{ Plan; Base }
$script:rawTexts = @{}         # 읽지 못한 날짜와 시각의 원문 계획서 id → @{ 칸 이름 → 글 } (저장하지 않는다)
$script:notice = $null         # 알림 줄의 실행 취소 @{ Kind; Before; After; Step; Id } 또는 만든 파일 @{ Kind = 'file'; Path }
$script:filling = $false
$script:rows = $null
$script:timers = @{}
$script:making = $null         # docx를 만드는 중 @{ Id; Plan; Format; Build; Work }
$script:builtLast = $null      # 방금 적은 만든 파일 @{ Name; Path }. 계획서 쓰기가 나중에 실패하면 그 이름을 알린다
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다

Register-WtSettingDefault 'workplan.badChars' "$([char]0xB7)→…–—"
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

# 그 계획서의 지금 것: 고치는 중이면 고치는 것, 저장하지 못해 들고 있으면 그것, 아니면 파일의 것. 목록, 복사, 이름이 모두 이것을 쓴다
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
            # 칸을 연 채 친 글은 이미 저장됐어도 내가 고친 것이다: 열 때의 값에서 고친 것으로 합친다. 그 행이나 단계를 바깥에서 지웠으면 새로 넣은 것처럼 남긴다
            $lost = ($open.Step -or $open.Row) -and $null -eq (Get-WtPlanValueAt $entry.Item $open.Key)
            if ($lost) { $from = Remove-WtPlanRowFrom $base $open.Key; $names = @(Get-WtPlanPlaceName $script:plan $open.Step $(if ($open.Step) { '' } else { $open.Key.Split('/')[0] })) }
            else { $from = Set-WtPlanCellValue $base $open.Key $open.Base }
            $script:dirty = $true
        }
        $merged = Merge-WtWorkplan $from $before $entry.Item
        $script:plan = $merged.Plan
        $names = @($merged.Conflicts | ForEach-Object { Get-WtPlanPlaceName $script:plan $_.Step $_.Field }) + $names
        if ($names.Count) { Show-WtPlanNotice "다른 곳에서도 고친 칸이라 여기 글로 저장했습니다: $(@($names | Select-Object -Unique) -join ', ')" }
    } else { $script:plan = $entry.Item }
    $script:base = $entry.Item
    # 남의 고침까지 되돌리지 않게 실행 취소 기록은 비운다
    $script:undo.Clear(); $script:redo.Clear()
    Sync-WtPlanSession $base $entry.Item
    Clear-WtPlanStaleRaw $before $script:plan
    $inside = (Get-WtPlanForm).Root.IsKeyboardFocusWithin
    # 화면을 그리다 실패해도 이어서 저장한다
    if (-not [object]::ReferenceEquals($before, $script:plan)) { try { Update-WtPlanScreen -All } catch { Show-WtError $_ '작업계획서 화면' } }
    if ($inside) { Restore-WtPlanFocus '' }   # 포커스가 있던 행이나 단계를 바깥에서 지웠으면
}
# 그 칸이 든 행이나 단계를 뺀 새 계획서
function Remove-WtPlanRowFrom($Plan, [string]$Key) {
    $part = $Key.Split('/')
    Set-WtPlanTable $Plan $part[0] @((Get-WtPlanRowsOf $Plan $part[0]) | Where-Object { $_.id -cne $part[1] })
}
# 날짜나 시각이 다른 길(실행 취소, 합치기)로 바뀌었으면 그 칸의 못 읽은 원문은 지난 것이다
function Clear-WtPlanStaleRaw($Old, $New) {
    $raw = $script:rawTexts[$script:planId]
    if (-not $raw) { return }
    foreach ($key in @($raw.Keys)) { if (Get-WtPlanChange (Get-WtPlanValueAt $Old $key) (Get-WtPlanValueAt $New $key)) { $raw.Remove($key) } }
}
# 새 id의 사본. 저장할 자리가 없어진 글을 새 계획서로 남길 때
function Copy-WtPlanAsNew($Plan) { $copy = $Plan.PSObject.Copy(); Set-WtField $copy 'id' (New-WtId); $copy }
# 지금 계획서를 새 계획서로 바꾼다(글과 열린 칸은 그대로)
function Set-WtPlanAsNew($Plan) {
    if ($script:rawTexts.ContainsKey($script:planId)) { $script:rawTexts[[string]$Plan.id] = $script:rawTexts[$script:planId] }
    $script:plan = $Plan; $script:base = $Plan; $script:planId = [string]$Plan.id; $script:dirty = $true
    $script:undo.Clear(); $script:redo.Clear()
    Set-WtPlanFormPlan $Plan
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
    $label = Get-WtPlanFieldLabel $Field
    if ($label) { $label } else { $Field }
}

# 열린 칸의 글을 넣기 전에: 그 칸을 바깥에서 고친 것 위에 쓰게 되면 알린다($Value: 넣을 값, $Last: 내가 마지막으로 본 값)
function Show-WtPlanOverwrite([string]$Key, $Value, $Last) {
    $now = Get-WtPlanValueAt $script:plan $Key
    if (-not (Get-WtPlanChange $Last $now) -or -not (Get-WtPlanChange $now $Value)) { return }
    $part = $Key.Split('/')
    $name = if ($part[0] -ceq 'steps') { Get-WtPlanPlaceName $script:plan $part[1] '' } else { Get-WtPlanPlaceName $script:plan $null $part[-1] }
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
    Set-WtPlanFormPlan $script:plan
    $script:dirty = $true
    Add-WtPlanCheck $draft.Key
    if ($draft.Key -ceq 'title') { Update-WtPlanHead } elseif ($draft.Key -clike 'steps/*/title') { Update-WtPlanOutline $script:plan (Get-WtPlanForm).Current }
    $true
}

# 칸을 연 채로 저장 (1초 쉼, 창이 뒤로 감, 트레이로 숨김, Ctrl+S)
function Save-WtPlanDraft {
    if (-not $script:plan) { return }
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    [void](Use-WtPlanDraft)
    if ($script:dirty) { [void](Save-WtPlanNow) } else { Update-WtPlanStatus }
    # 창이 뒤로 갔으면 다 친 날짜와 시각도 넣는다(칸은 열어 둔 채). 친 지 1초가 안 됐으면 조금 뒤에 다시 본다
    $done = Use-WtPlanDateBehind
    if (-not $done) { return }
    if (-not $done.Wait) { Complete-WtPlanCell $done.Key $done.Value $done.Opened $done.Last }
    elseif ($script:timers.Save) { $script:timers.Save.Start() }
}

# 화면이 숨는다(트레이, 다른 탭, 다른 모듈): 날짜와 시각 칸은 닫고(읽히면 저장, 못 읽으면 원문을 남긴다) 다른 칸은 열어 둔 채 저장한다
function Save-WtPlanHidden {
    Save-WtPlanPlace
    if (Test-WtPlanDateOpen) { Close-WtPlanCell }
    Save-WtPlanDraft
}

# 열린 칸을 닫고 모두 저장한다 (떠날 때와 끝낼 때). 저장하지 못한 것이 남으면 물음에 보일 이름 @{ Saved; Title }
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

# Ctrl+S: 지금 계획서와 들고 있는 계획서를 모두 다시 저장해 본다. 열린 날짜와 시각은 Enter처럼 닫아 넣는다(못 읽으면 칸에 남아 이유를 보인다)
function Save-WtPlanByUser {
    if ($script:plan -and (Test-WtPlanDateOpen) -and (Test-WtPlanDateReady)) { Close-WtPlanCell }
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
        elseif ((Test-WtPlanDateTyping) -or ($script:rawTexts[$script:planId] -and $script:rawTexts[$script:planId].Count)) { $text = '저장 안 됨'; $tip = '날짜나 시각은 칸을 떠날 때 저장합니다. 읽지 못한 글은 저장하지 않습니다.' }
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

# ---- 바꾸기, 실행 취소
# 표나 단계 목록을 바꾼 새 계획서
function Set-WtPlanTable($Plan, [string]$Table, [object[]]$Rows) {
    $next = $Plan.PSObject.Copy()
    if ($Table -ceq 'custom') { $extra = $Plan.extra.PSObject.Copy(); Set-WtField $extra 'custom' @($Rows); Set-WtField $next 'extra' $extra } else { Set-WtField $next $Table @($Rows) }
    $next
}
# 칸 하나의 값을 바꾼 새 계획서. 없는 행이나 단계면 그대로. 무중단을 고르면 예상 시간도 비운다(저장 형식의 규칙)
function Set-WtPlanCellValue($Plan, [string]$Key, $Value) {
    $part = $Key.Split('/')
    $next = $Plan.PSObject.Copy()
    if ($part.Length -eq 1) {
        if ($Key -ceq 'title') { Set-WtField $next 'title' ([string]$Value); return $next }
        $fields = $Plan.fields.PSObject.Copy(); Set-WtField $fields $Key ([string]$Value); Set-WtField $next 'fields' $fields
        return $next
    }
    if ($part.Length -eq 2) {
        $node = $Plan.($part[0]).PSObject.Copy()
        Set-WtField $node $part[1] $(if ($part[1] -clike '*Date' -and -not $Value) { $null } else { [string]$Value })
        if ($Key -ceq 'extra/downtime' -and $Value -ceq '무중단') { Set-WtField $node 'downtimeText' '' }
        Set-WtField $next $part[0] $node
        return $next
    }
    $rows = Get-WtPlanRowsOf $Plan $part[0]
    for ($i = 0; $i -lt $rows.Count; $i++) {
        if ($rows[$i].id -cne $part[1]) { continue }
        $row = $rows[$i].PSObject.Copy()
        if ($part[2] -ceq 'lines') { Set-WtField $row 'lines' @($Value) } else { Set-WtField $row $part[2] ([string]$Value) }
        $copy = $rows.Clone(); $copy[$i] = $row
        return Set-WtPlanTable $Plan $part[0] $copy
    }
    $Plan
}

function Add-WtPlanUndo($Plan) {
    $script:undo.Add($Plan)
    if ($script:undo.Count -gt $script:undoLimit) { $script:undo.RemoveAt(0) }
    $script:redo.Clear()
}

# 계획서를 바꾸고 화면, 저장, 확인을 잇는다. -Before: 실행 취소 한 단위로 남길 앞 계획서. -Keys: 그 칸들만 바뀌었다
function Set-WtPlan($Plan, $Before, [string[]]$Keys) {
    if ($null -ne $Before) { Add-WtPlanUndo $Before }
    Clear-WtPlanStaleRaw $script:plan $Plan
    $script:plan = $Plan
    $script:dirty = $true
    $script:typing = $false
    # 화면을 그리다 실패해도 저장은 한다
    try { Update-WtPlanKeys $Keys } finally { [void](Save-WtPlanNow) }
}
# 그 칸들만 바뀌었다. 일정은 모든 칸의 자리표와 확인이 걸린다
function Update-WtPlanKeys([string[]]$Keys) { if ($Keys -and -not @($Keys | Where-Object { $_.StartsWith('schedule/') }).Count) { Update-WtPlanScreen -Keys $Keys } else { Update-WtPlanScreen -All } }

# 화면을 지금 계획서에 맞춘다
function Update-WtPlanScreen([string[]]$Keys, [switch]$All) {
    if (-not $script:ui.Count -or -not $script:plan) { return }
    Request-WtPlanFind
    if ($All) { Update-WtPlanForm $script:plan; Add-WtPlanCheck -All } else { Update-WtPlanForm $script:plan -Only $Keys; foreach ($key in $Keys) { Add-WtPlanCheck $key } }
    if ($All -or $Keys -ccontains 'title') { Update-WtPlanHead }
    if ($All -or @($Keys | Where-Object { $_ -clike 'steps/*/title' -or $_ -clike 'steps/*/phase' }).Count) { Update-WtPlanOutline $script:plan (Get-WtPlanForm).Current }
}

# 칸을 닫았다(Commit): 마지막으로 넣은 것($Last) 뒤로 바뀐 것을 넣는다. 되돌릴 값($Opened)과 다르면 실행 취소 한 단위
function Complete-WtPlanCell([string]$Key, $Value, $Opened, $Last) {
    $next = $script:plan
    if (Get-WtPlanChange $Last $Value) { Show-WtPlanOverwrite $Key $Value $Last; $next = Set-WtPlanCellValue $script:plan $Key $Value }
    $before = if (Get-WtPlanChange $Value $Opened) { Set-WtPlanCellValue $next $Key $Opened }
    if (-not [object]::ReferenceEquals($next, $script:plan)) { Set-WtPlan $next $before @($Key); return }
    # 초안으로 이미 넣은 글이다
    if ($null -ne $before) { Add-WtPlanUndo $before }
    Update-WtPlanKeys @($Key)
}
# Esc: 그 칸만 되돌릴 값으로. 친 글($Base와 다름)은 실행 취소 한 단위로 남겨 잘못 누른 Esc를 Ctrl+Z로 되찾는다
function Undo-WtPlanCell([string]$Key, $Opened, $Value, $Last, $Base) {
    $next = if (Get-WtPlanChange $Last $Opened) { Set-WtPlanCellValue $script:plan $Key $Opened } else { $script:plan }
    $before = if ($null -ne $Value -and (Get-WtPlanChange $Base $Value)) { Set-WtPlanCellValue $next $Key $Value }
    if (Find-WtPlanDifference $script:plan $next) { Set-WtPlan $next $before @($Key) } elseif ($before -and -not [object]::ReferenceEquals($before, $script:plan)) { Add-WtPlanUndo $before }
}

# 실행 취소와 다시 실행. 치던 글이 있으면 칸 안의 것이라 하지 않는다. 만든 파일 기록(builds)은 되돌리지 않고, 바뀐 칸으로 가서 보인다
function Invoke-WtPlanUndo($From, $To) {
    if (-not $script:plan -or $script:readOnly) { return $false }
    if ((Get-WtPlanForm).Edit) { $open = Get-WtPlanOpenCell; if ($open.Touched -or (Get-WtPlanForm).Edit.Box.CanUndo) { return $false }; Close-WtPlanCell }
    if (-not $From.Count) { return $false }
    $target = $From[$From.Count - 1]
    $From.RemoveAt($From.Count - 1)
    $now = $script:plan
    $To.Add($now)
    $next = $target.PSObject.Copy()
    Set-WtField $next 'builds' $now.builds
    $place = Find-WtPlanDifference $now $next
    Hide-WtPlanNotice
    Set-WtPlan $next $null $null
    if ($place) { [void](Show-WtPlanTarget $place -Look) }
    Restore-WtPlanFocus $place
    $true
}

# 두 계획서에서 처음 달라진 칸의 키 (실행 취소가 어디를 바꿨는지 보이려고). 없어진 행이면 그 자리의 남은 행, 빈 표면 표 이름
function Find-WtPlanDifference($Old, $New) {
    if ([string]$Old.title -cne [string]$New.title) { return 'title' }
    foreach ($group in 'schedule', 'fields', 'extra') {
        foreach ($p in $New.$group.PSObject.Properties) { if ($p.Name -cne 'custom' -and [string]$Old.$group.($p.Name) -cne [string]$p.Value) { return $(if ($group -ceq 'fields') { $p.Name } else { "$group/$($p.Name)" }) } }
    }
    foreach ($table in 'people', 'steps', 'impacts', 'tests', 'custom') {
        $first = @{ people = 'role'; steps = 'title'; impacts = 'system'; tests = 'item'; custom = 'key' }[$table]
        $before = Get-WtPlanRowsOf $Old $table; $after = Get-WtPlanRowsOf $New $table
        $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($row in $before) { $byId[$row.id] = $row }
        for ($i = 0; $i -lt $after.Count; $i++) {
            $row = $after[$i]; $was = $null
            if (-not $byId.TryGetValue($row.id, [ref]$was)) { return "$table/$($row.id)/$first" }
            if ([object]::ReferenceEquals($was, $row)) { continue }
            foreach ($p in $row.PSObject.Properties) { if ($p.Name -cne 'id' -and (Get-WtPlanChange $was.($p.Name) $p.Value)) { return "$table/$($row.id)/$($p.Name)" } }
        }
        if ($before.Count -ne $after.Count) {
            if (-not $after.Count) { return $(if ($table -cne 'steps') { $table }) }
            for ($i = 0; $i -lt $before.Count; $i++) { if ($i -ge $after.Count -or $before[$i].id -cne $after[$i].id) { return "$table/$($after[[Math]::Min($i, $after.Count - 1)].id)/$first" } }
        }
        for ($i = 0; $i -lt $after.Count; $i++) { if ($before[$i].id -cne $after[$i].id) { return "$table/$($after[$i].id)/$first" } }
    }
}

# ---- 단계와 표의 명령
# 입력 화면과 목차가 알린 일. 번호를 바꾸는 일이라 열린 칸을 먼저 닫는다
function Invoke-WtPlanAct([string]$What, $Arg) {
    if (-not $script:plan -or $script:readOnly) { return }
    Close-WtPlanCell
    $before = $script:plan
    $numbers = Get-WtWorkplanNumbers $before
    # 메뉴를 연 사이(또는 칸을 닫으며 합치는 사이) 없어진 단계나 행이면 아무것도 하지 않는다
    $target = switch ($What) { { $_ -in 'shift', 'moveBefore' } { [string]$Arg[0] } 'remove' { [string]$Arg } }
    if ($target -and -not $numbers.ContainsKey($target)) { return }
    switch ($What) {
        'insert' {
            # 메뉴와 단추는 자리 번호가 아니라 단계를 준다(메뉴를 연 사이 순서가 바뀌어도 그 단계의 위와 아래)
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
            if ($result.Shifted) { Show-WtPlanNotice "$([int]$at + 1)단계를 넣었습니다.$(Format-WtPlanShift $result '뒤 ')" @{ Kind = 'plan'; Before = $before; After = $next; Step = $id } }
            [void](Open-WtPlanCell "steps/$id/title")
        }
        'shift' {
            $at = $numbers[$Arg[0]] - 1 + $Arg[1]
            if ($at -lt 0 -or $at -ge $before.steps.Count) { return }
            Move-WtPlanStepTo $before $Arg[0] $at
            Show-WtPlanStep $Arg[0] -NoFocus
        }
        # 끌어 놓기: 그 단계의 앞으로(빈 글이면 맨 뒤). 끄는 사이 없어진 단계면 아무것도 하지 않는다
        'moveBefore' {
            if ($Arg[1] -and -not $numbers.ContainsKey($Arg[1])) { return }
            $from = $numbers[$Arg[0]] - 1
            $edge = if ($Arg[1]) { $numbers[$Arg[1]] - 1 } else { $before.steps.Count }
            $to = if ($edge -gt $from) { $edge - 1 } else { $edge }
            if ($to -ne $from) { Move-WtPlanStepTo $before $Arg[0] $to; Show-WtPlanStep $Arg[0] -NoFocus }
        }
        'remove' {
            $number = $numbers[$target]
            $cut = Get-WtWorkplanReferences $before $target
            $result = Remove-WtWorkplanStep $before $target
            $next = Join-WtPlanSteps $before $result.Plan
            Set-WtPlan $next $before $null
            $lost = if ($cut) { " 이 단계를 가리키던 참조 ${cut}곳이 끊겼습니다." } else { '' }
            Show-WtPlanNotice "${number}단계를 삭제했습니다.$(Format-WtPlanShift $result '뒤 ')$lost" @{ Kind = 'plan'; Before = $before; After = $next; Step = '' }
            if ($next.steps.Count) { Show-WtPlanStep $next.steps[[Math]::Min($number - 1, $next.steps.Count - 1)].id -NoFocus }
        }
        # 구간, 작업 구분, 진행 상태, 참여 인원의 구분처럼 고르는 칸
        'set' {
            $now = Get-WtPlanValueAt $before $Arg.Key
            if ($null -eq $now -or $now -ceq [string]$Arg.Value) { return }
            # 구간은 번호 옆의 이름과 구간 선이 걸려 단계를 모두 다시 본다
            $keys = if ($Arg.Key -clike 'steps/*/phase') { $null } elseif ($Arg.Key -ceq 'extra/downtime') { @('extra/downtime', 'extra/downtimeText') } else { @($Arg.Key) }
            Set-WtPlan (Set-WtPlanCellValue $before $Arg.Key $Arg.Value) $before $keys
        }
        'rowAdd' { Set-WtPlan (Join-WtPlanTable $before (Add-WtWorkplanRow $before ([string]$Arg)) ([string]$Arg)) $before $null }
        'rowRemove' {
            if (-not @((Get-WtPlanRowsOf $before $Arg.Table) | Where-Object { $_.id -ceq $Arg.Id }).Count) { return }
            $next = Join-WtPlanTable $before (Remove-WtWorkplanRow $before $Arg.Table $Arg.Id) $Arg.Table
            Set-WtPlan $next $before $null
            Show-WtPlanNotice '행을 삭제했습니다.' @{ Kind = 'plan'; Before = $before; After = $next; Step = '' }
        }
        'preset' {
            $next = Join-WtPlanTable $before (Add-WtWorkplanTestPresets $before) 'tests'
            if ((Get-WtPlanJson $next.tests) -ceq (Get-WtPlanJson $before.tests)) { return }
            Set-WtPlan $next $before $null
            $added = $next.tests.Count - $before.tests.Count
            Show-WtPlanNotice $(if ($added) { "테스트 항목 ${added}개를 넣었습니다." } else { '비어 있던 예상 결과를 채웠습니다.' }) @{ Kind = 'plan'; Before = $before; After = $next; Step = '' }
        }
        # 우클릭으로 줄 하나를 명령과 글 사이에서 바꾼다. 메뉴를 연 뒤 그 줄이 바뀌었으면 엉뚱한 줄을 바꾸게 되므로 하지 않는다
        'command' {
            $lines = Get-WtPlanValueAt $before $Arg.Key
            if ($null -eq $lines -or $Arg.Line -ge $lines.Count -or [string]$lines[$Arg.Line].text -cne $Arg.Text) { return }
            $copy = @(Copy-WtItem @($lines))
            Set-WtPlanLineCommand $copy[$Arg.Line] $Arg.Command
            Set-WtPlan (Set-WtPlanCellValue $before $Arg.Key $copy) $before @($Arg.Key)
        }
    }
}
# 계산이 준 새 계획서(통째 복사본)에서 그 표만 가져온다. 나머지는 앞 객체를 그대로 써서 화면이 다시 그리지 않는다
function Join-WtPlanTable($Before, $After, [string]$Table) { Set-WtPlanTable $Before $Table (Get-WtPlanRowsOf $After $Table) }



function Move-WtPlanStepTo($Before, [string]$Id, [int]$Index) {
    $from = (Get-WtWorkplanNumbers $Before)[$Id]
    $result = Move-WtWorkplanStep $Before -Id $Id -Index $Index
    $next = Join-WtPlanSteps $Before $result.Plan
    Set-WtPlan $next $Before $null
    Show-WtPlanNotice "${from}단계를 $($Index + 1)단계로 옮겼습니다.$(Format-WtPlanShift $result '')" @{ Kind = 'plan'; Before = $Before; After = $next; Step = '' }
}

# 계산이 준 새 계획서(통째 복사본)에서 순서만 가져오고 바뀌지 않은 단계는 앞 객체를 그대로 쓴다 (화면이 그 단계를 다시 보지 않게)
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


# ---- 확인
# 다시 볼 곳을 적고 300ms 뒤에 돌린다 (그사이 또 바뀌면 다시 센다)
function Add-WtPlanCheck([string]$Key, [switch]$All) {
    if ($All -or $Key.StartsWith('schedule/')) { $script:checkAll = $true } else { $part = $Key.Split('/'); [void]$script:checkScopes.Add($(if ($part[0] -ceq 'steps') { $part[1] } else { '' })) }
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
            # 단계 밖의 Step은 빈 값(AutomationNull)이라 [string]으로는 빈 글이 되지 않는다. 글로 끼워 넣어 맞춘다
            $kept = @($script:issues | Where-Object { -not $script:checkScopes.Contains("$($_.Step)") })
            $order = @{}; $i = 0
            foreach ($check in (Get-WtWorkplanChecks)) { $order[$check.Name] = $i++ }
            $numbers = Get-WtWorkplanNumbers $script:plan
            $script:issues = @(@($kept) + @($fresh) | Sort-Object -Stable -Property { $order[$_.Check] }, { if ($_.Step) { if ($numbers.ContainsKey($_.Step)) { $numbers[$_.Step] } else { [int]::MaxValue } } elseif ($_.Tab -ceq 'impact') { [int]::MaxValue } else { 0 } })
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
    Set-WtPlanFormIssues $script:issues
    Update-WtPlanChecks $script:plan $script:issues $counts $today $script:readOnly
    Update-WtPlanDocx
}

<#
오른쪽 줄이 든 확인 결과 → 고치던 칸을 닫고 다시 본 지금의 같은 것. 이미 고쳤으면 $null.
  같은 자리, 같은 글이 여럿이면, 수가 그대로일 때는 차례로 짝짓고 달라졌으면 줄 전체가 같은 것만 본다(다른 줄을 넘기거나 고르지 않게)
#>
function Resolve-WtPlanIssue($Issue) {
    $same = { @($script:issues | Where-Object { $_.Check -ceq $Issue.Check -and $_.Key -ceq $Issue.Key -and $_.Match -ceq $Issue.Match }) }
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

# 확인 줄을 눌렀다: 그 자리로 가서 걸린 글을 고른다. 다른 탭이나 접힌 확장 항목이면 Show-WtPlanTarget이 바꾸고 펼친다
function Open-WtPlanIssue($Issue) {
    if (-not $script:plan) { return }
    Hide-WtPlanSideOverlay
    if ($null -eq $Issue.Start) { [void](Show-WtPlanTarget $Issue.Key -At 'all'); return }
    if (-not $script:readOnly) { $Issue = Resolve-WtPlanIssue $Issue; if (-not $Issue) { return } }
    [void](Show-WtPlanTarget $Issue.Key -At @{ Line = [int]$Issue.Line; Offset = [int]$Issue.Start; Select = [int]$Issue.Length })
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

# 모두 작업일로, 모두 잇기: 지금 글로 다시 찾은 것을 바꾼다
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
    $text = if ($Check -ceq '글로 적은 단계 번호') { "$($result.Changed)곳을 단계에 이었습니다." } else { "$($result.Changed)곳을 작업일로 바꿨습니다." }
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
# 본문 아래 한 줄을 10초 보인다(-Stay면 다음 알림까지). -Undo가 있으면 실행 취소 단추를, 만든 파일(Kind file)이면 열기와 폴더에서 보기를 둔다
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
    (Get-WtPlanForm).Room = [Math]::Max(44, $script:ui.Notice.ActualHeight + 8)   # 커서 줄이 알림 줄에 가리지 않게
    if ($script:timers.Notice) { $script:timers.Notice.Stop(); if (-not $Stay) { $script:timers.Notice.Start() } }
}
function Hide-WtPlanNotice {
    $script:notice = $null
    if ($script:timers.Notice) { $script:timers.Notice.Stop() }
    if ($script:ui.Count) { $script:ui.Notice.Visibility = 'Collapsed'; (Get-WtPlanForm).Room = 8 }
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
    if ($place) { [void](Show-WtPlanTarget $place -Look) }
    Restore-WtPlanFocus $place
}

# ---- docx 내보내기
function Get-WtPlanOutFolder {
    $folder = ([string](Get-WtSetting 'workplan.outFolder')).Trim()
    if ($folder) { $folder } else { [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), '작업계획서') }
}

# 내보낼 수 없는 이유와 고칠 칸 @{ Text; Key }. 내보낼 수 있으면 $null
function Get-WtPlanDocxBlock {
    if (-not $script:plan) { return @{ Text = '열린 계획서가 없습니다.'; Key = '' } }
    if ($script:readOnly) { return @{ Text = "고칠 수 없는 계획서라 만들지 않습니다. ($($script:problem))"; Key = '' } }
    $raw = $script:rawTexts[$script:planId]
    if ($raw -and $raw.Count) { $key = @($raw.Keys | Sort-Object)[0]; return @{ Text = "$(Get-WtPlanFieldLabel $key.Split('/')[-1])의 「$($raw[$key])」를 읽지 못했습니다."; Key = $key } }
    if ($null -eq (ConvertFrom-WtDateText $script:plan.schedule.startDate)) { return @{ Text = '작업 일시를 먼저 입력하세요.'; Key = 'schedule/startDate' } }
    $lost = @($script:issues | Where-Object Check -CEQ '단계 참조')
    if ($lost.Count) { return @{ Text = "없는 단계를 가리키는 곳이 $($lost.Count)곳 있습니다."; Key = $lost[0].Key; Issue = $lost[0] } }
}
function Update-WtPlanDocx {
    if (-not $script:ui.Count) { return }
    $ready = $null -ne $script:plan -and -not $script:readOnly
    $script:ui.Docx.IsEnabled = $ready
    $script:ui.Docx.ToolTip = if ($script:readOnly) { "고칠 수 없는 계획서라 만들지 않습니다. ($($script:problem))" } else { 'docx 내보내기' }
}

# docx 단추의 메뉴: 내장 양식, 추가 양식(workplan-formats 폴더, 열 때마다 다시 본다), 양식 폴더 열기.
# 불러오지 못한 양식과 지금 내보낼 수 없는 계획서는 비활성이고 이유가 툴팁이다
function Update-WtPlanDocxMenu($Menu) {
    $Menu.Items.Clear()
    if (-not $script:plan) { return }
    if ($script:checkAll -or $script:checkScopes.Count) { Invoke-WtPlanCheck }
    $block = Get-WtPlanDocxBlock
    $formats = @(Get-WtWorkplanFormats -Refresh)
    foreach ($format in $formats) {
        if ([object]::ReferenceEquals($format, $formats[1])) { [void]$Menu.Items.Add([Windows.Controls.Separator]::new()); [void]$Menu.Items.Add((New-WtMenuCaption 'workplan-formats')) }
        $item = New-WtMenuItem $format.Name { param($v) Invoke-WtPlanExport $v } $format.Id
        $why = if ($format.State -cne 'ok') { $format.Error } elseif ($block) { $block.Text }
        $item.InputGestureText = if ($format.Source -ceq 'builtin') { '기본 내장' } elseif ($format.State -cne 'ok') { '불러오지 못함' } else { [IO.Path]::GetFileName($format.Source) }
        $item.IsEnabled = -not $why
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        if ($why) { $item.ToolTip = $why }
        [void]$Menu.Items.Add($item)
    }
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$Menu.Items.Add((New-WtMenuItem '양식 폴더 열기' { Open-WtPlanFormatFolder }))
}
function Open-WtPlanFormatFolder { try { Open-WtPath (Get-WtWorkplanFormatFolder -Create) } catch { Show-WtPlanNotice "양식 폴더를 열지 못했습니다. $($_.Exception.Message)" -Stay } }

# 양식을 골랐다: 열린 칸을 닫고 저장한 뒤 다시 확인하고, 막을 것이 있으면 그 칸으로 가고, 오류나 양식의 안내가 있으면 묻는다
function Invoke-WtPlanExport([string]$FormatId) {
    if ($script:making -or -not $script:plan) { return }
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    # 저장하지 못한 글로 만들지 않는다
    if (-not (Save-WtPlanNow) -or ($script:loaded -and (Get-WtDataWriteStatus (Get-WtStorePath 'workplans')).State -eq 'failed')) { Show-WtPlanNotice '계획서를 저장하지 못해 docx를 만들지 않았습니다.' -Stay; return }
    Update-WtPlanDay
    if ($script:checkAll -or $script:checkScopes.Count) { Invoke-WtPlanCheck }
    $block = Get-WtPlanDocxBlock
    if ($block) {
        Show-WtPlanNotice "docx를 만들지 않았습니다. $($block.Text)"
        if ($block.Issue) { Open-WtPlanIssue $block.Issue } elseif ($block.Key) { [void](Show-WtPlanTarget $block.Key -At 'all') }
        return
    }
    $format = @(Get-WtWorkplanFormats | Where-Object { $_.State -ceq 'ok' -and $_.Id -ceq $FormatId })[0]
    if (-not $format) { Show-WtPlanNotice '고른 양식이 없어졌습니다. 양식 폴더를 확인하세요.' -Stay; return }
    try { $advice = @(Invoke-WtWorkplanFormatValidate -Plan $script:plan -FormatId $FormatId) }
    catch { Show-WtPlanNotice "docx를 만들지 못했습니다. $($format.Name) 확인 중 오류: $($_.Exception.Message)" -Stay; return }
    $ask = Get-WtPlanDocxAsk $advice
    if ($ask) {
        $id = $script:planId
        $choice = Read-WtPlanDocxChoice $ask.Title $ask.Lines
        if ($script:planId -cne $id) { return }
        if ($choice -ceq 'fix') { if ($ask.First.PSObject.Properties['Start']) { Open-WtPlanIssue $ask.First } elseif ($ask.Key) { [void](Show-WtPlanTarget $ask.Key) }; return }
        if ($choice -cne 'make') { [void]$script:ui.Docx.Focus(); return }
    }
    $script:making = @{ Id = $script:planId; Plan = $script:plan; Format = @{ Id = $format.Id; Name = $format.Name }; Build = $(if ($format.Id -ceq 'detail') { New-WtWorkplanDocxBuild $script:plan -Terms $format.Terms }); Work = $null }
    Show-WtPlanNotice 'docx를 만드는 중…' -Stay
    if ($script:making.Build) { Step-WtPlanDocx } else { [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanDocx }) }   # 추가 양식은 알림을 먼저 보인 뒤 한 번에 만든다
}

# 물을 것: 남은 오류와 양식의 안내. 공통 경고는 묻지 않는다. 없으면 $null
function Get-WtPlanDocxAsk([object[]]$Advice) {
    $errors = @($script:issues | Where-Object Level -CEQ 'error')
    if (-not $errors.Count -and -not $Advice.Count) { return }
    $lines = @(
        foreach ($check in (Get-WtWorkplanChecks)) {
            $found = @($errors | Where-Object Check -CEQ $check.Name)
            if ($check.Name -ceq '작업 일시') { foreach ($one in $found) { [string]$one.Text } } elseif ($found.Count) { "$($check.Name) $($found.Count)건" }
        }
        foreach ($one in $Advice) { [string]$one.Text }
    )
    $title = if ($errors.Count) { "오류가 $($errors.Count)건 있습니다. 이대로 만들까요?" } else { "확인할 것이 $($Advice.Count)건 있습니다. 이대로 만들까요?" }
    $first = if ($errors.Count) { $errors[0] } else { $Advice[0] }
    @{ Title = $title; Lines = $lines; First = $first; Key = $(if (-not $errors.Count) { Get-WtPlanAdviceKey $first }) }
}
# 양식의 안내(Tab, Section, Field) → 칸 이름
function Get-WtPlanAdviceKey($One) {
    $field = [string]$One.Field
    if (-not $field) { return @{ info = 'title'; steps = $(if ($script:plan.steps.Count) { "steps/$($script:plan.steps[0].id)/title" }); impact = 'risk' }[[string]$One.Tab] }
    if ($field.Contains('/') -or $field -ceq 'title' -or $field -cin 'people', 'impacts', 'tests', 'custom') { return $field }
    if ($field -ceq 'steps') { return $(if ($script:plan.steps.Count) { "steps/$($script:plan.steps[0].id)/title" }) }
    foreach ($group in 'schedule', 'extra') { if ($script:plan.$group.PSObject.Properties[$field]) { return $(if ($field -ceq 'custom') { 'custom' } else { "$group/$field" }) } }
    if ($script:plan.fields.PSObject.Properties[$field]) { $field }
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

# 내장 양식은 조금씩, 추가 양식은 한 번에 만들고, 다 되면 화면 밖에서 쓴다. 만드는 동안 글을 쳐도 누를 때의 계획서로 만든다
function Step-WtPlanDocx {
    $making = $script:making
    if (-not $making -or $making.Work) { return }
    try {
        if ($making.Build) {
            if (Step-WtWorkplanDocxBuild $making.Build 15) { [void]$script:ui.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanDocx }); return }
            $bytes = Complete-WtWorkplanDocxBuild $making.Build
        } else { $bytes = ConvertTo-WtWorkplanFormatDocx -Plan $making.Plan -FormatId $making.Format.Id }
        $name = Get-WtWorkplanFileName -Plan $making.Plan -FormatId $making.Format.Id -Existing @()
        $making.Build = $null
        # 빠른 디스크에서도 같은 입력 처리 중에는 완료 콜백을 실행하지 않는다. 연속 클릭은 한 건이다.
        $making.Work = Start-WtOutputFile -Folder (Get-WtPlanOutFolder) -Stem $name.Stem -Extension '.docx' -After $name.After -Bytes $bytes -Context $making -OnDone { param($result) Complete-WtPlanDocx $result }
    } catch { $script:making = $null; Show-WtPlanNotice "docx를 만들지 못했습니다. $($making.Format.Name): $($_.Exception.Message)" -Stay }
}

# 썼다(또는 쓰지 못했다): 만든 파일을 계획서에 적고 알린다
function Complete-WtPlanDocx($Result) {
    $making = $Result.Context
    $script:making = $null
    if ($Result.Error) { Show-WtPlanNotice "docx를 만들지 못했습니다. $($Result.Error)$(if ($Result.Late) { ' 늦게 저장될 수 있으니 폴더를 확인하세요.' })" -Stay; return }
    $name = [IO.Path]::GetFileName($Result.Path)
    $text = "$($making.Format.Name) v$($Result.Number)$(if ("$($Result.Number)"[-1] -cin '2', '4', '5', '9') { '를' } else { '을' }) 저장했습니다."
    if ($script:planId -cne $making.Id) { $text = "「$(Get-WtPlanTitle $making.Plan)」 $text" }
    $why = Add-WtPlanBuild $making.Id ([pscustomobject]@{ formatId = $making.Format.Id; formatName = $making.Format.Name; n = $Result.Number; at = (Get-WtStamp); path = $Result.Path })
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
            Set-WtPlanFormPlan $script:plan
            $script:dirty = $true
            [void](Save-WtPlanNow)
            Add-WtPlanCheck -All   # 만든 파일 줄, 지난 작업의 작업 일시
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

# 만든 파일: 열기, 폴더에서 보기, 경로 복사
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

# 목록 줄. 예정: 일정이 없거나 틀리거나 지난 것 → 진행 중 → 가까운 날짜부터 → 고칠 수 없는 것. 지난 작업(만든 파일이 있고 끝난 것): 최근 날짜부터, 마지막에 만든 양식과 판
function Get-WtPlanRows {
    $today = (Get-WtPlanToday).Date
    $bad = [string][char]0xEB90
    $upcoming = [Collections.Generic.List[object]]::new(); $past = [Collections.Generic.List[object]]::new()
    foreach ($entry in (Get-WtPlanEntries)) {
        $item = Get-WtPlanShown $entry   # 저장 전이라도 고치는 것과 들고 있는 것을 보인다
        $title = Get-WtPlanTitle $item
        $row = [pscustomobject]@{ Id = $entry.Id; Title = $title; Sub = ''; Icon = ''; Name = ''; Tip = $null; IsHead = $false; Faint = $title -ceq '제목 없음'; Entry = $entry; Rank = 3; Key = 0L }
        if ($entry.State -ne 'ok') {
            $row.Sub = if ($entry.State -eq 'readonly') { '읽기 전용' } else { '읽지 못한 항목' }
            $row.Icon = if ($entry.State -eq 'readonly') { '' } else { $bad }
            $row.Tip = [string]$entry.Problem; $row.Rank = 4
            $upcoming.Add($row)
        } else {
            $info = Get-WtWorkplanScheduleInfo $item $today
            if ($info.State -ceq 'missing') {
                $row.Sub = '작업 일시 없음'; $row.Icon = $bad; $row.Rank = 0
                $at = ConvertFrom-WtStamp $item.updated
                $row.Key = if ($null -ne $at) { - $at.UtcTicks } else { 0L }
                $upcoming.Add($row)
            } else {
                $end = if ($info.EffectiveEndDate -and $info.EffectiveEndDate -gt $info.StartDate) { $info.EffectiveEndDate } else { $info.StartDate }
                $day = Format-WtDate $info.StartDate -Kind table -End $end -Today $today
                if ((Get-WtWorkplanGroup $item $today) -ceq 'past') {
                    $last = @(Get-WtPlanBuildOrder $item)[0]
                    $row.Sub = "$day, $($last.formatName) v$($last.n)"; $row.Tip = $row.Sub; $row.Key = - $info.StartDate.Ticks
                    $past.Add($row)
                } else {
                    $row.Key = $info.StartDate.Ticks
                    switch ($info.State) {
                        'invalid' { $row.Sub = "$day, 일정 확인"; $row.Icon = $bad; $row.Tip = (@($info.Errors | ForEach-Object { $_.Text }) -join "`n"); $row.Rank = 1 }
                        'past' { $row.Sub = "$day, $(Format-WtPlanGap $end $today)"; $row.Icon = $bad; $row.Rank = 1; $row.Key = - $info.StartDate.Ticks }
                        'active' { $row.Sub = "$day, 진행 중"; $row.Rank = 2 }
                        default { $row.Sub = "$day, $(Format-WtPlanGap $info.StartDate $today)" }
                    }
                    $upcoming.Add($row)
                }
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

# 목록을 다시 채운다. 그대로인 줄은 같은 줄 객체를 두고 자리만 옮긴다: 스크롤과 포커스가 그대로이고,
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

# 단추의 메뉴는 여는 길(누르기, 우클릭, Shift+F10)마다 열기 직전에 채운다. 지난번에 채운 것이 남아 다른 계획서를 가리키지 않게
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
    [void]$Menu.Items.Add((New-WtMenuItem '빈 계획서' { New-WtPlanItem } -Icon 0xE8A5))
    $copy = New-WtMenuItem '지금 계획서 복사' { Copy-WtPlanItem $script:planId } -Icon 0xE8C8
    if ($script:plan -and -not $script:readOnly) { [void]$Menu.Items.Add($copy) }
    $gone = @(Get-WtPlanDeleted)
    if (-not $gone.Count) { return }
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $head = New-WtSubmenuItem '지운 계획서' -Icon 0xE7A7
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

# 목록 우클릭과 머리의 더 보기. 순서: 열기 → 고정 → 위험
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
    $Menu.Items.Insert(0, $redoItem)
    $Menu.Items.Insert(0, $undoItem)
}

function Get-WtPlanShortcut([string]$Id, [string]$Title) { [pscustomobject]@{ Page = 'workflows'; Key = "plan:$Id"; Title = $Title; Sub = '작업계획서'; Icon = 0xE8A5 } }

# ---- 열기, 만들기, 삭제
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
    if (-not $script:rawTexts.ContainsKey($Id)) { $script:rawTexts[$Id] = @{} }
    try { Set-WtPlanForm $script:plan -ReadOnly:$script:readOnly -Raw $script:rawTexts[$Id] }
    catch { if (-not $script:readOnly) { throw }; $script:plan = $null; Set-WtPlanForm $null }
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
    Set-WtPlanForm $null
    Reset-WtPlanFind
    Invoke-WtPlanCheck
    Update-WtPlanHead; Update-WtPlanOutline $null ''; Update-WtPlanStatus; Show-WtPlanState
}

# 새 계획서의 작성자와 내부 담당: 가장 최근에 고친 계획서의 것
function Get-WtPlanPeople {
    $best = $null; $bestAt = [DateTimeOffset]::MinValue
    foreach ($entry in $script:entries) {
        if ($entry.State -ne 'ok') { continue }
        $at = ConvertFrom-WtStamp $entry.Item.updated
        if ($null -ne $at -and $at -ge $bestAt) { $best = Get-WtPlanShown $entry; $bestAt = $at }
    }
    if (-not $best) { return @{ Author = ''; Owner = '' } }
    $own = @($best.people | Where-Object { $_.role -ceq '내부 담당' -and $_.name })[0]
    @{ Author = [string]$best.fields.author; Owner = $(if ($own) { [string]$own.name } else { '' }) }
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
    if (-not $source) { return }
    Add-WtPlanItem (Copy-WtWorkplan $source -At (Get-WtStamp)) 'schedule/startDate'
    Show-WtPlanNotice '복사했습니다. 작업 일시를 입력하세요.'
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
    $script:rawTexts.Remove($Id)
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
    Show-WtPlanNotice "「$title」 계획서를 삭제했습니다." @{ Kind = 'delete'; Id = $Id; Plan = $script:plan }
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
    Set-WtPlanHeadTitle $(if ($script:plan) { [string]$script:plan.title } else { '' })
    $script:ui.Find.IsEnabled = $null -ne $script:plan
    Update-WtPlanDocx
}
# 머리의 제목. 작업 제목을 치는 동안에도 바로 따라간다
function Set-WtPlanHeadTitle([string]$Text) {
    $ui = $script:ui
    $title = if ($Text.Trim()) { $Text.Trim() } elseif ($script:plan) { '제목 없음' } else { '' }
    if ($ui.Title.Text -cne $title) { $ui.Title.Text = $title; $ui.Title.ToolTip = $title }
    Set-WtResource $ui.Title Foreground $(if ($Text.Trim()) { 'B.Text.Primary' } else { 'B.Text.Tertiary' })
}

# 불러오는 중, 읽지 못함, 비어 있음, 고칠 수 없는 항목, 입력 화면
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
    $ui.Form.Visibility = if ($text -or -not $script:plan) { 'Collapsed' } else { 'Visible' }
    $ui.Head.Visibility = $ui.Form.Visibility
    $ui.Side.Visibility = $ui.Form.Visibility
}

function New-WtPlanView {
    foreach ($timer in $script:timers.Values) { $timer.Stop() }
    $script:loaded = $false; $script:loading = $false; $script:loadError = ''; $script:store = $null; $script:stamp = ''; $script:entries = @(); $script:notice = $null
    $script:planId = ''; $script:plan = $null; $script:base = $null; $script:dirty = $false; $script:typing = $false; $script:saveError = ''; $script:readOnly = $false; $script:problem = ''
    $script:undo.Clear(); $script:redo.Clear(); $script:issues = @(); $script:held = @{}; $script:rawTexts = @{}; $script:checkAll = $false; $script:checkScopes.Clear(); $script:making = $null; $script:builtLast = $null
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
    $docx = [Windows.Controls.Button]::new(); Set-WtStyle $docx 'Plan.DocxButton'
    $icon = [Windows.Shapes.Path]::new(); Set-WtStyle $icon 'Plan.DocxIcon'; $docx.Content = $icon
    $docx.ToolTip = 'docx 내보내기'
    [Windows.Automation.AutomationProperties]::SetName($docx, 'docx 내보내기')
    $docx.IsEnabled = $false
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($docx, $true)
    Set-WtPlanButtonMenu $docx { param($menu) Close-WtPlanCell; Update-WtPlanDocxMenu $menu } -Right
    $search = New-WtButton '' -Kind Icon -Icon 0xE721 -ToolTip '찾아 바꾸기 (Ctrl+F)'
    [Windows.Automation.AutomationProperties]::SetName($search, '찾아 바꾸기')
    $search.Add_Click({ if (Test-WtPlanFindOpen) { [void](Close-WtPlanFind) } else { [void](Open-WtPlanFind -Key (Get-WtPlanFocusKey)) } })
    $more = New-WtButton '' -Kind Icon -Icon 0xE712 -ToolTip '더 보기'
    [Windows.Automation.AutomationProperties]::SetName($more, '더 보기')
    Set-WtPlanButtonMenu $more { param($menu) Close-WtPlanCell; Update-WtPlanMoreMenu $menu } -Right
    foreach ($x in $docx, $search, $more) { $x.VerticalAlignment = 'Center'; [void](Add-WtChild $buttons $x) }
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

    $form = New-WtPlanForm -On @{
        Commit = { param($Key, $Value, $Opened, $Last) Complete-WtPlanCell $Key $Value $Opened $Last }
        Cancel = { param($Key, $Opened, $Value, $Last, $Base) Undo-WtPlanCell $Key $Opened $Value $Last $Base }
        Draft = {
            param($Key, $Text)
            $script:typing = -not (Test-WtPlanDateOpen)
            if ($Key -ceq 'title') { Set-WtPlanHeadTitle $Text }
            Update-WtPlanStatus
            foreach ($name in 'Save', 'Check') { $script:timers[$name].Stop(); $script:timers[$name].Start() }
        }
        # 닫을 때 바뀐 것이 없어 알리지 않았어도, 초안으로 넣어 둔 것이 남았으면 저장을 마친다
        Closed = { $script:typing = $false; $script:timers.Save.Stop(); if ($script:dirty -and -not $script:saveError) { [void](Save-WtPlanNow) } else { Update-WtPlanStatus } }
        Save = { param($ByUser) if ($ByUser) { Save-WtPlanByUser } else { Save-WtPlanDraft } }
        Act = { param($What, $Arg) Invoke-WtPlanAct $What $Arg }
        Step = { param($Id) Set-WtPlanOutlineCurrent $Id }
        Raw = { Update-WtPlanDocx; Update-WtPlanStatus; Set-WtPlanFormIssues $script:issues }
    }
    $find = New-WtPlanFind -On @{
        Plan = { $script:plan }
        Blocked = { if ($script:readOnly) { '고칠 수 없는 계획서입니다.' } }
        Close = { Close-WtPlanCell }
        Apply = { param($Result, $Text) Set-WtPlanReplaced $Result $Text }
        Toggle = { param($Open) if ($script:ui.Count) { Set-WtStyle $script:ui.Find $(if ($Open) { 'Btn.Icon.On' } else { 'Btn.Icon' }) } }
    }
    $body = [Windows.Controls.DockPanel]::new()
    foreach ($x in $head, $find) { [Windows.Controls.DockPanel]::SetDock($x, 'Top') }
    foreach ($x in $head, $find, $form) { [void]$body.Children.Add($x) }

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
    foreach ($x in $undo, $reveal, $open) { [Windows.Controls.DockPanel]::SetDock($x, 'Right') }   # 오른쪽부터 놓는다: 글, 열기, 폴더에서 보기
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
        Date = { Hide-WtPlanSideOverlay; [void](Show-WtPlanTarget 'schedule/startDate' -At 'all') }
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

    $script:ui = @{ Root = $grid; Card = $card; Head = $head; Title = $title; StatusKey = $null; Status = $status; StatusIcon = $statusIcon; StatusText = $statusText; Docx = $docx; Find = $search; More = $more; StateButton = $null
        Form = $form; State = $state; Notice = $notice; NoticeText = $noticeText; NoticeUndo = $undo; NoticeOpen = $open; NoticeReveal = $reveal; Side = $side }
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

# 탭에 들어올 때와 모듈을 고를 때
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

# 날이 바뀌었으면 간격과 지난 날짜를 다시 센다
function Update-WtPlanDay {
    $today = (Get-WtPlanToday).Date
    if (-not $script:loaded -or $script:shownDay -eq $today) { return }
    $script:shownDay = $today
    Update-WtPlanList
    if ($script:plan) { Add-WtPlanCheck -All; Invoke-WtPlanCheck }
}

# 이 모듈이 골라져 있을 때 누른 키 (틀이 부른다). 처리했으면 $true
function Invoke-WtPlanKey($Key, $Modifiers) {
    # 글 상자에서 고른 글(한 줄)이 있으면 찾을 글이다. 찾기는 그 칸부터
    if ($Key -in 'F', 'H', 'F3', 'Escape') {
        $focus = [Windows.Input.Keyboard]::FocusedElement
        $cellKey = Get-WtPlanFocusKey
        $picked = if ($cellKey -and $focus -is [Windows.Controls.TextBox] -and $focus.SelectedText -and $focus.SelectedText -notmatch '[\r\n{]') { $focus.SelectedText } else { '' }
        # 치던 칸의 Esc는 그 칸을 되돌리는 것이다
        if (-not ($Key -eq 'Escape' -and (Get-WtPlanForm).Edit) -and (Invoke-WtPlanFindKey $Key $Modifiers $picked $cellKey)) { return $true }
    }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::Control) { return $false }
    # 찾기 막대에서 치던 글의 실행 취소는 그 칸의 것이다
    if ($Key -in 'Z', 'Y') { $focus = [Windows.Input.Keyboard]::FocusedElement; if ($focus -is [Windows.Controls.TextBox] -and -not (Get-WtPlanFocusKey) -and $focus.CanUndo) { return $false } }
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

# ---- 항목 열기, 끝내기
# 홈 바로 가기가 남아 있는지와 지금 이름. 화면을 열기 전이면 파일만 가볍게 읽는다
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

# 읽지 못한 날짜나 시각의 원문이 남아 있으면 끝낼 때 사라지므로 묻는다 (다른 글은 모두 저장한다). 없어진 계획서의 것은 묻지 않는다
function Get-WtPlanStuck { foreach ($id in @($script:rawTexts.Keys)) { if ($script:rawTexts[$id].Count -and (Get-WtPlanEntry $id)) { $id } } }
function Test-WtPlanDateStuck { [bool](@(Get-WtPlanStuck).Count -or ($script:ui.Count -and (Test-WtPlanDateBroken))) }
function Confirm-WtPlanExit {
    Close-WtPlanCell
    foreach ($id in @(Get-WtPlanStuck)) {
        Open-WtPlanItem $id -Auto
        $raw = $script:rawTexts[$id]
        $keys = @($raw.Keys | Sort-Object)
        if ((Read-WtPlanDateChoice (Get-WtPlanTitle $script:plan) @($keys | ForEach-Object { "$(Get-WtPlanFieldLabel $_.Split('/')[-1]): $($raw[$_])" })) -ne 'drop') { [void](Show-WtPlanTarget $keys[0] -At 'all'); return $false }
        $raw.Clear()
        Update-WtPlanForm $script:plan -Only $keys
        Update-WtPlanDocx; Update-WtPlanStatus; Set-WtPlanFormIssues $script:issues
    }
    $true
}
function Read-WtPlanDateChoice([string]$Title, [string[]]$Lines) {
    $dialog = New-WtModal '읽지 못한 작업 일시를 버리고 끝낼까요?'
    foreach ($text in @("「$Title」의 일시에 쓴 글을 읽지 못했습니다.") + $Lines) { $line = New-WtText $text; $line.TextWrapping = 'Wrap'; [void](Add-WtChild $dialog.Body $line) }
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
    if ($script:making -and -not $script:making.Work) { if ($script:making.Build) { while (Step-WtWorkplanDocxBuild $script:making.Build 1000) { } }; Step-WtPlanDocx }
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
        @{ Group = '작업계획서'; Label = '쓰지 않을 기호'; Control = $bad; Note = '계획서에 이 기호가 있으면 확인 탭에서 알려 줍니다. 비우면 확인하지 않습니다.' }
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
    -Help @('작업계획서를 기본 정보, 작업 절차, 영향 및 원복 세 탭에서 씁니다. 단계를 끼우거나 옮기면 번호와 참조가 따라 바뀝니다.', '틀린 날짜, 끊긴 참조, 빈칸을 오른쪽 확인에 모아 보입니다. 누르면 그 칸으로 갑니다.', 'Ctrl+F와 Ctrl+H로 계획서의 모든 탭에서 찾고 바꿉니다. 자리표는 건드리지 않고, 모두 바꾸기는 한 번에 되돌립니다.', 'docx 내보내기는 고른 양식으로 저장 폴더(기본은 문서\작업계획서)에 새 파일을 만듭니다. Word를 켜지 않고, 있는 파일을 덮어쓰지 않습니다. 추가 양식은 양식 폴더에 모듈 파일을 두면 메뉴에 나옵니다.') `
    -Shortcuts @(
        @('Ctrl + N', '빈 계획서 만들기'), @('Ctrl + S', '저장'), @('Ctrl + Z / Ctrl + Y', '계획서 실행 취소 / 다시 실행'),
        @('Ctrl + F / Ctrl + H / F3', '계획서에서 찾기 / 바꾸기 / 다음 찾기'), @('Alt + C / Alt + R', '찾기 막대에서 대소문자 구분 / 정규식'), @('Tab / Shift + Tab', '다음 / 앞 칸'), @('Enter', '표의 다음 칸, 단계 제목에서 상세 내용으로'), @('Ctrl + Enter', '여러 줄 칸 닫기'), @('Esc', '칸을 열 때로 되돌리기'),
        @('@', '칸 안에서 단계, 작업일, 현장 빈칸 넣기'), @('Alt + 아래 / F4', '달력, 구분 고르기'), @('Alt + 위 / 아래', '단계 옮기기'), @('Delete', '목차에서 고른 단계, 목록에서 고른 계획서 삭제')
    )

Export-ModuleMember -Function @()
